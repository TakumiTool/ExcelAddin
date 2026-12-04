/* global Office, Excel, OfficeExtension, XL */
/*
 * ExcelTools - Excel アドイン本体
 * 共有ランタイムで動作し、リボンのボタン（ExecuteFunction）と作業ウィンドウが状態を共有する。
 */
(function () {
  'use strict';

  // ============================================================
  // 状態・設定
  // ============================================================
  const state = {
    buffer: null, // コピーした値 { rows: [[{v,f}]], text }
    undo: null, // 直前の貼り付け { sheet, items: [{r,c,formula,format}] }
    history: [], // ワープ元 [{sheet,address}]
    warp: null, // 参照先一覧 { origin, formula, refs: [{sheet,address,text}] }
  };

  const SETTINGS_KEY = 'exceltools.settings.v1';
  const DEFAULTS = {
    pdfTarget: 'book',
    pdfUseDate: true,
    pdfDateFormat: 'yyyymmdd',
    pdfSeparator: '_',
    imgFit: 'keep',
    imgPad: 2,
    imgNext: 'down',
  };

  function loadSettings() {
    try {
      return Object.assign({}, DEFAULTS, JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}'));
    } catch (e) {
      return Object.assign({}, DEFAULTS);
    }
  }
  const settings = loadSettings();
  function saveSettings() {
    try {
      localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
    } catch (e) {
      /* 保存できない環境では無視 */
    }
  }

  // ============================================================
  // UI 共通
  // ============================================================
  const $ = (id) => document.getElementById(id);

  function showView(name) {
    document.querySelectorAll('.view').forEach((v) => {
      v.hidden = v.id !== 'view-' + name;
    });
    document.querySelectorAll('.tab').forEach((t) => {
      t.classList.toggle('active', t.dataset.view === name);
    });
  }

  async function showPane(view) {
    if (view) showView(view);
    try {
      await Office.addin.showAsTaskpane();
    } catch (e) {
      /* 作業ウィンドウが既に表示されている場合など */
    }
  }

  // kind: info | ok | warn | error。open=true なら作業ウィンドウを開いて知らせる
  function notify(msg, kind, open, view) {
    const el = $('status');
    if (el) {
      el.textContent = msg;
      el.className = 'status ' + (kind || 'info');
      el.hidden = false;
    }
    if (open) showPane(view);
  }

  function errorText(e) {
    if (!e) return '不明なエラー';
    let s = e.message || String(e);
    if (e.debugInfo && e.debugInfo.message && e.debugInfo.message !== s) s += '（' + e.debugInfo.message + '）';
    return s;
  }

  function setBusy(busy) {
    document.body.classList.toggle('busy', !!busy);
  }

  function apiSupported(version) {
    try {
      return Office.context.requirements.isSetSupported('ExcelApi', version);
    } catch (e) {
      return false;
    }
  }

  // ============================================================
  // Excel 共通
  // ============================================================
  function rectOfRange(rg) {
    return {
      r0: rg.rowIndex,
      c0: rg.columnIndex,
      r1: rg.rowIndex + rg.rowCount - 1,
      c1: rg.columnIndex + rg.columnCount - 1,
    };
  }

  // 指定矩形の結合範囲と可視セルを取得してジオメトリを作る
  async function loadGeometry(ctx, sheet, rects) {
    const parts = rects.map((r) => {
      const rg = sheet.getRange(XL.rectToAddress(r));
      const m = rg.getMergedAreasOrNullObject();
      m.load('address');
      const v = rg.getSpecialCellsOrNullObject(Excel.SpecialCellType.visible);
      v.load('address');
      return { m, v };
    });
    await ctx.sync();
    const merges = [];
    const visible = [];
    for (const p of parts) {
      if (!p.m.isNullObject) merges.push(...XL.rectsFromAddressList(p.m.address));
      if (!p.v.isNullObject) visible.push(...XL.rectsFromAddressList(p.v.address));
    }
    return XL.makeGeometry(merges, visible);
  }

  // 選択範囲が「1セル（または1つの結合セル）」か
  async function isSingleLogicalCell(ctx, sheet, rects, cellCount) {
    if (rects.length !== 1) return false;
    if (cellCount === 1) return true;
    const m = sheet.getRange(XL.rectToAddress(rects[0])).getMergedAreasOrNullObject();
    m.load('address');
    await ctx.sync();
    if (m.isNullObject) return false;
    const mr = XL.rectsFromAddressList(m.address);
    return mr.length === 1 && XL.rectEquals(mr[0], rects[0]);
  }

  async function selectAddresses(ctx, sheet, addrs) {
    if (addrs.length === 1) {
      sheet.getRange(addrs[0]).select();
      await ctx.sync();
      return true;
    }
    if (apiSupported('1.18')) {
      sheet.getRanges(addrs.join(',')).select();
      await ctx.sync();
      return true;
    }
    sheet.getRange(addrs[0]).select();
    await ctx.sync();
    return false;
  }

  // ============================================================
  // PDF出力
  // ============================================================
  async function refreshPdfDefaults() {
    try {
      await Excel.run(async (ctx) => {
        const wb = ctx.workbook;
        wb.load('name');
        await ctx.sync();
        if (!$('pdf-name').dataset.edited) $('pdf-name').value = XL.stripExtension(wb.name);
      });
    } catch (e) {
      /* 取得できなければ空のまま */
    }
    updatePdfPreview();
  }

  function readPdfForm() {
    settings.pdfTarget = document.querySelector('input[name="pdf-target"]:checked').value;
    settings.pdfUseDate = $('pdf-usedate').checked;
    settings.pdfDateFormat = $('pdf-datefmt').value;
    settings.pdfSeparator = $('pdf-sep').value;
    saveSettings();
  }

  function currentPdfName() {
    return XL.buildPdfFileName(
      $('pdf-name').value,
      $('pdf-usedate').checked,
      $('pdf-datefmt').value,
      $('pdf-sep').value,
      new Date()
    );
  }

  function updatePdfPreview() {
    $('pdf-datefmt').disabled = !$('pdf-usedate').checked;
    $('pdf-sep').disabled = !$('pdf-usedate').checked;
    $('pdf-preview').textContent = currentPdfName();
  }

  function getPdfBytes() {
    return new Promise((resolve, reject) => {
      Office.context.document.getFileAsync(Office.FileType.Pdf, { sliceSize: 4194304 }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) {
          reject(res.error);
          return;
        }
        const file = res.value;
        const count = file.sliceCount;
        const parts = new Array(count);
        let total = 0;
        const next = (i) => {
          file.getSliceAsync(i, (r) => {
            if (r.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync();
              reject(r.error);
              return;
            }
            parts[i] = new Uint8Array(r.value.data);
            total += parts[i].length;
            if (i + 1 < count) {
              next(i + 1);
              return;
            }
            file.closeAsync();
            const out = new Uint8Array(total);
            let pos = 0;
            for (const p of parts) {
              out.set(p, pos);
              pos += p.length;
            }
            resolve(out);
          });
        };
        next(0);
      });
    });
  }

  function stripSheetNames(addressList) {
    return XL.splitAddressList(addressList)
      .map((a) => XL.splitSheetAddress(a).address)
      .join(',');
  }

  // アクティブシート／選択範囲だけを出力するため、他のシートを一時的に非表示にし、
  // 選択範囲の場合は印刷範囲を一時的に設定する。戻す関数を返す。
  async function isolateForPdf(target) {
    return Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load('items/name,items/visibility');
      const active = sheets.getActiveWorksheet();
      active.load('name');
      let sel = null;
      let printArea = null;
      if (target === 'selection') {
        sel = ctx.workbook.getSelectedRanges();
        sel.load('address');
        printArea = active.pageLayout.getPrintAreaOrNullObject();
        printArea.load('address');
      }
      await ctx.sync();

      const activeName = active.name;
      const oldPrint = printArea && !printArea.isNullObject ? printArea.address : null;
      if (sel) active.pageLayout.setPrintArea(stripSheetNames(sel.address));

      const hidden = [];
      for (const s of sheets.items) {
        if (s.name !== activeName && s.visibility === Excel.SheetVisibility.visible) {
          s.visibility = Excel.SheetVisibility.hidden;
          hidden.push(s.name);
        }
      }
      await ctx.sync();

      return async () => {
        await Excel.run(async (c2) => {
          for (const n of hidden) c2.workbook.worksheets.getItem(n).visibility = Excel.SheetVisibility.visible;
          if (sel) {
            const ws = c2.workbook.worksheets.getItem(activeName);
            if (oldPrint) {
              ws.pageLayout.setPrintArea(stripSheetNames(oldPrint));
            } else {
              const nm = ws.names.getItemOrNullObject('Print_Area');
              await c2.sync();
              if (!nm.isNullObject) nm.delete();
            }
          }
          await c2.sync();
        });
      };
    });
  }

  function downloadBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  async function exportPdf() {
    readPdfForm();
    const name = currentPdfName();
    const target = settings.pdfTarget;

    // 保存先の選択はクリック直後に行う（ユーザー操作の扱いが切れないように）
    let handle = null;
    if (typeof window.showSaveFilePicker === 'function') {
      try {
        handle = await window.showSaveFilePicker({
          id: 'exceltools-pdf',
          suggestedName: name,
          startIn: 'documents',
          types: [{ description: 'PDF ファイル', accept: { 'application/pdf': ['.pdf'] } }],
        });
      } catch (e) {
        if (e && e.name === 'AbortError') return; // キャンセル
        handle = null; // 使えない環境 → ダウンロードで保存
      }
    }

    setBusy(true);
    notify('PDF を作成しています…', 'info');
    let restore = null;
    let bytes;
    try {
      if (target !== 'book') restore = await isolateForPdf(target);
      bytes = await getPdfBytes();
    } finally {
      if (restore) {
        try {
          await restore();
        } catch (e) {
          notify('シートの表示状態を戻せませんでした：' + errorText(e), 'error');
        }
      }
      setBusy(false);
    }

    const blob = new Blob([bytes], { type: 'application/pdf' });
    if (handle) {
      const w = await handle.createWritable();
      await w.write(blob);
      await w.close();
      notify('PDF を保存しました：' + handle.name, 'ok');
    } else {
      downloadBlob(blob, name);
      notify('PDF をダウンロードしました：' + name + '（ダウンロード フォルダー）', 'ok');
    }
  }

  // ============================================================
  // 画像貼り付け
  // ============================================================
  const IMAGE_EXT = /\.(png|jpe?g|gif|bmp|webp|svg|ico)$/i;

  function readFile(file, asText) {
    return new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(fr.result);
      fr.onerror = () => reject(fr.error);
      if (asText) fr.readAsText(file);
      else fr.readAsDataURL(file);
    });
  }

  function loadImage(url) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error('画像を読み込めませんでした'));
      img.src = url;
    });
  }

  // Excel が受け付ける形式（PNG/JPEG の Base64、または SVG）に変換
  async function prepareImage(file) {
    const type = (file.type || '').toLowerCase();
    if (type === 'image/svg+xml' || /\.svg$/i.test(file.name)) {
      return { name: file.name, svg: await readFile(file, true) };
    }
    const dataUrl = await readFile(file, false);
    if (type === 'image/png' || type === 'image/jpeg') {
      return { name: file.name, base64: dataUrl.split(',')[1] };
    }
    const img = await loadImage(dataUrl);
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    canvas.getContext('2d').drawImage(img, 0, 0);
    return { name: file.name, base64: canvas.toDataURL('image/png').split(',')[1] };
  }

  // セル（結合セルなら結合範囲）の位置とサイズ
  async function getBlock(ctx, sheet, cell) {
    const rg = sheet.getCell(cell.r, cell.c);
    rg.load('left,top,width,height,rowIndex,columnIndex,rowCount,columnCount');
    const m = rg.getMergedAreasOrNullObject();
    m.load('address');
    await ctx.sync();
    if (m.isNullObject) return { left: rg.left, top: rg.top, width: rg.width, height: rg.height, rect: rectOfRange(rg) };
    const area = sheet.getRange(XL.splitSheetAddress(XL.splitAddressList(m.address)[0]).address);
    area.load('left,top,width,height,rowIndex,columnIndex,rowCount,columnCount');
    await ctx.sync();
    return { left: area.left, top: area.top, width: area.width, height: area.height, rect: rectOfRange(area) };
  }

  // 次の貼り付け先（非表示の行・列は飛ばす）
  async function nextCell(ctx, sheet, cur, block, dir) {
    let r = dir === 'right' ? cur.r : block.rect.r1 + 1;
    let c = dir === 'right' ? block.rect.c1 + 1 : cur.c;
    for (let guard = 0; guard < 500; guard++) {
      if (r > XL.MAX_ROW || c > XL.MAX_COL) return cur;
      const rg = sheet.getCell(r, c);
      rg.load('rowHidden,columnHidden');
      await ctx.sync();
      if (!rg.rowHidden && !rg.columnHidden) return { r, c };
      if (dir === 'right') c++;
      else r++;
    }
    return cur;
  }

  async function insertImageFiles(fileList) {
    const files = Array.from(fileList || []).filter(
      (f) => /^image\//i.test(f.type || '') || IMAGE_EXT.test(f.name || '')
    );
    if (!files.length) {
      notify('画像ファイル（PNG / JPEG / GIF / BMP / WebP / SVG）をドロップしてください。', 'warn');
      return;
    }
    files.sort((a, b) => (a.name || '').localeCompare(b.name || '', 'ja', { numeric: true }));

    setBusy(true);
    const failed = [];
    let ok = 0;
    try {
      const images = [];
      for (const f of files) {
        try {
          images.push(await prepareImage(f));
        } catch (e) {
          failed.push(f.name);
        }
      }
      await Excel.run(async (ctx) => {
        const sheet = ctx.workbook.worksheets.getActiveWorksheet();
        const sel = ctx.workbook.getSelectedRange();
        sel.load('rowIndex,columnIndex');
        await ctx.sync();
        let cur = { r: sel.rowIndex, c: sel.columnIndex };

        for (let i = 0; i < images.length; i++) {
          const img = images[i];
          const block = await getBlock(ctx, sheet, cur);
          let shp;
          try {
            shp = img.svg ? sheet.shapes.addSvg(img.svg) : sheet.shapes.addImage(img.base64);
            shp.load('width,height');
            await ctx.sync();
          } catch (e) {
            failed.push(img.name);
            continue;
          }
          const pos = XL.fitRect(shp.width, shp.height, block, settings.imgFit, settings.imgPad);
          shp.lockAspectRatio = false;
          shp.left = pos.left;
          shp.top = pos.top;
          shp.width = pos.width;
          shp.height = pos.height;
          shp.lockAspectRatio = settings.imgFit !== 'stretch';
          shp.placement = Excel.Placement.twoCell; // セルに合わせて移動・サイズ変更
          shp.altTextDescription = img.name;
          await ctx.sync();
          ok++;
          if (settings.imgNext !== 'none') cur = await nextCell(ctx, sheet, cur, block, settings.imgNext);
        }
        sheet.getCell(cur.r, cur.c).select();
        await ctx.sync();
      });
    } finally {
      setBusy(false);
    }
    if (failed.length) notify(ok + ' 枚を貼り付けました。読み込めなかった画像：' + failed.join('、'), 'warn');
    else notify(ok + ' 枚の画像を貼り付けました。', 'ok');
  }

  // ============================================================
  // 条件選択
  // ============================================================
  const SELECT_LABELS = {
    formulas: '数式',
    blanks: '空白セル',
    colored: '色付きセル',
    sameFill: '同じ背景色',
    sameFontColor: '同じ文字色',
    sameFontSize: '同じ文字サイズ',
  };

  function propSpec(kind) {
    if (kind === 'sameFontColor') return { format: { font: { color: true } } };
    if (kind === 'sameFontSize') return { format: { font: { size: true } } };
    return { format: { fill: { color: true, pattern: true } } };
  }

  function isNoFill(fill) {
    return !fill || fill.pattern === 'None' || fill.color == null || fill.color === '';
  }

  function sameColor(a, b) {
    return a != null && b != null && String(a).toUpperCase() === String(b).toUpperCase();
  }

  async function selectByCondition(kind) {
    const label = SELECT_LABELS[kind];
    await Excel.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      const sels = ctx.workbook.getSelectedRanges();
      sels.load('address,cellCount');
      const active = ctx.workbook.getActiveCell();
      active.load('address');
      const used = sheet.getUsedRangeOrNullObject();
      used.load('address');
      await ctx.sync();
      if (used.isNullObject) {
        notify('シートにデータがありません。', 'warn', true, 'select');
        return;
      }

      // 範囲選択中はその範囲、1セルだけならシートの使用範囲全体が対象
      const selRects = XL.rectsFromAddressList(sels.address);
      const usedRect = XL.rectsFromAddressList(used.address)[0];
      const single = await isSingleLogicalCell(ctx, sheet, selRects, sels.cellCount);
      const scopeRects = single
        ? [usedRect]
        : selRects.map((r) => XL.intersect(r, usedRect)).filter(Boolean);
      if (!scopeRects.length) {
        notify('選択範囲にデータがありません。', 'warn', true, 'select');
        return;
      }

      let resultRects = [];
      if (kind === 'formulas' || kind === 'blanks') {
        const scope = sheet.getRanges(scopeRects.map(XL.rectToAddress).join(','));
        const sc = scope.getSpecialCellsOrNullObject(
          kind === 'formulas' ? Excel.SpecialCellType.formulas : Excel.SpecialCellType.blanks
        );
        sc.load('address');
        await ctx.sync();
        if (!sc.isNullObject) resultRects = XL.rectsFromAddressList(sc.address);
      } else {
        const total = scopeRects.reduce((n, r) => n + XL.rectCellCount(r), 0);
        if (total > 1000000) {
          notify('検索範囲が大きすぎます（100 万セルまで）。範囲を選択してから実行してください。', 'warn', true, 'select');
          return;
        }
        const spec = propSpec(kind);
        const refProps = active.getCellProperties(spec);
        const props = scopeRects.map((r) => sheet.getRange(XL.rectToAddress(r)).getCellProperties(spec));
        await ctx.sync();
        const ref = refProps.value[0][0].format;

        let pred;
        if (kind === 'colored') {
          pred = (p) => !isNoFill(p.format.fill);
        } else if (kind === 'sameFill') {
          const refNone = isNoFill(ref.fill);
          pred = (p) => {
            const none = isNoFill(p.format.fill);
            return refNone ? none : !none && sameColor(p.format.fill.color, ref.fill.color);
          };
        } else if (kind === 'sameFontColor') {
          if (ref.font.color == null) {
            notify('アクティブセルに複数の文字色が混在しているため、基準にできません。', 'warn', true, 'select');
            return;
          }
          pred = (p) => sameColor(p.format.font.color, ref.font.color);
        } else {
          if (ref.font.size == null) {
            notify('アクティブセルに複数の文字サイズが混在しているため、基準にできません。', 'warn', true, 'select');
            return;
          }
          pred = (p) => p.format.font.size === ref.font.size;
        }
        scopeRects.forEach((r, i) => resultRects.push(...XL.matchRects(props[i].value, r, pred)));
      }

      if (!resultRects.length) {
        notify('条件（' + label + '）に一致するセルはありません。', 'warn', true, 'select');
        return;
      }
      const count = resultRects.reduce((n, r) => n + XL.rectCellCount(r), 0);
      let all;
      try {
        all = await selectAddresses(ctx, sheet, resultRects.map(XL.rectToAddress));
      } catch (e) {
        notify('一致するセルが多すぎて選択できませんでした（' + resultRects.length + ' 範囲）。範囲を絞ってください。', 'error', true, 'select');
        return;
      }
      if (all) notify(label + '：' + count.toLocaleString() + ' 個のセルを選択しました。', 'ok');
      else notify('この Excel では複数範囲を選択できないため、最初の範囲だけを選択しました。', 'warn', true, 'select');
    });
  }

  // ============================================================
  // 結合セル対応コピペ
  // ============================================================
  async function mergeCopy() {
    await Excel.run(async (ctx) => {
      const sels = ctx.workbook.getSelectedRanges();
      sels.load('areaCount,cellCount');
      await ctx.sync();
      if (sels.areaCount > 1) {
        notify('複数の範囲をまとめてコピーすることはできません。', 'warn', true, 'paste');
        return;
      }
      if (sels.cellCount > 200000) {
        notify('選択範囲が大きすぎます（20 万セルまで）。', 'warn', true, 'paste');
        return;
      }
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      const sel = ctx.workbook.getSelectedRange();
      sel.load('rowIndex,columnIndex,rowCount,columnCount,values,numberFormat');
      await ctx.sync();
      const rect = rectOfRange(sel);
      const geo = await loadGeometry(ctx, sheet, [rect]);
      const rows = XL.extractGrid(sel.values, sel.numberFormat, rect, geo);
      if (!rows.length) {
        notify('コピーできるセルがありません。', 'warn', true, 'paste');
        return;
      }
      const text = XL.toTsv(rows.map((r) => r.map((it) => XL.valueToText(it.v))));
      state.buffer = { rows, text };
      try {
        await navigator.clipboard.writeText(text);
      } catch (e) {
        /* クリップボードへ書けない環境ではアドイン内のバッファだけ使う */
      }
      const n = rows.reduce((s, r) => s + r.length, 0);
      notify(n + ' 個の値をコピーしました。貼り付け先を選んで［順番に貼り付け］を押してください。', 'ok');
    });
  }

  function sameText(a, b) {
    const norm = (s) => String(s || '').replace(/\r\n/g, '\n').replace(/\n+$/, '');
    return norm(a) === norm(b);
  }

  // 貼り付け元：アドインでコピーした値（型付き）を優先。クリップボードが読めて内容が違えばそちら
  async function resolvePasteSource() {
    let clip = null;
    try {
      clip = await navigator.clipboard.readText();
    } catch (e) {
      clip = null;
    }
    if (state.buffer && (!clip || sameText(clip, state.buffer.text))) {
      return { rows: state.buffer.rows, typed: true };
    }
    if (clip) return { rows: XL.parseTsv(clip).map((r) => r.map((v) => ({ v }))), typed: false };
    if (state.buffer) return { rows: state.buffer.rows, typed: true };
    return null;
  }

  function writeItem(rg, item, typed) {
    if (typed) {
      if (item.f != null) rg.numberFormat = [[item.f]];
      let v = item.v;
      if (typeof v === 'string' && item.f !== '@' && XL.needsQuote(v)) v = "'" + v;
      rg.values = [[v]];
    } else {
      rg.values = [[item.v]];
    }
  }

  // 1セル選択時の配置先を、必要な範囲を広げながら計算する
  async function planAnchorCells(ctx, sheet, anchor, rowLens) {
    const maxLen = Math.max(...rowLens);
    let h = rowLens.length * 3 + 20;
    let w = maxLen * 3 + 10;
    for (let attempt = 0; attempt < 6; attempt++) {
      const win = {
        r0: anchor.r,
        c0: anchor.c,
        r1: Math.min(anchor.r + h, XL.MAX_ROW),
        c1: Math.min(anchor.c + w, XL.MAX_COL),
      };
      const geo = await loadGeometry(ctx, sheet, [win]);
      const res = XL.planAnchor(anchor, rowLens, geo, win);
      if (!res.incomplete) return res.cells;
      h *= 4;
      w *= 4;
    }
    throw new Error('貼り付け先の範囲を決められませんでした。');
  }

  async function mergePaste(vertical, sourceOverride) {
    const src = sourceOverride || (await resolvePasteSource());
    if (!src || !src.rows.length) {
      notify('貼り付ける値がありません。先に［コピー］してください（ほかのアプリの値は作業ウィンドウのテキスト欄から貼り付けられます）。', 'warn', true, 'paste');
      return;
    }
    await Excel.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      sheet.load('name');
      const sels = ctx.workbook.getSelectedRanges();
      sels.load('address,cellCount');
      await ctx.sync();
      const selRects = XL.rectsFromAddressList(sels.address);
      const total = src.rows.reduce((s, r) => s + r.length, 0);

      const pairs = [];
      if (await isSingleLogicalCell(ctx, sheet, selRects, sels.cellCount)) {
        const anchor = { r: selRects[0].r0, c: selRects[0].c0 };
        const cells = await planAnchorCells(ctx, sheet, anchor, src.rows.map((r) => r.length));
        cells.forEach((rowCells, i) => rowCells.forEach((cell, j) => pairs.push({ cell, item: src.rows[i][j] })));
      } else {
        if (sels.cellCount > 200000) {
          notify('貼り付け先の範囲が大きすぎます（20 万セルまで）。開始セルを 1 つだけ選んで貼り付けることもできます。', 'warn', true, 'paste');
          return;
        }
        const items = XL.flattenGrid(src.rows, vertical);
        const geo = await loadGeometry(ctx, sheet, selRects);
        const targets = XL.planFill(selRects, geo, vertical, items.length);
        targets.forEach((cell, i) => pairs.push({ cell, item: items[i] }));
      }
      if (!pairs.length) {
        notify('貼り付け先のセルがありません。', 'warn', true, 'paste');
        return;
      }

      // 元に戻す用に現在の内容を記録
      const ranges = pairs.map((p) => {
        const rg = sheet.getCell(p.cell.r, p.cell.c);
        rg.load('formulas,numberFormat');
        return rg;
      });
      await ctx.sync();
      state.undo = {
        sheet: sheet.name,
        items: pairs.map((p, i) => ({
          r: p.cell.r,
          c: p.cell.c,
          formula: ranges[i].formulas[0][0],
          format: ranges[i].numberFormat[0][0],
        })),
      };

      pairs.forEach((p, i) => writeItem(ranges[i], p.item, src.typed));
      await ctx.sync();

      if (pairs.length < total) {
        notify(pairs.length + ' 件を貼り付けました。貼り付け先が足りないため、残りの ' + (total - pairs.length) + ' 件は貼り付けていません。', 'warn', true, 'paste');
      } else {
        notify(pairs.length + ' 件の値を貼り付けました。［元に戻す］で取り消せます。', 'ok');
      }
    });
  }

  async function undoPaste() {
    const u = state.undo;
    if (!u) {
      notify('元に戻せる貼り付けはありません。', 'warn', true, 'paste');
      return;
    }
    await Excel.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getItem(u.sheet);
      for (const it of u.items) {
        const rg = sheet.getCell(it.r, it.c);
        rg.numberFormat = [[it.format]];
        rg.formulas = [[it.formula]];
      }
      await ctx.sync();
    });
    state.undo = null;
    notify('貼り付けを元に戻しました。', 'ok');
  }

  async function pasteFromTextArea() {
    const text = $('paste-text').value;
    if (!text.trim()) {
      notify('テキスト欄に値を貼り付けてください。', 'warn');
      return;
    }
    const rows = XL.parseTsv(text).map((r) => r.map((v) => ({ v })));
    await mergePaste($('paste-vertical').checked, { rows, typed: false });
  }

  // ============================================================
  // 数式の参照先へワープ
  // ============================================================
  async function jumpTo(ctx, ref) {
    const ws = ctx.workbook.worksheets.getItem(ref.sheet);
    ws.load('visibility');
    await ctx.sync();
    if (ws.visibility !== Excel.SheetVisibility.visible) {
      notify('参照先のシート「' + ref.sheet + '」は非表示のため移動できません。', 'warn', true, 'warp');
      return false;
    }
    ws.activate();
    ws.getRange(ref.address).select();
    await ctx.sync();
    return true;
  }

  function pushHistory(origin) {
    const last = state.history[state.history.length - 1];
    if (last && last.sheet === origin.sheet && last.address === origin.address) return;
    state.history.push(origin);
    if (state.history.length > 50) state.history.shift();
  }

  async function warp() {
    await Excel.run(async (ctx) => {
      const cell = ctx.workbook.getActiveCell();
      cell.load('address,formulas');
      await ctx.sync();
      const formula = cell.formulas[0][0];
      if (typeof formula !== 'string' || !formula.startsWith('=')) {
        notify('アクティブセルに数式がありません。', 'warn', true, 'warp');
        return;
      }
      const origin = XL.splitSheetAddress(cell.address);

      const prec = cell.getDirectPrecedents();
      prec.load('addresses');
      try {
        await ctx.sync();
      } catch (e) {
        notify('参照先のセルが見つかりませんでした。定数だけの数式や INDIRECT などの間接参照、別ブックへの参照は辿れません。', 'warn', true, 'warp');
        return;
      }
      const refs = [];
      for (const group of prec.addresses) {
        for (const a of XL.splitAddressList(group)) {
          const r = XL.splitSheetAddress(a);
          if (!r.sheet) r.sheet = origin.sheet;
          refs.push(r);
        }
      }
      if (!refs.length) {
        notify('参照先のセルが見つかりませんでした。', 'warn', true, 'warp');
        return;
      }

      if (refs.length === 1) {
        pushHistory(origin);
        if (await jumpTo(ctx, refs[0])) notify('参照先へ移動しました：' + refs[0].sheet + '!' + refs[0].address, 'ok');
        return;
      }

      const previews = refs.map((r) => {
        const rg = ctx.workbook.worksheets.getItem(r.sheet).getRange(r.address).getCell(0, 0);
        rg.load('text');
        return rg;
      });
      await ctx.sync();
      state.warp = {
        origin,
        formula,
        refs: refs.map((r, i) => Object.assign({}, r, { text: previews[i].text[0][0] })),
      };
      renderWarp();
      await showPane('warp');
    });
  }

  async function warpBack() {
    const origin = state.history.pop();
    if (!origin) {
      notify('戻り先の履歴がありません。', 'warn', true, 'warp');
      return;
    }
    await Excel.run(async (ctx) => {
      await jumpTo(ctx, origin);
    });
  }

  function renderWarp() {
    const w = state.warp;
    const list = $('warp-list');
    list.innerHTML = '';
    if (!w) {
      $('warp-formula').textContent = '数式のセルを選んで［参照先へワープ］を押すと、参照先が複数あるときにここに一覧が出ます。';
      return;
    }
    $('warp-formula').textContent = w.origin.sheet + '!' + w.origin.address + '  ' + w.formula;
    w.refs.forEach((r) => {
      const li = document.createElement('li');
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'ref';
      const addr = document.createElement('span');
      addr.className = 'ref-addr';
      addr.textContent = (r.sheet === w.origin.sheet ? '' : r.sheet + '!') + r.address;
      const val = document.createElement('span');
      val.className = 'ref-val';
      val.textContent = r.text;
      btn.append(addr, val);
      btn.addEventListener('click', () =>
        run(async () => {
          pushHistory(w.origin);
          await Excel.run((ctx) => jumpTo(ctx, r));
        })
      );
      li.appendChild(btn);
      list.appendChild(li);
    });
  }

  // ============================================================
  // 起動
  // ============================================================
  async function run(fn) {
    try {
      await fn();
    } catch (e) {
      setBusy(false);
      notify('エラー：' + errorText(e), 'error', true);
    }
  }

  // リボンのボタン（ExecuteFunction）
  function ribbon(fn) {
    return async (event) => {
      await run(fn);
      if (event && typeof event.completed === 'function') event.completed();
    };
  }

  const ACTIONS = {
    openPdf: () => showPane('pdf').then(refreshPdfDefaults),
    openImage: () => showPane('image'),
    selFormulas: () => selectByCondition('formulas'),
    selBlanks: () => selectByCondition('blanks'),
    selColored: () => selectByCondition('colored'),
    selSameFill: () => selectByCondition('sameFill'),
    selSameFontColor: () => selectByCondition('sameFontColor'),
    selSameFontSize: () => selectByCondition('sameFontSize'),
    mergeCopy: () => mergeCopy(),
    pasteHorizontal: () => mergePaste(false),
    pasteVertical: () => mergePaste(true),
    undoPaste: () => undoPaste(),
    warp: () => warp(),
    warpBack: () => warpBack(),
  };

  function bindUi() {
    document.querySelectorAll('.tab').forEach((t) => t.addEventListener('click', () => showView(t.dataset.view)));

    // PDF
    const radio = document.querySelector('input[name="pdf-target"][value="' + settings.pdfTarget + '"]');
    if (radio) radio.checked = true;
    $('pdf-usedate').checked = !!settings.pdfUseDate;
    $('pdf-datefmt').value = settings.pdfDateFormat;
    $('pdf-sep').value = settings.pdfSeparator;
    ['pdf-usedate', 'pdf-datefmt', 'pdf-sep', 'pdf-name'].forEach((id) =>
      $(id).addEventListener('input', () => {
        if (id === 'pdf-name') $('pdf-name').dataset.edited = '1';
        updatePdfPreview();
      })
    );
    $('pdf-usedate').addEventListener('change', updatePdfPreview);
    $('pdf-export').addEventListener('click', () => run(exportPdf));
    $('pdf-reset-name').addEventListener('click', () => {
      delete $('pdf-name').dataset.edited;
      run(refreshPdfDefaults);
    });

    // 画像
    $('img-fit').value = settings.imgFit;
    $('img-pad').value = settings.imgPad;
    $('img-next').value = settings.imgNext;
    ['img-fit', 'img-pad', 'img-next'].forEach((id) =>
      $(id).addEventListener('change', () => {
        settings.imgFit = $('img-fit').value;
        settings.imgPad = Math.max(0, Number($('img-pad').value) || 0);
        settings.imgNext = $('img-next').value;
        saveSettings();
      })
    );
    const drop = $('drop-zone');
    ['dragenter', 'dragover'].forEach((ev) =>
      drop.addEventListener(ev, (e) => {
        e.preventDefault();
        e.dataTransfer.dropEffect = 'copy';
        drop.classList.add('over');
      })
    );
    ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, () => drop.classList.remove('over')));
    drop.addEventListener('drop', (e) => {
      e.preventDefault();
      run(() => insertImageFiles(e.dataTransfer.files));
    });
    // ウィンドウ全体へのドロップでブラウザがファイルを開かないようにする
    window.addEventListener('dragover', (e) => e.preventDefault());
    window.addEventListener('drop', (e) => e.preventDefault());
    $('img-file').addEventListener('change', (e) => {
      const files = e.target.files;
      run(async () => {
        await insertImageFiles(files);
        e.target.value = '';
      });
    });
    $('img-pick').addEventListener('click', () => $('img-file').click());
    // 画像タブで Ctrl+V した画像も貼り付ける
    document.addEventListener('paste', (e) => {
      if ($('view-image').hidden) return;
      const files = Array.from((e.clipboardData && e.clipboardData.files) || []);
      if (files.length) {
        e.preventDefault();
        run(() => insertImageFiles(files));
      }
    });

    // 条件選択
    document.querySelectorAll('[data-select]').forEach((b) =>
      b.addEventListener('click', () => run(() => selectByCondition(b.dataset.select)))
    );

    // コピペ
    $('paste-copy').addEventListener('click', () => run(mergeCopy));
    $('paste-run').addEventListener('click', () => run(() => mergePaste($('paste-vertical').checked)));
    $('paste-undo').addEventListener('click', () => run(undoPaste));
    $('paste-from-text').addEventListener('click', () => run(pasteFromTextArea));

    // ワープ
    $('warp-run').addEventListener('click', () => run(warp));
    $('warp-back').addEventListener('click', () => run(warpBack));
    $('warp-origin').addEventListener('click', () =>
      run(async () => {
        if (state.warp) await Excel.run((ctx) => jumpTo(ctx, state.warp.origin));
      })
    );
    renderWarp();
    updatePdfPreview();
  }

  Office.onReady(() => {
    for (const [id, fn] of Object.entries(ACTIONS)) {
      try {
        Office.actions.associate(id, ribbon(fn));
      } catch (e) {
        /* 共有ランタイム外（ブラウザでの確認など）では無視 */
      }
    }
    bindUi();
    const hash = (location.hash || '').replace('#', '');
    showView(['pdf', 'image', 'select', 'paste', 'warp'].includes(hash) ? hash : 'pdf');
    if (typeof Excel !== 'undefined' && Office.context && Office.context.host) refreshPdfDefaults();
  });

  // テスト用に公開
  window.ExcelTools = { state, settings, ACTIONS };
})();
