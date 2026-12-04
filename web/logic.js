/*
 * ExcelTools - Office API に依存しない純粋なロジック
 * （アドレス計算・TSV・日付書式・結合セルを考慮した配置計画など）
 */
(function (root) {
  'use strict';

  const MAX_ROW = 1048575;
  const MAX_COL = 16383;

  // ---------- アドレス ----------
  function colToLetters(c) {
    let s = '';
    let n = c + 1;
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function lettersToCol(s) {
    let n = 0;
    for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  function cellAddress(r, c) {
    return colToLetters(c) + (r + 1);
  }

  function rectToAddress(rc) {
    const a = cellAddress(rc.r0, rc.c0);
    if (rc.r0 === rc.r1 && rc.c0 === rc.c1) return a;
    return a + ':' + cellAddress(rc.r1, rc.c1);
  }

  // "A1" / "$A$1:$B$2" / "A:C" / "3:5" -> {r0,c0,r1,c1}（0 始まり）
  function parseRect(addr) {
    const s = String(addr).replace(/\$/g, '').trim().toUpperCase();
    const parts = s.split(':');
    const one = (p) => {
      const m = /^([A-Z]*)(\d*)$/.exec(p);
      if (!m || (!m[1] && !m[2])) throw new Error('アドレスを解釈できません: ' + addr);
      return { c: m[1] ? lettersToCol(m[1]) : null, r: m[2] ? parseInt(m[2], 10) - 1 : null };
    };
    const a = one(parts[0]);
    const b = parts.length > 1 ? one(parts[1]) : a;
    const r0 = a.r == null ? 0 : a.r;
    const c0 = a.c == null ? 0 : a.c;
    const r1 = b.r == null ? MAX_ROW : b.r;
    const c1 = b.c == null ? MAX_COL : b.c;
    return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) };
  }

  // "Sheet1!A1" / "'My Sheet'!A1:B2" / "A1" -> {sheet, address}
  function splitSheetAddress(full) {
    const s = String(full).trim();
    const i = s.lastIndexOf('!');
    if (i < 0) return { sheet: null, address: s };
    let sheet = s.slice(0, i);
    if (sheet.length >= 2 && sheet.startsWith("'") && sheet.endsWith("'")) {
      sheet = sheet.slice(1, -1).replace(/''/g, "'");
    }
    return { sheet, address: s.slice(i + 1) };
  }

  // "Sheet1!A1, 'a,b'!B2" をシート名の引用符を考慮してカンマで分割
  function splitAddressList(s) {
    const out = [];
    let cur = '';
    let inQ = false;
    for (const ch of String(s || '')) {
      if (ch === "'") inQ = !inQ;
      if (ch === ',' && !inQ) {
        if (cur.trim()) out.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }

  // RangeAreas.address などのアドレス一覧 -> 矩形の配列
  function rectsFromAddressList(s) {
    return splitAddressList(s).map((a) => parseRect(splitSheetAddress(a).address));
  }

  function rectEquals(a, b) {
    return a.r0 === b.r0 && a.c0 === b.c0 && a.r1 === b.r1 && a.c1 === b.c1;
  }

  function intersect(a, b) {
    const r = { r0: Math.max(a.r0, b.r0), c0: Math.max(a.c0, b.c0), r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1) };
    return r.r0 <= r.r1 && r.c0 <= r.c1 ? r : null;
  }

  function rectCellCount(r) {
    return (r.r1 - r.r0 + 1) * (r.c1 - r.c0 + 1);
  }

  // ---------- 日付・ファイル名 ----------
  // 書式: yyyy yy mm m dd d hh h nn(分) ss  （例: yyyymmdd, yyyy-mm-dd, yyyy年m月d日）
  function formatDate(d, fmt) {
    const pad = (n, w) => String(n).padStart(w, '0');
    const map = {
      yyyy: String(d.getFullYear()),
      yy: pad(d.getFullYear() % 100, 2),
      mm: pad(d.getMonth() + 1, 2),
      m: String(d.getMonth() + 1),
      dd: pad(d.getDate(), 2),
      d: String(d.getDate()),
      hh: pad(d.getHours(), 2),
      h: String(d.getHours()),
      nn: pad(d.getMinutes(), 2),
      ss: pad(d.getSeconds(), 2),
    };
    return String(fmt).replace(/yyyy|yy|mm|m|dd|d|hh|h|nn|ss/g, (t) => map[t]);
  }

  function sanitizeFileName(s) {
    return String(s).replace(/[\\/:*?"<>|\t\r\n]/g, '_').trim();
  }

  function buildPdfFileName(baseName, useDate, dateFormat, separator, date) {
    let base = String(baseName || '').trim();
    if (/\.pdf$/i.test(base)) base = base.slice(0, -4);
    const fmt = String(dateFormat || '').trim() || 'yyyymmdd';
    let name = base;
    if (useDate) {
      const stamp = formatDate(date || new Date(), fmt);
      name = base ? stamp + (separator == null ? '' : separator) + base : stamp;
    }
    return sanitizeFileName(name) + '.pdf';
  }

  function stripExtension(name) {
    const s = String(name || '');
    const i = s.lastIndexOf('.');
    return i > 0 ? s.slice(0, i) : s;
  }

  // ---------- TSV（Excel のコピー形式） ----------
  function parseTsv(text) {
    let s = String(text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    if (s.endsWith('\n')) s = s.slice(0, -1);
    if (!s.length) return [];
    const rows = [];
    let fields = [];
    let cur = '';
    let inQ = false;
    let atStart = true;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (inQ) {
        if (ch === '"') {
          if (s[i + 1] === '"') {
            cur += '"';
            i++;
          } else {
            inQ = false;
          }
        } else {
          cur += ch;
        }
      } else if (ch === '"' && atStart) {
        inQ = true;
        atStart = false;
      } else if (ch === '\t') {
        fields.push(cur);
        cur = '';
        atStart = true;
      } else if (ch === '\n') {
        fields.push(cur);
        rows.push(fields);
        fields = [];
        cur = '';
        atStart = true;
      } else {
        cur += ch;
        atStart = false;
      }
    }
    fields.push(cur);
    rows.push(fields);
    return rows;
  }

  function quoteTsv(s) {
    return /[\t\r\n]/.test(s) || s.startsWith('"') ? '"' + s.replace(/"/g, '""') + '"' : s;
  }

  function toTsv(rows) {
    return rows.map((r) => r.map((v) => quoteTsv(String(v))).join('\t')).join('\r\n') + '\r\n';
  }

  function valueToText(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }

  // 文字列のまま書き込むと数値・日付・数式などに変換されてしまうもの
  function needsQuote(s) {
    if (typeof s !== 'string' || !s.length) return false;
    if (/^[=+\-@']/.test(s)) return true;
    if (/^\s*[-+]?[\d,]*\.?\d+([eE][-+]?\d+)?%?\s*$/.test(s)) return true;
    if (/^\d{1,4}[/\-.]\d{1,2}([/\-.]\d{1,4})?$/.test(s)) return true;
    if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) return true;
    if (/^(TRUE|FALSE)$/i.test(s)) return true;
    return false;
  }

  // ---------- 結合セル・非表示行列を考慮したジオメトリ ----------
  // merges: 結合範囲の矩形, visible: 可視セルの矩形（null = すべて可視）
  function makeGeometry(merges, visible) {
    const byRow = new Map();
    for (const m of merges || []) {
      for (let r = m.r0; r <= m.r1; r++) {
        if (!byRow.has(r)) byRow.set(r, []);
        byRow.get(r).push(m);
      }
    }
    let rows = null;
    let cols = null;
    if (visible) {
      rows = new Set();
      cols = new Set();
      for (const v of visible) {
        for (let r = v.r0; r <= v.r1; r++) rows.add(r);
        for (let c = v.c0; c <= v.c1; c++) cols.add(c);
      }
    }
    const geo = {
      areaOf(r, c) {
        const list = byRow.get(r);
        if (list) {
          for (const m of list) if (c >= m.c0 && c <= m.c1) return m;
        }
        return { r0: r, c0: c, r1: r, c1: c };
      },
      isTopLeft(r, c) {
        const a = geo.areaOf(r, c);
        return a.r0 === r && a.c0 === c;
      },
      isVisible(r, c) {
        return rows ? rows.has(r) && cols.has(c) : true;
      },
    };
    return geo;
  }

  // コピー元の値を「結合セルは1つ」として行ごとに取り出す
  function extractGrid(values, formats, rect, geo) {
    const rows = [];
    for (let i = 0; i < values.length; i++) {
      const r = rect.r0 + i;
      const row = [];
      for (let j = 0; j < values[i].length; j++) {
        const c = rect.c0 + j;
        if (!geo.isVisible(r, c) || !geo.isTopLeft(r, c)) continue;
        row.push({ v: values[i][j], f: formats ? formats[i][j] : undefined });
      }
      if (row.length) rows.push(row);
    }
    return rows;
  }

  function flattenGrid(rows, vertical) {
    const out = [];
    if (vertical) {
      const maxC = Math.max(0, ...rows.map((r) => r.length));
      for (let c = 0; c < maxC; c++) {
        for (const r of rows) if (c < r.length) out.push(r[c]);
      }
    } else {
      for (const r of rows) out.push(...r);
    }
    return out;
  }

  // 範囲選択時：選択範囲内の（結合セルは左上の）可視セルを順に max 個まで
  function planFill(rects, geo, vertical, max) {
    const out = [];
    const take = (r, c) => {
      if (geo.isTopLeft(r, c) && geo.isVisible(r, c)) out.push({ r, c });
      return out.length >= max;
    };
    for (const a of rects) {
      if (vertical) {
        for (let c = a.c0; c <= a.c1; c++) for (let r = a.r0; r <= a.r1; r++) if (take(r, c)) return out;
      } else {
        for (let r = a.r0; r <= a.r1; r++) for (let c = a.c0; c <= a.c1; c++) if (take(r, c)) return out;
      }
    }
    return out;
  }

  // 1セル選択時：コピー元の行・列の形を保って配置先を決める
  // win は geo の情報がある範囲。はみ出したら incomplete: true（範囲を広げて再計算する）
  function planAnchor(anchor, rowLens, geo, win) {
    const used = new Set();
    const key = (a) => a.r0 + ',' + a.c0;
    const step = (from, down) => {
      let cur = from;
      let area = geo.areaOf(cur.r, cur.c);
      for (let guard = 0; guard < 1000000; guard++) {
        const nxt = down ? { r: area.r1 + 1, c: cur.c } : { r: cur.r, c: area.c1 + 1 };
        if (nxt.r > MAX_ROW || nxt.c > MAX_COL) return { end: true };
        if (nxt.r > win.r1 || nxt.c > win.c1) return { out: true };
        const na = geo.areaOf(nxt.r, nxt.c);
        if (geo.isVisible(nxt.r, nxt.c) && !used.has(key(na))) return { cell: nxt };
        cur = nxt;
        area = na;
      }
      return { end: true };
    };

    const rowsOut = [];
    let rowCur = { r: anchor.r, c: anchor.c };
    for (let i = 0; i < rowLens.length; i++) {
      if (i > 0) {
        const s = step(rowCur, true);
        if (s.out) return { incomplete: true };
        if (s.end) break;
        rowCur = s.cell;
      }
      const rowCells = [];
      let cur = rowCur;
      for (let j = 0; j < rowLens[i]; j++) {
        if (j > 0) {
          const s = step(cur, false);
          if (s.out) return { incomplete: true };
          if (s.end) break;
          cur = s.cell;
        }
        const a = geo.areaOf(cur.r, cur.c);
        rowCells.push({ r: a.r0, c: a.c0 });
        used.add(key(a));
      }
      rowsOut.push(rowCells);
    }
    return { incomplete: false, cells: rowsOut };
  }

  // ---------- 条件選択 ----------
  // props: 2 次元配列, pred(prop) が真のセルを、行の連続範囲→縦に同じ範囲をまとめた矩形にする
  function matchRects(props, rect, pred) {
    const out = [];
    let prev = new Map();
    for (let i = 0; i < props.length; i++) {
      const r = rect.r0 + i;
      const cur = new Map();
      const row = props[i];
      let start = -1;
      for (let j = 0; j <= row.length; j++) {
        const hit = j < row.length && pred(row[j]);
        if (hit && start < 0) start = j;
        if (!hit && start >= 0) {
          const c0 = rect.c0 + start;
          const c1 = rect.c0 + j - 1;
          const k = c0 + ',' + c1;
          if (prev.has(k)) {
            const rc = prev.get(k);
            rc.r1 = r;
            cur.set(k, rc);
          } else {
            const rc = { r0: r, c0, r1: r, c1 };
            out.push(rc);
            cur.set(k, rc);
          }
          start = -1;
        }
      }
      prev = cur;
    }
    return out;
  }

  // ---------- 画像 ----------
  function fitRect(sw, sh, block, mode, pad) {
    const p = Math.max(0, Number(pad) || 0);
    const L = block.left + p;
    const T = block.top + p;
    const W = Math.max(2, block.width - p * 2);
    const H = Math.max(2, block.height - p * 2);
    if (mode === 'stretch') return { left: L, top: T, width: W, height: H };
    if (mode === 'none') return { left: L, top: T, width: sw, height: sh };
    const ratio = sw / sh;
    let w;
    let h;
    if (W / H > ratio) {
      h = H;
      w = H * ratio;
    } else {
      w = W;
      h = W / ratio;
    }
    return { left: L + (W - w) / 2, top: T + (H - h) / 2, width: w, height: h };
  }

  const XL = {
    MAX_ROW,
    MAX_COL,
    colToLetters,
    lettersToCol,
    cellAddress,
    rectToAddress,
    parseRect,
    splitSheetAddress,
    splitAddressList,
    rectsFromAddressList,
    rectEquals,
    intersect,
    rectCellCount,
    formatDate,
    sanitizeFileName,
    buildPdfFileName,
    stripExtension,
    parseTsv,
    toTsv,
    valueToText,
    needsQuote,
    makeGeometry,
    extractGrid,
    flattenGrid,
    planFill,
    planAnchor,
    matchRects,
    fitRect,
  };

  root.XL = XL;
  if (typeof module !== 'undefined' && module.exports) module.exports = XL;
})(typeof window !== 'undefined' ? window : globalThis);
