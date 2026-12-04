# Excel便利ツール（Office アドイン）

Excel のリボンに［便利ツール］タブを追加する Office アドインです（Office.js、共有ランタイム）。

| グループ | ボタン | 内容 |
|---|---|---|
| PDF | PDF出力 | ブック全体、アクティブシート、選択範囲のいずれかを PDF にします。ファイル名の先頭に日付を付けられます（書式と区切り文字も指定可）。 |
| 画像 | 画像貼り付け | 作業ウィンドウに画像をドラッグ＆ドロップ（または Ctrl+V）すると、選択セルに合わせて配置します。結合セルにも合わせます。複数枚なら下または右のセルへ順に配置します。 |
| 条件選択 | 数式／空白セル／色付き／同じ背景色／同じ文字色／同じ文字サイズ | 範囲を選択していればその中から、1 セルだけならシート全体から探します。「同じ〜」はアクティブセルが基準です。 |
| 結合セル対応コピペ | コピー／順番に貼り付け（横・縦）／元に戻す | 結合セルを 1 マスとして値を順番に格納します。1 セルだけ選んで貼ると、コピー元の形のまま展開します。非表示の行・列は飛ばします。 |
| 数式の参照先 | 参照先へワープ／戻る | 数式が参照しているセルへ移動します。参照先が複数あるときは一覧から選べます（別シート対応）。 |

## 動作環境

- Windows 版 Excel（Microsoft 365、または Excel 2021 以降）
- 共有ランタイム（SharedRuntime 1.1）と ExcelApi 1.13 以上が必要です。
- 複数範囲の同時選択（条件選択）には ExcelApi 1.18 が必要です。これがない Excel では、最初の範囲だけを選択します。

## 構成

```
web/                       … HTTPS サーバーに置くファイル
  taskpane.html / .css     … 作業ウィンドウ（共有ランタイムのページを兼ねる）
  app.js                   … Excel を操作する処理とリボンのボタン
  logic.js                 … Office に依存しないロジック（単体テストあり）
  assets/                  … アイコン（scripts\make-icons.ps1 で生成）
manifest/manifest.template.xml … マニフェストのテンプレート（{BASE_URL} を置き換える）
scripts/
  build-manifest.ps1       … 配布物を dist\addin に作る
  sideload.ps1             … 1 台の PC にサイドロード（登録・解除）
  make-icons.ps1           … アイコン生成
test/                      … logic.js の単体テスト（ヘッドレス Edge で実行）
vba/                       … 以前の VBA 版（参考）
```

## 配布手順（サイドロード）

### 1. Web ファイルを HTTPS で公開する

Office アドインの画面は Web ページなので、利用者の PC から HTTPS で見られる場所に置きます（社内 Web サーバー、Azure Static Web Apps、GitHub Pages など）。

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build-manifest.ps1 -BaseUrl https://<公開先>/exceltools
```

このコマンドで、次の 2 つが作られます。

- `dist\addin\web\`: 中身をすべて `https://<公開先>/exceltools/` に置きます。
- `dist\addin\manifest.xml`: 利用者に配ります。

更新するときは、Web ファイルを置き換えるだけで利用者側にも反映されます。リボンの構成を変えたときは、`-Version 1.0.1.0` のようにバージョンを上げて、マニフェストも配り直してください。

### 2. マニフェストを配る

**方法 A：共有フォルダー カタログ（複数人向け）**

1. `manifest.xml` を共有フォルダー（例：`\\server\share\exceltools`）に置きます。
2. 各 PC の Excel で［ファイル］→［オプション］→［トラスト センター］→［トラスト センターの設定］→［信頼できるアドイン カタログ］を開きます。
3. カタログの URL に `\\server\share\exceltools` を追加し、［メニューに表示する］にチェックを入れます。
4. Excel を再起動します。
5. ［ホーム］→［アドイン］→［その他のアドイン］→［共有フォルダー］から「Excel便利ツール」を追加します。

手順 2 と 3 は、グループ ポリシーでまとめて設定することもできます。

**方法 B：スクリプトで登録（個人・開発用）**

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\sideload.ps1 -Manifest \\server\share\exceltools\manifest.xml
# 解除するときは -Remove を付ける
```

登録後に Excel を再起動すると、［便利ツール］タブが表示されます。

## 開発時の確認（ローカル）

ローカルでも HTTPS が必要です。Node.js がある場合の例です。

```powershell
npx office-addin-dev-certs install
npx http-server web -S -C "$env:USERPROFILE\.office-addin-dev-certs\localhost.crt" -K "$env:USERPROFILE\.office-addin-dev-certs\localhost.key" -p 3000 -c-1
powershell -ExecutionPolicy Bypass -File .\scripts\build-manifest.ps1 -BaseUrl https://localhost:3000
powershell -ExecutionPolicy Bypass -File .\scripts\sideload.ps1 -Manifest .\dist\addin\manifest.xml
```

ロジックの単体テストは次で実行します。

```powershell
powershell -ExecutionPolicy Bypass -File .\test\run-tests.ps1
```

## 注意事項

- **PDF の保存先**：保存ダイアログが使える環境ではダイアログで保存先を選びます。使えない環境では「ダウンロード」フォルダーに保存します。
- **PDF の出力対象**：Office.js にはシート単位の PDF 出力がありません。「アクティブシートのみ」は他のシートを一時的に非表示にし、「選択範囲」は印刷範囲を一時的に設定して出力し、出力後に元へ戻します。このためブックは「変更あり」の状態になります。
- **元に戻す**：アドインによる貼り付けは Ctrl+Z では戻せないことがあります。［元に戻す］ボタンを使ってください（直前の 1 回分）。
- **他アプリからの貼り付け**：作業ウィンドウからはクリップボードを読めない場合があります。その場合は、［コピペ］タブのテキスト欄に貼り付けてから実行してください。
- **参照先へワープ**：INDIRECT などの間接参照や、別ブックへの参照は辿れません。
