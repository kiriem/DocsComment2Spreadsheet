# docs2spreadsheet

Google Docs に付与されたコメントを Google Spreadsheet に一覧出力する Google Apps Script。

コメント本文だけでなく、**そのコメントがどの文章に紐づいているか**（`quotedFileContent.value`）も出力するため、Spreadsheet 上でコメントの文脈を確認できます。

5分ごとの自動同期に対応しており、コメントの追加・更新・削除がシートに反映されます。

## 出力例

| Comment ID | 作成日時 | 更新日時 | 作成者 | 作成者メール | コメント対象テキスト | コメント本文 | 解決済み | 返信数 | 返信本文 | Anchor |
|---|---|---|---|---|---|---|---|---|---|---|
| AAAB1234 | 2026-05-01T10:00:00.000Z | 2026-05-01T12:00:00.000Z | 山田太郎 | taro@example.com | ここの表現を修正してください | 文言を要確認 | 未解決 | 1 | [佐藤花子] 修正しました | ... |

## セットアップ

### 1. Spreadsheet と Apps Script を準備

1. Google Spreadsheet を新規作成する
2. 「拡張機能 > Apps Script」を開く
3. `Code.gs` の内容をエディタに貼り付ける

### 2. Drive API を有効化

1. Apps Script エディタ左側の「サービス」の「+」をクリック
2. `Drive API` (v3) を選択して追加する

### 3. DOC_ID を設定

対象の Google Docs の URL が以下の場合:

```
https://docs.google.com/document/d/XXXXXXXXXXXXXXXXXXXX/edit
```

`Code.gs` 冒頭の `DOC_ID` に `XXXXXXXXXXXXXXXXXXXX` を設定する。

```javascript
const DOC_ID = 'XXXXXXXXXXXXXXXXXXXX';
```

## 使い方

### 手動実行

Apps Script エディタで `exportDocCommentsToSheet` を選択して実行する。

`Doc Comments` シートにコメント一覧が出力される。

### 自動同期（5分ごと）

`installSyncTrigger` を1回実行すると、5分ごとに自動同期が有効になる。

- コメントの追加・更新・削除がシートに反映される
- 変更がなければ書き込みは発生しない

同期を停止するには `uninstallSyncTrigger` を実行する。

## 関数一覧

| 関数 | 用途 |
|---|---|
| `exportDocCommentsToSheet()` | 全件取得してシートを初期化出力（初回 or リセット用） |
| `syncDocComments()` | 差分同期（トリガーから自動実行される） |
| `installSyncTrigger()` | 5分ごとの自動同期トリガーを設定 |
| `uninstallSyncTrigger()` | 自動同期トリガーを解除 |

## 取得対象

- 通常コメントおよび解決済みコメントを取得
- 削除済みコメント・削除済み返信は除外
- 100件を超えるコメントもページネーションで全件取得

## ライセンス

MIT
