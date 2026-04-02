# gmail-company-mail-sorter

Gmail の会社メール振り分け用 Google Apps Script を Git と `clasp` で管理するためのリポジトリです。

## 対象 GAS

- Script ID: `1ulCC6jJuo9gxlwkloG91u28prUKNSF4twUTBFpT0mVXowr2BkIEqkkJh`

## 主なファイル

- `コード.js`: Apps Script 本体
- `ProgressSidebar.html`: 進捗表示用サイドバー
- `appsscript.json`: Apps Script マニフェスト

## 使い方

Apps Script 側の最新を取り込む場合:

```bash
clasp pull
```

ローカルの変更を Apps Script 側へ反映する場合:

```bash
clasp push
```

GitHub へ履歴を保存する場合:

```bash
git add .
git commit -m "変更内容"
git push
```

## 運用メモ

- Apps Script エディタで直接編集した場合は、作業前に `clasp pull` で同期する
- ローカルで編集した場合は、`clasp push` と `git commit` / `git push` をセットで行う
