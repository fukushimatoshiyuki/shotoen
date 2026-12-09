# tools

チーム共有のレベニューコントロール表（Claude Sheets）を作るためのスクリプトです。データファイルはリポジトリに入れません。

```bash
node tools/rc_export.js out.json （TLのCSV・InventoryData・PriceData…）
python3 tools/rc_sheet.py out.json rc.xlsx
```

- `rc_export.js`：`app/index.html` をヘッドレスブラウザで開いてデータを取り込み、レベニューコントロールの計算結果（日別・室タイプ別の推奨ランク）をJSONに書き出します（Playwrightが必要）
- `rc_sheet.py`：そのJSONから「ランク変更」「日別の状況」「販促が必要な日」「更新履歴」「使い方」のシートを持つxlsxを作ります（openpyxlが必要）
