# tw-receipts：台灣發票報帳整理（Claude Code skill）

把一個資料夾裡的發票照片、財政部載具 CSV、收據 PDF，整理成報帳表：

- 日期、店家、統編、品項、金額、類別（交通、餐費、設備…）
- 分成「可報公帳」（買方統編是你公司）、「一般收據」、「需人工確認」（統編檢查碼錯、作廢、重複）
- 統編檢查碼照財政部 2023 新制驗證
- 輸出 `報帳明細.xlsx`（4 個分頁）和一頁 `摘要.html`

## 安裝

```bash
git clone https://github.com/Charonyuu/tw-receipts ~/.claude/skills/tw-receipts
```

PDF 需要 `pdftotext`（macOS：`brew install poppler`）。腳本只用 Python 標準庫。

## 使用

在 Claude Code 裡打 `/tw-receipts`，或說「幫我整理這個資料夾的發票」，給它資料夾路徑。

- CSV、PDF 由 `scripts/extract.py` 在本機解析；照片由 Claude 讀取。
- 想先試試看：`fixtures/inbox/` 有假發票（`fixtures/make_fixtures.py` 產生）。

## 測試

```bash
python3 -m unittest discover -s tests
```

## 授權

MIT
