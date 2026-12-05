# 實際報價單批次測試

用 Playwright 把一整個資料夾的報價單 PDF 逐份丟進動支單系統，自動完成「上傳 → 解析 → 產生 Excel」，再檢查結果。改了 `js/pdf-parser.js` 或 `js/excel-generator.js` 之後跑一次，就能知道有沒有把原本會的格式改壞。

> 報價單 PDF 與測試結果（`out/`）含廠商與金額資料，**不放進 Git**，只留在本機。

## 第一次使用

```powershell
cd H:\Budget\tools\quote-test
npm install
npx playwright install chromium
```

另外需要 Python 3.12 與 `openpyxl`（`py -3.12 -m pip install openpyxl`）。

## 跑測試

| 要測哪裡 | 指令 |
|---|---|
| 正式站（預設） | `npm test` |
| 本機（先開 `python run.py`） | `npm run test:local` |
| 本機，但走和正式站一樣的 JSZip 產生方式 | `npm run test:static` |
| 只測檔名符合的幾份 | `node run-tests.js https://cagoooo.github.io/budget/ "承星\|振元"` |

報價單資料夾預設是 `D:\00資訊組2020\報價單`（含子資料夾），要換就先設 `$env:QUOTE_DIR = "其他資料夾"`。

## 看結果

```powershell
npm run analyze
```

- 列出「有狀況」的報價單：解析不到品項、品項合計 ≠ 報價總額、數量或單價空白、Excel 檔損壞或欄位不一致等。
- 若有基準檔，再列出這次和基準**不一樣**的報價單（變好或變壞都會列，逐份看過）。
- 確認這次結果沒問題後，存成新基準：`py -3.12 analyze.py --save-baseline`

輸出檔都在 `out/`：`results.json`（每份的解析結果）、`xlsx/`（產出的 Excel）、`shot/`（失敗時的畫面截圖）。

## 2026-12-05 基準（v1.5.2，81 份）

- 完全正確 61 份；品項正確但缺廠商或總額 5 份
- 純掃描圖片版 8 份解析不到品項（瀏覽器內 OCR 讀不出表格數字，需手動輸入）
- 非報價單（匯款資料、存摺）或有密碼保護 7 份
