# 動支及黏存單自動產生系統

> 桃園市龍潭區石門國民小學 — 開源行政工具　　![版本](https://img.shields.io/badge/版本-v1.5.2-blue) ![授權](https://img.shields.io/badge/授權-MIT-green)
>
> Made with 💝 by [阿凱老師](https://cagoooo.github.io/Akai/)

🌐 **線上使用：[動支及黏存單自動產生系統](https://cagoooo.github.io/budget/)**

> 📌 **目前版本：v1.5.2**（版本管理自 2026-09-06 起，依據 `version.json`）

上傳廠商報價單 PDF，自動解析品項，一鍵產出格式完整的動支及黏存單 Excel 檔案。

---

## 功能特色

- **PDF 自動解析**：拖曳或點選上傳廠商報價單 PDF，自動辨識品名規格、數量、單價
- **多行品名合併**：正確處理跨行的商品名稱（如含型號的耗材品名）
- **格式完整保留**：兩種模式均完整保留原始欄寬、列高、框線、合併儲存格
- **公式自動計算**：金額、合計、民國年份、用途說明等欄位均保留原始 Excel 公式
- **雙模式運作**：本地 Python 伺服器（格式最完整）＋ GitHub Pages 靜態模式（免安裝）
- **支援兩種表單類型**：預算內 / 代收代辦
- **RWD 響應式設計**：桌機、平板（768px）、手機（375px）均可正常操作
- **隱私安全**：所有資料僅在瀏覽器端或本機處理，不上傳任何伺服器

---

## 快速開始

### 方式一：GitHub Pages 靜態模式（免安裝）

直接開啟部署好的 GitHub Pages 網址即可使用。無需安裝任何軟體。

> 靜態模式使用 **JSZip 直接修補原始 XML**，格式與本地模式相同，完整保留所有欄寬、框線、合併儲存格與公式。

### 方式二：本地 Python 伺服器模式（格式最完整）

**需求**
- Python 3.8 以上
- openpyxl（首次啟動會自動安裝）

**步驟**

```bash
# 1. 進入專案資料夾
cd Budget

# 2. 啟動伺服器
python run.py

# 3. 瀏覽器會自動開啟 http://localhost:8000
```

啟動後畫面右上角會顯示綠色「本地模式｜格式完整保留」徽章，代表完整格式輸出模式已啟用。

---

## 使用流程

```
步驟 1  →  步驟 2  →  步驟 3  →  步驟 4
上傳 PDF    確認品項    填寫資訊    下載 Excel
```

### 步驟 1：上傳報價單 PDF

將廠商報價單 PDF 拖曳至上傳區，或點選「選擇檔案」按鈕。

系統支援常見的廠商報價單格式，自動辨識包含以下欄位的表格：
- 品名及規格（含跨行商品名稱）
- 數量
- 單價

### 步驟 2：確認解析結果

系統解析完成後，顯示可編輯的品項表格。

- **直接點選**表格中的文字即可修改
- **新增品項**按鈕可手動增加未解析到的品項
- **刪除按鈕**可移除不需要的列
- 最多支援 **8 筆品項**（超過部分不會填入 Excel）

### 步驟 3：填寫動支單資訊

| 欄位 | 說明 |
|------|------|
| 表單類型 | 選擇「預算內」或「代收代辦」 |
| 單位別 | 選擇申請單位（總務處、教務處⋯） |
| 用途說明 | 填寫採購用途（會自動填入 Excel 對應欄位） |
| 日期 | 填寫民國年月日（年份預設帶入當年） |
| 預算科目 | 選擇一級科目後可選對應二級科目 |

### 步驟 4：產生並下載

點選「產生並下載 Excel 檔案」按鈕，瀏覽器自動下載填寫完成的 `動支及黏存單_*.xlsx` 檔案。

---

## 專案結構

```
Budget/
├── index.html              # 主頁面（4 步驟 UI 流程）
├── run.py                  # 本地 Python 伺服器（ThreadedHTTPServer）
├── fill_excel.py           # openpyxl 格式保留填寫腳本
├── favicon.svg             # 網站圖示（現代瀏覽器）
├── apple-touch-icon.png    # iOS 主畫面圖示（180×180）
├── og-image.png            # 社群分享預覽圖（1200×630）
├── css/
│   └── style.css           # 完整 RWD 樣式
├── js/
│   ├── app.js              # 主應用程式邏輯
│   ├── pdf-parser.js       # PDF.js 座標式解析模組
│   └── excel-generator.js  # 雙模式 Excel 產生模組（JSZip + Python）
└── template/
    └── template.xlsx       # 原始動支及黏存單範本（含預算內、代收代辦兩個工作表）
```

---

### 實際報價單批次測試

`tools/quote-test/` 可用 Playwright 把一整個資料夾的報價單 PDF 自動跑過「上傳 → 解析 → 產生 Excel」，並與上次的基準比對，改解析程式後用來檢查有沒有改壞。用法見 [tools/quote-test/README.md](tools/quote-test/README.md)。

## 雙模式說明

| 功能 | 本地 Python 模式 | GitHub Pages 靜態模式 |
|------|:--------------:|:-------------------:|
| 欄寬、列高保留 | ✅ 完整 | ✅ 完整 |
| 框線保留 | ✅ 完整 | ✅ 完整 |
| 合併儲存格 | ✅ 完整 | ✅ 完整 |
| 公式保留 | ✅ | ✅ |
| 免安裝 | ❌ 需 Python | ✅ |
| 啟動方式 | `python run.py` | 直接開啟網址 |
| 模式徽章顏色 | 綠色 | 黃色 |

---

## 版本更新記錄

| 版本 | 日期 | 內容 |
|------|------|------|
| v1.5.2 | 2026-12-05 | 修正靜態模式（GitHub Pages）品名或用途含「$」（如 NT$、$1,200）時產出的 Excel 損壞無法開啟 |
| v1.5.1 | 2026-12-05 | 以 81 份實際報價單做 Playwright 批次測試後修正解析：逐字分開的 PDF（振元、全威）可正確辨識；支援「1 台」數量格式、「數 量」表頭、折扣負號、「總價(含稅)」等合計寫法；排除電話／Email 等頁腳雜訊；修正掃描版 OCR 引擎版本錯誤（v4→v5）並改為嚴格比對；密碼保護 PDF 顯示明確提示 |
| v1.5.0 | 2026-12-05 | 代收代辦二級科目補齊（7 個一級、485 筆子目，依會計室 1151130 子目表）；新增一級「離職儲金」；子目資料獨立為 `js/agency-items.js`，會計室更新後執行 `py -3.12 tools/update_agency_items.py` 即可重新產生 |
| v1.4.0 | 2026-03-23 | 掃描版 PDF OCR 支援（Tesseract.js，按需載入）；超過 8 筆品項 UI 警告；LocalStorage 記憶上次填寫的單位別、表單類型、預算科目 |
| v1.3.0 | 2026-03-23 | 靜態模式改用 JSZip 直接修補 XML，根除 ExcelJS 產出 XML 損壞問題；加入版權 footer |
| v1.2.0 | 2026-03-22 | 靜態模式升級為 ExcelJS；新增 favicon、OG 社群分享圖；完整說明文件 |
| v1.1.0 | 2026-03-22 | 加入本地 Python 模式（openpyxl）；修正 Excel 開啟時顯示空白問題 |
| v1.0.0 | 2026-03-21 | 初始發布：PDF 解析、雙模式 Excel 產生、RWD 介面 |

---

## 部署到 GitHub Pages

### 第一次部署

```bash
# 1. 在 GitHub 建立新 Repository（例如：budget）

# 2. 初始化並推送
git init
git add .
git commit -m "init: 動支及黏存單自動產生系統"
git remote add origin https://github.com/你的帳號/budget.git
git push -u origin main

# 3. 在 GitHub Repository 設定頁面
#    Settings → Pages → Source → Deploy from a branch → main / (root)
#    儲存後等待約 1-2 分鐘部署完成
```

### 後續更新

```bash
git add .
git commit -m "update: 說明更新內容"
git push
```

---

## 技術說明

| 技術 | 版本 | 用途 |
|------|------|------|
| PDF.js | 3.11.174 | PDF 文字座標擷取 |
| Tesseract.js | 4.x | 掃描版 PDF OCR 辨識（按需載入，支援繁中）|
| JSZip | 3.10.1 | 靜態模式 xlsx ZIP 結構直接修補 |
| openpyxl | 最新版 | 本地模式 Excel 格式保留填寫 |
| Python | 3.8+ | 本地 HTTP 伺服器（ThreadedHTTPServer）|
| Noto Sans TC | Google Fonts | 繁體中文字型 |

---

## 常見問題

**Q：解析結果不正確，怎麼辦？**
A：可在步驟 2 直接點選表格中的儲存格手動修改，或刪除/新增品項列。

**Q：PDF 解析失敗或品項為空？**
A：部分 PDF 以圖片方式儲存（掃描件）無法解析文字。請確認 PDF 可以正常選取文字。

**Q：下載的 Excel 出現「修復」對話框？**
A：請按 Ctrl+Shift+R 強制重新整理頁面，確保載入最新版本（v1.3.0 已根除此問題）。

**Q：可以用在其他學校嗎？**
A：可以。修改 `template/template.xlsx`（換成你們的範本），並調整 `fill_excel.py` 中的欄位對應設定即可。

**Q：資料會上傳到哪裡嗎？**
A：不會。所有 PDF 解析與 Excel 產生均在本機（本地模式）或瀏覽器端（靜態模式）完成，不傳送任何資料到外部伺服器。

---

## 授權

MIT License — 開源免費，歡迎修改與再利用。

Made with 💝 by [阿凱老師](https://cagoooo.github.io/Akai/)

---

*桃園市龍潭區石門國民小學 行政工具專案*

---

<!-- BEGIN:PROJECT_GUIDE -->
## 專案導覽

動支及黏存單自動產生系統

- 專案定位：校務／行政流程數位化專案
- Repository：`cagoooo/budget`
- 可見性：公開
- 主要技術：JavaScript
- 線上入口：<https://cagoooo.github.io/budget/>

### 可以怎麼應用

- 把紙本、試算表或人工通知流程轉成可追蹤的線上作業
- 依不同學校的欄位、角色與簽核方式進行客製化
- 作為校務系統、資料同步或自動通知整合的參考實作

這些是依目前專案定位整理的延伸方向，不代表所有情境都已內建完成；實作前請先確認現有功能與資料格式。

### 技術與專案結構

- `README.md`
- `apple-touch-icon.png`
- `index.html`

檔案結構會隨版本演進；若本節與程式碼不一致，以目前預設分支的原始碼為準。

### 本機執行

這是可直接由瀏覽器載入的靜態網站。可用任一靜態檔案伺服器預覽，例如：
```bash
python -m http.server 8000
```
接著開啟 `http://localhost:8000`。請避免直接以 `file://` 測試需要模組、請求或 Service Worker 的功能。

### 給 AI Agent 的接手指南

1. 先閱讀本 README、`AGENTS.md`（若有）、套件腳本與部署設定。
2. 先畫出角色、資料流、權限與外部服務，再修改表單或資料結構。
3. 不得提交學生個資、憑證、API 金鑰或正式環境匯出資料。
4. 涉及 schema、驗證、權限或通知時，同步檢查前後端與部署設定。
5. 不要捏造尚未存在的功能；README 與實作有落差時，應同時更新文件。
6. 提交前只納入本次任務檔案，並記錄實際執行過的驗證。

### 安全與資料注意事項

- 不要提交 `.env`、服務帳號、API 金鑰、token、學生個資或正式環境匯出資料。
- 使用 Firebase、Supabase、Google API 或其他雲端服務時，請建立自己的測試專案並套用最小權限。
- 若要公開衍生作品，請先確認程式碼、圖片、音訊、字型與教材內容的授權。

### 貢獻與客製化

歡迎依教學現場、活動或工作流程需求進行 fork／客製化。建議在變更說明中交代使用情境、主要修改、測試方式，以及是否影響資料格式或部署設定。
<!-- END:PROJECT_GUIDE -->

<!-- akai-edu-tools:backlink -->

---

## 🔗 阿凱老師教育工具集

這個專案是[阿凱老師教育工具集](https://cagoooo.github.io/Akai/)的 **#72 動支及黏存單自動產生系統**，由桃園市龍潭區石門國民小學阿凱老師開發。

- 工具介紹頁：[https://cagoooo.github.io/Akai/tool/72/](https://cagoooo.github.io/Akai/tool/72/)
- 線上使用：[https://cagoooo.github.io/budget/](https://cagoooo.github.io/budget/)
- 教學情境文章：[https://cagoooo.github.io/Akai/blog/expense-voucher-72-auto-generator/](https://cagoooo.github.io/Akai/blog/expense-voucher-72-auto-generator/)
- 全部工具（上百個教育工具與原始碼）：[https://cagoooo.github.io/Akai/](https://cagoooo.github.io/Akai/)

想改造成自己的版本？到上面的教學情境文章，按左下角「複製 AI 開發提示詞」，貼給 ChatGPT、Claude、Gemini 等 AI 助手，就能參考這份原始碼開始規劃。
