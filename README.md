# 院內感染統計自動彙總工具 (Nosocomial Infection Report Automation)

本工具用於批次處理每年／不同院區（如全院、各分院、兒童院區等）的醫院原始感染監測 Excel 報表，自動進行資料清理、菌種合併、抗藥性分類與感染率計算，並產出標準化的 10 個工作表彙總檔。

## 目錄結構

- `app.py`：**Streamlit 網頁版**，直接共用 `config.py` 與 `run_report.py`，可部署至 Streamlit Community Cloud 或本機 `streamlit run app.py`。
- `index.html`：**純前端網頁版**（免安裝 Python，雙擊即可在瀏覽器開啟，或部署至 GitHub Pages），支援拖曳上傳多份 `.xlsx`、即時圖表預覽與一鍵匯出 10 個工作表。
- `rules.js`：純前端網頁版業務規則設定檔（與 `config.py` 同步）。
- `run_report.py`：Python CLI 主程式，自動掃描 `raw_data/` 並依表頭關鍵字分流處理與匯出。
- `config.py`：Python 版業務規則設定檔（菌種合併、抗藥性關鍵字、BSI/UTI/SSI/LRI 獨立清單、ICU 病房判斷），方便日後維護與 Git 版本控管。
- `requirements.txt`：Python 相依套件（`pandas`、`openpyxl`、`streamlit`）。
- `.gitignore`：自動排除 `raw_data/`、`output/` 與所有 `*.xlsx` 檔案，確保醫院真實數據不會被上傳至 GitHub。

## 方式一：Streamlit 雲端 / 本機網頁版

1. **部署至 Streamlit Community Cloud**（免費、與 GitHub 連動）：
   - 將程式碼 push 至 GitHub 後，登入 [share.streamlit.io](https://share.streamlit.io/)。
   - 點擊 **New app** → 選擇 Repository `way10101/nosocomial-infection`、Branch `main`、Main file path 填 `app.py` → 點擊 **Deploy**。
2. **本機執行**：
   ```bash
   pip install -r requirements.txt
   streamlit run app.py
   ```

## 方式二：純前端網頁版（免安裝任何環境）

1. 直接用瀏覽器（Chrome / Edge）雙擊開啟 `index.html`（或開啟 GitHub Pages 網址）。
2. 將不同院區或月份的原始 `.xlsx` 檔案拖曳至上傳區。
3. 確認院區名稱與年度後，即可在網頁上即時預覽 10 個分頁與柱狀圖，並點擊 **「下載統計彙總 (.xlsx)」**。
> 🔒 所有資料皆在您的本機瀏覽器內運算，不會上傳至任何伺服器。

## 方式三：Python 本機批次版（相容 Windows Anaconda）

1. **安裝相依套件**（首次執行時）：
   ```bash
   pip install -r requirements.txt
   ```

2. **放入原始 Excel 報表**：
   將欲統計之院區／年度的原始 `.xlsx` 檔案（菌種分佈報表與科別／病房報表）放入 `./raw_data/` 資料夾內。

3. **執行彙總程式**：
   ```bash
   python run_report.py
   ```
   程式會自動輸出至 `./output/統計彙總.xlsx`。

4. **進階參數（多院區／多年度切換）**：
   ```bash
   python run_report.py --input-dir raw_data_branch --output output/分院_統計彙總.xlsx --campus A院區 --year 2025
   ```
   - `--input-dir`：指定原始報表資料夾（預設 `raw_data`）
   - `--output`：指定輸出檔案路徑（預設 `output/統計彙總.xlsx`）
   - `--campus`：手動指定院區名稱（未指定時自動從來源表頭擷取）
   - `--year`：手動指定統計年度（未指定時自動從來源表頭擷取）

## 資料清理與防呆機制

- **自動分流**：依表頭欄位自動識別「菌種報表」（含 `細菌名稱`）與「病房報表」（含 `病房` 與 `佔床日數`）。
- **`eCIM` 右偏自動校準**：若 `Unnamed: 3` 欄含 `eCIM` 字樣，自動將後方 `數量` 與 13 個感染部位向左校準 1 欄。
- **排除無效列**：自動略過 `小計`、`合計` 與空白尾列（同時利用 `小計` 區段自動標記細菌大類）。
- **單一菌種完全合併**：`單一菌種23頁_合併總數` 與 `菌種合併明細` 皆不拆分一般菌株與 CR/MDR/VR/MRSA，直接依菌種加總。

## 規則修改紀錄區 (Changelog)

| 日期 | 修改者 | 修改內容說明 |
| :--- | :--- | :--- |
| 2026-12-18 | Initial | 建立初版：對齊 `v8` 範本 10 個工作表結構、eCIM 防呆、AB+AN+AP+ABC+AS 合併與四大部位獨立清單。 |
| 2026-12-19 | Feature | 新增內建「上傳資料品質健檢與除錯模組」（支援 CLI / Streamlit / 純前端網頁版）：自動偵測新型欄位跑版、單列／小計／合計驗算、數值異常、未命中抗藥命名、分母為零與跨院區／跨年度混用提醒。 |
