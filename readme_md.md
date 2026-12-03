# 🚆 台鐵即時車班查詢與報表匯出工具（Colorful 版）

一款以 **純函式架構（無 `class` 設計）** 打造的 Python Tkinter 桌面應用程式，可即時查詢台灣鐵路（TRA）車班時刻表、依特定車種即時過濾、勾選欲搭乘的列車，並一鍵匯出自動適配欄寬的 `CSV報表_時間戳記.xlsx`（同時保留防亂碼 `utf-8-sig` CSV 備份），匯出完成後還會自動開啟 `output/` 資料夾。

---

## ✨ 主要功能特色

* **自動站點偵測與備援機制**：啟動時自動連線台鐵官網抓取常用站點字典（站名對應官方站點代碼），支援「⇄ 互換」起訖站、乘車日期與查詢時段區間設定；若連線逾時亦內建常用站點備援清單。
* **雙模網頁解析引擎**：同時相容台鐵傳統表格版（`itinerary-controls` / `trip-column`）與手機卡片版（`bk_3_list columns`）回傳結構，確保班次完整擷取。
* **即時車種篩選**：支援「全部車種」、「自強號（含3000/普悠瑪/太魯閣）」、「自強」、「普悠瑪」、「太魯閣」、「莒光」、「區間車（含區間快）」、「區間快」、「區間」等即時過濾，切換條件無需重新發送網路請求。
* **車班勾選與 Colorful 高對比介面**：交錯斑馬紋列表搭配彩色欄位標示（車種/車次深藍、票價翡翠綠、備註琥珀色），支援逐筆勾選、**全選車班** 與 **取消全選**。
* **一鍵匯出 Excel / CSV 與自動開啟 `output` 資料夾**：
  * 固定輸出至執行檔所在目錄下的 `output/` 資料夾（`Path(__file__).resolve().parent / "output"`）。
  * 同時產出 `CSV報表_YYYYMMDD_HHMMSS.xlsx`（自動計算中英文字元顯示寬度並調整欄寬）與 `CSV報表_YYYYMMDD_HHMMSS.csv`（`utf-8-sig` 編碼，Windows Excel 開啟不亂碼）。
  * 預設勾選「匯出後自動開啟 output 資料夾」，轉檔完成立即彈出資料夾方便檢視。

---

## 🛠️ 專案結構與環境需求

### 檔案清單
```text
project_folder/
├── train_gui_app.py   # Tkinter 圖形化主程式（查詢、車種篩選、匯出報表）
├── tools.py           # 網路請求與 BeautifulSoup 解析工具模組（get_soup）
├── README.md          # 專案說明文件
└── output/            # 匯出報表自動存放目錄（執行匯出時自動建立）
```

### 環境與套件安裝
* **Python**：建議 Python 3.8 以上版本
* **必要套件**：`requests`、`beautifulsoup4`、`lxml`、`pandas`、`openpyxl`、`urllib3`

```bash
pip install requests beautifulsoup4 lxml pandas openpyxl urllib3
```

---

## 🚀 操作步驟

1. 確認 `train_gui_app.py` 與 `tools.py` 位於**同一個資料夾**。
2. 在終端機執行主程式：
   ```bash
   python train_gui_app.py
   ```
3. 選擇 **出發站**、**到達站**、**乘車日期** 與 **查詢時段**，點擊 **「🔍 查詢即時車班」**。
4. 可透過 **「篩選車種」** 下拉選單快速過濾特定車種，並勾選欲匯出的列車班次。
5. 點擊右下角 **「📊 匯出 CSV報表_時間戳記.xlsx」**，即可在自動開啟的 `output/` 資料夾中取得 Excel 與 CSV 報表。