# 🚆 台鐵即時車班查詢與報表匯出工具（Colorful 版）

一款以 **純函式架構（無 `class` 設計）** 打造的 Python Tkinter 桌面應用程式，可即時查詢台灣鐵路（TRA）班次、依特定車種即時過濾、勾選欲搭乘的車班，並一鍵匯出自動適配欄寬的 `CSV報表_時間戳記.xlsx`（同時保留防亂碼 `utf-8-sig` CSV 備份），匯出後亦可自動開啟 `output/` 資料夾[cite: 4, 8, 11]。

## 🖥️ 介面預覽

![台鐵即時車班查詢系統介面預覽](screenshot/train_pic_01.png)


## ✨ 主要功能特色

* **站點載入與查詢條件設定**：啟動時連線台鐵頁面取得常用站點字典（站名對應站點代碼），支援「⇄ 互換」起訖站、自訂乘車日期與查詢時段；若連線逾時則提供常用站點備援清單[cite: 4, 8, 11]。
* **表格與卡片雙模解析**：在 `get_train_data()` 中偵測回應版型，支援傳統表格版（`table.itinerary-controls` / `tr.trip-column`）與卡片版（`div.bk_3_list.columns`）自動切換解析[cite: 4, 11]。
* **即時車種篩選**：支援依車種條件即時過濾查詢結果，切換篩選條件無需重新發送網路請求。
* **車班勾選與 Colorful 高對比介面**：交錯斑馬紋列表搭配彩色欄位字色與滑鼠懸停變色按鈕，支援逐筆勾選、全選與取消全選。
* **一鍵匯出報表與自動開啟 `output` 資料夾**：
  * 固定輸出至程式所在目錄下的 `output/` 資料夾（`Path(__file__).resolve().parent / "output"`）。
  * 匯出 `CSV報表_YYYYMMDD_HHMMSS.xlsx`（依中英文字元估算並自動調整欄寬）與 `CSV報表_YYYYMMDD_HHMMSS.csv`（`utf-8-sig` 編碼）[cite: 4, 8]。
  * 支援匯出完成後自動開啟 `output/` 資料夾[cite: 8]。

## 📁 專案目錄結構

```text
train_gui_app/
├── 螢幕截圖/
│   └── train_pic_01.png   # 介面截圖
├── .gitignore             # Git 忽略設定
├── readme_md.md           # 專案說明文件
├── train_gui_app_v1.py    # Tkinter 圖形化主程式
├── tools.py               # 網頁請求與 BeautifulSoup 解析工具（get_soup）
└── output/                # 匯出報表存放目錄（執行匯出時自動建立）
```

## 🛠️ 環境與套件安裝

* **Python**：建議 Python 3.8 以上版本[cite: 8]
* **必要套件**：`requests`、`beautifulsoup4`、`lxml`、`pandas`、`openpyxl`、`urllib3`[cite: 4, 5, 8]

```bash
pip install requests beautifulsoup4 lxml pandas openpyxl urllib3
3. 選擇 **出發站**、**到達站**、**乘車日期** 與 **查詢時段**，點擊 **「🔍 查詢即時車班」**。
4. 可透過 **「篩選車種」** 下拉選單快速過濾特定車種，並勾選欲匯出的列車班次。
5. 點擊右下角 **「📊 匯出 CSV報表_時間戳記.xlsx」**，即可在自動開啟的 `output/` 資料夾中取得 Excel 與 CSV 報表。
