import datetime
import os
from pathlib import Path
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import requests
from bs4 import BeautifulSoup
from tools import get_soup


# ==========================================
# 1. 台鐵網站查詢與雙模解析函式
# ==========================================
def get_stations():
    """取得台鐵熱門/常用站點字典（站名 -> 站點代碼）"""
    url = "https://www.trc.com.tw/tra-tip-web/tip"
    try:
        soup = get_soup(url)
        if not soup:
            return {}
        city_hot = soup.find(id="cityHot")
        if not city_hot:
            return {}
        lis = city_hot.find_all("li")
        stations = {}
        for li in lis:
            btn = li.find("button")
            name = li.text.strip()
            code = btn.get("title") if btn else None
            if name and code:
                stations[name] = code
        return stations
    except Exception as e:
        print(f"取得站點錯誤：{e}")
        return {}


def parse_table_format(soup):
    """解析傳統表格版（trip-column），保留完整車次/車種文字"""
    table = soup.find("table", class_="itinerary-controls")
    if not table:
        return []
    trs = table.find_all("tr", class_="trip-column")
    datas = []
    for tr in trs:
        tds = [td.text.strip() for td in tr.find_all("td")]
        if len(tds) < 4:
            continue
        # 將多行空白整理為單行（例如 "自強(3000) 111"）方便顯示與篩選車種
        train_info = " ".join(tds[0].split())
        start_time = tds[1] if len(tds) > 1 else ""
        end_time = tds[2] if len(tds) > 2 else ""
        duration = tds[3] if len(tds) > 3 else ""
        price = tds[-4] if len(tds) >= 4 else ""
        remark = tds[-1] if len(tds) >= 1 else ""
        datas.append([train_info, start_time, end_time, duration, price, remark])
    return datas


def parse_card_format(soup):
    """解析卡片區塊版（bk_3_list columns）"""
    cards = soup.find_all("div", class_="bk_3_list columns")
    datas = []
    for card in cards:
        a_tag = card.find("a")
        train_info = " ".join(a_tag.text.split()) if a_tag else "未知"
        spans = [span.text.strip() for span in card.find_all("div", class_="bk_3bg2")]
        start_time = spans[1] if len(spans) > 1 else ""
        end_time = spans[2] if len(spans) > 2 else ""
        price = spans[5] if len(spans) > 5 else ""
        datas.append([train_info, start_time, end_time, "", price, ""])
    return datas


def get_train_data(start_station, end_station, ride_date, start_time, end_time):
    """查詢台鐵車班時刻表，支援表格版與卡片版自動切換"""
    api_url = "https://www.trc.com.tw/tra-tip-web/tip/tip001/tip112/querybytime"
    data = {
        "_csrf": "cf033b70-fa2a-4b7a-b166-457cbb5df837",
        "startStation": start_station,
        "endStation": end_station,
        "transfer": "ONE",
        "rideDate": ride_date,
        "startOrEndTime": "true",
        "startTime": start_time,
        "endTime": end_time,
        "trainTypeList": "ALL",
        "queryClassification": "NORMAL",
        "query": "",
    }
    try:
        resp = requests.post(api_url, data=data, timeout=12)
        soup = BeautifulSoup(resp.text, "lxml")
        if soup.find("table", class_="itinerary-controls"):
            return parse_table_format(soup)
        return parse_card_format(soup)
    except Exception as e:
        print(f"查詢車班錯誤：{e}")
        return []


# ==========================================
# 2. 報表匯出、自動適配欄寬與開啟目錄函式
# ==========================================
def get_output_dir():
    """取得程式所在目錄下的 output 資料夾（不存在則自動建立）"""
    base_dir = Path(__file__).resolve().parent
    out_dir = base_dir / "output"
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def open_folder_in_os(folder_path):
    """跨平台自動開啟 output 資料夾"""
    target = str(Path(folder_path).resolve())
    try:
        if sys.platform.startswith("win"):
            os.startfile(target)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", target])
        else:
            subprocess.Popen(["xdg-open", target])
    except Exception as e:
        print(f"自動開啟資料夾失敗：{e}")


def calc_display_width(text):
    """計算字串在 Excel 中的近似顯示寬度（中文字算 2，英數符號算 1）"""
    if text is None:
        return 0
    width = 0
    for ch in str(text):
        width += 2 if ord(ch) > 127 else 1
    return width


def get_excel_col_letter(idx):
    """將 0 開始的欄位索引轉成 Excel 欄名"""
    letters = ""
    while True:
        idx, rem = divmod(idx, 26)
        letters = chr(65 + rem) + letters
        if idx == 0:
            break
        idx -= 1
    return letters


def auto_fit_column_width(worksheet, df, padding=3, max_width=50):
    """自動適配工作表各欄寬度"""
    for col_idx, col_name in enumerate(df.columns):
        max_len = calc_display_width(col_name)
        for val in df[col_name].fillna(""):
            val_len = calc_display_width(val)
            if val_len > max_len:
                max_len = val_len
        final_width = min(max_len + padding, max_width)
        col_letter = get_excel_col_letter(col_idx)
        worksheet.column_dimensions[col_letter].width = max(final_width, 10)


def export_selected_trains(selected_rows, start_name, end_name, ride_date):
    """將勾選的車班匯出為 CSV報表_時間戳記.xlsx（並同步儲存 utf-8-sig CSV）"""
    out_dir = get_output_dir()
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    columns = ["乘車日期", "出發站", "到達站", "車種/車次", "出發時間", "抵達時間", "行駛時間", "票價", "備註"]
    records = [
        [ride_date, start_name, end_name] + row
        for row in selected_rows
    ]
    df = pd.DataFrame(records, columns=columns)

    excel_path = out_dir / f"CSV報表_{timestamp}.xlsx"
    csv_path = out_dir / f"CSV報表_{timestamp}.csv"

    # 同步匯出防亂碼 CSV（utf-8-sig）與自動適配欄寬的 Excel
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")

    sheet_name = f"{start_name}到{end_name}"[:31]
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        worksheet = writer.sheets[sheet_name]
        auto_fit_column_width(worksheet, df)

    return excel_path, csv_path


# ==========================================
# 3. 介面元件輔助與互動操作函式
# ==========================================
def make_button(parent, text, bg, hover_bg, fg="#FFFFFF", command=None, font_size=10, padx=12, pady=5):
    """建立高對比且支援滑鼠懸停變色的按鈕"""
    btn = tk.Button(
        parent,
        text=text,
        bg=bg,
        fg=fg,
        activebackground=hover_bg,
        activeforeground=fg,
        font=("Microsoft JhengHei", font_size, "bold"),
        relief="flat",
        bd=0,
        cursor="hand2",
        padx=padx,
        pady=pady,
        command=command,
    )
    btn.bind("<Enter>", lambda e: btn.config(bg=hover_bg, fg=fg))
    btn.bind("<Leave>", lambda e: btn.config(bg=bg, fg=fg))
    return btn


def load_station_options():
    """載入台鐵常用站點至下拉選單"""
    global stations_map
    update_status("正在連線載入台鐵站點清單...", color="#1D4ED8")
    root.update_idletasks()

    stations_map = get_stations()
    if not stations_map:
        stations_map = {
            "臺北": "1000-臺北",
            "板橋": "1020-板橋",
            "桃園": "1080-桃園",
            "中壢": "1100-中壢",
            "新竹": "1210-新竹",
            "臺中": "3300-臺中",
            "嘉義": "4080-嘉義",
            "臺南": "4220-臺南",
            "新左營": "4340-新左營",
            "高雄": "4400-高雄",
            "花蓮": "7000-花蓮",
            "臺東": "6000-臺東",
        }
        update_status("站點連線逾時，已載入常用站點備援清單", color="#B45309")
    else:
        update_status(f"已載入 {len(stations_map)} 個台鐵站點", color="#047857")

    station_names = list(stations_map.keys())
    combo_start["values"] = station_names
    combo_end["values"] = station_names

    if "臺北" in station_names:
        combo_start.set("臺北")
    elif station_names:
        combo_start.current(0)

    if "新左營" in station_names:
        combo_end.set("新左營")
    elif len(station_names) > 1:
        combo_end.current(1)


def swap_stations():
    """起訖站快速互換"""
    s = combo_start.get()
    e = combo_end.get()
    combo_start.set(e)
    combo_end.set(s)


def clear_train_list():
    """清空車班勾選清單"""
    for widget in frame_list_inner.winfo_children():
        widget.destroy()
    train_items.clear()


def match_train_type(row, selected_filter):
    """依據選擇的車種條件過濾單筆車班"""
    if selected_filter == "全部車種":
        return True
    train_text = row[0]
    if selected_filter == "區間車（含區間快）":
        return "區間" in train_text
    if selected_filter == "自強號（含3000/普悠瑪/太魯閣）":
        return any(k in train_text for k in ("自強", "普悠瑪", "太魯閣"))
    return selected_filter in train_text


def render_filtered_trains(event=None):
    """依目前車種篩選條件重新渲染車班清單（無需重新發送網路請求）"""
    clear_train_list()
    selected_filter = combo_train_type.get()

    if not all_fetched_rows:
        tk.Label(
            frame_list_inner,
            text="請先設定條件並點擊「🔍 查詢即時車班」。",
            font=("Microsoft JhengHei", 10),
            bg="#FFFFFF",
            fg="#64748B",
        ).pack(anchor="w", padx=12, pady=15)
        return

    filtered_rows = [r for r in all_fetched_rows if match_train_type(r, selected_filter)]

    if not filtered_rows:
        tk.Label(
            frame_list_inner,
            text=f"目前條件下找不到「{selected_filter}」的車班，請切換其他車種檢視。",
            font=("Microsoft JhengHei", 10),
            bg="#FFFFFF",
            fg="#B45309",
        ).pack(anchor="w", padx=12, pady=15)
        update_status(f"篩選「{selected_filter}」：共 0 班符合", color="#B45309")
        return

    for idx, row in enumerate(filtered_rows):
        row_bg = "#F8FAFC" if idx % 2 == 1 else "#FFFFFF"
        var = tk.BooleanVar(value=True)

        row_frame = tk.Frame(frame_list_inner, bg=row_bg, pady=3)
        row_frame.pack(fill="x", padx=4, pady=1)

        chk = tk.Checkbutton(
            row_frame,
            variable=var,
            bg=row_bg,
            activebackground="#EFF6FF",
            selectcolor="#DBEAFE",
            cursor="hand2",
        )
        chk.pack(side="left", padx=(6, 4))

        # 欄位：車種/車次、出發、抵達、行駛時間、票價、備註
        col_widths = [35, 9, 9, 11, 9, 20]
        col_colors = ["#1E3A8A", "#0F172A", "#0F172A", "#475569", "#047857", "#B45309"]
        for c_idx, val in enumerate(row):
            lbl = tk.Label(
                row_frame,
                text=val,
                width=col_widths[c_idx],
                anchor="w",
                font=("Microsoft JhengHei", 10, "bold" if c_idx in (0, 4) else "normal"),
                bg=row_bg,
                fg=col_colors[c_idx],
            )
            lbl.pack(side="left", padx=2)
            lbl.bind("<Button-1>", lambda e, v=var: v.set(not v.get()))

        train_items.append((row, var))

    update_status(
        f"顯示 {len(train_items)} 班（原始共 {len(all_fetched_rows)} 班｜篩選：{selected_filter}）",
        color="#047857",
    )


def search_trains():
    """依照使用者選擇的起訖站、日期與時段查詢車班"""
    global all_fetched_rows
    start_name = combo_start.get().strip()
    end_name = combo_end.get().strip()
    ride_date = entry_date.get().strip()
    start_t = combo_start_time.get().strip()
    end_t = combo_end_time.get().strip()

    if start_name not in stations_map or end_name not in stations_map:
        messagebox.showwarning("站點錯誤", "請從下拉選單選擇有效的出發站與到達站！")
        return
    if start_name == end_name:
        messagebox.showwarning("站點相同", "出發站與到達站不能相同！")
        return
    if not ride_date:
        messagebox.showwarning("日期空白", "請輸入乘車日期（格式：YYYY/MM/DD）！")
        return

    update_status(f"正在查詢 {start_name} ➔ {end_name}（{ride_date} {start_t}~{end_t}）...", color="#1D4ED8")
    root.update_idletasks()

    all_fetched_rows = get_train_data(
        stations_map[start_name],
        stations_map[end_name],
        ride_date,
        start_t,
        end_t,
    )

    if not all_fetched_rows:
        clear_train_list()
        tk.Label(
            frame_list_inner,
            text="查無符合條件的車班，請調整日期或時段後再試。",
            font=("Microsoft JhengHei", 10),
            bg="#FFFFFF",
            fg="#64748B",
        ).pack(anchor="w", padx=12, pady=15)
        update_status("查無車班資料", color="#B45309")
        return

    render_filtered_trains()


def select_all_trains(checked):
    """全選或取消全選車班"""
    for _, var in train_items:
        var.set(checked)


def export_checked_trains():
    """將勾選的車班匯出為 CSV報表_時間戳記.xlsx，並依設定自動開啟 output 資料夾"""
    selected_rows = [row for row, var in train_items if var.get()]
    if not selected_rows:
        messagebox.showwarning("尚未勾選車班", "請至少勾選一個車班再匯出報表！")
        return

    start_name = combo_start.get().strip()
    end_name = combo_end.get().strip()
    ride_date = entry_date.get().strip()

    try:
        excel_path, csv_path = export_selected_trains(selected_rows, start_name, end_name, ride_date)
        update_status(f"已匯出：{excel_path.name}", color="#047857")

        if auto_open_var.get():
            open_folder_in_os(excel_path.parent)

        summary = (
            f"已成功匯出 {len(selected_rows)} 班列車資料！\n\n"
            f"📊 Excel 報表：{excel_path.name}\n"
            f"📄 CSV 備份：{csv_path.name}\n"
            f"📁 儲存目錄：{excel_path.parent}"
        )
        messagebox.showinfo("匯出成功", summary)
    except Exception as e:
        messagebox.showerror("匯出失敗", f"寫入報表時發生錯誤：\n{e}")
        update_status("匯出失敗", color="#B91C1C")


def update_status(msg, color="#334155"):
    """更新底部狀態列"""
    lbl_status.config(text=f"狀態：{msg}", fg=color)


def on_mousewheel(event):
    """支援滑鼠滾輪捲動車班清單"""
    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


def on_canvas_configure(event):
    """同步調整捲動區域寬度"""
    canvas.configure(scrollregion=canvas.bbox("all"))
    canvas.itemconfig(canvas_window_id, width=event.width)


# ==========================================
# 4. 建立彩色現代化主視窗與元件
# ==========================================
BG_MAIN = "#F0F4F8"
BG_CARD = "#FFFFFF"
TEXT_DARK = "#0F172A"
BORDER_COLOR = "#CBD5E1"

root = tk.Tk()
root.title("🚆 台鐵即時車班查詢與報表匯出工具（車種篩選 / 自動開資料夾）")
root.geometry("880x640")
root.configure(bg=BG_MAIN)

stations_map = {}
all_fetched_rows = []
train_items = []
auto_open_var = tk.BooleanVar(value=True)  # 預設勾選：匯出後自動開啟 output 資料夾

# 頂部彩色標題橫幅
banner = tk.Frame(root, bg="#1E40AF", padx=16, pady=12)
banner.pack(fill="x")

tk.Label(
    banner,
    text="🚆 台鐵即時車班查詢系統",
    font=("Microsoft JhengHei", 15, "bold"),
    bg="#1E40AF",
    fg="#FFFFFF",
).pack(side="left")

tk.Label(
    banner,
    text="車種篩選 · 自動適配欄寬 · 輸出 CSV報表_時間戳記.xlsx",
    font=("Microsoft JhengHei", 9, "bold"),
    bg="#DBEAFE",
    fg="#1E3A8A",
    padx=10,
    pady=3,
).pack(side="right")

# 查詢條件設定卡片
frame_query = tk.Frame(
    root,
    bg=BG_CARD,
    padx=14,
    pady=12,
    highlightbackground=BORDER_COLOR,
    highlightthickness=1,
)
frame_query.pack(fill="x", padx=12, pady=(12, 8))

# 第一列：起訖站選擇 + 互換 + 乘車日期
row1 = tk.Frame(frame_query, bg=BG_CARD)
row1.pack(fill="x", pady=(0, 8))

tk.Label(row1, text="出發站：", font=("Microsoft JhengHei", 10, "bold"), bg=BG_CARD, fg=TEXT_DARK).pack(side="left")
combo_start = ttk.Combobox(row1, width=11, font=("Microsoft JhengHei", 10), state="readonly")
combo_start.pack(side="left", padx=(4, 6))

make_button(
    row1,
    text="⇄ 互換",
    bg="#E0F2FE",
    hover_bg="#BAE6FD",
    fg="#0369A1",
    font_size=9,
    padx=8,
    pady=3,
    command=swap_stations,
).pack(side="left", padx=4)

tk.Label(row1, text="到達站：", font=("Microsoft JhengHei", 10, "bold"), bg=BG_CARD, fg=TEXT_DARK).pack(side="left", padx=(10, 0))
combo_end = ttk.Combobox(row1, width=11, font=("Microsoft JhengHei", 10), state="readonly")
combo_end.pack(side="left", padx=(4, 14))

tk.Label(row1, text="乘車日期：", font=("Microsoft JhengHei", 10, "bold"), bg=BG_CARD, fg=TEXT_DARK).pack(side="left")
entry_date = tk.Entry(row1, width=12, font=("Microsoft JhengHei", 10), bg="#F8FAFC", relief="solid", bd=1)
entry_date.insert(0, datetime.datetime.now().strftime("%Y/%m/%d"))
entry_date.pack(side="left", padx=4, ipady=2)

# 第二列：時段選擇 + 車種篩選 + 查詢按鈕
row2 = tk.Frame(frame_query, bg=BG_CARD)
row2.pack(fill="x")

time_options = [f"{h:02d}:00" for h in range(24)] + ["23:59"]

tk.Label(row2, text="查詢時段：", font=("Microsoft JhengHei", 10, "bold"), bg=BG_CARD, fg=TEXT_DARK).pack(side="left")
combo_start_time = ttk.Combobox(row2, values=time_options, width=7, font=("Microsoft JhengHei", 10), state="readonly")
combo_start_time.set("08:00")
combo_start_time.pack(side="left", padx=(4, 4))

tk.Label(row2, text="至", font=("Microsoft JhengHei", 10, "bold"), bg=BG_CARD, fg=TEXT_DARK).pack(side="left", padx=2)
combo_end_time = ttk.Combobox(row2, values=time_options, width=7, font=("Microsoft JhengHei", 10), state="readonly")
combo_end_time.set("23:59")
combo_end_time.pack(side="left", padx=(4, 12))

tk.Label(row2, text="篩選車種：", font=("Microsoft JhengHei", 10, "bold"), bg="#FEF3C7", fg="#92400E", padx=6, pady=2).pack(side="left")
train_type_options = [
    "全部車種",
    "自強號（含3000/普悠瑪/太魯閣）",
    "自強",
    "普悠瑪",
    "太魯閣",
    "莒光",
    "區間車（含區間快）",
    "區間快",
    "區間",
]
combo_train_type = ttk.Combobox(
    row2,
    values=train_type_options,
    width=24,
    font=("Microsoft JhengHei", 10),
    state="readonly",
)
combo_train_type.current(0)
combo_train_type.bind("<<ComboboxSelected>>", render_filtered_trains)
combo_train_type.pack(side="left", padx=(6, 10))

make_button(
    row2,
    text="🔍 查詢即時車班",
    bg="#2563EB",
    hover_bg="#1D4ED8",
    fg="#FFFFFF",
    font_size=10,
    padx=14,
    pady=5,
    command=search_trains,
).pack(side="right")

# 車班清單卡片區
frame_list_outer = tk.LabelFrame(
    root,
    text=" 勾選要匯出的車班（切換上方「篩選車種」可即時過濾） ",
    font=("Microsoft JhengHei", 10, "bold"),
    bg=BG_CARD,
    fg="#1E3A8A",
    highlightbackground=BORDER_COLOR,
    highlightthickness=1,
    padx=6,
    pady=6,
)
frame_list_outer.pack(fill="both", expand=True, padx=12, pady=(0, 8))

# 表格標題列
header_bar = tk.Frame(frame_list_outer, bg="#1E3A8A", pady=5)
header_bar.pack(fill="x", padx=4)

tk.Label(header_bar, text="選取", width=5, font=("Microsoft JhengHei", 9, "bold"), bg="#1E3A8A", fg="#FFFFFF").pack(side="left", padx=(6, 4))
headers = [("車種 / 車次", 33), ("出發時間", 9), ("抵達時間", 9), ("行駛時間", 11), ("票價", 9), ("備註", 20)]
for h_text, h_width in headers:
    tk.Label(
        header_bar,
        text=h_text,
        width=h_width,
        anchor="w",
        font=("Microsoft JhengHei", 9, "bold"),
        bg="#1E3A8A",
        fg="#FFFFFF",
    ).pack(side="left", padx=2)

# 可捲動車班清單
canvas = tk.Canvas(frame_list_outer, bg=BG_CARD, highlightthickness=0)
scrollbar = tk.Scrollbar(frame_list_outer, orient="vertical", command=canvas.yview)
frame_list_inner = tk.Frame(canvas, bg=BG_CARD)

canvas_window_id = canvas.create_window((0, 0), window=frame_list_inner, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

canvas.bind("<Configure>", on_canvas_configure)
frame_list_inner.bind("<MouseWheel>", on_mousewheel)
canvas.bind("<MouseWheel>", on_mousewheel)

# 底部操作列
frame_bottom = tk.Frame(
    root,
    bg=BG_CARD,
    padx=12,
    pady=10,
    highlightbackground=BORDER_COLOR,
    highlightthickness=1,
)
frame_bottom.pack(fill="x", padx=12, pady=(0, 12))

make_button(
    frame_bottom,
    text="全選車班",
    bg="#DBEAFE",
    hover_bg="#93C5FD",
    fg="#1E3A8A",
    font_size=9,
    padx=10,
    pady=5,
    command=lambda: select_all_trains(True),
).pack(side="left", padx=(0, 6))

make_button(
    frame_bottom,
    text="取消全選",
    bg="#E2E8F0",
    hover_bg="#CBD5E1",
    fg="#1E293B",
    font_size=9,
    padx=10,
    pady=5,
    command=lambda: select_all_trains(False),
).pack(side="left", padx=(0, 10))

tk.Checkbutton(
    frame_bottom,
    text="匯出後自動開啟 output 資料夾",
    variable=auto_open_var,
    font=("Microsoft JhengHei", 9, "bold"),
    bg=BG_CARD,
    fg="#065F46",
    activebackground=BG_CARD,
    selectcolor="#D1FAE5",
    cursor="hand2",
).pack(side="left", padx=(0, 10))

lbl_status = tk.Label(
    frame_bottom,
    text="狀態：準備就緒",
    font=("Microsoft JhengHei", 9, "bold"),
    bg=BG_CARD,
    fg="#334155",
    anchor="w",
)
lbl_status.pack(side="left", fill="x", expand=True)

make_button(
    frame_bottom,
    text="📊 匯出 CSV報表_時間戳記.xlsx",
    bg="#059669",
    hover_bg="#047857",
    fg="#FFFFFF",
    font_size=11,
    padx=16,
    pady=6,
    command=export_checked_trains,
).pack(side="right")

# 啟動時載入站點清單
root.after(100, load_station_options)
root.mainloop()