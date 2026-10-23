from PIL import Image, ImageDraw
import customtkinter as ctk
import hashlib
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook


def select_file():
    reset_compare_result()
    file_path = filedialog.askopenfilename(
        title="選擇 Excel 檔案",
        filetypes=[
            ("Excel 檔案", "*.xlsx"),
            ("所有檔案", "*.*")
        ]
    )

    print("3. 開始檢查必要設定", flush=True)

    if not file_path:
        return

    file_var.set(file_path)
    # 更換 Excel 時清除舊的比對欄位
    column_combo["values"] = []
    column_combo.set("")

    try:
        workbook = load_workbook(
            file_path,
            read_only=True,
            data_only=False
        )

        sheet_names = workbook.sheetnames
        workbook.close()

        # 檢查是否至少有 2 個 Sheet
        if len(sheet_names) < 2:
            sheet_a_combo["values"] = []
            sheet_b_combo["values"] = []

            sheet_a_combo.set("")
            sheet_b_combo.set("")

            messagebox.showwarning(
                "Sheet 數量不足",
                "此 Excel 檔案只有 1 個 Sheet。\n\n"
                "至少需要 2 個 Sheet 才能進行資料比對。"
            )

            status_var.set(
                "無法進行比對：Excel 至少需要 2 個 Sheet"
            )

            return

        # 將 Sheet 名稱放入下拉選單
        sheet_a_combo["values"] = sheet_names
        sheet_b_combo["values"] = sheet_names

        # 預設 Sheet A 選第一個
        sheet_a_combo.current(0)
 
        # 預設 Sheet B 選第二個
        sheet_b_combo.current(1)

        # 自動讀取兩張 Sheet 的共同欄位
        load_common_columns()

    except Exception as e:
        messagebox.showerror(
            "讀取失敗",
            f"無法讀取 Excel 檔案：\n\n{e}"
        )

        status_var.set("Excel 讀取失敗")

def load_common_columns():
    file_path = file_var.get()
    sheet_a = sheet_a_combo.get()
    sheet_b = sheet_b_combo.get()

    if not file_path or not sheet_a or not sheet_b:
        return

    if sheet_a == sheet_b:
        return

    print("4. 必要設定檢查通過", flush=True)

    workbook = None

    try:
        print("1. 開始讀取 Excel", flush=True)

        workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=True
        )
        print("2. Excel 讀取完成", flush=True)

        # 讀取兩張 Sheet 第一列的欄位名稱
        headers_a = [
            cell.value
            for cell in workbook[sheet_a][1]
        ]

        headers_b = [
            cell.value
            for cell in workbook[sheet_b][1]
        ]

        # 找出兩張 Sheet 共同擁有的欄位
        columns_b = {
            str(value).strip()
            for value in headers_b
            if value is not None and str(value).strip()
        }

        common_columns = [
            str(value).strip()
            for value in headers_a
            if value is not None
            and str(value).strip()
            and str(value).strip() in columns_b
        ]

        # 更新下拉選單
        column_combo["values"] = list(dict.fromkeys(common_columns))

        if common_columns:
            if "order_no" in common_columns:
                column_combo.set("order_no")
            else:
                column_combo.current(0)

            status_var.set(
                f"找到 {len(set(common_columns))} 個共同欄位"
            )
        else:
            column_combo.set("")
            status_var.set("兩張 Sheet 沒有共同欄位")

            messagebox.showwarning(
                "找不到共同欄位",
                "兩張 Sheet 的第一列沒有相同的欄位名稱。"
            )

    except Exception as e:
        column_combo["values"] = []
        column_combo.set("")
        messagebox.showerror("欄位讀取失敗", str(e))

    finally:
        if workbook is not None:
            workbook.close()
def check_sheet_selection(event=None):
    sheet_a = sheet_a_combo.get()
    sheet_b = sheet_b_combo.get()

    # 清除上一次的欄位選擇
    column_combo["values"] = []
    column_combo.set("")

    if not sheet_a or not sheet_b:
        return

    # 檢查是否選到相同的 Sheet
    if sheet_a == sheet_b:
        messagebox.showwarning(
            "Sheet 選擇錯誤",
            "Sheet A 與 Sheet B 不可以選擇相同的 Sheet。\n\n"
            "請重新選擇不同的 Sheet。"
        )

        status_var.set("Sheet A 與 Sheet B 不可以相同")
        return

    # 自動讀取兩張 Sheet 的共同欄位
    load_common_columns()


def reset_compare_result():
    global compare_result

    compare_result = None
    clean_button.configure(state="disabled")
    detail_button.configure(state="disabled")
    result_var.set("尚未進行比對")

def on_compare_setting_changed(event=None):
    print("偵測到比對設定變更", flush=True)

    reset_compare_result()
    status_var.set("比對設定已變更，請重新執行比對")

def perform_excel_cleanup():
    if compare_result is None:
        raise ValueError("請先完成資料比對")

    file_path = Path(compare_result["file_path"])
    # 確認來源 Excel 沒有在比對後被修改
    if get_file_hash(file_path) != compare_result["file_hash"]:
        raise ValueError(
        "來源 Excel 在比對後已被修改。\n"
        "為避免清理錯誤，請重新執行比對。"
    )
    if file_path.suffix.lower() != ".xlsx":
        raise ValueError("目前只支援 .xlsx 檔案")

    # 決定保留與清理的 Sheet
    if compare_result["keep_sheet"] == "A":
        keep_name = compare_result["sheet_a"]
        delete_name = compare_result["sheet_b"]
    else:
        keep_name = compare_result["sheet_b"]
        delete_name = compare_result["sheet_a"]

    column = compare_result["column"]

    # 讀取 Excel
    workbook = load_workbook(file_path)

    try:
        keep_ws = workbook[keep_name]
        delete_ws = workbook[delete_name]

        # 找出比對欄位位置
        keep_headers = [
            str(cell.value).strip() if cell.value is not None else ""
            for cell in keep_ws[1]
        ]

        delete_headers = [
            str(cell.value).strip() if cell.value is not None else ""
            for cell in delete_ws[1]
        ]

        keep_col = keep_headers.index(column)
        delete_col = delete_headers.index(column)

        # 建立保留 Sheet 的編號集合
        keep_values = set()

        for row in keep_ws.iter_rows(min_row=2, values_only=True):
            value = row[keep_col]

            if value is not None and str(value).strip():
                keep_values.add(str(value).strip())

        # 找出需要刪除的資料列
        rows_to_delete = []
        deleted_data = []

        for row_number, row in enumerate(
            delete_ws.iter_rows(min_row=2, values_only=True),
            start=2
        ):
            value = row[delete_col]

            if value is None or not str(value).strip():
                continue

            if str(value).strip() in keep_values:
                rows_to_delete.append(row_number)
                deleted_data.append(row)

        # 確認刪除數量與比對結果一致
        if len(rows_to_delete) != compare_result["duplicate_rows"]:
            raise ValueError(
                "Excel 資料與上次比對結果不同，請重新比對。"
            )

        # 建立刪除紀錄 Sheet
        record_name = "刪除紀錄"

        if record_name in workbook.sheetnames:
            raise ValueError(
                "Excel 已存在「刪除紀錄」工作表，請先確認。"
            )

        record_ws = workbook.create_sheet(record_name)

        record_ws.append([
            "刪除時間",
            "來源 Sheet",
            "原始列號",
            *delete_headers
        ])

        deleted_time = datetime.now().strftime("%Y/%m/%d %H:%M:%S")

        for row_number, row_data in zip(rows_to_delete, deleted_data):
            record_ws.append([
                deleted_time,
                delete_name,
                row_number,
                *row_data
            ])

        # 從最後一列開始刪除，避免列號改變
        for row_number in reversed(rows_to_delete):
            delete_ws.delete_rows(row_number)

        # 產生新的檔案名稱
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        output_path = file_path.with_name(
            f"{file_path.stem}_清理完成_{timestamp}.xlsx"
        )

        if output_path.exists():
            raise FileExistsError("輸出檔案已存在，請稍後重試。")

        workbook.save(output_path)

        return output_path, len(rows_to_delete)

    finally:
        workbook.close()
def show_duplicate_details():
    if compare_result is None:
        messagebox.showwarning(
            "無法查看",
            "請先執行資料比對。"
        )
        return

    duplicate_values = compare_result.get("duplicate_values", [])

    if not duplicate_values:
        messagebox.showinfo(
            "重複明細",
            "目前沒有重複資料。"
        )
        return

    # 建立明細視窗
    detail_window = tk.Toplevel(root)
    detail_window.title("重複資料明細")
    detail_window.geometry("500x400")

    # 顯示重複筆數
    ttk.Label(
        detail_window,
        text=f"重複資料共 {len(duplicate_values)} 筆",
        font=("Microsoft JhengHei", 12, "bold")
    ).pack(pady=10)

    # 建立明細清單區域
    detail_frame = ttk.Frame(detail_window)
    detail_frame.pack(
        fill="both",
        expand=True,
        padx=15,
        pady=10
    )

    scrollbar = ttk.Scrollbar(detail_frame)
    scrollbar.pack(side="right", fill="y")

    detail_list = tk.Listbox(
        detail_frame,
        yscrollcommand=scrollbar.set,
        font=("Consolas", 11)
    )

    detail_list.pack(
        side="left",
        fill="both",
        expand=True
    )

    scrollbar.config(command=detail_list.yview)

    # 顯示重複編號
    for index, value in enumerate(duplicate_values, start=1):
        detail_list.insert("end", f"{index}. {value}")

def clean_excel():
    if compare_result is None:
        messagebox.showwarning(
            "無法清理",
            "請先執行比對。"
        )
        return

    # 確認目前設定與比對時相同
    if (
        file_var.get() != compare_result["file_path"]
        or sheet_a_combo.get() != compare_result["sheet_a"]
        or sheet_b_combo.get() != compare_result["sheet_b"]
        or column_combo.get() != compare_result["column"]
        or keep_sheet_var.get() != compare_result["keep_sheet"]
    ):
        reset_compare_result()
        messagebox.showwarning(
            "設定已變更",
            "比對設定已變更，請重新執行比對。"
        )
        return

    confirmed = messagebox.askyesno(
        "確認清理",
        f"保留 Sheet："
        f"{compare_result['sheet_a'] if compare_result['keep_sheet'] == 'A' else compare_result['sheet_b']}\n"
        f"預計清理：{compare_result['duplicate_rows']} 筆資料\n\n"
        "原始 Excel 不會被覆蓋。\n"
        "是否繼續？"
    )

    if not confirmed:
        return

    try:
        # 執行 Excel 清理
        output_path, deleted_count = perform_excel_cleanup()

        # 清除舊比對結果，避免重複執行
        reset_compare_result()

        status_var.set(
            f"清理完成：已刪除 {deleted_count} 筆重複資料"
        )

        messagebox.showinfo(
            "清理完成",
            f"Excel 清理成功！\n\n"
            f"刪除資料：{deleted_count} 筆\n\n"
            f"新檔案位置：\n{output_path}\n\n"
            "原始 Excel 檔案未被覆蓋。"
        )

    except Exception as e:
        reset_compare_result()

        messagebox.showerror(
            "清理失敗",
            f"執行清理時發生錯誤：\n\n{e}"
        )

def get_file_hash(file_path):
    sha256 = hashlib.sha256()

    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            sha256.update(chunk)

    return sha256.hexdigest()

def compare_data():
    global compare_result

    # 每次開始比對，先清除上一次的結果
    reset_compare_result()

    print("開始比對按鈕已觸發", flush=True)

    file_path = file_var.get()
    sheet_a = sheet_a_combo.get()
    sheet_b = sheet_b_combo.get()
    column = column_combo.get()
    keep_sheet = keep_sheet_var.get()

    print(f"檔案：{file_path}", flush=True)
    print(f"Sheet A：{sheet_a}", flush=True)
    print(f"Sheet B：{sheet_b}", flush=True)
    print(f"比對欄位：{column}", flush=True)
    print(f"保留設定：{keep_sheet}", flush=True)

        # 檢查必要設定
    if not file_path:
        messagebox.showwarning("提醒", "請先選擇 Excel 檔案")
        return

    if not sheet_a or not sheet_b or sheet_a == sheet_b:
        messagebox.showwarning("提醒", "請選擇兩個不同的 Sheet")
        return

    if not column:
        messagebox.showwarning("提醒", "請選擇比對欄位")
        return

    workbook = None

    try:
        print("1. 開始讀取 Excel", flush=True)

        workbook = load_workbook(
            file_path,
            read_only=True,
            data_only=True
        )

        print("2. Excel 讀取完成", flush=True)

        # 決定保留哪張 Sheet
        if keep_sheet == "A":
            keep_ws = workbook[sheet_a]
            delete_ws = workbook[sheet_b]
        else:
            keep_ws = workbook[sheet_b]
            delete_ws = workbook[sheet_a]

        # 讀取欄位名稱
        keep_headers = [
            str(cell.value).strip() if cell.value is not None else ""
            for cell in keep_ws[1]
        ]

        delete_headers = [
            str(cell.value).strip() if cell.value is not None else ""
            for cell in delete_ws[1]
        ]

        keep_col = keep_headers.index(column)
        delete_col = delete_headers.index(column)

        # 取得保留 Sheet 的所有比對值
        keep_values = set()

        for row in keep_ws.iter_rows(min_row=2, values_only=True):
            value = row[keep_col]

            if value is not None and str(value).strip():
                keep_values.add(str(value).strip())

        # 比對另一張 Sheet
        duplicate_values = []
        duplicate_rows = 0

        for row in delete_ws.iter_rows(min_row=2, values_only=True):
            value = row[delete_col]

            if value is None or not str(value).strip():
                continue

            key = str(value).strip()

            if key in keep_values:
                duplicate_rows += 1
                duplicate_values.append(key)

        # 顯示比對結果
        result = (
            f"保留 Sheet：{keep_ws.title}\n"
            f"清理 Sheet：{delete_ws.title}\n"
            f"比對欄位：{column}\n\n"
            f"重複資料列數：{duplicate_rows} 筆\n"
            f"不同的重複編號：{len(set(duplicate_values))} 個"
        )

        result_var.set(result)

        if duplicate_rows == 0:
            status_var.set("比對完成：沒有發現重複資料")
            messagebox.showinfo(
                "比對結果",
                "比對完成！\n\n沒有發現重複資料。"
            )
        else:
            status_var.set(
                f"比對完成：發現 {duplicate_rows} 筆重複資料"
            )

            # 記錄本次比對設定
            compare_result = {
                "file_path": file_path,
                "sheet_a": sheet_a,
                "sheet_b": sheet_b,
                "column": column,
                "keep_sheet": keep_sheet,
                "duplicate_rows": duplicate_rows,
                "file_hash": get_file_hash(file_path),
                "duplicate_values": duplicate_values.copy()
            }

            # 啟用清理按鈕
            clean_button.configure(state="normal")
            detail_button.configure(state="normal")

    except Exception as e:
        messagebox.showerror("比對失敗", str(e))

    finally:
        if workbook is not None:
            workbook.close()


# -------------------------
# 主視窗
# -------------------------
root = tk.Tk()


root.title("Excel 重複資料整理工具")
root.geometry("700x620")
root.resizable(False, False)


# -------------------------
# Excel 檔案
# -------------------------

file_frame = ttk.LabelFrame(
    root,
    text="Excel 檔案",
    padding=15
)

file_frame.pack(
    fill="x",
    padx=20,
    pady=20
)


file_var = tk.StringVar()

file_entry = ttk.Entry(
    file_frame,
    textvariable=file_var,
    width=70,
    state="readonly"
)

file_entry.grid(
    row=0,
    column=0,
    padx=(0, 10)
)


select_button = ttk.Button(
    file_frame,
    text="選擇檔案",
    command=select_file
)

select_button.grid(
    row=0,
    column=1
)


# -------------------------
# Sheet 選擇
# -------------------------

sheet_frame = ttk.LabelFrame(
    root,
    text="Sheet 選擇",
    padding=15
)

sheet_frame.pack(
    fill="x",
    padx=20,
    pady=5
)


ttk.Label(
    sheet_frame,
    text="Sheet A："
).grid(
    row=0,
    column=0,
    padx=10,
    pady=10
)


sheet_a_combo = ttk.Combobox(
    sheet_frame,
    state="readonly",
    width=30
)

sheet_a_combo.grid(
    row=0,
    column=1,
    padx=10
)
sheet_a_combo.bind(
    "<<ComboboxSelected>>",
    check_sheet_selection
)

ttk.Label(
    sheet_frame,
    text="Sheet B："
).grid(
    row=1,
    column=0,
    padx=10,
    pady=10
)


sheet_b_combo = ttk.Combobox(
    sheet_frame,
    state="readonly",
    width=30
)

sheet_b_combo.grid(
    row=1,
    column=1,
    padx=10
)
sheet_b_combo.bind(
    "<<ComboboxSelected>>",
    check_sheet_selection
)
# -------------------------
# 比對欄位
# -------------------------

ttk.Label(
    sheet_frame,
    text="比對欄位："
).grid(
    row=2,
    column=0,
    padx=10,
    pady=10
)

column_combo = ttk.Combobox(
    sheet_frame,
    state="readonly",
    width=30
)

column_combo.grid(
    row=2,
    column=1,
    padx=10
)
column_combo.bind(
    "<<ComboboxSelected>>",
    on_compare_setting_changed
)
# -------------------------
# 重複資料保留設定
# -------------------------

keep_sheet_var = tk.StringVar(value="B")

# 保留 Sheet 設定改變時，清除舊比對結果
keep_sheet_var.trace_add(
    "write",
    lambda *args: on_compare_setting_changed()
)

ttk.Label(
    sheet_frame,
    text="重複資料保留："
).grid(
    row=3,
    column=0,
    padx=10,
    pady=10
)

keep_frame = ttk.Frame(sheet_frame)

keep_frame.grid(
    row=3,
    column=1,
    sticky="w",
    padx=10
)

ttk.Radiobutton(
    keep_frame,
    text="保留 Sheet A",
    variable=keep_sheet_var,
    value="A"
).pack(side="left", padx=5)

ttk.Radiobutton(
    keep_frame,
    text="保留 Sheet B",
    variable=keep_sheet_var,
    value="B"
).pack(side="left", padx=5)
# -------------------------
# 狀態
# -------------------------

# -------------------------
# 開始比對按鈕
# -------------------------

# -------------------------
# 操作按鈕區域
# -------------------------

button_frame = ttk.Frame(root)
button_frame.pack(pady=15)

# 開始比對圓角按鈕
# 建立放大鏡圖示
search_image = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
draw = ImageDraw.Draw(search_image)

draw.ellipse(
    (12, 8, 43, 39),
    outline="#25364A",
    width=5
)
draw.line(
    (39, 36, 55, 53),
    fill="#25364A",
    width=5
)

search_icon = ctk.CTkImage(
    light_image=search_image,
    dark_image=search_image,
    size=(30, 30)
)
# 建立查看明細圖示
detail_image = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
draw = ImageDraw.Draw(detail_image)

# 左側三個圓點
for y in (16, 32, 48):
    draw.ellipse(
        (8, y - 3, 14, y + 3),
        fill="#25364A"
    )

# 右側三條橫線
for y in (16, 32, 48):
    draw.line(
        (23, y, 55, y),
        fill="#25364A",
        width=4
    )

detail_icon = ctk.CTkImage(
    light_image=detail_image,
    dark_image=detail_image,
    size=(30, 30)
)
# 建立執行清理圖示
clean_image = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
draw = ImageDraw.Draw(clean_image)

# 外圈
draw.ellipse(
    (7, 7, 57, 57),
    outline="#25364A",
    width=4
)

# 勾選符號
draw.line(
    [(19, 32), (28, 41), (46, 22)],
    fill="#25364A",
    width=5,
    joint="curve"
)

clean_icon = ctk.CTkImage(
    light_image=clean_image,
    dark_image=clean_image,
    size=(30, 30)
)

compare_button = ctk.CTkButton(
    button_frame,
    text="開始比對",
    image=search_icon,
    compound="top",
    command=compare_data,
    width=140,
    height=85,
    corner_radius=15,
    fg_color="#E8EDF2",
    hover_color="#D5DEE8",
    text_color="#25364A",
    font=("Microsoft JhengHei", 15, "bold")
)

compare_button.pack(side="left", padx=5)

# 查看重複明細圓角按鈕
detail_button = ctk.CTkButton(
    button_frame,
    text="查看明細",
    image=detail_icon,
    compound="top",
    command=show_duplicate_details,
    state="disabled",
    width=140,
    height=85,
    corner_radius=15,
    fg_color="#E8EDF2",
    hover_color="#D5DEE8",
    text_color="#25364A",
    font=("Microsoft JhengHei", 15, "bold")
)

detail_button.pack(side="left", padx=5)

# 執行清理圓角按鈕
# 執行清理圓角按鈕
clean_button = ctk.CTkButton(
    button_frame,
    text="執行清理",
    image=clean_icon,
    compound="top",
    command=clean_excel,
    state="disabled",
    width=140,
    height=85,
    corner_radius=15,
    fg_color="#E8EDF2",
    hover_color="#D5DEE8",
    text_color="#25364A",
    font=("Microsoft JhengHei", 15, "bold")
)

clean_button.pack(side="left", padx=5)

# 儲存最後一次成功比對的設定
compare_result = None

# -------------------------
# 比對結果
# -------------------------

# -------------------------
# 比對結果
# -------------------------

result_var = tk.StringVar(value="尚未進行比對")

# 建立比對結果區塊
result_frame = ttk.LabelFrame(
    root,
    text="比對結果",
    padding=15
)

result_frame.pack(
    fill="x",
    padx=20,
    pady=10
)

# 在結果區塊內顯示比對資訊
result_label = ttk.Label(
    result_frame,
    textvariable=result_var,
    justify="left"
)

result_label.pack(anchor="w")

status_var = tk.StringVar(
    value="請先選擇 Excel 檔案"
)

status_label = ttk.Label(
    root,
    textvariable=status_var
)

status_label.pack(
    pady=20
)


root.mainloop()