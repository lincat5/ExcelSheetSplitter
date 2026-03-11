import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import re
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

root = tk.Tk()
root.title("Excel表分頁切割工具")
root.geometry("420x320")

file_path = tk.StringVar()
column_options = []
start_row = tk.IntVar(value=2)  # 標題列

def choose_file():
    path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if path:
        file_path.set(path)

def sanitize_sheet_name(name, existing_names):
    name = str(name).strip()
    name = re.sub(r'[\\/*?:\[\]]', "_", name)
    if not name:
        name = "未分類"
    name = name[:31]

    base = name
    counter = 1
    while name in existing_names:
        suffix = f"_{counter}"
        name = (base[:31 - len(suffix)] + suffix)
        counter += 1
    return name

def find_last_nonempty_row(ws):
    for row_idx in range(ws.max_row, 0, -1):
        for cell in ws[row_idx]:
            if cell.value is not None and str(cell.value).strip() != "":
                return row_idx
    return 0

def find_total_row(ws, data_start_row):
    # 優先找含公式的最後一列，視為總計列
    for row_idx in range(ws.max_row, data_start_row, -1):
        has_formula = False
        has_value = False
        for cell in ws[row_idx]:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                has_formula = True
            if cell.value is not None and str(cell.value).strip() != "":
                has_value = True
        if has_formula:
            return row_idx
        if has_value:
            # 若最後有內容但沒公式，也可視需求調整
            return row_idx
    return None

def adjust_formula_ranges(formula, new_start_row, new_end_row):
    # 只替換同欄直向區間，例如 D3:D17 -> D3:D10
    def repl(match):
        col1 = match.group(1)
        row1 = int(match.group(2))
        col2 = match.group(3)
        row2 = int(match.group(4))

        # 只處理同欄範圍
        if col1 != col2:
            return match.group(0)

        if new_start_row == new_end_row:
            return f"{col1}{new_start_row}"
        return f"{col1}{new_start_row}:{col2}{new_end_row}"

    return re.sub(r'(\$?[A-Z]+)(\$?\d+):(\$?[A-Z]+)(\$?\d+)', repl, formula)

def load_columns():
    if not file_path.get():
        messagebox.showerror("錯誤", "請先選擇Excel文件")
        return

    try:
        df = pd.read_excel(
            file_path.get(),
            sheet_name=0,
            header=start_row.get() - 1
        )
        global column_options
        column_options = df.columns.tolist()
        column_dropdown["values"] = column_options
        column_dropdown.config(state="readonly")
        if column_options:
            column_dropdown.current(0)
    except Exception as e:
        messagebox.showerror("錯誤", f"無法載入Excel欄位: {e}")

def split_excel():
    if not file_path.get():
        messagebox.showerror("錯誤", "請選擇Excel文件")
        return

    selected_column = column_dropdown.get()
    if not selected_column:
        messagebox.showerror("錯誤", "請選擇分類欄位名稱")
        return

    try:
        path = Path(file_path.get())
        wb = load_workbook(path)
        template_name = wb.sheetnames[0]
        template_ws = wb[template_name]

        header_row = start_row.get()
        data_start_row = header_row + 1

        # 找真正的總計列，不用 max_row 直接判斷
        total_row_idx = find_total_row(template_ws, data_start_row)
        if not total_row_idx:
            messagebox.showerror("錯誤", "找不到總計列")
            return

        # 只讀資料區，不把總計列讀進 DataFrame
        df = pd.read_excel(
            path,
            sheet_name=template_name,
            header=header_row - 1
        )

        # 若最後一列其實是總計列，從 DataFrame 排除
        # 用 Excel 實際資料列數推估：data_start_row ~ total_row_idx-1
        expected_data_rows = total_row_idx - data_start_row
        df = df.iloc[:expected_data_rows].copy()

        if selected_column not in df.columns:
            messagebox.showerror("錯誤", f"找不到欄位：{selected_column}")
            return

        unique_values = df[selected_column].fillna("未分類").unique()

        total_row_cells = list(template_ws[total_row_idx])
        existing_names = set(wb.sheetnames)

        for value in unique_values:
            sheet_title = sanitize_sheet_name(value, existing_names)
            existing_names.add(sheet_title)

            new_ws = wb.copy_worksheet(template_ws)
            new_ws.title = sheet_title

            # 清空原資料區 + 原總計列
            clear_from = data_start_row
            clear_to = total_row_idx
            for row in new_ws.iter_rows(min_row=clear_from, max_row=clear_to):
                for cell in row:
                    cell.value = None

            value_data = df[df[selected_column].fillna("未分類") == value].copy()

            # 寫入分類後資料
            for row_idx, row_data in enumerate(
                dataframe_to_rows(value_data, index=False, header=False),
                start=data_start_row
            ):
                for col_idx, cell_value in enumerate(row_data, start=1):
                    new_ws.cell(row=row_idx, column=col_idx, value=cell_value)

            last_data_row = data_start_row + len(value_data) - 1
            new_total_row = last_data_row + 1 if len(value_data) > 0 else data_start_row

            # 重建總計列
            for col_idx, src_cell in enumerate(total_row_cells, start=1):
                dst_cell = new_ws.cell(row=new_total_row, column=col_idx)
                value0 = src_cell.value

                if isinstance(value0, str) and value0.startswith("="):
                    dst_cell.value = adjust_formula_ranges(
                        value0,
                        data_start_row,
                        last_data_row if len(value_data) > 0 else data_start_row
                    )
                else:
                    dst_cell.value = value0

            # 刪除原本多餘尾部列
            final_keep_row = new_total_row
            if final_keep_row < new_ws.max_row:
                new_ws.delete_rows(final_keep_row + 1, new_ws.max_row - final_keep_row)

        # 可選：保留模板原始分頁，若不要可刪掉
        # del wb[template_name]

        save_path = path.with_name(f"{path.stem}_分頁切割{path.suffix}")
        wb.save(save_path)
        messagebox.showinfo("完成", f"已成功切割分頁，保存於:\n{save_path}")

    except Exception as e:
        messagebox.showerror("錯誤", f"操作失敗: {e}")

tk.Label(root, text="Excel文件路徑:").pack(pady=5)
tk.Entry(root, textvariable=file_path, width=42).pack()
tk.Button(root, text="選擇文件", command=choose_file).pack(pady=5)

tk.Label(root, text="標題列在第幾行:").pack(pady=5)
tk.Entry(root, textvariable=start_row, width=8).pack()

tk.Button(root, text="載入欄位", command=load_columns).pack(pady=5)

tk.Label(root, text="分類欄位名稱:").pack(pady=5)
column_dropdown = ttk.Combobox(root, values=column_options, width=38, state="disabled")
column_dropdown.pack()

tk.Button(root, text="開始切割", command=split_excel).pack(pady=20)

root.mainloop()
