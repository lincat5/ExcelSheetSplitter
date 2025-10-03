import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# 建立UI窗口
root = tk.Tk()
root.title("Excel表分頁切割工具")
root.geometry("400x300")

# 定義變數
file_path = tk.StringVar()
column_options = []
start_row = tk.IntVar(value=2)  # 預設從第2行開始

# 選擇檔案路徑
def choose_file():
    path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
    if path:
        file_path.set(path)

# 載入Excel欄位並設置下拉選單
def load_columns():
    if not file_path.get():
        messagebox.showerror("錯誤", "請先選擇Excel文件")
        return
    
    try:
        # 讀取Excel文件的第一個分頁並跳過指定行數
        df = pd.read_excel(file_path.get(), sheet_name=0, header=start_row.get() - 1)
        global column_options
        column_options = df.columns.tolist()
        
        # 更新下拉選單選項並啟用選擇
        column_dropdown['values'] = column_options
        column_dropdown.config(state="readonly")
        if column_options:
            column_dropdown.current(0)  # 預設選擇第一個欄位
    except Exception as e:
        messagebox.showerror("錯誤", f"無法載入Excel欄位: {str(e)}")

# 調整公式範圍
def adjust_formula(formula, new_start_row, new_end_row):
    # 使用正則表達式匹配範圍，假設範圍格式如 "D3:D17"
    match = re.search(r'(\$?[A-Z]+\$?)(\d+):(\$?[A-Z]+\$?)(\d+)', formula)
    if match:
        col_start, _, col_end, _ = match.groups()
        
        # 如果範圍縮小到單一行，改為單儲存格引用
        if new_start_row == new_end_row:
            return f"{col_start}{new_start_row}"
        else:
            # 否則使用新範圍
            return f"{col_start}{new_start_row}:{col_end}{new_end_row}"
    return formula

# 執行切割
def split_excel():
    if not file_path.get():
        messagebox.showerror("錯誤", "請選擇Excel文件")
        return

    selected_column = column_dropdown.get()
    if not selected_column:
        messagebox.showerror("錯誤", "請選擇分類欄位名稱")
        return

    try:
        # 開啟Excel文件
        wb = load_workbook(file_path.get())
        sheet_name = wb.sheetnames[0]  # 使用第一個分頁作為模板
        original_sheet = wb[sheet_name]

        # 將原始資料載入DataFrame
        df = pd.read_excel(file_path.get(), sheet_name=sheet_name, header=start_row.get() - 1)
        unique_values = df[selected_column].dropna().unique()  # 獲取分類欄位的唯一值

        # 提取總計行（保留公式）
        
        total_row = list(original_sheet.iter_rows(min_row=original_sheet.max_row, max_row=original_sheet.max_row, values_only=False))

        # 為每個唯一值建立分頁
        for value in unique_values:
            # 複製原始分頁
            new_sheet = wb.copy_worksheet(original_sheet)
            new_sheet.title = str(value)

            # 清空新分頁的數據區域
            for row in new_sheet.iter_rows(min_row=start_row.get() + 1, max_row=new_sheet.max_row):
                for cell in row:
                    cell.value = None

            # 將符合分類的資料填入新分頁
            value_data = df[df[selected_column] == value]
            for row_idx, row in enumerate(dataframe_to_rows(value_data, index=False, header=False), start=start_row.get() + 1):
                for col_idx, cell_value in enumerate(row, start=1):
                    new_sheet.cell(row=row_idx, column=col_idx, value=cell_value)
            
            # 計算新分頁中數據區域的範圍
            last_data_row = start_row.get() + len(value_data)

            # 將原始總計行的公式複製到新分頁的最後一行，並調整公式範圍
            for col_idx, cell in enumerate(total_row[0], start=1):
                new_cell = new_sheet.cell(row=last_data_row + 1, column=col_idx)
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    # 嘗試調整公式中的範圍
                    # 只調整公式中的第一個範圍（如SUM(D3:D17)或AVG(E3:E17)）
                    def replace_range(match):
                        func = match.group(1)
                        col_start = match.group(2)
                        row_start = match.group(3)
                        col_end = match.group(4)
                        # 新範圍
                        new_start = start_row.get() + 1
                        new_end = last_data_row
                        if new_start == new_end:
                            return f"{func}({col_start}{new_start})"
                        else:
                            return f"{func}({col_start}{new_start}:{col_end}{new_end})"
                    # 支援SUM/AVG等常見函數
                    formula = cell.value
                    adjusted_formula = re.sub(
                        r'([A-Z]+)\(\s*(\$?[A-Z]+)(\d+)\s*:\s*(\$?[A-Z]+)\d+\s*\)',
                        replace_range,
                        formula,
                        count=1
                    )
                    new_cell.value = adjusted_formula
                else:
                    new_cell.value = cell.value

            # 刪除多餘的空白行
            if last_data_row + 2 < new_sheet.max_row:
                new_sheet.delete_rows(last_data_row + 2, new_sheet.max_row - last_data_row - 1)

        # 保存為新文件
        save_path = file_path.get().replace(".xlsx", "_分頁切割.xlsx")
        wb.save(save_path)
        messagebox.showinfo("完成", f"已成功切割分頁，保存於: {save_path}")

    except Exception as e:
        messagebox.showerror("錯誤", f"操作失敗: {str(e)}")

# 建立UI元件
tk.Label(root, text="Excel文件路徑:").pack(pady=5)
tk.Entry(root, textvariable=file_path, width=40).pack()
tk.Button(root, text="選擇文件", command=choose_file).pack(pady=5)

tk.Label(root, text="從第幾行開始計算:").pack(pady=5)
tk.Entry(root, textvariable=start_row, width=5).pack()
tk.Button(root, text="載入欄位", command=load_columns).pack(pady=5)

tk.Label(root, text="分類欄位名稱:").pack(pady=5)
column_dropdown = ttk.Combobox(root, values=column_options, width=37, state="disabled")
column_dropdown.pack()

tk.Button(root, text="開始切割", command=split_excel).pack(pady=20)

# 啟動窗口
root.mainloop()
