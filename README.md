# Excel 表分頁切割工具

這是一個用 Python 開發的 Excel 工具，可以根據指定欄位將 Excel 檔案切割成多個分頁。

## 功能特點

- 支援 .xlsx 和 .xls 檔案格式
- 可自訂起始行數
- 自動調整公式範圍
- 保留總計行的公式
- 圖形化使用者介面

## 使用需求

- Python 3.6+
- pandas
- openpyxl
- tkinter (Python 內建)

## 安裝方式

```bash
pip install pandas openpyxl
```

## 使用方式

1. 執行程式
2. 選擇 Excel 檔案
3. 設定起始行數
4. 載入欄位
5. 選擇要依據哪個欄位進行分頁
6. 點擊「開始切割」