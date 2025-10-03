# Excel 工作表轉 PDF 工具

這是一個使用 Python 開發的圖形化工具，可以將 Excel 工作表轉換為 PDF 檔案。

## 功能特點

- 支援選擇多個工作表同時轉換
- 可自訂輸出 PDF 檔案的日期前綴
- 使用友善的圖形使用者介面
- 自動在 Excel 檔案所在目錄輸出 PDF

## 使用需求

- Windows 作業系統
- Python 3.x
- win32com
- tkinter (Python 內建)

## 安裝方式

```bash
pip install pywin32
```

## 使用方式

1. 執行程式
2. 點選「選擇 Excel 檔案」按鈕選取要轉換的檔案
3. 輸入日期（格式：YYYYMMDD）
4. 在列表中選擇要轉換的工作表
5. 點選「轉換為 PDF」按鈕開始轉換