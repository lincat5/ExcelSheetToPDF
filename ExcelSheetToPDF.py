import win32com.client
import os
import tkinter as tk
from tkinter import filedialog, messagebox, Listbox, MULTIPLE
import re

class ExcelToPDFApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 工作表轉 PDF")
        self.excel_file = None
        self.sheet_names = []

        # UI 佈局
        self.label = tk.Label(root, text="選擇 Excel 檔案並選取要轉換的工作表")
        self.label.pack(pady=10)

        # 日期輸入框
        self.date_label = tk.Label(root, text="輸入日期 (格式: YYYYMMDD，例如 20250529):")
        self.date_label.pack(pady=5)
        self.date_entry = tk.Entry(root, width=20)
        self.date_entry.pack(pady=5)

        # 選擇檔案按鈕
        self.btn_select_file = tk.Button(root, text="選擇 Excel 檔案", command=self.select_file)
        self.btn_select_file.pack(pady=5)

        # 顯示選擇的檔案路徑
        self.file_label = tk.Label(root, text="未選擇檔案")
        self.file_label.pack(pady=5)

        # 工作表選擇清單（支援多選）
        self.sheet_listbox = Listbox(root, selectmode=MULTIPLE, width=50, height=10)
        self.sheet_listbox.pack(pady=10)

        # 轉換按鈕
        self.btn_convert = tk.Button(root, text="轉換為 PDF", command=self.convert_to_pdf, state="disabled")
        self.btn_convert.pack(pady=10)

    def select_file(self):
        # 開啟檔案選擇對話框
        self.excel_file = filedialog.askopenfilename(
            title="選擇 Excel 檔案",
            filetypes=[("Excel 檔案", "*.xlsx *.xls")]
        )
        if self.excel_file:
            self.file_label.config(text=f"已選擇: {os.path.basename(self.excel_file)}")
            self.load_sheets()
            self.btn_convert.config(state="normal")
        else:
            self.file_label.config(text="未選擇檔案")
            self.btn_convert.config(state="disabled")

    def load_sheets(self):
        # 清空目前的清單
        self.sheet_listbox.delete(0, tk.END)
        self.sheet_names = []

        try:
            # 啟動 Excel 並讀取工作表名稱
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False

            workbook = excel.Workbooks.Open(os.path.abspath(self.excel_file))
            self.sheet_names = [sheet.Name for sheet in workbook.Sheets]
            workbook.Close()
            excel.Quit()

            # 將工作表名稱加入 Listbox
            for sheet in self.sheet_names:
                self.sheet_listbox.insert(tk.END, sheet)

        except Exception as e:
            messagebox.showerror("錯誤", f"無法載入工作表: {str(e)}")

    def validate_date(self, date_str):
        # 驗證日期格式是否為 YYYYMMDD
        pattern = r"^\d{8}$"
        if not re.match(pattern, date_str):
            return False
        try:
            # 檢查是否為有效日期
            year, month, day = int(date_str[:4]), int(date_str[4:6]), int(date_str[6:])
            if not (1 <= month <= 12 and 1 <= day <= 31):
                return False
            return True
        except ValueError:
            return False

    def convert_to_pdf(self):
        # 獲取選中的工作表
        selected_indices = self.sheet_listbox.curselection()
        if not selected_indices:
            messagebox.showwarning("警告", "請至少選擇一個工作表！")
            return

        # 獲取輸入的日期
        date_str = self.date_entry.get().strip()
        if not self.validate_date(date_str):
            messagebox.showwarning("警告", "請輸入有效的日期格式 (YYYYMMDD，例如 20250529)！")
            return

        selected_sheets = [self.sheet_names[i] for i in selected_indices]
        excel_dir = os.path.dirname(os.path.abspath(self.excel_file))

        try:
            # 啟動 Excel
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False

            # 開啟 Excel 檔案
            workbook = excel.Workbooks.Open(os.path.abspath(self.excel_file))

            # 轉換每個選中的工作表
            for sheet_name in selected_sheets:
                worksheet = workbook.Sheets(sheet_name)
                # 設定 PDF 輸出路徑為 Excel 檔案所在目錄
                output_pdf = os.path.join(excel_dir, f"{date_str}{sheet_name}簽收單.pdf")
                worksheet.ExportAsFixedFormat(
                    Type=0,  # PDF 格式
                    Filename=output_pdf,
                    Quality=0,  # 標準品質
                    IncludeDocProperties=True,
                    IgnorePrintAreas=False,
                    OpenAfterPublish=False
                )
                print(f"已儲存: {output_pdf}")

            messagebox.showinfo("成功", f"已將選定工作表轉換為 PDF，儲存於 {excel_dir}")

        except Exception as e:
            messagebox.showerror("錯誤", f"轉換失敗: {str(e)}")

        finally:
            # 清理
            if 'workbook' in locals():
                workbook.Close(SaveChanges=False)
            if 'excel' in locals():
                excel.Quit()

def main():
    root = tk.Tk()
    app = ExcelToPDFApp(root)
    root.geometry("400x400")
    root.mainloop()

if __name__ == "__main__":
    main()