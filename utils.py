import os
import pythoncom
import win32com.client


def open_excel_file(file_path):
    """Open an Excel workbook visibly and maximized on Windows."""
    if not os.path.exists(file_path):
        print(f"❌ File not found: {file_path}")
        return

    try:
        pythoncom.CoInitialize()
        excel = win32com.client.gencache.EnsureDispatch("Excel.Application")
        excel.Visible = True
        workbook = excel.Workbooks.Open(os.path.abspath(file_path))
        excel.Windows(workbook.Name).WindowState = -4137  # xlMaximized
        excel.Activate()
    except Exception as e:
        print(f"❌ Error opening Excel: {e}")
