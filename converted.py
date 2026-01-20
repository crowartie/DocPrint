# ./converted.py
import win32com.client
import os


class ExcelToPDFPrinter:
    def __init__(self):
        self.excel_app = None
        self._start_excel()

    def _start_excel(self):
        if self.excel_app is None:
            try:
                self.excel_app = win32com.client.Dispatch("Excel.Application")
                self.excel_app.Visible = False
                self.excel_app.DisplayAlerts = False
            except Exception as e:
                raise RuntimeError(f"Не удалось запустить Excel: {e}")

    def _get_pdf_filename(self, excel_path):
        base = os.path.splitext(os.path.basename(excel_path))[0]
        return f"print_temp_{base}.pdf"

    def process_file(self, excel_path, selected_printer, log_callback):
        if not os.path.exists(excel_path):
            log_callback("Файл не найден")
            return False, "Файл не найден"

        pdf_path = os.path.join(os.environ.get("TEMP", r"C:\Temp"), self._get_pdf_filename(excel_path))

        try:
            wb = self.excel_app.Workbooks.Open(
                Filename=os.path.abspath(excel_path),
                ReadOnly=True,
                UpdateLinks=0,
                IgnoreReadOnlyRecommended=True
            )

            log_callback(f"Файл открыт: {os.path.basename(excel_path)}")

            wb.ExportAsFixedFormat(
                Type=0,
                Filename=pdf_path,
                Quality=0,
                IncludeDocProperties=True,
                IgnorePrintAreas=False,
                OpenAfterPublish=False
            )

            wb.Close(SaveChanges=False)

            if not os.path.exists(pdf_path):
                log_callback("PDF не создался")
                return False, "PDF не создался"

            log_callback(f"PDF успешно создан: {pdf_path}")

            from print_pdf import print_pdf  # импортируем здесь, чтобы избежать циклического импорта
            success, msg = print_pdf(pdf_path, mode=2, printer_name=selected_printer)

            if success:
                log_callback("Печать запущена успешно")
            else:
                log_callback(f"Ошибка печати: {msg}")

            # НЕ блокируем GUI sleep'ом — это делаем в основном потоке
            return True, f"Напечатано на {selected_printer} (PDF сохранён: {pdf_path})"

        except Exception as e:
            error_msg = str(e)
            log_callback(f"Ошибка: {error_msg}")
            return False, error_msg

    def close(self):
        if self.excel_app:
            try:
                self.excel_app.Quit()
            except:
                pass
            self.excel_app = None