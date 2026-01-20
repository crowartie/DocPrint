# ./print_app.py
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import win32print
import threading
import os


class PrintApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Печать Excel/PDF + Двусторонняя печать")
        self.root.geometry("760x600")

        from converted import ExcelToPDFPrinter
        self.printer = ExcelToPDFPrinter()
        self.selected_files = []
        self.last_folder = self._load_last_folder()

        self._create_ui()

        self.printer_list = self._get_all_printers()
        self.selected_printer = win32print.GetDefaultPrinter()

        self.printer_combo['values'] = self.printer_list
        self.printer_combo.set(self.selected_printer)

    def log_message(self, message, color="black"):
        if hasattr(self, 'log') and self.log:
            self.log.tag_configure("green", foreground="darkgreen")
            self.log.tag_configure("red", foreground="red")
            tag = "green" if color == "green" else "red" if color == "red" else None
            self.log.insert(tk.END, message + "\n", tag)
            self.log.see(tk.END)
            self.root.update_idletasks()

    def _load_last_folder(self):
        try:
            with open("last_folder.txt", "r", encoding="utf-8") as f:
                path = f.read().strip()
                if os.path.isdir(path):
                    return path
        except:
            pass
        return os.path.expanduser("~")

    def _save_last_folder(self, path):
        folder = os.path.dirname(path) if os.path.isfile(path) else path
        try:
            with open("last_folder.txt", "w", encoding="utf-8") as f:
                f.write(folder)
        except:
            pass

    def _get_all_printers(self):
        try:
            import win32print
            printer_info = win32print.EnumPrinters(
                win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            )
            return [info[2] for info in printer_info] or ["Нет принтеров"]
        except Exception as e:
            self.log_message(f"Ошибка получения принтеров: {e}", "red")
            try:
                import win32print
                return [win32print.GetDefaultPrinter()]
            except:
                return ["Нет принтеров"]

    def _create_ui(self):
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill=tk.BOTH, expand=True)

        self.progress = ttk.Progressbar(main, mode='indeterminate', length=400)
        self.progress.pack(pady=5)
        self.progress.pack_forget()

        printer_frame = ttk.Frame(main)
        printer_frame.pack(fill=tk.X, pady=(0, 12))

        ttk.Label(printer_frame, text="Принтер:").pack(side=tk.LEFT, padx=(0, 10))
        self.printer_combo = ttk.Combobox(
            printer_frame,
            width=55,
            state="readonly",
            font=("Segoe UI", 10)
        )
        self.printer_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)

        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill=tk.X, pady=(0, 12))

        self.btn_select = ttk.Button(btn_frame, text="Выбрать файлы", command=self.select_files)
        self.btn_select.pack(side=tk.LEFT, padx=6)

        self.btn_print = ttk.Button(
            btn_frame,
            text="Конвертировать и напечатать",
            command=self.start_printing,
            state="disabled"
        )
        self.btn_print.pack(side=tk.LEFT, padx=6)

        ttk.Button(btn_frame, text="Скопировать лог", command=self.copy_log).pack(side=tk.LEFT, padx=6)
        ttk.Button(btn_frame, text="Сохранить лог", command=self.save_log).pack(side=tk.LEFT, padx=6)

        ttk.Label(main, text="Выбранные файлы:").pack(anchor="w")
        self.file_list = tk.Listbox(main, height=12)
        self.file_list.pack(fill=tk.BOTH, expand=True, pady=6)

        ttk.Label(main, text="Лог выполнения:").pack(anchor="w")
        self.log = scrolledtext.ScrolledText(main, height=14, font=("Consolas", 10))
        self.log.pack(fill=tk.BOTH, expand=True, pady=(6, 0))

    def copy_log(self):
        text = self.log.get(1.0, tk.END).strip()
        if text:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            messagebox.showinfo("Готово", "Лог скопирован")
        else:
            messagebox.showinfo("Пусто", "Лог пуст")

    def save_log(self):
        text = self.log.get(1.0, tk.END).strip()
        if not text:
            messagebox.showinfo("Пусто", "Лог пуст")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Текстовый файл", "*.txt")],
            initialfile="print_log.txt"
        )
        if file_path:
            try:
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write(text)
                messagebox.showinfo("Готово", f"Сохранено:\n{file_path}")
            except Exception as e:
                messagebox.showerror("Ошибка", str(e))

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="Выберите Excel или PDF-файлы",
            filetypes=[("Excel и PDF", "*.xlsx *.xls *.xlsm *.pdf")],
            initialdir=self.last_folder
        )
        if files:
            self.selected_files = list(files)
            self._save_last_folder(files[0])

            self.file_list.delete(0, tk.END)
            for f in files:
                self.file_list.insert(tk.END, os.path.basename(f))

            self.btn_print.config(state="normal")
            self.log.delete(1.0, tk.END)
            self.log_message(f"Выбрано файлов: {len(files)}\n", "green")

    def start_printing(self):
        if not self.selected_files:
            messagebox.showwarning("Нет файлов", "Сначала выберите файлы")
            return

        selected_printer = self.printer_combo.get()
        if not selected_printer or "Нет" in selected_printer:
            messagebox.showwarning("Принтер не выбран", "Выберите действующий принтер")
            return

        # Блокируем всё
        self.btn_select.config(state="disabled")
        self.btn_print.config(state="disabled")
        self.printer_combo.config(state="disabled")
        self.progress.pack()
        self.progress.start()

        self.log.delete(1.0, tk.END)
        self.log_message(f"Начало печати...\nПринтер: {selected_printer}\n", "green")

        thread = threading.Thread(
            target=self._process_files_thread,
            args=(selected_printer,)
        )
        thread.daemon = True
        thread.start()

    def _process_files_thread(self, selected_printer):
        import time
        from converted import ExcelToPDFPrinter
        from print_pdf import print_pdf

        printer = ExcelToPDFPrinter()

        try:
            for file_path in self.selected_files:
                name = os.path.basename(file_path)
                self.log_message(f"→ {name}")

                ext = os.path.splitext(file_path)[1].lower()

                if ext in ['.xlsx', '.xls', '.xlsm']:
                    # Excel → конвертация + печать
                    success, msg = printer.process_file(
                        file_path,
                        selected_printer,
                        self.log_message
                    )
                elif ext == '.pdf':
                    # PDF → сразу печать
                    success, msg = print_pdf(file_path, mode=2, printer_name=selected_printer)
                    if success:
                        self.log_message("PDF-файл отправлен на печать", "green")
                    else:
                        self.log_message(f"Ошибка печати PDF: {msg}", "red")
                else:
                    self.log_message(f"Неподдерживаемый формат: {ext}", "red")
                    continue

                if success:
                    self.log_message(f"   Успех: {msg}", "green")
                else:
                    self.log_message(f"   Ошибка: {msg}", "red")

                time.sleep(1.0)  # небольшая пауза

            self.log_message("\nВсе файлы отправлены на печать!", "green")
            self.log_message("Можно добавлять следующую партию файлов.\n", "green")

        except Exception as e:
            self.log_message(f"Глобальная ошибка: {str(e)}", "red")
        finally:
            printer.close()
            self.root.after(0, self._finish_processing)

    def _finish_processing(self):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_select.config(state="normal")
        self.btn_print.config(state="normal")
        self.printer_combo.config(state="readonly")

    def on_close(self):
        self.printer.close()
        self.root.destroy()