# ./main.py
from print_app import PrintApp
import tkinter as tk

if __name__ == "__main__":
    root = tk.Tk()
    app = PrintApp(root)
    root.protocol("WM_DELETE_WINDOW", app.on_close)
    root.mainloop()