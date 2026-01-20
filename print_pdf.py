# ./print_pdf.py
import subprocess
import os


def print_pdf(pdf_path, mode=2, printer_name=None):
    """
    Печатает PDF через SumatraPDF (портативный)
    """
    if not os.path.exists(pdf_path):
        return False, "PDF не найден"

    sumatra_exe = os.path.join(os.path.dirname(__file__), "SumatraPDF-3.5.2-64.exe")

    if not os.path.exists(sumatra_exe):
        return False, f"SumatraPDF не найден: {sumatra_exe}"

    duplex = "duplex=long" if mode == 2 else "duplex=short" if mode == 3 else "duplex=off"

    cmd = [
        sumatra_exe,
        "-print-to", printer_name or "Kyocera FS-6525MFP KX",
        "-print-settings", duplex,
        "-silent",
        pdf_path
    ]

    try:
        subprocess.run(cmd, check=True, capture_output=True, text=True, timeout=60)
        return True, "Печать запущена через SumatraPDF"
    except subprocess.CalledProcessError as e:
        return False, f"SumatraPDF ошибка: {e}\nВывод: {e.stderr}"
    except Exception as e:
        return False, f"Ошибка запуска SumatraPDF: {str(e)}"