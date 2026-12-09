# launcher_win7.py
"""Win7-safe launcher for indigo_lab_machine.

- Logs startup diagnostics to "گزارش خطا.txt" next to the executable.
- Neutralizes the in-app pip bootstrap (frozen apps cannot pip-install).
- Shows a Persian error dialog instead of dying silently.
"""
from __future__ import annotations

import importlib
import os
import sys
import traceback

LOG_NAME = "گزارش خطا.txt"


def _app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _log(handle, message: str) -> None:
    try:
        handle.write(message + "\n")
        handle.flush()
    except Exception:
        pass


def main() -> None:
    log_path = os.path.join(_app_dir(), LOG_NAME)
    with open(log_path, "w", encoding="utf-8-sig") as fh:
        _log(fh, "=== MHmachine Win7 startup log ===")
        _log(fh, "python: " + sys.version.replace("\n", " "))
        _log(fh, "frozen: " + str(getattr(sys, "frozen", False)))
        _log(fh, "app dir: " + _app_dir())

        for module_name in ("pandas", "openpyxl", "pypdf", "pypdfium2", "rapidocr_onnxruntime", "docx", "fpdf"):
            try:
                importlib.import_module(module_name)
                _log(fh, f"import {module_name}: OK")
            except Exception:
                _log(fh, f"import {module_name}: FAILED")
                _log(fh, traceback.format_exc())

        if getattr(sys, "frozen", False):
            fake_python = os.path.join(sys._MEIPASS, "python.exe")
            try:
                with open(fake_python, "w") as dummy:
                    dummy.write("pip is unavailable inside the packaged app")
            except Exception:
                pass
            sys.executable = fake_python
            _log(fh, "pip bootstrap neutralized (frozen app)")

        try:
            import tkinter as tk

            import indigo_lab_machine as app

            _log(fh, "indigo_lab_machine: imported OK")
            root = tk.Tk()
            app.CalmIndigoLabMachine(root)
            _log(fh, "GUI initialized OK — entering mainloop")
            fh.close()
            root.mainloop()
            return
        except Exception:
            error_text = traceback.format_exc()
            _log(fh, error_text)

    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "MHmachine — خطا",
            "برنامه با خطا متوقف شد.\n\nفایل «گزارش خطا.txt» کنار برنامه ساخته شد؛ لطفاً آن را ارسال کنید.",
        )
    except Exception:
        pass


if __name__ == "__main__":
    main()
