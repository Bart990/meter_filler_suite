import tkinter as tk
from tkinter import messagebox

from app.gui import MeterFillerApp
from app.logging_setup import configure_logging


def create_root():
    try:
        from tkinterdnd2 import TkinterDnD  # type: ignore
        return TkinterDnD.Tk(), True
    except Exception:
        return tk.Tk(), False


def main():
    configure_logging()
    root, dnd_enabled = create_root()
    try:
        MeterFillerApp(root, dnd_enabled=dnd_enabled)
        root.mainloop()
    except Exception as exc:
        messagebox.showerror("Учет показаний электросчетчиков", "Критическая ошибка запуска: {0}".format(exc))
        raise


if __name__ == "__main__":
    main()
