import os
import sys

from config import APP_VERSION, load_config, save_config, load_db_config
from services.update_manager import check_and_apply_update
from views.main_window import LabelOffsetApp

BASE_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")


def _resolve(p: str) -> str:
    if not p:
        return ""
    if os.path.isabs(p):
        return p
    return os.path.normpath(os.path.join(BASE_DIR, p))


if __name__ == "__main__":
    cfg_boot = load_config(CONFIG_PATH)
    if getattr(sys, "frozen", False):
        import tkinter as tk

        root_check = tk.Tk()
        root_check.withdraw()
        if check_and_apply_update(cfg_boot, APP_VERSION):
            root_check.destroy()
            sys.exit(0)
        root_check.destroy()
    app = LabelOffsetApp()
    app.mainloop()
