import os
import tkinter as tk
import tkinter.messagebox as messagebox
from tkinter import ttk, filedialog

from services.mes_detector import auto_detect_mes_dir


class MESPanel(ttk.LabelFrame):
    """Panel chọn thư mục MES (tự quét hoặc chọn tay)."""

    def __init__(self, parent, mes_dir_var, base_dir, on_detect, on_choose, *args, **kwargs):
        super().__init__(parent, text="Thư mục MES đang chạy (tự quét phôi .btw)", *args, **kwargs)
        self.mes_dir_var = mes_dir_var
        self.base_dir = base_dir
        self.on_detect = on_detect
        self.on_choose = on_choose

        ttk.Label(self, textvariable=mes_dir_var, foreground="#444").pack(
            side="left", padx=8, pady=6, fill="x", expand=True
        )
        ttk.Button(self, text="Chọn...", width=8, command=self._choose_dir).pack(
            side="right", padx=(2, 8), pady=6
        )
        ttk.Button(self, text="Tự tìm", width=8, command=self._auto_find).pack(
            side="right", padx=(4, 2), pady=6
        )

    def _choose_dir(self):
        selected = filedialog.askdirectory(
            title="Chọn thư mục chứa file .exe và phôi .btw của MES"
        )
        if not selected:
            return
        selected = os.path.normpath(selected)
        self.mes_dir_var.set(selected)
        self.on_choose(selected)

    def _auto_find(self):
        detected = auto_detect_mes_dir(self.base_dir)
        if detected:
            self.mes_dir_var.set(detected)
            self.on_detect(detected)
        else:
            messagebox.showinfo(
                "Không tự tìm thấy",
                "Không tìm thấy thư mục chứa phôi .btw.\n\n"
                "Hãy mở phần mềm MES rồi bấm 'Tự tìm' lại, hoặc bấm 'Chọn...' để trỏ tay.",
            )