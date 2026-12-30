import tkinter as tk
from tkinter import ttk


class FileSelector(ttk.LabelFrame):
    """Panel chọn phôi tem + hiển thị nhãn AB đang hoạt động."""

    def __init__(
        self,
        parent,
        current_file_var,
        on_refresh,
        on_file_selected,
        *args,
        **kwargs,
    ):
        super().__init__(parent, text="1. Chọn phôi tem", *args, **kwargs)
        self.current_file_var = current_file_var
        self.on_refresh = on_refresh
        self.on_file_selected = on_file_selected

        row_top = ttk.Frame(self)
        row_top.pack(fill="x", padx=8, pady=(8, 4))

        self.cmb_files = ttk.Combobox(
            row_top, textvariable=current_file_var, state="readonly", width=34
        )
        self.cmb_files.pack(side="left", fill="x", expand=True)
        self.cmb_files.bind("<<ComboboxSelected>>", lambda _e: on_file_selected())

        ttk.Button(row_top, text="Tải lại", width=8, command=on_refresh).pack(
            side="right", padx=(6, 0)
        )

        self.lbl_ab_active = tk.Label(
            self,
            text="Đang kiểm tra tem AB từ DB...",
            font=("Segoe UI", 8),
            fg="#555",
            anchor="w",
        )
        self.lbl_ab_active.pack(fill="x", padx=8, pady=(0, 6))

    def set_values(self, files: list):
        self.cmb_files["values"] = files

    def set_current(self, value: str):
        self.current_file_var.set(value)

    def get_current(self) -> str:
        return self.current_file_var.get()

    def set_ab_text(self, text: str, fg: str = "#555"):
        self.lbl_ab_active.config(text=text, fg=fg)

    def focus_set(self):
        self.cmb_files.focus_set()