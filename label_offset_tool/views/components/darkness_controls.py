import tkinter as tk
from tkinter import ttk


class DarknessControls(ttk.LabelFrame):
    """Panel chỉnh độ đậm nhạt (Darkness) với giới hạn tối đa và khóa khi setting > max."""

    def __init__(
        self,
        parent,
        max_darkness: int,
        darkness_var: tk.IntVar,
        on_change,
        on_calibrate,
        *args,
        **kwargs,
    ):
        super().__init__(
            parent,
            text=f"4. Độ đậm nhạt - Darkness (tối đa {max_darkness})",
            *args,
            **kwargs,
        )
        self.max_darkness = int(max_darkness)
        self.darkness_var = darkness_var
        self.on_change = on_change
        self.on_calibrate = on_calibrate
        self.is_locked = False

        row = ttk.Frame(self)
        row.pack(fill="x", padx=12, pady=(6, 2))

        ttk.Label(row, text="Mức đậm:").pack(side="left", padx=(0, 8))

        self.btn_dec = tk.Button(
            row,
            text="−",
            width=4,
            font=("Segoe UI", 10, "bold"),
            command=lambda: self._step(-1),
        )
        self.btn_dec.pack(side="left", padx=2)

        self.lbl_value = tk.Label(
            row,
            text="10",
            width=5,
            font=("Segoe UI", 11, "bold"),
            fg="#1a5276",
            relief="sunken",
            bg="white",
        )
        self.lbl_value.pack(side="left", padx=4)

        self.btn_inc = tk.Button(
            row,
            text="+",
            width=4,
            font=("Segoe UI", 10, "bold"),
            command=lambda: self._step(1),
        )
        self.btn_inc.pack(side="left", padx=2)

        ttk.Label(row, text=f"/ {self.max_darkness}", foreground="#555").pack(
            side="left", padx=(6, 0)
        )

        self.btn_calibrate = ttk.Button(
            row,
            text="Dò Driver",
            width=10,
            command=self.on_calibrate,
        )
        self.btn_calibrate.pack(side="right")

        self.lbl_info = tk.Label(
            self,
            text="Độ đậm nhạt: 10 / 20",
            font=("Segoe UI", 8),
            fg="#555",
            anchor="w",
        )
        self.lbl_info.pack(fill="x", padx=12, pady=(2, 6))

    def _step(self, delta: int):
        if self.is_locked:
            return
        cur = int(self.darkness_var.get())
        nxt = max(0, min(self.max_darkness, cur + delta))
        if nxt != cur:
            self.darkness_var.set(nxt)
            self.on_change(nxt)

    def update_state(self, value: int, locked: bool, source_note: str = ""):
        self.is_locked = locked
        val = int(value)
        self.darkness_var.set(val)
        self.lbl_value.config(text=str(val))

        if locked:
            self.btn_dec.config(state="disabled")
            self.btn_inc.config(state="disabled")
            self.lbl_value.config(fg="#c0392b", bg="#fdecea")
            self.lbl_info.config(
                text=f"🔒 Đã khóa: Setting hiện tại ({val}) vượt quá {self.max_darkness}.",
                fg="#c0392b",
            )
        else:
            self.btn_dec.config(state="normal" if val > 0 else "disabled")
            self.btn_inc.config(state="normal" if val < self.max_darkness else "disabled")
            self.lbl_value.config(fg="#1a5276", bg="white")
            note = f" ({source_note})" if source_note else ""
            self.lbl_info.config(
                text=f"Đang đặt: {val} / {self.max_darkness}{note}",
                fg="#555",
            )
