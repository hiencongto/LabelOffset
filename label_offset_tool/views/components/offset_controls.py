import tkinter as tk
from tkinter import ttk


class OffsetControls(ttk.LabelFrame):
    """Panel hiển thị độ lệch, bước nhảy và các nút điều hướng tem."""

    def __init__(
        self,
        parent,
        max_offset: float,
        step_options: list,
        step_var,
        on_nudge,
        on_reset,
        *args,
        **kwargs,
    ):
        super().__init__(
            parent,
            text=f"2. Độ lệch toàn bộ tem (giới hạn ±{max_offset:.1f} mm)",
            *args,
            **kwargs,
        )
        self.max_offset = max_offset
        self.on_nudge = on_nudge
        self.on_reset = on_reset

        self.lbl_offset = tk.Label(
            self,
            text="X (Trái/Phải): +0.00 mm    |    Y (Lên/Xuống): +0.00 mm",
            font=("Segoe UI", 10, "bold"),
            fg="#1a5276",
        )
        self.lbl_offset.pack(pady=8)

        frm_step = ttk.Frame(self)
        frm_step.pack(fill="x", padx=14, pady=2)
        ttk.Label(frm_step, text="Bước nhảy:").pack(side="left", padx=(4, 8))
        for step in step_options:
            ttk.Radiobutton(
                frm_step,
                text=f"{step} mm",
                value=float(step),
                variable=step_var,
            ).pack(side="left", padx=6)

        frm_pad = ttk.LabelFrame(self, text="3. Dịch chuyển tem")
        frm_pad.pack(fill="x", padx=14, pady=6)
        grid = ttk.Frame(frm_pad)
        grid.pack(pady=10)

        btn_cfg = {"width": 12, "height": 2, "font": ("Segoe UI", 10, "bold")}
        tk.Button(
            grid, text="▲ LÊN", command=lambda: on_nudge(0, -1), **btn_cfg
        ).grid(row=0, column=1, padx=6, pady=4)
        tk.Button(
            grid, text="◄ TRÁI", command=lambda: on_nudge(-1, 0), **btn_cfg
        ).grid(row=1, column=0, padx=6, pady=4)
        tk.Button(
            grid,
            text="VỀ GỐC\n(0, 0)",
            command=on_reset,
            width=12,
            height=2,
            font=("Segoe UI", 9),
        ).grid(row=1, column=1, padx=6, pady=4)
        tk.Button(
            grid, text="PHẢI ►", command=lambda: on_nudge(1, 0), **btn_cfg
        ).grid(row=1, column=2, padx=6, pady=4)
        tk.Button(
            grid, text="▼ XUỐNG", command=lambda: on_nudge(0, 1), **btn_cfg
        ).grid(row=2, column=1, padx=6, pady=4)

    def update_offset_text(self, offset_x: float, offset_y: float):
        self.lbl_offset.config(
            text=(
                f"X (Trái/Phải): {offset_x:+.2f} mm    |    "
                f"Y (Lên/Xuống): {offset_y:+.2f} mm"
            )
        )