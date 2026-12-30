import os
import tkinter as tk
from tkinter import ttk, messagebox

from config import HAS_PIL


class PreviewCanvas(ttk.LabelFrame):
    """Khung xem trước trực quan tem (canvas + nút tải ảnh)."""

    def __init__(self, parent, on_load_preview, *args, **kwargs):
        super().__init__(parent, text="Xem trước trực quan (mô phỏng vị trí trên tem)", *args, **kwargs)
        self.on_load_preview = on_load_preview

        self.preview_photo = None
        self.preview_img_id = None
        self.label_w_mm = 100.0
        self.label_h_mm = 50.0
        self.preview_base_cx = 0.0
        self.preview_base_cy = 0.0
        self.preview_px_per_mm = 3.0

        self.canvas = tk.Canvas(self, bg="#e5e8e8", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        prev_bar = ttk.Frame(self)
        prev_bar.pack(fill="x", padx=8, pady=(0, 8))

        self.lbl_prev_info = ttk.Label(prev_bar, text="Chưa tải ảnh xem trước.", foreground="#555")
        self.lbl_prev_info.pack(side="left")

        ttk.Button(
            prev_bar,
            text="🖼 Tải ảnh xem trước",
            command=on_load_preview,
        ).pack(side="right")

        self.after_id = self.after(150, self._draw_placeholder)

    def _draw_placeholder(self):
        self.canvas.delete("all")
        cw = self.canvas.winfo_width() or 380
        ch = self.canvas.winfo_height() or 400
        self.preview_base_cx = cw / 2
        self.preview_base_cy = ch / 2
        self.canvas.create_text(
            cw / 2,
            ch / 2,
            text="Bấm 'Tải ảnh xem trước'\nđể hiển thị hình ảnh phôi tem",
            fill="#666",
            font=("Segoe UI", 10),
            justify="center",
        )

    def load_image(self, img_path: str, w_mm: float, h_mm: float, sample_values=None):
        """Tải ảnh xem trước lên canvas (gọi từ controller)."""
        self.label_w_mm = max(w_mm, 10.0)
        self.label_h_mm = max(h_mm, 10.0)

        cw = max(self.canvas.winfo_width(), 380)
        ch = max(self.canvas.winfo_height(), 400)
        max_w, max_h = cw - 40, ch - 40

        if HAS_PIL:
            from PIL import Image, ImageTk
            with Image.open(img_path) as pil_img:
                iw, ih = pil_img.size
                scale = min(max_w / iw, max_h / ih)
                new_w, new_h = max(1, int(iw * scale)), max(1, int(ih * scale))
                resized = pil_img.resize((new_w, new_h), Image.Resampling.LANCZOS)
                self.preview_photo = ImageTk.PhotoImage(resized)
            disp_w, disp_h = new_w, new_h
        else:
            photo = tk.PhotoImage(file=img_path)
            iw, ih = photo.width(), photo.height()
            factor = max(1, int(max(iw / max_w, ih / max_h) + 0.999))
            if factor > 1:
                photo = photo.subsample(factor, factor)
            self.preview_photo = photo
            disp_w, disp_h = photo.width(), photo.height()

        # Dọn file tạm nếu cần (gọi từ controller để tránh circular import)
        try:
            if os.path.exists(img_path):
                os.remove(img_path)
        except Exception:
            pass

        self.preview_px_per_mm = disp_w / self.label_w_mm
        self.preview_base_cx = cw / 2
        self.preview_base_cy = ch / 2

        self.canvas.delete("all")
        x0 = self.preview_base_cx - disp_w / 2
        y0 = self.preview_base_cy - disp_h / 2
        x1 = self.preview_base_cx + disp_w / 2
        y1 = self.preview_base_cy + disp_h / 2

        self.preview_img_id = self.canvas.create_image(
            self.preview_base_cx, self.preview_base_cy, image=self.preview_photo
        )
        self.canvas.create_rectangle(
            x0, y0, x1, y1, outline="#c0392b", width=2, dash=(6, 4)
        )
        self.canvas.create_line(
            self.preview_base_cx - 8, self.preview_base_cy,
            self.preview_base_cx + 8, self.preview_base_cy,
            fill="#c0392b",
        )
        self.canvas.create_line(
            self.preview_base_cx, self.preview_base_cy - 8,
            self.preview_base_cx, self.preview_base_cy + 8,
            fill="#c0392b",
        )
        self.move_image(0.0, 0.0)
        self.lbl_prev_info.config(
            text=f"Khổ: {self.label_w_mm:.1f} × {self.label_h_mm:.1f} mm  (nét đứt đỏ = mép tem)"
        )

    def move_image(self, offset_x: float, offset_y: float):
        if self.preview_img_id is None:
            return
        dx_px = offset_x * self.preview_px_per_mm
        dy_px = offset_y * self.preview_px_per_mm
        self.canvas.coords(
            self.preview_img_id,
            self.preview_base_cx + dx_px,
            self.preview_base_cy + dy_px,
        )

    def clear(self):
        self.preview_img_id = None
        self.preview_photo = None
        self.lbl_prev_info.config(text="Bấm 'Tải ảnh xem trước' cho phôi này.")
        self._draw_placeholder()

    def set_status(self, text: str):
        self.lbl_prev_info.config(text=text)