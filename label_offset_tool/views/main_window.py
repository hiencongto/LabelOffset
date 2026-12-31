import os
import sys
import shutil
import tempfile
import subprocess
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import getpass

try:
    import pythoncom
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

from config import (
    APP_VERSION,
    BASE_DIR,
    CONFIG_PATH,
    DEFAULT_CONFIG,
    load_config,
    save_config,
    load_db_config,
    HAS_PIL,
)
from services.mes_detector import auto_detect_mes_dir
from database.database import detect_active_label_from_db, get_local_ips
from services.offset_manager import load_offsets, save_offsets, write_log
from services.update_manager import check_and_apply_update
from services.bartender_service import BarTenderService
from services.printer_service import PrinterDarknessService
from views.components.mes_panel import MESPanel
from views.components.file_selector import FileSelector
from views.components.offset_controls import OffsetControls
from views.components.darkness_controls import DarknessControls
from views.components.preview_canvas import PreviewCanvas


class LabelOffsetApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.employee_id = self._ask_employee_id()
        if not self.employee_id:
            self.destroy()
            return
        self.title(f"Căn chỉnh lệch tem - Chuyền sản xuất (v{APP_VERSION}) - NV: {self.employee_id}")
        self.geometry("900x665")
        self.resizable(False, False)

        self.cfg = load_config(CONFIG_PATH)
        self.cfg["db"] = load_db_config(CONFIG_PATH)
        self.mes_dir = self._resolve(self.cfg.get("mes_dir", ""))
        self.master_dir = self._resolve(self.cfg.get("master_dir", "Master"))
        self.temp_dir = self._resolve(self.cfg.get("temp_dir", "Temp"))
        self.log_path = self._resolve(self.cfg.get("log_file", "logs/offset_history.log"))
        self.state_path = self._resolve(self.cfg.get("state_file", "offsets.json"))
        self.auto_backup = bool(self.cfg.get("auto_backup_from_mes", True))
        self.max_offset = float(self.cfg.get("max_offset_mm", 5.0))
        self.max_darkness = int(self.cfg.get("max_darkness", 20))
        self.default_darkness = int(self.cfg.get("default_darkness", 10))
        self.sample_values = self.cfg.get("sample_values", {})

        self.bt = BarTenderService(
            progids=self.cfg.get("bartender_progids", ["Bartender.application.7"]),
            units_mm=int(self.cfg.get("bt_units_mm", 3)),
            printer_name=self.cfg.get("printer_name", ""),
        )
        self.printer_darkness = PrinterDarknessService(
            printer_name=self.cfg.get("printer_name", ""),
            devmode_offset=self.cfg.get("darkness_devmode_offset"),
        )

        self.offsets = load_offsets(self.state_path)
        self.current_file = tk.StringVar()
        self.mes_dir_var = tk.StringVar(value=self.mes_dir or "(Chưa cấu hình thư mục MES)")
        self.step_var = tk.DoubleVar(value=float(self.cfg.get("default_step_mm", 0.5)))
        self.darkness_var = tk.IntVar(value=self.default_darkness)
        self.darkness_locked = False
        self.offset_x = 0.0
        self.offset_y = 0.0

        os.makedirs(self.master_dir, exist_ok=True)
        if not self.mes_dir or not os.path.isdir(self.mes_dir):
            detected = auto_detect_mes_dir(BASE_DIR)
            if detected:
                self.mes_dir = detected
                self.mes_dir_var.set(detected)
                self.cfg["mes_dir"] = detected
                save_config(CONFIG_PATH, self.cfg)

        self._build_ui()
        self._refresh_files()

    def _resolve(self, p: str) -> str:
        if not p:
            return ""
        if os.path.isabs(p):
            return p
        return os.path.normpath(os.path.join(BASE_DIR, p))

    def _build_ui(self):
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)

        left = ttk.Frame(body, width=470)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        right = ttk.Frame(body)
        right.pack(side="right", fill="both", expand=True, padx=(0, 12), pady=6)

        pad = {"padx": 14, "pady": 6}

        # --- MES panel ---
        self.mes_panel = MESPanel(
            left,
            mes_dir_var=self.mes_dir_var,
            base_dir=BASE_DIR,
            on_detect=self._on_mes_detected,
            on_choose=self._on_mes_chosen,
        )
        self.mes_panel.pack(fill="x", **pad)

        # --- File selector ---
        self.file_selector = FileSelector(
            left,
            current_file_var=self.current_file,
            on_refresh=self._refresh_files,
            on_file_selected=self._on_file_selected,
        )
        self.file_selector.pack(fill="x", **pad)

        # --- Offset controls ---
        self.offset_controls = OffsetControls(
            left,
            max_offset=self.max_offset,
            step_options=self.cfg.get("step_options_mm", [0.1, 0.5, 1.0]),
            step_var=self.step_var,
            on_nudge=self._nudge,
            on_reset=self._reset_offset,
        )
        self.offset_controls.pack(fill="x", **pad)

        # --- Darkness controls ---
        self.darkness_controls = DarknessControls(
            left,
            max_darkness=self.max_darkness,
            darkness_var=self.darkness_var,
            on_change=self._on_darkness_changed,
            on_calibrate=self._on_calibrate_darkness,
        )
        self.darkness_controls.pack(fill="x", **pad)

        # --- Action buttons ---
        frm_act = ttk.Frame(left)
        frm_act.pack(fill="x", padx=14, pady=10)
        tk.Button(
            frm_act,
            text="🖨  IN THỬ TEM MẪU",
            bg="#2e86c1",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            height=2,
            command=self._on_test_print,
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))
        tk.Button(
            frm_act,
            text="💾  LƯU ÁP DỤNG",
            bg="#229954",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            height=2,
            command=self._on_save,
        ).pack(side="right", fill="x", expand=True, padx=(6, 0))

        # --- Preview canvas ---
        self.preview_canvas = PreviewCanvas(
            right,
            on_load_preview=self._load_preview_image,
        )
        self.preview_canvas.pack(fill="both", expand=True)

        # --- Footer (dưới cùng) ---
        ttk.Label(
            self,
            text="© 2026 · Phát triển bởi Bộ phận IT",
            relief="sunken",
            anchor="center",
            font=("Segoe UI", 8),
        ).pack(side="bottom", fill="x")

        # --- Status bar ---
        self.lbl_status = ttk.Label(self, text="Sẵn sàng.", relief="sunken", anchor="w")
        self.lbl_status.pack(side="bottom", fill="x")

        self.after(150, self._draw_placeholder)


    def _ask_employee_id(self) -> str:
        dlg = tk.Toplevel(self)
        dlg.title("Đăng nhập")
        dlg.geometry("340x150")
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()

        ttk.Label(dlg, text="Vui lòng nhập mã nhân viên:").pack(pady=(20, 6))
        var = tk.StringVar()
        entry = ttk.Entry(dlg, textvariable=var, width=30)
        entry.pack()
        entry.focus_set()

        result = {"id": ""}

        def ok():
            val = var.get().strip()
            if not val:
                messagebox.showwarning("Thiếu mã", "Vui lòng nhập mã nhân viên.", parent=dlg)
                return
            result["id"] = val
            dlg.destroy()

        btn = ttk.Button(dlg, text="Xác nhận", command=ok)
        btn.pack(pady=12)
        dlg.bind("<Return>", lambda e: ok())

        self.wait_window(dlg)
        return result["id"]
 
    def _set_status(self, text: str):
        self.lbl_status.config(text=text)
        self.update_idletasks()

    def _update_offset_label(self):
        self.offset_controls.update_offset_text(self.offset_x, self.offset_y)
        self.preview_canvas.move_image(self.offset_x, self.offset_y)

    def _on_mes_detected(self, detected: str):
        self.mes_dir = detected
        self.cfg["mes_dir"] = detected
        save_config(CONFIG_PATH, self.cfg)
        self._refresh_files()
        self._set_status(f"Đã tự tìm thấy thư mục MES: {detected}")

    def _on_mes_chosen(self, selected: str):
        self.mes_dir = selected
        self.cfg["mes_dir"] = selected
        save_config(CONFIG_PATH, self.cfg)
        self._refresh_files()

    def _load_preview_image(self):
        fname = self.current_file.get()
        if not fname:
            messagebox.showwarning("Chưa chọn tem", "Vui lòng chọn phôi tem.")
            return
        try:
            master_path = self._ensure_master_file(fname)
            out_png = os.path.join(self.temp_dir, f"_preview_{os.path.splitext(fname)[0]}.png")
            self._set_status("Đang xuất ảnh xem trước từ BarTender...")
            img_path, w_mm, h_mm = self.bt.export_preview(
                master_path, out_png, self.sample_values
            )
            self.preview_canvas.load_image(img_path, w_mm, h_mm)
            self._update_offset_label()
            self._set_status("Đã tải ảnh xem trước — bấm mũi tên để xem độ lệch tức thì.")
        except Exception as exc:
            self._set_status("Lỗi khi tải ảnh xem trước.")
            messagebox.showerror("Lỗi xem trước", str(exc))

    def _move_preview_image(self):
        self.preview_canvas.move_image(self.offset_x, self.offset_y)

    def _auto_find_mes_dir(self):
        self._set_status("Đang tự động dò tìm thư mục MES...")
        detected = auto_detect_mes_dir(BASE_DIR)
        if detected:
            self.mes_dir = detected
            self.mes_dir_var.set(detected)
            self.cfg["mes_dir"] = detected
            save_config(CONFIG_PATH, self.cfg)
            self._refresh_files()
            self._set_status(f"Đã tự tìm thấy thư mục MES: {detected}")
        else:
            self._set_status("Không tự tìm thấy — vui lòng mở MES rồi thử lại hoặc bấm 'Chọn...'.")
            messagebox.showinfo(
                "Không tự tìm thấy",
                "Không tìm thấy thư mục chứa phôi .btw.\n\n"
                "Hãy mở phần mềm MES rồi bấm 'Tự tìm' lại, hoặc bấm 'Chọn...' để trỏ tay.",
            )

    def _choose_mes_dir(self):
        selected = filedialog.askdirectory(
            title="Chọn thư mục chứa file .exe và phôi .btw của MES"
        )
        if not selected:
            return
        self.mes_dir = os.path.normpath(selected)
        self.mes_dir_var.set(self.mes_dir)
        self.cfg["mes_dir"] = self.mes_dir
        save_config(CONFIG_PATH, self.cfg)
        self._refresh_files()

    def _ensure_master_file(self, fname: str) -> str:
        master_path = os.path.join(self.master_dir, fname)
        if not os.path.exists(master_path):
            if self.auto_backup and self.mes_dir:
                src_path = os.path.join(self.mes_dir, fname)
                if os.path.exists(src_path):
                    os.makedirs(self.master_dir, exist_ok=True)
                    shutil.copy2(src_path, master_path)
                    self._set_status(f"Đã tự sao lưu bản gốc: {fname} -> Master\\\\")
                    return master_path
            raise FileNotFoundError(
                f"Không tìm thấy phôi gốc '{fname}' trong Master\\\\ hoặc thư mục MES."
            )
        return master_path

    def _match_file_ignore_case(self, target_name: str, files: list) -> str:
        if not target_name:
            return ""
        target_low = target_name.lower()
        for f in files:
            if f.lower() == target_low:
                return f
        return ""
 
 
    def _cleanup_temp_images(self):
        if not self.temp_dir or not os.path.isdir(self.temp_dir):
            return
        for entry in os.listdir(self.temp_dir):
            if entry.lower().endswith((".png", ".bmp")):
                try:
                    os.remove(os.path.join(self.temp_dir, entry))
                except Exception:
                    pass

    def _refresh_files(self):
        found = set()
        if self.mes_dir and os.path.isdir(self.mes_dir):
            for f in os.listdir(self.mes_dir):
                if f.lower().endswith(".btw"):
                    found.add(f)
        if os.path.isdir(self.master_dir):
            for f in os.listdir(self.master_dir):
                if f.lower().endswith(".btw"):
                    found.add(f)

        files = sorted(found)
        self.file_selector.set_values(files)

        from database.database import detect_active_label_from_db
        ab_info = detect_active_label_from_db(self.cfg.get("db", {}))
        matched_ab_file = ""
        if ab_info and not ab_info.get("_error") and not ab_info.get("_no_record"):
            candidates = [
                ab_info.get("btw_name", ""),
                f"{ab_info.get('p_qad_no', '')}.btw" if ab_info.get("p_qad_no") else "",
                f"{ab_info.get('product_name', '')}.btw" if ab_info.get("product_name") else "",
            ]
            for cand in candidates:
                matched_ab_file = self._match_file_ignore_case(cand, files)
                if matched_ab_file:
                    break

            line_txt = f" | Chuyền: {ab_info['p_line']}" if ab_info.get("p_line") else ""
            if matched_ab_file:
                self.file_selector.set_ab_text(
                    f"AB đang dùng: {matched_ab_file}{line_txt} (IP: {ab_info.get('ip', '')})",
                    "#1e8449",
                )
            else:
                expected = ab_info.get("btw_name") or ab_info.get("p_qad_no") or "(không rõ)"
                self.file_selector.set_ab_text(
                    f"AB đang dùng: {expected} — chưa thấy file trong thư mục MES", "#b7791f"
                )
        elif ab_info.get("_no_record"):
            ips_str = ", ".join(ab_info.get("ips", []))
            self.file_selector.set_ab_text(
                f"Chưa có lịch sử in trên IP ({ips_str}) — chọn tem thủ công", "#666"
            )
        elif ab_info.get("_error"):
            self.file_selector.set_ab_text("Không kết nối được DB MES — chọn tem thủ công", "#666")
        else:
            self.file_selector.set_ab_text("Tự nhận diện DB đang tắt — chọn tem thủ công", "#666")

        if files:
            if matched_ab_file:
                self.current_file.set(matched_ab_file)
            elif self.current_file.get() not in files:
                self.current_file.set(files[0])
            self._on_file_selected()
            if matched_ab_file:
                self._set_status(f"Đã tự động chọn đúng tem AB đang dùng: {matched_ab_file}")
            else:
                self._set_status(f"Tìm thấy {len(files)} phôi tem .btw.")
        else:
            self.current_file.set("")
            self.offset_x = 0.0
            self.offset_y = 0.0
            self._update_offset_label()
            self._load_darkness_state()
            self._set_status("Chưa có file .btw — bấm 'Chọn...' để trỏ tới thư mục MES.")

    def _on_file_selected(self):
        self._cleanup_temp_images()
        fname = self.current_file.get()
        saved = self.offsets.get(fname, {"x": 0.0, "y": 0.0})
        self.offset_x = float(saved.get("x", 0.0))
        self.offset_y = float(saved.get("y", 0.0))
        self.preview_canvas.clear()
        self._update_offset_label()
        self._load_darkness_state()

    def _load_darkness_state(self):
        fname = self.current_file.get()
        saved = self.offsets.get(fname, {}) if fname else {}
        drv_val = self.printer_darkness.read_driver_darkness()

        if drv_val is not None:
            if drv_val > self.max_darkness:
                self.darkness_locked = True
                self.darkness_controls.update_state(drv_val, locked=True, source_note="Driver Citizen")
                return
            if "darkness" in saved:
                saved_val = int(saved["darkness"])
                if saved_val > self.max_darkness:
                    self.darkness_locked = True
                    self.darkness_controls.update_state(saved_val, locked=True, source_note="offsets.json")
                    return
                self.darkness_locked = False
                self.darkness_controls.update_state(saved_val, locked=False, source_note="Driver Citizen")
            else:
                self.darkness_locked = False
                self.darkness_controls.update_state(drv_val, locked=False, source_note="Driver Citizen")
            return

        val = int(saved.get("darkness", self.default_darkness))
        if val > self.max_darkness:
            self.darkness_locked = True
            self.darkness_controls.update_state(val, locked=True, source_note="offsets.json")
        else:
            self.darkness_locked = False
            self.darkness_controls.update_state(val, locked=False, source_note="Setting app")

    def _on_darkness_changed(self, new_val: int):
        note = "Driver Citizen" if self.printer_darkness.devmode_offset is not None else "Setting app"
        self.darkness_controls.update_state(new_val, locked=False, source_note=note)
        self._set_status("Đã chỉnh tạm độ đậm nhạt — bấm 'In thử tem mẫu' hoặc 'Lưu áp dụng'.")

    def _on_calibrate_darkness(self):
        printer_name = self.printer_darkness.resolve_printer_name()
        if not printer_name:
            messagebox.showwarning("Chưa thấy máy in", "Không tìm thấy máy in Windows để dò Driver.")
            return
        messagebox.showinfo(
            "Dò Driver Citizen",
            f"Máy in: {printer_name}\n\n"
            "Cửa sổ Printing Preferences sẽ mở ra.\n"
            "Hãy vào mục Darkness (Độ đậm nhạt), đổi đi 1 mức (ví dụ 10 → 11) rồi bấm OK.",
        )
        try:
            res = self.printer_darkness.calibrate_driver_darkness(self.winfo_id())
            if not res:
                messagebox.showinfo(
                    "Chưa phát hiện thay đổi",
                    "Không phát hiện thay đổi Darkness trong Driver (hoặc bạn đã bấm Cancel).",
                )
                return
            idx, val = res
            self.cfg["darkness_devmode_offset"] = idx
            save_config(CONFIG_PATH, self.cfg)
            self._load_darkness_state()
            messagebox.showinfo(
                "Dò thành công",
                f"Đã nhận diện vị trí Darkness trong Driver (offset={idx}, giá trị={val}).\n"
                "Từ giờ app sẽ đọc/ghi trực tiếp độ đậm nhạt lên Driver!",
            )
        except Exception as exc:
            messagebox.showerror("Lỗi dò Driver", str(exc))

    def _nudge(self, dir_x: int, dir_y: int):
        if not self.current_file.get():
            return
        step = float(self.step_var.get())
        new_x = round(self.offset_x + dir_x * step, 2)
        new_y = round(self.offset_y + dir_y * step, 2)
        new_x = max(-self.max_offset, min(self.max_offset, new_x))
        new_y = max(-self.max_offset, min(self.max_offset, new_y))
        self.offset_x = new_x
        self.offset_y = new_y
        self._update_offset_label()
        self._set_status("Đã chỉnh tạm — bấm 'In thử tem mẫu' hoặc 'Lưu áp dụng'.")

    def _reset_offset(self):
        if not self.current_file.get():
            return
        self.offset_x = 0.0
        self.offset_y = 0.0
        self._update_offset_label()
        self._set_status("Đã đưa về gốc (0, 0) — bấm 'Lưu áp dụng' để cập nhật.")

    def _on_test_print(self):
        fname = self.current_file.get()
        if not fname:
            from tkinter import messagebox
            messagebox.showwarning("Chưa chọn tem", "Vui lòng chọn phôi tem.")
            return
        try:
            if not self.darkness_locked and self.printer_darkness.devmode_offset is not None:
                self.printer_darkness.write_driver_darkness(int(self.darkness_var.get()))
            master_path = self._ensure_master_file(fname)
            temp_path = os.path.join(self.temp_dir, f"_preview_{fname}")
            self._set_status("Đang tạo bản xem thử và gửi in...")
            moved = self.bt.test_print(
                master_path, temp_path, self.offset_x, self.offset_y, self.sample_values
            )
            self._set_status(f"Đã gửi in thử ({moved} đối tượng đã dịch).")
        except Exception as exc:
            self._set_status("Lỗi khi in thử.")
            from tkinter import messagebox
            messagebox.showerror("Lỗi in thử", str(exc))

    def _on_save(self):
        fname = self.current_file.get()
        if not fname:
            from tkinter import messagebox
            messagebox.showwarning("Chưa chọn tem", "Vui lòng chọn phôi tem.")
            return
        if not self.mes_dir or not os.path.isdir(self.mes_dir):
            from tkinter import messagebox
            messagebox.showwarning(
                "Chưa cấu hình thư mục MES",
                "Vui lòng bấm 'Chọn...' để trỏ tới thư mục MES trước khi lưu.",
            )
            return
        from tkinter import messagebox
        darkness_val = int(self.darkness_var.get())
        dark_msg = f"{darkness_val} (Đã khóa > {self.max_darkness})" if self.darkness_locked else f"{darkness_val}"
        if not messagebox.askyesno(
            "Xác nhận lưu",
            f"Lưu cấu hình cho phôi '{fname}'?\n\n"
            f"X: {self.offset_x:+.2f} mm\n"
            f"Y: {self.offset_y:+.2f} mm\n"
            f"Độ đậm nhạt: {dark_msg}",
        ):
            return
        dest_path = os.path.join(self.mes_dir, fname)
        old_saved = self.offsets.get(fname, {"x": 0.0, "y": 0.0})
        old_xy = (float(old_saved.get("x", 0.0)), float(old_saved.get("y", 0.0)))
        new_xy = (self.offset_x, self.offset_y)
        old_darkness = old_saved.get("darkness", self.default_darkness)
        new_darkness = old_darkness if self.darkness_locked else darkness_val
        try:
            if not self.darkness_locked and self.printer_darkness.devmode_offset is not None:
                self.printer_darkness.write_driver_darkness(darkness_val)
            master_path = self._ensure_master_file(fname)
            self._set_status("Đang áp dụng độ lệch và lưu phôi tem...")
            moved = self.bt.generate_offset_file(
                master_path, dest_path, self.offset_x, self.offset_y
            )
            from datetime import datetime
            import getpass
            self.offsets[fname] = {
                "x": self.offset_x,
                "y": self.offset_y,
                "darkness": int(new_darkness),
                "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "updated_by": self.employee_id,
            }
            from services.offset_manager import save_offsets, write_log
            save_offsets(self.state_path, self.offsets)
            write_log(
                self.log_path,
                fname,
                old_xy,
                new_xy,
                "SAVE",
                self.employee_id,
                old_darkness=old_darkness,
                new_darkness=new_darkness,
            )
            self._set_status(f"Đã lưu thành công ({moved} đối tượng đã dịch).")
            messagebox.showinfo(
                "Thành công",
                f"Đã lưu độ lệch cho '{fname}'.\n"
                f"Số đối tượng đã dịch: {moved}\n"
                f"File xuất: {dest_path}",
            )
        except Exception as exc:
            self._set_status("Lỗi khi lưu.")
            messagebox.showerror("Lỗi lưu phôi tem", str(exc))

    def _ensure_master_file(self, fname: str) -> str:
        master_path = os.path.join(self.master_dir, fname)
        if not os.path.exists(master_path):
            if self.auto_backup and self.mes_dir:
                src_path = os.path.join(self.mes_dir, fname)
                if os.path.exists(src_path):
                    os.makedirs(self.master_dir, exist_ok=True)
                    import shutil
                    shutil.copy2(src_path, master_path)
                    self._set_status(f"Đã tự sao lưu bản gốc: {fname} -> Master\\")
                    return master_path
            raise FileNotFoundError(
                f"Không tìm thấy phôi gốc '{fname}' trong Master\\ hoặc thư mục MES."
            )
        return master_path

    def _draw_placeholder(self):
        self.preview_canvas._draw_placeholder()