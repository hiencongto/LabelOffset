import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import getpass
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import pythoncom
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False


APP_VERSION = "1.0.0"

BASE_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")


def resolve_path(p: str) -> str:
    if not p:
        return ""
    if os.path.isabs(p):
        return p
    return os.path.normpath(os.path.join(BASE_DIR, p))


DEFAULT_CONFIG = {
    "mes_dir": "",
    "master_dir": "Master",
    "temp_dir": "Temp",
    "log_file": "logs/offset_history.log",
    "state_file": "offsets.json",
    "auto_backup_from_mes": True,
    "update_exe_path": r"\\10.21.10.68\it\LabelOffsetTool\LabelOffsetTool.exe",
    "update_version_path": r"\\10.21.10.68\it\LabelOffsetTool\version.json",
    "bartender_progids": [
        "Bartender.application.7",
        "BarTender.Application",
        "Bartender.application.10",
    ],
    "bt_units_mm": 3,
    "max_offset_mm": 5.0,
    "step_options_mm": [0.1, 0.5, 1.0],
    "default_step_mm": 0.5,
    "printer_name": "",
    "db": {
        "enabled": True,
        "server": "",
        "database": "",
        "username": "",
        "password": "",
        "timeout_sec": 3,
        "machine_ip": "",
    },
    "sample_values": {
        "B1": "SAMPLE123456",
        "T1": "MA-HANG-TEST",
        "T2": "TEN SAN PHAM TEST",
        "T3": "2026-12-28",
        "T4": "LINE-01",
        "T5": "SPEC-TEST",
    },
}


def load_config() -> dict:
    if not os.path.exists(CONFIG_PATH):
        save_config(DEFAULT_CONFIG)
        return dict(DEFAULT_CONFIG)
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    merged = dict(DEFAULT_CONFIG)
    merged.update(data)
    db_merged = dict(DEFAULT_CONFIG["db"])
    if isinstance(data.get("db"), dict):
        db_merged.update(data["db"])
    merged["db"] = db_merged
    return merged


def save_config(cfg: dict) -> None:
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def _env_bool(value, default=True):
    if value is None:
        return default
    return str(value).strip().lower() not in ("0", "false", "no", "off", "")


def load_db_config() -> dict:
    """
    Lấy cấu hình DB với ưu tiên: biến môi trường > config.json > DEFAULT_CONFIG.
    Thông tin nhạy cảm (mật khẩu, user, server...) không được hardcode và không đẩy lên git.
    Các biến môi trường hỗ trợ: DB_SERVER, DB_DATABASE, DB_USERNAME, DB_PASSWORD,
    DB_TIMEOUT_SEC, DB_MACHINE_IP, DB_ENABLED.
    """
    db_cfg = dict(DEFAULT_CONFIG.get("db", {}))
    cfg = load_config()
    if isinstance(cfg.get("db"), dict):
        db_cfg.update(cfg.get("db", {}))
    env_map = {
        "DB_SERVER": "server",
        "DB_DATABASE": "database",
        "DB_USERNAME": "username",
        "DB_PASSWORD": "password",
        "DB_TIMEOUT_SEC": "timeout_sec",
        "DB_MACHINE_IP": "machine_ip",
        "DB_ENABLED": "enabled",
    }
    for env_var, key in env_map.items():
        val = os.environ.get(env_var)
        if val is not None and val != "":
            if key == "enabled":
                db_cfg[key] = _env_bool(val, db_cfg.get(key, True))
            elif key == "timeout_sec":
                try:
                    db_cfg[key] = int(val)
                except ValueError:
                    pass
            else:
                db_cfg[key] = val
    return db_cfg


def load_offsets(state_path: str) -> dict:
    if not os.path.exists(state_path):
        return {}
    try:
        with open(state_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_offsets(state_path: str, data: dict) -> None:
    os.makedirs(os.path.dirname(state_path), exist_ok=True)
    with open(state_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def write_log(log_path: str, filename: str, old_xy: tuple, new_xy: tuple, action: str) -> None:
    os.makedirs(os.path.dirname(log_path), exist_ok=True)
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    user = getpass.getuser()
    line = (
        f"{ts} | {action} | user={user} | file={filename} | "
        f"old=({old_xy[0]:+.2f}, {old_xy[1]:+.2f}) mm -> "
        f"new=({new_xy[0]:+.2f}, {new_xy[1]:+.2f}) mm\n"
    )
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(line)


def parse_version(v: str) -> tuple:
    parts = []
    for p in str(v).strip().lstrip("vV").split("."):
        try:
            parts.append(int(p))
        except ValueError:
            parts.append(0)
    return tuple(parts)


def check_and_apply_update(cfg: dict) -> bool:
    """
    Kiểm tra bản cập nhật trên thư mục share nội bộ (chỉ chạy khi đóng gói .exe).
    Trả về True nếu đang tiến hành cập nhật và cần thoát app hiện tại.
    """
    if not getattr(sys, "frozen", False):
        return False

    remote_exe = cfg.get("update_exe_path", "").strip()
    remote_ver_file = cfg.get("update_version_path", "").strip()
    if not remote_exe or not remote_ver_file:
        return False

    try:
        if not os.path.exists(remote_ver_file) or not os.path.exists(remote_exe):
            return False
        with open(remote_ver_file, "r", encoding="utf-8") as f:
            info = json.load(f)
        remote_version = str(info.get("version", "")).strip()
        if not remote_version:
            return False
        if parse_version(remote_version) <= parse_version(APP_VERSION):
            return False

        notes = str(info.get("notes", "")).strip()
        msg = f"Đã có phiên bản mới: v{remote_version} (hiện tại: v{APP_VERSION})."
        if notes:
            msg += f"\n\nNội dung: {notes}"
        msg += "\n\nBạn có muốn cập nhật ngay không?"
        if not messagebox.askyesno("Cập nhật phần mềm", msg):
            return False

        current_exe = os.path.abspath(sys.executable)
        tmp_dir = tempfile.gettempdir()
        staged_exe = os.path.join(tmp_dir, "LabelOffsetTool_update.exe")
        bat_path = os.path.join(tmp_dir, "label_offset_updater.bat")

        shutil.copy2(remote_exe, staged_exe)

        bat_content = f"""@echo off
ping 127.0.0.1 -n 3 > nul
move /y "{staged_exe}" "{current_exe}" > nul
if exist "{current_exe}" (
    start "" "{current_exe}"
)
del "%~f0" > nul 2>&1
"""
        with open(bat_path, "w", encoding="utf-8") as bf:
            bf.write(bat_content)

        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.Popen(
            ["cmd", "/c", bat_path],
            creationflags=creationflags,
            close_fds=True,
        )
        return True
    except Exception:
        # Không chặn app nếu mất mạng nội bộ hoặc server share chưa bật
        return False


def has_btw_files(folder: str) -> bool:
    if not folder or not os.path.isdir(folder):
        return False
    try:
        return any(f.lower().endswith(".btw") for f in os.listdir(folder))
    except Exception:
        return False


def auto_detect_mes_dir(current_base_dir: str) -> str:
    """
    Tự động tìm thư mục MES chứa file *.btw theo thứ tự ưu tiên:
    1. Thư mục hiện tại của tool (nếu đặt chung với MES).
    2. Thư mục của tiến trình đang chạy trên Windows (chỉ cần MES đang mở).
    3. Các thư mục phổ biến trên ổ C:, D:, E: (tối đa 2 cấp).
    """
    # 1. Chính thư mục đang chạy tool
    if has_btw_files(current_base_dir):
        return os.path.normpath(current_base_dir)

    # 2. Quét tiến trình đang chạy qua WMI (không nháy cửa sổ CMD)
    if HAS_WIN32:
        try:
            wmi = win32com.client.GetObject("winmgmts:")
            seen = set()
            for proc in wmi.ExecQuery("SELECT ExecutablePath FROM Win32_Process"):
                exe_path = getattr(proc, "ExecutablePath", None)
                if not exe_path:
                    continue
                lower = exe_path.lower()
                # Bỏ qua thư mục hệ thống Windows để chạy nhanh và tránh nhầm
                if "\\windows\\" in lower or "\\program files\\bartender" in lower:
                    continue
                folder = os.path.normpath(os.path.dirname(exe_path))
                if folder in seen:
                    continue
                seen.add(folder)
                if has_btw_files(folder):
                    return folder
        except Exception:
            pass

    # 3. Quét nhanh các ổ đĩa cố định (tối đa 2 cấp, ưu tiên tên thư mục quen thuộc)
    skip_names = {
        "windows", "program files", "program files (x86)", "programdata",
        "users", "$recycle.bin", "system volume information", "recovery",
        "node_modules", ".git", "temp", "tmp",
    }
    preferred_keywords = ("mes", "hmt", "airbag", "print", "ab", "main")
    candidates = []
    for drive in ("D:\\", "E:\\", "C:\\", "F:\\"):
        if not os.path.isdir(drive):
            continue
        try:
            level1 = [e for e in os.scandir(drive) if e.is_dir(follow_symlinks=False)]
        except Exception:
            continue
        for d1 in level1:
            if d1.name.lower() in skip_names:
                continue
            if has_btw_files(d1.path):
                if any(k in d1.name.lower() for k in preferred_keywords):
                    return os.path.normpath(d1.path)
                candidates.append(os.path.normpath(d1.path))
            try:
                for d2 in os.scandir(d1.path):
                    if not d2.is_dir(follow_symlinks=False):
                        continue
                    if d2.name.lower() in skip_names:
                        continue
                    if has_btw_files(d2.path):
                        if any(
                            k in (d1.name + " " + d2.name).lower()
                            for k in preferred_keywords
                        ):
                            return os.path.normpath(d2.path)
                        candidates.append(os.path.normpath(d2.path))
            except Exception:
                continue

    return candidates[0] if candidates else ""


def get_local_ips() -> list:
    """Lấy danh sách IPv4 của máy hiện tại (loại trừ 127.0.0.1)."""
    ips = []
    try:
        hostname = socket.gethostname()
        for info in socket.getaddrinfo(hostname, None, socket.AF_INET):
            ip = info[4][0]
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except Exception:
        pass
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.20.10.10", 1433))
            ip = s.getsockname()[0]
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.insert(0, ip)
    except Exception:
        pass
    return ips


def detect_active_label_from_db(db_cfg: dict) -> dict:
    """
    Truy vấn DB MES (YN_Airbag) theo IP máy hiện tại để xác định
    mã tem (ITEM_NO.btw) mà hệ thống AB vừa in / đang sử dụng.
    Trả về dict thông tin hoặc {} nếu không xác định được / lỗi kết nối.
    """
    if not HAS_WIN32 or not db_cfg or not db_cfg.get("enabled", True):
        return {}

    server = str(db_cfg.get("server", "")).strip()
    database = str(db_cfg.get("database", "")).strip()
    username = str(db_cfg.get("username", "")).strip()
    password = str(db_cfg.get("password", ""))
    timeout = int(db_cfg.get("timeout_sec", 3) or 3)
    if not server or not database or not username:
        return {}

    manual_ip = str(db_cfg.get("machine_ip", "")).strip()
    ips = [manual_ip] if manual_ip else get_local_ips()
    valid_ips = [ip for ip in ips if all(c in "0123456789." for c in ip) and ip]
    if not valid_ips:
        return {}

    ip_list_sql = ", ".join(f"'{ip}'" for ip in valid_ips)
    sql = f"""
    SELECT TOP 1
        LTRIM(RTRIM(ISNULL(w.p_line, ''))) AS p_line,
        LTRIM(RTRIM(ISNULL(w.IP, ''))) AS ip,
        CASE
            WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date
                THEN LTRIM(RTRIM(ISNULL(p.product_name, '')))
            ELSE LTRIM(RTRIM(ISNULL(w.product_name, '')))
        END AS product_name,
        CASE
            WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date
                THEN LTRIM(RTRIM(ISNULL(p.p_qad_no, '')))
            ELSE LTRIM(RTRIM(ISNULL(w.p_qad_no, '')))
        END AS p_qad_no,
        CASE
            WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date
                THEN LTRIM(RTRIM(ISNULL(cs.ITEM_NO, '')))
            ELSE LTRIM(RTRIM(ISNULL(NULLIF(cs.ITEM_NO, ''), ISNULL(w.item_code, ''))))
        END AS item_no,
        CONVERT(VARCHAR(19),
            CASE
                WHEN p.create_date IS NOT NULL AND p.create_date >= w.create_date THEN p.create_date
                ELSE w.create_date
            END, 120
        ) AS create_date
    FROM AB_worklog w WITH (NOLOCK)
    OUTER APPLY (
        SELECT TOP 1 l.p_qad_no, l.product_name, l.create_date
        FROM print_barcode_log l WITH (NOLOCK)
        WHERE l.p_line = w.p_line
        ORDER BY l.create_date DESC
    ) p
    OUTER APPLY (
        SELECT TOP 1 h.ITEM_NO
        FROM HMT_SEW_CS h WITH (NOLOCK)
        WHERE h.FLAG = 1
          AND (
              (p.create_date IS NOT NULL AND p.create_date >= w.create_date
               AND (h.QAD_NO = LTRIM(RTRIM(p.p_qad_no)) OR h.PRODUCT_NAME = LTRIM(RTRIM(p.product_name))))
              OR ((p.create_date IS NULL OR p.create_date < w.create_date)
                  AND (h.ITEM_NO = LTRIM(RTRIM(w.item_code)) OR h.QAD_NO = LTRIM(RTRIM(w.p_qad_no))))
          )
        ORDER BY CASE WHEN h.P_LINE_NO = w.p_line THEN 0 ELSE 1 END, h.CRE_DA DESC
    ) cs
    WHERE w.IP IN ({ip_list_sql}) AND w.flag <> 2
    ORDER BY w.create_date DESC
    """

    conn = None
    rs = None
    try:
        conn_str = (
            f"Provider=SQLOLEDB.1;Data Source={server};Initial Catalog={database};"
            f"User ID={username};Password={password};"
            f"Connect Timeout={timeout};"
        )
        conn = win32com.client.Dispatch("ADODB.Connection")
        conn.ConnectionTimeout = timeout
        conn.CommandTimeout = timeout
        conn.Open(conn_str)
        rs, _ = conn.Execute(sql)
        if rs is None or rs.EOF:
            return {"_no_record": True, "ips": valid_ips}
        item_no = str(rs.Fields("item_no").Value or "").strip()
        product_name = str(rs.Fields("product_name").Value or "").strip()
        p_qad_no = str(rs.Fields("p_qad_no").Value or "").strip()
        p_line = str(rs.Fields("p_line").Value or "").strip()
        ip = str(rs.Fields("ip").Value or "").strip()
        create_date = str(rs.Fields("create_date").Value or "").strip()
        return {
            "item_no": item_no,
            "btw_name": f"{item_no}.btw" if item_no else "",
            "product_name": product_name,
            "p_qad_no": p_qad_no,
            "p_line": p_line,
            "ip": ip,
            "create_date": create_date,
        }
    except Exception as exc:
        return {"_error": str(exc), "ips": valid_ips}
    finally:
        if rs is not None:
            try:
                rs.Close()
            except Exception:
                pass
        if conn is not None:
            try:
                conn.Close()
            except Exception:
                pass


class BarTenderService:
    """Wrapper COM ẩn để dịch chuyển toàn bộ đối tượng trên phôi .btw gốc."""

    def __init__(self, progids: list, units_mm: int, printer_name: str = ""):
        self.progids = progids
        self.units_mm = units_mm
        self.printer_name = printer_name

    def _create_app(self):
        if not HAS_WIN32:
            raise RuntimeError(
                "Chưa cài thư viện pywin32. Chạy lệnh: pip install -r requirements.txt"
            )
        last_err = None
        for progid in self.progids:
            try:
                bt_app = win32com.client.Dispatch(progid)
                bt_app.Visible = False
                return bt_app
            except Exception as exc:
                last_err = exc
        raise RuntimeError(
            f"Không thể khởi tạo BarTender COM ({', '.join(self.progids)}).\nChi tiết: {last_err}"
        )

    def _apply_offset(self, bt_format, dx_mm: float, dy_mm: float) -> int:
        if abs(dx_mm) < 1e-9 and abs(dy_mm) < 1e-9:
            return 0

        try:
            bt_format.MeasurementUnits = self.units_mm
        except Exception:
            pass

        try:
            objs = bt_format.Objects
        except Exception as exc:
            # BarTender < 9.3 (vd: BarTender 7) không có Format.Objects -> báo lỗi <unknown>.Objects
            if "Objects" in str(exc) or isinstance(exc, AttributeError):
                return self._apply_offset_via_pagesetup(bt_format, dx_mm, dy_mm)
            raise

        count = int(objs.Count)
        moved = 0

        # BarTender COM collection dùng index 1..Count
        for i in range(1, count + 1):
            obj = objs.Item(i)
            try:
                obj.X = float(obj.X) + dx_mm
                obj.Y = float(obj.Y) + dy_mm
                moved += 1
            except Exception:
                continue
        return moved

    def _get_pagesetup_dim(self, ps, prop_name: str) -> float:
        """Đọc thuộc tính kích thước/lề trên PageSetup (hỗ trợ cả BarTender 7 dùng tham số units và bản mới)."""
        val = getattr(ps, prop_name)
        if callable(val):
            try:
                return float(val(self.units_mm))
            except Exception:
                did = ps._oleobj_.GetIDsOfNames(prop_name)
                return float(
                    ps._oleobj_.Invoke(
                        did, 0, pythoncom.DISPATCH_PROPERTYGET, 1, self.units_mm
                    )
                )
        return float(val)

    def _set_pagesetup_dim(self, ps, prop_name: str, value: float) -> None:
        """Ghi thuộc tính kích thước/lề trên PageSetup (hỗ trợ cả BarTender 7 dùng tham số units và bản mới)."""
        cur = getattr(ps, prop_name)
        if callable(cur):
            did = ps._oleobj_.GetIDsOfNames(prop_name)
            ps._oleobj_.Invoke(
                did, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, self.units_mm, float(value)
            )
        else:
            setattr(ps, prop_name, float(value))

    def _apply_offset_via_pagesetup(self, bt_format, dx_mm: float, dy_mm: float) -> int:
        """
        Fallback cho BarTender cũ (< 9.3, như BarTender 7) không có Format.Objects:
        dịch chuyển toàn bộ tem thông qua lề PageSetup (MarginLeft / MarginTop).
        """
        try:
            ps = bt_format.PageSetup
        except Exception as exc:
            raise RuntimeError(
                "Phiên bản BarTender đang cài không hỗ trợ Format.Objects hoặc PageSetup.\n"
                f"Chi tiết: {exc}"
            ) from exc

        try:
            ps.Units = self.units_mm
        except Exception:
            pass

        ml = self._get_pagesetup_dim(ps, "MarginLeft")
        mt = self._get_pagesetup_dim(ps, "MarginTop")
        mr = self._get_pagesetup_dim(ps, "MarginRight")
        mb = self._get_pagesetup_dim(ps, "MarginBottom")

        new_ml = round(ml + dx_mm, 3)
        new_mt = round(mt + dy_mm, 3)

        if new_ml < 0 or new_mt < 0:
            raise RuntimeError(
                "Phiên bản BarTender trên máy (BarTender < 9.3) không hỗ trợ thuộc tính "
                "Format.Objects để dịch từng đối tượng, nên chỉ có thể dịch qua lề PageSetup (>= 0 mm).\n\n"
                f"Lề hiện tại: MarginLeft = {ml:.2f} mm, MarginTop = {mt:.2f} mm.\n"
                f"Không thể đặt lề âm: MarginLeft = {new_ml:.2f} mm, MarginTop = {new_mt:.2f} mm.\n\n"
                "Giải pháp: Nâng cấp BarTender lên bản 9.3+ (hoặc 10.x), hoặc chỉnh offset âm "
                "trong Printer Driver / phôi gốc."
            )

        new_mr = max(0.0, round(mr - dx_mm, 3))
        new_mb = max(0.0, round(mb - dy_mm, 3))

        self._set_pagesetup_dim(ps, "MarginLeft", new_ml)
        self._set_pagesetup_dim(ps, "MarginTop", new_mt)
        try:
            self._set_pagesetup_dim(ps, "MarginRight", new_mr)
            self._set_pagesetup_dim(ps, "MarginBottom", new_mb)
        except Exception:
            pass

        try:
            if not bool(ps.Valid):
                raise RuntimeError(
                    "Không thể dịch chuyển lề tem (PageSetup.Valid = False). "
                    "Độ lệch vượt quá khổ giấy hoặc bị khóa kích thước tem trong BarTender 7."
                )
        except AttributeError:
            pass

        return 1

    def _apply_sample_values(self, bt_format, sample_values: dict) -> None:
        for key, val in sample_values.items():
            try:
                bt_format.SetNamedSubStringValue(key, str(val))
            except Exception:
                continue

    def _save_as(self, bt_format, dest_path: str) -> None:
        os.makedirs(os.path.dirname(dest_path), exist_ok=True)
        bt_format.SaveAs(dest_path, True)

    def generate_offset_file(self, master_path: str, dest_path: str, dx_mm: float, dy_mm: float) -> int:
        bt_app = None
        bt_format = None
        try:
            bt_app = self._create_app()
            bt_format = bt_app.Formats.Open(master_path, False, "")
            moved = self._apply_offset(bt_format, dx_mm, dy_mm)
            self._save_as(bt_format, dest_path)
            return moved
        finally:
            if bt_format is not None:
                try:
                    bt_format.Close(1)
                except Exception:
                    pass
            if bt_app is not None:
                try:
                    bt_app.Quit(1)
                except Exception:
                    pass

    def test_print(
        self,
        master_path: str,
        temp_path: str,
        dx_mm: float,
        dy_mm: float,
        sample_values: dict,
    ) -> int:
        bt_app = None
        bt_format = None
        try:
            bt_app = self._create_app()
            bt_format = bt_app.Formats.Open(master_path, False, "")
            moved = self._apply_offset(bt_format, dx_mm, dy_mm)
            if self.printer_name:
                try:
                    bt_format.PrintSetup.PrinterName = self.printer_name
                except Exception:
                    try:
                        bt_format.Printer = self.printer_name
                    except Exception:
                        pass
            self._apply_sample_values(bt_format, sample_values)
            self._save_as(bt_format, temp_path)
            bt_format.PrintOut(False, False)
            return moved
        finally:
            if bt_format is not None:
                try:
                    bt_format.Close(1)
                except Exception:
                    pass
            if bt_app is not None:
                try:
                    bt_app.Quit(1)
                except Exception:
                    pass

    def export_preview(
        self, master_path: str, img_path: str, sample_values: dict
    ) -> tuple:
        """
        Xuất ảnh xem trước từ phôi gốc bằng BarTender COM.
        Trả về (img_path, label_width_mm, label_height_mm).
        """
        bt_app = None
        bt_format = None
        os.makedirs(os.path.dirname(img_path), exist_ok=True)
        try:
            bt_app = self._create_app()
            bt_format = bt_app.Formats.Open(master_path, False, "")
            try:
                bt_format.MeasurementUnits = self.units_mm
            except Exception:
                pass
            self._apply_sample_values(bt_format, sample_values)

            # Lấy kích thước tem (mm) nếu BarTender cung cấp
            w_mm, h_mm = 100.0, 50.0
            try:
                ps = bt_format.PageSetup
                w_mm = self._get_pagesetup_dim(ps, "LabelWidth") or 100.0
                h_mm = self._get_pagesetup_dim(ps, "LabelHeight") or 50.0
            except Exception:
                pass

            # ExportToFile(FileName, ImageType, Colors, Resolution, SaveOptions)
            # Colors: 24 = 24-bit color (fallback 1 = mono)
            # Resolution: 0 = screen DPI
            # SaveOptions: 1 = btDoNotSaveChanges
            exported = False
            last_err = None
            for colors in (24, 1):
                try:
                    bt_format.ExportToFile(img_path, "PNG", colors, 0, 1)
                    exported = True
                    break
                except Exception as exc:
                    last_err = exc
            if not exported:
                # Fallback sang BMP nếu BarTender cũ không hỗ trợ PNG
                bmp_path = os.path.splitext(img_path)[0] + ".bmp"
                bt_format.ExportToFile(bmp_path, "BMP", 24, 0, 1)
                return bmp_path, w_mm, h_mm
            return img_path, w_mm, h_mm
        finally:
            if bt_format is not None:
                try:
                    bt_format.Close(1)
                except Exception:
                    pass
            if bt_app is not None:
                try:
                    bt_app.Quit(1)
                except Exception:
                    pass


class LabelOffsetApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Căn chỉnh lệch tem - Chuyền sản xuất (v{APP_VERSION})")
        self.geometry("900x565")
        self.resizable(False, False)

        self.cfg = load_config()
        # Cấu hình DB ưu tiên từ biến môi trường, không lưu thông tin nhạy cảm vào git
        self.cfg["db"] = load_db_config()
        self.mes_dir = resolve_path(self.cfg.get("mes_dir", ""))
        self.master_dir = resolve_path(self.cfg.get("master_dir", "Master"))
        self.temp_dir = resolve_path(self.cfg.get("temp_dir", "Temp"))
        self.log_path = resolve_path(self.cfg.get("log_file", "logs/offset_history.log"))
        self.state_path = resolve_path(self.cfg.get("state_file", "offsets.json"))
        self.auto_backup = bool(self.cfg.get("auto_backup_from_mes", True))
        self.max_offset = float(self.cfg.get("max_offset_mm", 5.0))
        self.sample_values = self.cfg.get("sample_values", {})

        self.bt = BarTenderService(
            progids=self.cfg.get("bartender_progids", ["Bartender.application.7"]),
            units_mm=int(self.cfg.get("bt_units_mm", 3)),
            printer_name=self.cfg.get("printer_name", ""),
        )

        self.offsets = load_offsets(self.state_path)
        self.current_file = tk.StringVar()
        self.mes_dir_var = tk.StringVar(value=self.mes_dir or "(Chưa cấu hình thư mục MES)")
        self.step_var = tk.DoubleVar(value=float(self.cfg.get("default_step_mm", 0.5)))
        self.offset_x = 0.0
        self.offset_y = 0.0

        # Dữ liệu cho khung xem trước trực quan
        self.preview_photo = None
        self.preview_img_id = None
        self.label_w_mm = 100.0
        self.label_h_mm = 50.0
        self.preview_base_cx = 0.0
        self.preview_base_cy = 0.0
        self.preview_px_per_mm = 3.0

        os.makedirs(self.master_dir, exist_ok=True)
        # Nếu chưa cấu hình (hoặc đường dẫn cũ không còn tồn tại), tự động dò tìm thư mục MES
        if not self.mes_dir or not os.path.isdir(self.mes_dir):
            detected = auto_detect_mes_dir(BASE_DIR)
            if detected:
                self.mes_dir = detected
                self.mes_dir_var.set(detected)
                self.cfg["mes_dir"] = detected
                save_config(self.cfg)
        self._build_ui()
        self._refresh_files()

    def _build_ui(self):
        # Chia 2 cột: trái (điều khiển), phải (xem trước tem trực quan)
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)

        left = ttk.Frame(body, width=470)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        right = ttk.Frame(body)
        right.pack(side="right", fill="both", expand=True, padx=(0, 12), pady=6)

        pad = {"padx": 14, "pady": 6}

        # Thư mục MES (tự dò hoặc chọn tay)
        frm_dir = ttk.LabelFrame(left, text="Thư mục MES đang chạy (tự quét phôi .btw)")
        frm_dir.pack(fill="x", **pad)
        ttk.Label(frm_dir, textvariable=self.mes_dir_var, foreground="#444").pack(
            side="left", padx=8, pady=6, fill="x", expand=True
        )
        ttk.Button(frm_dir, text="Chọn...", width=8, command=self._choose_mes_dir).pack(
            side="right", padx=(2, 8), pady=6
        )
        ttk.Button(frm_dir, text="Tự tìm", width=8, command=self._auto_find_mes_dir).pack(
            side="right", padx=(4, 2), pady=6
        )

        # Chọn phôi tem
        frm_top = ttk.LabelFrame(left, text="1. Chọn phôi tem")
        frm_top.pack(fill="x", **pad)
        row_top = ttk.Frame(frm_top)
        row_top.pack(fill="x", padx=8, pady=(8, 4))
        self.cmb_files = ttk.Combobox(
            row_top, textvariable=self.current_file, state="readonly", width=34
        )
        self.cmb_files.pack(side="left", fill="x", expand=True)
        self.cmb_files.bind("<<ComboboxSelected>>", self._on_file_selected)
        ttk.Button(row_top, text="Tải lại", width=8, command=self._refresh_files).pack(
            side="right", padx=(6, 0)
        )
        self.lbl_ab_active = tk.Label(
            frm_top,
            text="Đang kiểm tra tem AB từ DB...",
            font=("Segoe UI", 8),
            fg="#555",
            anchor="w",
        )
        self.lbl_ab_active.pack(fill="x", padx=8, pady=(0, 6))

        # Hiển thị độ lệch
        frm_val = ttk.LabelFrame(
            left, text=f"2. Độ lệch toàn bộ tem (giới hạn ±{self.max_offset:.1f} mm)"
        )
        frm_val.pack(fill="x", **pad)
        self.lbl_offset = tk.Label(
            frm_val,
            text="X (Trái/Phải): +0.00 mm    |    Y (Lên/Xuống): +0.00 mm",
            font=("Segoe UI", 10, "bold"),
            fg="#1a5276",
        )
        self.lbl_offset.pack(pady=8)

        # Chọn bước nhảy
        frm_step = ttk.Frame(left)
        frm_step.pack(fill="x", padx=14, pady=2)
        ttk.Label(frm_step, text="Bước nhảy:").pack(side="left", padx=(4, 8))
        for step in self.cfg.get("step_options_mm", [0.1, 0.5, 1.0]):
            ttk.Radiobutton(
                frm_step,
                text=f"{step} mm",
                value=float(step),
                variable=self.step_var,
            ).pack(side="left", padx=6)

        # 4 nút điều hướng lớn
        frm_pad = ttk.LabelFrame(left, text="3. Dịch chuyển tem")
        frm_pad.pack(fill="x", **pad)
        grid = ttk.Frame(frm_pad)
        grid.pack(pady=10)

        btn_cfg = {"width": 12, "height": 2, "font": ("Segoe UI", 10, "bold")}
        tk.Button(grid, text="▲ LÊN", command=lambda: self._nudge(0, -1), **btn_cfg).grid(
            row=0, column=1, padx=6, pady=4
        )
        tk.Button(grid, text="◄ TRÁI", command=lambda: self._nudge(-1, 0), **btn_cfg).grid(
            row=1, column=0, padx=6, pady=4
        )
        tk.Button(
            grid,
            text="VỀ GỐC\n(0, 0)",
            command=self._reset_offset,
            width=12,
            height=2,
            font=("Segoe UI", 9),
        ).grid(row=1, column=1, padx=6, pady=4)
        tk.Button(grid, text="PHẢI ►", command=lambda: self._nudge(1, 0), **btn_cfg).grid(
            row=1, column=2, padx=6, pady=4
        )
        tk.Button(grid, text="▼ XUỐNG", command=lambda: self._nudge(0, 1), **btn_cfg).grid(
            row=2, column=1, padx=6, pady=4
        )

        # Nút In thử & Lưu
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

        # Cột phải: Xem trước trực quan
        frm_prev = ttk.LabelFrame(right, text="Xem trước trực quan (mô phỏng vị trí trên tem)")
        frm_prev.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(frm_prev, bg="#e5e8e8", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        prev_bar = ttk.Frame(frm_prev)
        prev_bar.pack(fill="x", padx=8, pady=(0, 8))
        self.lbl_prev_info = ttk.Label(prev_bar, text="Chưa tải ảnh xem trước.", foreground="#555")
        self.lbl_prev_info.pack(side="left")
        ttk.Button(
            prev_bar,
            text="🖼 Tải ảnh xem trước",
            command=self._load_preview_image,
        ).pack(side="right")

        # Thanh trạng thái
        self.lbl_status = ttk.Label(self, text="Sẵn sàng.", relief="sunken", anchor="w")
        self.lbl_status.pack(side="bottom", fill="x")

        self.after(150, self._draw_placeholder)

    def _set_status(self, text: str):
        self.lbl_status.config(text=text)
        self.update_idletasks()

    def _update_offset_label(self):
        self.lbl_offset.config(
            text=f"X (Trái/Phải): {self.offset_x:+.2f} mm    |    Y (Lên/Xuống): {self.offset_y:+.2f} mm"
        )
        self._move_preview_image()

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
            self.label_w_mm = max(w_mm, 10.0)
            self.label_h_mm = max(h_mm, 10.0)

            cw = max(self.canvas.winfo_width(), 380)
            ch = max(self.canvas.winfo_height(), 400)
            max_w, max_h = cw - 40, ch - 40

            # Tính tỷ lệ pixel/mm để hiển thị vừa khung
            if HAS_PIL:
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

            try:
                if os.path.exists(img_path):
                    os.remove(img_path)
            except Exception:
                pass

            self.preview_px_per_mm = disp_w / self.label_w_mm
            self.preview_base_cx = cw / 2
            self.preview_base_cy = ch / 2

            self.canvas.delete("all")
            # Vẽ khung cố định của con tem giấy (để thấy độ lệch tương đối so với mép tem)
            x0 = self.preview_base_cx - disp_w / 2
            y0 = self.preview_base_cy - disp_h / 2
            x1 = self.preview_base_cx + disp_w / 2
            y1 = self.preview_base_cy + disp_h / 2

            # Ảnh nội dung tem (sẽ dịch chuyển tức thì khi bấm mũi tên)
            self.preview_img_id = self.canvas.create_image(
                self.preview_base_cx, self.preview_base_cy, image=self.preview_photo
            )
            # Khung mép tem cố định (nét đứt đỏ)
            self.canvas.create_rectangle(
                x0, y0, x1, y1, outline="#c0392b", width=2, dash=(6, 4)
            )
            # Tâm tham chiếu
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
            self._move_preview_image()
            self.lbl_prev_info.config(
                text=f"Khổ: {self.label_w_mm:.1f} × {self.label_h_mm:.1f} mm  (nét đứt đỏ = mép tem)"
            )
            self._set_status("Đã tải ảnh xem trước — bấm mũi tên để xem độ lệch tức thì.")
        except Exception as exc:
            self._set_status("Lỗi khi tải ảnh xem trước.")
            messagebox.showerror("Lỗi xem trước", str(exc))

    def _move_preview_image(self):
        if self.preview_img_id is None:
            return
        dx_px = self.offset_x * self.preview_px_per_mm
        dy_px = self.offset_y * self.preview_px_per_mm
        self.canvas.coords(
            self.preview_img_id,
            self.preview_base_cx + dx_px,
            self.preview_base_cy + dy_px,
        )

    def _auto_find_mes_dir(self):
        self._set_status("Đang tự động dò tìm thư mục MES...")
        detected = auto_detect_mes_dir(BASE_DIR)
        if detected:
            self.mes_dir = detected
            self.mes_dir_var.set(detected)
            self.cfg["mes_dir"] = detected
            save_config(self.cfg)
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
        selected = filedialog.askdirectory(title="Chọn thư mục chứa file .exe và phôi .btw của MES")
        if not selected:
            return
        self.mes_dir = os.path.normpath(selected)
        self.mes_dir_var.set(self.mes_dir)
        self.cfg["mes_dir"] = self.mes_dir
        save_config(self.cfg)
        self._refresh_files()

    def _ensure_master_file(self, fname: str) -> str:
        """
        Đảm bảo luôn có bản gốc trong Master\\.
        Nếu chưa có và bật auto_backup_from_mes, tự sao lưu từ thư mục MES.
        """
        master_path = os.path.join(self.master_dir, fname)
        if not os.path.exists(master_path):
            if self.auto_backup and self.mes_dir:
                src_path = os.path.join(self.mes_dir, fname)
                if os.path.exists(src_path):
                    os.makedirs(self.master_dir, exist_ok=True)
                    shutil.copy2(src_path, master_path)
                    self._set_status(f"Đã tự sao lưu bản gốc: {fname} -> Master\\")
                    return master_path
            raise FileNotFoundError(
                f"Không tìm thấy phôi gốc '{fname}' trong Master\\ hoặc thư mục MES."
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

    def _refresh_files(self):
        # Tự quét phôi .btw từ mes_dir (nếu có), gộp với các phôi đã lưu trong Master\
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
        self.cmb_files["values"] = files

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
                self.lbl_ab_active.config(
                    text=f"AB đang dùng: {matched_ab_file}{line_txt} (IP: {ab_info.get('ip', '')})",
                    fg="#1e8449",
                )
            else:
                expected = ab_info.get("btw_name") or ab_info.get("p_qad_no") or "(không rõ)"
                self.lbl_ab_active.config(
                    text=f"AB đang dùng: {expected} — chưa thấy file trong thư mục MES",
                    fg="#b7791f",
                )
        elif ab_info.get("_no_record"):
            ips_str = ", ".join(ab_info.get("ips", []))
            self.lbl_ab_active.config(
                text=f"Chưa có lịch sử in trên IP ({ips_str}) — chọn tem thủ công",
                fg="#666",
            )
        elif ab_info.get("_error"):
            self.lbl_ab_active.config(
                text="Không kết nối được DB MES — chọn tem thủ công",
                fg="#666",
            )
        else:
            self.lbl_ab_active.config(text="Tự nhận diện DB đang tắt — chọn tem thủ công", fg="#666")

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
            self._set_status("Chưa có file .btw — bấm 'Chọn...' để trỏ tới thư mục MES.")

    def _cleanup_temp_images(self):
        """Xóa các file ảnh xem trước (.png, .bmp) trong thư mục Temp."""
        if not self.temp_dir or not os.path.isdir(self.temp_dir):
            return
        for entry in os.listdir(self.temp_dir):
            if entry.lower().endswith((".png", ".bmp")):
                try:
                    os.remove(os.path.join(self.temp_dir, entry))
                except Exception:
                    pass

    def _on_file_selected(self, _event=None):
        self._cleanup_temp_images()
        fname = self.current_file.get()
        saved = self.offsets.get(fname, {"x": 0.0, "y": 0.0})
        self.offset_x = float(saved.get("x", 0.0))
        self.offset_y = float(saved.get("y", 0.0))
        self.preview_img_id = None
        self.preview_photo = None
        if hasattr(self, "lbl_prev_info"):
            self.lbl_prev_info.config(text="Bấm 'Tải ảnh xem trước' cho phôi này.")
            self._draw_placeholder()
        self._update_offset_label()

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
            messagebox.showwarning("Chưa chọn tem", "Vui lòng chọn phôi tem.")
            return
        try:
            master_path = self._ensure_master_file(fname)
            temp_path = os.path.join(self.temp_dir, f"_preview_{fname}")
            self._set_status("Đang tạo bản xem thử và gửi in...")
            moved = self.bt.test_print(
                master_path, temp_path, self.offset_x, self.offset_y, self.sample_values
            )
            self._set_status(f"Đã gửi in thử ({moved} đối tượng đã dịch).")
        except Exception as exc:
            self._set_status("Lỗi khi in thử.")
            messagebox.showerror("Lỗi in thử", str(exc))

    def _on_save(self):
        fname = self.current_file.get()
        if not fname:
            messagebox.showwarning("Chưa chọn tem", "Vui lòng chọn phôi tem.")
            return

        if not self.mes_dir or not os.path.isdir(self.mes_dir):
            messagebox.showwarning(
                "Chưa cấu hình thư mục MES",
                "Vui lòng bấm 'Chọn...' để trỏ tới thư mục MES trước khi lưu.",
            )
            return

        if not messagebox.askyesno(
            "Xác nhận lưu",
            f"Lưu độ lệch cho phôi '{fname}'?\n\n"
            f"X: {self.offset_x:+.2f} mm\n"
            f"Y: {self.offset_y:+.2f} mm",
        ):
            return

        dest_path = os.path.join(self.mes_dir, fname)
        old_saved = self.offsets.get(fname, {"x": 0.0, "y": 0.0})
        old_xy = (float(old_saved.get("x", 0.0)), float(old_saved.get("y", 0.0)))
        new_xy = (self.offset_x, self.offset_y)

        try:
            master_path = self._ensure_master_file(fname)
            self._set_status("Đang áp dụng độ lệch và lưu phôi tem...")
            moved = self.bt.generate_offset_file(
                master_path, dest_path, self.offset_x, self.offset_y
            )
            self.offsets[fname] = {
                "x": self.offset_x,
                "y": self.offset_y,
                "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "updated_by": getpass.getuser(),
            }
            save_offsets(self.state_path, self.offsets)
            write_log(self.log_path, fname, old_xy, new_xy, "SAVE")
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


if __name__ == "__main__":
    cfg_boot = load_config()
    root_check = None
    if getattr(sys, "frozen", False):
        root_check = tk.Tk()
        root_check.withdraw()
        if check_and_apply_update(cfg_boot):
            root_check.destroy()
            sys.exit(0)
        root_check.destroy()
    app = LabelOffsetApp()
    app.mainloop()
