import os

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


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