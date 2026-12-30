import json
import os
import shutil
import subprocess
import sys
import tempfile
import tkinter.messagebox as messagebox


def parse_version(v: str) -> tuple:
    parts = []
    for p in str(v).strip().lstrip("vV").split("."):
        try:
            parts.append(int(p))
        except ValueError:
            parts.append(0)
    return tuple(parts)


def check_and_apply_update(cfg: dict, app_version: str) -> bool:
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
        if parse_version(remote_version) <= parse_version(app_version):
            return False

        notes = str(info.get("notes", "")).strip()
        msg = f"Đã có phiên bản mới: v{remote_version} (hiện tại: v{app_version})."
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