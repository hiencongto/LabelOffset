import json
import os
import sys

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False
APP_VERSION = "1.0.1"
BASE_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")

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
    "max_darkness": 20,
    "default_darkness": 10,
    "darkness_devmode_offset": None,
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


def load_config(config_path: str) -> dict:
    if not os.path.exists(config_path):
        save_config(config_path, DEFAULT_CONFIG)
        return dict(DEFAULT_CONFIG)
    with open(config_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    merged = dict(DEFAULT_CONFIG)
    merged.update(data)
    db_merged = dict(DEFAULT_CONFIG["db"])
    if isinstance(data.get("db"), dict):
        db_merged.update(data["db"])
    merged["db"] = db_merged
    return merged


def save_config(config_path: str, cfg: dict) -> None:
    with open(config_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def _env_bool(value, default=True):
    if value is None:
        return default
    return str(value).strip().lower() not in ("0", "false", "no", "off", "")


def load_db_config(config_path: str) -> dict:
    """
    Lấy cấu hình DB với ưu tiên: biến môi trường > config.json > DEFAULT_CONFIG.
    Thông tin nhạy cảm (mật khẩu, user, server...) không được hardcode và không đẩy lên git.
    Các biến môi trường hỗ trợ: DB_SERVER, DB_DATABASE, DB_USERNAME, DB_PASSWORD,
    DB_TIMEOUT_SEC, DB_MACHINE_IP, DB_ENABLED.
    """
    db_cfg = dict(DEFAULT_CONFIG.get("db", {}))
    cfg = load_config(config_path)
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