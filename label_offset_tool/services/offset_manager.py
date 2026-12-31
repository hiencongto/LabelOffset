import json
import os
from datetime import datetime
import getpass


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


def write_log(
    log_path: str,
    filename: str,
    old_xy: tuple,
    new_xy: tuple,
    action: str,
    employee_id: str = "",
    old_darkness=None,
    new_darkness=None,
) -> None:
    os.makedirs(os.path.dirname(log_path), exist_ok=True)
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    win_user = getpass.getuser()
    eid = employee_id.strip() if employee_id else win_user
    dark_txt = ""
    if old_darkness is not None or new_darkness is not None:
        dark_txt = f" | darkness={old_darkness}->{new_darkness}"
    line = (
        f"{ts} | {action} | ma_nv={eid} | user={win_user} | file={filename} | "
        f"old=({old_xy[0]:+.2f}, {old_xy[1]:+.2f}) mm -> "
        f"new=({new_xy[0]:+.2f}, {new_xy[1]:+.2f}) mm{dark_txt}\n"
    )
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(line)