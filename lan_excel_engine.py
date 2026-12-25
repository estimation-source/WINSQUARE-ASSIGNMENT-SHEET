from datetime import datetime
from io import BytesIO
import os
import shutil
import tempfile
import time
import openpyxl

from excel_writer_engine import write_entries_to_workbook

BACKUP_DIR = os.path.join("data", "backups")


def is_excel_locked(target_path: str) -> bool:
    folder = os.path.dirname(os.path.abspath(target_path))
    base = os.path.basename(target_path)
    lock_file = os.path.join(folder, f"~${base}")
    return os.path.exists(lock_file)


def create_backup(target_path: str) -> str:
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = os.path.basename(target_path)
    bak_path = os.path.join(BACKUP_DIR, f"{stamp}_{base}")
    shutil.copy2(target_path, bak_path)
    return bak_path


def atomic_write_bytes(target_path: str, data: bytes, retries: int = 3, delay_sec: float = 0.6) -> None:
    folder = os.path.dirname(os.path.abspath(target_path))
    os.makedirs(folder, exist_ok=True)
    last_err: Exception | None = None

    for attempt in range(retries):
        tmp_path = None
        try:
            fd, tmp_path = tempfile.mkstemp(prefix=".tmp_assign_", suffix=".xlsx", dir=folder)
            with os.fdopen(fd, "wb") as f:
                f.write(data)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp_path, target_path)
            return
        except PermissionError as exc:
            last_err = exc
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
            time.sleep(delay_sec * (attempt + 1))

    raise PermissionError(
        f"File is locked or in use by Excel: {target_path}"
    ) from last_err


def sync_entry_to_lan_workbook(
    target_path: str,
    entries: list[dict],
    source_fy: str | None = None,
    target_fy: str | None = None,
    make_backup: bool = True,
) -> tuple[bool, str]:
    clean_path = target_path.strip().strip('"')
    if not clean_path or not os.path.exists(clean_path):
        return False, f"LAN file not found: {clean_path}"

    if is_excel_locked(clean_path):
        return False, "Excel lock file (~$) detected. Close the sheet in Excel to auto-write directly."

    with open(clean_path, "rb") as f:
        current_bytes = f.read()

    # Validate workbook is readable before backing up/replacing
    openpyxl.load_workbook(BytesIO(current_bytes), data_only=False).close()

    bak_path = create_backup(clean_path) if make_backup else ""
    updated_bytes = write_entries_to_workbook(
        template_bytes=current_bytes,
        entries=entries,
        source_fy=source_fy,
        target_fy=target_fy,
    )
    atomic_write_bytes(clean_path, updated_bytes)

    msg = f"Auto-stored directly into `{clean_path}`."
    if bak_path:
        msg += f" Backup: `{bak_path}`"
    return True, msg
