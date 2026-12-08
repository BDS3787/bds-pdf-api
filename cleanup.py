"""Cron target: purge expired DOCX outputs without importing heavy conversion libraries."""
import json
import os
import re
import time
from pathlib import Path

storage = Path(os.environ.get("PDF_WORD_STORAGE", str(Path(__import__("tempfile").gettempdir()) / "bds-pdf-word")))
storage.mkdir(mode=0o700, parents=True, exist_ok=True)
now = time.time()
removed = 0
for meta_path in storage.glob("*.json"):
    token = meta_path.stem
    if not re.fullmatch(r"[A-Za-z0-9_-]{40,64}", token):
        continue
    try:
        meta = json.loads(meta_path.read_text(encoding="utf-8"))
        if float(meta.get("expires_at", 0)) > now:
            continue
        (storage / (token + ".docx")).unlink(missing_ok=True)
        meta_path.unlink(missing_ok=True)
        removed += 1
    except (OSError, ValueError, TypeError, json.JSONDecodeError):
        try:
            if meta_path.stat().st_mtime < now - 600:
                meta_path.unlink(missing_ok=True)
        except OSError:
            pass
for pattern in ("upload-*.pdf", "convert-*.docx", "meta-*.tmp"):
    for path in storage.glob(pattern):
        try:
            if path.is_file() and path.stat().st_mtime < now - 600:
                path.unlink(missing_ok=True)
        except OSError:
            pass
print(f"Removed {removed} expired conversion(s)")
