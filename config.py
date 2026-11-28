"""Sozlamalar: .env fayldan o'qiladi."""
import os
from datetime import timedelta, timezone
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent


def _load_env(path):
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


_load_env(BASE_DIR / ".env")

# HolliHop
HH_DOMAIN = os.environ.get("HH_DOMAIN", "")
HH_API_KEY = os.environ.get("HH_API_KEY", "")
GROUP_TYPES = os.environ.get("GROUP_TYPES", "Group")

# Telegram (KETGANLAR_BOT_TOKEN berilmasa shu ishlatiladi)
TELEGRAM_BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "")

# Vaqt (O'zbekiston UTC+5)
TZ = timezone(timedelta(hours=int(os.environ.get("TZ_OFFSET_HOURS") or 5)))
