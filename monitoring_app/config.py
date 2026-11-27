import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
if os.environ.get("VERCEL"):
    DB = Path(os.environ.get("DATABASE_PATH", "/tmp/maintenance_transformator.db"))
else:
    DB = Path(os.environ.get("DATABASE_PATH", str(BASE_DIR / "instance" / "maintenance_transformator.db")))

# Pastikan folder induk database tersedia sebelum sqlite3.connect() dipanggil.
DB.parent.mkdir(parents=True, exist_ok=True)
DB = str(DB)

SECRET_KEY = os.environ.get("SECRET_KEY", "demo-trafo")

# batas percobaan login gagal per IP (disimpan di memori, cukup untuk demo)
MAX_GAGAL, KUNCI_DETIK = 5, 60
