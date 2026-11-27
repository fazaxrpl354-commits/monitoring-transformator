import os
import sqlite3
from datetime import datetime

from werkzeug.security import generate_password_hash

from .config import DB
from .services import simulasi

# ---------------------------------------------------------
# DATABASE (3 tabel: transformers, monitoring, users)
# ---------------------------------------------------------
def db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn


MON_DDL = """
CREATE TABLE IF NOT EXISTS monitoring (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    transformer_id INTEGER NOT NULL,
    waktu TEXT NOT NULL,
    tegangan_r REAL NOT NULL,
    arus REAL NOT NULL,
    suhu REAL,
    beban REAL NOT NULL,
    daya REAL NOT NULL,
    frekuensi REAL,
    status TEXT NOT NULL DEFAULT 'Normal',
    sumber TEXT NOT NULL DEFAULT 'simulasi',   -- 'simulasi' atau 'ukur' (hasil pengukuran Excel)
    detail TEXT                                -- JSON: arus R/S/T/N, tegangan, dll (data ukur)
);
"""
MON_COLS = "id,transformer_id,waktu,tegangan_r,arus,suhu,beban,daya,frekuensi,status"


def migrasi_monitoring(conn):
    """Database lama -> tabel monitoring baru (data lama tetap dipertahankan)."""
    cols = [r["name"] for r in conn.execute("PRAGMA table_info(monitoring)")]
    if "sumber" in cols:
        return
    conn.execute("ALTER TABLE monitoring RENAME TO monitoring_lama")
    conn.executescript(MON_DDL)
    conn.execute(f"INSERT INTO monitoring ({MON_COLS}) SELECT {MON_COLS} FROM monitoring_lama")
    conn.execute("DROP TABLE monitoring_lama")


def init_db():
    conn = db()
    conn.executescript(MON_DDL)
    migrasi_monitoring(conn)
    conn.executescript("""
    CREATE TABLE IF NOT EXISTS transformers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        kode TEXT NOT NULL UNIQUE,
        lokasi TEXT NOT NULL,
        kapasitas TEXT NOT NULL,
        merk TEXT,
        tanggal_maintenance TEXT NOT NULL,
        jenis_maintenance TEXT NOT NULL,
        teknisi TEXT,
        status TEXT NOT NULL DEFAULT 'Terjadwal',
        kondisi TEXT NOT NULL DEFAULT 'Baik',
        catatan TEXT,
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL UNIQUE,
        password_hash TEXT NOT NULL,
        nama TEXT,
        created_at TEXT NOT NULL
    );
    """)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    # akun admin awal (hanya dibuat jika belum ada pengguna sama sekali)
    if conn.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
        pw = os.environ.get("ADMIN_PASSWORD", "admin123")
        conn.execute("INSERT INTO users (username,password_hash,nama,created_at) VALUES (?,?,?,?)",
                     ("admin", generate_password_hash(pw), "Administrator", now))
        print(f"[INFO] Akun awal dibuat -> username: admin | password: {pw}")
    if conn.execute("SELECT COUNT(*) FROM transformers").fetchone()[0] == 0:
        conn.executemany(
            "INSERT INTO transformers (kode,lokasi,kapasitas,merk,tanggal_maintenance,"
            "jenis_maintenance,teknisi,status,kondisi,catatan,created_at) "
            "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
            [("TR-001", "Gardu A - Sumberpucung", "250 kVA", "Trafindo", "2026-10-20",
              "Preventive Maintenance", "Andi", "Terjadwal", "Baik", "Pemeriksaan rutin", now),
             ("TR-002", "Gardu B - Karangkates", "400 kVA", "Unindo", "2026-09-05",
              "Inspection", "Budi", "Selesai", "Baik", "Hasil normal", now),
             ("TR-003", "Gardu C - Kalipare", "160 kVA", "Trafindo", "2026-10-05",
              "Preventive Maintenance", "Candra", "Terjadwal", "Perlu Perhatian",
              "Cek suhu dan oli", now)])
    # pastikan tiap trafo punya minimal 1 data monitoring
    for r in conn.execute("""SELECT t.id FROM transformers t
                             LEFT JOIN monitoring m ON m.transformer_id=t.id
                             WHERE m.id IS NULL""").fetchall():
        simulasi(conn, r["id"])
    conn.commit()
    conn.close()
