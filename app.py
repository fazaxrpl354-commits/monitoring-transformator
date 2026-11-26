"""
Monitoring & Maintenance Transformator (versi dengan Fitur Import Excel)

Cara menjalankan:
    pip install flask openpyxl
    python monitoring_transformator.py
Buka: http://127.0.0.1:5000

Login awal (dibuat otomatis saat pertama kali dijalankan):
    username : admin
    password : admin123      (ubah lewat environment variable ADMIN_PASSWORD
                              sebelum menjalankan pertama kali)

Fitur:
  0. Login        -> semua halaman wajib login (password disimpan ter-hash)
  1. Dashboard    -> ringkasan kondisi trafo + jadwal maintenance
  2. Monitoring   -> tegangan, arus, suhu, beban (data simulasi & hasil ukur Excel)
  3. Kelola data  -> tambah / edit / hapus trafo
  4. Import Excel -> unggah data pengukuran lapangan (.xlsx) beserta download template
"""
from flask import (Flask, request, redirect, url_for, render_template_string,
                   flash, session, send_file)
from werkzeug.security import generate_password_hash, check_password_hash
import io
import json
import os
import sqlite3
import random
import re
import time
from pathlib import Path
from datetime import date, datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "demo-trafo")
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax")
app.jinja_env.filters["nz"] = lambda v, u="": "-" if v is None else f"{v:g} {u}".strip() if isinstance(v, float) else f"{v} {u}".strip()
# Lokasi database:
# - Lokal: folder instance di dalam folder project.
# - Vercel: /tmp (hanya penyimpanan sementara; data tidak permanen).
BASE_DIR = Path(__file__).resolve().parent
if os.environ.get("VERCEL"):
    DB = Path(os.environ.get("DATABASE_PATH", "/tmp/maintenance_transformator.db"))
else:
    DB = Path(os.environ.get("DATABASE_PATH", str(BASE_DIR / "instance" / "maintenance_transformator.db")))

# Pastikan folder induk database tersedia sebelum sqlite3.connect() dipanggil.
DB.parent.mkdir(parents=True, exist_ok=True)
DB = str(DB)

# batas percobaan login gagal per IP (disimpan di memori, cukup untuk demo)
MAX_GAGAL, KUNCI_DETIK = 5, 60
gagal_login = {}  # ip -> (jumlah_gagal, waktu_gagal_terakhir)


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


# ---------------------------------------------------------
# LOGIKA MONITORING & PERHITUNGAN PENGUKURAN
# ---------------------------------------------------------
def parse_kva(kapasitas_str):
    m = re.search(r"\d+(?:\.\d+)?", str(kapasitas_str or ""))
    return float(m.group()) if m else 160.0


def status_monitoring(suhu, beban):
    """Evaluasi ambang batas kesehatan trafo."""
    if (suhu is not None and suhu >= 80) or beban >= 90:
        return "Bahaya"
    if (suhu is not None and suhu >= 70) or beban >= 80:
        return "Warning"
    return "Normal"


def simulasi(conn, trafo_id):
    """Tambah satu titik data simulasi (random walk dari data terakhir)."""
    t = conn.execute("SELECT kapasitas FROM transformers WHERE id=?", (trafo_id,)).fetchone()
    kva = parse_kva(t["kapasitas"])

    last = conn.execute("SELECT * FROM monitoring WHERE transformer_id=? ORDER BY id DESC LIMIT 1",
                        (trafo_id,)).fetchone()
    if last and last["suhu"] is not None:
        tegangan = max(205, min(235, last["tegangan_r"] + random.uniform(-2.5, 2.5)))
        beban = max(25, min(98, last["beban"] + random.uniform(-4, 4)))
        suhu = max(40, min(95, last["suhu"] + random.uniform(-2, 2)))
    else:
        tegangan, beban, suhu = random.uniform(215, 230), random.uniform(45, 78), random.uniform(48, 68)

    arus = (kva * beban / 100) / (1.732 * 0.4)
    daya = kva * beban / 100 * 0.9
    conn.execute(
        "INSERT INTO monitoring (transformer_id,waktu,tegangan_r,arus,suhu,beban,daya,frekuensi,status,sumber) "
        "VALUES (?,?,?,?,?,?,?,?,?,?)",
        (trafo_id, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), round(tegangan, 1), round(arus, 1),
         round(suhu, 1), round(beban, 1), round(daya, 1), round(random.uniform(49.8, 50.2), 2),
         status_monitoring(suhu, beban), "simulasi"))


def status_waktu(tanggal, status):
    """Label jadwal: Terlambat / Hari Ini / ≤ 7 Hari / Terjadwal."""
    if status != "Terjadwal":
        return status
    if not tanggal:
        return "Belum dijadwalkan"
    selisih = (datetime.strptime(tanggal, "%Y-%m-%d").date() - date.today()).days
    if selisih < 0:
        return "Terlambat"
    if selisih == 0:
        return "Hari Ini"
    return "≤ 7 Hari" if selisih <= 7 else "Terjadwal"


WARNA = {"Normal": "green", "Baik": "green", "Selesai": "green",
         "Warning": "yellow", "Perlu Perhatian": "yellow", "Hari Ini": "yellow", "≤ 7 Hari": "yellow",
         "Bahaya": "red", "Rusak": "red", "Terlambat": "red", "Dibatalkan": "red",
         "Terjadwal": "blue", "Belum dijadwalkan": "gray"}


# ---------------------------------------------------------
# TEMPLATE (satu file: login, dashboard, monitoring, form, import)
# ---------------------------------------------------------
HTML = """
<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Monitoring Transformator</title>
<style>
*{box-sizing:border-box} body{margin:0;font-family:Arial,sans-serif;background:#f4f7fb;color:#1f2937}
nav{background:#0f3d5e;color:#fff;padding:16px 5%;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px}
nav h2{margin:0} nav a{color:#fff;text-decoration:none;margin-left:18px;font-size:14px}
nav a:hover{text-decoration:underline}
nav .user{margin-left:18px;font-size:13px;opacity:.85} nav form{display:inline;margin-left:14px}
nav .btn{padding:6px 12px;font-size:13px;background:#dc2626}
.wrap{width:92%;max-width:1200px;margin:24px auto}
.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:18px}
.card{background:#fff;padding:18px;border-radius:12px;box-shadow:0 2px 10px rgba(0,0,0,.07);margin-bottom:18px}
.grid .card{margin:0} .card h3{margin:0 0 6px;font-size:13px;color:#64748b} .num{font-size:30px;font-weight:bold}
table{width:100%;border-collapse:collapse} th,td{padding:10px;border-bottom:1px solid #e5e7eb;text-align:left;font-size:14px}
th{background:#eaf2f8}
.badge{padding:4px 10px;border-radius:20px;font-size:12px;font-weight:bold}
.green{background:#dcfce7;color:#166534}.yellow{background:#fef3c7;color:#92400e}
.red{background:#fee2e2;color:#991b1b}.blue{background:#dbeafe;color:#1e40af}
.gray{background:#e5e7eb;color:#374151}
.btn{border:0;padding:9px 14px;border-radius:7px;cursor:pointer;text-decoration:none;color:#fff;background:#0f6fae;font-size:14px;display:inline-block}
.btn.green{background:#15803d;color:#fff}.btn.red{background:#dc2626;color:#fff}.btn.gray{background:#64748b}
input,select,textarea{width:100%;padding:9px;border:1px solid #cbd5e1;border-radius:7px;margin:4px 0 12px}
label{font-size:13px;font-weight:bold} .form{display:grid;grid-template-columns:1fr 1fr;gap:0 16px}
.full{grid-column:1/-1} .flash{background:#dcfce7;color:#166534;padding:12px;border-radius:8px;margin-bottom:14px}
.flash.err{background:#fee2e2;color:#991b1b}
.alert{padding:12px;border-radius:8px;margin-bottom:14px}
.top{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:12px}
.big{font-size:26px;font-weight:bold;margin-top:6px} .small{font-size:12px;color:#64748b}
.login{max-width:380px;margin:60px auto 0} .login .btn{width:100%;padding:11px}
.login h2{margin-top:0;text-align:center}
.box-info{background:#f8fafc;border:1px solid #cbd5e1;padding:14px;border-radius:8px;margin-bottom:16px;font-size:13px;line-height:1.6}
canvas{width:100%;height:300px}
@media(max-width:800px){.grid{grid-template-columns:1fr 1fr}.form{grid-template-columns:1fr}table{display:block;overflow-x:auto}}
</style></head><body>
<nav><h2>⚡ Monitoring Transformator</h2>
{% if session.get('user') %}
<div>
  <a href="{{ url_for('index') }}">Dashboard</a>
  <a href="{{ url_for('monitoring') }}">Monitoring</a>
  <a href="{{ url_for('form') }}">+ Tambah Trafo</a>
  <a href="{{ url_for('import_excel') }}">📥 Import Excel</a>
  <span class="user">👤 {{ session.get('nama') or session.get('user') }}</span>
  <form method="POST" action="{{ url_for('logout') }}"><button class="btn">Logout</button></form>
</div>
{% endif %}</nav>
<div class="wrap">
{% for cat, m in get_flashed_messages(with_categories=true) %}<div class="flash {{ 'err' if cat == 'error' }}">{{ m }}</div>{% endfor %}

{% macro aksi(r) %}<a class="btn" href="{{ url_for('form', id=r.id) }}">Edit</a>
      <form method="POST" action="{{ url_for('hapus', id=r.id) }}" style="display:inline"
        onsubmit="return confirm('Hapus trafo ini?')"><button class="btn red">Hapus</button></form>{% endmacro %}

{% if page == "login" %}
  <div class="card login"><h2>🔐 Login</h2>
  <form method="POST">
    <input type="hidden" name="next" value="{{ nxt }}">
    <label>Username</label><input name="username" required autofocus autocomplete="username" value="{{ username }}">
    <label>Password</label><input type="password" name="password" required autocomplete="current-password">
    <button class="btn">Masuk</button>
  </form></div>

{% elif page == "dashboard" %}
  <div class="grid">
    <div class="card"><h3>Total Trafo</h3><div class="num">{{ s.total }}</div></div>
    <div class="card"><h3>Normal</h3><div class="num" style="color:#15803d">{{ s.Normal }}</div></div>
    <div class="card"><h3>Warning</h3><div class="num" style="color:#d97706">{{ s.Warning }}</div></div>
    <div class="card"><h3>Bahaya</h3><div class="num" style="color:#dc2626">{{ s.Bahaya }}</div></div>
  </div>

  <div class="card"><div class="top"><h2 style="margin:0">Kondisi Terkini</h2>
    <div style="display:flex;gap:8px;flex-wrap:wrap">
      <a class="btn green" href="{{ url_for('import_excel') }}">📥 Import Hasil Ukur Excel</a>
      <form method="GET" style="display:flex;gap:6px"><input name="q" value="{{ q }}" placeholder="Cari kode / alamat..." style="margin:0">
        <button class="btn">Cari</button></form>
    </div></div>
  <p class="small">Diurutkan dari yang paling kritis. Menampilkan {{ shown|length }} dari {{ total_view }} trafo{{ ' (gunakan pencarian untuk melihat yang lain)' if total_view > shown|length }}.</p>
  <table><tr><th>Kode</th><th>Lokasi</th><th>Daya</th><th>Tegangan</th><th>Arus</th><th>Suhu</th><th>Beban</th><th>Sumber</th><th>Status</th><th>Aksi</th></tr>
  {% for r in shown %}<tr><td><b><a href="{{ url_for('monitoring', id=r.id) }}">{{ r.kode }}</a></b></td>
    <td>{{ r.lokasi }}</td><td>{{ r.kapasitas }}</td><td>{{ r.tegangan_r }} V</td><td>{{ r.arus }} A</td>
    <td>{{ r.suhu|nz('°C') }}</td><td>{{ r.beban }}%</td>
    <td><span class="badge {{ 'blue' if r.sumber == 'ukur' else 'gray' }}">{{ 'Hasil Ukur' if r.sumber == 'ukur' else 'Simulasi' }}</span></td>
    <td><span class="badge {{ W[r.mon_status] }}">{{ r.mon_status }}</span></td>
    <td>{{ aksi(r) }}</td></tr>
  {% else %}<tr><td colspan="10">Tidak ada data.</td></tr>{% endfor %}</table></div>

  <div class="card"><h2 style="margin-top:0">Jadwal Maintenance</h2>
  {% if not jadwal %}<p class="small">Belum ada jadwal. Atur tanggal maintenance lewat tombol Edit pada trafo.</p>{% else %}
  <table><tr><th>Kode</th><th>Tanggal</th><th>Jenis</th><th>Teknisi</th><th>Jadwal</th><th>Kondisi</th><th>Aksi</th></tr>
  {% for r in jadwal %}<tr><td><b>{{ r.kode }}</b></td>
    <td>{{ r.tanggal_maintenance }}</td><td>{{ r.jenis_maintenance }}</td><td>{{ r.teknisi or '-' }}</td>
    <td><span class="badge {{ W[sw(r.tanggal_maintenance, r.status)] }}">{{ sw(r.tanggal_maintenance, r.status) }}</span></td>
    <td><span class="badge {{ W[r.kondisi] }}">{{ r.kondisi }}</span></td>
    <td>{{ aksi(r) }}</td></tr>{% endfor %}
  </table>{% endif %}</div>

{% elif page == "monitoring" %}
  <div class="top"><h2 style="margin:0">Monitoring Realtime</h2>
    <div style="display:flex;gap:8px;align-items:center">
      {% if last.sumber == 'ukur' %}
      <form method="POST" action="{{ url_for('reset_simulasi', id=sel.id) }}" style="margin:0">
        <button class="btn gray" title="Kembali ke mode demo simulasi otomatis">🔄 Mode Simulasi</button>
      </form>
      {% endif %}
      <form method="GET" style="margin:0"><select name="id" onchange="this.form.submit()" style="margin:0">
        {% for t in trafos %}<option value="{{ t.id }}" {{ 'selected' if t.id == sel.id }}>{{ t.kode }} — {{ t.lokasi }}</option>{% endfor %}
      </select></form>
    </div></div>
  {% if last.sumber == 'ukur' %}
    <p class="small">📋 Data hasil <b>pengukuran lapangan (Import Excel)</b> tersimpan, waktu ukur: <b>{{ last.waktu }}</b>. (Auto-refresh simulasi dijeda agar data ukur tidak tertimpa).</p>
  {% else %}
    <p class="small">Mode demo: data simulasi, halaman refresh otomatis tiap 5 detik. Bagian <code>simulasi()</code> bisa diganti sensor/API nyata.</p>
  {% endif %}

  {% if last.status == 'Bahaya' %}<div class="alert red">🚨 <b>BAHAYA:</b> trafo berada pada kondisi kritis (beban/suhu melewati batas)!</div>
  {% elif last.status == 'Warning' %}<div class="alert yellow">⚠️ <b>WARNING:</b> beban atau suhu perlu diperhatikan.</div>{% endif %}

  <div class="grid">
    <div class="card"><h3>Tegangan (R-N)</h3><div class="big">{{ last.tegangan_r }} V</div></div>
    <div class="card"><h3>Arus {{ 'rata-rata R,S,T' if detail }}</h3><div class="big">{{ last.arus }} A</div></div>
    <div class="card"><h3>Suhu</h3><div class="big">{{ last.suhu|nz('°C') }}</div></div>
    <div class="card"><h3>Beban</h3><div class="big">{{ last.beban }} %</div></div>
  </div>

  {% if detail %}
  <div class="card"><h3>Detail Pengukuran 3 Fasa (R, S, T, N)</h3>
    <table>
      <tr><th>Parameter</th><th>Fasa R</th><th>Fasa S</th><th>Fasa T</th><th>Netral (N)</th></tr>
      <tr><td><b>Arus (A)</b></td><td>{{ detail.arus.R|nz }}</td><td>{{ detail.arus.S|nz }}</td><td>{{ detail.arus.T|nz }}</td><td>{{ detail.arus.N|nz }}</td></tr>
      <tr><td><b>Tegangan (V)</b></td><td>{{ detail.tegangan.R|nz }}</td><td>{{ detail.tegangan.S|nz }}</td><td>{{ detail.tegangan.T|nz }}</td><td>-</td></tr>
    </table>
    <p class="small" style="margin-top:12px">
      Beban Terukur: <b>{{ detail.kva|nz('kVA') }}</b> dari kapasitas <b>{{ sel.kapasitas }}</b> &nbsp;|&nbsp;
      Arus Netral: <b>{{ detail.netral_pct|nz('%') }}</b> &nbsp;|&nbsp;
      Ketidakseimbangan Beban: <b>{{ detail.tidak_seimbang_pct|nz('%') }}</b> &nbsp;|&nbsp;
      Keterangan: <b>{{ detail.ket|nz }}</b>
    </p>
  </div>
  {% endif %}

  {% if chart.beban|length > 1 %}
  <div class="card"><h3>Grafik {{ chart.beban|length }} data terakhir &nbsp;
    <span style="color:#2563eb">■ Beban %</span>
    <span style="color:#dc2626">■ Suhu °C</span>
    <span style="color:#15803d">■ Tegangan V</span></h3>
    <canvas id="c"></canvas></div>
  <script>
  const d={{ chart|tojson }}, cv=document.getElementById('c'), x=cv.getContext('2d');
  const w=cv.width=cv.clientWidth, h=cv.height=cv.clientHeight;
  function line(v,min,max,col){if(!v.length)return;x.strokeStyle=col;x.lineWidth=2;x.beginPath();
    v.forEach((a,i)=>{const px=10+(w-20)*i/(v.length-1||1), py=h-10-(h-20)*(a-min)/(max-min);
    i?x.lineTo(px,py):x.moveTo(px,py)});x.stroke()}
  line(d.beban,0,100,'#2563eb');line(d.suhu,30,100,'#dc2626');line(d.tegangan,200,240,'#15803d');
  </script>
  {% endif %}
  {% if last.sumber != 'ukur' %}<script>setTimeout(()=>location.reload(),5000);</script>{% endif %}

{% elif page == "import_excel" %}
  <div class="card" style="max-width:760px;margin:0 auto">
    <div class="top">
      <h2 style="margin:0">📥 Import Data Pengukuran Lapangan (Excel)</h2>
      <a class="btn green" href="{{ url_for('download_template') }}">📄 Download Template .xlsx</a>
    </div>
    <div class="box-info">
      <b>Petunjuk Format File Excel (.xlsx):</b><br>
      1. Unduh template Excel di tombol kanan atas agar struktur kolom sesuai.<br>
      2. Kolom wajib diisi: <b>Kode Trafo</b> (misal: <code>TR-001</code>), <b>Arus R, S, T</b> (Ampere), dan <b>Tegangan R, S, T</b> (Volt).<br>
      3. Jika Kode Trafo belum terdaftar di sistem, centang opsi pembuatan master trafo otomatis di bawah ini.<br>
      4. Sistem otomatis menghitung persentase beban, arus netral, ketidakseimbangan fasa, serta menetapkan status (<b>Normal / Warning / Bahaya</b>).
    </div>
    <form method="POST" enctype="multipart/form-data">
      <label>Pilih File Excel (.xlsx) *</label>
      <input type="file" name="file" accept=".xlsx" required>

      <label style="display:flex;align-items:center;gap:8px;font-weight:normal;margin-bottom:16px;cursor:pointer">
        <input type="checkbox" name="auto_create" value="1" checked style="width:auto;margin:0">
        Otomatis daftarkan trafo baru jika Kode Trafo di Excel belum ada di database
      </label>

      <button class="btn">🚀 Proses & Import Data</button>
      <a class="btn gray" href="{{ url_for('index') }}">Batal</a>
    </form>
  </div>

{% else %}
  <div class="card"><h2 style="margin-top:0">{{ 'Edit' if row else 'Tambah' }} Transformator</h2>
  <form method="POST" class="form">
    <div><label>Kode *</label><input name="kode" required value="{{ row.kode if row }}" placeholder="TR-004"></div>
    <div><label>Lokasi *</label><input name="lokasi" required value="{{ row.lokasi if row }}"></div>
    <div><label>Kapasitas *</label><input name="kapasitas" required value="{{ row.kapasitas if row }}" placeholder="250 kVA"></div>
    <div><label>Merk</label><input name="merk" value="{{ row.merk or '' if row }}"></div>
    <div><label>Tanggal Maintenance *</label><input type="date" name="tanggal_maintenance" required value="{{ row.tanggal_maintenance if row }}"></div>
    <div><label>Jenis Maintenance</label><select name="jenis_maintenance">
      {% for j in ['Preventive Maintenance','Inspection','Corrective Maintenance','Testing','Cleaning'] %}
      <option {{ 'selected' if row and row.jenis_maintenance == j }}>{{ j }}</option>{% endfor %}</select></div>
    <div><label>Teknisi</label><input name="teknisi" value="{{ row.teknisi or '' if row }}"></div>
    <div><label>Status</label><select name="status">
      {% for s in ['Terjadwal','Selesai','Dibatalkan'] %}<option {{ 'selected' if row and row.status == s }}>{{ s }}</option>{% endfor %}</select></div>
    <div><label>Kondisi</label><select name="kondisi">
      {% for k in ['Baik','Perlu Perhatian','Rusak'] %}<option {{ 'selected' if row and row.kondisi == k }}>{{ k }}</option>{% endfor %}</select></div>
    <div class="full"><label>Catatan</label><textarea name="catatan" rows="3">{{ row.catatan or '' if row }}</textarea></div>
    <div class="full"><button class="btn">💾 Simpan</button> <a class="btn gray" href="{{ url_for('index') }}">Batal</a></div>
  </form></div>
{% endif %}
</div></body></html>
"""


def render(page, **kw):
    return render_template_string(HTML, page=page, W=WARNA, sw=status_waktu, **kw)


# ---------------------------------------------------------
# AUTENTIKASI (login / logout + penjaga semua halaman)
# ---------------------------------------------------------
def tujuan_aman(url):
    """Hanya izinkan redirect ke path internal (cegah open redirect)."""
    if url and url.startswith("/") and not url.startswith("//") and "\\" not in url:
        return url
    return url_for("index")


@app.before_request
def wajib_login():
    if request.endpoint in ("login", "static"):
        return None
    if not session.get("user"):
        nxt = request.full_path.rstrip("?") if request.method == "GET" else ""
        return redirect(url_for("login", next=nxt) if nxt and nxt != "/" else url_for("login"))
    return None


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("index"))
    nxt = request.values.get("next", "")
    username = ""
    if request.method == "POST":
        ip = request.remote_addr or "?"
        jumlah, terakhir = gagal_login.get(ip, (0, 0))
        if jumlah >= MAX_GAGAL and time.time() - terakhir < KUNCI_DETIK:
            sisa = int(KUNCI_DETIK - (time.time() - terakhir))
            flash(f"Terlalu banyak percobaan gagal. Coba lagi dalam {sisa} detik.", "error")
            return render("login", nxt=nxt, username=username)
        if jumlah >= MAX_GAGAL:  # masa kunci sudah lewat
            jumlah = 0
        username = request.form.get("username", "").strip()
        conn = db()
        u = conn.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        conn.close()
        if u and check_password_hash(u["password_hash"], request.form.get("password", "")):
            gagal_login.pop(ip, None)
            session.clear()
            session["user"] = u["username"]
            session["nama"] = u["nama"]
            flash(f"Selamat datang, {u['nama'] or u['username']}.")
            return redirect(tujuan_aman(nxt))
        gagal_login[ip] = (jumlah + 1, time.time())
        flash("Username atau password salah.", "error")
    return render("login", nxt=nxt, username=username)


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    flash("Anda sudah logout.")
    return redirect(url_for("login"))


# ---------------------------------------------------------
# FITUR IMPORT EXCEL & TEMPLATE
# ---------------------------------------------------------
def angka_aman(val, default=0.0):
    if val is None or str(val).strip() == "":
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except ValueError:
        return default


@app.route("/template-excel")
def download_template():
    """Menghasilkan file template Excel (.xlsx) siap isi untuk pengukuran lapangan."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data Pengukuran"

    headers = [
        "Kode Trafo", "Lokasi", "Kapasitas (kVA)", "Waktu Ukur",
        "Arus R (A)", "Arus S (A)", "Arus T (A)", "Arus N (A)",
        "Tegangan R (V)", "Tegangan S (V)", "Tegangan T (V)", "Suhu (°C)"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="0F3D5E", end_color="0F3D5E", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    for col_idx, cell in enumerate(ws[1], 1):
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = 18

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    sample_rows = [
        ["TR-001", "Gardu A - Sumberpucung", 250, now_str, 180, 195, 175, 22, 228, 226, 229, 62.5],
        ["TR-002", "Gardu B - Karangkates", 400, now_str, 480, 510, 495, 45, 222, 221, 224, 74.0],
        ["TR-003", "Gardu C - Kalipare", 160, now_str, 215, 225, 210, 30, 218, 217, 219, 82.5],
    ]
    for row_data in sample_rows:
        ws.append(row_data)
        for cell in ws[ws.max_row]:
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center")

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="Template_Pengukuran_Trafo.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/import-excel", methods=["GET", "POST"])
def import_excel():
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename.endswith(".xlsx"):
            flash("Harap unggah file berformat Excel (.xlsx).", "error")
            return redirect(url_for("import_excel"))

        auto_create = request.form.get("auto_create") == "1"
        try:
            wb = openpyxl.load_workbook(f, data_only=True)
            ws = wb.active
        except Exception as e:
            flash(f"Gagal membaca file Excel: {e}", "error")
            return redirect(url_for("import_excel"))

        conn = db()
        berhasil, dilewati = 0, 0
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        today_str = date.today().strftime("%Y-%m-%d")

        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not row or not row[0]:
                continue
            kode = str(row[0]).strip().upper()
            lokasi = str(row[1]).strip() if len(row) > 1 and row[1] else f"Gardu {kode}"
            kap_raw = row[2] if len(row) > 2 and row[2] else 160
            kva_excel = parse_kva(kap_raw)

            waktu_ukur = now_str
            if len(row) > 3 and row[3]:
                if isinstance(row[3], datetime):
                    waktu_ukur = row[3].strftime("%Y-%m-%d %H:%M:%S")
                else:
                    waktu_ukur = str(row[3]).strip()

            ar = angka_aman(row[4] if len(row) > 4 else 0)
            as_ = angka_aman(row[5] if len(row) > 5 else 0)
            at = angka_aman(row[6] if len(row) > 6 else 0)
            an = angka_aman(row[7] if len(row) > 7 else 0)

            vr = angka_aman(row[8] if len(row) > 8 else 220, 220.0)
            vs = angka_aman(row[9] if len(row) > 9 else 220, 220.0)
            vt = angka_aman(row[10] if len(row) > 10 else 220, 220.0)

            suhu_val = row[11] if len(row) > 11 else None
            suhu = angka_aman(suhu_val, None) if (suhu_val is not None and str(suhu_val).strip() != "") else None

            trafo = conn.execute("SELECT * FROM transformers WHERE UPPER(kode)=?", (kode,)).fetchone()
            if not trafo:
                if auto_create:
                    cur = conn.execute(
                        "INSERT INTO transformers (kode,lokasi,kapasitas,merk,tanggal_maintenance,"
                        "jenis_maintenance,teknisi,status,kondisi,catatan,created_at) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                        (kode, lokasi, f"{int(kva_excel) if kva_excel.is_integer() else kva_excel} kVA",
                         "-", today_str, "Inspection", session.get("nama") or "Admin",
                         "Selesai", "Baik", "Dibuat otomatis via Import Excel", now_str)
                    )
                    trafo_id = cur.lastrowid
                    kva = kva_excel
                else:
                    dilewati += 1
                    continue
            else:
                trafo_id = trafo["id"]
                kva = parse_kva(trafo["kapasitas"])

            # Kalkulasi kelistrikan 3 fasa
            arus_rata = round((ar + as_ + at) / 3.0, 1)
            daya_kva = round(((vr * ar) + (vs * as_) + (vt * at)) / 1000.0, 2)
            beban_pct = round((daya_kva / kva) * 100.0, 1) if kva > 0 else 0.0
            netral_pct = round((an / arus_rata) * 100.0, 1) if arus_rata > 0 else 0.0

            max_dev = max(abs(ar - arus_rata), abs(as_ - arus_rata), abs(at - arus_rata))
            tidak_seimbang_pct = round((max_dev / arus_rata) * 100.0, 1) if arus_rata > 0 else 0.0

            st_mon = status_monitoring(suhu, beban_pct)
            ket_beban = "OVERLOAD" if beban_pct >= 90 else ("TINGGI" if beban_pct >= 80 else "NORMAL")

            detail_json = json.dumps({
                "arus": {"R": ar, "S": as_, "T": at, "N": an},
                "tegangan": {"R": vr, "S": vs, "T": vt},
                "kva": daya_kva,
                "netral_pct": netral_pct,
                "tidak_seimbang_pct": tidak_seimbang_pct,
                "ket": ket_beban
            })

            conn.execute(
                "INSERT INTO monitoring (transformer_id,waktu,tegangan_r,arus,suhu,beban,daya,frekuensi,status,sumber,detail) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                (trafo_id, waktu_ukur, round(vr, 1), arus_rata, suhu, beban_pct,
                 round(daya_kva * 0.9, 1), 50.0, st_mon, "ukur", detail_json)
            )
            berhasil += 1

        conn.commit()
        conn.close()
        pesan = f"Import selesai: {berhasil} baris data pengukuran berhasil disimpan."
        if dilewati > 0:
            pesan += f" ({dilewati} baris dilewati karena kode trafo tidak ditemukan)."
        flash(pesan)
        return redirect(url_for("index"))

    return render("import_excel")


# ---------------------------------------------------------
# ROUTES UTAMA
# ---------------------------------------------------------
LATEST = """SELECT t.*, m.tegangan_r, m.arus, m.suhu, m.beban, m.status AS mon_status, m.waktu, m.sumber
            FROM transformers t JOIN monitoring m
              ON m.id = (SELECT MAX(id) FROM monitoring WHERE transformer_id = t.id)
            ORDER BY CASE m.status WHEN 'Bahaya' THEN 0 WHEN 'Warning' THEN 1 ELSE 2 END, t.kode"""
TAMPIL = 50  # jumlah baris maksimal di tabel dashboard


@app.route("/")
def index():
    q = request.args.get("q", "").strip().lower()
    conn = db()
    rows = conn.execute(LATEST).fetchall()
    conn.close()
    s = {"total": len(rows)}
    for k in ("Normal", "Warning", "Bahaya"):
        s[k] = sum(1 for r in rows if r["mon_status"] == k)
    view = [r for r in rows if q in f"{r['kode']} {r['lokasi']}".lower()]
    jadwal = sorted((r for r in rows if r["tanggal_maintenance"]), key=lambda r: r["tanggal_maintenance"])[:20]
    return render("dashboard", s=s, q=request.args.get("q", ""), shown=view[:TAMPIL],
                  total_view=len(view), jadwal=jadwal)


@app.route("/monitoring")
def monitoring():
    conn = db()
    trafos = conn.execute("SELECT * FROM transformers ORDER BY kode").fetchall()
    if not trafos:
        conn.close()
        flash("Belum ada trafo. Tambahkan dulu.")
        return redirect(url_for("form"))
    sel = next((t for t in trafos if t["id"] == request.args.get("id", type=int)), trafos[0])
    terakhir = conn.execute("SELECT sumber FROM monitoring WHERE transformer_id=? ORDER BY id DESC LIMIT 1",
                            (sel["id"],)).fetchone()
    if not terakhir or terakhir["sumber"] != "ukur":  # data hasil ukur nyata tidak ditimpa simulasi
        simulasi(conn, sel["id"])
        conn.commit()
    hist = conn.execute("SELECT * FROM monitoring WHERE transformer_id=? ORDER BY id DESC LIMIT 20",
                        (sel["id"],)).fetchall()
    conn.close()
    pts = hist[::-1]
    chart = {"beban": [p["beban"] for p in pts],
             "suhu": [p["suhu"] for p in pts if p["suhu"] is not None],
             "tegangan": [p["tegangan_r"] for p in pts]}
    detail = json.loads(hist[0]["detail"]) if hist[0]["detail"] else None
    return render("monitoring", trafos=trafos, sel=sel, last=hist[0], chart=chart, detail=detail)


@app.route("/monitoring/simulasi/<int:id>", methods=["POST"])
def reset_simulasi(id):
    """Mengaktifkan kembali data simulasi untuk unit trafo tertentu."""
    conn = db()
    simulasi(conn, id)
    conn.commit()
    conn.close()
    flash("Mode simulasi real-time diaktifkan kembali.")
    return redirect(url_for("monitoring", id=id))


@app.route("/form", methods=["GET", "POST"])
@app.route("/form/<int:id>", methods=["GET", "POST"])
def form(id=None):
    conn = db()
    row = conn.execute("SELECT * FROM transformers WHERE id=?", (id,)).fetchone() if id else None
    if request.method == "POST":
        f = request.form
        vals = [f["kode"].strip(), f["lokasi"].strip(), f["kapasitas"].strip(), f["merk"].strip(),
                f["tanggal_maintenance"], f["jenis_maintenance"], f["teknisi"].strip(),
                f["status"], f["kondisi"], f["catatan"].strip()]
        try:
            if row:
                conn.execute("UPDATE transformers SET kode=?,lokasi=?,kapasitas=?,merk=?,"
                             "tanggal_maintenance=?,jenis_maintenance=?,teknisi=?,status=?,"
                             "kondisi=?,catatan=? WHERE id=?", vals + [id])
            else:
                cur = conn.execute("INSERT INTO transformers (kode,lokasi,kapasitas,merk,"
                                   "tanggal_maintenance,jenis_maintenance,teknisi,status,kondisi,"
                                   "catatan,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                                   vals + [datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
                simulasi(conn, cur.lastrowid)
            conn.commit()
            flash("Data berhasil disimpan.")
        except sqlite3.IntegrityError:
            flash("Gagal: kode trafo sudah dipakai.", "error")
        conn.close()
        return redirect(url_for("index"))
    conn.close()
    return render("form", row=row)


@app.route("/hapus/<int:id>", methods=["POST"])
def hapus(id):
    conn = db()
    conn.execute("DELETE FROM monitoring WHERE transformer_id=?", (id,))
    conn.execute("DELETE FROM transformers WHERE id=?", (id,))
    conn.commit()
    conn.close()
    flash("Data berhasil dihapus.")
    return redirect(url_for("index"))


...
init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
