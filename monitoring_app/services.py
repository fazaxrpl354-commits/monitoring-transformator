import json
import random
import re
from datetime import date, datetime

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


def ambil_monitoring(conn, trafo_id, interval_simulasi=5):
    """Ambil 20 titik data terakhir untuk satu trafo.

    Menyisipkan satu baris simulasi hanya jika baris terakhir bukan hasil ukur
    DAN sudah berumur >= interval_simulasi detik, supaya endpoint polling tidak
    menulis database terlalu sering (aman untuk serverless tanpa state).
    """
    terakhir = conn.execute(
        "SELECT sumber, waktu FROM monitoring WHERE transformer_id=? ORDER BY id DESC LIMIT 1",
        (trafo_id,)).fetchone()

    if not terakhir:
        simulasi(conn, trafo_id)
        conn.commit()
    elif terakhir["sumber"] != "ukur":
        try:
            usia = (datetime.now() - datetime.strptime(terakhir["waktu"], "%Y-%m-%d %H:%M:%S")).total_seconds()
        except ValueError:
            usia = interval_simulasi
        if usia >= interval_simulasi:
            simulasi(conn, trafo_id)
            conn.commit()

    hist = conn.execute(
        "SELECT * FROM monitoring WHERE transformer_id=? ORDER BY id DESC LIMIT 20",
        (trafo_id,)).fetchall()
    pts = hist[::-1]
    return {"last": hist[0],
            "chart": {"beban": [p["beban"] for p in pts],
                      "suhu": [p["suhu"] for p in pts if p["suhu"] is not None],
                      "tegangan": [p["tegangan_r"] for p in pts]},
            "detail": json.loads(hist[0]["detail"]) if hist[0]["detail"] else None}
