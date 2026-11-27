from flask import Blueprint, request

from ..db import db
from ..rendering import render

bp = Blueprint("dashboard", __name__)

LATEST = """SELECT t.*, m.tegangan_r, m.arus, m.suhu, m.beban, m.status AS mon_status, m.waktu, m.sumber
            FROM transformers t JOIN monitoring m
              ON m.id = (SELECT MAX(id) FROM monitoring WHERE transformer_id = t.id)
            ORDER BY CASE m.status WHEN 'Bahaya' THEN 0 WHEN 'Warning' THEN 1 ELSE 2 END, t.kode"""
TAMPIL = 50  # jumlah baris maksimal di tabel dashboard


@bp.route("/")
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
