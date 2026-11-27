import sqlite3
from datetime import datetime

from flask import Blueprint, flash, redirect, request, url_for

from ..db import db
from ..rendering import render
from ..services import simulasi

bp = Blueprint("transformator", __name__)


@bp.route("/form", methods=["GET", "POST"])
@bp.route("/form/<int:id>", methods=["GET", "POST"])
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
        return redirect(url_for("dashboard.index"))
    conn.close()
    return render("form", row=row)


@bp.route("/hapus/<int:id>", methods=["POST"])
def hapus(id):
    conn = db()
    conn.execute("DELETE FROM monitoring WHERE transformer_id=?", (id,))
    conn.execute("DELETE FROM transformers WHERE id=?", (id,))
    conn.commit()
    conn.close()
    flash("Data berhasil dihapus.")
    return redirect(url_for("dashboard.index"))
