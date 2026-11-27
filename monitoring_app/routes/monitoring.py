from flask import Blueprint, flash, redirect, request, url_for

from ..db import db
from ..rendering import render
from ..services import ambil_monitoring, simulasi

bp = Blueprint("monitoring", __name__)


@bp.route("/monitoring")
def monitoring():
    conn = db()
    trafos = conn.execute("SELECT * FROM transformers ORDER BY kode").fetchall()
    if not trafos:
        conn.close()
        flash("Belum ada trafo. Tambahkan dulu.")
        return redirect(url_for("transformator.form"))
    sel = next((t for t in trafos if t["id"] == request.args.get("id", type=int)), trafos[0])
    data = ambil_monitoring(conn, sel["id"])
    conn.close()
    return render("monitoring", trafos=trafos, sel=sel, **data)


@bp.route("/monitoring/simulasi/<int:id>", methods=["POST"])
def reset_simulasi(id):
    """Mengaktifkan kembali data simulasi untuk unit trafo tertentu."""
    conn = db()
    simulasi(conn, id)
    conn.commit()
    conn.close()
    flash("Mode simulasi real-time diaktifkan kembali.")
    return redirect(url_for("monitoring.monitoring", id=id))
