from flask import Blueprint, jsonify

from ..db import db
from ..services import ambil_monitoring

bp = Blueprint("api", __name__)


@bp.route("/api/monitoring/<int:id>")
def monitoring_json(id):
    """Data monitoring terbaru dalam format JSON (dipakai polling halaman monitoring)."""
    conn = db()
    ada = conn.execute("SELECT 1 FROM transformers WHERE id=?", (id,)).fetchone()
    if not ada:
        conn.close()
        return jsonify({"error": "Trafo tidak ditemukan"}), 404

    data = ambil_monitoring(conn, id)
    conn.close()

    last = dict(data["last"])
    last.pop("detail", None)
    return jsonify({"id": id, "last": last, "chart": data["chart"], "detail": data["detail"]})
