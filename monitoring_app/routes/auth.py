import time

from flask import Blueprint, flash, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash

from ..config import KUNCI_DETIK, MAX_GAGAL
from ..db import db
from ..rendering import render

bp = Blueprint("auth", __name__)

# disimpan di memori, cukup untuk demo
gagal_login = {}  # ip -> (jumlah_gagal, waktu_gagal_terakhir)


def tujuan_aman(url):
    """Hanya izinkan redirect ke path internal (cegah open redirect)."""
    if url and url.startswith("/") and not url.startswith("//") and "\\" not in url:
        return url
    return url_for("dashboard.index")


@bp.before_app_request
def wajib_login():
    if request.endpoint in ("auth.login", "static"):
        return None
    if not session.get("user"):
        nxt = request.full_path.rstrip("?") if request.method == "GET" else ""
        return redirect(url_for("auth.login", next=nxt) if nxt and nxt != "/" else url_for("auth.login"))
    return None


@bp.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("dashboard.index"))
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


@bp.route("/logout", methods=["POST"])
def logout():
    session.clear()
    flash("Anda sudah logout.")
    return redirect(url_for("auth.login"))
