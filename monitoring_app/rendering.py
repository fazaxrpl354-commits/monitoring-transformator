from flask import render_template

from .services import WARNA, status_waktu


def render(page, **kw):
    return render_template(f"{page}.html", W=WARNA, sw=status_waktu, **kw)
