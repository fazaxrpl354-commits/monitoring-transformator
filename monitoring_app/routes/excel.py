import io
import json
from datetime import date, datetime

import openpyxl
from flask import (Blueprint, flash, redirect, request, send_file, session, url_for)
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from ..db import db
from ..rendering import render
from ..services import parse_kva, status_monitoring

bp = Blueprint("excel", __name__)


def angka_aman(val, default=0.0):
    if val is None or str(val).strip() == "":
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except ValueError:
        return default


@bp.route("/template-excel")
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


@bp.route("/import-excel", methods=["GET", "POST"])
def import_excel():
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename.endswith(".xlsx"):
            flash("Harap unggah file berformat Excel (.xlsx).", "error")
            return redirect(url_for("excel.import_excel"))

        auto_create = request.form.get("auto_create") == "1"
        try:
            wb = openpyxl.load_workbook(f, data_only=True)
            ws = wb.active
        except Exception as e:
            flash(f"Gagal membaca file Excel: {e}", "error")
            return redirect(url_for("excel.import_excel"))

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
        return redirect(url_for("dashboard.index"))

    return render("import_excel")
