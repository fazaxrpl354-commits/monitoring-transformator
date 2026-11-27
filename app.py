"""
Monitoring & Maintenance Transformator (versi dengan Fitur Import Excel)

Cara menjalankan:
    pip install flask openpyxl
    python app.py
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

Struktur kode:
    monitoring_app/
        config.py        -> konfigurasi (secret, path database, limit login)
        db.py            -> koneksi sqlite, DDL, migrasi, init_db
        services.py      -> logika monitoring & perhitungan pengukuran
        rendering.py     -> helper render template
        routes/          -> blueprint (auth, dashboard, monitoring, transformator, excel)
    templates/           -> file template Jinja (base + tiap halaman)
"""
from monitoring_app import create_app

app = create_app()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
