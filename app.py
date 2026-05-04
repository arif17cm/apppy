from flask import Flask, render_template, request, redirect, flash, send_file
import sqlite3
from datetime import datetime
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from flask import session

app = Flask(__name__)
app.secret_key = "secret123"

DB = "absensi.db"

def db():
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return conn

def login_required(f):
    def wrap(*args, **kwargs):
        if "user" not in session:
            return redirect("/login")
        return f(*args, **kwargs)
    wrap.__name__ = f.__name__
    return wrap

# ================= INIT DB =================
with db() as conn:
    c = conn.cursor()

    c.execute("""
    CREATE TABLE IF NOT EXISTS siswa (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT NOT NULL
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS absensi (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER,
        tanggal TEXT,
        status TEXT,
        UNIQUE(siswa_id, tanggal)
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS nilai (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER,
        mapel TEXT,
        tugas REAL,
        uh REAL,
        uts REAL,
        uas REAL,
        UNIQUE(siswa_id, mapel)
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS mapel (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT UNIQUE
    )
    """)

    mapel_awal = ["PAI", "PKn", "B.Indonesia", "Matematika", "IPAS", "PJOK", "Seni Budaya", "B.Inggris", "B. Jawa"]
    for m in mapel_awal:
        try:
            c.execute("INSERT INTO mapel (nama) VALUES (?)", (m,))
        except:
            pass

    c.execute("""
    CREATE TABLE IF NOT EXISTS user (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE,
    password TEXT
    )
    """)

# user default
    try:
            c.execute("INSERT INTO user (username, password) VALUES (?, ?)", ("admin", "admin123"))
    except:
            pass

# ================= HOME =================
@app.route("/")
@login_required
def index():
    with db() as conn:
        siswa = conn.execute("SELECT * FROM siswa ORDER BY nama").fetchall()
    return render_template("index.html", siswa=siswa)

@app.context_processor
def inject_tanggal():
    return {"tanggal": datetime.now().strftime("%d-%m-%Y")}

# ================= TAMBAH SISWA =================
@app.route("/tambah", methods=["POST"])
def tambah():
    nama = request.form.get("nama", "").strip()

    if not nama:
        flash("Nama tidak boleh kosong")
        return redirect("/")

    with db() as conn:
        conn.execute("INSERT INTO siswa (nama) VALUES (?)", (nama,))
        flash("Siswa ditambahkan")

    return redirect("/")

# ================= HAPUS SISWA =================
@app.route("/hapus/<int:id>", methods=["POST"])
def hapus(id):
    with db() as conn:
        conn.execute("DELETE FROM siswa WHERE id=?", (id,))
    flash("Siswa dihapus")
    return redirect("/")

# ================= ABSEN =================
@app.route("/absen/<int:id>/<status>")
def absen(id, status):
    tanggal = datetime.now().strftime("%Y-%m-%d")

    try:
        with db() as conn:
            conn.execute(
                "INSERT INTO absensi (siswa_id, tanggal, status) VALUES (?, ?, ?)",
                (id, tanggal, status)
            )
        return "OK"
    except:
        return "SUDAH"

# ================= NILAI =================
@app.route("/nilai/<int:siswa_id>", methods=["GET", "POST"])
def nilai(siswa_id):
    with db() as conn:

        if request.method == "POST":
            mapel = request.form["mapel"]
            tugas = float(request.form["tugas"])
            uh = float(request.form["uh"])
            uts = float(request.form["uts"])
            uas = float(request.form["uas"])

            try:
                conn.execute("""
                    INSERT INTO nilai (siswa_id, mapel, tugas, uh, uts, uas)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (siswa_id, mapel, tugas, uh, uts, uas))

                flash("Nilai disimpan")
            except:
                flash("Mapel sudah ada!")

            return redirect(f"/nilai/{siswa_id}")

        data = conn.execute("SELECT * FROM nilai WHERE siswa_id=?", (siswa_id,)).fetchall()
        siswa = conn.execute("SELECT * FROM siswa WHERE id=?", (siswa_id,)).fetchone()
        mapel_list = conn.execute("SELECT nama FROM mapel").fetchall()

    return render_template("nilai.html", data=data, siswa=siswa, siswa_id=siswa_id, mapel_list=mapel_list)

# ================= HAPUS NILAI =================
@app.route("/hapus_nilai/<int:id>/<int:siswa_id>", methods=["POST"])
def hapus_nilai(id, siswa_id):
    with db() as conn:
        conn.execute("DELETE FROM nilai WHERE id=?", (id,))
    flash("Nilai dihapus")
    return redirect(f"/nilai/{siswa_id}")

# ================= EDIT NILAI =================
@app.route("/edit_nilai/<int:id>", methods=["GET", "POST"])
def edit_nilai(id):
    with db() as conn:

        if request.method == "POST":
            tugas = request.form["tugas"]
            uh = request.form["uh"]
            uts = request.form["uts"]
            uas = request.form["uas"]

            conn.execute("""
                UPDATE nilai SET tugas=?, uh=?, uts=?, uas=? WHERE id=?
            """, (tugas, uh, uts, uas, id))

            flash("Nilai diupdate")
            return redirect("/")

        data = conn.execute("SELECT * FROM nilai WHERE id=?", (id,)).fetchone()

    return render_template("edit_nilai.html", data=data)

# ================= HITUNG =================
def hitung_nilai(tugas, uh, uts, uas):
    nilai_akhir = (tugas*0.3) + (uh*0.3) + (uts*0.2) + (uas*0.2)

    if nilai_akhir >= 90:
        predikat = "A"
    elif nilai_akhir >= 80:
        predikat = "B"
    elif nilai_akhir >= 70:
        predikat = "C"
    else:
        predikat = "D"

    return round(nilai_akhir, 2), predikat

app.jinja_env.globals.update(hitung_nilai=hitung_nilai)

#rekap absen
@app.route("/rekap")
def rekap():
    with db() as conn:
        data = conn.execute("""
            SELECT 
                s.nama,
                SUM(CASE WHEN a.status='Hadir' THEN 1 ELSE 0 END) as hadir,
                SUM(CASE WHEN a.status='Sakit' THEN 1 ELSE 0 END) as sakit,
                SUM(CASE WHEN a.status='Izin' THEN 1 ELSE 0 END) as izin,
                SUM(CASE WHEN a.status='Alpha' THEN 1 ELSE 0 END) as alpha
            FROM siswa s
            LEFT JOIN absensi a ON s.id = a.siswa_id
            GROUP BY s.id
            ORDER BY s.nama
        """).fetchall()

    return render_template("rekap.html", data=data)

#rekap per siswa
# ================= REKAP ABSEN PER SISWA =================
@app.route("/rekap_siswa")
def list_rekap_siswa():
    with db() as conn:
        siswa = conn.execute("SELECT * FROM siswa ORDER BY nama").fetchall()

    return render_template("rekap_siswa.html", siswa=siswa)

#rapor
# ================= RAPOR =================
@app.route("/rapor/<int:siswa_id>")
def rapor(siswa_id):
    with db() as conn:

        # ambil data siswa
        siswa = conn.execute(
            "SELECT * FROM siswa WHERE id=?", (siswa_id,)
        ).fetchone()

        # ambil nilai
        nilai = conn.execute("""
            SELECT * FROM nilai WHERE siswa_id=?
        """, (siswa_id,)).fetchall()

        # ambil rekap absensi
        absensi = conn.execute("""
            SELECT 
                SUM(CASE WHEN status='Hadir' THEN 1 ELSE 0 END) as hadir,
                SUM(CASE WHEN status='Sakit' THEN 1 ELSE 0 END) as sakit,
                SUM(CASE WHEN status='Izin' THEN 1 ELSE 0 END) as izin,
                SUM(CASE WHEN status='Alpha' THEN 1 ELSE 0 END) as alpha
            FROM absensi
            WHERE siswa_id=?
        """, (siswa_id,)).fetchone()

    return render_template(
        "rapor.html",
        siswa=siswa,
        nilai=nilai,
        absensi=absensi
    )

@app.route("/rekap_nilai")
def rekap_nilai():
    with db() as conn:
        siswa = conn.execute("SELECT * FROM siswa ORDER BY nama").fetchall()
        mapel = conn.execute("SELECT nama FROM mapel ORDER BY nama").fetchall()
        nilai = conn.execute("SELECT * FROM nilai").fetchall()

    # ubah jadi dictionary biar gampang akses
    data_nilai = {}
    for n in nilai:
        key = (n["siswa_id"], n["mapel"])
        akhir = (n["tugas"]*0.3 + n["uh"]*0.3 + n["uts"]*0.2 + n["uas"]*0.2)
        data_nilai[key] = round(akhir, 2)

    return render_template(
        "rekap_nilai.html",
        siswa=siswa,
        mapel=mapel,
        data_nilai=data_nilai
    )

@app.route("/download_rekap_excel")
def download_rekap_excel():
    from openpyxl import Workbook
    from io import BytesIO
    from flask import send_file

    with db() as conn:
        siswa = conn.execute("SELECT * FROM siswa ORDER BY nama").fetchall()
        mapel = conn.execute("SELECT * FROM mapel ORDER BY nama").fetchall()
        nilai = conn.execute("SELECT * FROM nilai").fetchall()

    # ubah ke dictionary (pivot key)
    data_nilai = {}
    for n in nilai:
        key = f"{n['siswa_id']}-{n['mapel']}"
        akhir = (n["tugas"]*0.3 + n["uh"]*0.3 + n["uts"]*0.2 + n["uas"]*0.2)
        data_nilai[key] = round(akhir, 2)

    wb = Workbook()
    ws = wb.active
    ws.title = "Rekap Nilai"

    # header
    header = ["Nama"]
    for m in mapel:
        header.append(m["nama"])
    ws.append(header)

    # isi data
    for s in siswa:
        row = [s["nama"]]
        for m in mapel:
            key = f"{s['id']}-{m['nama']}"
            row.append(data_nilai.get(key, "-"))
        ws.append(row)

    # simpan ke memory
    file = BytesIO()
    wb.save(file)
    file.seek(0)

    return send_file(
        file,
        download_name="rekap_nilai.xlsx",
        as_attachment=True
    )

@app.route("/ranking")
def ranking():
    with db() as conn:
        siswa = conn.execute("SELECT * FROM siswa ORDER BY nama").fetchall()
        mapel = conn.execute("SELECT * FROM mapel ORDER BY nama").fetchall()
        nilai = conn.execute("SELECT * FROM nilai").fetchall()

    data_nilai = {}
    rata_siswa = {}

    for n in nilai:
        key = f"{n['siswa_id']}-{n['mapel']}"
        akhir = (n["tugas"]*0.3 + n["uh"]*0.3 + n["uts"]*0.2 + n["uas"]*0.2)
        data_nilai[key] = round(akhir, 2)

        if n["siswa_id"] not in rata_siswa:
            rata_siswa[n["siswa_id"]] = []
        rata_siswa[n["siswa_id"]].append(akhir)

    ranking_list = []
    for s in siswa:
        nilai_list = rata_siswa.get(s["id"], [])
        rata = sum(nilai_list) / len(nilai_list) if nilai_list else 0

        ranking_list.append({
            "id": s["id"],
            "nama": s["nama"],
            "rata": round(rata, 2)
        })

    ranking_list.sort(key=lambda x: x["rata"], reverse=True)

    return render_template(
        "ranking.html",
        siswa=siswa,
        mapel=mapel,
        data_nilai=data_nilai,
        ranking_list=ranking_list
    )

#login
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form["username"]
        password = request.form["password"]

        with db() as conn:
            user = conn.execute(
                "SELECT * FROM user WHERE username=? AND password=?",
                (username, password)
            ).fetchone()

        if user:
            session["user"] = user["username"]
            return redirect("/")
        else:
            flash("Login gagal")

    return render_template("login.html")

#logout
@app.route("/logout")
def logout():
    session.pop("user", None)
    return redirect("/login")

# ================= RUN =================
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=6100, debug=True)