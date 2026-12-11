import os, re, io, json, uuid, secrets
from datetime import datetime, date
from pathlib import Path
from urllib.parse import urlsplit
from functools import wraps
from contextlib import contextmanager

import pymysql
from pymysql.cursors import DictCursor
from dotenv import load_dotenv
from flask import (Flask, render_template, request, redirect, url_for, flash,
                   session, send_from_directory, abort, make_response)
from flask_wtf.csrf import CSRFProtect
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from werkzeug.exceptions import RequestEntityTooLarge
from PIL import Image, UnidentifiedImageError
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

load_dotenv()
ROOT = Path(__file__).resolve().parent
UPLOAD_DIR = ROOT / "instance" / "uploads"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.getenv("APP_SECRET_KEY", ""),
    MAX_CONTENT_LENGTH=int(os.getenv("MAX_PHOTO_MB", "5")) * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=False,  # aktifkan True bila nanti memakai HTTPS
    WTF_CSRF_TIME_LIMIT=3600,
)
if len(app.config["SECRET_KEY"]) < 32:
    raise RuntimeError("APP_SECRET_KEY di .env wajib diisi dengan string acak minimal 32 karakter.")
csrf = CSRFProtect(app)

DB_HOST = os.getenv("DB_HOST", "127.0.0.1")
DB_PORT = int(os.getenv("DB_PORT", "3306"))
DB_USER = os.getenv("DB_USER", "root")
DB_PASSWORD = os.getenv("DB_PASSWORD", "")
DB_NAME = os.getenv("DB_NAME", "metronics_db")
if not re.fullmatch(r"[A-Za-z0-9_]+", DB_NAME):
    raise RuntimeError("DB_NAME hanya boleh berisi huruf, angka, dan underscore.")

PROGRAMS = ["Reguler", "Privat", "Jaminan Kerja", "Wirausaha", "Program Bantuan Pemerintah"]
PR_FIELDS = [
    ("tanggal_daftar", "Tanggal Pendaftaran"), ("asal_sekolah", "Asal Sekolah"),
    ("nik", "NIK"), ("nisn", "NISN"), ("nama", "Nama Lengkap"),
    ("gender", "Jenis Kelamin"), ("tempat_lahir", "Tempat Lahir"),
    ("tanggal_lahir", "Tanggal Lahir"), ("alamat", "Alamat"),
    ("hp", "No. HP / WhatsApp"), ("email", "Email"), ("jurusan", "Jurusan"),
    ("ketua_jurusan", "Nama Ketua Jurusan"), ("hp_ketua", "No. HP Ketua Jurusan")
]
COURSE_FIELDS = [
    ("tanggal_daftar", "Tanggal Pendaftaran"), ("program_kursus", "Kelas Khusus Pelatihan"),
    ("nama", "Nama Lengkap"), ("nik", "NIK"), ("gender", "Jenis Kelamin"),
    ("tempat_lahir", "Tempat Lahir"), ("tanggal_lahir", "Tanggal Lahir"),
    ("alamat", "Alamat"), ("rt_rw", "RT / RW"), ("desa", "Desa / Kelurahan"),
    ("kecamatan", "Kecamatan"), ("kab_kota", "Kabupaten / Kota"),
    ("hp", "No. HP / WhatsApp"), ("email", "Email"),
    ("pendidikan", "Pendidikan Terakhir"), ("pekerjaan", "Pekerjaan"),
    ("facebook", "Facebook"), ("instagram", "Instagram")
]
ALL_FIELD_LABELS = dict(PR_FIELDS + COURSE_FIELDS)

def server_connection():
    return pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER,
                           password=DB_PASSWORD, charset="utf8mb4",
                           autocommit=True, connect_timeout=5)

@contextmanager
def db():
    conn = pymysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER,
                           password=DB_PASSWORD, database=DB_NAME,
                           charset="utf8mb4", cursorclass=DictCursor,
                           autocommit=False, connect_timeout=5)
    cur = conn.cursor()
    try:
        yield cur
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()

def init_db():
    c = server_connection()
    try:
        with c.cursor() as cur:
            cur.execute(f"CREATE DATABASE IF NOT EXISTS `{DB_NAME}` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci")
    finally:
        c.close()
    with db() as cur:
        cur.execute("""CREATE TABLE IF NOT EXISTS registrations (
            id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
            form_type ENUM('prakerin','kursus') NOT NULL,
            registration_code VARCHAR(32) UNIQUE NOT NULL,
            created_at DATETIME NOT NULL,
            updated_at DATETIME NOT NULL,
            status ENUM('Baru','Diproses','Selesai','Ditolak') NOT NULL DEFAULT 'Baru',
            report_note TEXT NULL,
            data JSON NOT NULL,
            photo VARCHAR(255) NULL,
            INDEX idx_reg_date (created_at),
            INDEX idx_reg_status (status)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""")
        cur.execute("""CREATE TABLE IF NOT EXISTS bank_nilai (
            id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
            registration_id BIGINT UNSIGNED NULL,
            nama_siswa VARCHAR(160) NOT NULL,
            program_kursus VARCHAR(100) NULL,
            mata_pelajaran VARCHAR(160) NOT NULL,
            nilai DECIMAL(5,2) NOT NULL,
            predikat VARCHAR(30) NULL,
            keterangan TEXT NULL,
            tanggal_nilai DATE NOT NULL,
            created_at DATETIME NOT NULL,
            CONSTRAINT fk_nilai_registration FOREIGN KEY (registration_id)
                REFERENCES registrations(id) ON DELETE SET NULL,
            INDEX idx_nilai_nama (nama_siswa),
            INDEX idx_nilai_mapel (mata_pelajaran)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""")
        cur.execute("""CREATE TABLE IF NOT EXISTS admin_users (
            id INT AUTO_INCREMENT PRIMARY KEY,
            username VARCHAR(80) UNIQUE NOT NULL,
            password_hash VARCHAR(255) NOT NULL,
            created_at DATETIME NOT NULL
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""")
        cur.execute("""CREATE TABLE IF NOT EXISTS activity_logs (
            id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
            username VARCHAR(80) NOT NULL,
            action VARCHAR(120) NOT NULL,
            detail TEXT NULL,
            created_at DATETIME NOT NULL,
            INDEX idx_log_date (created_at)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4""")
        username = os.getenv("ADMIN_USERNAME", "admin")
        password = os.getenv("ADMIN_PASSWORD", "")
        cur.execute("SELECT id FROM admin_users WHERE username=%s", (username,))
        if not cur.fetchone():
            if len(password) < 12:
                raise RuntimeError("ADMIN_PASSWORD di .env minimal 12 karakter untuk membuat admin awal.")
            cur.execute("INSERT INTO admin_users(username,password_hash,created_at) VALUES(%s,%s,%s)",
                        (username, generate_password_hash(password), datetime.now()))

def log_action(action, detail=""):
    if session.get("username"):
        with db() as cur:
            cur.execute("INSERT INTO activity_logs(username,action,detail,created_at) VALUES(%s,%s,%s,%s)",
                        (session["username"], action, detail[:2000], datetime.now()))

def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("admin_id"):
            return redirect(url_for("login", next=request.path))
        return fn(*args, **kwargs)
    return wrapper

def save_photo(file):
    if not file or not file.filename:
        return None
    ext = Path(secure_filename(file.filename)).suffix.lower()
    if ext not in {".jpg", ".jpeg", ".png", ".webp"}:
        raise ValueError("Foto harus JPG, JPEG, PNG, atau WEBP.")
    raw = file.read()
    if not raw:
        raise ValueError("File foto kosong.")
    try:
        im = Image.open(io.BytesIO(raw))
        im.verify()
        im = Image.open(io.BytesIO(raw))
        if im.format not in {"JPEG", "PNG", "WEBP"}:
            raise ValueError("Isi file bukan gambar JPG/PNG/WEBP yang valid.")
        if im.width > 5000 or im.height > 5000:
            raise ValueError("Resolusi foto terlalu besar.")
    except (UnidentifiedImageError, OSError):
        raise ValueError("File foto tidak valid.")
    name = uuid.uuid4().hex + ext
    (UPLOAD_DIR / name).write_bytes(raw)
    return name

def fetch_registration(rid):
    with db() as cur:
        cur.execute("SELECT * FROM registrations WHERE id=%s", (rid,))
        return cur.fetchone()

def export_excel():
    wb = Workbook()
    ws = wb.active
    ws.title = "Pendaftaran"
    headers = ["ID", "Kode", "Jenis Formulir", "Tanggal", "Nama", "Program Kursus", "NIK",
               "No HP", "Email", "Status", "Catatan Laporan", "Nama File Pasfoto", "Data Lengkap JSON"]
    ws.append(headers)
    with db() as cur:
        cur.execute("SELECT * FROM registrations ORDER BY id DESC")
        rows = cur.fetchall()
    for r in rows:
        d = r["data"] if isinstance(r["data"], dict) else json.loads(r["data"])
        ws.append([r["id"], r["registration_code"], r["form_type"], r["created_at"].strftime("%Y-%m-%d %H:%M"),
                   d.get("nama",""), d.get("program_kursus",""), d.get("nik",""), d.get("hp",""),
                   d.get("email",""), r["status"], r["report_note"] or "", r["photo"] or "",
                   json.dumps(d, ensure_ascii=False)])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="172B4D")
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        ws.column_dimensions[letter].width = min(max(max(len(str(x.value or "")) for x in col)+2, 12), 42)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    response = make_response(output.getvalue())
    response.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    response.headers["Content-Disposition"] = 'attachment; filename="metronics_pendaftaran.xlsx"'
    return response

@app.after_request
def security_headers(response):
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"
    response.headers["Cache-Control"] = "no-store" if request.endpoint in {"login","dashboard"} else response.headers.get("Cache-Control","")
    return response

@app.route("/")
def index():
    return redirect(url_for("dashboard") if session.get("admin_id") else url_for("login"))

@app.route("/login", methods=["GET","POST"])
def login():
    if session.get("admin_id"):
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        username = request.form.get("username","").strip()
        password = request.form.get("password","")
        with db() as cur:
            cur.execute("SELECT * FROM admin_users WHERE username=%s", (username,))
            user = cur.fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["admin_id"] = user["id"]
            session["username"] = user["username"]
            session.permanent = True
            log_action("LOGIN", "Login berhasil")
            target = request.args.get("next", "")
            # Hindari open-redirect ke domain eksternal.
            if target and urlsplit(target).netloc == "" and target.startswith("/") and not target.startswith("//"):
                return redirect(target)
            return redirect(url_for("dashboard"))
        flash("Nama pengguna atau kata sandi salah.", "error")
    return render_template("login.html")

@app.route("/logout", methods=["POST"])
@login_required
def logout():
    log_action("LOGOUT", "Keluar dari sistem")
    session.clear()
    flash("Anda telah keluar dari sistem.", "success")
    return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    q = request.args.get("q","").strip()
    status = request.args.get("status","")
    with db() as cur:
        cur.execute("SELECT COUNT(*) n FROM registrations")
        total = cur.fetchone()["n"]
        cur.execute("SELECT COUNT(*) n FROM registrations WHERE status='Selesai'")
        done = cur.fetchone()["n"]
        cur.execute("SELECT COUNT(*) n FROM registrations WHERE status IN ('Baru','Diproses')")
        active = cur.fetchone()["n"]
        cur.execute("SELECT COUNT(*) n FROM bank_nilai")
        grades = cur.fetchone()["n"]
        sql = "SELECT * FROM registrations WHERE 1=1"
        args = []
        if q:
            sql += " AND (JSON_UNQUOTE(JSON_EXTRACT(data,'$.nama')) LIKE %s OR registration_code LIKE %s OR JSON_UNQUOTE(JSON_EXTRACT(data,'$.nik')) LIKE %s)"
            args += [f"%{q}%"]*3
        if status in {"Baru","Diproses","Selesai","Ditolak"}:
            sql += " AND status=%s"; args.append(status)
        sql += " ORDER BY id DESC LIMIT 250"
        cur.execute(sql, args)
        rows = cur.fetchall()
    for r in rows:
        r["data"] = r["data"] if isinstance(r["data"],dict) else json.loads(r["data"])
        r["kind_label"] = "Kelas Prakerin" if r["form_type"]=="prakerin" else "Kelas Khusus"
    return render_template("dashboard.html", rows=rows, q=q, status=status,
                           stats={"total":total,"done":done,"active":active,"grades":grades})

@app.route("/pendaftaran/<kind>/baru", methods=["GET","POST"])
@login_required
def new_registration(kind):
    if kind not in {"prakerin","kursus"}:
        abort(404)
    fields = PR_FIELDS if kind=="prakerin" else COURSE_FIELDS
    if request.method == "POST":
        data = {k: request.form.get(k,"").strip() for k,_ in fields}
        photo_name = None
        try:
            if not data.get("nama"):
                raise ValueError("Nama lengkap wajib diisi.")
            if not data.get("tanggal_daftar"):
                data["tanggal_daftar"] = date.today().isoformat()
            if kind=="kursus" and data.get("program_kursus") not in PROGRAMS:
                raise ValueError("Pilih salah satu kelas pelatihan yang tersedia.")
            if not data.get("nik") or not data["nik"].isdigit() or len(data["nik"]) not in (16,):
                raise ValueError("NIK wajib 16 digit angka.")
            photo_name = save_photo(request.files.get("photo"))
            if not photo_name:
                raise ValueError("Pasfoto wajib diunggah.")
            code = "MTR-" + datetime.now().strftime("%y%m%d") + "-" + secrets.token_hex(3).upper()
            with db() as cur:
                cur.execute("""INSERT INTO registrations(form_type,registration_code,created_at,updated_at,data,photo)
                               VALUES(%s,%s,%s,%s,%s,%s)""",
                            (kind,code,datetime.now(),datetime.now(),json.dumps(data,ensure_ascii=False),photo_name))
                rid = cur.lastrowid
            log_action("TAMBAH PENDAFTARAN", f"{code} · {data['nama']}")
            flash("Data berhasil disimpan. Formulir siap dicetak.", "success")
            return redirect(url_for("print_registration", rid=rid))
        except Exception as e:
            if photo_name:
                (UPLOAD_DIR/photo_name).unlink(missing_ok=True)
            flash(str(e), "error")
    return render_template("registration_form.html", kind=kind, fields=fields,
                           programs=PROGRAMS, today=date.today().isoformat())

@app.route("/pendaftaran/<int:rid>/cetak")
@login_required
def print_registration(rid):
    row = fetch_registration(rid)
    if not row: abort(404)
    data = row["data"] if isinstance(row["data"],dict) else json.loads(row["data"])
    fields = PR_FIELDS if row["form_type"]=="prakerin" else COURSE_FIELDS
    return render_template("print_registration.html", row=row, data=data, fields=fields,
                           today=date.today().strftime("%d-%m-%Y"))

@app.route("/pendaftaran/<int:rid>/edit", methods=["GET","POST"])
@login_required
def edit_registration(rid):
    row = fetch_registration(rid)
    if not row: abort(404)
    data = row["data"] if isinstance(row["data"],dict) else json.loads(row["data"])
    fields = PR_FIELDS if row["form_type"]=="prakerin" else COURSE_FIELDS
    if request.method=="POST":
        updated = {k:request.form.get(k,"").strip() for k,_ in fields}
        if not updated.get("nama"):
            flash("Nama wajib diisi.", "error")
        elif row["form_type"]=="kursus" and updated.get("program_kursus") not in PROGRAMS:
            flash("Program kursus tidak valid.", "error")
        elif not updated.get("nik","").isdigit() or len(updated["nik"])!=16:
            flash("NIK wajib 16 digit.", "error")
        else:
            new_photo = None
            try:
                if request.files.get("photo") and request.files["photo"].filename:
                    new_photo = save_photo(request.files["photo"])
                with db() as cur:
                    cur.execute("UPDATE registrations SET data=%s,photo=COALESCE(%s,photo),updated_at=%s WHERE id=%s",
                                (json.dumps(updated,ensure_ascii=False),new_photo,datetime.now(),rid))
                if new_photo and row["photo"]:
                    (UPLOAD_DIR/row["photo"]).unlink(missing_ok=True)
                log_action("EDIT PENDAFTARAN", row["registration_code"])
                flash("Data berhasil diperbarui.", "success")
                return redirect(url_for("dashboard"))
            except Exception as e:
                if new_photo: (UPLOAD_DIR/new_photo).unlink(missing_ok=True)
                flash(f"Gagal memperbarui data: {e}", "error")
    return render_template("registration_form.html", kind=row["form_type"], fields=fields,
                           programs=PROGRAMS, today=date.today().isoformat(),
                           edit_mode=True, data=data, row=row)

@app.route("/pendaftaran/<int:rid>/status", methods=["POST"])
@login_required
def update_status(rid):
    new_status = request.form.get("status","")
    note = request.form.get("report_note","").strip()
    if new_status not in {"Baru","Diproses","Selesai","Ditolak"}: abort(400)
    with db() as cur:
        cur.execute("UPDATE registrations SET status=%s,report_note=%s,updated_at=%s WHERE id=%s",
                    (new_status,note,datetime.now(),rid))
    log_action("UBAH STATUS", f"ID {rid} → {new_status}")
    flash("Status dan keterangan laporan berhasil diperbarui.", "success")
    return redirect(url_for("dashboard"))

@app.route("/pendaftaran/<int:rid>/hapus", methods=["POST"])
@login_required
def delete_registration(rid):
    row = fetch_registration(rid)
    if row:
        with db() as cur:
            cur.execute("DELETE FROM registrations WHERE id=%s", (rid,))
        if row["photo"]: (UPLOAD_DIR/row["photo"]).unlink(missing_ok=True)
        log_action("HAPUS PENDAFTARAN", row["registration_code"])
        flash("Data pendaftaran dihapus.", "success")
    return redirect(url_for("dashboard"))

@app.route("/export/excel")
@login_required
def excel_export():
    log_action("EKSPOR EXCEL", "Ekspor seluruh data pendaftaran")
    return export_excel()

@app.route("/import/excel", methods=["GET","POST"])
@login_required
def excel_import():
    if request.method=="POST":
        f = request.files.get("excel")
        if not f or not f.filename.lower().endswith(".xlsx"):
            flash("Pilih file Excel .xlsx.", "error")
            return redirect(url_for("excel_import"))
        try:
            wb = load_workbook(f, read_only=True, data_only=True)
            ws = wb["Pendaftaran"] if "Pendaftaran" in wb.sheetnames else wb.active
            inserted = 0
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row)<13 or not row[12]: continue
                d = json.loads(str(row[12]))
                kind = str(row[2] or "kursus")
                if kind not in {"prakerin","kursus"}: kind="kursus"
                if not d.get("nama") or not d.get("nik"): continue
                code = "IMP-" + datetime.now().strftime("%y%m%d%H%M%S") + "-" + secrets.token_hex(2).upper()
                with db() as cur:
                    cur.execute("""INSERT INTO registrations(form_type,registration_code,created_at,updated_at,status,report_note,data,photo)
                                   VALUES(%s,%s,%s,%s,'Baru',%s,%s,NULL)""",
                                (kind,code,datetime.now(),datetime.now(),"Diimpor dari Excel",json.dumps(d,ensure_ascii=False)))
                inserted += 1
            flash(f"Impor selesai: {inserted} baris data berhasil ditambahkan. Foto tidak ikut diimpor dari Excel.", "success")
            log_action("IMPOR EXCEL", f"{inserted} data")
        except Exception as e:
            flash(f"Gagal membaca Excel: {e}", "error")
        return redirect(url_for("dashboard"))
    return render_template("import_excel.html")

@app.route("/bank-nilai", methods=["GET","POST"])
@login_required
def grade_bank():
    if request.method=="POST":
        nama = request.form.get("nama_siswa","").strip()
        mapel = request.form.get("mata_pelajaran","").strip()
        program = request.form.get("program_kursus","").strip()
        nilai_raw = request.form.get("nilai","").strip().replace(",",".")
        try:
            nilai = float(nilai_raw)
            if not nama or not mapel or not 0 <= nilai <= 100:
                raise ValueError()
            predikat = "A" if nilai>=90 else "B" if nilai>=80 else "C" if nilai>=70 else "D" if nilai>=60 else "E"
            with db() as cur:
                cur.execute("""INSERT INTO bank_nilai(nama_siswa,program_kursus,mata_pelajaran,nilai,predikat,keterangan,tanggal_nilai,created_at)
                               VALUES(%s,%s,%s,%s,%s,%s,%s,%s)""",
                            (nama,program,mapel,nilai,predikat,request.form.get("keterangan","").strip(),
                             request.form.get("tanggal_nilai") or date.today(),datetime.now()))
            log_action("TAMBAH BANK NILAI", f"{nama} · {mapel} · {nilai}")
            flash("Nilai berhasil ditambahkan ke bank nilai.", "success")
        except ValueError:
            flash("Isi nama, mata pelajaran, dan nilai 0 sampai 100 dengan benar.", "error")
        return redirect(url_for("grade_bank"))
    with db() as cur:
        cur.execute("SELECT * FROM bank_nilai ORDER BY tanggal_nilai DESC,id DESC LIMIT 500")
        grades = cur.fetchall()
    return render_template("grade_bank.html", grades=grades, today=date.today().isoformat())

@app.route("/bank-nilai/export")
@login_required
def grade_export():
    wb=Workbook(); ws=wb.active; ws.title="Bank Nilai"
    ws.append(["ID","Nama Siswa","Program","Mata Pelajaran","Nilai","Predikat","Keterangan","Tanggal"])
    with db() as cur:
        cur.execute("SELECT * FROM bank_nilai ORDER BY id DESC"); rows=cur.fetchall()
    for r in rows:
        ws.append([r["id"],r["nama_siswa"],r["program_kursus"],r["mata_pelajaran"],float(r["nilai"]),r["predikat"],r["keterangan"],r["tanggal_nilai"].isoformat()])
    for cell in ws[1]:
        cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="172B4D")
    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),40)
    out=io.BytesIO(); wb.save(out); out.seek(0)
    return app.response_class(out.getvalue(),mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                              headers={"Content-Disposition":'attachment; filename="metronics_bank_nilai.xlsx"'})

@app.route("/uploads/<path:name>")
@login_required
def uploaded(name):
    if not re.fullmatch(r"[a-f0-9]{32}\.(jpg|jpeg|png|webp)", name):
        abort(404)
    return send_from_directory(UPLOAD_DIR,name)

@app.errorhandler(RequestEntityTooLarge)
def too_large(_):
    flash(f"Ukuran unggahan melebihi batas {app.config['MAX_CONTENT_LENGTH']//(1024*1024)} MB.", "error")
    return redirect(request.referrer or url_for("dashboard"))

@app.errorhandler(404)
def not_found(_):
    return render_template("message.html", title="Tidak ditemukan", message="Halaman atau data tidak ditemukan."),404

if __name__ == "__main__":
    init_db()
    app.run(host=os.getenv("FLASK_HOST","127.0.0.1"),
            port=int(os.getenv("FLASK_PORT","5000")), debug=False)
