from flask import Flask, render_template, request, redirect, url_for, send_file
import sqlite3
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime
import io

app = Flask(__name__)
DB_PATH = Path("dataajb.db")


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def ensure_schema():
    conn = get_conn()
    try:
        cols = conn.execute("PRAGMA table_info(warga)").fetchall()
        if not cols:
            conn.close()
            return
        has_id_pk = any(c[1] == 'id' and c[2].upper().startswith('INTEGER') and c[5] == 1 for c in cols)
        # Check if nomor_akta has unique index
        idxs = conn.execute("PRAGMA index_list(warga)").fetchall()
        has_unique_nomor_akta = False
        for idx in idxs:
            if idx[2] == 1:  # unique
                idx_name = idx[1]
                info = conn.execute(f"PRAGMA index_info({idx_name})").fetchall()
                if info and info[0][2] == 'nomor_akta':
                    has_unique_nomor_akta = True
                    break

        # Detect old schema where no_telp is PRIMARY KEY
        old_pk_is_no_telp = any(c[1] == 'no_telp' and c[5] == 1 for c in cols)

        if not has_id_pk or not has_unique_nomor_akta or old_pk_is_no_telp:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS warga_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    no_telp TEXT,
                    nama_pegawai TEXT,
                    nomor_akta TEXT UNIQUE,
                    tanggal TEXT,
                    nama_penyerah TEXT,
                    alamat_penyerah TEXT,
                    nik_penyerah TEXT,
                    nama_penerima TEXT,
                    alamat_penerima TEXT,
                    nik_penerima TEXT,
                    nomor_hak TEXT,
                    letak_tanah TEXT,
                    luas_tanah TEXT,
                    luas_bangunan TEXT,
                    harga_transaksi TEXT,
                    data_lengkap TEXT
                )
                """
            )
            conn.execute(
                """
                INSERT OR IGNORE INTO warga_new (
                    no_telp, nama_pegawai, nomor_akta, tanggal, nama_penyerah, alamat_penyerah,
                    nik_penyerah, nama_penerima, alamat_penerima, nik_penerima, nomor_hak, letak_tanah,
                    luas_tanah, luas_bangunan, harga_transaksi, data_lengkap
                )
                SELECT 
                    no_telp, nama_pegawai, nomor_akta, tanggal, nama_penyerah, alamat_penyerah,
                    nik_penyerah, nama_penerima, alamat_penerima, nik_penerima, nomor_hak, letak_tanah,
                    luas_tanah, luas_bangunan, harga_transaksi, data_lengkap
                FROM warga
                """
            )
            conn.execute("DROP TABLE warga")
            conn.execute("ALTER TABLE warga_new RENAME TO warga")
            conn.commit()
        # Normalize empty strings to NULL for date and unique fields
        conn.execute("UPDATE warga SET tanggal = NULL WHERE tanggal = ''")
        conn.execute("UPDATE warga SET nomor_akta = NULL WHERE nomor_akta = ''")
        conn.commit()
        # Ensure created_at column exists and backfill values
        cols = conn.execute("PRAGMA table_info(warga)").fetchall()
        has_created_at = any(c[1] == 'created_at' for c in cols)
        if not has_created_at:
            conn.execute("ALTER TABLE warga ADD COLUMN created_at TEXT")
            # Backfill: use tanggal if available, otherwise current date
            conn.execute("UPDATE warga SET created_at = tanggal WHERE tanggal IS NOT NULL AND tanggal <> ''")
            conn.execute("UPDATE warga SET created_at = DATE('now') WHERE created_at IS NULL")
            conn.commit()
    finally:
        conn.close()


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/rekap")
def warga_list():
    conn = get_conn()
    rows = conn.execute("""
        SELECT id, no_telp, nama_pegawai, nomor_akta, tanggal, nama_penyerah, alamat_penyerah,
               nik_penyerah, nama_penerima, alamat_penerima, nik_penerima, nomor_hak, letak_tanah,
               luas_tanah, luas_bangunan, harga_transaksi, data_lengkap
        FROM warga
        ORDER BY no_telp ASC;
    """).fetchall()
    conn.close()
    return render_template("warga_list.html", rows=rows)


@app.route("/dashboard")
def dashboard():
    conn = get_conn()
    try:
        total = conn.execute("SELECT COUNT(*) FROM warga").fetchone()[0]

        now = datetime.now()
        current_year = now.strftime("%Y")
        selected_year = request.args.get("year", current_year)
        current_year_month = now.strftime("%Y-%m")
        bulan_ini = conn.execute(
            """
            SELECT COUNT(*) FROM warga
            WHERE tanggal GLOB ?
            """,
            (current_year_month + '-[0-3][0-9]',),
        ).fetchone()[0]

        menunggu_berkas = conn.execute(
            "SELECT COUNT(*) FROM warga WHERE data_lengkap = 'Tidak'"
        ).fetchone()[0]

        selesai = conn.execute(
            """
            SELECT COUNT(*) FROM warga
            WHERE data_lengkap = 'Ya' AND COALESCE(nomor_akta, '') <> ''
            """
        ).fetchone()[0]

        sedang_diproses = max(0, total - selesai - menunggu_berkas)

        monthly_rows = conn.execute(
            """
            SELECT substr(tanggal, 6, 2) AS m, COUNT(*) AS c
            FROM warga
            WHERE tanggal GLOB ?
            GROUP BY m
            ORDER BY CAST(m AS INTEGER)
            """,
            (selected_year + '-[0-1][0-9]-[0-3][0-9]',),
        ).fetchall()

        month_counts = [0] * 12
        for r in monthly_rows:
            try:
                idx = int(r["m"]) - 1
            except Exception:
                continue
            if 0 <= idx < 12:
                month_counts[idx] = r["c"]

        max_count = max(month_counts) if month_counts else 0
        if max_count == 0:
            max_count = 1

        latest = conn.execute(
            """
            SELECT id, nomor_akta, tanggal, nama_penyerah, nama_penerima, nama_pegawai, data_lengkap
            FROM warga
            ORDER BY id DESC
            LIMIT 10
            """
        ).fetchall()

        melewati_tenggat = conn.execute(
            """
            SELECT COUNT(*) FROM warga
            WHERE (nomor_akta IS NULL OR nomor_akta = '')
              AND tanggal IS NOT NULL
              AND julianday('now') - julianday(tanggal) > 30
            """
        ).fetchone()[0]

    finally:
        conn.close()

    months_labels = [
        "Jan", "Feb", "Mar", "Apr", "Mei", "Jun",
        "Jul", "Agu", "Sep", "Okt", "Nov", "Des",
    ]
    current_month_label = months_labels[int(datetime.now().strftime('%m')) - 1]

    has_chart_data = any(month_counts)
    return render_template(
        "dashboard.html",
        total=total,
        bulan_ini=bulan_ini,
        sedang_diproses=sedang_diproses,
        selesai=selesai,
        menunggu_berkas=menunggu_berkas,
        month_counts=month_counts,
        months_labels=months_labels,
        max_count=max_count,
        latest=latest,
        has_chart_data=has_chart_data,
        notif_berkas=menunggu_berkas,
        notif_tenggat=melewati_tenggat,
        current_year=selected_year,
        current_month_label=current_month_label,
        year_options=[str(y) for y in range(int(current_year)-4, int(current_year)+1)],
        selected_year=selected_year,
    )


@app.route("/search")
def search():
    conn = get_conn()
    params = []
    where_clauses = []

    kata_kunci = request.args.get("kata_kunci", "").strip()
    nama_penyerah = request.args.get("nama_penyerah", "").strip()
    nama_penerima = request.args.get("nama_penerima", "").strip()
    nomor_ajb = request.args.get("nomor_ajb", "").strip()
    nomor_hak = request.args.get("nomor_hak", "").strip()
    nik_penyerah = request.args.get("nik_penyerah", "").strip()
    nik_penerima = request.args.get("nik_penerima", "").strip()
    no_telepon = request.args.get("no_telepon", "").strip()

    use_or = False
    if kata_kunci:
        use_or = True
        like = f"%{kata_kunci}%"
        or_fields = [
            "nama_penyerah", "nama_penerima", "nomor_akta", "nomor_hak",
            "nik_penyerah", "nik_penerima", "no_telp",
        ]
        where_clauses.append(
            "(" + " OR ".join([f"{f} LIKE ?" for f in or_fields]) + ")"
        )
        params.extend([like] * len(or_fields))

    if nama_penyerah:
        where_clauses.append("nama_penyerah LIKE ?")
        params.append(f"%{nama_penyerah}%")
    if nama_penerima:
        where_clauses.append("nama_penerima LIKE ?")
        params.append(f"%{nama_penerima}%")
    if nomor_ajb:
        where_clauses.append("nomor_akta LIKE ?")
        params.append(f"%{nomor_ajb}%")
    if nomor_hak:
        where_clauses.append("nomor_hak LIKE ?")
        params.append(f"%{nomor_hak}%")
    if nik_penyerah:
        where_clauses.append("nik_penyerah LIKE ?")
        params.append(f"%{nik_penyerah}%")
    if nik_penerima:
        where_clauses.append("nik_penerima LIKE ?")
        params.append(f"%{nik_penerima}%")
    if no_telepon:
        where_clauses.append("no_telp LIKE ?")
        params.append(f"%{no_telepon}%")

    query = "SELECT rowid AS id, tanggal, nomor_akta, nama_penyerah, nama_penerima, nomor_hak, nama_pegawai, data_lengkap FROM warga"
    if where_clauses:
        connector = " AND "
        # if kata_kunci present, AND other fields with it
        query += " WHERE " + connector.join(where_clauses)
    query += " ORDER BY tanggal DESC"

    rows = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "search.html",
        rows=rows,
        kata_kunci=kata_kunci,
        nama_penyerah=nama_penyerah,
        nama_penerima=nama_penerima,
        nomor_ajb=nomor_ajb,
        nomor_hak=nomor_hak,
        nik_penyerah=nik_penyerah,
        nik_penerima=nik_penerima,
        no_telepon=no_telepon,
    )


@app.route("/add", methods=["GET", "POST"])
def add_warga():
    if request.method == "POST":
        no_telp = (request.form.get("no_telp") or "").strip()
        nama_pegawai = (request.form.get("nama_pegawai") or "").strip()
        nomor_akta = (request.form.get("nomor_akta") or "").strip()
        if nomor_akta == "":
            nomor_akta = None
        tanggal = (request.form.get("tanggal") or "").strip()
        if tanggal == "":
            tanggal = None
        created_at = datetime.now().strftime("%Y-%m-%d")
        nama_penyerah = (request.form.get("nama_penyerah") or "").strip()
        alamat_penyerah = (request.form.get("alamat_penyerah") or "").strip()
        nik_penyerah = (request.form.get("nik_penyerah") or "").strip()
        nama_penerima = (request.form.get("nama_penerima") or "").strip()
        alamat_penerima = (request.form.get("alamat_penerima") or "").strip()
        nik_penerima = (request.form.get("nik_penerima") or "").strip()
        nomor_hak = (request.form.get("nomor_hak") or "").strip()
        letak_tanah = (request.form.get("letak_tanah") or "").strip()
        luas_tanah = (request.form.get("luas_tanah") or "").strip()
        luas_bangunan = (request.form.get("luas_bangunan") or "").strip()
        harga_transaksi = (request.form.get("harga_transaksi") or "").strip()
        data_lengkap = (request.form.get("data_lengkap") or "").strip()

        conn = get_conn()
        try:
            conn.execute("""
                INSERT INTO warga (
                    no_telp, nama_pegawai, nomor_akta, tanggal,
                    nama_penyerah, alamat_penyerah, nik_penyerah,
                    nama_penerima, alamat_penerima, nik_penerima,
                    nomor_hak, letak_tanah, luas_tanah, luas_bangunan,
                    harga_transaksi, data_lengkap, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                no_telp, nama_pegawai, nomor_akta, tanggal,
                nama_penyerah, alamat_penyerah, nik_penyerah,
                nama_penerima, alamat_penerima, nik_penerima,
                nomor_hak, letak_tanah, luas_tanah, luas_bangunan,
                harga_transaksi, data_lengkap, created_at
            ))
            conn.commit()
        except sqlite3.IntegrityError as e:
            conn.rollback()
            err = str(e)
            if "UNIQUE constraint failed" in err and "warga.nomor_akta" in err:
                error_msg = "Nomor akta AJB sudah terdaftar. Gunakan nomor yang berbeda."
            else:
                error_msg = "Data melanggar aturan unik. Periksa kembali input Anda."
            conn.close()
            return render_template("add_warga.html", error_msg=error_msg, form=request.form)
        except Exception as e:
            conn.rollback()
            error_msg = f"Gagal menyimpan: {e}"
            conn.close()
            return render_template("add_warga.html", error_msg=error_msg, form=request.form)
        finally:
            try:
                conn.close()
            except Exception:
                pass
        return redirect(url_for("warga_list"))
    return render_template("add_warga.html")


@app.route("/edit/<int:id>", methods=["GET", "POST"])
def edit_warga(id: int):
    conn = get_conn()
    if request.method == "POST":
        no_telp = (request.form.get("no_telp") or "").strip()
        nama_pegawai = (request.form.get("nama_pegawai") or "").strip()
        nomor_akta = (request.form.get("nomor_akta") or "").strip() or None
        tanggal = (request.form.get("tanggal") or "").strip() or None
        nama_penyerah = (request.form.get("nama_penyerah") or "").strip()
        alamat_penyerah = (request.form.get("alamat_penyerah") or "").strip()
        nik_penyerah = (request.form.get("nik_penyerah") or "").strip()
        nama_penerima = (request.form.get("nama_penerima") or "").strip()
        alamat_penerima = (request.form.get("alamat_penerima") or "").strip()
        nik_penerima = (request.form.get("nik_penerima") or "").strip()
        nomor_hak = (request.form.get("nomor_hak") or "").strip()
        letak_tanah = (request.form.get("letak_tanah") or "").strip()
        luas_tanah = (request.form.get("luas_tanah") or "").strip()
        luas_bangunan = (request.form.get("luas_bangunan") or "").strip()
        harga_transaksi = (request.form.get("harga_transaksi") or "").strip()
        data_lengkap = (request.form.get("data_lengkap") or "").strip()

        try:
            conn.execute(
                """
                UPDATE warga SET
                    no_telp = ?, nama_pegawai = ?, nomor_akta = ?, tanggal = ?,
                    nama_penyerah = ?, alamat_penyerah = ?, nik_penyerah = ?,
                    nama_penerima = ?, alamat_penerima = ?, nik_penerima = ?,
                    nomor_hak = ?, letak_tanah = ?, luas_tanah = ?, luas_bangunan = ?,
                    harga_transaksi = ?, data_lengkap = ?
                WHERE id = ?
                """,
                (
                    no_telp, nama_pegawai, nomor_akta, tanggal,
                    nama_penyerah, alamat_penyerah, nik_penyerah,
                    nama_penerima, alamat_penerima, nik_penerima,
                    nomor_hak, letak_tanah, luas_tanah, luas_bangunan,
                    harga_transaksi, data_lengkap, id,
                ),
            )
            conn.commit()
        except sqlite3.IntegrityError as e:
            conn.rollback()
            err = str(e)
            if "UNIQUE constraint failed" in err and "warga.nomor_akta" in err:
                error_msg = "Nomor akta AJB sudah terdaftar. Gunakan nomor yang berbeda."
            else:
                error_msg = "Data melanggar aturan unik. Periksa kembali input Anda."
            conn.close()
            # Render kembali form edit dengan data yang dimasukkan
            form = dict(request.form)
            return render_template("add_warga.html", error_msg=error_msg, form=form, edit_mode=True)
        finally:
            try:
                conn.close()
            except Exception:
                pass
        return redirect(url_for("warga_list"))

    # GET
    row = conn.execute("SELECT * FROM warga WHERE id = ?", (id,)).fetchone()
    conn.close()
    if not row:
        return redirect(url_for("warga_list"))
    form = dict(row)
    return render_template("add_warga.html", form=form, edit_mode=True)


@app.route("/delete/<int:id>", methods=["POST"])
def delete_warga(id: int):
    conn = get_conn()
    try:
        conn.execute("DELETE FROM warga WHERE id = ?", (id,))
        conn.commit()
    finally:
        conn.close()
    return redirect(url_for("warga_list"))


@app.route("/export_excel")
def export_excel():
    """Export rekap data ke Excel"""
    conn = get_conn()
    rows = conn.execute("""
        SELECT no_telp, nama_pegawai, nomor_akta, tanggal, nama_penyerah, alamat_penyerah,
               nik_penyerah, nama_penerima, alamat_penerima, nik_penerima, nomor_hak, letak_tanah,
               luas_tanah, luas_bangunan, harga_transaksi, data_lengkap
        FROM warga
        ORDER BY no_telp ASC;
    """).fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Rekap AJB"

    # Lebar kolom
    column_widths = [15, 18, 14, 12, 20, 25, 18, 20, 25, 18, 14, 18, 12, 12, 18, 14]
    for idx, width in enumerate(column_widths, 1):
        ws.column_dimensions[chr(64 + idx)].width = width

    # Style header
    header_fill = PatternFill(start_color="23395D", end_color="23395D", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    headers = [
        "No Telepon", "Staff Notaris", "Nomor Akta AJB", "Tanggal",
        "Nama Penyerah", "Alamat Penyerah", "NIK Penyerah",
        "Nama Penerima", "Alamat Penerima", "NIK Penerima",
        "Nomor Hak", "Letak Tanah", "Luas Tanah", "Luas Bangunan",
        "Harga Transaksi", "Data Lengkap",
    ]

    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border

    # Data
    data_font = Font(size=9)
    data_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for row_num, row in enumerate(rows, 2):
        for col_num, key in enumerate([
            "no_telp", "nama_pegawai", "nomor_akta", "tanggal",
            "nama_penyerah", "alamat_penyerah", "nik_penyerah",
            "nama_penerima", "alamat_penerima", "nik_penerima",
            "nomor_hak", "letak_tanah", "luas_tanah", "luas_bangunan",
            "harga_transaksi", "data_lengkap"
        ], 1):
            value = row[key]
            cell = ws.cell(row=row_num, column=col_num)
            cell.value = value if value not in (None, "") else "-"
            cell.font = data_font
            cell.alignment = data_alignment
            cell.border = thin_border

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 25

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    tanggal_sekarang = datetime.now().strftime("%d-%m-%Y")
    filename = f"Rekap_AJB_{tanggal_sekarang}.xlsx"

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


if __name__ == "__main__":
    if not DB_PATH.exists():
        raise SystemExit("File dataajb.db tidak ditemukan di folder ini!")
    ensure_schema()
    app.run(debug=True)
