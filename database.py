import sqlite3
import os
import sys
import io
import json
import shutil
import zipfile
from datetime import datetime

def get_app_data_dir():
    """Simpan database di folder lokal aplikasi / AppData agar aman saat di-install di Program Files."""
    if getattr(sys, 'frozen', False):
        appdata = os.environ.get('LOCALAPPDATA') or os.path.expanduser('~')
        path = os.path.join(appdata, 'RAPOR_SMP_AFGO')
    else:
        path = os.path.dirname(os.path.abspath(__file__))
    os.makedirs(path, exist_ok=True)
    os.makedirs(os.path.join(path, 'uploads'), exist_ok=True)
    return path

DB_PATH = os.path.join(get_app_data_dir(), 'rapor_smp_afgo.db')
UPLOAD_DIR = os.path.join(get_app_data_dir(), 'uploads')

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

def init_db():
    conn = get_db()
    c = conn.cursor()

    c.execute("""
    CREATE TABLE IF NOT EXISTS sekolah (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        logo_path TEXT DEFAULT '',
        nama_sekolah TEXT DEFAULT 'SMP AL FALAH GONDANGLEGI',
        npsn TEXT DEFAULT '',
        nss TEXT DEFAULT '',
        akreditasi TEXT DEFAULT 'A',
        alamat TEXT DEFAULT 'Jl. Sumbermanis No. 04 Ganjaran - Gondanglegi - Malang',
        website TEXT DEFAULT '',
        no_telp TEXT DEFAULT '',
        tahun_pelajaran TEXT DEFAULT '2025/2026',
        kota TEXT DEFAULT 'Gondanglegi',
        tanggal_rapor TEXT DEFAULT '20 Juni 2026'
    )
    """)
    c.execute("INSERT OR IGNORE INTO sekolah (id) VALUES (1)")

    c.execute("""
    CREATE TABLE IF NOT EXISTS guru (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT NOT NULL,
        jabatan TEXT NOT NULL,
        wali_kelas TEXT DEFAULT '',
        nip TEXT DEFAULT '-',
        nuptk TEXT DEFAULT '-'
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS siswa (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT NOT NULL,
        nis TEXT DEFAULT '',
        nisn TEXT DEFAULT '',
        kelas TEXT NOT NULL,
        fase TEXT DEFAULT 'D'
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS mapel_pengampu (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama_mapel TEXT NOT NULL,
        kelas TEXT NOT NULL,
        guru_id INTEGER,
        jam_per_minggu INTEGER DEFAULT 2,
        FOREIGN KEY (guru_id) REFERENCES guru(id) ON DELETE SET NULL
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS ekstrakurikuler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama_ekskul TEXT NOT NULL,
        pembina TEXT DEFAULT '',
        kegiatan TEXT DEFAULT ''
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS kokurikuler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        mapel_id INTEGER,
        bidang_mapel TEXT NOT NULL,
        guru_pengampu TEXT DEFAULT '',
        kegiatan TEXT DEFAULT '',
        dimensi TEXT NOT NULL,
        FOREIGN KEY (mapel_id) REFERENCES mapel_pengampu(id) ON DELETE SET NULL
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS cp_atp (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        mapel_id INTEGER NOT NULL,
        bab TEXT NOT NULL,
        cp TEXT NOT NULL,
        atp TEXT NOT NULL,
        kktp REAL DEFAULT 75,
        FOREIGN KEY (mapel_id) REFERENCES mapel_pengampu(id) ON DELETE CASCADE
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS nilai_harian (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER NOT NULL,
        mapel_id INTEGER NOT NULL,
        cp_id INTEGER NOT NULL,
        keterangan TEXT DEFAULT 'NH 1',
        nilai REAL NOT NULL,
        FOREIGN KEY (siswa_id) REFERENCES siswa(id) ON DELETE CASCADE,
        FOREIGN KEY (mapel_id) REFERENCES mapel_pengampu(id) ON DELETE CASCADE,
        FOREIGN KEY (cp_id) REFERENCES cp_atp(id) ON DELETE CASCADE
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS nilai_ekskul (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER NOT NULL,
        ekskul_id INTEGER NOT NULL,
        nilai TEXT DEFAULT 'Baik',
        deskripsi TEXT DEFAULT '',
        FOREIGN KEY (siswa_id) REFERENCES siswa(id) ON DELETE CASCADE,
        FOREIGN KEY (ekskul_id) REFERENCES ekstrakurikuler(id) ON DELETE CASCADE
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS nilai_kokurikuler (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER NOT NULL,
        kokurikuler_id INTEGER NOT NULL,
        dimensi TEXT NOT NULL,
        nilai TEXT DEFAULT 'Berkembang Sesuai Harapan',
        deskripsi TEXT DEFAULT '',
        FOREIGN KEY (siswa_id) REFERENCES siswa(id) ON DELETE CASCADE,
        FOREIGN KEY (kokurikuler_id) REFERENCES kokurikuler(id) ON DELETE CASCADE
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS nilai_sumatif (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER NOT NULL,
        mapel_id INTEGER NOT NULL,
        sts_ganjil REAL,
        sas_ganjil REAL,
        sts_genap REAL,
        sas_genap REAL,
        sat REAL,
        UNIQUE(siswa_id, mapel_id),
        FOREIGN KEY (siswa_id) REFERENCES siswa(id) ON DELETE CASCADE,
        FOREIGN KEY (mapel_id) REFERENCES mapel_pengampu(id) ON DELETE CASCADE
    )
    """)

    c.execute("""
    CREATE TABLE IF NOT EXISTS absensi (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        siswa_id INTEGER NOT NULL UNIQUE,
        hadir INTEGER DEFAULT 0,
        ijin INTEGER DEFAULT 0,
        sakit INTEGER DEFAULT 0,
        alpha INTEGER DEFAULT 0,
        keputusan TEXT DEFAULT 'Naik ke kelas berikutnya',
        FOREIGN KEY (siswa_id) REFERENCES siswa(id) ON DELETE CASCADE
    )
    """)

    conn.commit()
    conn.close()

# =========================================================
# FITUR BACKUP & PULIHKAN (RESTORE)
# =========================================================
def get_backup_info():
    conn = get_db()
    sek = dict(conn.execute("SELECT nama_sekolah, tahun_pelajaran FROM sekolah WHERE id=1").fetchone())
    counts = {
        'guru': conn.execute("SELECT COUNT(*) FROM guru").fetchone()[0],
        'siswa': conn.execute("SELECT COUNT(*) FROM siswa").fetchone()[0],
        'mapel': conn.execute("SELECT COUNT(*) FROM mapel_pengampu").fetchone()[0],
        'nilai_harian': conn.execute("SELECT COUNT(*) FROM nilai_harian").fetchone()[0],
        'nilai_sumatif': conn.execute("SELECT COUNT(*) FROM nilai_sumatif").fetchone()[0],
    }
    conn.close()
    db_size_kb = round(os.path.getsize(DB_PATH) / 1024, 1) if os.path.exists(DB_PATH) else 0
    mtime = datetime.fromtimestamp(os.path.getmtime(DB_PATH)).strftime('%d-%m-%Y %H:%M:%S') if os.path.exists(DB_PATH) else '-'
    auto_bak = os.path.join(get_app_data_dir(), 'auto_backup_sebelum_restore.zip')
    return {
        'db_path': DB_PATH,
        'db_size_kb': db_size_kb,
        'last_modified': mtime,
        'sekolah': sek,
        'counts': counts,
        'has_safety_backup': os.path.exists(auto_bak)
    }

def create_backup_zip():
    """Membuat file ZIP backup konsisten (SQLite online backup + folder uploads + metadata JSON)."""
    tmp_db = os.path.join(get_app_data_dir(), '_tmp_backup_snapshot.db')
    if os.path.exists(tmp_db):
        os.remove(tmp_db)

    src_conn = sqlite3.connect(DB_PATH)
    dst_conn = sqlite3.connect(tmp_db)
    with dst_conn:
        src_conn.backup(dst_conn)
    dst_conn.close()
    src_conn.close()

    info = get_backup_info()
    meta = {
        'app': 'RAPOR SMP AFGO',
        'version': '1.0',
        'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'sekolah': info['sekolah'],
        'counts': info['counts']
    }

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.write(tmp_db, arcname='rapor_smp_afgo.db')
        zf.writestr('backup_info.json', json.dumps(meta, indent=2, ensure_ascii=False))
        if os.path.isdir(UPLOAD_DIR):
            for fname in os.listdir(UPLOAD_DIR):
                fpath = os.path.join(UPLOAD_DIR, fname)
                if os.path.isfile(fpath):
                    zf.write(fpath, arcname=f'uploads/{fname}')

    if os.path.exists(tmp_db):
        os.remove(tmp_db)

    buf.seek(0)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    return buf, f"Backup_RAPOR_SMP_AFGO_{stamp}.zip"

def restore_backup_zip(file_stream):
    """Memulihkan database dan folder uploads dari file ZIP backup dengan pengaman otomatis."""
    raw_bytes = file_stream.read()
    zf_buf = io.BytesIO(raw_bytes)
    if not zipfile.is_zipfile(zf_buf):
        raise ValueError("File yang dipilih bukan arsip ZIP backup yang valid.")

    zf_buf.seek(0)
    with zipfile.ZipFile(zf_buf, 'r') as zf:
        names = zf.namelist()
        if 'rapor_smp_afgo.db' not in names:
            raise ValueError("File ZIP tidak berisi database 'rapor_smp_afgo.db'. Pastikan memilih file backup RAPOR SMP AFGO.")

        # Validasi bahwa file .db di dalam zip benar-benar SQLite valid
        db_bytes = zf.read('rapor_smp_afgo.db')
        if not db_bytes.startswith(b'SQLite format 3\x00'):
            raise ValueError("File database di dalam arsip backup rusak atau bukan format SQLite.")

        # Simpan cadangan pengaman otomatis sebelum menimpa data saat ini
        if os.path.exists(DB_PATH):
            safety_buf, _ = create_backup_zip()
            safety_path = os.path.join(get_app_data_dir(), 'auto_backup_sebelum_restore.zip')
            with open(safety_path, 'wb') as sf:
                sf.write(safety_buf.read())

        # Tulis database hasil restore
        tmp_restore = DB_PATH + '.restoring'
        with open(tmp_restore, 'wb') as tf:
            tf.write(db_bytes)

        # Verifikasi integritas tabel SQLite
        test_conn = sqlite3.connect(tmp_restore)
        res = test_conn.execute("PRAGMA integrity_check").fetchone()[0]
        test_conn.close()
        if res.lower() != 'ok':
            os.remove(tmp_restore)
            raise ValueError("Pemeriksaan integritas database gagal. Proses restore dibatalkan.")

        shutil.move(tmp_restore, DB_PATH)

        # Pulihkan folder uploads (Logo Sekolah, dll)
        os.makedirs(UPLOAD_DIR, exist_ok=True)
        for member in names:
            if member.startswith('uploads/') and not member.endswith('/'):
                fname = os.path.basename(member)
                if fname:
                    with open(os.path.join(UPLOAD_DIR, fname), 'wb') as uf:
                        uf.write(zf.read(member))

    init_db()
    return get_backup_info()

def reset_all_data():
    """Membuat backup otomatis terlebih dahulu, lalu mengosongkan seluruh data untuk tahun ajaran baru."""
    if os.path.exists(DB_PATH):
        safety_buf, _ = create_backup_zip()
        safety_path = os.path.join(get_app_data_dir(), 'auto_backup_sebelum_reset.zip')
        with open(safety_path, 'wb') as sf:
            sf.write(safety_buf.read())
        os.remove(DB_PATH)
    init_db()
    return get_backup_info()

SUMATIF_LABELS = {
    'sts_ganjil': ('Sumatif Tengah Semester Ganjil', '1 (Satu)'),
    'sas_ganjil': ('Sumatif Akhir Semester Ganjil', '1 (Satu)'),
    'sts_genap': ('Sumatif Tengah Semester Genap', '2 (Dua)'),
    'sas_genap': ('Sumatif Akhir Semester Genap', '2 (Dua)'),
    'sat': ('Sumatif Akhir Tahun', '2 (Dua)'),
}

def compute_rapor_siswa(siswa_id, jenis_sumatif='sas_genap'):
    if jenis_sumatif not in SUMATIF_LABELS:
        jenis_sumatif = 'sas_genap'

    conn = get_db()
    sekolah = dict(conn.execute("SELECT * FROM sekolah WHERE id=1").fetchone())
    siswa_row = conn.execute("SELECT * FROM siswa WHERE id=?", (siswa_id,)).fetchone()
    if not siswa_row:
        conn.close()
        return None
    siswa = dict(siswa_row)

    kepsek_row = conn.execute("SELECT * FROM guru WHERE LOWER(jabatan) LIKE '%kepala sekolah%' LIMIT 1").fetchone()
    kepsek = dict(kepsek_row) if kepsek_row else {'nama': '-', 'nip': '-', 'nuptk': '-'}

    wali_row = conn.execute(
        "SELECT * FROM guru WHERE LOWER(jabatan) LIKE '%wali kelas%' AND UPPER(TRIM(wali_kelas)) = UPPER(TRIM(?)) LIMIT 1",
        (siswa['kelas'],)
    ).fetchone()
    if not wali_row:
        wali_row = conn.execute("SELECT * FROM guru WHERE LOWER(jabatan) LIKE '%wali kelas%' LIMIT 1").fetchone()
    wali = dict(wali_row) if wali_row else {'nama': '-', 'nip': '-', 'nuptk': '-'}

    mapels = conn.execute("""
        SELECT m.*, g.nama as nama_guru
        FROM mapel_pengampu m
        LEFT JOIN guru g ON m.guru_id = g.id
        WHERE UPPER(TRIM(m.kelas)) = UPPER(TRIM(?))
        ORDER BY m.id ASC
    """, (siswa['kelas'],)).fetchall()

    daftar_nilai = []
    for m in mapels:
        m_dict = dict(m)
        nh_row = conn.execute(
            "SELECT AVG(nilai) as avg_nh, COUNT(nilai) as cnt_nh FROM nilai_harian WHERE siswa_id=? AND mapel_id=?",
            (siswa_id, m['id'])
        ).fetchone()
        avg_nh = round(nh_row['avg_nh'], 2) if nh_row and nh_row['avg_nh'] is not None else None

        ns_row = conn.execute(
            f"SELECT {jenis_sumatif} as val FROM nilai_sumatif WHERE siswa_id=? AND mapel_id=?",
            (siswa_id, m['id'])
        ).fetchone()
        val_sumatif = ns_row['val'] if ns_row and ns_row['val'] is not None else None

        if avg_nh is not None and val_sumatif is not None:
            nilai_akhir = round((avg_nh + val_sumatif) / 2.0)
        elif avg_nh is not None:
            nilai_akhir = round(avg_nh)
        elif val_sumatif is not None:
            nilai_akhir = round(val_sumatif)
        else:
            nilai_akhir = 0

        cps = conn.execute("SELECT * FROM cp_atp WHERE mapel_id=? ORDER BY id ASC", (m['id'],)).fetchall()
        if cps:
            kktp_avg = sum(c['kktp'] for c in cps) / len(cps)
            ringkasan_cp = "; ".join([c['cp'].strip().rstrip('.') for c in cps[:2]])
            if nilai_akhir >= max(90, kktp_avg + 10):
                deskripsi = f"Peserta didik menunjukkan penguasaan sangat baik dalam {ringkasan_cp}."
            elif nilai_akhir >= kktp_avg:
                deskripsi = f"Peserta didik menunjukkan penguasaan baik dalam {ringkasan_cp}."
            elif nilai_akhir > 0:
                deskripsi = f"Peserta didik cukup memahami namun perlu pendampingan lebih lanjut dalam {ringkasan_cp}."
            else:
                deskripsi = "-"
        else:
            deskripsi = "Capaian kompetensi belum diinput." if nilai_akhir > 0 else "-"

        daftar_nilai.append({
            'mapel_id': m['id'],
            'nama_mapel': m['nama_mapel'],
            'nama_guru': m_dict.get('nama_guru') or '-',
            'rata_harian': avg_nh if avg_nh is not None else '-',
            'nilai_sumatif': val_sumatif if val_sumatif is not None else '-',
            'nilai_akhir': nilai_akhir,
            'capaian': deskripsi
        })

    koku_rows = conn.execute("""
        SELECT nk.*, k.bidang_mapel, k.kegiatan
        FROM nilai_kokurikuler nk
        JOIN kokurikuler k ON nk.kokurikuler_id = k.id
        WHERE nk.siswa_id=?
    """, (siswa_id,)).fetchall()
    kokurikuler_list = [dict(r) for r in koku_rows]

    ekskul_rows = conn.execute("""
        SELECT ne.*, e.nama_ekskul
        FROM nilai_ekskul ne
        JOIN ekstrakurikuler e ON ne.ekskul_id = e.id
        WHERE ne.siswa_id=?
    """, (siswa_id,)).fetchall()
    ekskul_list = [dict(r) for r in ekskul_rows]

    abs_row = conn.execute("SELECT * FROM absensi WHERE siswa_id=?", (siswa_id,)).fetchone()
    absensi = dict(abs_row) if abs_row else {'hadir': 0, 'ijin': 0, 'sakit': 0, 'alpha': 0, 'keputusan': 'Naik ke kelas berikutnya'}

    conn.close()
    label_sumatif, semester_str = SUMATIF_LABELS[jenis_sumatif]

    return {
        'sekolah': sekolah,
        'siswa': siswa,
        'kepsek': kepsek,
        'wali': wali,
        'jenis_sumatif': jenis_sumatif,
        'label_sumatif': label_sumatif,
        'semester': semester_str,
        'nilai_mapel': daftar_nilai,
        'kokurikuler': kokurikuler_list,
        'ekstrakurikuler': ekskul_list,
        'absensi': absensi
    }

def compute_dkn_kelas(kelas, jenis_sumatif='sas_genap'):
    conn = get_db()
    sekolah = dict(conn.execute("SELECT * FROM sekolah WHERE id=1").fetchone())
    siswa_list = conn.execute(
        "SELECT * FROM siswa WHERE UPPER(TRIM(kelas)) = UPPER(TRIM(?)) ORDER BY nama ASC",
        (kelas,)
    ).fetchall()
    mapel_list = conn.execute(
        "SELECT * FROM mapel_pengampu WHERE UPPER(TRIM(kelas)) = UPPER(TRIM(?)) ORDER BY id ASC",
        (kelas,)
    ).fetchall()
    conn.close()

    rows = []
    for s in siswa_list:
        rapor = compute_rapor_siswa(s['id'], jenis_sumatif)
        nilai_by_mapel = {n['mapel_id']: n['nilai_akhir'] for n in rapor['nilai_mapel']}
        vals = [nilai_by_mapel.get(m['id'], 0) for m in mapel_list]
        total = sum(vals)
        rata = round(total / len(vals), 2) if vals else 0
        rows.append({
            'siswa': dict(s),
            'nilai': nilai_by_mapel,
            'total': total,
            'rata': rata,
            'absensi': rapor['absensi']
        })

    sorted_totals = sorted([r['total'] for r in rows], reverse=True)
    for r in rows:
        r['peringkat'] = sorted_totals.index(r['total']) + 1 if rows else 0

    label_sumatif, semester_str = SUMATIF_LABELS.get(jenis_sumatif, ('Sumatif Akhir Semester Genap', '2 (Dua)'))
    return {
        'sekolah': sekolah,
        'kelas': kelas,
        'jenis_sumatif': jenis_sumatif,
        'label_sumatif': label_sumatif,
        'semester': semester_str,
        'mapels': [dict(m) for m in mapel_list],
        'rows': rows
    }
