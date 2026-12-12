import os
import sys
import socket
import threading
import subprocess
import webbrowser
from flask import Flask, render_template, request, jsonify, send_file, send_from_directory
from werkzeug.utils import secure_filename

from database import (
    init_db, get_db, UPLOAD_DIR, get_app_data_dir,
    compute_rapor_siswa, compute_dkn_kelas, SUMATIF_LABELS,
    get_backup_info, create_backup_zip, restore_backup_zip, reset_all_data
)
from importers import generate_template_bytes, import_excel_data, TEMPLATES
from exporters import (
    export_rapor_pdf, export_rapor_docx, export_rapor_excel,
    export_dkn_pdf, export_dkn_docx, export_dkn_excel
)

def resource_path(relative_path):
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), relative_path)

app = Flask(
    __name__,
    template_folder=resource_path('templates'),
    static_folder=resource_path('static')
)
app.config['MAX_CONTENT_LENGTH'] = 64 * 1024 * 1024  # 64 MB untuk backup ZIP

init_db()

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/uploads/<path:filename>')
def uploaded_file(filename):
    return send_from_directory(UPLOAD_DIR, filename)

# =========================================================
# DASHBOARD PROGRES & HAL YANG BELUM LENGKAP
# =========================================================
@app.route('/api/dashboard', methods=['GET'])
def api_dashboard():
    conn = get_db()
    sek = dict(conn.execute("SELECT * FROM sekolah WHERE id=1").fetchone())
    jml_guru = conn.execute("SELECT COUNT(*) FROM guru").fetchone()[0]
    jml_siswa = conn.execute("SELECT COUNT(*) FROM siswa").fetchone()[0]
    jml_mapel = conn.execute("SELECT COUNT(*) FROM mapel_pengampu").fetchone()[0]
    jml_ekskul = conn.execute("SELECT COUNT(*) FROM ekstrakurikuler").fetchone()[0]
    jml_koku = conn.execute("SELECT COUNT(*) FROM kokurikuler").fetchone()[0]
    jml_cp = conn.execute("SELECT COUNT(*) FROM cp_atp").fetchone()[0]
    jml_nh = conn.execute("SELECT COUNT(*) FROM nilai_harian").fetchone()[0]
    jml_ns = conn.execute("SELECT COUNT(*) FROM nilai_sumatif").fetchone()[0]
    jml_abs = conn.execute("SELECT COUNT(*) FROM absensi").fetchone()[0]

    kelas_rows = conn.execute("SELECT DISTINCT kelas FROM siswa ORDER BY kelas").fetchall()
    kelas_list = [r['kelas'] for r in kelas_rows]

    belum_lengkap = []

    missing_sek = []
    for fld, lbl in [('nama_sekolah','Nama Sekolah'), ('npsn','NPSN'), ('nss','NSS'), ('alamat','Alamat'), ('logo_path','Logo Sekolah')]:
        if not str(sek.get(fld) or '').strip():
            missing_sek.append(lbl)
    if missing_sek:
        belum_lengkap.append({'kategori': 'Data Sekolah', 'pesan': f"Belum dilengkapi: {', '.join(missing_sek)}", 'menu': 'sekolah'})

    kepsek = conn.execute("SELECT id FROM guru WHERE LOWER(jabatan) LIKE '%kepala sekolah%' LIMIT 1").fetchone()
    if not kepsek:
        belum_lengkap.append({'kategori': 'Data Guru', 'pesan': 'Belum ada guru dengan jabatan "Kepala Sekolah" (wajib untuk tanda tangan rapor).', 'menu': 'guru'})

    for k in kelas_list:
        wali = conn.execute("SELECT id FROM guru WHERE LOWER(jabatan) LIKE '%wali kelas%' AND UPPER(TRIM(wali_kelas))=UPPER(TRIM(?))", (k,)).fetchone()
        if not wali:
            belum_lengkap.append({'kategori': 'Data Guru (Wali Kelas)', 'pesan': f'Kelas {k} belum memiliki Wali Kelas.', 'menu': 'guru'})

    mapel_no_guru = conn.execute("SELECT nama_mapel, kelas FROM mapel_pengampu WHERE guru_id IS NULL").fetchall()
    for m in mapel_no_guru:
        belum_lengkap.append({'kategori': 'Pengampu Mapel', 'pesan': f"Mapel {m['nama_mapel']} (Kelas {m['kelas']}) belum memiliki Guru Pengampu.", 'menu': 'mapel'})

    mapel_no_cp = conn.execute("""
        SELECT m.nama_mapel, m.kelas FROM mapel_pengampu m
        LEFT JOIN cp_atp c ON m.id = c.mapel_id
        WHERE c.id IS NULL
    """).fetchall()
    for m in mapel_no_cp:
        belum_lengkap.append({'kategori': 'CP & ATP / KKTP', 'pesan': f"Mapel {m['nama_mapel']} (Kelas {m['kelas']}) belum memiliki CP/ATP & KKTP.", 'menu': 'cp_atp'})

    if jml_siswa > 0 and jml_mapel > 0:
        siswa_no_nh = conn.execute("SELECT COUNT(*) FROM siswa s WHERE NOT EXISTS (SELECT 1 FROM nilai_harian nh WHERE nh.siswa_id=s.id)").fetchone()[0]
        if siswa_no_nh > 0:
            belum_lengkap.append({'kategori': 'Nilai Harian', 'pesan': f"{siswa_no_nh} siswa belum memiliki input Nilai Harian sama sekali.", 'menu': 'nilai_harian'})

        siswa_no_ns = conn.execute("SELECT COUNT(*) FROM siswa s WHERE NOT EXISTS (SELECT 1 FROM nilai_sumatif ns WHERE ns.siswa_id=s.id)").fetchone()[0]
        if siswa_no_ns > 0:
            belum_lengkap.append({'kategori': 'Nilai Sumatif', 'pesan': f"{siswa_no_ns} siswa belum memiliki input Nilai Sumatif.", 'menu': 'nilai_sumatif'})

        siswa_no_abs = conn.execute("SELECT COUNT(*) FROM siswa s WHERE NOT EXISTS (SELECT 1 FROM absensi a WHERE a.siswa_id=s.id)").fetchone()[0]
        if siswa_no_abs > 0:
            belum_lengkap.append({'kategori': 'Absensi', 'pesan': f"{siswa_no_abs} siswa belum diisi data Absensinya.", 'menu': 'absensi'})

    if jml_siswa == 0:
        belum_lengkap.append({'kategori': 'Data Siswa', 'pesan': 'Belum ada data siswa yang diinput.', 'menu': 'siswa'})
    if jml_mapel == 0:
        belum_lengkap.append({'kategori': 'Pengampu Mapel', 'pesan': 'Belum ada data mata pelajaran yang diinput.', 'menu': 'mapel'})

    checks = [
        len(missing_sek) == 0,
        jml_guru > 0 and kepsek is not None,
        jml_siswa > 0,
        jml_mapel > 0 and len(mapel_no_guru) == 0,
        jml_ekskul > 0,
        jml_koku > 0,
        jml_cp > 0 and len(mapel_no_cp) == 0,
        jml_nh > 0,
        jml_ns > 0,
        jml_siswa > 0 and jml_abs >= jml_siswa
    ]
    progres_persen = round((sum(1 for x in checks if x) / len(checks)) * 100)

    conn.close()
    return jsonify({
        'stats': {
            'guru': jml_guru, 'siswa': jml_siswa, 'mapel': jml_mapel,
            'ekskul': jml_ekskul, 'kokurikuler': jml_koku, 'cp_atp': jml_cp,
            'nilai_harian': jml_nh, 'nilai_sumatif': jml_ns, 'absensi': jml_abs,
            'kelas': kelas_list
        },
        'progres_persen': progres_persen,
        'belum_lengkap': belum_lengkap
    })

# =========================================================
# 1. DATA SEKOLAH
# =========================================================
@app.route('/api/sekolah', methods=['GET', 'POST'])
def api_sekolah():
    conn = get_db()
    if request.method == 'GET':
        row = dict(conn.execute("SELECT * FROM sekolah WHERE id=1").fetchone())
        conn.close()
        return jsonify(row)
    data = request.form.to_dict()
    logo_path = None
    if 'logo' in request.files and request.files['logo'].filename:
        f = request.files['logo']
        fname = secure_filename('logo_sekolah_' + f.filename)
        f.save(os.path.join(UPLOAD_DIR, fname))
        logo_path = fname

    if logo_path:
        conn.execute("""
            UPDATE sekolah SET logo_path=?, nama_sekolah=?, npsn=?, nss=?, akreditasi=?, alamat=?, website=?, no_telp=?, tahun_pelajaran=?, kota=?, tanggal_rapor=?
            WHERE id=1
        """, (logo_path, data.get('nama_sekolah',''), data.get('npsn',''), data.get('nss',''), data.get('akreditasi',''),
              data.get('alamat',''), data.get('website',''), data.get('no_telp',''), data.get('tahun_pelajaran',''),
              data.get('kota',''), data.get('tanggal_rapor','')))
    else:
        conn.execute("""
            UPDATE sekolah SET nama_sekolah=?, npsn=?, nss=?, akreditasi=?, alamat=?, website=?, no_telp=?, tahun_pelajaran=?, kota=?, tanggal_rapor=?
            WHERE id=1
        """, (data.get('nama_sekolah',''), data.get('npsn',''), data.get('nss',''), data.get('akreditasi',''),
              data.get('alamat',''), data.get('website',''), data.get('no_telp',''), data.get('tahun_pelajaran',''),
              data.get('kota',''), data.get('tanggal_rapor','')))
    conn.commit()
    conn.close()
    return jsonify({'status': 'ok', 'message': 'Data sekolah berhasil disimpan!'})

# =========================================================
# 2. DATA GURU
# =========================================================
@app.route('/api/guru', methods=['GET', 'POST'])
def api_guru():
    conn = get_db()
    if request.method == 'GET':
        rows = [dict(r) for r in conn.execute("SELECT * FROM guru ORDER BY id DESC").fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    if d.get('id'):
        conn.execute("UPDATE guru SET nama=?, jabatan=?, wali_kelas=?, nip=?, nuptk=? WHERE id=?",
                     (d['nama'], d['jabatan'], d.get('wali_kelas',''), d.get('nip','-'), d.get('nuptk','-'), d['id']))
    else:
        conn.execute("INSERT INTO guru (nama, jabatan, wali_kelas, nip, nuptk) VALUES (?, ?, ?, ?, ?)",
                     (d['nama'], d['jabatan'], d.get('wali_kelas',''), d.get('nip','-'), d.get('nuptk','-')))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/guru/<int:gid>', methods=['DELETE'])
def del_guru(gid):
    conn = get_db(); conn.execute("DELETE FROM guru WHERE id=?", (gid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 3. DATA SISWA
# =========================================================
@app.route('/api/siswa', methods=['GET', 'POST'])
def api_siswa():
    conn = get_db()
    if request.method == 'GET':
        kelas = request.args.get('kelas', '').strip()
        if kelas:
            rows = [dict(r) for r in conn.execute("SELECT * FROM siswa WHERE UPPER(TRIM(kelas))=UPPER(?) ORDER BY nama ASC", (kelas,)).fetchall()]
        else:
            rows = [dict(r) for r in conn.execute("SELECT * FROM siswa ORDER BY kelas ASC, nama ASC").fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    if d.get('id'):
        conn.execute("UPDATE siswa SET nama=?, nis=?, nisn=?, kelas=?, fase=? WHERE id=?",
                     (d['nama'], d.get('nis',''), d.get('nisn',''), d['kelas'], d.get('fase','D'), d['id']))
    else:
        conn.execute("INSERT INTO siswa (nama, nis, nisn, kelas, fase) VALUES (?, ?, ?, ?, ?)",
                     (d['nama'], d.get('nis',''), d.get('nisn',''), d['kelas'], d.get('fase','D')))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/siswa/<int:sid>', methods=['DELETE'])
def del_siswa(sid):
    conn = get_db(); conn.execute("DELETE FROM siswa WHERE id=?", (sid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 4. PENGAMPU MATA PELAJARAN
# =========================================================
@app.route('/api/mapel', methods=['GET', 'POST'])
def api_mapel():
    conn = get_db()
    if request.method == 'GET':
        rows = [dict(r) for r in conn.execute("""
            SELECT m.*, COALESCE(g.nama, '-') as nama_guru
            FROM mapel_pengampu m
            LEFT JOIN guru g ON m.guru_id = g.id
            ORDER BY m.kelas ASC, m.id ASC
        """).fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    gid = d.get('guru_id') or None
    if d.get('id'):
        conn.execute("UPDATE mapel_pengampu SET nama_mapel=?, kelas=?, guru_id=?, jam_per_minggu=? WHERE id=?",
                     (d['nama_mapel'], d['kelas'], gid, int(d.get('jam_per_minggu') or 2), d['id']))
    else:
        conn.execute("INSERT INTO mapel_pengampu (nama_mapel, kelas, guru_id, jam_per_minggu) VALUES (?, ?, ?, ?)",
                     (d['nama_mapel'], d['kelas'], gid, int(d.get('jam_per_minggu') or 2)))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/mapel/<int:mid>', methods=['DELETE'])
def del_mapel(mid):
    conn = get_db(); conn.execute("DELETE FROM mapel_pengampu WHERE id=?", (mid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 5. KEGIATAN EKSTRAKURIKULER
# =========================================================
@app.route('/api/ekskul', methods=['GET', 'POST'])
def api_ekskul():
    conn = get_db()
    if request.method == 'GET':
        rows = [dict(r) for r in conn.execute("SELECT * FROM ekstrakurikuler ORDER BY id DESC").fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    if d.get('id'):
        conn.execute("UPDATE ekstrakurikuler SET nama_ekskul=?, pembina=?, kegiatan=? WHERE id=?",
                     (d['nama_ekskul'], d.get('pembina',''), d.get('kegiatan',''), d['id']))
    else:
        conn.execute("INSERT INTO ekstrakurikuler (nama_ekskul, pembina, kegiatan) VALUES (?, ?, ?)",
                     (d['nama_ekskul'], d.get('pembina',''), d.get('kegiatan','')))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/ekskul/<int:eid>', methods=['DELETE'])
def del_ekskul(eid):
    conn = get_db(); conn.execute("DELETE FROM ekstrakurikuler WHERE id=?", (eid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 6. KEGIATAN KOKURIKULER
# =========================================================
@app.route('/api/kokurikuler', methods=['GET', 'POST'])
def api_kokurikuler():
    conn = get_db()
    if request.method == 'GET':
        rows = [dict(r) for r in conn.execute("SELECT * FROM kokurikuler ORDER BY id DESC").fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    conn.execute("INSERT INTO kokurikuler (mapel_id, bidang_mapel, guru_pengampu, kegiatan, dimensi) VALUES (?, ?, ?, ?, ?)",
                 (d.get('mapel_id') or None, d['bidang_mapel'], d.get('guru_pengampu',''), d.get('kegiatan',''), d['dimensi']))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/kokurikuler/<int:kid>', methods=['DELETE'])
def del_kokurikuler(kid):
    conn = get_db(); conn.execute("DELETE FROM kokurikuler WHERE id=?", (kid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 7 & 8. CP, ATP, DAN KKTP
# =========================================================
@app.route('/api/cp_atp', methods=['GET', 'POST'])
def api_cp_atp():
    conn = get_db()
    if request.method == 'GET':
        mapel_id = request.args.get('mapel_id')
        q = """
            SELECT c.*, m.nama_mapel, m.kelas, COALESCE(g.nama, '-') as nama_guru
            FROM cp_atp c
            JOIN mapel_pengampu m ON c.mapel_id = m.id
            LEFT JOIN guru g ON m.guru_id = g.id
        """
        if mapel_id:
            rows = [dict(r) for r in conn.execute(q + " WHERE c.mapel_id=? ORDER BY c.id ASC", (mapel_id,)).fetchall()]
        else:
            rows = [dict(r) for r in conn.execute(q + " ORDER BY m.kelas ASC, m.nama_mapel ASC, c.id ASC").fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    if d.get('id'):
        conn.execute("UPDATE cp_atp SET bab=?, cp=?, atp=?, kktp=? WHERE id=?",
                     (d['bab'], d['cp'], d['atp'], float(d.get('kktp') or 75), d['id']))
    else:
        conn.execute("INSERT INTO cp_atp (mapel_id, bab, cp, atp, kktp) VALUES (?, ?, ?, ?, ?)",
                     (int(d['mapel_id']), d['bab'], d['cp'], d['atp'], float(d.get('kktp') or 75)))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/cp_atp/<int:cid>/kktp', methods=['PUT'])
def update_kktp(cid):
    d = request.json
    conn = get_db()
    conn.execute("UPDATE cp_atp SET kktp=? WHERE id=?", (float(d['kktp']), cid))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/cp_atp/<int:cid>', methods=['DELETE'])
def del_cp_atp(cid):
    conn = get_db(); conn.execute("DELETE FROM cp_atp WHERE id=?", (cid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 9. NILAI HARIAN
# =========================================================
@app.route('/api/nilai_harian', methods=['GET', 'POST'])
def api_nilai_harian():
    conn = get_db()
    if request.method == 'GET':
        mapel_id = request.args.get('mapel_id')
        q = """
            SELECT nh.*, s.nama as nama_siswa, s.nis, s.kelas, m.nama_mapel, c.bab, c.cp, COALESCE(g.nama, '-') as nama_guru
            FROM nilai_harian nh
            JOIN siswa s ON nh.siswa_id = s.id
            JOIN mapel_pengampu m ON nh.mapel_id = m.id
            JOIN cp_atp c ON nh.cp_id = c.id
            LEFT JOIN guru g ON m.guru_id = g.id
        """
        if mapel_id:
            rows = [dict(r) for r in conn.execute(q + " WHERE nh.mapel_id=? ORDER BY s.nama ASC, nh.id ASC", (mapel_id,)).fetchall()]
            avg_rows = [dict(r) for r in conn.execute("""
                SELECT nh.siswa_id, s.nama as nama_siswa, ROUND(AVG(nh.nilai), 2) as rata_rata, COUNT(nh.id) as jumlah_nilai
                FROM nilai_harian nh JOIN siswa s ON nh.siswa_id=s.id
                WHERE nh.mapel_id=? GROUP BY nh.siswa_id ORDER BY s.nama ASC
            """, (mapel_id,)).fetchall()]
        else:
            rows = [dict(r) for r in conn.execute(q + " ORDER BY nh.id DESC LIMIT 200").fetchall()]
            avg_rows = [dict(r) for r in conn.execute("""
                SELECT nh.siswa_id, s.nama as nama_siswa, m.nama_mapel, ROUND(AVG(nh.nilai), 2) as rata_rata, COUNT(nh.id) as jumlah_nilai
                FROM nilai_harian nh JOIN siswa s ON nh.siswa_id=s.id JOIN mapel_pengampu m ON nh.mapel_id=m.id
                GROUP BY nh.siswa_id, nh.mapel_id ORDER BY s.nama ASC
            """).fetchall()]
        conn.close()
        return jsonify({'items': rows, 'averages': avg_rows})

    d = request.json
    conn.execute("INSERT INTO nilai_harian (siswa_id, mapel_id, cp_id, keterangan, nilai) VALUES (?, ?, ?, ?, ?)",
                 (int(d['siswa_id']), int(d['mapel_id']), int(d['cp_id']), d.get('keterangan','NH 1'), float(d['nilai'])))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/nilai_harian/<int:nid>', methods=['DELETE'])
def del_nh(nid):
    conn = get_db(); conn.execute("DELETE FROM nilai_harian WHERE id=?", (nid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 10. NILAI EKSTRAKURIKULER
# =========================================================
@app.route('/api/nilai_ekskul', methods=['GET', 'POST'])
def api_nilai_ekskul():
    conn = get_db()
    if request.method == 'GET':
        rows = [dict(r) for r in conn.execute("""
            SELECT ne.*, s.nama as nama_siswa, s.kelas, e.nama_ekskul
            FROM nilai_ekskul ne
            JOIN siswa s ON ne.siswa_id = s.id
            JOIN ekstrakurikuler e ON ne.ekskul_id = e.id
            ORDER BY ne.id DESC
        """).fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    conn.execute("INSERT INTO nilai_ekskul (siswa_id, ekskul_id, nilai, deskripsi) VALUES (?, ?, ?, ?)",
                 (int(d['siswa_id']), int(d['ekskul_id']), d['nilai'], d.get('deskripsi','')))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/nilai_ekskul/<int:nid>', methods=['DELETE'])
def del_nek(nid):
    conn = get_db(); conn.execute("DELETE FROM nilai_ekskul WHERE id=?", (nid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 11. NILAI KOKURIKULER
# =========================================================
@app.route('/api/nilai_kokurikuler', methods=['GET', 'POST'])
def api_nilai_koku():
    conn = get_db()
    if request.method == 'GET':
        rows = [dict(r) for r in conn.execute("""
            SELECT nk.*, s.nama as nama_siswa, s.kelas, k.bidang_mapel, k.guru_pengampu
            FROM nilai_kokurikuler nk
            JOIN siswa s ON nk.siswa_id = s.id
            JOIN kokurikuler k ON nk.kokurikuler_id = k.id
            ORDER BY nk.id DESC
        """).fetchall()]
        conn.close()
        return jsonify(rows)
    d = request.json
    conn.execute("INSERT INTO nilai_kokurikuler (siswa_id, kokurikuler_id, dimensi, nilai, deskripsi) VALUES (?, ?, ?, ?, ?)",
                 (int(d['siswa_id']), int(d['kokurikuler_id']), d['dimensi'], d['nilai'], d.get('deskripsi','')))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

@app.route('/api/nilai_kokurikuler/<int:nid>', methods=['DELETE'])
def del_nkoku(nid):
    conn = get_db(); conn.execute("DELETE FROM nilai_kokurikuler WHERE id=?", (nid,)); conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 12. NILAI SUMATIF
# =========================================================
@app.route('/api/nilai_sumatif', methods=['GET', 'POST'])
def api_nilai_sumatif():
    conn = get_db()
    if request.method == 'GET':
        mapel_id = request.args.get('mapel_id')
        if mapel_id:
            m = conn.execute("SELECT * FROM mapel_pengampu WHERE id=?", (mapel_id,)).fetchone()
            if not m:
                conn.close(); return jsonify([])
            rows = [dict(r) for r in conn.execute("""
                SELECT s.id as siswa_id, s.nama as nama_siswa, s.nis, s.kelas,
                       ns.sts_ganjil, ns.sas_ganjil, ns.sts_genap, ns.sas_genap, ns.sat,
                       (SELECT ROUND(AVG(nh.nilai), 2) FROM nilai_harian nh WHERE nh.siswa_id=s.id AND nh.mapel_id=?) as rata_harian
                FROM siswa s
                LEFT JOIN nilai_sumatif ns ON ns.siswa_id = s.id AND ns.mapel_id = ?
                WHERE UPPER(TRIM(s.kelas)) = UPPER(TRIM(?))
                ORDER BY s.nama ASC
            """, (mapel_id, mapel_id, m['kelas'])).fetchall()]
            conn.close()
            return jsonify(rows)
        rows = [dict(r) for r in conn.execute("""
            SELECT ns.*, s.nama as nama_siswa, s.kelas, m.nama_mapel
            FROM nilai_sumatif ns
            JOIN siswa s ON ns.siswa_id=s.id
            JOIN mapel_pengampu m ON ns.mapel_id=m.id
            ORDER BY s.kelas, s.nama
        """).fetchall()]
        conn.close()
        return jsonify(rows)

    items = request.json if isinstance(request.json, list) else [request.json]
    for d in items:
        def _f(v):
            if v is None or str(v).strip() == '': return None
            return float(v)
        conn.execute("""
            INSERT INTO nilai_sumatif (siswa_id, mapel_id, sts_ganjil, sas_ganjil, sts_genap, sas_genap, sat)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(siswa_id, mapel_id) DO UPDATE SET
                sts_ganjil=excluded.sts_ganjil,
                sas_ganjil=excluded.sas_ganjil,
                sts_genap=excluded.sts_genap,
                sas_genap=excluded.sas_genap,
                sat=excluded.sat
        """, (int(d['siswa_id']), int(d['mapel_id']), _f(d.get('sts_ganjil')), _f(d.get('sas_ganjil')),
              _f(d.get('sts_genap')), _f(d.get('sas_genap')), _f(d.get('sat'))))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# 13. ABSENSI
# =========================================================
@app.route('/api/absensi', methods=['GET', 'POST'])
def api_absensi():
    conn = get_db()
    if request.method == 'GET':
        kelas = request.args.get('kelas', '').strip()
        q = """
            SELECT s.id as siswa_id, s.nama as nama_siswa, s.nis, s.kelas,
                   COALESCE(a.hadir, 0) as hadir, COALESCE(a.ijin, 0) as ijin,
                   COALESCE(a.sakit, 0) as sakit, COALESCE(a.alpha, 0) as alpha,
                   COALESCE(a.keputusan, 'Naik ke kelas berikutnya') as keputusan
            FROM siswa s
            LEFT JOIN absensi a ON a.siswa_id = s.id
        """
        if kelas:
            rows = [dict(r) for r in conn.execute(q + " WHERE UPPER(TRIM(s.kelas))=UPPER(?) ORDER BY s.nama ASC", (kelas,)).fetchall()]
        else:
            rows = [dict(r) for r in conn.execute(q + " ORDER BY s.kelas ASC, s.nama ASC").fetchall()]
        conn.close()
        return jsonify(rows)

    items = request.json if isinstance(request.json, list) else [request.json]
    for d in items:
        conn.execute("""
            INSERT INTO absensi (siswa_id, hadir, ijin, sakit, alpha, keputusan)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(siswa_id) DO UPDATE SET
                hadir=excluded.hadir, ijin=excluded.ijin, sakit=excluded.sakit,
                alpha=excluded.alpha, keputusan=excluded.keputusan
        """, (int(d['siswa_id']), int(d.get('hadir') or 0), int(d.get('ijin') or 0),
              int(d.get('sakit') or 0), int(d.get('alpha') or 0), d.get('keputusan', 'Naik ke kelas berikutnya')))
    conn.commit(); conn.close()
    return jsonify({'status': 'ok'})

# =========================================================
# BACKUP & PULIHKAN (RESTORE)
# =========================================================
@app.route('/api/backup/info', methods=['GET'])
def api_backup_info():
    return jsonify(get_backup_info())

@app.route('/api/backup/download', methods=['GET'])
def api_backup_download():
    buf, fname = create_backup_zip()
    return send_file(buf, as_attachment=True, download_name=fname, mimetype='application/zip')

@app.route('/api/backup/restore', methods=['POST'])
def api_backup_restore():
    if 'file' not in request.files or not request.files['file'].filename:
        return jsonify({'error': 'Pilih file backup (.zip) terlebih dahulu!'}), 400
    try:
        info = restore_backup_zip(request.files['file'].stream)
        return jsonify({
            'status': 'ok',
            'message': 'Data berhasil dipulihkan dari file backup! (Cadangan pengaman data sebelumnya tersimpan otomatis)',
            'info': info
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 400

@app.route('/api/backup/reset', methods=['POST'])
def api_backup_reset():
    try:
        info = reset_all_data()
        return jsonify({
            'status': 'ok',
            'message': 'Seluruh data berhasil direset ke kondisi awal (cadangan otomatis telah dibuat).',
            'info': info
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

# =========================================================
# TEMPLATE & IMPOR EXCEL
# =========================================================
@app.route('/api/template/<key>', methods=['GET'])
def download_template(key):
    buf, fname = generate_template_bytes(key)
    if not buf:
        return jsonify({'error': 'Template tidak ditemukan'}), 404
    return send_file(buf, as_attachment=True, download_name=fname,
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/api/import/<key>', methods=['POST'])
def upload_import(key):
    if 'file' not in request.files:
        return jsonify({'error': 'File Excel belum dipilih'}), 400
    f = request.files['file']
    try:
        count = import_excel_data(key, f.stream)
        return jsonify({'status': 'ok', 'imported': count, 'message': f'Berhasil mengimpor {count} baris data!'})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

# =========================================================
# EXPORT RAPOR (PDF / EXCEL / WORD) & DKN (A4 / F4)
# =========================================================
@app.route('/api/export/rapor', methods=['GET'])
def api_export_rapor():
    mode = request.args.get('mode', 'siswa')
    fmt = request.args.get('format', 'pdf').lower()
    paper = request.args.get('paper', 'A4').upper()
    sumatif = request.args.get('sumatif', 'sas_genap')

    rapor_list = []
    if mode == 'siswa':
        sid = int(request.args.get('siswa_id'))
        r = compute_rapor_siswa(sid, sumatif)
        if not r: return jsonify({'error': 'Siswa tidak ditemukan'}), 404
        rapor_list.append(r)
        base_name = f"Rapor_{r['siswa']['nama'].replace(' ', '_')}_{sumatif}_{paper}"
    else:
        kelas = request.args.get('kelas', '')
        conn = get_db()
        siswas = conn.execute("SELECT id FROM siswa WHERE UPPER(TRIM(kelas))=UPPER(TRIM(?)) ORDER BY nama ASC", (kelas,)).fetchall()
        conn.close()
        for s in siswas:
            rapor_list.append(compute_rapor_siswa(s['id'], sumatif))
        if not rapor_list:
            return jsonify({'error': f'Tidak ada siswa di kelas {kelas}'}), 404
        base_name = f"Rapor_Kelas_{kelas}_{sumatif}_{paper}"

    if fmt == 'pdf':
        buf = export_rapor_pdf(rapor_list, paper=paper)
        return send_file(buf, as_attachment=True, download_name=f"{base_name}.pdf", mimetype='application/pdf')
    elif fmt == 'docx':
        buf = export_rapor_docx(rapor_list, paper=paper)
        return send_file(buf, as_attachment=True, download_name=f"{base_name}.docx",
                         mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    elif fmt == 'xlsx':
        buf = export_rapor_excel(rapor_list, paper=paper)
        return send_file(buf, as_attachment=True, download_name=f"{base_name}.xlsx",
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    return jsonify({'error': 'Format tidak didukung'}), 400

@app.route('/api/export/dkn', methods=['GET'])
def api_export_dkn():
    kelas = request.args.get('kelas', '')
    fmt = request.args.get('format', 'xlsx').lower()
    paper = request.args.get('paper', 'A4').upper()
    sumatif = request.args.get('sumatif', 'sas_genap')

    dkn = compute_dkn_kelas(kelas, sumatif)
    base_name = f"DKN_Kelas_{kelas}_{sumatif}_{paper}"

    if fmt == 'pdf':
        buf = export_dkn_pdf(dkn, paper=paper)
        return send_file(buf, as_attachment=True, download_name=f"{base_name}.pdf", mimetype='application/pdf')
    elif fmt == 'docx':
        buf = export_dkn_docx(dkn, paper=paper)
        return send_file(buf, as_attachment=True, download_name=f"{base_name}.docx",
                         mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    elif fmt == 'xlsx':
        buf = export_dkn_excel(dkn, paper=paper)
        return send_file(buf, as_attachment=True, download_name=f"{base_name}.xlsx",
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    return jsonify({'error': 'Format tidak didukung'}), 400

# =========================================================
# LAUNCHER DESKTOP WINDOWS
# =========================================================
def find_free_port(start=5075):
    for port in range(start, start + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(('127.0.0.1', port)) != 0:
                return port
    return 5075

def open_desktop_window(url):
    edge_paths = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for p in edge_paths:
        if os.path.exists(p):
            try:
                subprocess.Popen([p, f"--app={url}", "--window-size=1280,820"])
                return
            except Exception:
                pass
    webbrowser.open(url)

if __name__ == '__main__':
    port = find_free_port()
    url = f"http://127.0.0.1:{port}"
    print(f"=== RAPOR SMP AFGO berjalan di {url} ===")
    threading.Timer(1.2, open_desktop_window, args=[url]).start()
    app.run(host='127.0.0.1', port=port, debug=False, use_reloader=False)
