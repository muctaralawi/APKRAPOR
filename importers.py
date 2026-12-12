import io
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from database import get_db

TEMPLATES = {
    'guru': {
        'filename': 'Template_Impor_Guru.xlsx',
        'headers': ['Nama Guru', 'Jabatan (pisahkan koma jika >1)', 'Wali Kelas (isi nama kelas jika Wali Kelas)', 'NIP', 'NUPTK'],
        'sample': [
            ['Diah Puspita Sari, S.Pd.Gr.', 'Kepala Sekolah, Guru Mapel', '', '-', '1234567890123456'],
            ['Anisa Rosalina, S.Psi', 'Wali Kelas, Guru BK', 'VII', '-', '2345678901234567'],
            ['Ahmad Fauzi, S.Pd', 'Guru Mapel, Pembina Ekskul', '', '198501012010011001', '3456789012345678'],
        ]
    },
    'siswa': {
        'filename': 'Template_Impor_Siswa.xlsx',
        'headers': ['Nama Siswa', 'NIS', 'NISN', 'Kelas', 'Fase'],
        'sample': [
            ['TEGAR MULIYANA AJI', '00105', '3137640148', 'VII', 'D'],
            ['SITI NUR HALIZA', '00106', '3137640149', 'VII', 'D'],
        ]
    },
    'mapel': {
        'filename': 'Template_Impor_Pengampu_Mapel.xlsx',
        'headers': ['Nama Pelajaran', 'Kelas', 'Nama Guru Pengampu', 'Jumlah Jam / Minggu'],
        'sample': [
            ['Pendidikan Agama dan Budi Pekerti', 'VII', 'Ahmad Fauzi, S.Pd', 3],
            ['Matematika', 'VII', 'Diah Puspita Sari, S.Pd.Gr.', 5],
            ['Bahasa Indonesia', 'VII', 'Anisa Rosalina, S.Psi', 6],
        ]
    },
    'kokurikuler': {
        'filename': 'Template_Impor_Kokurikuler.xlsx',
        'headers': ['Bidang Mata Pelajaran', 'Kelas', 'Guru Pengampu', 'Kegiatan Kokurikuler', 'Dimensi Kokurikuler (pisahkan | jika >1)'],
        'sample': [
            ['Ilmu Pengetahuan Alam', 'VII', 'Ahmad Fauzi, S.Pd', 'Proyek Pengelolaan Sampah Organik', 'Beriman & Bertakwa | Gotong Royong | Bernalar Kritis'],
        ]
    },
    'cp_atp': {
        'filename': 'Template_Impor_CP_ATP.xlsx',
        'headers': ['Nama Mata Pelajaran', 'Kelas', 'Bab', 'Capaian Pembelajaran (CP)', 'Alur Tujuan Pembelajaran (ATP)', 'KKTP (1-100)'],
        'sample': [
            ['Matematika', 'VII', 'Bab 1', 'Memahami materi kesebangunan dan data diagram', 'Menentukan syarat kesebangunan dan menyajikan data diagram', 75],
            ['Bahasa Indonesia', 'VII', 'Bab 1', 'Memahami Surat Pribadi dan Resmi dengan menyusun surat sesuai tujuan komunikasi', 'Mengidentifikasi struktur surat pribadi dan surat resmi', 78],
        ]
    },
    'kktp': {
        'filename': 'Template_Impor_KKTP.xlsx',
        'headers': ['Nama Mata Pelajaran', 'Kelas', 'Bab', 'KKTP (1-100)'],
        'sample': [
            ['Matematika', 'VII', 'Bab 1', 75],
            ['Bahasa Indonesia', 'VII', 'Bab 1', 78],
        ]
    },
    'nilai_harian': {
        'filename': 'Template_Impor_Nilai_Harian.xlsx',
        'headers': ['NIS', 'Nama Siswa', 'Kelas', 'Nama Mata Pelajaran', 'Bab (CP)', 'Keterangan (NH1/NH2/dst)', 'Nilai (1-100)'],
        'sample': [
            ['00105', 'TEGAR MULIYANA AJI', 'VII', 'Matematika', 'Bab 1', 'NH 1', 85],
            ['00105', 'TEGAR MULIYANA AJI', 'VII', 'Matematika', 'Bab 1', 'NH 2', 88],
        ]
    },
    'nilai_ekskul': {
        'filename': 'Template_Impor_Nilai_Ekstrakurikuler.xlsx',
        'headers': ['NIS', 'Nama Siswa', 'Nama Ekstrakurikuler', 'Nilai / Predikat', 'Deskripsi Capaian Ekstrakurikuler'],
        'sample': [
            ['00105', 'TEGAR MULIYANA AJI', 'Pramuka', 'Sangat Baik', 'Peserta didik sangat aktif dalam mengikuti kegiatan Pramuka, menunjukkan jiwa korsa, kepemimpinan, dan kedisiplinan.'],
        ]
    },
    'nilai_sumatif': {
        'filename': 'Template_Impor_Nilai_Sumatif.xlsx',
        'headers': ['NIS', 'Nama Siswa', 'Kelas', 'Nama Mata Pelajaran', 'STS Ganjil', 'SAS Ganjil', 'STS Genap', 'SAS Genap', 'SAT'],
        'sample': [
            ['00105', 'TEGAR MULIYANA AJI', 'VII', 'Matematika', 84, 85, 86, 86, 87],
        ]
    },
}

def generate_template_bytes(template_key):
    cfg = TEMPLATES.get(template_key)
    if not cfg:
        return None, None
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Template"

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(cfg['headers'])
    for col_idx in range(1, len(cfg['headers']) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_data in cfg['sample']:
        ws.append(row_data)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for col in ws.columns:
        max_len = max((len(str(c.value or '')) for c in col), default=12)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 15), 45)
    ws.row_dimensions[1].height = 28

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, cfg['filename']

def save_all_templates_to_dir(target_dir):
    os.makedirs(target_dir, exist_ok=True)
    for k in TEMPLATES:
        buf, fname = generate_template_bytes(k)
        with open(os.path.join(target_dir, fname), 'wb') as f:
            f.write(buf.read())

def _to_float(val):
    if val is None or str(val).strip() == '':
        return None
    try:
        return float(str(val).replace(',', '.').strip())
    except ValueError:
        return None

def import_excel_data(template_key, file_stream):
    wb = openpyxl.load_workbook(file_stream, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    conn = get_db()
    c = conn.cursor()
    count = 0

    try:
        if template_key == 'guru':
            for r in rows:
                if not r or not r[0]: continue
                c.execute(
                    "INSERT INTO guru (nama, jabatan, wali_kelas, nip, nuptk) VALUES (?, ?, ?, ?, ?)",
                    (str(r[0]).strip(), str(r[1] or 'Guru Mapel').strip(), str(r[2] or '').strip(), str(r[3] or '-').strip(), str(r[4] or '-').strip())
                )
                count += 1

        elif template_key == 'siswa':
            for r in rows:
                if not r or not r[0]: continue
                c.execute(
                    "INSERT INTO siswa (nama, nis, nisn, kelas, fase) VALUES (?, ?, ?, ?, ?)",
                    (str(r[0]).strip(), str(r[1] or '').strip(), str(r[2] or '').strip(), str(r[3] or 'VII').strip(), str(r[4] or 'D').strip())
                )
                count += 1

        elif template_key == 'mapel':
            for r in rows:
                if not r or not r[0]: continue
                nama_mapel = str(r[0]).strip()
                kelas = str(r[1] or 'VII').strip()
                nama_guru = str(r[2] or '').strip()
                jam = int(_to_float(r[3]) or 2)
                g_row = c.execute("SELECT id FROM guru WHERE LOWER(TRIM(nama)) = LOWER(?)", (nama_guru,)).fetchone()
                guru_id = g_row['id'] if g_row else None
                c.execute(
                    "INSERT INTO mapel_pengampu (nama_mapel, kelas, guru_id, jam_per_minggu) VALUES (?, ?, ?, ?)",
                    (nama_mapel, kelas, guru_id, jam)
                )
                count += 1

        elif template_key == 'kokurikuler':
            for r in rows:
                if not r or not r[0]: continue
                bidang = str(r[0]).strip()
                kelas = str(r[1] or '').strip()
                guru = str(r[2] or '').strip()
                keg = str(r[3] or '').strip()
                dim = str(r[4] or '').strip()
                m_row = c.execute("SELECT id FROM mapel_pengampu WHERE LOWER(TRIM(nama_mapel))=LOWER(?) AND LOWER(TRIM(kelas))=LOWER(?)", (bidang, kelas)).fetchone()
                c.execute(
                    "INSERT INTO kokurikuler (mapel_id, bidang_mapel, guru_pengampu, kegiatan, dimensi) VALUES (?, ?, ?, ?, ?)",
                    (m_row['id'] if m_row else None, bidang, guru, keg, dim)
                )
                count += 1

        elif template_key == 'cp_atp':
            for r in rows:
                if not r or not r[0]: continue
                mapel_name = str(r[0]).strip()
                kelas = str(r[1] or 'VII').strip()
                bab = str(r[2] or 'Bab 1').strip()
                cp_txt = str(r[3] or '').strip()
                atp_txt = str(r[4] or '').strip()
                kktp = _to_float(r[5]) or 75.0
                m_row = c.execute("SELECT id FROM mapel_pengampu WHERE LOWER(TRIM(nama_mapel))=LOWER(?) AND LOWER(TRIM(kelas))=LOWER(?)", (mapel_name, kelas)).fetchone()
                if not m_row:
                    c.execute("INSERT INTO mapel_pengampu (nama_mapel, kelas) VALUES (?, ?)", (mapel_name, kelas))
                    mapel_id = c.lastrowid
                else:
                    mapel_id = m_row['id']
                c.execute(
                    "INSERT INTO cp_atp (mapel_id, bab, cp, atp, kktp) VALUES (?, ?, ?, ?, ?)",
                    (mapel_id, bab, cp_txt, atp_txt, kktp)
                )
                count += 1

        elif template_key == 'kktp':
            for r in rows:
                if not r or not r[0]: continue
                mapel_name = str(r[0]).strip()
                kelas = str(r[1] or 'VII').strip()
                bab = str(r[2] or '').strip()
                kktp = _to_float(r[3])
                if kktp is None: continue
                m_row = c.execute("SELECT id FROM mapel_pengampu WHERE LOWER(TRIM(nama_mapel))=LOWER(?) AND LOWER(TRIM(kelas))=LOWER(?)", (mapel_name, kelas)).fetchone()
                if m_row:
                    c.execute("UPDATE cp_atp SET kktp=? WHERE mapel_id=? AND LOWER(TRIM(bab))=LOWER(?)", (kktp, m_row['id'], bab))
                    count += 1

        elif template_key == 'nilai_harian':
            for r in rows:
                if not r or not (r[0] or r[1]): continue
                nis = str(r[0] or '').strip()
                nama = str(r[1] or '').strip()
                kelas = str(r[2] or '').strip()
                mapel_name = str(r[3] or '').strip()
                bab = str(r[4] or 'Bab 1').strip()
                ket = str(r[5] or 'NH 1').strip()
                val = _to_float(r[6])
                if val is None: continue
                s_row = c.execute("SELECT id, kelas FROM siswa WHERE nis=? OR LOWER(TRIM(nama))=LOWER(?)", (nis, nama)).fetchone()
                if not s_row: continue
                kls = kelas or s_row['kelas']
                m_row = c.execute("SELECT id FROM mapel_pengampu WHERE LOWER(TRIM(nama_mapel))=LOWER(?) AND LOWER(TRIM(kelas))=LOWER(?)", (mapel_name, kls)).fetchone()
                if not m_row: continue
                cp_row = c.execute("SELECT id FROM cp_atp WHERE mapel_id=? AND LOWER(TRIM(bab))=LOWER(?) LIMIT 1", (m_row['id'], bab)).fetchone()
                if not cp_row:
                    c.execute("INSERT INTO cp_atp (mapel_id, bab, cp, atp, kktp) VALUES (?, ?, ?, ?, 75)", (m_row['id'], bab, f"Materi {bab}", f"Tujuan {bab}"))
                    cp_id = c.lastrowid
                else:
                    cp_id = cp_row['id']
                c.execute(
                    "INSERT INTO nilai_harian (siswa_id, mapel_id, cp_id, keterangan, nilai) VALUES (?, ?, ?, ?, ?)",
                    (s_row['id'], m_row['id'], cp_id, ket, val)
                )
                count += 1

        elif template_key == 'nilai_ekskul':
            for r in rows:
                if not r or not (r[0] or r[1]): continue
                nis = str(r[0] or '').strip()
                nama = str(r[1] or '').strip()
                ekskul_name = str(r[2] or '').strip()
                nilai = str(r[3] or 'Baik').strip()
                desk = str(r[4] or '').strip()
                s_row = c.execute("SELECT id FROM siswa WHERE nis=? OR LOWER(TRIM(nama))=LOWER(?)", (nis, nama)).fetchone()
                if not s_row: continue
                e_row = c.execute("SELECT id FROM ekstrakurikuler WHERE LOWER(TRIM(nama_ekskul))=LOWER(?)", (ekskul_name,)).fetchone()
                if not e_row:
                    c.execute("INSERT INTO ekstrakurikuler (nama_ekskul) VALUES (?)", (ekskul_name,))
                    ekskul_id = c.lastrowid
                else:
                    ekskul_id = e_row['id']
                c.execute(
                    "INSERT INTO nilai_ekskul (siswa_id, ekskul_id, nilai, deskripsi) VALUES (?, ?, ?, ?)",
                    (s_row['id'], ekskul_id, nilai, desk)
                )
                count += 1

        elif template_key == 'nilai_sumatif':
            for r in rows:
                if not r or not (r[0] or r[1]): continue
                nis = str(r[0] or '').strip()
                nama = str(r[1] or '').strip()
                kelas = str(r[2] or '').strip()
                mapel_name = str(r[3] or '').strip()
                sts_g = _to_float(r[4])
                sas_g = _to_float(r[5])
                sts_p = _to_float(r[6])
                sas_p = _to_float(r[7])
                sat = _to_float(r[8])
                s_row = c.execute("SELECT id, kelas FROM siswa WHERE nis=? OR LOWER(TRIM(nama))=LOWER(?)", (nis, nama)).fetchone()
                if not s_row: continue
                kls = kelas or s_row['kelas']
                m_row = c.execute("SELECT id FROM mapel_pengampu WHERE LOWER(TRIM(nama_mapel))=LOWER(?) AND LOWER(TRIM(kelas))=LOWER(?)", (mapel_name, kls)).fetchone()
                if not m_row: continue
                c.execute("""
                    INSERT INTO nilai_sumatif (siswa_id, mapel_id, sts_ganjil, sas_ganjil, sts_genap, sas_genap, sat)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(siswa_id, mapel_id) DO UPDATE SET
                        sts_ganjil=COALESCE(excluded.sts_ganjil, nilai_sumatif.sts_ganjil),
                        sas_ganjil=COALESCE(excluded.sas_ganjil, nilai_sumatif.sas_ganjil),
                        sts_genap=COALESCE(excluded.sts_genap, nilai_sumatif.sts_genap),
                        sas_genap=COALESCE(excluded.sas_genap, nilai_sumatif.sas_genap),
                        sat=COALESCE(excluded.sat, nilai_sumatif.sat)
                """, (s_row['id'], m_row['id'], sts_g, sas_g, sts_p, sas_p, sat))
                count += 1

        conn.commit()
    finally:
        conn.close()

    return count
