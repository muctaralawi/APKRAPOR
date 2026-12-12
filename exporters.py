import io
import os
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, Image as RLImage
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT, TA_JUSTIFY

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from database import UPLOAD_DIR

F4 = (215 * mm, 330 * mm)

def _get_rl_pagesize(paper='A4', is_landscape=False):
    ps = F4 if str(paper).upper() == 'F4' else A4
    return landscape(ps) if is_landscape else ps

def _set_docx_pagesize(section, paper='A4', is_landscape=False):
    if str(paper).upper() == 'F4':
        w, h = Mm(215), Mm(330)
    else:
        w, h = Mm(210), Mm(297)
    if is_landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = h
        section.page_height = w
    else:
        section.orientation = WD_ORIENT.PORTRAIT
        section.page_width = w
        section.page_height = h
    section.top_margin = Mm(14)
    section.bottom_margin = Mm(14)
    section.left_margin = Mm(15)
    section.right_margin = Mm(15)

def _docx_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def export_rapor_pdf(rapor_list, paper='A4'):
    buf = io.BytesIO()
    ps = _get_rl_pagesize(paper, is_landscape=False)
    doc = SimpleDocTemplate(buf, pagesize=ps, leftMargin=15*mm, rightMargin=15*mm, topMargin=12*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()

    st_title = ParagraphStyle('TitleRapor', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=13, alignment=TA_CENTER, spaceAfter=4)
    st_sub = ParagraphStyle('SubRapor', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=10, alignment=TA_CENTER, spaceAfter=8)
    st_normal = ParagraphStyle('Norm', parent=styles['Normal'], fontName='Helvetica', fontSize=8.5, leading=11)
    st_bold = ParagraphStyle('Bold', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, leading=11)
    st_center = ParagraphStyle('Cent', parent=styles['Normal'], fontName='Helvetica', fontSize=8.5, leading=11, alignment=TA_CENTER)
    st_center_b = ParagraphStyle('CentB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8.5, leading=11, alignment=TA_CENTER)
    st_just = ParagraphStyle('Just', parent=styles['Normal'], fontName='Helvetica', fontSize=8.2, leading=10.5, alignment=TA_JUSTIFY)

    usable_w = ps[0] - 30 * mm
    elements = []

    for idx, data in enumerate(rapor_list):
        if idx > 0:
            elements.append(PageBreak())

        sek = data['sekolah']
        sis = data['siswa']
        kep = data['kepsek']
        wal = data['wali']
        absen = data['absensi']

        logo_file = os.path.join(UPLOAD_DIR, sek.get('logo_path', '')) if sek.get('logo_path') else ''
        if logo_file and os.path.isfile(logo_file):
            try:
                img = RLImage(logo_file, width=16*mm, height=16*mm)
                head_tbl = Table([[img, Paragraph("<b>LAPORAN HASIL BELAJAR</b><br/><font size=9>" + data['label_sumatif'].upper() + "</font>", st_title)]], colWidths=[20*mm, usable_w - 20*mm])
                head_tbl.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'MIDDLE')]))
                elements.append(head_tbl)
            except Exception:
                elements.append(Paragraph("LAPORAN HASIL BELAJAR", st_title))
                elements.append(Paragraph(data['label_sumatif'].upper(), st_sub))
        else:
            elements.append(Paragraph("LAPORAN HASIL BELAJAR", st_title))
            elements.append(Paragraph(data['label_sumatif'].upper(), st_sub))

        elements.append(Spacer(1, 3*mm))

        id_rows = [
            [Paragraph("Nama Peserta Didik", st_normal), Paragraph(f": <b>{sis['nama']}</b>", st_normal), Paragraph("Kelas", st_normal), Paragraph(f": {sis['kelas']}", st_normal)],
            [Paragraph("NIS / NISN", st_normal), Paragraph(f": {sis['nis']} / {sis['nisn']}", st_normal), Paragraph("Fase", st_normal), Paragraph(f": {sis.get('fase','D')}", st_normal)],
            [Paragraph("Sekolah", st_normal), Paragraph(f": {sek['nama_sekolah']}", st_normal), Paragraph("Semester", st_normal), Paragraph(f": {data['semester']}", st_normal)],
            [Paragraph("Alamat", st_normal), Paragraph(f": {sek['alamat']}", st_normal), Paragraph("Tahun Pelajaran", st_normal), Paragraph(f": {sek['tahun_pelajaran']}", st_normal)],
        ]
        id_tbl = Table(id_rows, colWidths=[34*mm, usable_w*0.42, 26*mm, usable_w - 60*mm - usable_w*0.42])
        id_tbl.setStyle(TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('TOPPADDING', (0,0), (-1,-1), 1.5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 1.5),
            ('LEFTPADDING', (0,0), (-1,-1), 1),
            ('RIGHTPADDING', (0,0), (-1,-1), 1),
        ]))
        elements.append(id_tbl)
        elements.append(Spacer(1, 4*mm))

        col_w = [10*mm, 48*mm, 18*mm, usable_w - 76*mm]
        tbl_data = [[
            Paragraph("<b>No.</b>", st_center_b),
            Paragraph("<b>Mata Pelajaran</b>", st_center_b),
            Paragraph("<b>Nilai<br/>Akhir</b>", st_center_b),
            Paragraph("<b>Capaian Kompetensi</b>", st_center_b),
        ]]
        for i, n in enumerate(data['nilai_mapel'], 1):
            tbl_data.append([
                Paragraph(str(i), st_center),
                Paragraph(n['nama_mapel'], st_normal),
                Paragraph(f"<b>{n['nilai_akhir']}</b>", st_center_b),
                Paragraph(n['capaian'], st_just),
            ])
        if len(tbl_data) == 1:
            tbl_data.append([Paragraph("-", st_center), Paragraph("Belum ada data mata pelajaran", st_normal), Paragraph("-", st_center), Paragraph("-", st_normal)])

        t_nilai = Table(tbl_data, colWidths=col_w, repeatRows=1)
        t_nilai.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#E8EEF5')),
            ('GRID', (0,0), (-1,-1), 0.5, colors.black),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3.5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3.5),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING', (0,0), (-1,-1), 4),
        ]))
        elements.append(t_nilai)
        elements.append(Spacer(1, 5*mm))

        koku_texts = []
        for k in data['kokurikuler']:
            koku_texts.append(f"<b>{k['bidang_mapel']} ({k['dimensi']})</b>: {k['nilai']}. {k['deskripsi']}")
        koku_body = "<br/>".join(koku_texts) if koku_texts else "Ananda telah berpartisipasi baik dan aktif dalam kegiatan kokurikuler pada semester ini."
        t_koku = Table([
            [Paragraph("<b>KOKURIKULER</b>", st_bold)],
            [Paragraph(koku_body, st_just)]
        ], colWidths=[usable_w])
        t_koku.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#E8EEF5')),
            ('GRID', (0,0), (-1,-1), 0.5, colors.black),
            ('TOPPADDING', (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
            ('LEFTPADDING', (0,0), (-1,-1), 5),
            ('RIGHTPADDING', (0,0), (-1,-1), 5),
        ]))
        elements.append(t_koku)
        elements.append(Spacer(1, 4*mm))

        ek_rows = [[
            Paragraph("<b>NO</b>", st_center_b),
            Paragraph("<b>EKSTRAKURIKULER</b>", st_center_b),
            Paragraph("<b>PREDIKAT</b>", st_center_b),
            Paragraph("<b>KETERANGAN</b>", st_center_b),
        ]]
        for i, e in enumerate(data['ekstrakurikuler'], 1):
            ek_rows.append([
                Paragraph(str(i), st_center),
                Paragraph(e['nama_ekskul'], st_normal),
                Paragraph(e['nilai'], st_center),
                Paragraph(e['deskripsi'], st_just),
            ])
        if len(ek_rows) == 1:
            ek_rows.append([Paragraph("1", st_center), Paragraph("-", st_normal), Paragraph("-", st_center), Paragraph("-", st_normal)])

        t_ek = Table(ek_rows, colWidths=[10*mm, 38*mm, 24*mm, usable_w - 72*mm], repeatRows=1)
        t_ek.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#E8EEF5')),
            ('GRID', (0,0), (-1,-1), 0.5, colors.black),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING', (0,0), (-1,-1), 3.5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3.5),
        ]))
        elements.append(t_ek)
        elements.append(Spacer(1, 4*mm))

        abs_tbl = Table([
            [Paragraph("<b>Ketidakhadiran</b>", st_bold), Paragraph("", st_normal)],
            [Paragraph("Sakit", st_normal), Paragraph(f": {absen['sakit']} Hari", st_normal)],
            [Paragraph("Izin", st_normal), Paragraph(f": {absen['ijin']} Hari", st_normal)],
            [Paragraph("Tanpa Keterangan", st_normal), Paragraph(f": {absen['alpha']} Hari", st_normal)],
        ], colWidths=[38*mm, 28*mm])
        abs_tbl.setStyle(TableStyle([
            ('SPAN', (0,0), (1,0)),
            ('BACKGROUND', (0,0), (1,0), colors.HexColor('#E8EEF5')),
            ('GRID', (0,0), (-1,-1), 0.5, colors.black),
            ('TOPPADDING', (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ]))

        if data['jenis_sumatif'] in ('sas_genap', 'sat'):
            kep_txt = f"<b>Keputusan:</b><br/>Berdasarkan pencapaian kompetensi pada semester {data['semester']}, peserta didik ditetapkan:<br/><b>{absen.get('keputusan', 'Naik ke kelas berikutnya')}</b>"
        else:
            kep_txt = f"<b>Catatan Evaluasi:</b><br/>Laporan hasil belajar periode <b>{data['label_sumatif']}</b>. Terus tingkatkan semangat belajar."
        kep_tbl = Table([[Paragraph(kep_txt, st_normal)]], colWidths=[usable_w - 72*mm])
        kep_tbl.setStyle(TableStyle([
            ('BOX', (0,0), (-1,-1), 0.5, colors.black),
            ('TOPPADDING', (0,0), (-1,-1), 5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ('LEFTPADDING', (0,0), (-1,-1), 6),
            ('RIGHTPADDING', (0,0), (-1,-1), 6),
        ]))

        side_tbl = Table([[abs_tbl, Spacer(6*mm, 1), kep_tbl]], colWidths=[66*mm, 6*mm, usable_w - 72*mm])
        side_tbl.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'TOP'), ('LEFTPADDING',(0,0),(-1,-1),0), ('RIGHTPADDING',(0,0),(-1,-1),0)]))
        elements.append(side_tbl)
        elements.append(Spacer(1, 8*mm))

        kota_tgl = f"{sek.get('kota','Gondanglegi')}, {sek.get('tanggal_rapor','20 Juni 2026')}"
        ttd_rows = [
            [Paragraph("Mengetahui,<br/>Orang Tua/Wali Peserta Didik", st_center), Paragraph("", st_center), Paragraph(f"{kota_tgl}<br/>Wali Kelas", st_center)],
            [Spacer(1, 16*mm), Spacer(1, 16*mm), Spacer(1, 16*mm)],
            [Paragraph("..........................................", st_center), Paragraph("", st_center), Paragraph(f"<b><u>{wal['nama']}</u></b><br/>NIP. {wal.get('nip','-')}", st_center)],
            [Spacer(1, 4*mm), Paragraph("Mengetahui,<br/>Kepala Sekolah", st_center), Spacer(1, 4*mm)],
            [Spacer(1, 15*mm), Spacer(1, 15*mm), Spacer(1, 15*mm)],
            [Paragraph("", st_center), Paragraph(f"<b><u>{kep['nama']}</u></b><br/>NIP. {kep.get('nip','-')}", st_center), Paragraph("", st_center)],
        ]
        ttd_tbl = Table(ttd_rows, colWidths=[usable_w/3.0]*3)
        ttd_tbl.setStyle(TableStyle([('VALIGN', (0,0), (-1,-1), 'TOP')]))
        elements.append(ttd_tbl)

    doc.build(elements)
    buf.seek(0)
    return buf

def export_rapor_docx(rapor_list, paper='A4'):
    doc = Document()
    _set_docx_pagesize(doc.sections[0], paper=paper, is_landscape=False)

    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style.font.size = Pt(9.5)

    for idx, data in enumerate(rapor_list):
        if idx > 0:
            doc.add_page_break()

        sek = data['sekolah']
        sis = data['siswa']
        kep = data['kepsek']
        wal = data['wali']
        absen = data['absensi']

        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = p_title.add_run("LAPORAN HASIL BELAJAR\n")
        r1.bold = True
        r1.font.size = Pt(14)
        r2 = p_title.add_run(data['label_sumatif'].upper())
        r2.bold = True
        r2.font.size = Pt(10.5)

        id_tbl = doc.add_table(rows=4, cols=4)
        id_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        id_info = [
            ("Nama Peserta Didik", f": {sis['nama']}", "Kelas", f": {sis['kelas']}"),
            ("NIS / NISN", f": {sis['nis']} / {sis['nisn']}", "Fase", f": {sis.get('fase','D')}"),
            ("Sekolah", f": {sek['nama_sekolah']}", "Semester", f": {data['semester']}"),
            ("Alamat", f": {sek['alamat']}", "Tahun Pelajaran", f": {sek['tahun_pelajaran']}"),
        ]
        for r_i, row_vals in enumerate(id_info):
            for c_i, val in enumerate(row_vals):
                cell = id_tbl.cell(r_i, c_i)
                cell.text = val
                for p in cell.paragraphs:
                    p.paragraph_format.space_after = Pt(1)
                    for run in p.runs:
                        run.font.size = Pt(9)
                        if r_i == 0 and c_i == 1:
                            run.bold = True

        doc.add_paragraph().paragraph_format.space_after = Pt(2)

        t_val = doc.add_table(rows=1, cols=4)
        t_val.style = 'Table Grid'
        headers = ["No.", "Mata Pelajaran", "Nilai Akhir", "Capaian Kompetensi"]
        widths = [Mm(12), Mm(48), Mm(18), Mm(102)]
        for i, h in enumerate(headers):
            c = t_val.rows[0].cells[i]
            c.width = widths[i]
            _docx_cell_shading(c, "E8EEF5")
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(h)
            run.bold = True
            run.font.size = Pt(9)

        for idx_n, n in enumerate(data['nilai_mapel'], 1):
            row_cells = t_val.add_row().cells
            vals = [str(idx_n), n['nama_mapel'], str(n['nilai_akhir']), n['capaian']]
            for i, v in enumerate(vals):
                row_cells[i].width = widths[i]
                p = row_cells[i].paragraphs[0]
                if i in (0, 2):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(v)
                run.font.size = Pt(8.8)
                if i == 2:
                    run.bold = True

        doc.add_paragraph().paragraph_format.space_after = Pt(3)

        t_koku = doc.add_table(rows=2, cols=1)
        t_koku.style = 'Table Grid'
        _docx_cell_shading(t_koku.cell(0,0), "E8EEF5")
        rk = t_koku.cell(0,0).paragraphs[0].add_run("KOKURIKULER")
        rk.bold = True
        rk.font.size = Pt(9)
        koku_str = "\n".join([f"{k['bidang_mapel']} ({k['dimensi']}): {k['nilai']} - {k['deskripsi']}" for k in data['kokurikuler']]) or "Ananda telah berpartisipasi baik dan aktif dalam semester ini."
        t_koku.cell(1,0).paragraphs[0].add_run(koku_str).font.size = Pt(8.8)

        doc.add_paragraph().paragraph_format.space_after = Pt(3)

        t_ek = doc.add_table(rows=1, cols=4)
        t_ek.style = 'Table Grid'
        for i, h in enumerate(["No", "Ekstrakurikuler", "Predikat", "Keterangan"]):
            _docx_cell_shading(t_ek.rows[0].cells[i], "E8EEF5")
            p = t_ek.rows[0].cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(h)
            r.bold = True
            r.font.size = Pt(9)
        for i, e in enumerate(data['ekstrakurikuler'], 1):
            rc = t_ek.add_row().cells
            for j, val in enumerate([str(i), e['nama_ekskul'], e['nilai'], e['deskripsi']]):
                rc[j].paragraphs[0].add_run(val).font.size = Pt(8.8)
        if not data['ekstrakurikuler']:
            rc = t_ek.add_row().cells
            for j, val in enumerate(["1", "-", "-", "-"]):
                rc[j].paragraphs[0].add_run(val).font.size = Pt(8.8)

        doc.add_paragraph().paragraph_format.space_after = Pt(3)

        t_abs = doc.add_table(rows=4, cols=2)
        t_abs.style = 'Table Grid'
        _docx_cell_shading(t_abs.cell(0,0), "E8EEF5")
        _docx_cell_shading(t_abs.cell(0,1), "E8EEF5")
        t_abs.cell(0,0).paragraphs[0].add_run("Ketidakhadiran").bold = True
        t_abs.cell(0,1).paragraphs[0].add_run("Jumlah").bold = True
        for r_i, (lbl, val) in enumerate([("Sakit", f"{absen['sakit']} Hari"), ("Izin", f"{absen['ijin']} Hari"), ("Tanpa Keterangan", f"{absen['alpha']} Hari")], 1):
            t_abs.cell(r_i, 0).paragraphs[0].add_run(lbl).font.size = Pt(9)
            t_abs.cell(r_i, 1).paragraphs[0].add_run(val).font.size = Pt(9)

        if data['jenis_sumatif'] in ('sas_genap', 'sat'):
            p_kep = doc.add_paragraph()
            p_kep.paragraph_format.space_before = Pt(4)
            p_kep.add_run(f"Keputusan: Berdasarkan pencapaian kompetensi pada semester {data['semester']}, peserta didik ditetapkan: ").font.size = Pt(9)
            rkep = p_kep.add_run(absen.get('keputusan', 'Naik ke kelas berikutnya'))
            rkep.bold = True
            rkep.font.size = Pt(9)

        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        t_ttd = doc.add_table(rows=2, cols=3)
        kota_tgl = f"{sek.get('kota','Gondanglegi')}, {sek.get('tanggal_rapor','20 Juni 2026')}"
        t_ttd.cell(0,0).paragraphs[0].add_run("Mengetahui,\nOrang Tua Peserta Didik\n\n\n\n..............................").font.size = Pt(9)
        t_ttd.cell(0,1).paragraphs[0].add_run(f"Mengetahui,\nKepala Sekolah\n\n\n\n{kep['nama']}\nNIP. {kep.get('nip','-')}").font.size = Pt(9)
        t_ttd.cell(0,2).paragraphs[0].add_run(f"{kota_tgl}\nWali Kelas\n\n\n\n{wal['nama']}\nNIP. {wal.get('nip','-')}").font.size = Pt(9)
        for col in range(3):
            t_ttd.cell(0,col).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def export_rapor_excel(rapor_list, paper='A4'):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    thin = Side(border_style="thin", color="333333")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    f_title = Font(name="Calibri", size=13, bold=True)
    f_bold = Font(name="Calibri", size=10, bold=True)
    f_norm = Font(name="Calibri", size=10)

    for idx, data in enumerate(rapor_list):
        sis = data['siswa']
        sek = data['sekolah']
        wal = data['wali']
        kep = data['kepsek']
        absen = data['absensi']

        sheet_title = f"{idx+1}_{sis['nama'][:25]}".replace('/', '_').replace('\\', '_').replace('*', '').replace('?', '').replace('[', '').replace(']', '')
        ws = wb.create_sheet(title=sheet_title)
        ws.page_setup.paperSize = ws.PAPERSIZE_A4 if str(paper).upper() == 'A4' else 14
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

        ws.merge_cells('A1:D1')
        ws['A1'] = "LAPORAN HASIL BELAJAR"
        ws['A1'].font = f_title
        ws['A1'].alignment = Alignment(horizontal="center")

        ws.merge_cells('A2:D2')
        ws['A2'] = data['label_sumatif'].upper()
        ws['A2'].font = f_bold
        ws['A2'].alignment = Alignment(horizontal="center")

        info = [
            ("Nama Peserta Didik", sis['nama'], "Kelas", sis['kelas']),
            ("NIS / NISN", f"{sis['nis']} / {sis['nisn']}", "Fase", sis.get('fase', 'D')),
            ("Sekolah", sek['nama_sekolah'], "Semester", data['semester']),
            ("Alamat", sek['alamat'], "Tahun Pelajaran", sek['tahun_pelajaran']),
        ]
        for r_i, (k1, v1, k2, v2) in enumerate(info, start=4):
            ws.cell(r_i, 1, k1).font = f_bold
            ws.cell(r_i, 2, f": {v1}").font = f_norm
            ws.cell(r_i, 3, k2).font = f_bold
            ws.cell(r_i, 4, f": {v2}").font = f_norm

        row = 9
        for col_i, h in enumerate(["No.", "Mata Pelajaran", "Nilai Akhir", "Capaian Kompetensi"], 1):
            c = ws.cell(row, col_i, h)
            c.font = f_bold
            c.fill = hdr_fill
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
        row += 1

        for i, n in enumerate(data['nilai_mapel'], 1):
            ws.cell(row, 1, i).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row, 2, n['nama_mapel']).alignment = Alignment(vertical="center", wrap_text=True)
            c_val = ws.cell(row, 3, n['nilai_akhir'])
            c_val.font = f_bold
            c_val.alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row, 4, n['capaian']).alignment = Alignment(vertical="center", wrap_text=True)
            for col_i in range(1, 5):
                ws.cell(row, col_i).border = border
            row += 1

        row += 1
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        ws.cell(row, 1, "KOKURIKULER").font = f_bold
        ws.cell(row, 1).fill = hdr_fill
        for col_i in range(1, 5): ws.cell(row, col_i).border = border
        row += 1
        koku_str = "\n".join([f"{k['bidang_mapel']} ({k['dimensi']}): {k['nilai']} - {k['deskripsi']}" for k in data['kokurikuler']]) or "Ananda telah berpartisipasi baik dan aktif dalam semester ini."
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        ws.cell(row, 1, koku_str).alignment = Alignment(wrap_text=True)
        for col_i in range(1, 5): ws.cell(row, col_i).border = border
        row += 2

        for col_i, h in enumerate(["No.", "Ekstrakurikuler", "Predikat", "Keterangan"], 1):
            c = ws.cell(row, col_i, h)
            c.font = f_bold
            c.fill = hdr_fill
            c.border = border
            c.alignment = Alignment(horizontal="center")
        row += 1
        for i, e in enumerate(data['ekstrakurikuler'], 1):
            ws.cell(row, 1, i).alignment = Alignment(horizontal="center")
            ws.cell(row, 2, e['nama_ekskul'])
            ws.cell(row, 3, e['nilai']).alignment = Alignment(horizontal="center")
            ws.cell(row, 4, e['deskripsi']).alignment = Alignment(wrap_text=True)
            for col_i in range(1, 5): ws.cell(row, col_i).border = border
            row += 1

        row += 1
        ws.cell(row, 1, "Ketidakhadiran").font = f_bold
        ws.cell(row+1, 1, "Sakit"); ws.cell(row+1, 2, f"{absen['sakit']} Hari")
        ws.cell(row+2, 1, "Izin"); ws.cell(row+2, 2, f"{absen['ijin']} Hari")
        ws.cell(row+3, 1, "Tanpa Keterangan"); ws.cell(row+3, 2, f"{absen['alpha']} Hari")

        row += 5
        ws.cell(row, 1, "Orang Tua Peserta Didik").alignment = Alignment(horizontal="center")
        ws.cell(row, 2, "Kepala Sekolah").alignment = Alignment(horizontal="center")
        ws.cell(row, 4, f"{sek.get('kota','Gondanglegi')}, {sek.get('tanggal_rapor','20 Juni 2026')}\nWali Kelas").alignment = Alignment(horizontal="center", wrap_text=True)
        ws.cell(row+4, 1, "........................").alignment = Alignment(horizontal="center")
        ws.cell(row+4, 2, f"{kep['nama']}\nNIP. {kep.get('nip','-')}").alignment = Alignment(horizontal="center", wrap_text=True)
        ws.cell(row+4, 4, f"{wal['nama']}\nNIP. {wal.get('nip','-')}").alignment = Alignment(horizontal="center", wrap_text=True)

        ws.column_dimensions['A'].width = 18
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['D'].width = 50

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

def export_dkn_pdf(dkn, paper='A4'):
    buf = io.BytesIO()
    ps = _get_rl_pagesize(paper, is_landscape=True)
    doc = SimpleDocTemplate(buf, pagesize=ps, leftMargin=10*mm, rightMargin=10*mm, topMargin=10*mm, bottomMargin=10*mm)
    styles = getSampleStyleSheet()
    st_t = ParagraphStyle('T', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=12, alignment=TA_CENTER, spaceAfter=2)
    st_s = ParagraphStyle('S', parent=styles['Normal'], fontName='Helvetica', fontSize=9, alignment=TA_CENTER, spaceAfter=6)
    st_c = ParagraphStyle('C', parent=styles['Normal'], fontName='Helvetica', fontSize=7.5, alignment=TA_CENTER)
    st_cb = ParagraphStyle('CB', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=7.5, alignment=TA_CENTER)
    st_l = ParagraphStyle('L', parent=styles['Normal'], fontName='Helvetica', fontSize=7.5)

    els = [
        Paragraph(f"DAFTAR KUMPULAN NILAI (DKN) - {dkn['sekolah']['nama_sekolah']}", st_t),
        Paragraph(f"Kelas: {dkn['kelas']} | {dkn['label_sumatif']} | Tahun Pelajaran {dkn['sekolah']['tahun_pelajaran']}", st_s),
    ]

    mapels = dkn['mapels']
    header = [Paragraph("<b>No</b>", st_cb), Paragraph("<b>NIS</b>", st_cb), Paragraph("<b>Nama Siswa</b>", st_cb)]
    for m in mapels:
        header.append(Paragraph(f"<b>{m['nama_mapel'][:14]}</b>", st_cb))
    header += [Paragraph("<b>Jml</b>", st_cb), Paragraph("<b>Rata</b>", st_cb), Paragraph("<b>Rank</b>", st_cb), Paragraph("<b>S/I/A</b>", st_cb)]

    rows = [header]
    for i, r in enumerate(dkn['rows'], 1):
        row = [Paragraph(str(i), st_c), Paragraph(r['siswa']['nis'], st_c), Paragraph(r['siswa']['nama'], st_l)]
        for m in mapels:
            row.append(Paragraph(str(r['nilai'].get(m['id'], 0)), st_c))
        ab = r['absensi']
        row += [
            Paragraph(f"<b>{r['total']}</b>", st_cb),
            Paragraph(f"<b>{r['rata']}</b>", st_cb),
            Paragraph(f"<b>{r['peringkat']}</b>", st_cb),
            Paragraph(f"{ab['sakit']}/{ab['ijin']}/{ab['alpha']}", st_c)
        ]
        rows.append(row)

    usable_w = ps[0] - 20*mm
    fixed_w = 8*mm + 16*mm + 40*mm + 12*mm + 12*mm + 10*mm + 14*mm
    m_w = max(10*mm, (usable_w - fixed_w) / max(len(mapels), 1))
    col_widths = [8*mm, 16*mm, 40*mm] + [m_w]*len(mapels) + [12*mm, 12*mm, 10*mm, 14*mm]

    t = Table(rows, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1E3A5F')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('GRID', (0,0), (-1,-1), 0.4, colors.grey),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#F7FAFC')]),
    ]))
    els.append(t)
    doc.build(els)
    buf.seek(0)
    return buf

def export_dkn_excel(dkn, paper='A4'):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"DKN_{dkn['kelas']}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4 if str(paper).upper() == 'A4' else 14
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1

    mapels = dkn['mapels']
    total_cols = 3 + len(mapels) + 6

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws['A1'] = f"DAFTAR KUMPULAN NILAI (DKN) - {dkn['sekolah']['nama_sekolah']}"
    ws['A1'].font = Font(name="Calibri", size=13, bold=True)
    ws['A1'].alignment = Alignment(horizontal="center")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
    ws['A2'] = f"Kelas: {dkn['kelas']} | {dkn['label_sumatif']} | Tahun Pelajaran {dkn['sekolah']['tahun_pelajaran']}"
    ws['A2'].font = Font(name="Calibri", size=10, bold=True)
    ws['A2'].alignment = Alignment(horizontal="center")

    headers = ["No", "NIS", "Nama Siswa"] + [m['nama_mapel'] for m in mapels] + ["Jumlah", "Rata-rata", "Peringkat", "Sakit", "Izin", "Alpha"]
    hdr_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_i, h in enumerate(headers, 1):
        c = ws.cell(4, c_i, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    for idx, r in enumerate(dkn['rows'], 1):
        row_num = 4 + idx
        ab = r['absensi']
        vals = [idx, r['siswa']['nis'], r['siswa']['nama']] + [r['nilai'].get(m['id'], 0) for m in mapels] + [r['total'], r['rata'], r['peringkat'], ab['sakit'], ab['ijin'], ab['alpha']]
        for c_i, v in enumerate(vals, 1):
            c = ws.cell(row_num, c_i, v)
            c.border = border
            if c_i != 3:
                c.alignment = Alignment(horizontal="center")

    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 28
    for c_i in range(4, total_cols + 1):
        ws.column_dimensions[get_column_letter(c_i)].width = 12

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

def export_dkn_docx(dkn, paper='A4'):
    doc = Document()
    _set_docx_pagesize(doc.sections[0], paper=paper, is_landscape=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(f"DAFTAR KUMPULAN NILAI (DKN) - {dkn['sekolah']['nama_sekolah']}\n")
    r.bold = True; r.font.size = Pt(13)
    p.add_run(f"Kelas: {dkn['kelas']} | {dkn['label_sumatif']} | TP {dkn['sekolah']['tahun_pelajaran']}").font.size = Pt(10)

    mapels = dkn['mapels']
    headers = ["No", "NIS", "Nama Siswa"] + [m['nama_mapel'][:12] for m in mapels] + ["Jml", "Rata", "Rank", "S/I/A"]
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    for i, h in enumerate(headers):
        _docx_cell_shading(t.rows[0].cells[i], "1E3A5F")
        p0 = t.rows[0].cells[i].paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p0.add_run(h)
        run.bold = True; run.font.size = Pt(8); run.font.color.rgb = RGBColor(255, 255, 255)

    for idx, r in enumerate(dkn['rows'], 1):
        rc = t.add_row().cells
        ab = r['absensi']
        vals = [str(idx), r['siswa']['nis'], r['siswa']['nama']] + [str(r['nilai'].get(m['id'], 0)) for m in mapels] + [str(r['total']), str(r['rata']), str(r['peringkat']), f"{ab['sakit']}/{ab['ijin']}/{ab['alpha']}"]
        for i, v in enumerate(vals):
            p0 = rc[i].paragraphs[0]
            if i != 2: p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p0.add_run(v).font.size = Pt(8)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf
