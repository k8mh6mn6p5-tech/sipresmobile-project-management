from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

NAVY = RGBColor(0x17, 0x36, 0x5D)
DARK = RGBColor(0x1F, 0x1F, 0x1F)
GREY = RGBColor(0x59, 0x59, 0x59)
RED = RGBColor(0xC0, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEADER_FILL = 'DCE6F1'
BODY_FONT = 'Times New Roman'
LABEL_FONT = 'Arial'


def set_run_font(run, name=BODY_FONT, size=None, bold=None, italic=None, color=None):
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)
    rFonts.set(qn('w:eastAsia'), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)
    shd.set(qn('w:val'), 'clear')


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn('w:tcMar'))
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar')
        tcPr.append(tcMar)
    for name, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = tcMar.find(qn('w:' + name))
        if node is None:
            node = OxmlElement('w:' + name)
            tcMar.append(node)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')


def set_table_borders(table, color='7F7F7F', sz='4'):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = tblPr.find(qn('w:tblBorders'))
    if borders is None:
        borders = OxmlElement('w:tblBorders')
        tblPr.append(borders)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = borders.find(qn('w:' + edge))
        if el is None:
            el = OxmlElement('w:' + edge)
            borders.append(el)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), sz)
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), 'true')
    trPr.append(tblHeader)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement('w:cantSplit')
    cantSplit.set(qn('w:val'), 'true')
    trPr.append(cantSplit)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    set_run_font(run, LABEL_FONT, 8, color=GREY)
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'PAGE'
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)


def set_section_margins(section, top=2, bottom=2, left=2, right=2):
    section.top_margin = Cm(top)
    section.bottom_margin = Cm(bottom)
    section.left_margin = Cm(left)
    section.right_margin = Cm(right)


def new_document(title, doc_no, subtitle=''):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    set_section_margins(sec)
    # Normal style
    normal = doc.styles['Normal']
    normal.font.name = BODY_FONT
    normal.font.size = Pt(11)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia'):
        rFonts.set(qn(a), BODY_FONT)
    normal.paragraph_format.line_spacing = 1.12
    normal.paragraph_format.space_after = Pt(4)
    # header / footer
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)
    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = hp.add_run('SipresMobile  ·  Tugas 2 MPPL  ·  ' + doc_no)
    set_run_font(r, LABEL_FONT, 8, color=GREY)
    fp = sec.footer.paragraphs[0]
    add_page_number(fp)

    # Cover
    for _ in range(3):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run('TUGAS BESAR MATA KULIAH')
    set_run_font(r, LABEL_FONT, 10, True, color=GREY)
    p = doc.add_paragraph()
    r = p.add_run('MANAJEMEN PROYEK PERANGKAT LUNAK')
    set_run_font(r, LABEL_FONT, 10, True, color=GREY)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(18)
    p = doc.add_paragraph()
    r = p.add_run(doc_no.upper())
    set_run_font(r, BODY_FONT, 14, True, color=NAVY)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(title)
    set_run_font(r, BODY_FONT, 25, True, color=NAVY)
    if subtitle:
        p = doc.add_paragraph()
        r = p.add_run(subtitle)
        set_run_font(r, LABEL_FONT, 10, False, color=GREY)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run('Proyek SipresMobile  ·  Sistem Presensi Mobile Berbasis Geofence')
    set_run_font(r, BODY_FONT, 12, True, color=DARK)

    # identity box
    tbl = doc.add_table(rows=5, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.autofit = False
    set_table_borders(tbl, color='BFBFBF')
    labels = ['Nama Kelompok', 'Nama Anggota', 'NIM', 'Dosen Pengampu', 'Tahun']
    vals = ['[Nama Kelompok]', '[Nama Anggota]', '[NIM]', '[Dosen]', '2027']
    for i, (lab, val) in enumerate(zip(labels, vals)):
        row = tbl.rows[i]
        prevent_row_split(row)
        c0, c1 = row.cells
        c0.width = Cm(5.2); c1.width = Cm(9.0)
        for c in (c0, c1):
            set_cell_margins(c, 60, 60, 100, 100)
        p0 = c0.paragraphs[0]; r0 = p0.add_run(lab); set_run_font(r0, LABEL_FONT, 9, True, color=NAVY)
        p1 = c1.paragraphs[0]; r1 = p1.add_run(val); set_run_font(r1, BODY_FONT, 10, False)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    r = p.add_run('Dokumen ini merupakan bagian dari paket delapan dokumen Tugas 2 Manajemen Proyek Perangkat Lunak. Seluruh aktivitas dapat ditelusuri ke 36 work package WBS Tugas 1; setiap revisi terhadap dokumen Tugas 1 dicatat pada Dokumen 8 (Log Perubahan).')
    set_run_font(r, BODY_FONT, 9.5, False, color=GREY)
    doc.add_page_break()
    return doc


def H1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, 15, True, color=NAVY)
    # bottom border
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), '8'); bottom.set(qn('w:space'), '2'); bottom.set(qn('w:color'), '17365D')
    pbdr.append(bottom); pPr.append(pbdr)
    return p


def H2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, 12.5, True, color=NAVY)
    return p


def H3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, 11, True, color=DARK)
    return p


def P(doc, text, size=10.5, bold=False, italic=False, align=None, space_after=4, color=DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'justify':
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    # simple **bold** parsing
    parts = text.split('**')
    for i, part in enumerate(parts):
        if not part:
            continue
        r = p.add_run(part)
        set_run_font(r, BODY_FONT, size, bold if i % 2 == 0 else True, italic, color)
    return p


def bullets(doc, items, size=10.5, level=0):
    for it in items:
        p = doc.add_paragraph(style='List Bullet' if level == 0 else 'List Bullet 2')
        p.paragraph_format.space_after = Pt(2)
        parts = it.split('**')
        for i, part in enumerate(parts):
            if not part:
                continue
            r = p.add_run(part)
            set_run_font(r, BODY_FONT, size, bold=(i % 2 == 1), color=DARK)


def numbered(doc, items, size=10.5):
    for it in items:
        p = doc.add_paragraph(style='List Number')
        p.paragraph_format.space_after = Pt(2)
        parts = it.split('**')
        for i, part in enumerate(parts):
            if not part:
                continue
            r = p.add_run(part)
            set_run_font(r, BODY_FONT, size, bold=(i % 2 == 1), color=DARK)


def add_table(doc, headers, rows, widths=None, font_size=8.5, header_size=8.5, align=None,
              header_fill=HEADER_FILL, zebra=False, landscape_width=None, first_col_bold=False,
              row_fills=None):
    ncol = len(headers)
    tbl = doc.add_table(rows=1, cols=ncol)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color='7F7F7F')
    if widths:
        tw = [int(round(w * 567)) for w in widths]
        tblPr = tbl._tbl.tblPr
        tblW = tblPr.find(qn('w:tblW'))
        if tblW is None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        tblW.set(qn('w:w'), str(sum(tw)))
        tblW.set(qn('w:type'), 'dxa')
        layout = OxmlElement('w:tblLayout')
        layout.set(qn('w:type'), 'fixed')
        tblPr.append(layout)
        grid = tbl._tbl.find(qn('w:tblGrid'))
        if grid is not None:
            for gc, w in zip(grid.findall(qn('w:gridCol')), tw):
                gc.set(qn('w:w'), str(w))
    hdr = tbl.rows[0]
    set_repeat_header(hdr)
    prevent_row_split(hdr)
    for j, h in enumerate(headers):
        c = hdr.cells[j]
        if widths:
            c.width = Cm(widths[j])
        set_cell_shading(c, header_fill)
        set_cell_margins(c)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        set_run_font(r, BODY_FONT, header_size, True, color=NAVY)
    for i, rowvals in enumerate(rows):
        row = tbl.add_row()
        prevent_row_split(row)
        for j, val in enumerate(rowvals):
            c = row.cells[j]
            if widths:
                c.width = Cm(widths[j])
            set_cell_margins(c)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if row_fills and row_fills.get(i):
                set_cell_shading(c, row_fills[i])
            elif zebra and i % 2 == 1:
                set_cell_shading(c, 'F2F5FA')
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            if align and j < len(align):
                a = align[j]
                p.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'center': WD_ALIGN_PARAGRAPH.CENTER,
                               'right': WD_ALIGN_PARAGRAPH.RIGHT}[a]
            txt = '' if val is None else str(val)
            parts = txt.split('**')
            for k, part in enumerate(parts):
                if not part:
                    continue
                r = p.add_run(part)
                set_run_font(r, BODY_FONT, font_size, bold=((first_col_bold and j == 0) or k % 2 == 1), color=DARK)
    return tbl


def caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run(text)
    set_run_font(r, BODY_FONT, 8.5, False, True, GREY)


def note_box(doc, text, fill='FFF2CC', border='BF9000'):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl, color=border)
    c = tbl.rows[0].cells[0]
    c.width = Cm(17.0)
    set_cell_shading(c, fill)
    set_cell_margins(c, 70, 70, 110, 110)
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    parts = text.split('**')
    for i, part in enumerate(parts):
        if not part:
            continue
        r = p.add_run(part)
        set_run_font(r, BODY_FONT, 9.5, bold=(i % 2 == 1), color=DARK)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return tbl


def new_section(doc, landscape=False):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width = Cm(29.7)
        sec.page_height = Cm(21.0)
    else:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
    set_section_margins(sec)
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)
    # header/footer links default to previous; fine
    return sec


def add_image(doc, path, width_cm, cap=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(path, width=Cm(width_cm))
    if cap:
        caption(doc, cap)
    return p
