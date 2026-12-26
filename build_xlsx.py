import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import datetime as dt
from collections import defaultdict
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import LineChart, Reference
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.pagebreak import Break
import data as D

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'
XLSX = f'{OUT}/Gantt_Schedule_Baseline_SipresMobile.xlsx'

NAVY = '17365D'
BLUE_D = '1F3864'
HEADER_FILL = PatternFill('solid', fgColor='DCE6F1')
SUB_FILL = PatternFill('solid', fgColor='E9EEF5')
TOTAL_FILL = PatternFill('solid', fgColor='F2F2F2')
NOTE_FILL = PatternFill('solid', fgColor='FFF2CC')
GREEN_FILL = PatternFill('solid', fgColor='E2EFDA')
WHITE_FILL = PatternFill('solid', fgColor='FFFFFF')

THIN = Side(style='thin', color='BFBFBF')
MED = Side(style='medium', color='7F7F7F')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BOTTOM = Border(bottom=THIN)

F_TITLE = Font(name='Arial', size=14, bold=True, color=NAVY)
F_SUB = Font(name='Arial', size=9.5, italic=True, color='595959')
F_SEC = Font(name='Arial', size=11, bold=True, color=NAVY)
F_HDR = Font(name='Arial', size=8.5, bold=True, color='1F1F1F')
F_BODY = Font(name='Arial', size=9)
F_SMALL = Font(name='Arial', size=8)
F_BOLD = Font(name='Arial', size=9, bold=True)
F_NOTE = Font(name='Arial', size=8.5, italic=True, color='595959')

AL_L = Alignment(horizontal='left', vertical='center', wrap_text=True)
AL_LT = Alignment(horizontal='left', vertical='top', wrap_text=True)
AL_C = Alignment(horizontal='center', vertical='center', wrap_text=True)
AL_R = Alignment(horizontal='right', vertical='center')


def fill(color):
    return PatternFill('solid', fgColor=color)



def setup_print(ws, orientation='landscape', area=None, title_rows=None):
    ws.page_setup.orientation = orientation
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = True
    if area:
        ws.print_area = area
    if title_rows:
        ws.print_title_rows = title_rows


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def title(ws, text, sub=None, width_cols=8):
    ws['A1'] = text
    ws['A1'].font = F_TITLE
    ws.row_dimensions[1].height = 24
    if sub:
        ws['A2'] = sub
        ws['A2'].font = F_SUB
        ws.row_dimensions[2].height = 16


def section(ws, row, text, ncols=8):
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SEC
    ws.row_dimensions[row].height = 19


def header_row(ws, row, headers, start_col=1, height=30, fill_obj=HEADER_FILL, font=None, align=None):
    for j, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + j, value=h)
        c.font = font or F_HDR
        c.fill = fill_obj
        c.alignment = align or AL_C
        c.border = BORDER
    ws.row_dimensions[row].height = height


def data_cell(ws, row, col, value, *, font=None, align=None, fmt=None, fill_obj=None, border=BORDER):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font or F_BODY
    c.alignment = align or AL_L
    if fmt:
        c.number_format = fmt
    if fill_obj:
        c.fill = fill_obj
    if border:
        c.border = border
    return c


def note(ws, row, text, ncols=8, kind='yellow'):
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_NOTE
    c.alignment = AL_LT
    c.fill = NOTE_FILL if kind == 'yellow' else (GREEN_FILL if kind == 'green' else None)
    ws.row_dimensions[row].height = 30
    return row + 1


# ---------------------------------------------------------------- Gantt row order
PHASES = ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7']
GANTT_START = 9
rows_plan = [('proj', None)]
for ph in PHASES:
    rows_plan.append(('phase', ph))
    acts = [a for a in D.ACTS if a[1].startswith(ph + '.')]
    mils = [m for m in D.MILS if m[1].startswith(ph + '.')]
    if ph == '1.1':
        rows_plan.append(('act', acts[0][0]))
        rows_plan.append(('mil', 'M1'))
        for a in acts[1:]:
            rows_plan.append(('act', a[0]))
    elif ph == '1.7':
        for a in acts:
            rows_plan.append(('act', a[0]))
            if a[0] == 'A34':
                rows_plan.append(('mil', 'M6'))
            if a[0] == 'A36':
                rows_plan.append(('mil', 'M7'))
    else:
        for a in acts:
            rows_plan.append(('act', a[0]))
        for m in mils:
            rows_plan.append(('mil', m[0]))

ROW_OF = {}
for i, (kind, key) in enumerate(rows_plan):
    if kind in ('act', 'mil'):
        ROW_OF[key] = GANTT_START + i
LAST_GANTT_ROW = GANTT_START + len(rows_plan) - 1
ROW_PHASE = {key: GANTT_START + i for i, (kind, key) in enumerate(rows_plan) if kind == 'phase'}
ROW_M7 = ROW_OF['M7']
PHASE_CHILDREN = {}
for ph in PHASES:
    rs = [GANTT_START + i for i, (kind, key) in enumerate(rows_plan)
          if (kind == 'act' and D.AH[key][1].startswith(ph + '.')) or
             (kind == 'mil' and D.MH[key][1].startswith(ph + '.'))]
    PHASE_CHILDREN[ph] = (min(rs), max(rs))
ALL_FIRST = GANTT_START + 1
ALL_LAST = LAST_GANTT_ROW


def preds_of(node):
    return [(p, t, lag, nat) for p, s, t, lag, nat in D.DEPS if s == node]


def succs_of(node):
    return [(s, t, lag, nat) for p, s, t, lag, nat in D.DEPS if p == node]


def pred_text(node):
    ps = preds_of(node)
    if not ps:
        return '—'
    parts = []
    for p, t, lag, nat in ps:
        if lag:
            parts.append(f'{p} {t}+{lag}')
        else:
            parts.append(f'{p} {t}')
    return '; '.join(parts)


def es_formula(node):
    ps = preds_of(node)
    if not ps:
        return '=0'
    terms = []
    for p, t, lag, nat in ps:
        rp = ROW_OF[p]
        if t == 'FS':
            s = f'I{rp}' + (f'+{lag}' if lag else '')
        elif t == 'SS':
            s = f'H{rp}' + (f'+{lag}' if lag else '')
        elif t == 'FF':
            s = f'I{rp}+{lag}-G{ROW_OF[node]}' if lag else f'I{rp}-G{ROW_OF[node]}'
        else:
            s = f'H{rp}+{lag}-G{ROW_OF[node]}' if lag else f'H{rp}-G{ROW_OF[node]}'
        terms.append(s)
    return '=MAX(' + ','.join(terms) + ')'


def lf_formula(node):
    ss = succs_of(node)
    r = ROW_OF[node]
    if not ss:
        return f'=$I${ROW_M7}'
    terms = []
    for s, t, lag, nat in ss:
        rs = ROW_OF[s]
        if t == 'FS':
            term = f'J{rs}' + (f'-{lag}' if lag else '')
        elif t == 'SS':
            term = f'J{rs}+G{r}' + (f'-{lag}' if lag else '')
        elif t == 'FF':
            term = f'I{rs}' + (f'-{lag}' if lag else '')
        else:
            term = f'J{rs}+G{r}' + (f'-{lag}' if lag else '')
        terms.append(term)
    return '=MIN(' + ','.join(terms) + ')'


def ff_formula(node):
    ss = succs_of(node)
    r = ROW_OF[node]
    if not ss:
        return f'=$I${ROW_M7}-I{r}'
    terms = []
    for s, t, lag, nat in ss:
        rs = ROW_OF[s]
        if t == 'FS':
            term = f'H{rs}' + (f'-{lag}' if lag else '') + f'-I{r}'
        elif t == 'SS':
            term = f'H{rs}' + (f'-{lag}' if lag else '') + f'-H{r}'
        elif t == 'FF':
            term = f'I{rs}' + (f'-{lag}' if lag else '') + f'-I{r}'
        else:
            term = f'J{rs}' + (f'-{lag}' if lag else '') + f'-H{r}'
        terms.append(term)
    return '=MIN(' + ','.join(terms) + ')'


# ---------------------------------------------------------------- Gantt sheet
def build_gantt(wb):
    ws = wb.create_sheet('Gantt')
    ws.sheet_properties.tabColor = '1F3864'
    ws.sheet_view.showGridLines = False
    title(ws, 'Gantt Chart Schedule Baseline — Proyek SipresMobile',
          'Jadwal dihitung otomatis dari durasi dan dependensi (lihat sheet Petunjuk dan Dependensi); '
          'kalender Senin–Jumat, 1 Februari–21 Mei 2027, 73 hari kerja.')

    # controls
    ws['A3'] = 'Tanggal mulai proyek'
    ws['A3'].font = F_BOLD
    ws['D3'] = dt.datetime(2027, 2, 1)
    ws['D3'].number_format = 'd mmm yyyy'
    ws['D3'].font = Font(name='Arial', size=10, bold=True, color=NAVY)
    ws['D3'].alignment = AL_C
    ws['A4'] = 'Tanggal target milestone akhir (M7)'
    ws['A4'].font = F_BOLD
    ws['D4'] = dt.datetime(2027, 5, 21)
    ws['D4'].number_format = 'd mmm yyyy'
    ws['D4'].font = Font(name='Arial', size=10, bold=True, color=NAVY)
    ws['D4'].alignment = AL_C
    ws['A5'] = 'Target setara hari kerja ke-'
    ws['A5'].font = F_BOLD
    ws['D5'] = '=NETWORKDAYS($D$3,$D$4,HariLibur)'
    ws['D5'].font = Font(name='Arial', size=10, bold=True, color=NAVY)
    ws['D5'].alignment = AL_C
    ws['I3'] = 'Rencana selesai'
    ws['I3'].font = F_BOLD
    ws['N3'] = '=WORKDAY($D$3-1,$N$4,HariLibur)'
    ws['N3'].number_format = 'd mmm yyyy'
    ws['N3'].font = Font(name='Arial', size=10, bold=True, color=NAVY)
    ws['N3'].alignment = AL_C
    ws['I4'] = 'Durasi proyek (hari kerja)'
    ws['I4'].font = F_BOLD
    ws['N4'] = f'=I{ROW_M7}'
    ws['N4'].font = Font(name='Arial', size=10, bold=True, color=NAVY)
    ws['N4'].alignment = AL_C
    ws['I5'] = 'Cadangan jadwal (hari kerja)'
    ws['I5'].font = F_BOLD
    ws['N5'] = '=$D$5-$N$4'
    ws['N5'].font = Font(name='Arial', size=10, bold=True, color=NAVY)
    ws['N5'].alignment = AL_C
    for cell in ['A3', 'A4', 'A5', 'I3', 'I4', 'I5']:
        ws[cell].alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells('D3:E3')
    ws.merge_cells('D4:E4')
    ws.merge_cells('D5:E5')
    ws.merge_cells('N3:O3')
    ws.merge_cells('N4:O4')
    ws.merge_cells('N5:O5')

    # timeline geometry
    DAYS = 112  # 16 weeks x 7 calendar days, 1 Feb - 23 May 2027
    TCOL0 = 17  # Q
    TLAST = TCOL0 + DAYS - 1
    L0 = get_column_letter(TCOL0)
    LLAST = get_column_letter(TLAST)
    # week bands row 5
    for w in range(16):
        c0 = get_column_letter(TCOL0 + w * 7)
        c1 = get_column_letter(TCOL0 + w * 7 + 6)
        ws.merge_cells(f'{c0}5:{c1}5')
        c = ws[f'{c0}5']
        d0 = dt.date(2027, 2, 1) + dt.timedelta(days=w * 7)
        d1 = d0 + dt.timedelta(days=6)
        bulan0 = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'][d0.month - 1]
        bulan1 = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'][d1.month - 1]
        rentang = f'{d0.day}–{d1.day} {bulan1}' if bulan0 == bulan1 else f'{d0.day} {bulan0}–{d1.day} {bulan1}'
        c.value = f'Pekan {w+1} · {rentang}'
        c.font = Font(name='Arial', size=7, bold=True, color=NAVY)
        c.alignment = AL_C
        c.fill = fill('D9E2F3')
        c.border = BORDER
    # dates row 6, day names row 7
    for j in range(DAYS):
        col = get_column_letter(TCOL0 + j)
        if j == 0:
            ws[f'{col}6'] = '=$D$3'
        else:
            prev = get_column_letter(TCOL0 + j - 1)
            ws[f'{col}6'] = f'={prev}6+1'
        c = ws[f'{col}6']
        c.number_format = 'd'
        c.font = Font(name='Arial', size=8, color='404040')
        c.alignment = AL_C
        c.border = BORDER
        c7 = ws[f'{col}7']
        c7.value = f'=CHOOSE(WEEKDAY({col}6,2),"Sn","Sl","Rb","Km","Jm","Sb","Mg")'
        c7.font = Font(name='Arial', size=7, color='595959')
        c7.alignment = AL_C
        c7.border = BORDER
    ws.row_dimensions[6].height = 14
    ws.row_dimensions[7].height = 13

    # table header
    headers = ['WBS', 'ID', 'Aktivitas / Milestone', 'Tipe', 'PIC', 'Predecessor', 'Durasi (hk)',
               'ES', 'EF', 'LS', 'LF', 'Total float', 'Kritis', 'Mulai', 'Selesai', 'Free float']
    header_row(ws, 8, headers, 1, height=30)
    ws.freeze_panes = 'D9'

    widths = {'A': 7.5, 'B': 5.5, 'C': 44, 'D': 11, 'E': 9, 'F': 22, 'G': 7.5, 'H': 5.5, 'I': 5.5,
              'J': 5.5, 'K': 5.5, 'L': 7.5, 'M': 7.5, 'N': 11.5, 'O': 11.5, 'P': 7.5}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for j in range(DAYS):
        ws.column_dimensions[get_column_letter(TCOL0 + j)].width = 3.3

    # rows
    for i, (kind, key) in enumerate(rows_plan):
        r = GANTT_START + i
        ws.row_dimensions[r].height = 22 if kind != 'phase' else 18
        if kind == 'proj':
            vals = ['1', '—', 'SipresMobile — seluruh proyek (36 aktivitas, 7 milestone)', 'Ringkasan', 'PM', '—']
            for j, v in enumerate(vals, start=1):
                data_cell(ws, r, j, v, font=F_BOLD, align=AL_L if j == 3 else AL_C, fill_obj=fill('DCE6F1'))
            data_cell(ws, r, 7, f'=I{r}-H{r}', font=F_BOLD, align=AL_C, fmt='0', fill_obj=fill('DCE6F1'))
            data_cell(ws, r, 8, f'=MIN(H{ALL_FIRST}:H{ALL_LAST})', font=F_BOLD, align=AL_C, fill_obj=fill('DCE6F1'))
            data_cell(ws, r, 9, f'=MAX(I{ALL_FIRST}:I{ALL_LAST})', font=F_BOLD, align=AL_C, fill_obj=fill('DCE6F1'))
            for col in (10, 11, 12, 13, 16):
                data_cell(ws, r, col, '–', font=F_BOLD, align=AL_C, fill_obj=fill('DCE6F1'))
            data_cell(ws, r, 14, f'=MIN(N{ALL_FIRST}:N{ALL_LAST})', font=F_BOLD, align=AL_C,
                      fmt='d mmm yy', fill_obj=fill('DCE6F1'))
            data_cell(ws, r, 15, f'=MAX(O{ALL_FIRST}:O{ALL_LAST})', font=F_BOLD, align=AL_C,
                      fmt='d mmm yy', fill_obj=fill('DCE6F1'))
        elif kind == 'phase':
            a, b = PHASE_CHILDREN[key]
            vals = [key, '—', D.PHASE[key], 'Ringkasan', 'PM', '—']
            for j, v in enumerate(vals, start=1):
                data_cell(ws, r, j, v, font=F_BOLD, align=AL_L if j == 3 else AL_C, fill_obj=SUB_FILL)
            data_cell(ws, r, 7, f'=I{r}-H{r}', font=F_BOLD, align=AL_C, fmt='0', fill_obj=SUB_FILL)
            data_cell(ws, r, 8, f'=MIN(H{a}:H{b})', font=F_BOLD, align=AL_C, fill_obj=SUB_FILL)
            data_cell(ws, r, 9, f'=MAX(I{a}:I{b})', font=F_BOLD, align=AL_C, fill_obj=SUB_FILL)
            for col in (10, 11, 12, 13, 16):
                data_cell(ws, r, col, '–', font=F_BOLD, align=AL_C, fill_obj=SUB_FILL)
            data_cell(ws, r, 14, f'=MIN(N{a}:N{b})', font=F_BOLD, align=AL_C, fmt='d mmm yy', fill_obj=SUB_FILL)
            data_cell(ws, r, 15, f'=MAX(O{a}:O{b})', font=F_BOLD, align=AL_C, fmt='d mmm yy', fill_obj=SUB_FILL)
        else:
            is_mil = kind == 'mil'
            node = key
            if is_mil:
                wbs = D.MH[node][1]
                name = D.MH[node][2]
                pic = 'PM'
                dur = 0
                tipe = 'Milestone'
            else:
                a = D.AH[node]
                wbs = a[1]
                name = a[2]
                pic = a[3]
                dur = int(D.DUR[node])
                tipe = 'Aktivitas'
            data_cell(ws, r, 1, wbs, align=AL_C)
            data_cell(ws, r, 2, node, align=AL_C, font=F_BOLD)
            data_cell(ws, r, 3, name, align=AL_L)
            data_cell(ws, r, 4, tipe, align=AL_C)
            data_cell(ws, r, 5, pic, align=AL_C)
            data_cell(ws, r, 6, pred_text(node), align=AL_L, font=F_SMALL)
            data_cell(ws, r, 7, dur, align=AL_C, fmt='0')
            data_cell(ws, r, 8, es_formula(node), align=AL_C, fmt='0')
            data_cell(ws, r, 9, f'=H{r}+G{r}', align=AL_C, fmt='0')
            data_cell(ws, r, 10, f'=K{r}-G{r}', align=AL_C, fmt='0')
            data_cell(ws, r, 11, lf_formula(node), align=AL_C, fmt='0')
            data_cell(ws, r, 12, f'=J{r}-H{r}', align=AL_C, fmt='0')
            data_cell(ws, r, 13, f'=IF(ROUND(L{r},6)=0,"Ya","Tidak")', align=AL_C)
            if is_mil:
                data_cell(ws, r, 14, f'=WORKDAY($D$3-1,H{r},HariLibur)', align=AL_C, fmt='d mmm yy')
                data_cell(ws, r, 15, f'=N{r}', align=AL_C, fmt='d mmm yy')
            else:
                data_cell(ws, r, 14, f'=WORKDAY($D$3-1,H{r}+1,HariLibur)', align=AL_C, fmt='d mmm yy')
                data_cell(ws, r, 15, f'=WORKDAY($D$3-1,I{r},HariLibur)', align=AL_C, fmt='d mmm yy')
            data_cell(ws, r, 16, ff_formula(node), align=AL_C, fmt='0')
            # timeline
            if is_mil:
                for j in range(DAYS):
                    cl = get_column_letter(TCOL0 + j)
                    c = ws.cell(row=r, column=TCOL0 + j,
                                value=f'=IF(AND($D{r}="Milestone",{cl}$6=$N{r}),"◆","")')
                    c.alignment = AL_C
                    c.font = Font(name='Arial', size=10, bold=True, color='BF8F00')

    # conditional formatting
    full = f'{L0}9:{LLAST}{LAST_GANTT_ROW}'
    hdr = f'{L0}6:{LLAST}7'
    weekend_formula = ['OR(WEEKDAY(Q$6,2)>5,COUNTIF(HariLibur,Q$6)>0)']
    ws.conditional_formatting.add(hdr, FormulaRule(formula=weekend_formula,
                                                   fill=fill('EDEDED'), font=Font(color='A6A6A6'),
                                                   stopIfTrue=True))
    ws.conditional_formatting.add(full, FormulaRule(formula=weekend_formula,
                                                    fill=fill('EDEDED'), stopIfTrue=True))
    ws.conditional_formatting.add(full, FormulaRule(
        formula=['AND($D9="Ringkasan",Q$6>=$N9,Q$6<=$O9)'], fill=fill('1F3864'), stopIfTrue=True))
    ws.conditional_formatting.add(full, FormulaRule(
        formula=['AND($D9="Milestone",Q$6=$N9)'], fill=fill('FFF2CC'), stopIfTrue=False))
    ws.conditional_formatting.add(full, FormulaRule(
        formula=['AND($D9="Aktivitas",$M9="Ya",Q$6>=$N9,Q$6<=$O9)'], fill=fill('C00000'), stopIfTrue=True))
    ws.conditional_formatting.add(full, FormulaRule(
        formula=['AND($D9="Aktivitas",$M9="Tidak",Q$6>=$N9,Q$6<=$O9)'], fill=fill('5B9BD5'), stopIfTrue=True))
    ws.conditional_formatting.add(full, FormulaRule(
        formula=['AND($D9="Aktivitas",N($L9)>0,Q$6>$O9,Q$6<=WORKDAY($D$3-1,N($K9),HariLibur))'],
        fill=fill('DDEBF7'), stopIfTrue=True))

    # legend below table
    lr = LAST_GANTT_ROW + 2
    ws.cell(row=lr, column=1, value='Keterangan warna:').font = F_BOLD
    legends = [
        ('1F3864', 'Ringkasan proyek / fase'),
        ('C00000', 'Aktivitas kritis (TF = 0)'),
        ('5B9BD5', 'Aktivitas non-kritis'),
        ('DDEBF7', 'Float / kelonggaran (sampai LF)'),
        ('EDEDED', 'Sabtu–Minggu / hari libur nasional'),
        ('FFF2CC', 'Tanggal milestone (◆)'),
    ]
    for k, (colr, lbl) in enumerate(legends):
        rr = lr + 1 + k // 3
        cc = 1 + (k % 3) * 5
        ws.cell(row=rr, column=cc).fill = fill(colr)
        ws.cell(row=rr, column=cc).border = BORDER
        ws.cell(row=rr, column=cc + 1, value=lbl).font = F_SMALL
    nr = lr + 4
    ws.cell(row=nr, column=1,
            value='Catatan: batang aktivitas digambar dari tanggal Mulai–Selesai (WORKDAY); angka ES/EF/LS/LF dihitung '
                  'dengan formula dari predecessor sesuai tipe FS/SS/FF dan lag. Mengubah durasi di kolom G akan '
                  'memperbarui ES/EF/LS/LF dan tanggal secara otomatis; menambah/mengubah predecessor berarti '
                  'menyesuaikan rumus kolom H/K/P agar konsisten dengan jaringan baru.').font = F_NOTE
    ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=16)
    ws.cell(row=nr, column=1).alignment = AL_LT
    ws.row_dimensions[nr].height = 30
    ws.sheet_view.zoomScale = 80
    setup_print(ws, 'landscape', area='A1:P59', title_rows='8:8')
    return ws


# ---------------------------------------------------------------- Hari Libur
def build_holidays(wb):
    ws = wb.create_sheet('Hari Libur')
    ws.sheet_properties.tabColor = 'BF8F00'
    title(ws, 'Kalender Kerja dan Hari Libur Proyek SipresMobile',
          'Kalender Senin–Jumat; hari Sabtu dan Minggu tidak dihitung. Isi kolom A untuk menambah/mengubah hari libur; '
          'seluruh jadwal, ES/EF, dan tanggal di sheet Gantt mengacu pada rentang bernama HariLibur (A4:A10).')
    header_row(ws, 3, ['Tanggal', 'Keterangan', 'Hari', 'Minggu terdampak'], 1, height=24)
    NAMA_HARI = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu']
    info = {
        dt.date(2027, 3, 8): ('Hari Suci Nyepi Tahun Baru Saka 1949', 'W6'),
        dt.date(2027, 3, 10): ('Hari Raya Idul Fitri 1448 H (hari pertama)', 'W6'),
        dt.date(2027, 3, 11): ('Hari Raya Idul Fitri 1448 H (hari kedua)', 'W6'),
        dt.date(2027, 3, 26): ('Wafat Yesus Kristus', 'W8'),
        dt.date(2027, 5, 6): ('Kenaikan Yesus Kristus', 'W14'),
        dt.date(2027, 5, 17): ('Hari Raya Idul Adha 1448 H', 'W16'),
        dt.date(2027, 5, 20): ('Hari Raya Waisak 2560 BE', 'W16'),
    }
    for i, d in enumerate(D.HOL):
        r = 4 + i
        c = data_cell(ws, r, 1, dt.datetime(d.year, d.month, d.day), align=AL_C, fmt='d mmm yyyy')
        data_cell(ws, r, 2, info.get(d, ('Hari libur nasional', ''))[0], align=AL_L)
        data_cell(ws, r, 3, NAMA_HARI[d.weekday()], align=AL_C)
        data_cell(ws, r, 4, info.get(d, ('', '–'))[1], align=AL_C)
    r_end = 4 + len(D.HOL) - 1
    # define name (rows 4..10)
    dn = DefinedName('HariLibur', attr_text=f"'Hari Libur'!$A$4:$A${r_end}")
    wb.defined_names.add(dn)
    r = r_end + 2
    section(ws, r, 'Rekap kalender 1 Februari–21 Mei 2027')
    r += 1
    rows = [
        ('Tanggal mulai proyek', dt.datetime(2027, 2, 1), 'd mmm yyyy'),
        ('Tanggal selesai proyek (M7)', dt.datetime(2027, 5, 21), 'd mmm yyyy'),
        ('Jumlah hari Senin–Jumat (16 pekan)', f'=NETWORKDAYS(B{r+1},B{r+2})', '0'),
        ('Jumlah hari libur pada rentang proyek', f'=B{r+3}-NETWORKDAYS(B{r+1},B{r+2},HariLibur)', '0'),
        ('Jumlah hari kerja efektif', f'=NETWORKDAYS(B{r+1},B{r+2},HariLibur)', '0'),
        ('Hari kerja per pekan', '5 hari (Senin–Jumat), dikurangi libur nasional', None),
    ]
    # perbaiki referensi rumus setelah baris final diketahui: B{r} adalah tanggal mulai, B{r+1} selesai
    rows = [
        ('Tanggal mulai proyek', dt.datetime(2027, 2, 1), 'd mmm yyyy'),
        ('Tanggal selesai proyek (M7)', dt.datetime(2027, 5, 21), 'd mmm yyyy'),
        ('Jumlah hari Senin–Jumat (16 pekan)', f'=NETWORKDAYS(B{r},B{r+1})', '0'),
        ('Jumlah hari libur pada rentang proyek', f'=B{r+2}-NETWORKDAYS(B{r},B{r+1},HariLibur)', '0'),
        ('Jumlah hari kerja efektif', f'=NETWORKDAYS(B{r},B{r+1},HariLibur)', '0'),
    ]
    for lbl, val, fmt in rows:
        data_cell(ws, r, 1, lbl, align=AL_L)
        c = data_cell(ws, r, 2, val, align=AL_C, fmt=fmt)
        if fmt == '0':
            c.font = F_BOLD
        r += 1
    notes = [
        'Tujuh hari libur nasional tahun 2027 pada periode proyek: 8 Maret (Nyepi), 10–11 Maret (Idul Fitri), '
        '26 Maret (Wafat Isa Almasih), 6 Mei (Kenaikan Isa Almasih), 17 Mei (Idul Adha), dan 20 Mei (Waisak). '
        'Total 80 hari Senin–Jumat dikurangi 7 hari libur = 73 hari kerja.',
        'Pekan yang kehilangan hari kerja: W6 (8, 10, 11 Maret → 2 hari kerja), W8 (26 Maret → 4 hari), '
        'W14 (6 Mei → 4 hari), dan W16 (17 dan 20 Mei → 3 hari).',
        'Sheet ini adalah sumber tunggal kalender. Rentang A4:A10 diberi nama HariLibur dan dipakai oleh fungsi '
        'WORKDAY/NETWORKDAYS serta conditional formatting di sheet Gantt dan Cost Baseline.',
    ]
    for t in notes:
        c = ws.cell(row=r, column=1, value=t)
        c.font = F_NOTE
        c.alignment = AL_LT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        ws.row_dimensions[r].height = 30
        r += 1
    set_widths(ws, {'A': 30, 'B': 46, 'C': 10, 'D': 16})
    ws.freeze_panes = 'A4'
    setup_print(ws, 'portrait')
    return ws




# ---------------------------------------------------------------- Dependensi
def build_dependensi(wb):
    ws = wb.create_sheet('Dependensi')
    ws.sheet_properties.tabColor = '5B9BD5'
    title(ws, 'Daftar Dependensi Aktivitas (PDM) — Proyek SipresMobile',
          '66 dependensi antarnode: FS (Finish-to-Start), SS (Start-to-Start), FF (Finish-to-Finish), '
          'dengan lag dan sifat Mandatory/Discretionary. Rujukan: Dokumen 1 Tabel 1.3.')
    hdr_row = 9
    first = 10
    last = first + len(D.DEPS) - 1
    # ringkasan (pasangan label-nilai)
    items_left = [
        ('Total dependensi', f'=COUNTA(A{first}:A{last})'),
        ('Mandatory', f'=COUNTIF(F{first}:F{last},"Mandatory")'),
        ('Discretionary', f'=COUNTIF(F{first}:F{last},"Discretionary")'),
        ('External', f'=COUNTIF(F{first}:F{last},"External")'),
    ]
    items_right = [
        ('Tipe FS', f'=COUNTIF(D{first}:D{last},"FS")'),
        ('Tipe SS', f'=COUNTIF(D{first}:D{last},"SS")'),
        ('Tipe FF', f'=COUNTIF(D{first}:D{last},"FF")'),
        ('Berlag (lag > 0)', f'=COUNTIF(E{first}:E{last},">0")'),
    ]
    for i, ((l1, f1), (l2, f2)) in enumerate(zip(items_left, items_right)):
        rr = 4 + i
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=2)
        c = ws.cell(row=rr, column=1, value=l1); c.font = F_BOLD; c.alignment = AL_L
        data_cell(ws, rr, 3, f1, font=F_BOLD, align=AL_C)
        ws.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=5)
        c = ws.cell(row=rr, column=4, value=l2); c.font = F_BOLD; c.alignment = AL_L
        data_cell(ws, rr, 6, f2, font=F_BOLD, align=AL_C)
        ws.row_dimensions[rr].height = 18

    header_row(ws, hdr_row, ['No', 'Predecessor', 'Successor', 'Tipe', 'Lag (hari)', 'Sifat',
                             'Bentuk', 'Keterangan'], 1, height=24)
    for i, (p, sx, t, lag, nat) in enumerate(D.DEPS):
        r = first + i
        bentuk = t + (f'+{lag}' if lag else '')
        if t == 'FS':
            ket = f'{sx} mulai setelah {p} selesai' + (f' + {lag} hari' if lag else '')
        elif t == 'SS':
            ket = f'{sx} mulai setelah {p} mulai' + (f' + {lag} hari' if lag else '')
        elif t == 'FF':
            ket = f'{sx} selesai bersamaan dengan {p} selesai' + (f' + {lag} hari' if lag else '')
        else:
            ket = f'{sx} selesai setelah {p} mulai' + (f' + {lag} hari' if lag else '')
        data_cell(ws, r, 1, i + 1, align=AL_C)
        data_cell(ws, r, 2, p, align=AL_C, font=F_BOLD)
        data_cell(ws, r, 3, sx, align=AL_C, font=F_BOLD)
        data_cell(ws, r, 4, t, align=AL_C)
        data_cell(ws, r, 5, lag, align=AL_C)
        data_cell(ws, r, 6, nat, align=AL_C)
        data_cell(ws, r, 7, bentuk, align=AL_C)
        data_cell(ws, r, 8, ket, align=AL_L)
    ws.auto_filter.ref = f'A{hdr_row}:H{last}'
    ws.freeze_panes = f'A{first}'
    set_widths(ws, {'A': 6, 'B': 13, 'C': 13, 'D': 8, 'E': 10, 'F': 15, 'G': 10, 'H': 54})
    note_row = last + 2
    note(ws, note_row, 'Tipe dependensi: FS = Finish-to-Start; SS = Start-to-Start; FF = Finish-to-Finish. '
                       'Lag positif berarti penerus tertunda sejumlah hari kerja setelah predecessor memenuhi syarat. '
                       'Dependensi Mandatory tidak boleh diubah tanpa persetujuan sponsor; Discretionary dapat '
                       'diubah melalui fast tracking (Dokumen 8).', ncols=8)
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=8)
    setup_print(ws, 'portrait', title_rows='9:9')
    return ws


# ---------------------------------------------------------------- Aktivitas
def build_aktivitas(wb):
    ws = wb.create_sheet('Aktivitas')
    ws.sheet_properties.tabColor = '5B9BD5'
    title(ws, 'Daftar Aktivitas, PERT, Atribut Jadwal, Jam, dan Biaya — Proyek SipresMobile',
          '36 aktivitas A01–A36; durasi baseline, estimasi tiga titik PERT, ES/EF/LS/LF/TF/FF, komposisi jam per '
          'peran, biaya SDM, biaya non-SDM, dan total biaya. Rujukan: Dokumen 1–7 Tugas 2.')
    hdr = 6
    first = 7
    last = first + len(D.ACTS) - 1
    headers = ['ID', 'Kode WBS', 'Nama aktivitas', 'PIC', 'Durasi (hk)', 'O', 'M', 'P', 'TE', 'σ',
               'ES', 'EF', 'LS', 'LF', 'TF', 'FF', 'Kritis', 'Predecessor', 'Jam PM', 'Jam A', 'Jam B',
               'Jam C', 'Jam UX', 'Total jam', 'Biaya SDM (Rp)', 'Non-SDM (Rp)', 'Total biaya (Rp)']
    header_row(ws, hdr, headers, 1, height=32)
    for i, a in enumerate(D.ACTS):
        aid = a[0]
        r = first + i
        p = D.PERT[aid]
        roles = {x: 0.0 for x in D.RES}
        sup = dict(a[6])
        roles[a[3]] = a[4] - sum(sup.values())
        for k, v in sup.items():
            roles[k] += v
        sdm = D.activity_sdm_cost(aid)
        non = D.NONSDM.get(aid, 0)
        data_cell(ws, r, 1, aid, align=AL_C, font=F_BOLD)
        data_cell(ws, r, 2, a[1], align=AL_C)
        data_cell(ws, r, 3, a[2], align=AL_L)
        data_cell(ws, r, 4, a[3], align=AL_C)
        data_cell(ws, r, 5, int(D.DUR[aid]), align=AL_C)
        data_cell(ws, r, 6, p['O'], align=AL_C)
        data_cell(ws, r, 7, p['M'], align=AL_C)
        data_cell(ws, r, 8, p['P'], align=AL_C)
        data_cell(ws, r, 9, f'=ROUND((F{r}+4*G{r}+H{r})/6,4)', align=AL_C, fmt='0.0000')
        data_cell(ws, r, 10, f'=ROUND((H{r}-F{r})/6,4)', align=AL_C, fmt='0.0000')
        data_cell(ws, r, 11, D.ES[aid], align=AL_C)
        data_cell(ws, r, 12, D.EF[aid], align=AL_C)
        data_cell(ws, r, 13, D.LS[aid], align=AL_C)
        data_cell(ws, r, 14, D.LF[aid], align=AL_C)
        data_cell(ws, r, 15, D.TF[aid], align=AL_C)
        data_cell(ws, r, 16, D.FF[aid], align=AL_C)
        data_cell(ws, r, 17, f'=IF(O{r}=0,"Ya","Tidak")', align=AL_C)
        data_cell(ws, r, 18, pred_text(aid), align=AL_L, font=F_SMALL)
        for k, role in enumerate(['PM', 'A', 'B', 'C', 'UX']):
            data_cell(ws, r, 19 + k, roles[role], align=AL_C, fmt='0.##')
        data_cell(ws, r, 24, f'=SUM(S{r}:W{r})', align=AL_C, fmt='0.##')
        data_cell(ws, r, 25, sdm, align=AL_R, fmt='#,##0')
        data_cell(ws, r, 26, non, align=AL_R, fmt='#,##0')
        data_cell(ws, r, 27, f'=Y{r}+Z{r}', align=AL_R, fmt='#,##0')
    # total
    tr = last + 1
    data_cell(ws, tr, 1, 'Total', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    for c in range(2, 6):
        data_cell(ws, tr, c, '', fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 6, f'=SUM(F{first}:F{last})', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 7, f'=SUM(G{first}:G{last})', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 8, f'=SUM(H{first}:H{last})', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 9, '', fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 10, '', fill_obj=TOTAL_FILL)
    for c in range(11, 24):
        data_cell(ws, tr, c, '', fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 24, f'=SUM(X{first}:X{last})', font=F_BOLD, align=AL_C, fmt='0.##', fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 25, f'=SUM(Y{first}:Y{last})', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 26, f'=SUM(Z{first}:Z{last})', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    data_cell(ws, tr, 27, f'=SUM(AA{first}:AA{last})', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    ws.auto_filter.ref = f'A{hdr}:AA{last}'
    ws.freeze_panes = f'D{first}'
    widths = {'A': 5.5, 'B': 7.5, 'C': 42, 'D': 6.5, 'E': 7.5, 'F': 5, 'G': 5, 'H': 5, 'I': 7.5, 'J': 7,
              'K': 5, 'L': 5, 'M': 5, 'N': 5, 'O': 5, 'P': 5, 'Q': 7, 'R': 22, 'S': 6.5, 'T': 6.5,
              'U': 6.5, 'V': 6.5, 'W': 6.5, 'X': 8, 'Y': 12, 'Z': 12, 'AA': 13}
    set_widths(ws, widths)
    # blok PERT dan probabilitas (pakai merge agar terbaca)
    def mrow(row, c1, c2, value, *, font=None, align=None, fmt=None, fill_obj=None, border=True):
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        for cc in range(c1, c2 + 1):
            ws.cell(row=row, column=cc).border = BORDER if border else None
            if fill_obj:
                ws.cell(row=row, column=cc).fill = fill_obj
        c = ws.cell(row=row, column=c1, value=value)
        c.font = font or F_BODY
        c.alignment = align or AL_L
        if fmt:
            c.number_format = fmt
        return c

    r0 = tr + 3
    ws.row_breaks.append(Break(id=r0 - 1))
    mrow(r0, 1, 8, 'Ringkasan PERT dan probabilitas selesai pada tanggal target (M7)', font=F_SEC,
         align=AL_L, border=False)
    ws.row_dimensions[r0].height = 20
    lab = [
        ('Durasi harapan proyek (TE jalur penggerak)', D.PROJ_TE, '0.0'),
        ('Sigma jalur utama (13 node pada jalur penggerak)', round(D.DRIVE_SIGMA, 4), '0.0000'),
        ('Sigma 23 aktivitas kritis (konservatif)', round(D.ALL_SIGMA, 4), '0.0000'),
    ]
    for i, (txt, val, fmt) in enumerate(lab):
        rr = r0 + 1 + i
        mrow(rr, 1, 3, txt, font=F_BOLD, align=AL_L, border=False)
        data_cell(ws, rr, 4, val, font=F_BOLD, align=AL_C, fmt=fmt, border=None)
        mrow(rr, 5, 7, 'hari kerja', align=AL_L, font=F_SMALL, border=False)
        ws.row_dimensions[rr].height = 18

    r1 = r0 + 5
    spans = [(1, 2, 'Target selesai (hari kerja)'), (3, 3, 'Tanggal target'), (4, 5, 'Z jalur utama'),
             (6, 7, 'Probabilitas jalur utama'), (8, 10, 'Z konservatif'), (11, 13, 'Probabilitas konservatif')]
    for c1, c2, txt in spans:
        mrow(r1, c1, c2, txt, font=F_HDR, align=AL_C, fill_obj=HEADER_FILL)
    ws.row_dimensions[r1].height = 32
    targets = [71, 72, 73, 74, 78]
    for i, k in enumerate(targets):
        rr = r1 + 1 + i
        z1, p1 = D.PROB[k]
        z2, p2 = D.PROB_ALL[k]
        mrow(rr, 1, 2, k, font=F_BOLD, align=AL_C)
        mrow(rr, 3, 3, dt.datetime.combine(D.WD[k - 1], dt.time()), align=AL_C, fmt='d mmm yyyy')
        mrow(rr, 4, 5, round(z1, 4), align=AL_C, fmt='0.0000')
        mrow(rr, 6, 7, p1, align=AL_C, fmt='0.0%')
        mrow(rr, 8, 10, round(z2, 4), align=AL_C, fmt='0.0000')
        mrow(rr, 11, 13, p2, align=AL_C, fmt='0.0%')
    note_row = r1 + len(targets) + 2
    note(ws, note_row, 'TE = (O + 4M + P)/6; σ = (P − O)/6. Probabilitas = Φ((target − TE)/σ). Baseline M7 = 73 hari '
                       'kerja (21 Mei 2027), TE = 71 hari: probabilitas 90,5% dengan σ jalur utama 1,5275 dan 83,5% '
                       'dengan σ konservatif 23 aktivitas kritis 2,0548. Rincian O/M/P ada di Dokumen 3.')
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=13)
    setup_print(ws, 'landscape')
    return ws


# ---------------------------------------------------------------- Resource Plan
def build_resource(wb):
    ws = wb.create_sheet('Resource Plan')
    ws.sheet_properties.tabColor = '548235'
    title(ws, 'Resource Plan — Proyek SipresMobile',
          'RBS, kapasitas dan utilisasi peran, beban mingguan sebelum dan sesudah leveling, serta ringkasan aksi '
          'leveling. Rujukan: Dokumen 6 Tugas 2.')
    before = D.before_loads()
    after = D.weekly_loads(True)
    set_widths(ws, {'A': 20, 'S': 8.5, 'T': 8.5, 'U': 10.5, 'V': 10.5})
    for j in range(2, 19):
        ws.column_dimensions[get_column_letter(j)].width = 7.2

    # ---- A. kapasitas & utilisasi
    section(ws, 4, 'A. Kapasitas peran dan utilisasi (16 pekan, 1.184 jam)')
    hdr = 5
    # header with merges
    ws.merge_cells('B5:C5')
    ws.merge_cells('J5:K5')
    labels = {'A': 'Peran', 'B': 'Nama peran', 'D': 'Kapasitas', 'E': 'Total jam',
              'F': 'Rata-rata', 'G': 'Utilisasi', 'H': 'Puncak sebelum',
              'I': 'Puncak sesudah', 'J': 'Status'}
    F_HDR_S = Font(name='Arial', size=7.6, bold=True, color='1F1F1F')
    for col, txt in labels.items():
        c = ws[f'{col}{hdr}']
        c.value = txt
        c.font = F_HDR_S; c.fill = HEADER_FILL; c.alignment = AL_C; c.border = BORDER
    for col in ['C', 'K']:
        c = ws[f'{col}{hdr}']
        c.fill = HEADER_FILL; c.border = BORDER
    ws.row_dimensions[hdr].height = 30
    for i, role in enumerate(D.RES):
        r = 6 + i
        data_cell(ws, r, 1, role, align=AL_C, font=F_BOLD)
        data_cell(ws, r, 2, D.RES_NAME[role], align=AL_L, font=F_SMALL)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws.cell(row=r, column=3).border = BORDER
        data_cell(ws, r, 4, D.CAP[role], align=AL_C)
        data_cell(ws, r, 5, D.ROLE_HOURS[role], align=AL_C, fmt='0')
        data_cell(ws, r, 6, f'=E{r}/16', align=AL_C, fmt='0.0')
        data_cell(ws, r, 7, f'=E{r}/(D{r}*16)', align=AL_C, fmt='0.0%')
        data_cell(ws, r, 8, f'=MAX(B{15+i}:R{15+i})', align=AL_C, fmt='0.0')
        data_cell(ws, r, 9, f'=MAX(B{25+i}:R{25+i})', align=AL_C, fmt='0.0')
        data_cell(ws, r, 10, f'=IF(G{r}<=1,"Di bawah kapasitas","Melebihi kapasitas")', align=AL_L, font=F_SMALL)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        ws.cell(row=r, column=11).border = BORDER
    r = 11
    data_cell(ws, r, 1, 'Total', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, r, 2, '5 peran internal', font=F_BOLD, align=AL_L, fill_obj=TOTAL_FILL)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.cell(row=r, column=3).border = BORDER; ws.cell(row=r, column=3).fill = TOTAL_FILL
    data_cell(ws, r, 4, '=SUM(D6:D10)', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, r, 5, '=SUM(E6:E10)', font=F_BOLD, align=AL_C, fmt='0', fill_obj=TOTAL_FILL)
    data_cell(ws, r, 6, '=E11/16', font=F_BOLD, align=AL_C, fmt='0.0', fill_obj=TOTAL_FILL)
    data_cell(ws, r, 7, '=E11/(D11*16)', font=F_BOLD, align=AL_C, fmt='0.0%', fill_obj=TOTAL_FILL)
    data_cell(ws, r, 8, '=MAX(H6:H10)', font=F_BOLD, align=AL_C, fmt='0.0', fill_obj=TOTAL_FILL)
    data_cell(ws, r, 9, '=MAX(I6:I10)', font=F_BOLD, align=AL_C, fmt='0.0', fill_obj=TOTAL_FILL)
    data_cell(ws, r, 10, 'Kapasitas total 168 jam/pekan', font=F_BOLD, align=AL_L, fill_obj=TOTAL_FILL)
    ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
    ws.cell(row=r, column=11).border = BORDER; ws.cell(row=r, column=11).fill = TOTAL_FILL
    ws.row_dimensions[11].height = 24

    # ---- weekly table builder
    def weekly_table(top_sec, hdr_row, first_row, data, cap_row_letter='S'):
        section(ws, top_sec, 'B. Beban mingguan SEBELUM leveling (jam/pekan)' if first_row == 15 else
                'C. Beban mingguan SESUDAH leveling (jam/pekan)')
        hdrs = ['Peran'] + [f'W{w}' for w in range(1, 18)] + ['Kapasitas', 'Puncak', 'Pekan > kapasitas']
        for j, h in enumerate(hdrs):
            c = ws.cell(row=hdr_row, column=1 + j, value=h)
            c.font = F_HDR; c.fill = HEADER_FILL; c.alignment = AL_C; c.border = BORDER
        ws.row_dimensions[hdr_row].height = 22
        for i, role in enumerate(D.RES):
            r = first_row + i
            data_cell(ws, r, 1, role, align=AL_C, font=F_BOLD)
            for w in range(1, 18):
                data_cell(ws, r, 1 + w, round(data[role][w], 2), align=AL_C, fmt='0.0')
            data_cell(ws, r, 19, D.CAP[role], align=AL_C, fmt='0')
            data_cell(ws, r, 20, f'=MAX(B{r}:R{r})', align=AL_C, fmt='0.0')
            data_cell(ws, r, 21, f'=COUNTIF(B{r}:R{r},">"&S{r})', align=AL_C, font=F_BOLD)
        cnt = first_row + 5
        data_cell(ws, cnt, 1, 'Peran melebihi kapasitas', font=F_BOLD, align=AL_L, fill_obj=TOTAL_FILL)
        for w in range(1, 18):
            cl = get_column_letter(1 + w)
            data_cell(ws, cnt, 1 + w,
                      f'=SUMPRODUCT(--({cl}{first_row}:{cl}{first_row+4}>$S${first_row}:$S${first_row+4}))',
                      font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
        data_cell(ws, cnt, 19, '—', align=AL_C, fill_obj=TOTAL_FILL)
        data_cell(ws, cnt, 20, f'=SUM(T{first_row}:T{first_row+4})', font=F_BOLD, align=AL_C, fmt='0', fill_obj=TOTAL_FILL)
        data_cell(ws, cnt, 21, f'=SUM(U{first_row}:U{first_row+4})', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
        tot = first_row + 6
        data_cell(ws, tot, 1, 'Total beban (jam/pekan)', font=F_BOLD, align=AL_L, fill_obj=TOTAL_FILL)
        for w in range(1, 18):
            cl = get_column_letter(1 + w)
            data_cell(ws, tot, 1 + w, f'=SUM({cl}{first_row}:{cl}{first_row+4})', font=F_BOLD,
                      align=AL_C, fmt='0.0', fill_obj=TOTAL_FILL)
        for c in range(19, 22):
            data_cell(ws, tot, c, '', fill_obj=TOTAL_FILL)
        return first_row, cnt, tot

    b_first, b_cnt, b_tot = weekly_table(13, 14, 15, before)
    # CF before
    ws.conditional_formatting.add(f'B{b_first}:R{b_first+4}', FormulaRule(
        formula=[f'B{b_first}>$S{b_first}'], fill=fill('FCE4D6'), font=Font(name='Arial', size=9, bold=True, color='C00000')))
    ws.conditional_formatting.add(f'B{b_cnt}:R{b_cnt}', FormulaRule(
        formula=[f'B{b_cnt}>0'], fill=fill('F8CBAD'), font=Font(name='Arial', size=9, bold=True, color='C00000')))
    ws.row_dimensions[b_cnt].height = 30

    a_first, a_cnt, a_tot = weekly_table(23, 24, 25, after)
    ws.conditional_formatting.add(f'B{a_first}:R{a_first+4}', FormulaRule(
        formula=[f'B{a_first}>$S{a_first}'], fill=fill('FCE4D6'), font=Font(name='Arial', size=9, bold=True, color='C00000')))
    ws.conditional_formatting.add(f'B{a_cnt}:R{a_cnt}', FormulaRule(
        formula=[f'B{a_cnt}>0'], fill=fill('F8CBAD'), font=Font(name='Arial', size=9, bold=True, color='C00000')))
    ws.row_dimensions[a_cnt].height = 30

    notes = [
        'Sebelum leveling: total beban per peran PM 268 jam; A 344; B 292; C 224; UX 56 (usaha Tugas 1). '
        'Terdapat 9 pekan-peran di atas kapasitas: PM W12 (39,5) dan W15 (55,9); A W3 (36,0), W4 (60,0), W5 (48,0), '
        'W7 (36,8); B W11 (47,0) dan W12 (37,8); C W10 (37,7); UX tidak pernah melebihi 28 jam/pekan.',
        'Sesudah leveling: PM 192 jam; A 336; B 296; C 304; UX 56 (total tetap 1.184 jam). Puncak beban PM 34,3; '
        'A 33,3; B 34,3; C 32,0; UX 28,0 jam/pekan — seluruhnya di bawah kapasitas 35 (PM/A/B/C) dan 28 (UX). '
        'Tidak ada pekan-peran yang melebihi kapasitas; M1–M7 tidak bergeser.',
    ]
    for t in notes:
        c = ws.cell(row=a_tot + 2 + notes.index(t), column=1, value=t)
        c.font = F_NOTE; c.alignment = AL_LT
        ws.merge_cells(start_row=a_tot + 2 + notes.index(t), start_column=1,
                       end_row=a_tot + 2 + notes.index(t), end_column=21)
        ws.row_dimensions[a_tot + 2 + notes.index(t)].height = 32

    # ---- D. leveling actions
    r0 = a_tot + 5
    section(ws, r0, 'D. Ringkasan aksi leveling (Dokumen 6 Tabel 6.7)')
    r0 += 1
    c = ws.cell(row=r0, column=1, value='Kode')
    c.font = F_HDR; c.fill = HEADER_FILL; c.alignment = AL_C; c.border = BORDER
    ws.merge_cells(start_row=r0, start_column=2, end_row=r0, end_column=21)
    c = ws.cell(row=r0, column=2, value='Aksi leveling dan dampaknya')
    c.font = F_HDR; c.fill = HEADER_FILL; c.alignment = AL_C; c.border = BORDER
    for j in range(3, 22):
        ws.cell(row=r0, column=j).border = BORDER; ws.cell(row=r0, column=j).fill = HEADER_FILL
    LEVEL = [
        ('L1', 'Reassign A11 (1.3.2) A→B: beban A W11–W12 turun; B mengerjakan autentikasi SSO/device binding sesuai keahlian.'),
        ('L2', 'Reassign A15 (1.3.6) A→C: A turun 36 jam pada puncak backend; C mengerjakan API laporan dan ekspor.'),
        ('L3', 'Reassign A26 (1.5.4) C→A: beban C W13–W14 turun; A mengerjakan laporan dan monitoring real-time.'),
        ('L4', 'Reassign A29 (1.6.3) B→C: menghindari B 47 jam pada W11; C menjalankan uji lapangan akurasi GPS.'),
        ('L5', 'Reassign A33 (1.7.2) PM→C: PM terbebas dari 32 jam pelatihan; C menyusun materi dan melatih dosen/admin.'),
        ('L6', 'Reassign A36 (1.7.5) PM→A: puncak PM W12–W16 turun; A menyerahkan dokumentasi teknis dan berita acara.'),
        ('L7', 'Dukungan C 12 jam pada A04 (1.1.4): PM 4 jam + C 12 jam; total usaha A04 tetap 16 jam, A04 tetap kritis.'),
        ('L8', 'Perataan A03 LOE 32 jam sepanjang 71 hari: beban PM hanya ±2,25 jam/pekan, bukan 32 jam dalam satu pekan.'),
        ('L9', 'Koreksi durasi A20 8→7 hari dan A35 15→10 hari: usaha tetap 48 jam; A20 dan A35 tetap kritis; M7 tetap.'),
        ('L10', 'Pergeseran aktivitas non-kritis dalam float (A02, A12–A16, A23–A25, A27, A34) untuk meratakan beban mingguan tanpa menunda M7.'),
    ]
    for i, (kode, txt) in enumerate(LEVEL):
        rr = r0 + 1 + i
        data_cell(ws, rr, 1, kode, align=AL_C, font=F_BOLD)
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=21)
        c = ws.cell(row=rr, column=2, value=txt)
        c.font = F_SMALL; c.alignment = AL_L
        c.border = BORDER
        for j in range(3, 22):
            ws.cell(row=rr, column=j).border = BORDER
        ws.row_dimensions[rr].height = 24
    ws.freeze_panes = 'B6'
    ws.sheet_view.showGridLines = False
    setup_print(ws, 'landscape')
    return ws


# ---------------------------------------------------------------- Cost Baseline
def build_cost(wb):
    ws = wb.create_sheet('Cost Baseline')
    ws.sheet_properties.tabColor = 'BF8F00'
    title(ws, 'Cost Baseline — Proyek SipresMobile',
          'Estimasi biaya bottom-up: biaya SDM (jam × tarif), biaya non-SDM per kategori Charter, contingency reserve '
          '4%, cost baseline, rekonsiliasi dengan anggaran Charter Rp24.500.000, dan distribusi biaya mingguan. '
          'Rujukan: Dokumen 7 Tugas 2.')
    set_widths(ws, {'A': 12, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 10.5, 'H': 14, 'I': 2.5})
    ws.sheet_view.showGridLines = False

    def merged(row, c1, c2, value, *, font=None, align=None, fill_obj=None, fmt=None, border=True):
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
        c = ws.cell(row=row, column=c1, value=value)
        c.font = font or F_BODY
        c.alignment = align or AL_C
        if fmt:
            c.number_format = fmt
        if fill_obj:
            c.fill = fill_obj
        for cc in range(c1, c2 + 1):
            ws.cell(row=row, column=cc).border = BORDER if border else None
            if fill_obj:
                ws.cell(row=row, column=cc).fill = fill_obj
        return c

    # A. SDM
    section(ws, 4, 'A. Biaya SDM per peran (jam × tarif)')
    hdr = 5
    merged(hdr, 2, 3, 'Nama peran', font=F_HDR, fill_obj=HEADER_FILL)
    merged(hdr, 7, 8, 'Proporsi', font=F_HDR, fill_obj=HEADER_FILL)
    for col, txt in [(1, 'Peran'), (4, 'Jam'), (5, 'Tarif (Rp/jam)'), (6, 'Biaya SDM (Rp)')]:
        c = ws.cell(row=hdr, column=col, value=txt)
        c.font = F_HDR; c.fill = HEADER_FILL; c.alignment = AL_C; c.border = BORDER
    ws.row_dimensions[hdr].height = 26
    for i, role in enumerate(D.RES):
        r = 6 + i
        data_cell(ws, r, 1, role, align=AL_C, font=F_BOLD)
        merged(r, 2, 3, D.RES_NAME[role], align=AL_L, font=F_SMALL)
        data_cell(ws, r, 4, D.ROLE_HOURS[role], align=AL_C, fmt='0')
        data_cell(ws, r, 5, D.RATE[role], align=AL_R, fmt='#,##0')
        data_cell(ws, r, 6, f'=D{r}*E{r}', align=AL_R, fmt='#,##0')
        merged(r, 7, 8, f'=F{r}/$F$11', align=AL_C, fmt='0.00%')
        ws.row_dimensions[r].height = 20
    r = 11
    data_cell(ws, r, 1, 'Total', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    merged(r, 2, 3, 'Total biaya SDM', font=F_BOLD, align=AL_L, fill_obj=TOTAL_FILL)
    data_cell(ws, r, 4, '=SUM(D6:D10)', font=F_BOLD, align=AL_C, fmt='0', fill_obj=TOTAL_FILL)
    data_cell(ws, r, 5, '—', align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, r, 6, '=SUM(F6:F10)', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    merged(r, 7, 8, '=F11/$F$11', font=F_BOLD, align=AL_C, fmt='0.00%', fill_obj=TOTAL_FILL)

    # B. non-SDM
    section(ws, 13, 'B. Biaya non-SDM per kategori anggaran Charter')
    hdr = 14
    merged(hdr, 2, 3, 'Kategori biaya', font=F_HDR, fill_obj=HEADER_FILL)
    merged(hdr, 4, 5, 'Aktivitas terkait', font=F_HDR, fill_obj=HEADER_FILL)
    merged(hdr, 7, 8, 'Proporsi', font=F_HDR, fill_obj=HEADER_FILL)
    for col, txt in [(1, 'No'), (6, 'Jumlah (Rp)')]:
        c = ws.cell(row=hdr, column=col, value=txt)
        c.font = F_HDR; c.fill = HEADER_FILL; c.alignment = AL_C; c.border = BORDER
    ws.row_dimensions[hdr].height = 24
    CAT_SHORT = {
        'Infrastruktur cloud dan penyimpanan 6 bulan': 'Cloud dan penyimpanan 6 bulan',
        'Lisensi dan tools': 'Lisensi dan tools',
        'Domain, SSL, akun Play Store, dan sertifikat': 'Domain, SSL, akun Play Store, sertifikat',
        'Uji keamanan pihak ketiga (ringan)': 'Uji keamanan pihak ketiga (ringan)',
        'Pelatihan, dokumentasi, dan sosialisasi': 'Pelatihan, dokumentasi, sosialisasi',
    }
    for i, (cat, alloc) in enumerate(D.NONSDM_CAT.items()):
        r = 15 + i
        val = sum(alloc.values())
        data_cell(ws, r, 1, i + 1, align=AL_C)
        merged(r, 2, 3, CAT_SHORT.get(cat, cat), align=AL_L, font=F_SMALL)
        merged(r, 4, 5, ', '.join(alloc.keys()), align=AL_L, font=F_SMALL)
        data_cell(ws, r, 6, val, align=AL_R, fmt='#,##0')
        merged(r, 7, 8, f'=F{r}/$F$20', align=AL_C, fmt='0.00%')
        ws.row_dimensions[r].height = 32
    r = 20
    data_cell(ws, r, 1, 'Total', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    merged(r, 2, 5, 'Total biaya non-SDM', font=F_BOLD, align=AL_L, fill_obj=TOTAL_FILL)
    data_cell(ws, r, 6, f'=SUM(F15:F19)', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    merged(r, 7, 8, '=F20/$F$20', font=F_BOLD, align=AL_C, fmt='0.00%', fill_obj=TOTAL_FILL)

    # C. ringkasan
    section(ws, 22, 'C. Perhitungan contingency reserve dan cost baseline')
    hdr = 23
    merged(hdr, 1, 2, 'Komponen', font=F_HDR, fill_obj=HEADER_FILL)
    merged(hdr, 3, 4, 'Nilai', font=F_HDR, fill_obj=HEADER_FILL)
    merged(hdr, 5, 8, 'Dasar / rumus', font=F_HDR, fill_obj=HEADER_FILL)
    ws.row_dimensions[hdr].height = 22
    rows = [
        ('A. Biaya SDM', '=F11', '#,##0', 'Tabel A: Σ jam × tarif per peran'),
        ('B. Biaya non-SDM', '=F20', '#,##0', 'Tabel B: 5 kategori anggaran Charter'),
        ('C. Biaya langsung (A + B)', '=C24+C25', '#,##0', 'Biaya langsung proyek'),
        ('D. Tarif contingency reserve', 0.04, '0.00%', 'Heuristik sementara Tugas 2'),
        ('E. Contingency reserve (C × D)', '=ROUND(C26*C27,0)', '#,##0', '4% × biaya langsung'),
        ('F. Cost baseline (C + E)', '=C26+C28', '#,##0', 'Anggaran yang dikendalikan PM'),
        ('G. Anggaran Charter Tugas 1', 24500000, '#,##0', 'Plafon disetujui sponsor'),
        ('H. Management reserve (G − F)', '=C30-C29', '#,##0', 'Selisih; kewenangan sponsor'),
        ('I. Total anggaran (F + H)', '=C29+C31', '#,##0', 'Total terotorisasi; sama dengan angka Charter'),
    ]
    for i, (lbl, val, fmt, dasar) in enumerate(rows):
        r = 24 + i
        bold = lbl.startswith(('C.', 'F.', 'I.'))
        data_cell(ws, r, 1, '', border=BORDER)
        merged(r, 1, 2, lbl, font=F_BOLD if bold else F_BODY, align=AL_L)
        merged(r, 3, 4, val, font=F_BOLD if bold else F_BODY, align=AL_C, fmt=fmt)
        merged(r, 5, 8, dasar, align=AL_L, font=F_SMALL)
        if lbl.startswith('F.'):
            for cc in range(1, 9):
                ws.cell(row=r, column=cc).fill = NOTE_FILL

    # D. weekly
    section(ws, 34, 'D. Distribusi biaya baseline mingguan, kumulatif, dan plafon Charter (W1–W16)')
    hdr = 35
    hdrs = ['Pekan', 'Tanggal (Senin)', 'Biaya langsung (Rp)', 'Contingency 4% (Rp)', 'Biaya baseline (Rp)',
            'Kumulatif (Rp)', 'Kumulatif (%)', 'Plafon Charter (Rp)']
    header_row(ws, hdr, hdrs, 1, height=30)
    first = 36
    last = first + 15
    tot = last + 1
    for i, w in enumerate(range(1, 17)):
        r = first + i
        data_cell(ws, r, 1, f'W{w}', align=AL_C, font=F_BOLD)
        data_cell(ws, r, 2, dt.datetime.combine(D.WEEKS[i][1], dt.time()), align=AL_C, fmt='d mmm yyyy')
        data_cell(ws, r, 3, D.WEEKLY_DIRECT[w], align=AL_R, fmt='#,##0')
        if w < 16:
            data_cell(ws, r, 5, f'=ROUND(C{r}*(1+$C$27),0)', align=AL_R, fmt='#,##0')
        else:
            data_cell(ws, r, 5, f'=$C$29-SUM(E{first}:E{last-1})', align=AL_R, fmt='#,##0')
        data_cell(ws, r, 4, f'=ROUND(E{r}-C{r},0)', align=AL_R, fmt='#,##0')
        data_cell(ws, r, 6, f'=E{r}' if i == 0 else f'=F{r-1}+E{r}', align=AL_R, fmt='#,##0')
        data_cell(ws, r, 7, f'=F{r}/$C$29', align=AL_C, fmt='0.00%')
        data_cell(ws, r, 8, '=$C$30', align=AL_R, fmt='#,##0')
    data_cell(ws, tot, 1, 'Total', font=F_BOLD, align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 2, '—', align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 3, f'=SUM(C{first}:C{last})', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 4, f'=SUM(D{first}:D{last})', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 5, f'=SUM(E{first}:E{last})', font=F_BOLD, align=AL_R, fmt='#,##0', fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 6, '—', align=AL_C, fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 7, f'=F{last}/$C$29', font=F_BOLD, align=AL_C, fmt='0.00%', fill_obj=TOTAL_FILL)
    data_cell(ws, tot, 8, '—', align=AL_C, fill_obj=TOTAL_FILL)

    # line chart
    ch = LineChart()
    ch.title = 'Kurva S: Kumulatif Cost Baseline vs Plafon Charter'
    ch.y_axis.title = 'Rupiah'
    ch.x_axis.title = 'Pekan'
    ch.height = 9.2
    ch.width = 20.0
    chart_data = Reference(ws, min_col=6, max_col=6, min_row=35, max_row=last)
    cats = Reference(ws, min_col=1, min_row=first, max_row=last)
    ch.add_data(chart_data, titles_from_data=True)
    ch.add_data(Reference(ws, min_col=8, min_row=35, max_row=last), titles_from_data=True)
    ch.set_categories(cats)
    ch.series[0].graphicalProperties.line.width = 26000
    ch.series[0].graphicalProperties.line.solidFill = '17365D'
    ch.series[1].graphicalProperties.line.solidFill = 'C00000'
    ch.series[1].graphicalProperties.line.dashStyle = 'dash'
    ch.y_axis.numFmt = '#,##0'
    ch.y_axis.scaling.min = 0
    ch.y_axis.scaling.max = 28000000

    # E. notes
    r0 = tot + 2
    section(ws, r0, 'E. Rekonsiliasi, asumsi, dan catatan pembulatan')
    notes = [
        'Rekonsiliasi Charter: honor SDM Rp12.000.000 dan biaya non-SDM Rp11.500.000 sama dengan Tugas 1; biaya langsung '
        'Rp23.500.000. Kontingensi Charter Rp1.000.000 direkonsiliasi menjadi contingency reserve Rp940.000 '
        '(4% × Rp23.500.000) ditambah management reserve Rp60.000. Total anggaran tetap Rp24.500.000; cost baseline '
        'Rp24.440.000.',
        'Asumsi: tarif honor tetap per jam (PM Rp10.500; A Rp11.500; B dan C Rp9.500; UX Rp7.500); biaya non-SDM '
        'mencakup cloud 6 bulan, lisensi/tools, domain/SSL/Play Store/sertifikat, uji keamanan ringan, serta '
        'pelatihan/dokumentasi/sosialisasi; contingency 4% bersifat heuristik sementara dan akan direvisi dengan '
        'analisis risiko kuantitatif pada Tugas 3; tidak ada eskalasi harga dalam 16 pekan.',
        'Catatan pembulatan: biaya baseline mingguan W1–W15 = ROUND(biaya langsung × 1,04); selisih pembulatan '
        'dialokasikan ke W16 sehingga jumlah kolom biaya baseline tepat Rp24.440.000 dan contingency Rp940.000.',
    ]
    for i, t in enumerate(notes):
        r = r0 + 1 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        c = ws.cell(row=r, column=1, value=t)
        c.font = F_NOTE; c.alignment = AL_LT
        ws.row_dimensions[r].height = 30
    rchart = r0 + len(notes) + 2
    ws.merge_cells(start_row=rchart, start_column=1, end_row=rchart, end_column=8)
    c = ws.cell(row=rchart, column=1, value='F. Kurva S kumulatif biaya baseline terhadap plafon Charter')
    c.font = F_SEC; c.alignment = AL_L
    ws.row_dimensions[rchart].height = 20
    ws.add_chart(ch, f'A{rchart + 2}')
    ws.freeze_panes = 'A6'
    setup_print(ws, 'landscape')
    return ws



# ---------------------------------------------------------------- Petunjuk
def build_petunjuk(wb):
    ws = wb.create_sheet('Petunjuk')
    ws.sheet_properties.tabColor = '7F7F7F'
    ws.sheet_view.showGridLines = False
    set_widths(ws, {'A': 100})
    entries = [
        ('title', 'Petunjuk Workbook — Gantt, Resource Plan, dan Cost Baseline SipresMobile'),
        ('sub', 'Lampiran Tugas 2 Manajemen Proyek Perangkat Lunak · 36 aktivitas A01–A36 · 7 milestone M1–M7 · '
                '1 Februari–21 Mei 2027 · 73 hari kerja · anggaran Charter Rp24.500.000'),
        ('gap', ''),
        ('h', '1. Tentang workbook ini'),
        ('p', 'Workbook ini menyatukan schedule baseline (Gantt), daftar aktivitas lengkap dengan estimasi PERT dan '
              'atribut jadwal, daftar dependensi PDM, kalender hari libur, resource plan dengan histogram beban '
              'sebelum/sesudah leveling, serta cost baseline dan kurva S. Seluruh angka konsisten dengan Dokumen 1–8 '
              'Tugas 2 dan dapat ditelusuri ke 36 work package WBS Tugas 1.'),
        ('gap', ''),
        ('h', '2. Daftar sheet'),
        ('b', 'Gantt — schedule baseline 36 aktivitas + 7 milestone; ES/EF/LS/LF/TF/free float; tanggal Mulai/Selesai '
              'dengan WORKDAY; batang kritis/non-kritis, ringkasan fase, simbol milestone ◆, dan kalender libur.'),
        ('b', 'Aktivitas — 36 aktivitas: WBS, PIC, durasi, O/M/P/TE/σ, ES/EF/LS/LF/TF/FF, predecessor, jam per peran, '
              'biaya SDM, non-SDM, total biaya; ringkasan PERT dan probabilitas terhadap target M7.'),
        ('b', 'Dependensi — 66 dependensi: FS 55, SS 8, FF 3; Mandatory 56, Discretionary 10; 19 berlag.'),
        ('b', 'Hari Libur — 7 hari libur nasional 2027; rentang A4:A10 bernama HariLibur yang dipakai seluruh rumus '
              'kalender.'),
        ('b', 'Resource Plan — kapasitas 35 jam/pekan (PM, A, B, C) dan 28 jam/pekan (UX); utilisasi 1.184 jam; beban '
              'mingguan W1–W17 sebelum dan sesudah leveling; ringkasan 10 aksi leveling.'),
        ('b', 'Cost Baseline — biaya SDM Rp12.000.000 + non-SDM Rp11.500.000 = biaya langsung Rp23.500.000; contingency '
              'reserve 4% Rp940.000; cost baseline Rp24.440.000; management reserve Rp60.000; distribusi W1–W16 dan '
              'kurva S.'),
        ('gap', ''),
        ('h', '3. Cara jadwal dihitung'),
        ('b', '1) Durasi baseline (kolom G sheet Gantt) mengikuti Dokumen 3; O, M, P, TE, dan σ ada di sheet Aktivitas.'),
        ('b', '2) ES dihitung maju dari predecessor: FS → EF_pred + lag; SS → ES_pred + lag; FF → EF_pred + lag − durasi; '
              'EF = ES + durasi.'),
        ('b', '3) LF dihitung mundur dari successor: FS → LS_succ − lag; SS → LS_succ + durasi_pred − lag; FF → EF_succ '
              '− lag (setara LS_succ + durasi_succ − lag). LS = LF − durasi. Node tanpa successor memakai LF = EF(M7) = 73.'),
        ('b', '4) Total float = LS − ES; free float = kelonggaran tanpa menunda ES successor terdekat (FS: ES_succ − lag '
              '− EF_pred; SS: ES_succ − lag − EF_pred; FF: EF_succ − lag − EF_pred; node akhir: EF(M7) − EF).'),
        ('b', '5) Tanggal Mulai = WORKDAY(tanggal mulai proyek − 1; ES + 1; HariLibur) untuk aktivitas; Selesai = '
              'WORKDAY(tanggal mulai − 1; EF; HariLibur). Untuk milestone (durasi 0), tanggal = WORKDAY(tanggal mulai − 1; '
              'ES; HariLibur) dan simbol ◆ muncul pada kolom tanggal tersebut.'),
        ('b', '6) Durasi proyek = EF M7 = 73 hari kerja; rencana selesai = WORKDAY(D3 − 1; 73; HariLibur) = 21 Mei 2027. '
              'Target hari kerja = NETWORKDAYS(1 Feb 2027; 21 Mei 2027; HariLibur) = 73; cadangan jadwal = 0.'),
        ('b', '7) Perubahan durasi di kolom G otomatis memperbarui ES/EF/LS/LF, float, tanggal, dan batang Gantt. '
              'Perubahan Hari Libur di sheet Hari Libur menggeser tanggal dan pola arsir secara otomatis.'),
        ('gap', ''),
        ('h', '4. Konvensi warna dan simbol (sheet Gantt)'),
        ('b', '■ Biru tua 1F3864 = baris ringkasan proyek/fase (MIN ES, MAX EF).'),
        ('b', '■ Merah C00000 = aktivitas kritis (total float = 0); ■ Biru 5B9BD5 = aktivitas non-kritis.'),
        ('b', '■ Biru muda DDEBF7 = float/kelonggaran aktivitas non-kritis sampai LF (tidak menunda successor terdekat).'),
        ('b', '■ Abu-abu EDEDED = Sabtu–Minggu dan 7 hari libur nasional; ■ Kuning muda FFF2CC = tanggal milestone.'),
        ('b', '◆ = milestone berdurasi nol (M1–M7). Milestone kritis: M2 (26 Feb), M5 (30 Apr), M7 (21 Mei 2027).'),
        ('gap', ''),
        ('h', '5. Milestone dan tanggal kunci'),
        ('b', 'M1 Charter v2 disetujui dan kickoff — 5 Feb 2027 (memiliki TF 68).'),
        ('b', 'M2 Baseline lingkup, desain, dan DPIA disetujui — 26 Feb 2027 (kritis).'),
        ('b', 'M3 Backend dan integrasi SIAKAD siap di staging — 19 Mar 2027 (TF 41).'),
        ('b', 'M4 Fitur Android dan web lengkap (feature complete) — 9 Apr 2027 (TF 5).'),
        ('b', 'M5 UAT sign-off dan uji keamanan lolos — 30 Apr 2027 (kritis).'),
        ('b', 'M6 Go-live pilot dua fakultas — 3 Mei 2027 (TF 11).'),
        ('b', 'M7 Serah terima dan penutupan proyek — 21 Mei 2027 (kritis; akhir baseline 73 hari kerja).'),
        ('gap', ''),
        ('h', '6. Kalender kerja'),
        ('b', 'Senin–Jumat; Sabtu dan Minggu tidak dihitung. 80 hari Senin–Jumat (1 Feb–21 Mei 2027) dikurangi 7 hari libur '
              '= 73 hari kerja efektif (16 pekan).'),
        ('b', 'Hari libur: 8 Mar (Nyepi), 10–11 Mar (Idul Fitri), 26 Mar (Wafat Isa Almasih), 6 Mei (Kenaikan Isa '
              'Almasih), 17 Mei (Idul Adha), 20 Mei (Waisak).'),
        ('b', 'Pekan dengan hari kerja berkurang: W6 (2 hari), W8 (4 hari), W14 (4 hari), W16 (3 hari).'),
        ('gap', ''),
        ('h', '7. Angka kunci untuk verifikasi cepat'),
        ('b', '43 node jaringan: 36 aktivitas (23 kritis, 13 non-kritis) + 7 milestone (3 kritis, 4 non-kritis). '
              '66 dependensi: FS 55, SS 8, FF 3; Mandatory 56, Discretionary 10; 19 berlag.'),
        ('b', 'Usaha baseline 1.184 jam: PM 192; A 336; B 296; C 304; UX 56. Tarif per jam: PM Rp10.500; A Rp11.500; '
              'B dan C Rp9.500; UX Rp7.500.'),
        ('b', 'Biaya: SDM Rp12.000.000; non-SDM Rp11.500.000; biaya langsung Rp23.500.000; contingency 4% Rp940.000; '
              'cost baseline Rp24.440.000; Charter Rp24.500.000; management reserve Rp60.000.'),
        ('b', 'PERT: TE proyek 71 hari kerja; σ jalur utama 1,5275 → probabilitas selesai pada M7 (73) = 90,5%; '
              'σ konservatif 23 aktivitas kritis 2,0548 → 83,5%. Target 72: 74,4%; 74: 97,5%; 78: ≈100%.'),
        ('gap', ''),
        ('h', '8. Cara memakai dan mengubah'),
        ('b', 'Area cetak sheet Gantt diatur ke A1:P59 agar tabel terbaca di kertas A4; timeline di kolom Q–DX '
              'tetap tampil di layar dan dapat dicetak dengan mengubah Area Cetak.'),
        ('b', 'Ubah tanggal mulai proyek di sel D3 sheet Gantt; seluruh tanggal Mulai/Selesai, simbol milestone, dan '
              'batang menyesuaikan otomatis sepanjang durasi kerja tetap.'),
        ('b', 'Tambahkan hari libur baru di kolom A sheet Hari Libur; rumus WORKDAY/NETWORKDAYS dan arsir libur ikut '
              'menyesuaikan.'),
        ('b', 'Ubah durasi di kolom G sheet Gantt untuk simulasi; ES/EF/LS/LF/float dan tanggal menghitung ulang. Untuk '
              'perubahan jaringan (predecessor, tipe FS/SS/FF, lag), sesuaikan kolom H (ES), K (LF), dan P (free float) '
              'serta sheet Dependensi agar konsisten; perubahan baseline resmi harus melalui change request (Dokumen 8).'),
        ('gap', ''),
        ('h', '9. Rujukan'),
        ('b', 'Dokumen 1 Daftar Aktivitas; Dokumen 2 Estimasi Ukuran dan Usaha; Dokumen 3 Estimasi Durasi PERT; '
              'Dokumen 4 Network Diagram dan Jalur Kritis; Dokumen 5 Gantt Chart Schedule Baseline; Dokumen 6 Resource '
              'Plan; Dokumen 7 Estimasi Biaya dan Cost Baseline; Dokumen 8 Pembaruan PMP, Analisis Kompresi, dan Log '
              'Perubahan.'),
        ('b', 'Format rumus dan layout mengacu pada Gantt Contoh MPPL.xlsx; seluruh angka bersumber dari data SipresMobile '
              'Tugas 2 (bukan dari contoh fiktif).'),
        ('sub', 'Versi 1.0 · Baseline Tugas 2 · 2027'),
    ]
    r = 1
    for kind, txt in entries:
        c = ws.cell(row=r, column=1, value=txt)
        c.alignment = AL_LT
        if kind == 'title':
            c.font = F_TITLE
            ws.row_dimensions[r].height = 26
        elif kind == 'sub':
            c.font = F_SUB
            ws.row_dimensions[r].height = 26 if len(txt) > 110 else 18
        elif kind == 'h':
            c.font = F_SEC
            ws.row_dimensions[r].height = 20
        elif kind == 'b':
            c.font = F_BODY
            # perkiraan tinggi baris
            est = max(1, -(-len(txt) // 108))
            ws.row_dimensions[r].height = 12.0 * est + 3.5
        elif kind == 'p':
            c.font = F_BODY
            est = max(1, -(-len(txt) // 108))
            ws.row_dimensions[r].height = 12.0 * est + 3.5
        else:
            ws.row_dimensions[r].height = 7
        r += 1
    setup_print(ws, 'portrait')
    return ws


if __name__ == '__main__':
    wb = Workbook()
    wb.remove(wb.active)
    build_petunjuk(wb)
    build_gantt(wb)
    build_aktivitas(wb)
    build_dependensi(wb)
    build_holidays(wb)
    build_resource(wb)
    build_cost(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index('Gantt')
    wb.save(XLSX)
    print('saved', XLSX)
