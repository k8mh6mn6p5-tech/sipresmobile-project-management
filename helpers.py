import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D

BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des']
HARI = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu']


def fnum(x, dec=0):
    if x is None:
        return '—'
    s = f'{x:,.{dec}f}'
    return s.replace(',', '_').replace('.', ',').replace('_', '.')


def rp(x, dec=0):
    return 'Rp' + fnum(x, dec)


def jt(x, dec=2):
    return fnum(x / 1_000_000, dec)


def date_s(d, short=False):
    if short:
        return f'{d.day} {BLN[d.month - 1]}'
    return f'{d.day} {BLN[d.month - 1]} {d.year}'


def dt_idx(idx):
    return D.WD[idx]


def start_date(aid):
    return D.WD[D.ES[aid]]


def finish_date(aid):
    if aid in D.MH:
        return D.MH[aid][4]
    return D.WD[D.EF[aid] - 1]


def wbs_name(aid):
    return D.WBS[aid]


def act_name(aid):
    return D.NAME[aid]


def owner(aid):
    if aid in D.MH:
        return 'Milestone'
    return D.OWNER[aid]


def pred_multiline(node, short=False):
    if node in D.MH:
        deps = [(p, t, lag, nat) for p, s, t, lag, nat in D.DEPS if s == node]
    else:
        deps = [(p, t, lag, nat) for p, s, t, lag, nat in D.DEPS if s == node]
    if not deps:
        return '— (awal proyek)'
    lines = []
    for p, t, lag, nat in deps:
        lagtxt = f'{t}' + (f'+{lag}' if lag else '+0')
        nat_short = {'Mandatory': 'M', 'Discretionary': 'D', 'External': 'E'}.get(nat, nat)
        if short:
            lines.append(f'{p} ({lagtxt}, {nat_short})')
        else:
            lines.append(f'{p} — {lagtxt} — {nat}')
    return '\n'.join(lines)


def pred_inline(node):
    deps = [(p, t, lag, nat) for p, s, t, lag, nat in D.DEPS if s == node]
    if not deps:
        return '—'
    parts = []
    for p, t, lag, nat in deps:
        parts.append(f'{p} ({t}' + (f'+{lag}' if lag else '') + ')')
    return ', '.join(parts)


def succ_string(node):
    succ = [s for p, s, t, lag, nat in D.DEPS if p == node]
    return ', '.join(succ) if succ else '—'


def crit_label(node):
    return 'Ya' if abs(D.TF[node]) < 1e-9 else 'Tidak'


def milestone_of(aid):
    return D.MILESTONES_OF.get(aid, '—')


def milestone_date(mid):
    return D.MH[mid][4]


def role_label(r):
    return D.RES_NAME[r]


def short_role(r):
    return {'PM': 'PM', 'A': 'Anggota A', 'B': 'Anggota B', 'C': 'Anggota C', 'UX': 'UX'}[r]


def style_cell_note():
    pass
