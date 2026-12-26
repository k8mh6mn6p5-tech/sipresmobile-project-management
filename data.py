from datetime import date, timedelta
from collections import defaultdict
import math

START = date(2027, 2, 1)
TARGET = date(2027, 5, 21)
HOL = [
    date(2027, 3, 8), date(2027, 3, 10), date(2027, 3, 11),
    date(2027, 3, 26), date(2027, 5, 6), date(2027, 5, 17), date(2027, 5, 20),
]

def is_wd(d):
    return d.weekday() < 5 and d not in HOL

WD = []
_d = START
while len(WD) < 100:
    if is_wd(_d):
        WD.append(_d)
    _d += timedelta(days=1)
DIDX = {d: i for i, d in enumerate(WD)}

# weeks W1..W16 (Mon-Sun), with workday indices
WEEKS = []
_mon = START - timedelta(days=START.weekday())
for w in range(1, 18):
    days = [d for d in WD if _mon <= d < _mon + timedelta(days=7)]
    WEEKS.append((w, _mon, days))
    _mon += timedelta(days=7)
DATE_WEEK = {}
for w, _mon, days in WEEKS:
    for d in days:
        DATE_WEEK[d] = w
def wd_week(i):
    return DATE_WEEK[WD[i]]

RES = ['PM', 'A', 'B', 'C', 'UX']
RES_NAME = {
    'PM': 'Project Manager (PM)',
    'A': 'Anggota A (Backend & Integrasi)',
    'B': 'Anggota B (Android & Uji Lapangan)',
    'C': 'Anggota C (Analisis, Dashboard & QA)',
    'UX': 'UX Designer (paruh waktu)',
}
RATE = {'PM': 10500, 'A': 11500, 'B': 9500, 'C': 9500, 'UX': 7500}
CAP = {'PM': 35, 'A': 35, 'B': 35, 'C': 35, 'UX': 28}

# id, wbs, name (kata kerja), owner(PIC), effort(jam), durasi(M, hari kerja), support list [(res,hours)]
ACTS = [
    ('A01', '1.1.1', 'Menyusun charter v2 dan memimpin kickoff', 'PM', 24, 5, []),
    ('A02', '1.1.2', 'Menyusun baseline perencanaan terpadu', 'PM', 32, 5, []),
    ('A03', '1.1.3', 'Mengelola monitoring, kontrol, dan laporan mingguan', 'PM', 32, 71, []),
    ('A04', '1.1.4', 'Mengelola perubahan dan menutup proyek', 'PM', 16, 4, [('C', 12)]),
    ('A05', '1.2.1', 'Mengelicitasi kebutuhan dan menyusun SRS', 'C', 40, 8, []),
    ('A06', '1.2.2', 'Merancang UX/UI dan prototipe', 'UX', 56, 10, []),
    ('A07', '1.2.3', 'Merancang arsitektur sistem dan model data', 'A', 32, 5, []),
    ('A08', '1.2.4', 'Merumuskan aturan geofence dan presensi', 'B', 24, 4, []),
    ('A09', '1.2.5', 'Menyusun DPIA dan memperoleh persetujuan privasi', 'PM', 16, 3, []),
    ('A10', '1.3.1', 'Menyiapkan infrastruktur dan pipeline CI/CD', 'A', 24, 4, []),
    ('A11', '1.3.2', 'Mengimplementasikan autentikasi SSO dan device binding', 'B', 36, 6, []),
    ('A12', '1.3.3', 'Membangun sesi presensi dan geofence engine', 'A', 48, 8, []),
    ('A13', '1.3.4', 'Membangun QR rotasi dan deteksi mock location', 'A', 32, 5, []),
    ('A14', '1.3.5', 'Mengintegrasikan SIAKAD secara read-only', 'A', 48, 8, []),
    ('A15', '1.3.6', 'Membangun API laporan, rekap, dan ekspor', 'C', 36, 6, []),
    ('A16', '1.3.7', 'Menerapkan RBAC dan audit log', 'A', 24, 4, []),
    ('A17', '1.4.1', 'Menyiapkan proyek aplikasi Android', 'B', 24, 4, []),
    ('A18', '1.4.2', 'Mengimplementasikan login SSO, profil, dan device binding', 'B', 32, 5, []),
    ('A19', '1.4.3', 'Membangun jadwal, notifikasi, dan riwayat kehadiran', 'B', 36, 6, []),
    ('A20', '1.4.4', 'Membangun alur check-in GPS dan pemindai QR', 'B', 48, 7, []),
    ('A21', '1.4.5', 'Membangun pengajuan izin dan unggah surat', 'B', 24, 4, []),
    ('A22', '1.4.6', 'Melakukan hardening dan build release Android', 'B', 32, 5, []),
    ('A23', '1.5.1', 'Menyiapkan proyek dashboard web', 'C', 24, 4, []),
    ('A24', '1.5.2', 'Membangun dashboard dosen', 'C', 40, 7, []),
    ('A25', '1.5.3', 'Membangun dashboard admin dan master data', 'C', 40, 7, []),
    ('A26', '1.5.4', 'Membangun laporan dan monitoring real-time', 'A', 32, 5, []),
    ('A27', '1.6.1', 'Menyusun test plan dan 120 test case', 'C', 24, 4, []),
    ('A28', '1.6.2', 'Menjalankan uji fungsional dan regresi', 'B', 40, 8, []),
    ('A29', '1.6.3', 'Melaksanakan uji lapangan akurasi GPS', 'C', 32, 5, []),
    ('A30', '1.6.4', 'Memfasilitasi UAT dosen dan Biro Akademik', 'PM', 36, 6, []),
    ('A31', '1.6.5', 'Melakukan uji keamanan dan verifikasi perbaikan', 'A', 40, 6, []),
    ('A32', '1.7.1', 'Menyiapkan deployment production dan cut-over', 'A', 24, 4, []),
    ('A33', '1.7.2', 'Menyusun materi dan menjalankan pelatihan dosen/admin', 'C', 32, 5, []),
    ('A34', '1.7.3', 'Menjalankan sosialisasi mahasiswa dan pusat bantuan', 'C', 24, 4, []),
    ('A35', '1.7.4', 'Mendampingi pilot dua fakultas', 'PM', 48, 10, []),
    ('A36', '1.7.5', 'Menyerahkan dokumentasi dan menutup proyek', 'A', 32, 5, []),
]

# original Tugas 1 PIC and original durations (for before-leveling histogram)
ORIG_PIC = {
    'A11': 'A', 'A15': 'A', 'A26': 'C', 'A29': 'B', 'A33': 'PM', 'A36': 'PM',
}
BEFORE_ACTS = [
    ('1.1.1', 'Menyusun charter v2 dan memimpin kickoff', 'PM', 24, 5, '2027-02-01'),
    ('1.1.2', 'Menyusun baseline perencanaan terpadu', 'PM', 32, 5, '2027-02-08'),
    ('1.1.3', 'Mengelola monitoring, kontrol, dan laporan mingguan', 'PM', 32, 71, '2027-02-01'),
    ('1.1.4', 'Mengelola perubahan dan menutup proyek', 'PM', 16, 4, '2027-05-12'),
    ('1.2.1', 'Mengelicitasi kebutuhan dan menyusun SRS', 'C', 40, 8, '2027-02-08'),
    ('1.2.2', 'Merancang UX/UI dan prototipe', 'UX', 56, 10, '2027-02-10'),
    ('1.2.3', 'Merancang arsitektur sistem dan model data', 'A', 32, 5, '2027-02-08'),
    ('1.2.4', 'Merumuskan aturan geofence dan presensi', 'B', 24, 4, '2027-02-15'),
    ('1.2.5', 'Menyusun DPIA dan memperoleh persetujuan privasi', 'PM', 16, 3, '2027-02-19'),
    ('1.3.1', 'Menyiapkan infrastruktur dan pipeline CI/CD', 'A', 24, 4, '2027-02-15'),
    ('1.3.2', 'Mengimplementasikan autentikasi SSO dan device binding', 'A', 36, 6, '2027-02-19'),
    ('1.3.3', 'Membangun sesi presensi dan geofence engine', 'A', 48, 8, '2027-02-19'),
    ('1.3.4', 'Membangun QR rotasi dan deteksi mock location', 'A', 32, 5, '2027-03-18'),
    ('1.3.5', 'Mengintegrasikan SIAKAD secara read-only', 'A', 48, 8, '2027-03-03'),
    ('1.3.6', 'Membangun API laporan, rekap, dan ekspor', 'A', 36, 6, '2027-03-03'),
    ('1.3.7', 'Menerapkan RBAC dan audit log', 'A', 24, 4, '2027-03-25'),
    ('1.4.1', 'Menyiapkan proyek aplikasi Android', 'B', 24, 4, '2027-02-22'),
    ('1.4.2', 'Mengimplementasikan login SSO, profil, dan device binding', 'B', 32, 5, '2027-03-01'),
    ('1.4.3', 'Membangun jadwal, notifikasi, dan riwayat kehadiran', 'B', 36, 6, '2027-03-17'),
    ('1.4.4', 'Membangun alur check-in GPS dan pemindai QR', 'B', 48, 8, '2027-03-25'),
    ('1.4.5', 'Membangun pengajuan izin dan unggah surat', 'B', 24, 4, '2027-03-09'),
    ('1.4.6', 'Melakukan hardening dan build release Android', 'B', 32, 5, '2027-04-07'),
    ('1.5.1', 'Menyiapkan proyek dashboard web', 'C', 24, 4, '2027-02-18'),
    ('1.5.2', 'Membangun dashboard dosen', 'C', 40, 7, '2027-03-16'),
    ('1.5.3', 'Membangun dashboard admin dan master data', 'C', 40, 7, '2027-03-25'),
    ('1.5.4', 'Membangun laporan dan monitoring real-time', 'C', 32, 5, '2027-04-05'),
    ('1.6.1', 'Menyusun test plan dan 120 test case', 'C', 24, 4, '2027-02-24'),
    ('1.6.2', 'Menjalankan uji fungsional dan regresi', 'B', 40, 8, '2027-04-14'),
    ('1.6.3', 'Melaksanakan uji lapangan akurasi GPS', 'B', 32, 5, '2027-04-14'),
    ('1.6.4', 'Memfasilitasi UAT dosen dan Biro Akademik', 'PM', 36, 6, '2027-04-21'),
    ('1.6.5', 'Melakukan uji keamanan dan verifikasi perbaikan', 'A', 40, 6, '2027-04-14'),
    ('1.7.1', 'Menyiapkan deployment production dan cut-over', 'A', 24, 4, '2027-04-28'),
    ('1.7.2', 'Menyusun materi dan menjalankan pelatihan dosen/admin', 'PM', 32, 5, '2027-04-21'),
    ('1.7.3', 'Menjalankan sosialisasi mahasiswa dan pusat bantuan', 'C', 24, 4, '2027-04-28'),
    ('1.7.4', 'Mendampingi pilot dua fakultas', 'PM', 48, 15, '2027-05-03'),
    ('1.7.5', 'Menyerahkan dokumentasi dan menutup proyek', 'PM', 32, 5, '2027-05-11'),
]

MILS = [
    ('M1', '1.1.1', 'Charter v2 disetujui dan kickoff', 5, date(2027, 2, 5)),
    ('M2', '1.2.5', 'Baseline lingkup, desain, dan DPIA disetujui', 20, date(2027, 2, 26)),
    ('M3', '1.3.5', 'Backend dan integrasi SIAKAD siap di staging', 32, date(2027, 3, 19)),
    ('M4', '1.5.4', 'Fitur Android dan web lengkap (feature complete)', 46, date(2027, 4, 9)),
    ('M5', '1.6.5', 'UAT sign-off dan uji keamanan lolos', 61, date(2027, 4, 30)),
    ('M6', '1.7.1', 'Go-live pilot dua fakultas', 62, date(2027, 5, 3)),
    ('M7', '1.7.5', 'Serah terima dan penutupan proyek', 73, date(2027, 5, 21)),
]

# pred, succ, type, lag, nature
DEPS = [
    ('A01', 'A02', 'FS', 0, 'Mandatory'),
    ('A01', 'A03', 'SS', 0, 'Mandatory'),
    ('A01', 'A05', 'FS', 0, 'Mandatory'),
    ('A01', 'M1', 'FS', 0, 'Mandatory'),
    ('A05', 'A06', 'SS', 2, 'Discretionary'),
    ('A05', 'A07', 'SS', 0, 'Mandatory'),
    ('A05', 'A23', 'FS', 0, 'Mandatory'),
    ('A06', 'A08', 'SS', 3, 'Discretionary'),
    ('A06', 'M2', 'FS', 3, 'Mandatory'),
    ('A07', 'A09', 'FS', 0, 'Mandatory'),
    ('A07', 'A10', 'FS', 0, 'Mandatory'),
    ('A08', 'A09', 'FS', 0, 'Mandatory'),
    ('A09', 'M2', 'FS', 3, 'Mandatory'),
    ('A02', 'M2', 'FS', 3, 'Mandatory'),
    ('A10', 'A11', 'FS', 0, 'Mandatory'),
    ('A10', 'A12', 'FS', 0, 'Mandatory'),
    ('A11', 'A17', 'FS', 0, 'Discretionary'),
    ('A11', 'A18', 'FS', 0, 'Mandatory'),
    ('A12', 'A13', 'FS', 8, 'Discretionary'),
    ('A12', 'A14', 'FS', 0, 'Mandatory'),
    ('A12', 'A15', 'FS', 0, 'Mandatory'),
    ('A14', 'A16', 'FS', 5, 'Discretionary'),
    ('A14', 'M3', 'FS', 2, 'Mandatory'),
    ('A15', 'A16', 'FS', 0, 'Mandatory'),
    ('A15', 'A24', 'FS', 0, 'Mandatory'),
    ('A15', 'A26', 'FS', 0, 'Mandatory'),
    ('A17', 'A18', 'FS', 0, 'Mandatory'),
    ('A18', 'A21', 'FS', 0, 'Mandatory'),
    ('A21', 'A19', 'FS', 0, 'Discretionary'),
    ('A21', 'A22', 'FS', 0, 'Mandatory'),
    ('A13', 'A20', 'FS', 0, 'Mandatory'),
    ('A19', 'A20', 'FS', 0, 'Mandatory'),
    ('A20', 'A22', 'FS', 0, 'Mandatory'),
    ('A20', 'M4', 'FS', 0, 'Mandatory'),
    ('A21', 'M4', 'FS', 0, 'Mandatory'),
    ('A23', 'A24', 'FS', 0, 'Mandatory'),
    ('A23', 'A27', 'FS', 0, 'Mandatory'),
    ('A24', 'A25', 'FS', 0, 'Mandatory'),
    ('A25', 'A26', 'SS', 6, 'Discretionary'),
    ('A25', 'M4', 'FS', 0, 'Mandatory'),
    ('A26', 'M4', 'FS', 0, 'Mandatory'),
    ('A16', 'M4', 'FS', 0, 'Mandatory'),
    ('A22', 'A28', 'FS', 0, 'Mandatory'),
    ('A22', 'A29', 'FS', 0, 'Mandatory'),
    ('A22', 'A31', 'FS', 0, 'Mandatory'),
    ('A28', 'A30', 'SS', 3, 'Discretionary'),
    ('A29', 'A30', 'SS', 3, 'Discretionary'),
    ('A30', 'A33', 'SS', 2, 'Discretionary'),
    ('A30', 'M5', 'FS', 1, 'Mandatory'),
    ('A31', 'M5', 'FS', 4, 'Mandatory'),
    ('A31', 'A32', 'FS', 0, 'Mandatory'),
    ('A32', 'A35', 'FS', 0, 'Mandatory'),
    ('A32', 'M6', 'FS', 1, 'Mandatory'),
    ('A33', 'A34', 'FS', 0, 'Mandatory'),
    ('A33', 'A35', 'FS', 0, 'Mandatory'),
    ('A33', 'M6', 'FS', 1, 'Mandatory'),
    ('A34', 'A36', 'FS', 0, 'Mandatory'),
    ('A35', 'A36', 'FF', 0, 'Mandatory'),
    ('A35', 'A04', 'FF', 0, 'Mandatory'),
    ('A36', 'A04', 'FF', 0, 'Mandatory'),
    ('A35', 'M7', 'FS', 2, 'Mandatory'),
    ('A36', 'M7', 'FS', 2, 'Mandatory'),
    ('A04', 'M7', 'FS', 2, 'Mandatory'),
    ('M2', 'A17', 'FS', 0, 'Mandatory'),
    ('M5', 'A35', 'FS', 0, 'Mandatory'),
    ('M4', 'A28', 'FS', 0, 'Mandatory'),
]

AH = {a[0]: a for a in ACTS}
MH = {m[0]: m for m in MILS}
DUR = {a[0]: a[5] for a in ACTS}
DUR.update({m[0]: 0 for m in MILS})
EFF = {a[0]: a[4] for a in ACTS}
OWNER = {a[0]: a[3] for a in ACTS}
WBS = {a[0]: a[1] for a in ACTS}
NAME = {a[0]: a[2] for a in ACTS}
WBS.update({m[0]: m[1] for m in MILS})
NAME.update({m[0]: m[2] for m in MILS})
NODES = [a[0] for a in ACTS] + [m[0] for m in MILS]
MIL_EF = {m[0]: m[3] for m in MILS}
TARGET_EF = {m[0]: m[3] for m in MILS}

# ---- Forward pass ----
ES = {}
EF = {}
for n in NODES:
    ES[n] = 0
    EF[n] = DUR[n]

# milestones get their date from predecessor constraints, except fixed target check
for _ in range(100):
    changed = False
    for p, s, t, lag, nat in DEPS:
        if p in MIL_EF and s in MIL_EF:
            continue
        if t == 'FS':
            cand = EF[p] + lag
        elif t == 'SS':
            cand = ES[p] + lag
        elif t == 'FF':
            cand = EF[p] + lag - DUR[s]
        else:  # SF
            cand = ES[p] + lag - DUR[s]
        if s in MIL_EF:
            # milestone zero duration: ES=EF=date index
            if cand > EF[s]:
                EF[s] = cand
                ES[s] = cand
                changed = True
            continue
        if cand > ES[s]:
            ES[s] = cand
            EF[s] = cand + DUR[s]
            changed = True
    if not changed:
        break

# check milestones fixed target
for m in MIL_EF:
    assert EF[m] == MIL_EF[m], (m, EF[m], MIL_EF[m])

# ---- Backward pass (standard CPM; milestones are zero-duration events, not hard locks) ----
FINISH = 73
LF = {n: FINISH for n in NODES}
LS = {n: FINISH - DUR[n] for n in NODES}
for _ in range(500):
    changed = False
    for p, s, t, lag, nat in DEPS:
        if t == 'FS':
            cand_lf = LS[s] - lag
            cand_ls = cand_lf - DUR[p]
        elif t == 'SS':
            cand_ls = LS[s] - lag
            cand_lf = cand_ls + DUR[p]
        elif t == 'FF':
            cand_lf = LF[s] - lag
            cand_ls = cand_lf - DUR[p]
        else:  # SF
            cand_ls = LF[s] - lag
            cand_lf = cand_ls + DUR[p]
        if cand_lf < LF[p] - 1e-9:
            LF[p] = cand_lf
            LS[p] = cand_ls
            changed = True
    if not changed:
        break

TF = {n: round(LS[n] - ES[n], 6) for n in NODES}

# Free float
SUCC = defaultdict(list)
for p, s, t, lag, nat in DEPS:
    SUCC[p].append((s, t, lag))
FF = {}
for n in NODES:
    vals = []
    for s, t, lag in SUCC[n]:
        if t == 'FS':
            vals.append(ES[s] - EF[n] - lag)
        elif t == 'SS':
            vals.append(ES[s] - ES[n] - lag)
        elif t == 'FF':
            vals.append(EF[s] - EF[n] - lag)
        else:
            vals.append(EF[s] - ES[n] - lag)
    FF[n] = min(vals) if vals else FINISH - EF[n]

def dt(idx):
    return WD[idx]

def fmt(d):
    bln = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des']
    return f"{d.day} {bln[d.month-1]} {d.year}"

# weekly load final (split support resources)
def weekly_loads(include_support=True):
    load = {r: {w: 0.0 for w in range(1, 18)} for r in RES}
    for aid, wbs, name, owner, eff, dur, support in ACTS:
        es = ES[aid]
        # primary gets eff - support hours
        supp = sum(h for _, h in support) if include_support else 0
        alloc = [(owner, eff - supp)] if include_support else [(owner, eff)]
        if include_support:
            alloc += support
        for r, h in alloc:
            daily = h / dur
            for i in range(es, es + dur):
                load[r][wd_week(i)] += daily
    return load

# before-leveling weekly load: use BEFORE_ACTS start dates, original PIC, no support split
def before_loads():
    load = {r: {w: 0.0 for w in range(1, 18)} for r in RES}
    for wbs, name, owner, eff, dur, s in BEFORE_ACTS:
        y, m, d = map(int, s.split('-'))
        es = DIDX[date(y, m, d)]
        for i in range(es, es + dur):
            load[owner][wd_week(i)] += eff / dur
    return load

PHASE = {
    '1.1': 'Manajemen Proyek', '1.2': 'Analisis dan Desain', '1.3': 'Backend dan Integrasi',
    '1.4': 'Aplikasi Android', '1.5': 'Dashboard Web', '1.6': 'Pengujian dan Jaminan Mutu',
    '1.7': 'Peluncuran dan Adopsi',
}
PHASE_EFFORT = {p: 0 for p in PHASE}
for a in ACTS:
    PHASE_EFFORT[a[1][:3]] += a[4]

# ---- Non-SDM costs: category -> (activity -> amount); total 11,500,000 ----
NONSDM_CAT = {
    'Infrastruktur cloud dan penyimpanan 6 bulan': {
        'A10': 800000, 'A12': 400000, 'A14': 400000, 'A20': 300000,
        'A24': 300000, 'A25': 300000, 'A28': 400000, 'A29': 300000,
        'A31': 300000, 'A32': 900000, 'A35': 400000,
    },
    'Lisensi dan tools': {
        'A06': 600000, 'A07': 300000, 'A23': 350000,
        'A28': 400000, 'A35': 350000, 'A36': 500000,
    },
    'Domain, SSL, akun Play Store, dan sertifikat': {'A32': 1200000},
    'Uji keamanan pihak ketiga (ringan)': {'A31': 2000000},
    'Pelatihan, dokumentasi, dan sosialisasi': {'A04': 200000, 'A33': 500000, 'A34': 300000},
}
NONSDM = {}
for _cat, _items in NONSDM_CAT.items():
    for _aid, _amt in _items.items():
        NONSDM[_aid] = NONSDM.get(_aid, 0) + _amt
assert sum(NONSDM.values()) == 11500000, sum(NONSDM.values())
CAT_TOTAL = {c: sum(v.values()) for c, v in NONSDM_CAT.items()}
assert CAT_TOTAL['Infrastruktur cloud dan penyimpanan 6 bulan'] == 4800000
assert CAT_TOTAL['Lisensi dan tools'] == 2500000
assert CAT_TOTAL['Domain, SSL, akun Play Store, dan sertifikat'] == 1200000
assert CAT_TOTAL['Uji keamanan pihak ketiga (ringan)'] == 2000000
assert CAT_TOTAL['Pelatihan, dokumentasi, dan sosialisasi'] == 1000000

# ---- Role hours (respecting support split) ----
def role_hours(include_support=True):
    h = {r: 0.0 for r in RES}
    for a in ACTS:
        aid, owner, eff, support = a[0], a[3], a[4], a[6]
        supp = sum(x[1] for x in support) if include_support else 0
        h[owner] += eff - supp
        if include_support:
            for r, x in support:
                h[r] += x
    return h

ROLE_HOURS = role_hours(True)
# Tugas 1 original role hours
ORIG_HOURS = {'PM': 268, 'A': 344, 'B': 292, 'C': 224, 'UX': 56}
# original honor using final rates (comparison only)

# activity SDM cost with resource split
def activity_sdm_cost(aid):
    a = AH[aid]
    owner, eff, support = a[3], a[4], a[6]
    supp_h = sum(h for _, h in support)
    cost = (eff - supp_h) * RATE[owner]
    for r, h in support:
        cost += h * RATE[r]
    return cost

def activity_cost(aid):
    return activity_sdm_cost(aid) + NONSDM.get(aid, 0)

SDM_TOTAL = sum(activity_sdm_cost(a[0]) for a in ACTS)
NONSDM_TOTAL = sum(NONSDM.values())
DIRECT = sum(activity_cost(a[0]) for a in ACTS)
assert SDM_TOTAL == 12000000, SDM_TOTAL
assert DIRECT == 23500000, DIRECT
CONTINGENCY_RATE = 0.04
CONTINGENCY = round(DIRECT * CONTINGENCY_RATE)  # 940,000 heuristic
BASELINE = DIRECT + CONTINGENCY
BUDGET = 24500000
MGMT_RESERVE = BUDGET - BASELINE

# ---- PERT (O, M, P) ----
A_UNC = {a[0]: (0 if a[0] == 'A03' else (2 if a[0] in {'A06', 'A12', 'A14', 'A20', 'A24', 'A31', 'A32', 'A35'} else 1)) for a in ACTS}
PERT = {}
for a in ACTS:
    aid, m = a[0], a[5]
    da = A_UNC[aid]
    o, p = m - da, m + da
    te = (o + 4 * m + p) / 6
    sig = (p - o) / 6
    PERT[aid] = {'O': o, 'M': m, 'P': p, 'te': te, 'sigma': sig, 'var': sig ** 2, 'a': da}
CRIT = [a[0] for a in ACTS if abs(TF[a[0]]) < 1e-9]
# Driving critical chain through M2 to A35 (one of the critical branches):
DRIVE_PATH = ['A01', 'A05', 'A06', 'M2', 'A17', 'A18', 'A21', 'A19', 'A20', 'A22', 'A28', 'A30', 'A35']
PROJ_TE = 71  # completion of technical work (18 May); 2 working days review/admin buffer to M7 at 73
DRIVE_VAR = sum(PERT[x]['var'] for x in DRIVE_PATH if x in PERT)
DRIVE_SIGMA = math.sqrt(DRIVE_VAR)
ALL_VAR = sum(PERT[x]['var'] for x in CRIT)
ALL_SIGMA = math.sqrt(ALL_VAR)

def norm_cdf(z):
    return 0.5 * (1 + math.erf(z / math.sqrt(2)))

def prob_at(day, sigma):
    return (day - PROJ_TE) / sigma, norm_cdf((day - PROJ_TE) / sigma)

PROB = {ef: prob_at(ef, DRIVE_SIGMA) for ef in [71, 72, 73, 74, 78]}
PROB_ALL = {ef: prob_at(ef, ALL_SIGMA) for ef in [71, 72, 73, 74, 78]}

# ---- Daily/weekly direct cost for S-curve ----
def daily_direct_cost():
    day_cost = {i: 0.0 for i in range(FINISH)}
    for a in ACTS:
        aid = a[0]
        c = activity_cost(aid)
        dur = a[5]
        for i in range(ES[aid], ES[aid] + dur):
            day_cost[i] += c / dur
    return day_cost

def weekly_direct():
    dc = daily_direct_cost()
    w = {k: 0.0 for k in range(1, 18)}
    for i, c in dc.items():
        w[wd_week(i)] += c
    return w

def weekly_baseline():
    wd_ = weekly_direct()
    factor = BASELINE / DIRECT
    w = {k: round(v * factor) for k, v in wd_.items()}
    # selisih pembulatan dialokasikan ke pekan terakhir agar total tepat = BASELINE
    diff = BASELINE - sum(w.values())
    w[16] += diff
    return w

def phase_cost():
    out = {p: {'sdm': 0.0, 'nonsdm': 0.0} for p in PHASE}
    for a in ACTS:
        ph = a[1][:3]
        out[ph]['sdm'] += activity_sdm_cost(a[0])
        out[ph]['nonsdm'] += NONSDM.get(a[0], 0)
    return out

WEEKLY_DIRECT = weekly_direct()
WEEKLY_BASE = weekly_baseline()
PHASE_COST = phase_cost()

DESC = {
    'A01': 'Menyusun charter v2, memfinalkan stakeholder register 12 pihak, dan memimpin rapat kickoff.',
    'A02': 'Menyusun scope statement, WBS, jadwal, anggaran, risk register, dan kerangka PMP.',
    'A03': 'Mengelola rapat mingguan, burn-down, log isu, dan laporan status Jumat (level-of-effort 16 minggu).',
    'A04': 'Mengelola change request, lessons learned, laporan penutupan, dan berita acara; C membantu penyusunan dokumen penutupan (12 jam).',
    'A05': 'Mewawancarai Biro Akademik, dosen, dan mahasiswa; menyusun SRS dan user story.',
    'A06': 'Merancang alur check-in serta dashboard dosen dan admin dalam prototipe interaktif.',
    'A07': 'Menetapkan arsitektur, ERD, kontrak API, dan strategi deployment.',
    'A08': 'Menetapkan radius, toleransi GPS, rotasi QR, dan aturan pengecualian presensi.',
    'A09': 'Menyusun DPIA, alur consent, retensi data 90 hari, dan memperoleh persetujuan DPO.',
    'A10': 'Menyiapkan repositori, lingkungan staging dan production, serta pipeline build.',
    'A11': 'Mengimplementasikan OIDC, manajemen sesi, pengikatan satu perangkat per akun, dan uji unit.',
    'A12': 'Membangun API sesi, validasi radius 50 meter, dan pencatatan kehadiran.',
    'A13': 'Membangun QR TOTP 30 detik dan penandaan anomali lokasi palsu.',
    'A14': 'Membangun adapter API, pemetaan data, dan job sinkronisasi harian SIAKAD.',
    'A15': 'Menyusun endpoint rekap per sesi, kelas, dan prodi serta ekspor Excel dan PDF.',
    'A16': 'Menerapkan matriks RBAC dan mencatat setiap akses serta koreksi presensi.',
    'A17': 'Menyiapkan skeleton aplikasi Android, design token, navigasi, dan build otomatis.',
    'A18': 'Mengimplementasikan login SSO, profil mahasiswa, dan pengikatan perangkat.',
    'A19': 'Menampilkan jadwal hari ini, notifikasi sesi, dan riwayat kehadiran.',
    'A20': 'Membangun alur check-in GPS dengan izin lokasi, validasi radius, dan pemindai QR; target maksimal 5 detik.',
    'A21': 'Membuat formulir izin atau sakit, unggah surat, dan status persetujuan.',
    'A22': 'Memperbaiki defect, menguji 10 perangkat, dan menandatangani build release; crash-free minimal 99,5%.',
    'A23': 'Menyiapkan skeleton proyek web, komponen UI, dan otorisasi berbasis peran.',
    'A24': 'Membangun buka/tutup sesi, tampilan QR, daftar hadir, dan koreksi beralasan.',
    'A25': 'Membangun CRUD fakultas, prodi, ruang, geofence, dan monitoring sesi.',
    'A26': 'Menyusun halaman rekap interaktif, filter, dan ekspor untuk Biro Akademik.',
    'A27': 'Menyusun strategi uji, 120 test case, dan data uji.',
    'A28': 'Menjalankan uji fungsional, regresi, dan pencatatan defect.',
    'A29': 'Menguji 100 check-in di 10 ruang kelas pada kondisi sinyal berbeda; akurasi minimal 98% dalam radius 50 meter.',
    'A30': 'Memfasilitasi UAT, mengumpulkan umpan balik, dan menetapkan sign-off.',
    'A31': 'Melakukan uji penetrasi ringan, memprioritaskan temuan, dan memverifikasi perbaikan.',
    'A32': 'Menyiapkan production, migrasi data, dan menguji rencana rollback.',
    'A33': 'Menyusun materi dan menjalankan dua batch pelatihan dosen/admin; post-test minimal 90%.',
    'A34': 'Menjalankan webinar, menyusun FAQ, merekam sosialisasi, dan membuka kanal bantuan.',
    'A35': 'Mendampingi 48 kelas pada dua fakultas, memantau adopsi, dan menangani insiden.',
    'A36': 'Menyerahkan dokumentasi, runbook, dan berita acara kepada TIK.',
}
MILESTONES_OF = {
    'A01': 'M1', 'A02': 'M2', 'A05': 'M2', 'A06': 'M2', 'A07': 'M2', 'A08': 'M2', 'A09': 'M2',
    'A10': 'M3', 'A11': 'M3', 'A12': 'M3', 'A14': 'M3',
    'A16': 'M4', 'A20': 'M4', 'A21': 'M4', 'A25': 'M4', 'A26': 'M4',
    'A30': 'M5', 'A31': 'M5', 'A32': 'M6', 'A33': 'M6',
    'A04': 'M7', 'A34': 'M7', 'A35': 'M7', 'A36': 'M7',
}

def pred_text(node, include_nature=False):
    parts = []
    for p, s, t, lag, nat in DEPS:
        if s == node:
            txt = f"{p} ({t}" + (f"+{lag}" if lag else "") + ")"
            if include_nature:
                txt += f" [{nat}]"
            parts.append(txt)
    return ', '.join(parts) if parts else '—'

def pred_ids(node):
    return [p for p, s, t, lag, nat in DEPS if s == node]

# ---- Cost per week (direct + contingency proportional) ----
def weekly_cost():
    direct = {w: 0.0 for w in range(1, 17)}
    for a in ACTS:
        aid = a[0]
        c = activity_cost(aid)
        dur = a[5]
        for i in range(ES[aid], ES[aid] + dur):
            direct[wd_week(i)] += c / dur
    total_direct = sum(direct.values())
    # contingency spread proportionally to direct cost
    weekly = {w: direct[w] * (1 + CONTINGENCY / total_direct) for w in range(1, 17)}
    # force exact total
    diff = BASELINE - sum(weekly.values())
    weekly[16] += diff
    return direct, weekly

if __name__ == '__main__':
    print('ES mismatch check / key dates:')
    for a in ACTS:
        aid = a[0]
        print(aid, a[1], OWNER[aid], 'dur', DUR[aid], 'ES', ES[aid], dt(ES[aid]).strftime('%d %b'), 'EF', EF[aid], dt(EF[aid]-1).strftime('%d %b'), 'TF', TF[aid])
    print('Milestones:')
    for m in MILS:
        print(m[0], 'EF', EF[m[0]], 'date', dt(EF[m[0]]-1) if False else fmt(m[4]))
    print('Direct cost', DIRECT, 'baseline', BASELINE, 'var', BUDGET - BASELINE)
    load = weekly_loads()
    for r in RES:
        print(r, 'total', round(sum(load[r].values()), 1), 'max', round(max(load[r].values()), 1),
              ' '.join(f'W{w}:{load[r][w]:.1f}' for w in range(1, 17)))
    bl = before_loads()
    print('BEFORE')
    for r in RES:
        print(r, 'max', round(max(bl[r].values()), 1), ' '.join(f'W{w}:{bl[r][w]:.1f}' for w in range(1, 17)))
    print('Critical', [a[0] for a in ACTS if TF[a[0]] == 0])
