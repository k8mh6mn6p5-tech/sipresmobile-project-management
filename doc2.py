import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

# ---------------- FPA ----------------
# weights: EI low3 avg4 high6; EO low4 avg5 high7; EQ low3 avg4 high6; ILF low7 avg10 high15; EIF low5 avg7 high10
W = {'EI': {'R': 3, 'S': 4, 'T': 6}, 'EO': {'R': 4, 'S': 5, 'T': 7}, 'EQ': {'R': 3, 'S': 4, 'T': 6},
     'ILF': {'R': 7, 'S': 10, 'T': 15}, 'EIF': {'R': 5, 'S': 7, 'T': 10}}
NAM = {'R': 'Rendah', 'S': 'Sedang', 'T': 'Tinggi'}
FPA = [
    ('F1', 'Autentikasi SSO, sesi, dan pengguna', 'Login/logout SSO, device binding, profil pengguna, pengelolaan akun',
     {'EI': {'R': 3}, 'EQ': {'R': 1}, 'ILF': {'S': 1}, 'EIF': {'S': 1}}),
    ('F2', 'Sesi presensi dan geofence', 'Buka/tutup sesi, check-in GPS radius 50 m, koreksi presensi, daftar hadir',
     {'EI': {'R': 1, 'S': 3}, 'EO': {'S': 1}, 'ILF': {'S': 2}}),
    ('F3', 'QR rotasi dan anti-fraud', 'Token QR TOTP 30 detik, deteksi mock location, peringatan anomali',
     {'EI': {'R': 1}, 'EO': {'S': 1}, 'ILF': {'R': 1}}),
    ('F4', 'Integrasi SIAKAD read-only', 'Adapter API, pemetaan data, job sinkronisasi harian, log sinkronisasi',
     {'EI': {'S': 1}, 'EO': {'R': 1}, 'EIF': {'T': 1}}),
    ('F5', 'Laporan dan ekspor', 'Rekap per sesi/kelas/prodi, ekspor Excel, ekspor PDF',
     {'EI': {'R': 1}, 'EO': {'S': 2}, 'EQ': {'S': 1}}),
    ('F6', 'Dashboard admin dan master data', 'CRUD fakultas/prodi/ruang/geofence, monitoring sesi',
     {'EI': {'S': 2}, 'EQ': {'R': 1}, 'ILF': {'S': 1}}),
    ('F7', 'Izin dan notifikasi', 'Ajukan izin/sakit, unggah surat, kelola izin, notifikasi jadwal',
     {'EI': {'R': 2}, 'EO': {'R': 1}, 'ILF': {'R': 1}}),
    ('F8', 'RBAC dan audit', 'Atur peran, catat akses/koreksi, laporan audit',
     {'EI': {'R': 1}, 'EO': {'R': 1}, 'ILF': {'R': 1}}),
]


def fpa_module(rec):
    r = rec[3]
    out = {}
    for t in ['EI', 'EO', 'EQ', 'ILF', 'EIF']:
        out[t] = sum(W[t][k] * v for k, v in r.get(t, {}).items())
    return out


FPA_CALC = [(rec[0], rec[1], rec[2], rec[3], fpa_module(rec)) for rec in FPA]
UFP = sum(sum(x[4].values()) for x in FPA_CALC)
GSC = [
    ('G1', 'Komunikasi data', 4), ('G2', 'Pengolahan data terdistribusi', 3), ('G3', 'Kinerja', 4),
    ('G4', 'Konfigurasi yang intensif dipakai', 2), ('G5', 'Tingkat transaksi', 3),
    ('G6', 'Entri data online', 4), ('G7', 'Efisiensi pengguna akhir', 3), ('G8', 'Pembaruan online', 3),
    ('G9', 'Pemrosesan kompleks', 4), ('G10', 'Dapat digunakan ulang', 2), ('G11', 'Kemudahan instalasi', 2),
    ('G12', 'Kemudahan operasional', 3), ('G13', 'Banyak lokasi', 2), ('G14', 'Kemudahan perubahan', 1),
]
TDI = sum(v for _, _, v in GSC)
VAF = 0.65 + 0.01 * TDI
AFP = UFP * VAF
PROD_FPA = 6.6
EFF_FPA = AFP * PROD_FPA

# ---------------- UCP ----------------
ACTORS = [
    ('Mahasiswa', 'Interaksi GUI Android (check-in, izin, riwayat)', 'Kompleks', 3),
    ('Dosen', 'Interaksi GUI dashboard web (sesi, persetujuan izin)', 'Kompleks', 3),
    ('Admin / Biro Akademik', 'Interaksi GUI dashboard admin dan laporan', 'Kompleks', 3),
    ('Staf TIK', 'Operasi monitoring dan dukungan tahap pilot', 'Sedang', 2),
    ('Sistem SIAKAD', 'Antarmuka API read-only', 'Sederhana', 1),
    ('SSO kampus', 'Antarmuka autentikasi OIDC', 'Sederhana', 1),
]
UAW = sum(a[3] for a in ACTORS)
UCS = [
    ('UC1', 'Melakukan check-in presensi (GPS dan QR)', 'Kompleks', 15),
    ('UC2', 'Mengelola sesi presensi dan koreksi', 'Sedang', 10),
    ('UC3', 'Mengajukan dan menyetujui izin/sakit', 'Sedang', 10),
    ('UC4', 'Memantau dashboard dan mengekspor laporan', 'Kompleks', 15),
    ('UC5', 'Sinkronisasi data SIAKAD', 'Sedang', 10),
    ('UC6', 'Mengelola master data akademik dan geofence', 'Sederhana', 5),
    ('UC7', 'Mengelola pengguna, RBAC, dan audit log', 'Sedang', 10),
    ('UC8', 'Login SSO dan pengikatan perangkat', 'Sederhana', 5),
    ('UC9', 'Melihat jadwal dan riwayat kehadiran', 'Sederhana', 5),
    ('UC10', 'Menerima notifikasi dan pengingat sesi', 'Sederhana', 5),
]
UUCW = sum(u[3] for u in UCS)
UUCP = UAW + UUCW
TF = [
    ('T1', 'Sistem terdistribusi', 2, 4), ('T2', 'Waktu respons / throughput', 1, 4),
    ('T3', 'Efisiensi pengguna akhir', 1, 3), ('T4', 'Pemrosesan internal kompleks', 1, 4),
    ('T5', 'Kode dapat digunakan ulang', 1, 2), ('T6', 'Kemudahan instalasi', 0.5, 2),
    ('T7', 'Kemudahan penggunaan', 0.5, 3), ('T8', 'Portabilitas', 2, 2),
    ('T9', 'Kemudahan perubahan', 1, 3), ('T10', 'Konkurensi', 1, 3),
    ('T11', 'Fitur keamanan khusus', 1, 4), ('T12', 'Akses langsung pihak ketiga', 1, 4),
    ('T13', 'Kebutuhan pelatihan pengguna', 1, 2),
]
TFACTOR = sum(w * v for _, _, w, v in TF)
TCF = 0.6 + 0.01 * TFACTOR
EF = [
    ('E1', 'Familiaritas dengan model proyek', 1.5, 3), ('E2', 'Pengalaman aplikasi', 0.5, 3),
    ('E3', 'Pengalaman berorientasi objek', 1, 2), ('E4', 'Kemampuan analis utama', 0.5, 3),
    ('E5', 'Motivasi tim', 1, 4), ('E6', 'Stabilitas kebutuhan', 2, 2),
    ('E7', 'Pekerja paruh waktu', -1, 2), ('E8', 'Bahasa pemrograman sulit', -1, 2),
]
EFACTOR = sum(w * v for _, _, w, v in EF)
ECF = 1.4 - 0.03 * EFACTOR
UCP = UUCP * TCF * ECF
PROD_UCP = 11.2
EFF_UCP = UCP * PROD_UCP
EFF_WBS = sum(D.EFF.values())


def build():
    doc = new_document('Estimasi Ukuran dan Usaha', 'Dokumen 2 dari 8',
                       'Function Point Analysis, Use Case Points, dan rekonsiliasi bottom-up WBS — Proyek SipresMobile')

    H1(doc, '1. Tujuan, Ruang Lingkup, dan Pendekatan')
    P(doc, 'Dokumen ini mengestimasi ukuran fungsional perangkat lunak SipresMobile dan usaha (effort) yang dibutuhkan, '
           'menggunakan tiga pendekatan yang saling memeriksa: (1) Function Point Analysis (FPA) IFPUG, (2) Use Case Points '
           '(UCP), dan (3) rekonsiliasi bottom-up dari 36 work package WBS Tugas 1. Dua teknik pertama menghasilkan estimasi '
           'usaha secara independen dari ukuran fungsional; teknik ketiga berfungsi sebagai pembanding dan sumber alokasi '
           'usaha per aktivitas (A01–A36) yang dipakai pada Dokumen 3–8.', align='justify')
    P(doc, 'Ruang lingkup fungsional mengikuti batasan Tugas 1: aplikasi Android 8.0+ untuk 1.850 mahasiswa, '
           'dashboard web untuk 96 dosen dan admin/Biro Akademik, backend API, integrasi SIAKAD read-only, autentikasi SSO '
           'dan device binding, presensi berbasis geofence radius 50 meter dan QR rotasi 30 detik, pengajuan izin, laporan, '
           'serta audit trail. Aplikasi iOS dan penulisan data balik ke SIAKAD berada di luar lingkup.', align='justify')
    rows = [
        ['FPA', 'Ukuran fungsional (FP) dari transaksi dan file logis', 'UFP, VAF, AFP', 'Produktivitas jam/FP', 'Estimasi usaha produk'],
        ['UCP', 'Ukuran fungsional dari aktor dan use case', 'UAW, UUCW, TCF, ECF, UCP', 'Produktivitas jam/UCP', 'Estimasi usaha produk'],
        ['Bottom-up WBS', 'Jumlah usaha per work package Tugas 1', '36 WP = 1.184 jam', 'Tarif/histori tim', 'Acuan alokasi & rekonsiliasi'],
    ]
    add_table(doc, ['Teknik', 'Dasar ukuran', 'Keluaran ukuran', 'Faktor usaha', 'Kegunaan'], rows,
              widths=[2.5, 4.7, 3.7, 3.0, 3.1], font_size=8.5, header_size=8.5,
              align=['left', 'left', 'left', 'left', 'left'])
    caption(doc, 'Tabel 2.1 Tiga pendekatan estimasi yang digunakan')

    # Landscape for FPA detail
    new_section(doc, landscape=True)
    H1(doc, '2. Teknik 1 — Function Point Analysis (IFPUG)')
    P(doc, 'Fungsi pengguna diidentifikasi dari 36 work package dan deliverable Tugas 1, lalu dikelompokkan menjadi delapan '
           'kelompok fungsi (F1–F8). Setiap fungsi dihitung sebagai External Input (EI), External Output (EO), External Inquiry '
           '(EQ), Internal Logical File (ILF), atau External Interface File (EIF). Kompleksitas ditetapkan Rendah/Sedang/Tinggi '
           'berdasarkan jumlah field/data element dan reference file yang terlibat; bobot standar IFPUG dipakai apa adanya.', align='justify', size=9.5)

    headers = ['Kode', 'Kelompok Fungsi', 'Cakupan fungsional (fitur utama)', 'EI', 'EO', 'EQ', 'ILF', 'EIF', 'UFP']
    widths = [1.0, 4.6, 9.4, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5]
    rows = []
    for kode, nama, scope, raw, calc in FPA_CALC:
        def cell(t):
            if not raw.get(t):
                return '—'
            return ', '.join(f"{v}{k}" for k, v in raw[t].items())
        ufp = sum(calc.values())
        rows.append([kode, nama, scope, cell('EI'), cell('EO'), cell('EQ'), cell('ILF'), cell('EIF'), H.fnum(ufp)])
    total_by = {t: sum(x[4][t] for x in FPA_CALC) for t in ['EI', 'EO', 'EQ', 'ILF', 'EIF']}
    rows.append(['', '**Total UFP**', f'**{H.fnum(UFP)} FP berbobot**', f"**{total_by['EI']}**", f"**{total_by['EO']}**",
                 f"**{total_by['EQ']}**", f"**{total_by['ILF']}**", f"**{total_by['EIF']}**", f'**{H.fnum(UFP)}**'])
    add_table(doc, headers, rows, widths=widths, font_size=7.6, header_size=7.6,
              align=['center', 'left', 'left', 'center', 'center', 'center', 'center', 'center', 'right'])
    caption(doc, 'Tabel 2.2 Perhitungan Unadjusted Function Points (UFP). Notasi: angka = jumlah fungsi, R = Rendah, S = Sedang, T = Tinggi')

    # explain weights summary table
    H2(doc, '2.1 Rekapitulasi Bobot dan Kontribusi UFP')
    rows = []
    for t, name in [('EI', 'External Input'), ('EO', 'External Output'), ('EQ', 'External Inquiry'),
                    ('ILF', 'Internal Logical File'), ('EIF', 'External Interface File')]:
        cnt = {k: sum(raw.get(t, {}).get(k, 0) for _, _, _, raw, _ in FPA_CALC) for k in 'RST'}
        wts = ', '.join(f"{k}:{W[t][k]}" for k in 'RST')
        rows.append([t, name, f"{cnt['R']} / {cnt['S']} / {cnt['T']}", wts, H.fnum(total_by[t]),
                     f"{total_by[t] / UFP * 100:.1f}%"])
    rows.append(['**Total**', '**Unadjusted Function Points**', '**—**', '**—**', f'**{H.fnum(UFP)}**', '**100,0%**'])
    add_table(doc, ['Tipe', 'Nama', 'Jumlah R / S / T', 'Bobot (R/S/T)', 'Kontribusi (FP)', 'Proporsi'], rows,
              widths=[1.7, 5.5, 4.2, 4.6, 4.2, 2.5], font_size=8.5, header_size=8.5,
              align=['center', 'left', 'center', 'center', 'right', 'right'])
    caption(doc, 'Tabel 2.3 Rekapitulasi jumlah fungsi dan bobot IFPUG per tipe')
    P(doc, f'Total UFP = {total_by["EI"]} + {total_by["EO"]} + {total_by["EQ"]} + {total_by["ILF"]} + {total_by["EIF"]} = '
           f'**{H.fnum(UFP)} FP**. File logis terbesar adalah data sesi presensi, kehadiran, izin, pengguna/peran, master data '
           'akademik, token QR, dan audit log; antarmuka eksternal adalah SIAKAD dan SSO kampus.', align='justify', size=9.5)

    # GSC back to portrait? Keep landscape maybe table narrow; better new portrait section
    new_section(doc, landscape=False)
    H2(doc, '2.2 Nilai Faktor Karakteristik Umum (VAF)')
    P(doc, 'Empat belas karakteristik umum sistem dinilai 0–5 sesuai IFPUG. Nilai 0 berarti tidak berpengaruh, 3 berarti '
           'sedang, 5 berarti sangat berpengaruh. Total derajat pengaruh (TDI) menentukan VAF = 0,65 + 0,01 × TDI.', align='justify')
    half = 7
    g_left = GSC[:half]
    g_right = GSC[half:]
    rows = []
    for i in range(half):
        a = g_left[i]
        b = g_right[i]
        rows.append([a[0], a[1], str(a[2]), b[0], b[1], str(b[2])])
    rows.append(['**Total**', f'**TDI = {TDI}**', '', '', '', ''])
    add_table(doc, ['Kode', 'Karakteristik umum', 'Nilai', 'Kode', 'Karakteristik umum', 'Nilai'], rows,
              widths=[1.4, 5.2, 1.4, 1.4, 5.2, 1.4], font_size=8.2, header_size=8.2,
              align=['center', 'left', 'center', 'center', 'left', 'center'])
    caption(doc, 'Tabel 2.4 Penilaian 14 karakteristik umum sistem SipresMobile')
    note_box(doc, f'**VAF = 0,65 + 0,01 × {TDI} = {VAF:.2f}**  →  sistem SipresMobile sedikit di atas rata-rata kompleksitas '
                 'karena integrasi SIAKAD/SSO, keamanan privasi, dan pemrosesan geofence/QR. Nilai GSC bersifat penilaian tim '
                 'dan disetujui PM pada baseline perencanaan M2.', fill='EAF1FB', border='5B7DB1')

    H2(doc, '2.3 Adjusted Function Points dan Estimasi Usaha FPA')
    rows = [
        ['UFP (Unadjusted Function Point)', H.fnum(UFP, 2), 'Tabel 2.2–2.3'],
        ['VAF (Value Adjustment Factor)', f'{VAF:.2f}', f'0,65 + 0,01 × {TDI}'],
        ['AFP = UFP × VAF', H.fnum(AFP, 2), f'{H.fnum(UFP, 2)} × {VAF:.2f}'],
        ['Produktivitas tim (jam per FP)', f'{PROD_FPA:.1f}', 'Asumsi terkalibrasi tim (lihat Subbagian 5)'],
        ['Estimasi usaha FPA (jam)', H.fnum(EFF_FPA, 1), f'{H.fnum(AFP, 2)} × {PROD_FPA:.1f}'],
        ['Estimasi usaha FPA (hari-orang 7 jam)', H.fnum(EFF_FPA / 7, 1), 'Dibagi 7 jam/hari kerja'],
    ]
    add_table(doc, ['Komponen', 'Nilai', 'Rumus / sumber'], rows, widths=[6.2, 3.2, 7.6], font_size=8.8, header_size=8.8,
              align=['left', 'right', 'left'])
    caption(doc, 'Tabel 2.5 Perhitungan AFP dan estimasi usaha dengan FPA')

    # UCP landscape
    new_section(doc, landscape=True)
    H1(doc, '3. Teknik 2 — Use Case Points (UCP)')
    P(doc, 'UCP menghitung ukuran dari sisi aktor dan use case. Aktor diberi bobot Sederhana=1 (antarmuka API/protokol), '
           'Sedang=2 (antarmuka interaktif berbasis teks/prosedur), Kompleks=3 (antarmuka grafis). Use case diberi bobot '
           'Sederhana=5, Sedang=10, Kompleks=15 berdasarkan jumlah langkah, aktor yang terlibat, dan titik ekstensi.', align='justify', size=9.5)

    H2(doc, '3.1 Aktor dan Unadjusted Actor Weight (UAW)')
    rows = [[a[0], a[1], a[2], str(a[3])] for a in ACTORS]
    rows.append(['**Total UAW**', '', '', f'**{UAW}**'])
    add_table(doc, ['Aktor', 'Peran terhadap sistem', 'Klasifikasi', 'Bobot'], rows, widths=[4.0, 11.5, 3.4, 2.0],
              font_size=8.6, header_size=8.6, align=['left', 'left', 'center', 'center'])
    caption(doc, 'Tabel 2.6 Aktor dan bobot UAW')

    H2(doc, '3.2 Use Case dan Unadjusted Use Case Weight (UUCW)')
    rows = [[u[0], u[1], u[2], str(u[3])] for u in UCS]
    rows.append(['**Total UUCW**', '', '', f'**{UUCW}**'])
    add_table(doc, ['Kode', 'Use case', 'Klasifikasi', 'Bobot'], rows, widths=[1.4, 13.5, 3.0, 2.0],
              font_size=8.6, header_size=8.6, align=['center', 'left', 'center', 'center'])
    caption(doc, 'Tabel 2.7 Daftar use case dan bobot UUCW')
    P(doc, f'UUCP = UAW + UUCW = {UAW} + {UUCW} = **{UUCP} UUCP**.', size=9.5)

    H2(doc, '3.3 Technical Complexity Factor (TCF)')
    rows = []
    for i in range(0, len(TF), 2):
        a = TF[i]
        b = TF[i + 1] if i + 1 < len(TF) else ('', '', 0, 0)
        rows.append([a[0], a[1], str(a[2]), str(a[3]), str(b[0]), b[1], str(b[2]) if b[1] else '', str(b[3]) if b[1] else ''])
    rows.append(['**Total TFactor**', '', '', '', '', '', '', f'**{TFACTOR:g}**'])
    add_table(doc, ['Kode', 'Faktor teknis', 'Bobot', 'Nilai', 'Kode', 'Faktor teknis', 'Bobot', 'Nilai'], rows,
              widths=[1.2, 5.6, 1.3, 1.3, 1.2, 5.6, 1.3, 1.3], font_size=8.0, header_size=8.0,
              align=['center', 'left', 'center', 'center', 'center', 'left', 'center', 'center'])
    caption(doc, 'Tabel 2.8 Technical Complexity Factor (TCF)')
    P(doc, f'TFactor = Σ (bobot × nilai) = {TFACTOR:g};  TCF = 0,6 + 0,01 × {TFACTOR:g} = **{TCF:.4f}**.', size=9.5)

    H2(doc, '3.4 Environmental Complexity Factor (ECF)')
    rows = []
    for i in range(0, len(EF), 2):
        a = EF[i]
        b = EF[i + 1] if i + 1 < len(EF) else ('', '', 0, 0)
        rows.append([a[0], a[1], str(a[2]), str(a[3]), str(b[0]), b[1], str(b[2]) if b[1] else '', str(b[3]) if b[1] else ''])
    rows.append(['**Total EFactor**', '', '', '', '', '', '', f'**{EFACTOR:g}**'])
    add_table(doc, ['Kode', 'Faktor lingkungan', 'Bobot', 'Nilai', 'Kode', 'Faktor lingkungan', 'Bobot', 'Nilai'], rows,
              widths=[1.2, 5.6, 1.3, 1.3, 1.2, 5.6, 1.3, 1.3], font_size=8.0, header_size=8.0,
              align=['center', 'left', 'center', 'center', 'center', 'left', 'center', 'center'])
    caption(doc, 'Tabel 2.9 Environmental Complexity Factor (ECF)')
    P(doc, f'EFactor = Σ (bobot × nilai) = {EFACTOR:g};  ECF = 1,4 − 0,03 × {EFACTOR:g} = **{ECF:.4f}**. Nilai E7 dan E8 '
           'negatif karena desainer UX bekerja paruh waktu dan tim memakai Kotlin/Jetpack Compose serta framework web yang '
           'memiliki kurva belajar menengah.', size=9.5)

    doc.add_page_break()
    H2(doc, '3.5 Use Case Points dan Estimasi Usaha UCP')
    rows = [
        ['UUCP', str(UUCP), f'UAW {UAW} + UUCW {UUCW}'],
        ['TCF', f'{TCF:.4f}', f'0,6 + 0,01 × {TFACTOR:g}'],
        ['ECF', f'{ECF:.4f}', f'1,4 − 0,03 × {EFACTOR:g}'],
        ['UCP = UUCP × TCF × ECF', f'{UCP:.2f}', f'{UUCP} × {TCF:.4f} × {ECF:.4f}'],
        ['Produktivitas tim (jam per UCP)', f'{PROD_UCP:.1f}', 'Asumsi terkalibrasi tim (lihat Subbagian 5)'],
        ['Estimasi usaha UCP (jam)', H.fnum(EFF_UCP, 1), f'{UCP:.2f} × {PROD_UCP:.1f}'],
        ['Estimasi usaha UCP (hari-orang 7 jam)', H.fnum(EFF_UCP / 7, 1), 'Dibagi 7 jam/hari kerja'],
    ]
    add_table(doc, ['Komponen', 'Nilai', 'Rumus / sumber'], rows, widths=[9.0, 4.0, 11.2], font_size=8.8, header_size=8.8,
              align=['left', 'right', 'left'])
    caption(doc, 'Tabel 2.10 Perhitungan UCP dan estimasi usaha')

    # Landscape reconciliation? Better portrait
    new_section(doc, landscape=False)
    H1(doc, '4. Rekonsiliasi Ketiga Estimasi')
    P(doc, 'Ketiga estimasi dibandingkan terhadap usaha bottom-up WBS Tugas 1 sebesar 1.184 jam. Karena kedua metode '
           'fungsional memakai asumsi produktivitas yang berbeda satuan, keduanya tidak boleh dirata-ratakan langsung tanpa '
           'rekonsiliasi; yang dibandingkan adalah hasil akhir jam usaha dan selisih relatifnya.', align='justify')
    avg_est = (EFF_FPA + EFF_UCP) / 2
    rows = [
        ['FPA', f'{UFP} FP × {VAF:.2f} = {AFP:.2f} FP', f'{PROD_FPA:.1f} jam/FP', H.fnum(EFF_FPA, 1),
         f'{EFF_FPA - EFF_WBS:+,.1f}'.replace(',', '.'), f'{(EFF_FPA - EFF_WBS) / EFF_WBS * 100:+.2f}%'.replace('.', ',')],
        ['UCP', f'{UUCP} UUCP → {UCP:.2f} UCP', f'{PROD_UCP:.1f} jam/UCP', H.fnum(EFF_UCP, 1),
         f'{EFF_UCP - EFF_WBS:+,.1f}'.replace(',', '.'), f'{(EFF_UCP - EFF_WBS) / EFF_WBS * 100:+.2f}%'.replace('.', ',')],
        ['Bottom-up WBS', '36 WP (acuan)', 'Tarif & jam per WP', H.fnum(EFF_WBS, 1), '0,0', '0,00%'],
        ['Rata-rata FPA & UCP', '—', '—', H.fnum(avg_est, 1), f'{avg_est - EFF_WBS:+,.1f}'.replace(',', '.'),
         f'{(avg_est - EFF_WBS) / EFF_WBS * 100:+.2f}%'.replace('.', ',')],
    ]
    add_table(doc, ['Metode', 'Ukuran', 'Faktor usaha', 'Estimasi (jam)', 'Selisih vs WBS (jam)', 'Selisih (%)'], rows,
              widths=[2.6, 3.7, 2.7, 2.4, 2.7, 2.9], font_size=8.4, header_size=8.4,
              align=['left', 'left', 'center', 'right', 'right', 'right'])
    caption(doc, 'Tabel 2.11 Perbandingan dan rekonsiliasi estimasi usaha')

    rows = [
        ['Produktivitas FPA 6,6 jam/FP', 'Antara 5,9 dan 7,3 jam/FP', f'{H.fnum(EFF_FPA * 0.9, 0)} – {H.fnum(EFF_FPA * 1.1, 0)} jam',
         f'±{H.fnum(EFF_FPA * 0.1, 0)} jam (±10%)'],
        ['Produktivitas UCP 11,2 jam/UCP', 'Antara 10,1 dan 12,3 jam/UCP', f'{H.fnum(EFF_UCP * 0.9, 0)} – {H.fnum(EFF_UCP * 1.1, 0)} jam',
         f'±{H.fnum(EFF_UCP * 0.1, 0)} jam (±10%)'],
        ['Bottom-up WBS', 'Acuan baseline', '1.184 jam', '0 jam'],
    ]
    add_table(doc, ['Parameter', 'Rentang uji', 'Estimasi usaha', 'Rentang ketidakpastian'], rows,
              widths=[4.6, 4.0, 4.3, 4.1], font_size=8.4, header_size=8.4, align=['left', 'left', 'right', 'right'])
    caption(doc, 'Tabel 2.12 Analisis sensitivitas produktivitas ±10%')

    P(doc, f'Hasil: FPA menghasilkan {H.fnum(EFF_FPA, 1)} jam (selisih +{H.fnum(EFF_FPA - EFF_WBS, 1)} jam atau '
           f'+{(EFF_FPA - EFF_WBS) / EFF_WBS * 100:.2f}% terhadap WBS), UCP menghasilkan {H.fnum(EFF_UCP, 1)} jam '
           f'(selisih +{H.fnum(EFF_UCP - EFF_WBS, 1)} jam atau +{(EFF_UCP - EFF_WBS) / EFF_WBS * 100:.2f}%), dan '
           'keduanya konvergen dalam batas ±1% terhadap bottom-up 1.184 jam. Karena itu estimasi baseline yang dipakai pada '
           'Dokumen 3–7 adalah **1.184 jam** (bottom-up WBS), yang telah divalidasi oleh dua metode fungsional independen. '
           'Alokasi usaha per aktivitas dan per peran mengikuti data WBS pada Dokumen 1 dan 6.', align='justify')

    H1(doc, '5. Basis Estimasi, Asumsi, dan Ketidakpastian')
    P(doc, 'Seluruh angka pada dokumen ini adalah estimasi perencanaan (bukan realisasi) dan bersumber dari data internal '
           'proyek. Asumsi yang dipakai dinyatakan terbuka agar dapat diverifikasi pada Tugas 3:', align='justify')
    bullets(doc, [
        '**Basis ukuran:** 36 work package dan deliverable Tugas 1; batasan lingkup Android 8.0+, SIAKAD read-only, '
        'pilot dua fakultas (48 kelas, 96 dosen, 1.850 mahasiswa), data lokasi UU PDP.',
        f'**Basis FPA:** pembagian fungsi F1–F8 diturunkan dari fitur pada uraian WP Tugas 1; kompleksitas Rendah/Sedang/Tinggi '
        f'ditetapkan berdasarkan jumlah field dan file yang dirujuk; GSC dinilai konsensus tim (TDI {TDI}).',
        f'**Basis UCP:** aktor dan use case berasal dari aktor Tugas 1 (mahasiswa, dosen, admin/Biro Akademik, TIK, SIAKAD, SSO) '
        f'dan alur utama pada deliverable; nilai TCF/ECF mengikuti pengalaman tim.',
        f'**Produktivitas:** {PROD_FPA:.1f} jam/FP dan {PROD_UCP:.1f} jam/UCP adalah asumsi nominal tim yang dikalibrasi '
        'dari karakter tim mahasiswa lima orang dengan framework open-source, komponen siap pakai, dan pengalaman dua proyek '
        'kampus sebelumnya; nilai ini belum merupakan data historis teraudit.',
        '**Ketidakpastian:** rentang ±10% produktivitas menghasilkan rentang ±116–125 jam; ketidakpastian terbesar ada pada '
        'integrasi SIAKAD (R1), akurasi GPS (R2), dan adopsi pengguna (R3). Risiko ini ditangani pada risk register dan '
        'akan dihitung ulang dengan data aktual pada Tugas 3.',
        '**Batas metode:** FPA/UCP mengukur ukuran fungsional perangkat lunak; manajemen proyek, dokumentasi, pelatihan, '
        'sosialisasi, dan dukungan pilot tidak sepenuhnya terwakili oleh FP/use case, sehingga bottom-up WBS tetap menjadi '
        'baseline tunggal untuk penjadwalan dan biaya.',
    ], size=9.5)

    H1(doc, '6. Kesesuaian dengan Aturan 8/80 dan Distribusi Usaha')
    P(doc, 'Sebaran usaha per work package telah diperiksa pada Tugas 1 dan konsisten dengan estimasi ini: seluruh 36 WP '
           'berada pada rentang 16–56 jam (di dalam batas 8–80 jam). Distribusi usaha per fase menjadi dasar alokasi biaya '
           'pada Dokumen 7 dan beban sumber daya pada Dokumen 6.', align='justify')
    rows = []
    for ph in ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7']:
        eff = D.PHASE_EFFORT[ph]
        rows.append([ph, D.PHASE[ph], H.fnum(eff), f'{eff / EFF_WBS * 100:.2f}%', H.fnum(eff / 7, 1)])
    rows.append(['**Total**', '', f'**{H.fnum(EFF_WBS)}**', '**100,00%**', f'**{H.fnum(EFF_WBS / 7, 1)}**'])
    add_table(doc, ['Kode', 'Fase', 'Usaha (jam)', 'Proporsi', 'Setara hari-orang (7 jam)'], rows,
              widths=[1.4, 6.2, 3.0, 2.8, 3.6], font_size=8.6, header_size=8.6,
              align=['center', 'left', 'right', 'right', 'right'])
    caption(doc, 'Tabel 2.13 Distribusi usaha baseline per fase WBS')

    doc.save(f'{OUT}/Dokumen2_Estimasi_Ukuran_Usaha_SipresMobile.docx')
    print('doc2 saved', 'UFP', UFP, 'VAF', VAF, 'AFP', AFP, 'EFF_FPA', EFF_FPA, 'UCP', UCP, 'EFF_UCP', EFF_UCP)
    return {'UFP': UFP, 'VAF': VAF, 'AFP': AFP, 'EFF_FPA': EFF_FPA, 'TDI': TDI, 'TFACTOR': TFACTOR,
            'TCF': TCF, 'EFACTOR': EFACTOR, 'ECF': ECF, 'UAW': UAW, 'UUCW': UUCW, 'UCP': UCP, 'EFF_UCP': EFF_UCP}


if __name__ == '__main__':
    build()
