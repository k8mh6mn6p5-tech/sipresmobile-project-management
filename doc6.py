import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

UX_C = {'A05', 'A17', 'A18', 'A19', 'A20', 'A21', 'A22', 'A23', 'A24', 'A25', 'A26', 'A33', 'A34', 'A35'}
SPONSOR_C = {'A02', 'A04', 'A09', 'A30', 'A35', 'A36'}

LEVELING_ACTIONS = [
    ['L1', 'Reassign A11 (1.3.2) dari A ke B', 'B', 'Beban A pada W11–W12 turun; B mendapat 36 jam yang tersebar '
     'di W11–W12 setelah perataan; keahlian SSO/Android B sesuai.', 'A11: A→B', 'M1–M7 tetap; A11 tetap kritis'],
    ['L2', 'Reassign A15 (1.3.6) dari A ke C', 'C', 'A turun 36 jam pada puncak backend; C memiliki kapasitas di W10 '
     'dan keahlian API/laporan.', 'A15: A→C', 'M3 tetap 19 Mar 2027'],
    ['L3', 'Reassign A26 (1.5.4) dari C ke A', 'A', 'Mengurangi beban C pada W13–W14; A mengerjakan laporan '
     'real-time setelah backend selesai.', 'A26: C→A', 'M4 tetap 9 Apr 2027'],
    ['L4', 'Reassign A29 (1.6.3) dari B ke C', 'C', 'Menghindari B 47 jam pada W11; C menjalankan uji lapangan GPS '
     'sesuai pengalaman QA.', 'A29: B→C', 'M5 tetap 30 Apr 2027'],
    ['L5', 'Reassign A33 (1.7.2) dari PM ke C', 'C', 'PM terbebas dari 32 jam pelatihan; C menyusun materi dan '
     'melatih dosen/admin.', 'A33: PM→C', 'M6 tetap 3 Mei 2027'],
    ['L6', 'Reassign A36 (1.7.5) dari PM ke A', 'A', 'Menurunkan puncak PM W12–W16; A menyerahkan dokumentasi '
     'teknis dan berita acara.', 'A36: PM→A', 'M7 tetap 21 Mei 2027'],
    ['L7', 'Dukungan C 12 jam pada A04 (1.1.4)', 'C', 'PM hanya 4 jam pada A04; C membantu administrasi perubahan '
     'dan penutupan. Total A04 tetap 16 jam.', 'A04: PM 4 jam + C 12 jam', 'M7 tetap; A04 kritis mulai 12 Mei 2027'],
    ['L8', 'Perataan A03 LOE 32 jam sepanjang 71 hari', 'PM', 'Beban PM A03 hanya ±2,25 jam/pekan, bukan 32 jam '
     'dalam satu pekan; konsisten dengan fungsi monitoring berkelanjutan.', 'A03: LOE 71 hari', 'Tidak mengubah M1–M7'],
    ['L9', 'Koreksi durasi A20 8→7 hari dan A35 15→10 hari', 'B, PM', 'Usaha tetap (48 jam); durasi lebih pendek '
     'menaikkan intensitas harian namun menyebar beban ke pekan yang kapasitasnya tersedia.', 'A20: 7 hari; A35: 10 hari',
     'M7 tetap; A20 dan A35 tetap kritis'],
    ['L10', 'Pergeseran aktivitas non-kritis dalam float', 'PM, A, B, C', 'A02, A12, A13, A14, A15, A16, A23, A24, '
     'A25, A27, A34 dijadwalkan ulang dalam batas TF untuk meratakan beban mingguan tanpa menunda M7.', 'Lihat Tabel 6.5–6.6',
     'Tidak ada milestone yang bergeser'],
]


def act_roles(a):
    d = {r: 0.0 for r in D.RES}
    own = a[3]
    sup = dict(a[6])
    d[own] = a[4] - sum(sup.values())
    for r, h in sup.items():
        d[r] += h
    return d


def cap_cell(val, cap):
    txt = H.fnum(val, 1)
    if val > cap + 1e-6:
        return '**' + txt + ' ▲**'
    return txt


def week_label(w):
    for wk, mon, days in D.WEEKS:
        if wk == w:
            return f'W{w}'
    return f'W{w}'


def build():
    doc = new_document('Resource Plan', 'Dokumen 6 dari 8',
                       'Resource Breakdown Structure, Kebutuhan Sumber Daya per Aktivitas, Matriks RACI, '
                       'Histogram, dan Resource Leveling — Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Pendekatan')
    P(doc, 'Dokumen ini merencanakan sumber daya manusia proyek SipresMobile: menetapkan Resource Breakdown '
           'Structure (RBS), kebutuhan jam per aktivitas dan per peran, matriks tanggung jawab RACI, histogram beban '
           'sebelum dan sesudah leveling, serta dampak leveling terhadap jadwal. Sumber daya non-SDM (cloud, lisensi, '
           'vendor) dicatat pada RBS sebagai dukungan eksternal dan biayanya dibahas pada Dokumen 7.', align='justify')
    P(doc, 'Ada lima peran internal: Project Manager (PM), Anggota A (backend dan integrasi), Anggota B (Android dan '
           'uji lapangan), Anggota C (analisis, dashboard, dan QA), serta UX Designer paruh waktu. Total usaha '
           'baseline adalah 1.184 jam dengan komposisi PM 192 jam, A 336 jam, B 296 jam, C 304 jam, dan UX 56 jam. '
           'Kapasitas operasional yang dipakai untuk leveling adalah 35 jam/pekan untuk PM, A, B, C dan 28 jam/pekan '
           'untuk UX; angka ini merupakan koreksi terhadap asumsi kapasitas Tugas 1 dan dijelaskan pada Log Perubahan '
           'Dokumen 8.', align='justify')

    H1(doc, '2. Resource Breakdown Structure (RBS)')
    P(doc, 'RBS disusun menurut kelompok sumber daya yang benar-benar dipakai proyek. Level 1 memisahkan sumber daya '
           'internal tim inti dari dukungan eksternal dan non-SDM; level 2 menunjukkan personel atau penyedia yang '
           'bertanggung jawab pada kelompok pekerjaan tertentu.', align='justify')
    rows = [
        ['0', 'Proyek SipresMobile', 'PM (akuntabel)', 'Seluruh sumber daya proyek', '1.184 jam', '—'],
        ['1', 'Manajemen proyek', 'PM', 'Tata kelola, jadwal, risiko, perubahan, penutupan, DPIA', '192 jam', '35 jam/pekan'],
        ['2', 'Analisis dan desain', 'UX Designer; Anggota A/B/C; PM', 'SRS, UX/UI, arsitektur, aturan geofence, DPIA',
         '168 jam', '35 jam/pekan (UX 28)'],
        ['2.1', 'Desain pengalaman pengguna', 'UX Designer', 'Riset, wireframe, prototipe, uji kegunaan', '56 jam', '28 jam/pekan'],
        ['2.2', 'Analisis kebutuhan dan proses', 'Anggota C', 'Elisitasi, SRS', '40 jam', '35 jam/pekan'],
        ['2.3', 'Arsitektur dan aturan presensi', 'Anggota A; Anggota B', 'Arsitektur, model data, aturan geofence', '56 jam', '35 jam/pekan'],
        ['2.4', 'Privasi dan DPIA', 'PM', 'DPIA dan persetujuan privasi', '16 jam', '35 jam/pekan'],
        ['3', 'Backend dan integrasi', 'Anggota A; Anggota B; Anggota C', 'Infrastruktur, API, SIAKAD, SSO, RBAC, laporan',
         '248 jam', '35 jam/pekan'],
        ['3.1', 'Backend dan integrasi data', 'Anggota A', 'Pipeline, sesi, geofence, QR, SIAKAD, RBAC', '176 jam', '35 jam/pekan'],
        ['3.2', 'Autentikasi dan API laporan', 'Anggota B; Anggota C', 'SSO/device binding (36 jam); API rekap dan ekspor (36 jam)',
         '72 jam', '35 jam/pekan'],
        ['4', 'Aplikasi Android', 'Anggota B', 'Proyek Android, login, jadwal, check-in, izin, rilis', '196 jam', '35 jam/pekan'],
        ['5', 'Dashboard web', 'Anggota C; Anggota A', 'Dashboard dosen/admin/master data (104 jam); laporan real-time (32 jam)',
         '136 jam', '35 jam/pekan'],
        ['6', 'Pengujian dan jaminan mutu', 'Anggota C; Anggota B; Anggota A; PM', 'Test plan, uji fungsional, uji GPS, UAT, keamanan',
         '172 jam', '35 jam/pekan'],
        ['7', 'Peluncuran dan adopsi', 'Anggota A; Anggota C; PM', 'Cut-over, pelatihan, sosialisasi, pilot, serah terima',
         '160 jam', '35 jam/pekan'],
        ['8', 'Dukungan eksternal dan non-SDM', 'Sponsor/DPO, TIK/SIAKAD, vendor, penyedia cloud', 'Persetujuan, API, '
         'uji keamanan, infrastruktur, lisensi', 'Rp11.500.000', '—'],
        ['8.1', 'Sponsor dan DPO', 'Sponsor; DPO kampus', 'Gate review milestone, persetujuan DPIA', 'Tidak dihonor', '—'],
        ['8.2', 'TIK dan pengelola SIAKAD', 'Staf TIK', 'Akses API read-only, koordinasi cut-over', 'Tidak dihonor', '—'],
        ['8.3', 'Vendor uji keamanan', 'Pihak ketiga', 'Uji penetrasi ringan (A31)', 'Rp2.000.000', '—'],
        ['8.4', 'Cloud, lisensi, domain', 'Penyedia layanan', 'Server, storage, tools desain, Play Store, SSL, domain', 'Rp9.500.000', '—'],
    ]
    add_table(doc, ['Kode', 'Elemen RBS', 'Personel / penyedia', 'Cakupan pekerjaan', 'Alokasi', 'Kapasitas'], rows,
              widths=[1.0, 3.7, 3.9, 5.4, 1.9, 1.9], font_size=7.6, header_size=7.6,
              align=['center', 'left', 'left', 'left', 'right', 'center'])
    caption(doc, 'Tabel 6.1 Resource Breakdown Structure proyek SipresMobile')

    doc.add_page_break()
    H1(doc, '3. Peran, Kapasitas, dan Pemanfaatan')
    P(doc, 'Kapasitas 35 jam/pekan untuk empat peran dan 28 jam/pekan untuk UX adalah batas atas yang boleh '
           'dialokasikan agar tim tetap menyelesaikan studi dan kegiatan lain. Kapasitas bukan target pemanfaatan; '
           'pemanfaatan aktual ditentukan oleh usaha baseline 1.184 jam yang tersebar dalam 16 pekan.', align='justify')
    rows = []
    for r in D.RES:
        hrs = D.ROLE_HOURS[r]
        fokus = {'PM': 'Tata kelola dan administrasi proyek', 'A': 'Backend, integrasi, arsitektur',
                 'B': 'Android, SSO, uji lapangan', 'C': 'Analisis, dashboard, QA, pelatihan',
                 'UX': 'Desain UX/UI (paruh waktu)'}[r]
        rows.append([H.short_role(r), fokus, H.fnum(hrs), H.fnum(hrs / 16, 1), str(D.CAP[r]),
                     f'{hrs / (D.CAP[r] * 16) * 100:.1f}%', H.fnum(D.RATE[r])])
    rows.append(['**Total**', '', f'**{H.fnum(sum(D.ROLE_HOURS.values()))}**', f'**{H.fnum(sum(D.ROLE_HOURS.values()) / 16, 1)}**',
                 '—', '—', '—'])
    add_table(doc, ['Peran', 'Fokus utama', 'Total jam', 'Rata-rata jam/pekan', 'Kapasitas/pekan', 'Pemanfaatan kapasitas',
                    'Tarif (Rp/jam)'], rows, widths=[1.6, 4.3, 1.6, 2.1, 1.9, 2.2, 2.0],
              font_size=8.2, header_size=8.0, align=['center', 'left', 'right', 'right', 'center', 'center', 'right'])
    caption(doc, 'Tabel 6.2 Kapasitas, pemanfaatan, dan tarif per peran (16 pekan)')

    # Landscape resource needs per activity
    new_section(doc, landscape=True)
    H1(doc, '4. Kebutuhan Sumber Daya per Aktivitas')
    P(doc, 'Tabel 6.3 memecah usaha setiap aktivitas ke dalam jam per peran. Kolom PM, A, B, C, dan UX diisi jam yang '
           'dialokasikan; PIC aktivitas tercantum pada kolom PIC dan total jam sama dengan usaha baseline pada '
           'Dokumen 1. Satu-satunya aktivitas dengan dukungan lintas peran adalah A04 (PM 4 jam, C 12 jam); aktivitas '
           'lain dikerjakan oleh PIC-nya masing-masing.', align='justify', size=9.5)
    headers = ['ID', 'WBS', 'Aktivitas', 'PIC', 'PM', 'A', 'B', 'C', 'UX', 'Total jam', 'Durasi (hk)']
    widths = [1.1, 1.2, 10.4, 1.4, 1.4, 1.4, 1.4, 1.4, 1.4, 1.7, 1.5]
    rows = []
    for a in D.ACTS:
        rh = act_roles(a)
        def cell(r):
            return H.fnum(rh[r]) if rh[r] else '–'
        rows.append([a[0], a[1], a[2], a[3]] + [cell(r) for r in D.RES] + [H.fnum(a[4]), str(a[5])])
    rows.append(['', '', '**Total jam per peran**', '', *[f'**{H.fnum(D.ROLE_HOURS[r])}**' for r in D.RES],
                 f'**{H.fnum(sum(D.ROLE_HOURS.values()))}**', ''])
    add_table(doc, headers, rows, widths=widths, font_size=7.7, header_size=7.7,
              align=['center', 'center', 'left', 'center', 'right', 'right', 'right', 'right', 'right', 'right', 'center'])
    caption(doc, 'Tabel 6.3 Kebutuhan jam per aktivitas dan per peran')

    # Landscape RACI
    new_section(doc, landscape=True)
    H1(doc, '5. Matriks RACI')
    P(doc, 'Matriks RACI memakai konvensi: R (Responsible) = pihak yang mengerjakan, A (Accountable) = pihak yang '
           'bertanggung jawab akhir, C (Consulted) = memberi masukan atau persetujuan, I (Informed) = diberi informasi. '
           'PM adalah accountable untuk seluruh aktivitas; bila PM menjadi PIC, PM ditulis R/A. Peran pendukung pada '
           'A04 (C) ditulis R karena mengerjakan 12 jam dukungan. UX Designer diberi C pada aktivitas yang memuat '
           'antarmuka pengguna, dan Sponsor/DPO diberi C pada gate persetujuan (baseline, DPIA, UAT, pilot, serah '
           'terima).', align='justify', size=9.3)
    headers = ['ID', 'WBS', 'Aktivitas', 'PM', 'A', 'B', 'C', 'UX', 'Sponsor/DPO']
    widths = [1.1, 1.2, 13.0, 1.7, 1.7, 1.7, 1.7, 1.7, 2.7]
    rows = []
    fills = {}
    for i, a in enumerate(D.ACTS):
        aid = a[0]
        own = a[3]
        sup = [r for r, h in a[6]]
        cells = []
        for r in ['PM', 'A', 'B', 'C', 'UX']:
            codes = []
            if r == 'PM':
                codes.append('A')
            if r == own:
                codes.insert(0, 'R') if own == 'PM' else codes.append('R')
            if r in sup:
                codes.append('R') if r != 'PM' else None
            if r == 'UX' and aid in UX_C and r != own:
                codes.append('C')
            if not codes:
                codes.append('I')
            cells.append('/'.join(dict.fromkeys(codes)))
        sp = 'C' if aid in SPONSOR_C else 'I'
        rows.append([aid, a[1], a[2]] + cells + [sp])
    add_table(doc, headers, rows, widths=widths, font_size=7.5, header_size=7.5,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'center', 'center'])
    caption(doc, 'Tabel 6.4 Matriks RACI 36 aktivitas (R = responsible, A = accountable, C = consulted, I = informed)')
    P(doc, 'Catatan: tidak ada aktivitas yang memiliki lebih dari satu A. Total peran R konsisten dengan Tabel 6.3, '
           'kecuali A04 yang memiliki dua R (PM dan C) karena dukungan 12 jam C. Untuk aktivitas yang hanya memiliki '
           'satu pelaksana, peran lain bersifat I (informed) atau C (consulted) sesuai kebutuhan koordinasi.', align='justify', size=9.0)

    # Portrait histogram
    new_section(doc, landscape=False)
    H1(doc, '6. Resource Histogram Sebelum dan Sesudah Leveling')
    P(doc, 'Histogram membandingkan beban mingguan tiap peran (jam/pekan) terhadap kapasitasnya. Gambar 6.1 adalah '
           'kondisi sebelum leveling, yaitu jadwal dan penugasan versi Tugas 1: puncak beban PM mencapai 55,9 jam '
           '(W15), A mencapai 60,0 jam (W4), B 47,0 jam (W11), dan C 37,7 jam (W10), semuanya di atas kapasitas. '
           'Gambar 6.2 adalah kondisi sesudah leveling dengan penugasan dan jadwal baseline Dokumen 5: tidak ada '
           'pekan yang melebihi kapasitas; puncak PM 34,3, A 33,3, B 34,3, C 32,0, dan UX 28,0 jam.', align='justify', size=9.3)
    add_image(doc, f'{OUT}/hist_before.png', width_cm=12.2,
              cap='Gambar 6.1 Resource histogram sebelum leveling (garis putus-putus = kapasitas per peran)')
    doc.add_page_break()
    add_image(doc, f'{OUT}/hist_after.png', width_cm=12.2,
              cap='Gambar 6.2 Resource histogram sesudah leveling (tidak ada beban di atas kapasitas)')
    bullets(doc, [
        'Sebelum leveling terdapat 9 pekan-peran yang melebihi kapasitas: PM W12 (39,5) dan W15 (55,9); A W3 (36,0), '
        'W4 (60,0), W5 (48,0), W7 (36,8); B W11 (47,0), W12 (37,8); C W10 (37,7). UX tidak pernah melebihi 28 jam.',
        'Sesudah leveling seluruh 5 peran × 17 pekan berada di bawah kapasitas. Total jam tidak berubah (1.184 jam); '
        'yang berubah adalah distribusi per peran dan waktu: PM turun 268→192 jam, A 344→336, B 292→296, C 224→304, '
        'UX tetap 56 jam.',
        'Puncak beban PM turun dari 55,9 menjadi 34,3 jam/pekan; puncak A turun dari 60,0 menjadi 33,3; puncak B '
        'turun dari 47,0 menjadi 34,3; puncak C turun dari 37,7 menjadi 32,0.',
    ], size=9.3)

    # Landscape weekly tables? Portrait fits 7 columns
    doc.add_page_break()
    H1(doc, '7. Beban Mingguan Sebelum dan Sesudah Leveling')
    P(doc, 'Tabel 6.5 dan 6.6 memuat beban mingguan per peran. Tanda ▲ dan cetak tebal menunjukkan beban di atas '
           'kapasitas (PM, A, B, C: 35 jam/pekan; UX: 28 jam/pekan). Minggu mengikuti kalender kerja 2027: W1 mulai '
           '1 Februari 2027, W6 hanya dua hari kerja karena libur Nyepi dan Idul Fitri, W16 berakhir 21 Mei 2027, dan '
           'W17 tidak memiliki beban karena proyek sudah selesai.', align='justify', size=9.2)
    bl = D.before_loads()
    al = D.weekly_loads()
    headers = ['Pekan', 'Tanggal (Senin)', 'PM', 'A', 'B', 'C', 'UX']
    widths = [1.3, 2.7, 2.4, 2.4, 2.4, 2.4, 2.4]
    rows = []
    for w in range(1, 18):
        mon = next(m for wk, m, d in D.WEEKS if wk == w)
        rows.append([f'W{w}', H.date_s(mon, short=True)] + [cap_cell(bl[r].get(w, 0), D.CAP[r]) for r in D.RES])
    add_table(doc, headers, rows, widths=widths, font_size=8.2, header_size=8.2,
              align=['center', 'center'] + ['right'] * 5)
    caption(doc, 'Tabel 6.5 Beban mingguan sebelum leveling (jam/pekan; ▲ = melebihi kapasitas)')
    doc.add_page_break()
    rows = []
    for w in range(1, 18):
        mon = next(m for wk, m, d in D.WEEKS if wk == w)
        rows.append([f'W{w}', H.date_s(mon, short=True)] + [cap_cell(al[r].get(w, 0), D.CAP[r]) for r in D.RES])
    add_table(doc, headers, rows, widths=widths, font_size=8.2, header_size=8.2,
              align=['center', 'center'] + ['right'] * 5)
    caption(doc, 'Tabel 6.6 Beban mingguan sesudah leveling (jam/pekan; ▲ = melebihi kapasitas)')
    P(doc, 'Kedua tabel memperlihatkan pola perataan: beban berat W3–W7 untuk A berpindah sebagian ke B, C, dan pekan '
           'berikutnya; puncak PM W12, W15, dan W16 turun tajam setelah A04, A33, A35, dan A36 ditangani ulang. '
           'Kolom W17 yang semula berisi 9,6 jam PM menjadi nol karena pilot dan serah terima selesai pada W16.', align='justify', size=9.2)

    doc.add_page_break()
    H1(doc, '8. Aksi Leveling dan Dampaknya terhadap Jadwal')
    P(doc, 'Leveling dilakukan dengan tiga cara yang tidak mengubah lingkup maupun tenggat milestone: reassignment '
           'PIC, dukungan lintas peran, dan pemanfaatan float aktivitas non-kritis. Tabel 6.7 mencatat setiap aksi '
           'beserta pemilik dan dampaknya; seluruh perubahan yang menyentuh data Tugas 1 juga dicatat pada Log '
           'Perubahan Dokumen 8.', align='justify', size=9.2)
    add_table(doc, ['Kode', 'Aksi leveling', 'Peran', 'Alasan dan mekanisme', 'Perubahan data', 'Dampak jadwal'],
              LEVELING_ACTIONS, widths=[1.1, 3.6, 1.4, 5.6, 2.7, 2.9], font_size=7.3, header_size=7.3,
              align=['center', 'left', 'center', 'left', 'left', 'left'])
    caption(doc, 'Tabel 6.7 Catatan aksi resource leveling dan dampaknya')
    note_box(doc, '**Dampak terhadap jadwal: nol hari.** Panjang proyek tetap 73 hari kerja dan seluruh milestone '
                  'M1–M7 tetap pada tanggal semula (M1 5 Feb, M2 26 Feb, M3 19 Mar, M4 9 Apr, M5 30 Apr, M6 3 Mei, '
                  'M7 21 Mei 2027). Reassignment dan dukungan tidak menggeser milestone karena dilakukan pada aktivitas '
                  'dengan float atau dengan mengganti PIC tanpa menambah durasi. Perubahan durasi A20 (8→7) dan A35 '
                  '(15→10) tetap mempertahankan M7 karena usaha 48 jam masing-masing dan intensitas harian masih di '
                  'bawah kapasitas per pekan.', fill='E2EFDA', border='548235')
    P(doc, 'Konsekuensi manajerial: (1) total honor tetap Rp12.000.000 karena tarif per peran dikalikan jam yang '
           'beralih, dengan pergeseran komposisi honor PM turun dan C naik (lihat Dokumen 7); (2) C menjadi peran '
           'dengan jam terbesar kedua setelah A sehingga pengendalian kapasitas C pada W12–W13 perlu dipantau; '
           '(3) A35 tetap menjadi aktivitas kritis berisiko tinggi sehingga leveling tidak boleh menambah beban PM di '
           'atas 35 jam/pekan selama pilot; dan (4) bila realisasi menunjukkan beban melebihi kapasitas, opsi '
           'kompresi dan helper pada Dokumen 8 menjadi jalur eskalasi.', align='justify', size=9.2)

    doc.save(f'{OUT}/Dokumen6_Resource_Plan_SipresMobile.docx')
    print('doc6 saved')


if __name__ == '__main__':
    build()
