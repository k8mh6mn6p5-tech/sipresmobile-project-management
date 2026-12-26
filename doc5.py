import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

HOLIDAYS = [
    ('Senin', '8 Mar 2027', 'Hari Suci Nyepi (Tahun Baru Saka 1949)'),
    ('Rabu', '10 Mar 2027', 'Idul Fitri 1448 H — hari pertama'),
    ('Kamis', '11 Mar 2027', 'Idul Fitri 1448 H — hari kedua / cuti bersama'),
    ('Jumat', '26 Mar 2027', 'Wafat Isa Almasih (Jumat Agung)'),
    ('Kamis', '6 Mei 2027', 'Kenaikan Isa Almasih'),
    ('Senin', '17 Mei 2027', 'Idul Adha 1448 H'),
    ('Kamis', '20 Mei 2027', 'Hari Raya Waisak 2569 BE'),
]

MIL_CRITERIA = {
    'M1': 'Charter v2 ditandatangani sponsor; stakeholder register memuat 12 pihak; kickoff terlaksana.',
    'M2': 'Baseline lingkup, WBS, jadwal, dan desain UX dikunci; DPIA dan daftar risiko disetujui.',
    'M3': 'Backend dan integrasi SIAKAD berjalan di staging; uji integrasi dasar lulus.',
    'M4': 'Seluruh fitur Android dan dashboard web lengkap; tidak ada fitur wajib yang belum terpasang.',
    'M5': 'UAT ditandatangani pengguna; laporan uji keamanan tidak menyisakan temuan kritis.',
    'M6': 'Go-live pilot dua fakultas (48 kelas, 96 dosen, 1.850 mahasiswa) berjalan.',
    'M7': 'Berita acara serah terima ditandatangani; kode, dokumentasi, dan akses diserahkan ke TIK.',
}


def build():
    doc = new_document('Gantt Chart dan Schedule Baseline',
                       'Dokumen 5 dari 8',
                       'Kalender Kerja 2027, Schedule Baseline, Milestone, dan Pengendalian Jadwal — Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Definisi Schedule Baseline')
    P(doc, 'Dokumen ini menetapkan schedule baseline proyek SipresMobile dalam bentuk Gantt chart dan tabel jadwal '
           'per aktivitas. Baseline disusun dari hasil forward pass dan jalur kritis Dokumen 4 dengan kalender kerja '
           'nyata: hari kerja Senin–Jumat, hari libur nasional 2027 yang telah dikeluarkan dari perhitungan, serta '
           'tanggal milestone Tugas 1 yang tetap tidak berubah. Baseline mencakup 36 aktivitas (A01–A36) dan tujuh '
           'milestone (M1–M7), dengan 23 aktivitas kritis yang ditandai.', align='justify')
    P(doc, 'Schedule baseline adalah versi jadwal yang disetujui dan dibekukan pada M2, tanggal 26 Februari 2027. '
           'Setelah baseline dibekukan, perubahan tanggal hanya dapat dilakukan melalui prosedur pengendalian perubahan '
           'terpadu dan dicatat pada Log Perubahan (Dokumen 8). Baseline ini menjadi acuan pengukuran kinerja jadwal '
           '(variasi jadwal, persentase penyelesaian) pada Tugas 3.', align='justify')

    rows = [
        ['Tanggal mulai proyek', 'Senin, 1 Februari 2027 (hari kerja ke-0)', 'Awal pekerjaan A01 dan A03'],
        ['Tanggal selesai baseline', 'Jumat, 21 Mei 2027 (hari kerja ke-73)', 'Milestone M7 — serah terima'],
        ['Durasi kalender', '110 hari kalender (16 minggu)', '1 Feb–21 Mei 2027'],
        ['Hari kerja efektif', '73 hari kerja', '80 hari Senin–Jumat dikurangi 7 hari libur'],
        ['Jumlah aktivitas', '36 aktivitas + 7 milestone', 'A01–A36, M1–M7'],
        ['Aktivitas kritis', '23 aktivitas + 3 milestone kritis', 'M2, M5, M7'],
        ['Kapasitas tim', '35 jam/pekan (PM, A, B, C); 28 jam/pekan (UX)', 'Lihat Dokumen 6 dan Log Perubahan'],
        ['Cadangan jadwal ke M7', 'FS+2 dari A35, A36, A04 ke M7', '2 hari untuk reviu dan berita acara'],
    ]
    add_table(doc, ['Komponen Baseline', 'Nilai', 'Keterangan'], rows, widths=[4.2, 7.2, 5.4],
              font_size=8.8, header_size=8.8, align=['left', 'left', 'left'])
    caption(doc, 'Tabel 5.1 Ringkasan schedule baseline')

    H1(doc, '2. Kalender Kerja dan Hari Libur')
    P(doc, 'Kalender kerja yang dipakai adalah Senin sampai Jumat, delapan jam per hari kerja untuk kebutuhan '
           'penjadwalan (jam usaha aktual per peran diatur pada Dokumen 6). Sabtu, Minggu, dan tujuh hari libur '
           'nasional 2027 tidak dihitung sebagai hari kerja. Tanggal libur mengikuti kalender 2027 dan akan '
           'diverifikasi ulang terhadap Surat Keputusan Bersama (SKB) Menteri terkait cuti bersama sebelum baseline '
           'dibekukan pada M2.', align='justify')
    week_of = {h[1]: h[3] for h in [
        ('Senin', '8 Mar 2027', '', 'W6'), ('Rabu', '10 Mar 2027', '', 'W6'), ('Kamis', '11 Mar 2027', '', 'W6'),
        ('Jumat', '26 Mar 2027', '', 'W8'), ('Kamis', '6 Mei 2027', '', 'W14'), ('Senin', '17 Mei 2027', '', 'W16'),
        ('Kamis', '20 Mei 2027', '', 'W16')]}
    rows = []
    for hari, tgl, ket in HOLIDAYS:
        rows.append([hari, tgl, ket, week_of[tgl]])
    add_table(doc, ['Hari', 'Tanggal', 'Keterangan libur', 'Minggu terdampak'], rows,
              widths=[1.8, 2.6, 9.8, 2.6], font_size=8.6, header_size=8.6,
              align=['center', 'center', 'left', 'center'])
    caption(doc, 'Tabel 5.2 Hari libur nasional 2027 yang dikecualikan dari kalender kerja')
    P(doc, 'Dampak kalender: rentang 1 Februari–21 Mei 2027 berisi 80 hari Senin–Jumat. Tujuh hari libur (8, 10, 11, '
           '26 Maret; 6, 17, 20 Mei) mengurangi hari kerja efektif menjadi 73 hari. Karena itu minggu kerja W6 '
           '(8–12 Maret) hanya memiliki dua hari kerja efektif (9 dan 12 Maret), W8 (22–26 Maret) memiliki empat hari '
           'kerja (tanpa Jumat 26 Maret), W14 (3–7 Mei) memiliki empat hari kerja (tanpa Kamis 6 Mei), dan W16 '
           '(17–21 Mei) hanya memiliki tiga hari kerja (18, 19, dan 21 Mei). Gantt chart dan seluruh rumus tanggal '
           'pada workbook Excel menghitung hari libur ini secara otomatis.', align='justify', size=9.5)

    # Landscape Gantt images
    new_section(doc, landscape=True)
    H1(doc, '3. Gantt Chart Schedule Baseline')
    P(doc, 'Gantt chart dibagi dua gambar agar bar dan label terbaca. Batang merah menunjukkan aktivitas kritis '
           '(TF = 0), batang biru aktivitas non-kritis, diamond cokelat milestone, kolom merah muda hari libur '
           'nasional, dan kolom abu-abu Sabtu–Minggu. Label di ujung kanan batang menunjukkan durasi (hari kerja) '
           'dan jam usaha; label di samping nama aktivitas menunjukkan PIC dan usaha. Versi interaktif dengan rumus '
           'hidup tersedia pada workbook Gantt_Schedule_Baseline_SipresMobile.xlsx.', align='justify', size=9.5)
    add_image(doc, f'{OUT}/gantt_1.png', width_cm=21.5,
              cap='Gambar 5.1 Gantt chart schedule baseline fase 1.1–1.4 (A01–A22)')
    doc.add_page_break()
    add_image(doc, f'{OUT}/gantt_2.png', width_cm=24.6,
              cap='Gambar 5.2 Gantt chart schedule baseline fase 1.5–1.7 (A23–A36) dan milestone M1–M7')

    # Landscape schedule table
    new_section(doc, landscape=True)
    H1(doc, '4. Tabel Schedule Baseline per Aktivitas')
    P(doc, 'Tabel 5.3 memuat tanggal mulai dan selesai kalender, durasi, ES/EF, total float, status kritis, dan '
           'penanggung jawab untuk seluruh 36 aktivitas. Tanggal mulai adalah hari kerja pertama pelaksanaan dan '
           'tanggal selesai adalah hari kerja terakhir pelaksanaan pada kalender 2027. Kolom TF diambil dari '
           'Dokumen 4.', align='justify', size=9.5)
    headers = ['ID', 'WBS', 'Nama Aktivitas', 'PIC', 'Durasi (hk)', 'Mulai', 'Selesai', 'ES', 'EF', 'TF', 'Kritis',
               'Fase']
    widths = [1.1, 1.1, 7.7, 1.5, 1.3, 2.1, 2.1, 0.9, 0.9, 0.9, 1.3, 2.8]
    rows = []
    fills = {}
    for i, a in enumerate(D.ACTS):
        aid = a[0]
        crit = abs(D.TF[aid]) < 1e-9
        if crit:
            fills[i] = 'FDECEC'
        rows.append([aid, a[1], a[2], D.OWNER[aid], str(D.DUR[aid]), H.date_s(H.start_date(aid), short=True),
                     H.date_s(H.finish_date(aid), short=True), str(D.ES[aid]), str(D.EF[aid]),
                     H.fnum(D.TF[aid]), 'Ya' if crit else 'Tidak', a[1].split('.')[0] + '.' + a[1].split('.')[1]])
    add_table(doc, headers, rows, widths=widths, font_size=7.7, header_size=7.7,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'center', 'center',
                     'center', 'center', 'center'], row_fills=fills)
    caption(doc, 'Tabel 5.3 Schedule baseline 36 aktivitas (hk = hari kerja; baris merah muda = kritis)')
    P(doc, 'Seluruh tanggal pada Tabel 5.3 konsisten dengan Gantt chart dan network diagram: sebagai contoh A20 '
           '(check-in GPS dan QR) berlangsung 1–9 April 2027 (7 hari kerja, ES 39–EF 46), A35 (pilot dua fakultas) '
           'berlangsung 3–18 Mei 2027 (10 hari kerja, ES 61–EF 71), dan A36 (serah terima) berlangsung 11–18 Mei 2027 '
           '(5 hari kerja, ES 66–EF 71). Hari libur 6 Mei dan 17 Mei tidak dihitung sehingga tanggal selesai A35 dan '
           'A36 jatuh pada 18 Mei, bukan 14 atau 16 Mei.', align='justify', size=9.2)

    # Landscape milestones
    H1(doc, '5. Milestone Baseline')
    P(doc, 'Tujuh milestone Tugas 1 dipertahankan tanpa perubahan tanggal. Tanggal milestone kritis dicetak tebal '
           'karena tidak memiliki float; milestone non-kritis tetap dijadwalkan pada tanggal target walaupun secara '
           'teknis memiliki float positif.', align='justify', size=9.5)
    headers = ['ID', 'WBS', 'Milestone', 'Tanggal target', 'ES = EF', 'TF', 'Kritis', 'Kriteria selesai']
    widths = [1.0, 1.1, 6.0, 2.5, 1.2, 0.9, 1.2, 11.8]
    rows = []
    fills = {}
    for i, (mid, wbs, nama, ef, dt) in enumerate(D.MILS):
        crit = abs(D.TF[mid]) < 1e-9
        if crit:
            fills[i] = 'FDECEC'
        rows.append([mid, wbs, nama, H.date_s(dt), str(ef), H.fnum(D.TF[mid]), 'Ya' if crit else 'Tidak',
                     MIL_CRITERIA[mid]])
    add_table(doc, headers, rows, widths=widths, font_size=8.0, header_size=8.0,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'left'], row_fills=fills)
    caption(doc, 'Tabel 5.4 Milestone baseline, tanggal target, float, dan kriteria selesai')

    # Landscape control
    H1(doc, '6. Pengendalian Jadwal terhadap Baseline')
    P(doc, 'Pengendalian jadwal dilakukan pada tiga tingkat: (1) harian melalui daily stand-up 15 menit untuk '
           'aktivitas kritis yang sedang berjalan; (2) mingguan melalui pembaruan persentase selesai, kurva S jadwal, '
           'dan perbandingan terhadap baseline; (3) gate review pada M2, M5, dan M7 yang tidak memiliki float. '
           'Aturan pengendalian yang dipakai:', align='justify', size=9.5)
    rows = [
        ['Aktivitas kritis terlambat', '≥ 1 hari kerja', 'PM menahan mulai aktivitas non-kritis, mengaktifkan helper, '
         'atau memakai cadangan FS+2; eskalasi ke sponsor bila ≥ 3 hari.'],
        ['Aktivitas non-kritis memakai float', 'TF tersisa < 3 hari', 'Aktivitas ditandai hampir kritis dan dipantau '
         'harian; leveling tidak boleh mengurangi TF di bawah 1 hari tanpa persetujuan PM.'],
        ['Milestone kritis M2/M5/M7', 'Tidak ada toleransi', 'Gate review wajib; keputusan lanjut, perbaiki, atau ubah '
         'lingkup tercatat dalam change log.'],
        ['Milestone non-kritis M1/M3/M4/M6', 'Deviasi > 2 hari', 'PM menyusun rencana pemulihan; tanggal target tetap '
         'karena milestone merupakan komitmen, bukan sekadar hasil forward pass.'],
        ['Perubahan baseline', 'Setiap perubahan', 'Diajukan melalui change request, dianalisis dampaknya terhadap M7 '
         'dan biaya, disetujui sponsor, lalu dicatat pada Log Perubahan.'],
        ['Pelaporan status', 'Mingguan setiap Jumat', 'Laporan memuat status aktivitas kritis, sisa float, 3 isu '
         'teratas, dan tindakan minggu berikutnya.'],
    ]
    add_table(doc, ['Pemicu / Kondisi', 'Ambang', 'Tindakan pengendalian'], rows, widths=[5.2, 3.6, 16.9],
              font_size=8.4, header_size=8.4, align=['left', 'left', 'left'])
    caption(doc, 'Tabel 5.5 Aturan pengendalian jadwal dan ambang eskalasi')
    P(doc, 'Kinerja jadwal pada Tugas 3 akan diukur dengan Schedule Variance (SV) dan Schedule Performance Index '
           '(SPI) dari nilai rencana versus realisasi, ditambah persentase milestone tercapai tepat waktu. Baseline '
           'ini tidak berubah selama Tugas 2; setiap usulan percepatan (crashing/fast tracking) dianalisis pada '
           'Dokumen 8 dan baru menjadi bagian baseline bila disetujui melalui change request.', align='justify', size=9.5)
    P(doc, 'Rekonsiliasi dengan Tugas 1: durasi total 16 minggu (1 Februari–21 Mei 2027) dan seluruh tanggal '
           'milestone M1–M7 sama dengan Tugas 1. Perbedaan hanya pada tanggal internal beberapa aktivitas yang '
           'disesuaikan dengan kapasitas tim dan kalender libur; seluruhnya dicatat pada Log Perubahan Dokumen 8.', align='justify', size=9.5)

    doc.save(f'{OUT}/Dokumen5_Gantt_Chart_Schedule_Baseline_SipresMobile.docx')
    print('doc5 saved')


if __name__ == '__main__':
    build()
