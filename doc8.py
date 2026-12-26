import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *
from docx.shared import Cm

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

CRASH = [
    ['C-01', 'Crash A20 7→6 hari', 'Helper C 6 jam; B tetap 7 jam/hari', 'Rp57.000', '72', '1', 'Rp57.000',
     'Sedang: koordinasi helper dan percepatan uji check-in', 'Layak; opsi pertama untuk pemulihan 1 hari'],
    ['C-02', 'Crash A20 7→5 hari', 'Helper C 13 jam; B 7 jam/hari', 'Rp123.500', '71', '2', 'Rp61.750',
     'Sedang–tinggi: waktu uji lapangan GPS berkurang 2 hari', 'Layak bila tertunda ≥2 hari; disertai uji regresi'],
    ['C-03', 'Crash A35 10→9 hari', 'PM 5,33 jam/hari; usaha tetap 48 jam', 'Rp0 honor tambahan', '72', '1',
     'Rp0 langsung', 'Sedang: PM W14 melewati 35 jam/pekan bila tanpa pergeseran tugas', 'Layak dengan pergeseran tugas administrasi PM'],
    ['C-04', 'C-01 + C-03', 'A20 7→6 dan A35 10→9', 'Rp57.000', '71', '2', 'Rp28.500',
     'Sedang: dua titik percepatan; beban PM dan C naik', '**Opsi crash paling hemat** untuk pemulihan 2 hari'],
    ['C-05', 'C-02 + C-03', 'A20 7→5 dan A35 10→9', 'Rp123.500', '70', '3', 'Rp41.167',
     'Tinggi: uji check-in berkurang dan beban PM naik', 'Cadangan bila tertunda ≥3 hari'],
    ['C-06', 'Crash A35 10→8 hari', 'PM 6 jam/hari; usaha tetap 48 jam', 'Rp0 honor tambahan', '71', '2', 'Rp0 langsung',
     'Tinggi: PM W14–W15 overload > 35 jam/pekan', 'Tidak disarankan tanpa helper'],
    ['C-07', 'Crash A19 atau A22 1 hari', 'Perlu helper ±6–8 jam (perkiraan)', '±Rp57.000–Rp76.000', '72', '1',
     '±Rp57.000–Rp76.000', 'Sedang: menambah beban helper pada aktivitas yang padat', 'Kurang menarik dibanding C-01/C-04'],
    ['C-08', 'Crash A17, A18, atau A21 1 hari', 'Perlu helper ±4–8 jam (perkiraan)', '±Rp38.000–Rp76.000', '72', '1',
     '±Rp38.000–Rp76.000', 'Sedang: menyempitkan waktu integrasi Android', 'Tidak diprioritaskan'],
    ['C-09', 'Crash A05, A06, A30, A31, A32, A33, A34, A36, atau A28', 'Menambah helper/overtime', 'Ada biaya', '73', '0',
     '—', 'Tidak menggeser M7 karena cabang paralel atau float', 'Ditolak; tidak memberi manfaat jadwal'],
]

FASTTRACK = [
    ['F-01', 'A20 → A22: FS → SS+6', 'Overlap 1 hari (A22 mulai 1 hari sebelum A20 selesai)', '72', '1',
     'Sedang: hardening dimulai saat check-in belum tuntas', 'Layak terbatas'],
    ['F-02', 'A20 → A22: FS → SS+5', 'Overlap 2 hari', '71', '2',
     'Tinggi: risiko rework pada alur check-in GPS/QR yang berisiko tinggi', 'Hanya setelah code freeze modul check-in'],
    ['F-03', 'A20 → A22: FS → SS+4', 'Overlap 3 hari', '70', '3',
     'Tinggi: tiga hari pengujian check-in hilang', 'Tidak disarankan'],
    ['F-04', 'A21 → A19: FS → SS+2', 'Overlap 2 hari', '71', '2',
     'Rendah–sedang: antarmuka A21 dan A19 dapat dipisahkan', 'Layak; opsi fast tracking utama'],
    ['F-05', 'A21 → A19: FS → SS+1', 'Overlap 3 hari', '70', '3',
     'Sedang: perubahan skema izin dapat memengaruhi layar jadwal', 'Layak dengan kontrak antarmuka tertulis'],
    ['F-06', 'A21 → A19: FS → SS+0', 'Overlap 4 hari (mulai bersamaan)', '69', '4',
     'Sedang–tinggi: dua aktivitas penuh berjalan paralel tanpa jeda integrasi', 'Cadangan bila tertunda ≥4 hari'],
    ['F-07', 'F-05 + F-02', 'Dua overlap sekaligus', '68', '5',
     'Tinggi: dua asumsi integrasi berjalan bersamaan; risiko rework berlipat', 'Tidak untuk baseline; hanya keadaan darurat'],
    ['F-08', 'C-01 + F-05', 'Crash A20−1 + overlap A21→A19 3 hari', '69', '4', 'Sedang–tinggi',
     'Opsi gabungan biaya kecil untuk pemulihan 4 hari'],
    ['F-09', 'C-04 + F-05', 'Crash A20−1 + A35−1 + overlap A21→A19 3 hari', '68', '5', 'Tinggi',
     'Pemulihan maksimum dengan biaya langsung Rp57.000; perlu persetujuan sponsor'],
]

CHANGES = [
    ['CH-01', 'Kapasitas peran', 'Bagian 4.3 dan 6.1',
     'Kapasitas 22 jam/pekan direvisi menjadi 35 jam/pekan untuk PM, A, B, C dan 28 jam/pekan untuk UX.',
     'Kapasitas 22 jam/pekan tidak cukup menampung puncak beban W3–W15; hasil konfirmasi ketersediaan waktu tim, '
     '35 jam masih menyisakan waktu studi. Beban maksimum setelah leveling 34,3 jam/pekan.',
     'Tidak mengubah durasi 73 hari dan milestone; honor tetap Rp12.000.000; menjadi dasar histogram dan leveling.',
     'Disetujui gate M2'],
    ['CH-02', 'Reassignment 6 PIC', 'Bagian 4.2 WBS Dictionary',
     'A11 (1.3.2) A→B; A15 (1.3.6) A→C; A26 (1.5.4) C→A; A29 (1.6.3) B→C; A33 (1.7.2) PM→C; A36 (1.7.5) PM→A.',
     'Menghilangkan 9 pekan-peran di atas kapasitas (PM W12 39,5 dan W15 55,9; A W4 60,0; B W11 47,0; '
     'C W10 37,7) tanpa menambah personel; puncak A turun 60,0→33,3; beban PM W12 turun 39,5→14,3 dan W15 55,9→29,3.',
     'M1–M7 tetap; komposisi jam per peran berubah (PM 268→192; A 344→336; B 292→296; C 224→304); total 1.184 jam.',
     'Disetujui gate M2'],
    ['CH-03', 'Dukungan C pada A04', 'Bagian 4.2 WBS Dictionary (1.1.4)',
     'A04 dikerjakan PM 4 jam dan C 12 jam (total tetap 16 jam); sebelumnya PM 16 jam.',
     'Menurunkan puncak PM W15–W16 dan memberi kapasitas administrasi penutupan pada C.',
     'A04 tetap 4 hari dan tetap kritis; M7 tetap 21 Mei 2027; total usaha tidak berubah.',
     'Disetujui gate M2'],
    ['CH-04', 'Durasi A20', 'Bagian 4.2 WBS Dictionary (1.4.4)',
     'Durasi A20 (check-in GPS dan QR) 8→7 hari kerja; usaha tetap 48 jam; PERT O/M/P = 5/7/9.',
     'Durasi 8 hari membuat beban B pada W4 dan W5 melonjak; 7 hari dengan 6,86 jam/hari sesuai kapasitas dan '
     'mempertahankan total usaha.',
     'M4/M5/M7 tidak bergeser; A20 tetap kritis; σ = 0,667; varians 0,444.',
     'Disetujui gate M2'],
    ['CH-05', 'Durasi A35', 'Bagian 4.2 WBS Dictionary (1.7.4)',
     'Durasi A35 (pilot dua fakultas) 15→10 hari kerja; usaha tetap 48 jam; PERT O/M/P = 8/10/12.',
     'Durasi 15 hari hanya 3,2 jam/hari dan membuat beban PM rendah tetapi menarik pekerjaan ke W17; 10 hari '
     'setara 4,8 jam/hari dan selesai dalam 16 pekan.',
     'M7 tetap 21 Mei 2027; A35 tetap kritis dan berisiko tinggi; W17 beban nol.',
     'Disetujui gate M2'],
    ['CH-06', 'Model LOE A03', 'Bagian 4.2 (1.1.3) dan 4.3',
     'A03 (monitoring, kontrol, laporan mingguan) dimodelkan level-of-effort 71 hari kerja, ES 0–EF 71, TF 2, '
     'O = M = P = 71, dengan usaha 32 jam tersebar.',
     'Fungsi monitoring berlangsung sepanjang proyek; 32 jam tidak boleh dibaca sebagai 32 jam dalam satu pekan.',
     'Tidak mengubah milestone; A03 non-kritis dengan float 2 hari; σ = 0.',
     'Disetujui gate M2'],
    ['CH-07', 'Perlakuan milestone', 'Bagian 1.9 dan 5.1',
     'Milestone M1–M7 dimodelkan sebagai event berdurasi nol hasil forward pass, bukan hard constraint; '
     'tanggal target tetap.',
     'Metode CPM standar dan sesuai Gantt Contoh MPPL; menghindari float palsu pada milestone.',
     'M1 5 Feb, M2 26 Feb, M3 19 Mar, M4 9 Apr, M5 30 Apr, M6 3 Mei, M7 21 Mei 2027; M2/M5/M7 kritis; '
     'TF M1 68, M3 41, M4 5, M6 11.',
     'Disetujui gate M2'],
    ['CH-08', 'Asumsi cloud, domain, SSO', 'Bagian 1.11 dan 3.5',
     'Asumsi "kampus menyediakan akun cloud, domain, dan SSO tanpa biaya tambahan" dipertegas: kampus menyediakan '
     'kuota dasar, domain, dan SSO; kapasitas tambahan, SSL, Play Store, dan sertifikat tetap dianggarkan.',
     'Bertentangan dengan Bagian 1.10 yang menganggarkan cloud Rp4.800.000 dan domain/SSL/Play Store Rp1.200.000.',
     'Tidak ada perubahan angka anggaran; asumsi tidak lagi diklaim tanpa biaya tambahan; risiko R1/R6 tetap dipantau.',
     'Disetujui gate M2'],
    ['CH-09', 'Dasar contingency', 'Bagian 1.10 Anggaran Awal',
     'Kontingensi Rp1.000.000 ("4% untuk perbaikan temuan UAT") direkonsiliasi menjadi contingency reserve '
     'Rp940.000 (4% × biaya langsung Rp23.500.000) dan management reserve Rp60.000.',
     'Dasar 4% agar dapat diverifikasi; angka Rp1.000.000 pada Charter tidak sama dengan 4% × biaya langsung; '
     'selisih diakui sebagai management reserve.',
     'Total anggaran tetap Rp24.500.000; cost baseline Rp24.440.000; selisih Rp60.000 kewenangan sponsor; '
     'cadangan akan direvisi Tugas 3.',
     'Disetujui gate M2'],
    ['CH-10', 'Cost baseline', 'Bagian 1.10 dan 6.1',
     'Anggaran Charter Rp24.500.000 diturunkan menjadi cost baseline Rp24.440.000 (langsung Rp23.500.000 + '
     'contingency Rp940.000), dengan management reserve Rp60.000 di luar baseline.',
     'Cost baseline adalah anggaran yang dikendalikan PM; management reserve tidak termasuk baseline dan '
     'memerlukan persetujuan sponsor.',
     'Honor Rp12.000.000 dan non-SDM Rp11.500.000 tidak berubah; kurva S berakhir Rp24.440.000 pada W16.',
     'Disetujui gate M2'],
    ['CH-11', 'Kalender kerja dan baseline jadwal', 'Bagian 5.1',
     'Ditambahkan kalender Senin–Jumat 2027 dengan 7 hari libur (8, 10, 11, 26 Mar; 6, 17, 20 Mei); '
     'schedule baseline 73 hari kerja; 36 aktivitas, 7 milestone, 66 dependensi, 23 aktivitas kritis.',
     'Tugas 1 belum merinci kalender libur dan dependensi; diperlukan baseline yang dapat dihitung dan dilacak.',
     'Tanggal milestone tetap; rentang 1 Feb–21 Mei 2027; W6/W8/W14/W16 kehilangan hari kerja; A34 TF 1.',
     'Disetujui gate M2'],
    ['CH-12', 'Verifikasi WBS', 'Bagian 4.1 dan 4.2',
     'WBS diverifikasi lengkap: 36 work package dipetakan 1:1 ke A01–A36; tidak ada WP ditambah, dihapus, atau '
     'diubah kodenya; 7 milestone dipertahankan.',
     'Setiap aktivitas Tugas 2 harus tertelusur ke satu WP WBS Tugas 1.',
     'Tidak ada perubahan struktur WBS; perubahan hanya pada atribut durasi, PIC, dan dukungan (CH-02 s.d. CH-06).',
     'Disetujui gate M2'],
    ['CH-13', 'Pembaruan PMP', 'Bagian 6.1 dan 6.3',
     'Kerangka PMP diperbarui menjadi PMP v2.1: ditambahkan Schedule Management Plan, Resource Management Plan, '
     'Cost Baseline, aturan leveling, dan playbook kompresi.',
     'Tugas 2 menghasilkan rencana jadwal, sumber daya, dan biaya yang siap dijadikan baseline pengendalian.',
     'Tidak mengubah tujuan, lingkup, atau milestone; menjadi acuan pengukuran Tugas 3.',
     'Disetujui gate M2'],
]


def build():
    doc = new_document('Pembaruan PMP, Analisis Kompresi, dan Log Perubahan', 'Dokumen 8 dari 8',
                       'Schedule Management Plan, Resource Management Plan, Crashing, Fast Tracking, dan '
                       'Log Perubahan terhadap Tugas 1 — Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Ringkasan Pembaruan')
    P(doc, 'Dokumen penutup paket Tugas 2 ini memperbarui Project Management Plan (PMP) Tugas 1 menjadi versi v2.1: '
           'menambahkan rencana pengelolaan jadwal dan sumber daya yang operasional, menganalisis opsi kompresi jadwal '
           '(crashing dan fast tracking), serta mencatat seluruh perubahan terhadap dokumen Tugas 1. Perubahan '
           'dirancang tetap di dalam batas Charter: 36 work package, 7 milestone, 1.184 jam usaha, 16 pekan '
           '(1 Februari–21 Mei 2027), dan anggaran Rp24.500.000.', align='justify')
    P(doc, 'Baseline Tugas 2 yang dibekukan pada gate M2: schedule baseline 73 hari kerja dengan 23 aktivitas kritis; '
           'resource baseline 1.184 jam yang telah diratakan di bawah kapasitas 35 jam/pekan (28 jam/pekan untuk UX); '
           'cost baseline Rp24.440.000 (biaya langsung Rp23.500.000 + contingency Rp940.000) dan management reserve '
           'Rp60.000. Hasil analisis kompresi tidak mengubah baseline; opsi percepatan disimpan sebagai playbook '
           'pemulihan yang diaktifkan bila terjadi keterlambatan pada aktivitas kritis.', align='justify')

    H1(doc, '2. Schedule Management Plan (Ringkasan)')
    P(doc, 'Schedule Management Plan menjelaskan bagaimana jadwal direncanakan, dikembangkan, dianalisis, dan '
           'dikendalikan sepanjang proyek. Rencana ini melengkapi Bagian 5 dan 6 PMP Tugas 1 dan merujuk pada '
           'Dokumen 4–5 Tugas 2.', align='justify')
    rows = [
        ['Pendekatan perencanaan', 'Top-down milestone Charter, bottom-up aktivitas dari 36 WP; rolling wave per fase; '
         'estimasi tiga titik PERT untuk aktivitas berisiko.', 'Dokumen 1, 3'],
        ['Model jadwal', 'AON/PDM dengan 43 node dan 66 dependensi (FS 55, SS 8, FF 3); milestone event berdurasi nol; '
         'perhitungan forward/backward pass CPM standar.', 'Dokumen 4'],
        ['Kalender', 'Senin–Jumat, 73 hari kerja efektif, 7 hari libur nasional 2027; Sabtu–Minggu tidak dihitung.',
         'Dokumen 5, Tabel 5.2'],
        ['Tenggat utama', 'M1 5 Feb; M2 26 Feb; M3 19 Mar; M4 9 Apr; M5 30 Apr; M6 3 Mei; M7 21 Mei 2027.',
         'Tabel 5.4'],
        ['Peran dan tanggung jawab', 'PM pemilik jadwal dan accountable; PIC memperbarui progres harian; UX dan '
         'anggota lain memberi masukan durasi; sponsor menyetujui perubahan baseline.', 'Tabel 6.4 (RACI)'],
        ['Alat', 'Workbook Gantt_Schedule_Baseline_SipresMobile.xlsx dengan rumus WORKDAY/NETWORKDAYS dan sheet Libur; '
         'network diagram dan tabel float sebagai rujukan.', 'Workbook Tugas 2'],
        ['Pengukuran kinerja', 'Persentase selesai per aktivitas, Schedule Variance (SV = EV − PV), Schedule '
         'Performance Index (SPI = EV/PV), sisa float, dan milestone tercapai tepat waktu.', 'Tugas 3'],
        ['Ambang toleransi', 'Kritis terlambat ≥1 hari → tindakan PM; ≥3 hari → eskalasi sponsor; non-kritis dengan '
         'TF < 3 hari → pantau harian; milestone kritis tanpa toleransi; milestone non-kritis deviasi > 2 hari → '
         'rencana pemulihan.', 'Tabel 5.5'],
        ['Pengendalian perubahan', 'Setiap perubahan baseline melalui change request tertulis, analisis dampak '
         'jadwal–biaya–risiko, persetujuan sponsor, dan pencatatan pada Log Perubahan dokumen ini.',
         'Subbagian 6'],
        ['Pelaporan', 'Daily stand-up 15 menit; laporan status mingguan setiap Jumat; gate review pada M2, M5, M7; '
         'laporan bulanan ringkas ke sponsor.', 'PMP Tugas 1 Bagian 6.3'],
        ['Cadangan jadwal', 'FS+2 antara A35/A36/A04 dan M7 untuk reviu serta berita acara; cadangan tidak boleh '
         'dipakai untuk menutup keterlambatan rutin tanpa persetujuan PM.', 'Dokumen 4–5'],
    ]
    add_table(doc, ['Komponen', 'Ketentuan', 'Rujukan'], rows, widths=[3.5, 10.6, 2.9], font_size=8.2, header_size=8.2,
              align=['left', 'left', 'left'])
    caption(doc, 'Tabel 8.1 Ringkasan Schedule Management Plan SipresMobile')

    H1(doc, '3. Resource Management Plan (Ringkasan)')
    P(doc, 'Resource Management Plan mengatur bagaimana sumber daya manusia dan non-SDM diperoleh, dialokasikan, '
           'dikembangkan, dan dilepaskan. Fokus utamanya adalah menjaga beban kerja tim di bawah kapasitas dan '
           'memastikan setiap aktivitas memiliki satu accountable.', align='justify')
    rows = [
        ['Struktur sumber daya', 'RBS 4 kelompok internal (manajemen, analisis/desain, pengembangan, QA/peluncuran) '
         'dan 1 kelompok eksternal/non-SDM; 5 peran internal: PM, A, B, C, UX.', 'Tabel 6.1'],
        ['Kapasitas', '35 jam/pekan untuk PM, A, B, C; 28 jam/pekan untuk UX; total usaha 1.184 jam tersebar 16 pekan.',
         'Tabel 6.2, CH-01'],
        ['Akuisisi sumber daya', 'Tim inti mahasiswa yang sama dengan Tugas 1; UX paruh waktu; dukungan eksternal '
         'berupa Sponsor/DPO, TIK/SIAKAD, vendor uji keamanan, dan penyedia cloud/lisensi.', 'Tabel 6.1'],
        ['Alokasi dan RACI', 'Satu PIC per aktivitas; PM accountable seluruh aktivitas; dukungan C 12 jam pada A04; '
         'UX consulted pada aktivitas antarmuka; Sponsor/DPO consulted pada gate persetujuan.', 'Tabel 6.3–6.4'],
        ['Leveling', 'Reassignment 6 PIC, dukungan A04, LOE A03, koreksi durasi A20/A35, dan pergeseran aktivitas '
         'non-kritis dalam float; hasil: tidak ada pekan-peran di atas kapasitas.', 'Tabel 6.7, Gambar 6.1–6.2'],
        ['Pengembangan tim', 'Sesi berbagi pengetahuan dua mingguan (backend–Android–dashboard), reviu kode '
         'mingguan, dan uji silang sebelum rilis; pelatihan pengguna untuk dosen/admin pada A33.', 'PMP Tugas 1 Bagian 6.3'],
        ['Pelepasan sumber daya', 'Anggota dilepas setelah aktivitas terakhirnya selesai dan serah terima terdokumentasi; '
         'tim inti dibubarkan setelah M7; akses sistem dicabut paling lambat 5 hari kerja setelah M7.', 'PMP Tugas 1'],
        ['Kepatuhan privasi', 'Data lokasi dan kehadiran mengikuti UU PDP; akses berbasis peran (RBAC) dan audit log '
         'menjadi kontrol wajib; DPIA disetujui pada M2.', 'PMP Tugas 1 Bagian 3'],
        ['Konflik dan eskalasi', 'Konflik prioritas diselesaikan PM; bila menyangkut kapasitas lintas peran atau '
         'tenggat, dieskalasi ke sponsor dalam 2 hari kerja.', 'PMP Tugas 1 Bagian 6.3'],
    ]
    add_table(doc, ['Komponen', 'Ketentuan', 'Rujukan'], rows, widths=[3.5, 10.6, 2.9], font_size=8.2, header_size=8.2,
              align=['left', 'left', 'left'])
    caption(doc, 'Tabel 8.2 Ringkasan Resource Management Plan SipresMobile')

    # Compression analysis
    H1(doc, '4. Analisis Kompresi Jadwal')
    P(doc, 'Tujuan analisis kompresi adalah menyiapkan opsi pemulihan bila aktivitas kritis terlambat, bukan '
           'mempercepat baseline yang sudah memenuhi target. Dua teknik dianalisis: crashing (menambah sumber daya '
           'pada aktivitas kritis sehingga durasi turun) dan fast tracking (mengubah dependensi agar aktivitas '
           'berjalan sebagian paralel). Setiap skenario disimulasikan ulang pada jaringan AON/PDM yang sama dengan '
           'Dokumen 4, lalu dibandingkan terhadap M7 baseline (hari kerja ke-73, 21 Mei 2027).', align='justify')
    P(doc, 'Hasil simulasi menunjukkan bahwa tidak semua aktivitas kritis mampu menggeser M7 bila dipercepat '
           'sendirian. Cabang paralel A07–A10–A11–A17 menyeimbangkan A05–A06 menuju M2; karena itu crash A05 atau '
           'A06 satu hari tidak menggeser M7. Sebaliknya A20, A21, A18, A17, A19, dan A22 berada pada jalur penggerak '
           'setelah M2, dan A35 menggerakkan penutupan pada M5–M7. Aktivitas A30, A31, A32, A33, A34, A36, dan A28 '
           'memiliki float atau cabang paralel sehingga crash tunggal tidak mengubah M7.', align='justify')

    H2(doc, '4.1 Crashing')
    P(doc, 'Crashing dilakukan dengan menambah helper atau intensifikasi pada aktivitas kritis. Biaya tambahan '
           'dihitung dari jam helper dikalikan tarif per peran (C Rp9.500/jam; PM tetap pada usaha 48 jam sehingga '
           'tidak ada honor tambahan langsung). Kolom Hari disimpan = penurunan durasi proyek sampai M7.', align='justify', size=9.2)
    headers = ['Kode', 'Skenario dan sumber daya', 'Biaya langsung', 'M7 (hk)', 'Hemat (hari)',
               'Risiko utama', 'Kelayakan']
    crash_rows = []
    for r in CRASH:
        crash_rows.append([r[0], f'{r[1]} — {r[2]}', r[3], r[4], r[5], r[7], r[8]])
    widths = [1.0, 5.4, 1.9, 1.0, 1.1, 3.6, 3.0]
    add_table(doc, headers, crash_rows, widths=widths, font_size=7.3, header_size=7.3,
              align=['center', 'left', 'right', 'center', 'center', 'left', 'left'])
    caption(doc, 'Tabel 8.3 Skenario crashing dan hasil simulasi terhadap M7')
    P(doc, 'Catatan: C-03 (intensifikasi PM pada A35) tidak menambah honor karena usaha A35 tetap 48 jam, tetapi '
           'menaikkan beban PM W14 melebihi 35 jam/pekan bila tidak ada pergeseran tugas administrasi; karena itu '
           'C-03 layak hanya bila tugas non-kritis PM digeser atau PM bersedia lembur terbatas. C-04 adalah opsi '
           'crashing paling efisien: dua hari lebih cepat dengan biaya langsung Rp57.000 (Rp28.500 per hari). '
           'Perkiraan helper pada C-07/C-08 belum dirinci per aktivitas dan hanya bersifat indikatif; angka tersebut '
           'tidak dipakai untuk baseline.', align='justify', size=9.0)

    H2(doc, '4.2 Fast Tracking')
    P(doc, 'Fast tracking diuji dengan mengubah dependensi FS menjadi SS plus lag, yaitu memulai aktivitas penerima '
           'lebih awal sebelum predecessor selesai. Tidak ada biaya tunai langsung, tetapi risiko rework dan beban '
           'pengujian meningkat. Overlap dihitung dari durasi aktivitas penerima terhadap lag SS.', align='justify', size=9.2)
    headers = ['Kode', 'Dependensi diubah', 'Bentuk overlap', 'M7 (hk)', 'Hemat (hari)', 'Risiko utama', 'Kelayakan']
    widths = [1.0, 4.2, 4.2, 1.0, 1.1, 3.1, 2.4]
    add_table(doc, headers, FASTTRACK, widths=widths, font_size=7.3, header_size=7.3,
              align=['center', 'left', 'left', 'center', 'center', 'left', 'left'])
    caption(doc, 'Tabel 8.4 Skenario fast tracking dan hasil simulasi terhadap M7')
    P(doc, 'Prioritas fast tracking: F-04 (A21→A19 SS+2, overlap 2 hari) dan F-05 (SS+1, overlap 3 hari) karena '
           'kedua aktivitas memiliki antarmuka yang dapat dipisahkan dengan kontrak data tertulis. F-01/F-02 '
           '(A20→A22) menyentuh modul check-in GPS/QR yang berisiko tinggi sehingga hanya boleh dilakukan setelah '
           'inti check-in stabil dan ada uji regresi tambahan. F-07 (dua overlap sekaligus) dan F-09 hanya untuk '
           'keadaan darurat dengan persetujuan sponsor.', align='justify', size=9.0)

    H1(doc, '5. Trade-off Biaya, Waktu, dan Risiko serta Rekomendasi')
    P(doc, 'Tabel 8.5 merangkum trade-off. Karena baseline sudah memiliki probabilitas 90,5% selesai pada M7 dan '
           'cadangan FS+2, tidak ada opsi kompresi yang dimasukkan ke baseline. Keputusan yang diambil adalah '
           'menetapkan urutan prioritas tindakan pemulihan berdasarkan pemicu keterlambatan.', align='justify')
    rows = [
        ['Baseline', '73', '0', 'Rp0', '—', 'Tetap; probabilitas 90,5% (jalur utama) / 83,5% (konservatif).'],
        ['C-01 + F-05', '69', '4', 'Rp57.000', 'Sedang–tinggi: helper C + overlap A21–A19', 'Opsi utama bila A20 '
         'atau M2–M5 tertunda 2–4 hari; biaya kecil, menutup helper dari contingency.'],
        ['C-04', '71', '2', 'Rp57.000', 'Sedang: A20−1 + A35−1', 'Opsi crash paling hemat; dipakai bila A35 dan A20 '
         'berisiko bersamaan.'],
        ['F-04', '71', '2', 'Rp0 langsung', 'Rendah–sedang', 'Fast tracking utama; menambah risiko integrasi Android '
         'dan beban regresi.'],
        ['C-05', '70', '3', 'Rp123.500', 'Tinggi: A20−2 + A35−1', 'Hanya bila tertunda ≥3 hari; memerlukan uji '
         'lapangan tambahan dan persetujuan sponsor.'],
        ['F-07 / F-09', '68', '5', 'Rp0–Rp57.000', 'Tinggi', 'Keadaan darurat; risiko rework berlipat dan beban PM '
         'tinggi; perlu rencana uji regresi khusus.'],
        ['Crash tunggal A05/A06/A30–A34/A36/A28', '73', '0', 'Ada biaya', 'Tidak meningkatkan kinerja jadwal',
         'Ditolak; tidak menggeser M7.'],
    ]
    add_table(doc, ['Opsi', 'M7 (hk)', 'Hemat', 'Biaya langsung', 'Risiko', 'Sikap'], rows,
              widths=[2.6, 1.0, 1.0, 1.8, 3.8, 6.8], font_size=7.8, header_size=7.8,
              align=['left', 'center', 'center', 'right', 'left', 'left'])
    caption(doc, 'Tabel 8.5 Trade-off opsi kompresi dan sikap manajemen')

    H2(doc, '5.1 Aturan Pemicu (Playbook)')
    bullets(doc, [
        '**Pemicu 1 — A20 atau aktivitas kritis setelah M2 tertunda 1–2 hari:** aktifkan C-01 (helper C 6 jam, '
        'Rp57.000) atau F-04 (A21→A19 SS+2) melalui persetujuan PM; catat pada change log harian. Jika keduanya '
        'kombinasi, gunakan C-01 + F-05 untuk memulihkan 4 hari dengan biaya langsung Rp57.000.',
        '**Pemicu 2 — A35 atau M5 tertunda 1–2 hari:** aktifkan C-03 (A35 10→9, intensifikasi PM) dan geser tugas '
        'administrasi PM non-kritis dari W14; bila W14 tetap overload, gunakan helper C untuk kegiatan pilot '
        'dokumentasi maksimal 8 jam.',
        '**Pemicu 3 — keterlambatan ≥3 hari atau M7 terancam:** ajukan opsi C-04/C-05 atau F-05 + F-02 kepada sponsor; '
        'percepatan hanya boleh memakai contingency reserve yang tersedia (Rp940.000) dan harus disertai rencana uji '
        'regresi tambahan. Opsi F-07/F-09 hanya untuk keadaan darurat.',
        '**Larangan:** crash A05, A06, A30, A31, A32, A33, A34, A36, dan A28 secara tunggal karena tidak menggeser M7; '
        'fast tracking A20→A22 SS+4 atau lebih tanpa code freeze modul check-in; dan penggunaan management reserve '
        'untuk menutup keterlambatan rutin.',
        '**Pencatatan:** setiap aktivasi kompresi dicatat pada change log sebagai penyimpangan terkendali, beserta '
        'biaya aktual, hari yang dipulihkan, dan dampak terhadap risiko; hasilnya menjadi bahan evaluasi Tugas 3.',
    ], size=9.3)
    P(doc, 'Kesimpulan: baseline dipertahankan; playbook kompresi memberi ruang pemulihan hingga 5 hari dengan biaya '
           'langsung maksimum sekitar Rp123.500 (0,5% cost baseline) tetapi dengan kenaikan risiko yang harus '
           'dikendalikan melalui pengujian tambahan. Keputusan mengaktifkan opsi berada pada PM untuk pemulihan '
           '≤2 hari dan pada sponsor untuk pemulihan ≥3 hari atau yang memakai management reserve.', align='justify', size=9.3)

    H2(doc, '5.2 Versi dan Persetujuan PMP')
    rows = [
        ['v2.0', '15 Jan 2027', 'Charter v2 final, WBS, effort, milestone, anggaran', 'Tim / Tugas 1'],
        ['v2.1', '26 Feb 2027', 'Schedule baseline, resource plan, cost baseline, playbook kompresi, Log Perubahan',
         'PM dan sponsor pada gate M2 (Tugas 2)'],
    ]
    add_table(doc, ['Versi', 'Tanggal', 'Isi', 'Persetujuan'], rows, widths=[1.3, 2.2, 8.4, 5.1],
              font_size=8.2, header_size=8.2, align=['center', 'center', 'left', 'left'])
    caption(doc, 'Tabel 8.6 Riwayat versi PMP')
    P(doc, 'Dengan disetujuinya pembaruan ini, paket delapan dokumen Tugas 2 dinyatakan lengkap dan saling konsisten. '
           'Semua aktivitas A01–A36 tertelusur ke 36 work package WBS Tugas 1, seluruh milestone M1–M7 tetap pada '
           'tanggal semula, dan seluruh angka jadwal, sumber daya, serta biaya dapat direkonsiliasi dengan Charter '
           'Rp24.500.000. Dokumen ini menjadi dasar pelaksanaan dan pengendalian pada Tugas 3.', align='justify', size=9.2)

    # Landscape Log Perubahan
    sec = new_section(doc, landscape=True)
    sec.top_margin = Cm(1.2); sec.bottom_margin = Cm(1.2)
    sec.left_margin = Cm(1.5); sec.right_margin = Cm(1.5)
    H1(doc, '6. Log Perubahan terhadap Dokumen Tugas 1')
    P(doc, 'Tabel 8.7 mencatat seluruh perubahan terhadap dokumen Tugas 1 beserta alasan dan dampaknya. Perubahan '
           'disetujui pada gate M2 (26 Februari 2027) sebagai bagian pembaruan PMP v2.1; tidak ada perubahan '
           'lingkup, milestone, atau plafon anggaran. Rekapitulasi: 13 butir perubahan disetujui; 0 work package '
           'ditambah/dihapus; 0 milestone digeser; 0 rupiah perubahan plafon anggaran. Perubahan yang menyangkut '
           'atribut aktivitas juga tampak pada Dokumen 1 (Tabel 1.5) dan yang menyangkut biaya pada Dokumen 7 '
           '(Tabel 7.7).', align='justify', size=9.0)
    headers = ['No', 'Pokok perubahan', 'Bagian Tugas 1', 'Uraian perubahan', 'Alasan / bukti', 'Dampak',
               'Status']
    widths = [1.0, 2.7, 2.5, 6.3, 5.2, 5.6, 2.3]
    add_table(doc, headers, CHANGES, widths=widths, font_size=6.4, header_size=6.4,
              align=['center', 'left', 'left', 'left', 'left', 'left', 'center'])
    caption(doc, 'Tabel 8.7 Log Perubahan terhadap dokumen Tugas 1 (PMP v2.1)')

    doc.save(f'{OUT}/Dokumen8_Pembaruan_PMP_Analisis_Kompresi_Log_Perubahan_SipresMobile.docx')
    print('doc8 saved')


if __name__ == '__main__':
    build()
