import sys, math
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

HIGH_RISK = {
    'A06': ('Rancangan UX/UI masih terbuka terhadap umpan balik pengguna; iterasi prototipe dapat meleset dari M2.', 'R2/R3'),
    'A12': ('Mesin geofence dan sesi presensi bergantung pada kalibrasi radius 50 m dan data ruang kelas.', 'R2'),
    'A14': ('Integrasi SIAKAD read-only bergantung ketersediaan API dan dokumentasi pihak kampus.', 'R1'),
    'A20': ('Check-in GPS dan pemindai QR harus mencapai target waktu proses dan akurasi di dalam ruangan.', 'R2'),
    'A24': ('Dashboard dosen menuntut kesesuaian alur buka/tutup sesi dan persetujuan izin dengan kebiasaan dosen.', 'R3'),
    'A31': ('Uji keamanan pihak ketiga dapat menemukan temuan yang memerlukan perbaikan berulang.', 'R4'),
    'A32': ('Deployment production dan cut-over bergantung koordinasi TIK, data migrasi, dan rollback.', 'R1/R6'),
    'A35': ('Adopsi pilot dua fakultas (48 kelas, 96 dosen, 1.850 mahasiswa) bergantung kesiapan pengguna dan perangkat.', 'R3/R6'),
}
PATH_ITEMS = ['A01', 'A05', 'A06', 'M2', 'A17', 'A18', 'A21', 'A19', 'A20', 'A22', 'A28', 'A30', 'M5', 'A35']


def prob_row(ef):
    z1, p1 = D.PROB[ef]
    z2, p2 = D.PROB_ALL[ef]
    return ef, H.date_s(D.WD[ef - 1], short=False), z1, p1 * 100, z2, p2 * 100


def build():
    doc = new_document('Estimasi Durasi (PERT)', 'Dokumen 3 dari 8',
                       'Estimasi Tiga Titik, Durasi Harapan, Deviasi Standar, dan Probabilitas Penyelesaian — Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Metode')
    P(doc, 'Dokumen ini mengestimasi durasi setiap aktivitas A01–A36 dengan teknik PERT tiga titik (optimis O, paling '
           'mungkin M, pesimis P), menghitung durasi harapan (te) dan deviasi standar (σ), lalu menilai probabilitas proyek '
           'selesai pada tanggal target M7 21 Mei 2027. Estimasi dilakukan dalam satuan hari kerja pada kalender Senin–Jumat '
           'dengan tujuh hari libur nasional 2027 (lihat Dokumen 5). Durasi M yang dipakai pada jadwal baseline Dokumen 4–5 '
           'identik dengan te karena O dan P disusun simetris terhadap M.', align='justify')

    H2(doc, '1.1 Rumus PERT')
    rows = [
        ['Durasi harapan aktivitas', 'te = (O + 4M + P) / 6', 'Rata-rata tertimbang distribusi beta; bobot terbesar pada M.'],
        ['Deviasi standar aktivitas', 'σ = (P − O) / 6', 'Setengah rentang optimis–pesimis dibagi tiga (rentang ±3σ).'],
        ['Varians aktivitas', 'σ² = [(P − O) / 6]²', 'Varians jumlah aktivitas pada jalur = jumlah varians aktivitas.'],
        ['Penyederhanaan simetris', 'O = M − a; P = M + a; te = M; σ = a / 3; σ² = a² / 9',
         'a = rentang ketidakpastian (hari kerja); dipilih 1, 2, atau 0 untuk A03 (LOE tetap).'],
        ['Probabilitas selesai', 'Z = (T − TE) / σ; P = Φ(Z)', 'T = hari kerja target; TE = durasi harapan proyek; Φ fungsi distribusi normal baku kumulatif.'],
    ]
    add_table(doc, ['Komponen', 'Rumus', 'Keterangan'], rows, widths=[4.4, 5.6, 6.8], font_size=8.8, header_size=8.8,
              align=['left', 'left', 'left'])
    caption(doc, 'Tabel 3.1 Rumus PERT yang digunakan')

    H1(doc, '2. Basis Penentuan O, M, dan P')
    P(doc, 'Durasi paling mungkin M diambil dari model jadwal baseline (Dokumen 1 dan 4) yang telah dikoreksi terhadap '
           'kalender dan kapasitas tim. Nilai O dan P tidak ditebak per aktivitas satu per satu; rentang ketidakpastian '
           'dibedakan menurut tingkat risiko aktivitas agar konsisten dan dapat diaudit:', align='justify')
    bullets(doc, [
        '**Aktivitas berisiko tinggi (a = 2 hari kerja):** O = M − 2 dan P = M + 2. Rentang ±2 hari dipilih karena variasi '
        'hasil pekerjaan (umpan balik desain, kualitas integrasi, akurasi lapangan, temuan keamanan) berpotensi mengubah '
        'durasi hingga satu blok pekerjaan kecil. Delapan aktivitas berisiko tinggi adalah A06, A12, A14, A20, A24, A31, '
        'A32, dan A35.',
        '**Aktivitas berisiko rendah–sedang (a = 1 hari kerja):** O = M − 1 dan P = M + 1. Aktivitas rutin dengan '
        'kebutuhan dan keluaran yang jelas hanya bervariasi satu hari kerja ke atas atau ke bawah.',
        '**Aktivitas level-of-effort A03 (a = 0):** usaha 32 jam tersebar sepanjang 16 minggu (71 hari kerja); durasinya '
        'melekat pada periode proyek sehingga O = M = P = 71 dan σ = 0. Durasi ini tidak boleh ditafsirkan sebagai 71 hari '
        'kerja kontinu untuk satu tugas, melainkan periode pengelolaan mingguan PM.',
        '**Asumsi independensi:** varians aktivitas yang tidak berada pada jalur penggerak yang sama dijumlahkan hanya bila '
        'aktivitas-aktivitas tersebut berada pada jalur kritis ke finish. Korelasi antaraktivitas diabaikan; ini asumsi '
        'PERT standar yang membuat estimasi probabilitas cenderung moderat.',
    ], size=9.5)

    doc.add_page_break()
    rows = []
    for aid, (reason, risks) in HIGH_RISK.items():
        p = D.PERT[aid]
        rows.append([aid, D.WBS[aid], H.act_name(aid), str(p['M']), str(p['O']), str(p['P']), f"±{p['a']}",
                     f"{p['sigma']:.3f}".replace('.', ','), f"{p['var']:.3f}".replace('.', ','), risks, reason])
    add_table(doc, ['ID', 'WBS', 'Aktivitas', 'M', 'O', 'P', 'a', 'σ', 'σ²', 'Risiko', 'Alasan rentang ±2 hari'], rows,
              widths=[0.9, 0.9, 3.4, 0.6, 0.6, 0.6, 0.6, 0.9, 0.9, 1.1, 6.4], font_size=7.2, header_size=7.2,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'center', 'center', 'center', 'left'])
    caption(doc, 'Tabel 3.2 Aktivitas berisiko tinggi dengan rentang ketidakpastian a = 2 hari kerja')
    P(doc, 'Untuk 27 aktivitas lainnya berlaku a = 1 hari kerja sehingga O = M − 1, P = M + 1, σ = 0,333, dan σ² = 0,111; '
           'khusus A03 berlaku a = 0 dengan O = M = P = 71, σ = 0, dan σ² = 0. Daftar lengkap disajikan pada Tabel 3.3.', align='justify', size=9.5)

    # Landscape full PERT table
    new_section(doc, landscape=True)
    H1(doc, '3. Estimasi Tiga Titik dan Parameter PERT per Aktivitas')
    P(doc, 'Kolom O, M, dan P dalam hari kerja. Baris berlatar merah muda adalah delapan aktivitas berisiko tinggi (a = 2); '
           'A03 adalah aktivitas LOE dengan durasi tetap. Perhatikan bahwa te selalu sama dengan M karena penyusunan simetris '
           'O = M − a dan P = M + a; dengan demikian jadwal baseline memakai angka yang sama dengan durasi harapan PERT.', align='justify', size=9.5)
    headers = ['ID', 'Kode WBS', 'Nama Aktivitas', 'O', 'M', 'P', 'te', 'σ', 'σ²', 'Klasifikasi ketidakpastian']
    widths = [1.1, 1.4, 8.6, 1.2, 1.2, 1.2, 1.2, 1.5, 1.5, 6.9]
    rows = []
    fills = {}
    for i, a in enumerate(D.ACTS):
        aid = a[0]
        p = D.PERT[aid]
        if aid == 'A03':
            cls = 'LOE tetap (a = 0)'
        elif aid in HIGH_RISK:
            cls = 'Tinggi (a = 2)'
            fills[i] = 'FDECEC'
        else:
            cls = 'Rendah–sedang (a = 1)'
        rows.append([aid, a[1], a[2], str(p['O']), str(p['M']), str(p['P']), f"{p['te']:.1f}",
                     f"{p['sigma']:.3f}".replace('.', ','), f"{p['var']:.3f}".replace('.', ','), cls])
    add_table(doc, headers, rows, widths=widths, font_size=7.8, header_size=7.8,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'center', 'center', 'left'],
              row_fills=fills)
    caption(doc, 'Tabel 3.3 O, M, P, te, deviasi standar, dan varians seluruh aktivitas SipresMobile')
    note_box(doc, 'Catatan pembulatan: σ dan σ² ditampilkan tiga desimal. Nilai eksak untuk a = 1 adalah σ = 1/3 ≈ 0,333 dan '
                 'σ² = 1/9 ≈ 0,111; untuk a = 2 adalah σ = 2/3 ≈ 0,667 dan σ² = 4/9 ≈ 0,444. Perhitungan probabilitas memakai '
                 'nilai eksak pecahan, bukan nilai yang dibulatkan pada tabel.', fill='EAF1FB', border='5B7DB1')

    # Portrait again
    new_section(doc, landscape=False)
    H1(doc, '4. Durasi Harapan Proyek dan Varians Jalur Kritis')
    P(doc, 'Karena semua te aktivitas sama dengan durasi M pada model jadwal, forward pass PDM dengan te menghasilkan '
           'penyelesaian pekerjaan teknis pada hari kerja ke-71 (selesai 18 Mei 2027). Dua hari kerja berikutnya adalah '
           'kegiatan reviu, administrasi, dan penandatanganan berita acara serah terima (lag FS+2 dari A35, A36, dan A04 ke '
           'M7), sehingga durasi harapan proyek sampai M7 adalah TE = 73 hari kerja, bertepatan dengan tanggal target '
           '21 Mei 2027. Jalur kritis utama yang menggerakkan penyelesaian teknis adalah:', align='justify')
    chain = []
    for n in PATH_ITEMS:
        if n in D.MH:
            chain.append(f'{n} (milestone, σ²=0)')
        else:
            p = D.PERT[n]
            chain.append(f"{n} (M={p['M']}, a={p['a']}, σ²={p['var']:.3f})".replace('.', ','))
    P(doc, ' → '.join(chain), size=9)
    P(doc, f"Varians jalur utama = {D.DRIVE_VAR:.4f}".replace('.', ',') + f" dan deviasi standar σ = √{D.DRIVE_VAR:.4f}".replace('.', ',') +
           f" = {D.DRIVE_SIGMA:.4f}".replace('.', ',') + ' hari kerja. Angka ini identik dengan jumlah varians aktivitas '
           'pada jalur penggerak A01–A05–A06–M2–A17–A18–A21–A19–A20–A22–A28–A30–M5–A35; aktivitas paralel seperti A33, A36, '
           'dan A04 tidak menambah varians jalur ini karena merupakan rantai pengikut setelah A35 (A36 bergantung FF pada A35, '
           'A04 bergantung FF pada A35 dan A36).', align='justify')
    P(doc, f"Untuk uji konservatif, seluruh 23 aktivitas kritis dijumlahkan variansnya: σ² = {D.ALL_VAR:.4f}".replace('.', ',') +
           f" dan σ = {D.ALL_SIGMA:.4f}".replace('.', ',') + ' hari kerja. Pendekatan ini menganggap semua cabang kritis '
           'berjalan independen dan dapat bersamaan terlambat, sehingga menghasilkan rentang kepercayaan yang lebih lebar.', align='justify')

    rows = [
        ['Jalur kritis utama (penggerak)', 'A01–A05–A06–M2–A17–A18–A21–A19–A20–A22–A28–A30–M5–A35',
         f'{D.DRIVE_VAR:.4f}'.replace('.', ','), f'{D.DRIVE_SIGMA:.4f}'.replace('.', ','), '90,5%'],
        ['Konservatif seluruh aktivitas kritis', '23 aktivitas kritis (daftar di Dokumen 4)', f'{D.ALL_VAR:.4f}'.replace('.', ','),
         f'{D.ALL_SIGMA:.4f}'.replace('.', ','), '83,5%'],
    ]
    add_table(doc, ['Skenario', 'Cakupan varians', 'σ² (hari²)', 'σ (hari)', 'P(selesai ≤ 73 hari)'], rows,
              widths=[4.0, 6.1, 1.9, 1.8, 3.0], font_size=8.2, header_size=8.2,
              align=['left', 'left', 'center', 'center', 'center'])
    caption(doc, 'Tabel 3.4 Varians dan deviasi standar proyek sampai M7')

    H1(doc, '5. Probabilitas Selesai pada Tanggal Target')
    P(doc, 'Karena TE = 73 hari kerja dan target M7 adalah hari kerja ke-73 (21 Mei 2027), probabilitas proyek selesai '
           'tepat pada atau sebelum target dihitung dari Z = (T − TE) / σ. Tabel 3.5 memberi gambaran untuk beberapa '
           'tanggal penyelesaian teknis di sekitar target; tanggal dikonversi dari indeks hari kerja ke kalender dengan '
           'memperhitungkan libur nasional.', align='justify')
    rows = []
    for ef in [71, 72, 73, 74, 78]:
        ef_, dt_, z1, p1, z2, p2 = prob_row(ef)
        rows.append([str(ef_), dt_, f'{z1:.3f}'.replace('.', ','), f'{p1:.1f}%'.replace('.', ','),
                     f'{z2:.3f}'.replace('.', ','), f'{p2:.1f}%'.replace('.', ',')])
    add_table(doc, ['Hari kerja ke-', 'Tanggal', 'Z jalur utama', 'P jalur utama', 'Z konservatif', 'P konservatif'],
              rows, widths=[2.0, 2.9, 2.5, 2.8, 2.5, 2.8], font_size=8.4, header_size=8.4,
              align=['center', 'center', 'center', 'center', 'center', 'center'])
    caption(doc, 'Tabel 3.5 Probabilitas proyek selesai pada atau sebelum tanggal tertentu')
    P(doc, 'Contoh perhitungan untuk target M7 = hari kerja ke-73:', size=9.5)
    P(doc, f"Z = (73 − 71) / {D.DRIVE_SIGMA:.4f}".replace('.', ',') + f" = 1,309 → Φ(1,309) = 90,5% (jalur utama); "
           f"dengan σ konservatif Z = (73 − 71) / {D.ALL_SIGMA:.4f}".replace('.', ',') + ' = 0,973 → Φ(0,973) = 83,5%.', size=9.5)
    bullets(doc, [
        '**Peluang memenuhi target 21 Mei 2027:** 90,5% berdasarkan jalur utama dan 83,5% berdasarkan asumsi konservatif. '
        'Ini berarti risiko keterlambatan melewati 21 Mei sekitar 9,5–16,5% dan perlu dikelola sebagai cadangan jadwal.',
        '**Cadangan jadwal 2 hari:** pekerjaan teknis berakhir hari kerja ke-71 (18 Mei 2027); dua hari tersisa untuk reviu '
        'dan administrasi. Bila pekerjaan teknis bergeser lebih dari 2 hari, M7 langsung terdampak.',
        '**Untuk keyakinan ≥95% pada jalur utama:** diperlukan T = 71 + 1,645 × 1,528 ≈ 73,5 hari kerja, artinya setara '
        'penyelesaian teknis paling lambat hari kerja ke-72 (19 Mei 2027); bila memakai asumsi konservatif diperlukan '
        'T ≈ 71 + 1,645 × 2,055 ≈ 74,4 hari kerja (24 Mei 2027), sehingga perlu tambahan cadangan 2 hari di luar target '
        'Charter atau tindakan kompresi pada Dokumen 8.',
        '**Keterbatasan:** distribusi beta dan independensi varians adalah pendekatan; data historis tim terbatas sehingga '
        'nilai a bersifat penilaian ahli. Pada Tugas 3, varians akan diperbarui dengan data aktual dan risiko terkuantifikasi.',
    ], size=9.5)

    H1(doc, '6. Rekapitulasi Aktivitas Berisiko Tinggi dan Implikasi Pengendalian')
    P(doc, 'Delapan aktivitas dengan a = 2 menyumbang seluruh varians non-sepele pada perkiraan di atas. Pengendalian '
           'dipusatkan pada aktivitas tersebut serta aktivitas kritis yang beririsan dengan risiko Tugas 1:', align='justify')
    rows = []
    for aid, (reason, risks) in HIGH_RISK.items():
        p = D.PERT[aid]
        crit = 'Ya' if abs(D.TF[aid]) < 1e-9 else 'Tidak'
        rows.append([aid, H.act_name(aid), str(p['M']), f"{p['sigma']:.3f}".replace('.', ','), crit,
                     f'{p["var"]:.3f}'.replace('.', ','), risks,
                     'Rencana respons: ' + {
                         'A06': 'prototipe diuji 2 iterasi; keputusan desain pada M2.',
                         'A12': 'kalibrasi radius di 10 ruang kelas sejak W4; uji beban.',
                         'A14': 'mock API + kontrak API disepakati W2; eskalasi sponsor bila dokumen belum ada W3.',
                         'A20': 'uji lapangan GPS 100 check-in; fallback QR untuk akurasi rendah.',
                         'A24': 'demo mingguan ke dosen; daftar fitur dashboard dibekukan M2.',
                         'A31': 'jadwalkan uji keamanan di awal W12; prioritas temuan kritis.',
                         'A32': 'latihan cut-over dan rollback H-3; koordinasi TIK mingguan.',
                         'A35': 'champion fakultas, kanal bantuan, dan daily stand-up pilot.',
                     }[aid]])
    add_table(doc, ['ID', 'Aktivitas', 'M', 'σ', 'Kritis', 'σ²', 'Risiko', 'Rencana respons risiko durasi'], rows,
              widths=[0.9, 3.6, 0.7, 0.9, 1.0, 0.9, 1.4, 7.6], font_size=7.4, header_size=7.4,
              align=['center', 'left', 'center', 'center', 'center', 'center', 'center', 'left'])
    caption(doc, 'Tabel 3.6 Aktivitas berisiko tinggi dan rencana respons durasi')

    doc.save(f'{OUT}/Dokumen3_Estimasi_Durasi_PERT_SipresMobile.docx')
    print('doc3 saved')


if __name__ == '__main__':
    build()
