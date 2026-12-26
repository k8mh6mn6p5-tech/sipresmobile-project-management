import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'


def build():
    doc = new_document('Network Diagram dan Analisis Jalur Kritis',
                       'Dokumen 4 dari 8',
                       'Diagram AON/PDM, Perhitungan ES–EF–LS–LF–Total Float–Free Float, dan Jalur Kritis — Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Metode')
    P(doc, 'Dokumen ini menyusun network diagram proyek SipresMobile dengan metode Activity-on-Node (AON) dan '
           'Precedence Diagramming Method (PDM), lalu menghitung Early Start (ES), Early Finish (EF), Late Start (LS), '
           'Late Finish (LF), Total Float (TF), Free Float (FF), dan jalur kritis. Input diagram adalah 36 aktivitas '
           'A01–A36, tujuh milestone M1–M7, serta 66 dependensi (FS, SS, FF) dengan lead/lag dari Dokumen 1. Durasi '
           'yang dipakai adalah durasi paling mungkin M yang sama dengan durasi harapan te PERT (Dokumen 3), dalam hari '
           'kerja pada kalender Senin–Jumat 2027.', align='justify')
    P(doc, 'Seluruh perhitungan dilakukan secara konsisten dengan pendekatan CPM standar. Milestone diperlakukan '
           'sebagai event berdurasi nol yang harus dicapai oleh predecessor-nya, bukan sebagai hard constraint yang '
           'memaksa tanggal tertentu. Dengan demikian milestone kritis (M2, M5, M7) memperoleh TF = 0 karena berada '
           'di jalur penggerak, sedangkan milestone non-kritis (M1, M3, M4, M6) memiliki float positif yang menunjukkan '
           'seberapa besar pergeseran masih diizinkan sebelum memengaruhi M7.', align='justify')

    H2(doc, '1.1 Aturan Forward Pass dan Backward Pass')
    rows = [
        ['FS', 'ES(s) ≥ EF(p) + lag', 'EF(s) = ES(s) + D(s)', 'Tidak ada penyesuaian khusus'],
        ['SS', 'ES(s) ≥ ES(p) + lag', 'EF(s) = ES(s) + D(s)', 'Start-to-start dengan lag'],
        ['FF', 'EF(s) ≥ EF(p) + lag', 'ES(s) = EF(s) − D(s)', 'Finish-to-finish; ES diturunkan dari EF'],
        ['SF', 'EF(s) ≥ ES(p) + lag', 'ES(s) = EF(s) − D(s)', 'Tidak dipakai pada baseline ini'],
        ['Backward FS', 'LF(p) ≤ LS(s) − lag', 'LS(p) = LF(p) − D(p)', 'Untuk SS: LS(p) ≤ LS(s) − lag'],
        ['Backward FF', 'LF(p) ≤ LF(s) − lag', 'LS(p) = LF(p) − D(p)', 'Untuk FF: LF(p) ≤ LF(s) − lag'],
        ['Total Float', 'TF(n) = LS(n) − ES(n) = LF(n) − EF(n)', '—', 'Besaran pergeseran tanpa menunda M7'],
        ['Free Float', 'FF(n) = min(ES(succ) − EF(n)) untuk FS; min(ES(succ) − ES(n)) untuk SS; min(EF(succ) − EF(n)) untuk FF', '—',
         'Pergeseran tanpa menunda successor terdekat'],
        ['Jalur kritis', 'TF(n) = 0', '—', 'Rangkaian aktivitas yang menentukan durasi proyek'],
    ]
    add_table(doc, ['Tipe / Komponen', 'Rumus forward / syarat', 'Rumus turunan', 'Catatan'], rows,
              widths=[2.4, 6.7, 3.5, 4.2], font_size=8.0, header_size=8.0,
              align=['left', 'left', 'left', 'left'])
    caption(doc, 'Tabel 4.1 Aturan perhitungan jaringan AON/PDM')
    P(doc, 'Waktu dinyatakan dalam hari kerja terukur dari 0 (Senin, 1 Februari 2027 pukul 00.00). EF = 5 berarti '
           'pekerjaan selesai pada akhir hari kerja ke-5; tanggal kalender yang bersesuaian adalah Jumat, 5 Februari 2027. '
           'Proyek dimulai pada hari kerja ke-0 dan M7 ditargetkan pada hari kerja ke-73 (Jumat, 21 Mei 2027). Tanggal '
           'kalender lengkap per aktivitas disajikan pada Dokumen 5.', align='justify', size=9.5)

    doc.add_page_break()
    H1(doc, '2. Forward Pass — Perhitungan ES dan EF')
    P(doc, 'Forward pass dimulai dari A01 dan A03 yang tidak memiliki predecessor dengan ES = 0. Setiap node dihitung '
           'berdasarkan nilai maksimum dari seluruh predecessor sesuai tipe dependensi. Beberapa titik kritis perhitungan: ', align='justify')
    bullets(doc, [
        '**A05** ES = EF(A01) + 0 = 5; EF = 5 + 8 = 13. **A06** bergantung SS+2 pada A05 sehingga ES = ES(A05) + 2 = 7; '
        'EF = 7 + 10 = 17. **A07** bergantung SS+0 pada A05 dengan ES = 5 dan EF = 10.',
        '**A08** SS+3 dari A06 → ES = 7 + 3 = 10; EF = 14. **A09** FS dari A07 dan A08 → ES = max(10, 14) = 14; EF = 17. '
        '**M2** FS+3 dari A06 (EF 17 + 3 = 20) dan A09 (EF 17 + 3 = 20) → ES = 20.',
        '**A11** EF = 20 → **A17** ES = 20 (FS dari A11 dan M2) EF = 24 → **A18** ES = 24 EF = 29 → '
        '**A21** ES = 29 EF = 33 → **A19** ES = 33 EF = 39 → **A20** ES = 39 EF = 46 → **A22** ES = 46 EF = 51.',
        '**A22** menerima FS dari A21 (EF 33) dan A20 (EF 46); ES = max(33, 46) = 46. **A28**, **A29**, dan **A31** '
        'semuanya mulai ES = 51. **A30** bergantung SS+3 pada A28 dan A29 → ES = 51 + 3 = 54; EF = 60.',
        '**A33** SS+2 dari A30 → ES = 54 + 2 = 56; EF = 61. **A32** FS dari A31 → ES = 57; EF = 61. '
        '**M5** FS+1 dari A30 (EF 60 + 1 = 61) dan FS+4 dari A31 (EF 57 + 4 = 61) → ES = 61.',
        '**A35** FS dari A32, A33, dan M5 → ES = max(61, 61, 61) = 61; EF = 61 + 10 = 71. **A36** FF dari A35 → '
        'EF = EF(A35) = 71; ES = 71 − 5 = 66. **A04** FF dari A35 dan A36 → EF = 71; ES = 71 − 4 = 67. '
        '**M7** FS+2 dari A35, A36, dan A04 → ES = max(71 + 2) = 73.',
    ], size=9.3)
    P(doc, 'Tanggal milestone hasil forward pass sama dengan target Tugas 1: M1 hari kerja ke-5 (5 Feb 2027), M2 ke-20 '
           '(26 Feb 2027), M3 ke-32 (19 Mar 2027), M4 ke-46 (9 Apr 2027), M5 ke-61 (30 Apr 2027), M6 ke-62 (3 Mei 2027), '
           'dan M7 ke-73 (21 Mei 2027). Ini menunjukkan model jaringan mereproduksi komitmen jadwal Tugas 1 tanpa '
           'memerlukan hard constraint pada milestone.', align='justify', size=9.5)

    # Landscape: network full
    new_section(doc, landscape=True)
    H1(doc, '3. Network Diagram AON/PDM')
    P(doc, 'Gambar 4.1 menampilkan seluruh 43 node (36 aktivitas + 7 milestone) dan 66 dependensi. Kotak node memuat '
           'ID, nama aktivitas ringkas, durasi (D), ES/EF, LS/LF, dan total float (TF). Garis berpanah menunjukkan '
           'dependensi; label pada garis menunjukkan tipe dan lag (FS, SS, FF). Kotak milestone digambar dengan bentuk '
           'berbeda dan durasi nol. Gambar 4.2 menyoroti jalur kritis dengan warna merah.', align='justify', size=9.5)
    add_image(doc, f'{OUT}/network_full.png', width_cm=22.5,
              cap='Gambar 4.1 Network diagram lengkap AON/PDM proyek SipresMobile (43 node, 66 dependensi)')
    doc.add_page_break()
    add_image(doc, f'{OUT}/network_critical.png', width_cm=23.5,
              cap='Gambar 4.2 Network diagram dengan jalur kritis (merah) dan aktivitas non-kritis (biru)')

    # Landscape table all nodes
    new_section(doc, landscape=True)
    H1(doc, '4. Tabel Perhitungan ES, EF, LS, LF, Total Float, dan Free Float')
    P(doc, 'Tabel 4.2 memuat hasil lengkap forward dan backward pass untuk seluruh 43 node. Baris berlatar merah '
           'muda adalah node kritis dengan TF = 0 dan FF = 0. Kolom Keterangan menunjukkan milestone yang terkait atau '
           'catatan khusus untuk LOE A03. Perhatikan bahwa FF tidak pernah melampaui TF; hubungan ini merupakan salah '
           'satu pemeriksaan konsistensi perhitungan jaringan.', align='justify', size=9.5)
    headers = ['ID', 'WBS', 'Nama Aktivitas / Milestone', 'Durasi', 'ES', 'EF', 'LS', 'LF', 'TF', 'FF', 'Kritis',
               'Keterangan']
    widths = [1.1, 1.1, 7.8, 1.2, 1.1, 1.1, 1.1, 1.1, 1.1, 1.1, 1.3, 6.7]
    rows = []
    fills = {}
    for i, n in enumerate(D.NODES):
        is_m = n in D.MH
        nama = D.MH[n][2] if is_m else D.NAME[n]
        crit = abs(D.TF[n]) < 1e-9
        if crit:
            fills[i] = 'FDECEC'
        if is_m:
            ket = 'Milestone ' + ('kritis' if crit else 'non-kritis') + f'; target {H.date_s(D.MH[n][4])}'
        elif n == 'A03':
            ket = 'LOE 71 hari; TF 2 karena SS+0 dari A01 dan FS+2 ke M7'
        elif n == 'A34':
            ket = 'Hampir kritis (TF 1); pengguna tahap pilot'
        elif crit:
            ket = f'Kritis; PIC {D.OWNER[n]}'
        else:
            ket = f'Non-kritis; PIC {D.OWNER[n]}'
        rows.append([n, D.WBS[n], nama, H.fnum(D.DUR[n]), H.fnum(D.ES[n]), H.fnum(D.EF[n]), H.fnum(D.LS[n]),
                     H.fnum(D.LF[n]), H.fnum(D.TF[n]), H.fnum(D.FF[n]), 'Ya' if crit else 'Tidak', ket])
    add_table(doc, headers, rows, widths=widths, font_size=7.0, header_size=7.0,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'center', 'center',
                     'center', 'center', 'left'], row_fills=fills)
    caption(doc, 'Tabel 4.2 Hasil forward dan backward pass per node (hari kerja; waktu 0 = 1 Februari 2027)')
    note_box(doc, 'Waktu memakai konvensi finish-to-start hari kerja: EF = ES + durasi. Dengan demikian aktivitas '
                  'berdurasi 5 hari yang mulai ES = 0 selesai EF = 5 (akhir hari kerja ke-5, Jumat 5 Februari 2027), '
                  'dan M7 pada EF = 73 jatuh pada Jumat 21 Mei 2027. Nilai LS/LF milestone non-kritis dapat sangat '
                  'besar karena milestone tersebut tidak membatasi jalur pekerjaan apa pun selain predecessor langsungnya.',
             fill='EAF1FB', border='5B7DB1')

    # Landscape path
    new_section(doc, landscape=True)
    H1(doc, '5. Identifikasi Jalur Kritis')
    P(doc, 'Jalur kritis adalah rangkaian node dengan TF = 0 dari awal hingga M7. Terdapat 23 aktivitas kritis '
           '(A01, A04, A05, A06, A07, A08, A09, A10, A11, A17, A18, A19, A20, A21, A22, A28, A29, A30, A31, A32, '
           'A33, A35, A36) dan 3 milestone kritis (M2, M5, M7). Karena beberapa cabang paralel sama-sama memiliki '
           'total float nol, jaringan memiliki 72 kombinasi jalur kritis; seluruhnya bermuara pada M7 dengan panjang 73 '
           'hari kerja.', align='justify', size=9.5)

    H2(doc, '5.1 Rangkaian Penggerak Utama (Jalur Kritis Utama)')
    P(doc, 'Rangkaian berikut adalah jalur kritis utama yang paling menentukan durasi dan menjadi fokus pengendalian; '
           'setiap penundaan satu hari pada salah satu aktivitas di dalamnya menunda M7 satu hari bila tidak dikompensasi:', align='justify', size=9.5)
    chain_main = 'A01 (0–5) → A05 (5–13) → A06 (7–17) → M2 (20) → A17 (20–24) → A18 (24–29) → A21 (29–33) → A19 (33–39) → A20 (39–46) → A22 (46–51) → A28 (51–59) → A30 (54–60) → M5 (61) → A35 (61–71) → M7 (73)'
    P(doc, '**' + chain_main + '**', size=9.2)
    P(doc, 'Perhatikan bahwa beberapa panah tidak menambah durasi secara harfiah karena berupa SS/FF dengan lag: '
           'A05 → A06 SS+2 dan A06 → M2 FS+3 memberi jeda 3 hari untuk reviu charter, M2 → A17 FS+0 menandai mulai '
           'backend/integrasi setelah baseline disetujui, dan M5 → A35 FS+0 menjadi gerbang menuju pilot. Rantai '
           'tersebut tetap kritis karena ES dan EF setiap node sama dengan LS dan LF-nya.', align='justify', size=9.2)

    H2(doc, '5.2 Cabang Kritis Paralel')
    rows = [
        ['Cabang analisis dan desain',
         'A05 → A07 → A08 → A09 → M2 dan A07 → A10 → A11 → A17',
         'A07 (5–10), A08 (10–14), A09 (14–17), A10 (10–14), A11 (14–20)',
         'Cabang ini bertemu di M2 (20) dan A17; keterlambatan A07–A11 juga menunda M2 dan M7.'],
        ['Cabang pengujian dan keamanan',
         'A22 → A29 → A30 → A33 → A35 dan A22 → A31 → A32 → A35',
         'A29 (51–56), A31 (51–57), A32 (57–61), A33 (56–61)',
         'Ketiga cabang (A28, A29, A31) berangkat dari A22 dan harus selesai bersamaan pada A35 (61).'],
        ['Cabang penutupan',
         'A35 → A36 → A04 → M7',
         'A36 (66–71), A04 (67–71)',
         'A36 5 hari dan A04 4 hari berjalan paralel setelah A35 (FF) lalu menunggu FS+2 ke M7.'],
        ['Cabang pilot',
         'M5 → A35 → M7',
         'A35 (61–71)',
         'A35 menggerakkan seluruh pekerjaan pilot 10 hari; menjadi titik kendali terbesar setelah M5.'],
    ]
    add_table(doc, ['Cabang', 'Rangkaian', 'Node kritis', 'Konsekuensi keterlambatan'], rows,
              widths=[3.6, 7.4, 6.2, 8.3], font_size=8.0, header_size=8.0,
              align=['left', 'left', 'left', 'left'])
    caption(doc, 'Tabel 4.3 Cabang-cabang kritis paralel dan konsekuensinya')

    H2(doc, '5.3 Aktivitas Non-Kritis dan Float')
    P(doc, 'Tabel 4.3 merangkum 13 aktivitas non-kritis dan 4 milestone non-kritis beserta total float dan free '
           'float-nya. Aktivitas dengan float kecil (A34 TF 1, A03 TF 2, A12/A13 TF 4, A15/A24/A25/A26/M4 TF 5) '
           'perlu dipantau karena dapat menjadi kritis bila predecessor bergeser.', align='justify', size=9.5)
    headers = ['ID', 'WBS', 'Aktivitas / Milestone', 'Durasi', 'ES', 'EF', 'LS', 'LF', 'TF', 'FF', 'Catatan']
    widths = [1.1, 1.1, 6.8, 1.2, 1.1, 1.1, 1.1, 1.1, 1.1, 1.1, 8.7]
    rows = []
    for n in D.NODES:
        if abs(D.TF[n]) < 1e-9:
            continue
        is_m = n in D.MH
        nama = D.MH[n][2] if is_m else D.NAME[n]
        if is_m:
            note = 'Milestone non-kritis; target ' + H.date_s(D.MH[n][4]) + ' (natural forward pass), float ' + H.fnum(D.TF[n]) + ' hari'
        elif D.TF[n] <= 2:
            note = 'Float sangat kecil — pantau ketat'
        elif D.TF[n] <= 5:
            note = 'Float kecil — kandidat percepatan'
        else:
            note = 'Float besar — dapat digeser untuk leveling'
        rows.append([n, D.WBS[n], nama, H.fnum(D.DUR[n]), H.fnum(D.ES[n]), H.fnum(D.EF[n]), H.fnum(D.LS[n]),
                     H.fnum(D.LF[n]), H.fnum(D.TF[n]), H.fnum(D.FF[n]), note])
    add_table(doc, headers, rows, widths=widths, font_size=7.4, header_size=7.4,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'center', 'center', 'center',
                     'center', 'left'])
    caption(doc, 'Tabel 4.4 Node non-kritis beserta total float dan free float')
    P(doc, 'Terdapat 13 aktivitas non-kritis dan 4 milestone non-kritis, sehingga total node non-kritis 17; '
           'bersama 23 aktivitas kritis dan 3 milestone kritis, jumlah keseluruhan adalah 43 node. Seluruh node '
           'memenuhi TF ≥ FF ≥ 0, dan tidak ada float negatif yang menandakan jadwal tidak layak.', align='justify', size=9.5)

    # Portrait: validation and implications
    new_section(doc, landscape=False)
    H1(doc, '6. Pemeriksaan Konsistensi dan Implikasi Pengendalian')
    rows = [
        ['Jumlah node', '43 (36 aktivitas + 7 milestone)', 'Sesuai Dokumen 1'],
        ['Jumlah dependensi', '66 (FS 55, SS 8, FF 3, SF 0)', 'Sesuai Tabel 1.4 Dokumen 1'],
        ['Panjang jalur kritis', '73 hari kerja (EF M7)', 'M7 = 21 Mei 2027'],
        ['Aktivitas kritis', '23 aktivitas', 'Daftar pada Subbagian 5'],
        ['Milestone kritis', 'M2, M5, M7', 'TF = 0'],
        ['TF minimum non-kritis', 'A34 TF = 1', 'Hampir kritis'],
        ['Konsistensi float', 'TF ≥ FF ≥ 0 untuk semua node', 'Tidak ada float negatif'],
        ['Tanggal milestone forward pass', 'M1 5 Feb, M2 26 Feb, M3 19 Mar, M4 9 Apr, M5 30 Apr, M6 3 Mei, M7 21 Mei 2027', 'Sama dengan Tugas 1'],
        ['Kebutuhan sumber daya', 'Lihat Dokumen 6', 'Leveling tidak mengubah panjang jalur kritis'],
    ]
    add_table(doc, ['Pemeriksaan', 'Hasil', 'Status / rujukan'], rows, widths=[4.4, 8.4, 4.0],
              font_size=8.4, header_size=8.4, align=['left', 'left', 'left'])
    caption(doc, 'Tabel 4.5 Pemeriksaan konsistensi jaringan')
    P(doc, 'Implikasi pengendalian: (1) manajemen harian difokuskan pada 23 aktivitas kritis, terutama A20 (check-in '
           'GPS/QR) dan A35 (pilot 10 hari) yang berisiko tinggi; (2) aktivitas non-kritis dengan float besar seperti '
           'A27 (TF 52), A23 (TF 16), M1 (TF 68), dan M3 (TF 41) dapat dimanfaatkan untuk perataan beban kerja tanpa '
           'menunda M7; (3) M2, M5, dan M7 harus menjadi gate review formal karena tidak memiliki float; dan (4) setiap '
           'perubahan durasi kritis wajib dievaluasi terhadap M7, termasuk opsi kompresi yang dianalisis pada Dokumen 8.', align='justify')
    P(doc, 'Dokumen ini menjadi dasar bagi Gantt chart dan schedule baseline (Dokumen 5), Resource Plan (Dokumen 6), '
           'estimasi biaya dan Cost Baseline (Dokumen 7), serta analisis kompresi dan pembaruan PMP (Dokumen 8).', align='justify')

    doc.save(f'{OUT}/Dokumen4_Network_Diagram_Jalur_Kritis_SipresMobile.docx')
    print('doc4 saved')


if __name__ == '__main__':
    build()
