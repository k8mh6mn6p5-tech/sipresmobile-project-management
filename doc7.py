import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'

CAT_SHORT = {
    'Infrastruktur cloud dan penyimpanan 6 bulan': 'Cloud dan penyimpanan',
    'Lisensi dan tools': 'Lisensi dan tools',
    'Domain, SSL, akun Play Store, dan sertifikat': 'Domain, SSL, Play Store',
    'Uji keamanan pihak ketiga (ringan)': 'Uji keamanan pihak ketiga',
    'Pelatihan, dokumentasi, dan sosialisasi': 'Pelatihan, dokumentasi, sosialisasi',
}
CAT_CHARTER = {
    'Infrastruktur cloud dan penyimpanan 6 bulan': 'Cloud',
    'Lisensi dan tools': 'Lisensi/tools',
    'Domain, SSL, akun Play Store, dan sertifikat': 'Domain/SSL/Play Store',
    'Uji keamanan pihak ketiga (ringan)': 'Uji keamanan',
    'Pelatihan, dokumentasi, dan sosialisasi': 'Pelatihan/dokumentasi',
}
CAT_DESC = {
    'Infrastruktur cloud dan penyimpanan 6 bulan': 'Server aplikasi, basis data terkelola, object storage, CDN, backup, monitoring, bandwidth pilot 6 bulan.',
    'Lisensi dan tools': 'Tools desain/prototipe, IDE dan plugin, tools uji otomatis, lisensi font/aset, tools kolaborasi.',
    'Domain, SSL, akun Play Store, dan sertifikat': 'Domain kampus, sertifikat SSL wildcard, akun Google Play Console, sertifikat aplikasi.',
    'Uji keamanan pihak ketiga (ringan)': 'Uji penetrasi ringan dan reviu keamanan aplikasi oleh vendor (R4).',
    'Pelatihan, dokumentasi, dan sosialisasi': 'Materi pelatihan, panduan pengguna, sosialisasi mahasiswa, pusat bantuan awal.',
}


def build():
    doc = new_document('Estimasi Biaya dan Cost Baseline', 'Dokumen 7 dari 8',
                       'Estimasi Biaya Bottom-Up, Contingency Reserve, Kurva S, dan Rekonsiliasi Anggaran Charter — '
                       'Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Pendekatan')
    P(doc, 'Dokumen ini menyusun estimasi biaya proyek SipresMobile secara bottom-up dari 36 aktivitas A01–A36: '
           'biaya sumber daya manusia (SDM) dihitung dari jam usaha per peran dikalikan tarif per jam, biaya non-SDM '
           'dipetakan ke aktivitas yang membutuhkannya, lalu ditambahkan contingency reserve untuk membentuk Cost '
           'Baseline. Seluruh angka dinyatakan dalam Rupiah (Rp) dan mengacu pada usaha baseline 1.184 jam (Dokumen 2), '
           ' Resource Plan (Dokumen 6), serta schedule baseline 73 hari kerja (Dokumen 5).', align='justify')
    P(doc, 'Tiga prinsip yang dipakai: (1) tidak ada biaya tanpa aktivitas atau sumber daya yang tertelusur; '
           '(2) tarif dan volume non-SDM mengikuti kategori anggaran Charter Tugas 1; (3) contingency reserve dihitung '
           'dengan heuristik sementara 4% dari biaya langsung dan akan direvisi dengan analisis risiko kuantitatif '
           '(EMV/Monte Carlo) pada Tugas 3.', align='justify')

    H1(doc, '2. Estimasi Biaya Sumber Daya Manusia')
    P(doc, 'Biaya SDM adalah hasil kali jam per peran pada Tabel 6.3 dengan tarif honor per jam. Tarif bersifat '
           'flat per peran dan tidak dibedakan antara jam reguler dan lembur karena jadwal baseline telah diratakan '
           'di bawah kapasitas pekanan (Dokumen 6).', align='justify')
    rows = []
    for r in D.RES:
        hrs = D.ROLE_HOURS[r]
        cost = hrs * D.RATE[r]
        rows.append([H.short_role(r), D.RES_NAME[r], H.fnum(hrs), H.rp(D.RATE[r]), H.rp(cost),
                     f'{cost / D.SDM_TOTAL * 100:.2f}%'])
    rows.append(['**Total**', '', f'**{H.fnum(sum(D.ROLE_HOURS.values()))}**', '—', f'**{H.rp(D.SDM_TOTAL)}**', '**100,00%**'])
    add_table(doc, ['Peran', 'Nama peran', 'Jam', 'Tarif (Rp/jam)', 'Biaya SDM', 'Proporsi'], rows,
              widths=[1.8, 5.2, 1.6, 2.4, 3.1, 2.1], font_size=8.6, header_size=8.6,
              align=['center', 'left', 'right', 'right', 'right', 'right'])
    caption(doc, 'Tabel 7.1 Biaya SDM per peran (jam × tarif)')
    P(doc, f'Total biaya SDM = Rp{H.fnum(D.SDM_TOTAL)}. Kelompok biaya terbesar adalah Anggota A '
           f'(Rp{H.fnum(D.ROLE_HOURS["A"] * D.RATE["A"])}, {D.ROLE_HOURS["A"] * D.RATE["A"] / D.SDM_TOTAL * 100:.1f}%) '
           f'karena memikul backend dan integrasi; diikuti Anggota C (Rp{H.fnum(D.ROLE_HOURS["C"] * D.RATE["C"])}) dan '
           f'Anggota B (Rp{H.fnum(D.ROLE_HOURS["B"] * D.RATE["B"])}). Perbedaan tarif (Rp7.500–Rp11.500 per jam) '
           'adalah asumsi honor tim mahasiswa yang disepakati pada Tugas 1 dan tidak diubah pada Tugas 2 agar total '
           'honor tetap Rp12.000.000.', align='justify', size=9.5)

    # Landscape non-SDM and activity costs
    new_section(doc, landscape=True)
    H1(doc, '3. Estimasi Biaya Non-SDM')
    P(doc, 'Biaya non-SDM dipetakan ke lima kategori anggaran Charter dan dibebankan ke aktivitas yang secara langsung '
           'memerlukan sumber daya tersebut. Total non-SDM adalah Rp11.500.000 dan seluruhnya merupakan biaya langsung '
           'yang habis pakai atau berjangka enam bulan selama proyek, bukan belanja modal.', align='justify', size=9.5)
    headers = ['Kategori biaya', 'Pemetaan Charter', 'Aktivitas terkait', 'Rincian / dasar', 'Jumlah (Rp)', 'Proporsi']
    widths = [4.4, 2.6, 4.4, 10.3, 2.6, 1.5]
    rows = []
    for cat, alloc in D.NONSDM_CAT.items():
        val = sum(alloc.values())
        acts = ', '.join(alloc.keys())
        rows.append([CAT_SHORT[cat], CAT_CHARTER[cat], acts, CAT_DESC[cat], H.fnum(val), f'{val / D.NONSDM_TOTAL * 100:.1f}%'])
    rows.append(['**Total biaya non-SDM**', '', '', '', f'**{H.fnum(D.NONSDM_TOTAL)}**', '**100,0%**'])
    add_table(doc, headers, rows, widths=widths, font_size=7.6, header_size=7.6,
              align=['left', 'left', 'left', 'left', 'right', 'right'])
    caption(doc, 'Tabel 7.2 Biaya non-SDM per kategori dan aktivitas pemakai')
    P(doc, 'Rincian per aktivitas: cloud Rp4.800.000 tersebar mulai A10 (infrastruktur) sampai A35 (pilot); lisensi '
           'dan tools Rp2.500.000 terutama untuk desain/prototipe A06, arsitektur A07, dashboard A23, uji A28, '
           'pilot A35, dan dokumentasi A36; domain/SSL/Play Store Rp1.200.000 seluruhnya pada A32; uji keamanan '
           'pihak ketiga Rp2.000.000 pada A31; serta pelatihan/dokumentasi/sosialisasi Rp1.000.000 pada A04, A33, '
           'dan A34.', align='justify', size=9.0)

    H1(doc, '4. Biaya Bottom-Up per Aktivitas')
    P(doc, 'Tabel 7.3 menjumlahkan biaya SDM (jam per peran × tarif) dan biaya non-SDM untuk setiap aktivitas. '
           'Total seluruh baris sama dengan biaya langsung Rp23.500.000 dan tidak ada aktivitas tanpa biaya.', align='justify', size=9.5)
    headers = ['ID', 'WBS', 'Aktivitas', 'PIC', 'Biaya SDM (Rp)', 'Biaya non-SDM (Rp)', 'Total (Rp)', 'Proporsi']
    widths = [1.1, 1.2, 10.8, 1.4, 3.0, 3.0, 3.0, 1.8]
    rows = []
    for a in D.ACTS:
        aid = a[0]
        sdm = D.activity_sdm_cost(aid)
        non = D.NONSDM.get(aid, 0)
        tot = D.activity_cost(aid)
        rows.append([aid, a[1], a[2], a[3], H.fnum(sdm), H.fnum(non) if non else '–', H.fnum(tot),
                     f'{tot / D.DIRECT * 100:.2f}%'])
    rows.append(['', '', '**Total biaya langsung**', '', f'**{H.fnum(D.SDM_TOTAL)}**', f'**{H.fnum(D.NONSDM_TOTAL)}**',
                 f'**{H.fnum(D.DIRECT)}**', '**100,00%**'])
    add_table(doc, headers, rows, widths=widths, font_size=7.7, header_size=7.7,
              align=['center', 'center', 'left', 'center', 'right', 'right', 'right', 'right'])
    caption(doc, 'Tabel 7.3 Rincian biaya bottom-up per aktivitas A01–A36')
    P(doc, 'Aktivitas dengan biaya terbesar adalah A31 (uji keamanan dan perbaikan: SDM Rp460.000 + non-SDM '
           'Rp2.300.000 = Rp2.760.000), A32 (deployment dan cut-over: Rp348.000 + Rp2.100.000 = Rp2.448.000), dan '
           'A35 (pilot dua fakultas: Rp500.500 + Rp750.000 = Rp1.250.500). Aktivitas A03 (monitoring dan laporan) '
           'hanya membebani SDM PM Rp336.000 karena tidak memakai non-SDM.', align='justify', size=9.2)

    doc.add_page_break()
    H1(doc, '5. Biaya per Fase WBS')
    P(doc, 'Biaya per fase dihitung dari penjumlahan aktivitas pada fase tersebut dan menjadi dasar pengendalian '
           'biaya per paket kerja. Fase 1.7 (peluncuran dan adopsi) dan 1.6 (pengujian dan jaminan mutu) menyerap '
           'proporsi terbesar karena uji keamanan, cloud produksi, Play Store, dan pelatihan.', align='justify', size=9.5)
    rows = []
    for ph in ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7']:
        pc = D.PHASE_COST[ph]
        tot = pc['sdm'] + pc['nonsdm']
        rows.append([ph, D.PHASE[ph], H.fnum(pc['sdm']), H.fnum(pc['nonsdm']), H.fnum(tot), f'{tot / D.DIRECT * 100:.2f}%'])
    rows.append(['**Total**', '', f'**{H.fnum(D.SDM_TOTAL)}**', f'**{H.fnum(D.NONSDM_TOTAL)}**', f'**{H.fnum(D.DIRECT)}**', '**100,00%**'])
    add_table(doc, ['Kode', 'Fase', 'Biaya SDM (Rp)', 'Biaya non-SDM (Rp)', 'Total (Rp)', 'Proporsi'], rows,
              widths=[1.5, 8.0, 4.3, 4.6, 4.3, 3.0], font_size=8.4, header_size=8.4,
              align=['center', 'left', 'right', 'right', 'right', 'right'])
    caption(doc, 'Tabel 7.4 Biaya langsung per fase WBS')

    # Portrait baseline
    new_section(doc, landscape=False)
    H1(doc, '6. Contingency Reserve dan Cost Baseline')
    P(doc, 'Contingency reserve adalah cadangan untuk risiko yang diketahui (known-unknowns) dan melekat pada '
           'scope proyek. Pada Tugas 2 cadangan dihitung dengan heuristik 4% dari biaya langsung. Angka 4% dipilih '
           'karena sebagian besar risiko teknis utama sudah dimitigasi melalui kegiatan di anggaran langsung (uji '
           'keamanan pihak ketiga, uji lapangan GPS, prototipe UX, mock API SIAKAD) sehingga cadangan hanya untuk '
           'sisa risiko yang belum terkuantifikasi. Heuristik ini bersifat sementara dan akan diganti dengan '
           'cadangan berbasis analisis risiko kuantitatif pada Tugas 3.', align='justify')
    rows = [
        ['A. Biaya langsung (SDM + non-SDM)', H.rp(D.DIRECT), 'Tabel 7.1–7.4'],
        [f'B. Contingency reserve ({int(D.CONTINGENCY_RATE * 100)}% × A)', H.rp(D.CONTINGENCY), f'{D.CONTINGENCY_RATE:.2f} × {H.rp(D.DIRECT)}'],
        ['**C. Cost baseline (A + B)**', f'**{H.rp(D.BASELINE)}**', 'Jadwal baseline 16 pekan (W1–W16)'],
        ['D. Anggaran Charter Tugas 1', H.rp(D.BUDGET), 'Plafon disetujui sponsor'],
        ['E. Management reserve (D − C)', H.rp(D.MGMT_RESERVE), 'Selisih; kewenangan sponsor'],
        ['F. Total anggaran terotorisasi (C + E)', H.rp(D.BASELINE + D.MGMT_RESERVE), 'Sama dengan angka Charter'],
    ]
    add_table(doc, ['Komponen', 'Nilai', 'Dasar'], rows, widths=[7.2, 3.4, 6.4], font_size=9.0, header_size=9.0,
              align=['left', 'right', 'left'])
    caption(doc, 'Tabel 7.5 Perhitungan contingency reserve dan cost baseline')
    note_box(doc, f'**Cost baseline = {H.rp(D.BASELINE)}.** Terhadap anggaran Charter {H.rp(D.BUDGET)}, selisih '
                  f'{H.rp(D.MGMT_RESERVE)} tidak dihapuskan melainkan diakui sebagai management reserve yang dikuasai '
                  'sponsor. Baris kontingensi Rp1.000.000 pada Charter direkonsiliasi menjadi contingency reserve '
                  f'{H.rp(D.CONTINGENCY)} (4% biaya langsung) ditambah management reserve {H.rp(D.MGMT_RESERVE)}.',
             fill='FFF2CC', border='BF9000')
    P(doc, 'Aturan penggunaan cadangan: contingency reserve dapat dicairkan oleh PM dengan persetujuan sponsor '
           'untuk kejadian risiko yang terdaftar pada risk register (misalnya perbaikan temuan keamanan atau '
           'perluasan pilot); management reserve hanya digunakan untuk perubahan lingkup yang disetujui melalui '
           'change request dan tidak boleh dipakai untuk menutup pemborosan rutin. Setiap pencairan dicatat pada '
           'Log Perubahan dan laporan biaya mingguan.', align='justify', size=9.5)

    H1(doc, '7. Distribusi Biaya Mingguan dan Kurva S')
    P(doc, 'Biaya baseline dialokasikan mengikuti jadwal aktivitas pada Dokumen 5. Biaya SDM dihitung per hari kerja '
           'sesuai rentang ES–EF setiap aktivitas, biaya non-SDM dibebankan pada aktivitas pemakainya, dan '
           'contingency dialokasikan proporsional 4% terhadap biaya langsung mingguan. Tabel 7.6 menyajikan '
           'distribusi W1–W16; angka dibulatkan ke Rupiah terdekat sehingga pembulatan satuannya konsisten.', align='justify', size=9.5)
    headers = ['Pekan', 'Biaya langsung (Rp)', 'Contingency 4% (Rp)', 'Biaya baseline (Rp)', 'Kumulatif (Rp)',
               'Kumulatif (%)']
    rows = []
    cum = 0.0
    for w in range(1, 17):
        direct_w = round(D.WEEKLY_DIRECT[w])
        base_w = round(D.WEEKLY_BASE[w])
        cont_w = base_w - direct_w
        cum += base_w
        rows.append([f'W{w}', H.fnum(direct_w, 0), H.fnum(cont_w, 0), H.fnum(base_w, 0), H.fnum(cum, 0),
                     f'{cum / D.BASELINE * 100:.2f}%'])
    rows.append(['**Total**', f'**{H.fnum(D.DIRECT)}**', f'**{H.fnum(D.CONTINGENCY)}**', f'**{H.fnum(D.BASELINE)}**',
                 '—', '**100,00%**'])
    add_table(doc, headers, rows, widths=[1.3, 3.2, 3.0, 3.1, 3.2, 2.6], font_size=8.2, header_size=8.2,
              align=['center', 'right', 'right', 'right', 'right', 'right'])
    caption(doc, 'Tabel 7.6 Distribusi biaya baseline mingguan dan kumulatif (W1–W16)')
    add_image(doc, f'{OUT}/scurve.png', width_cm=16.8,
              cap='Gambar 7.1 Kurva S biaya baseline kumulatif terhadap plafon Charter')
    P(doc, 'Kurva S memperlihatkan dua lonjakan belanja utama: W12–W13 (pertengahan April 2027) yang bertepatan dengan '
           'uji keamanan A31, deployment production A32, dan pelatihan/sosialisasi A33–A34; serta W2–W5 pada awal '
           'proyek untuk desain, infrastruktur, dan backend. Lonjakan W12–W13 wajar karena biaya non-SDM uji keamanan '
           '(Rp2.000.000) dan domain/Play Store (Rp1.200.000) dibayar pada periode tersebut. Pada akhir W16, '
           'kumulatif mencapai Rp24.440.000 atau 100% cost baseline dan 99,76% anggaran Charter; sisa Rp60.000 tetap '
           'sebagai management reserve.', align='justify', size=9.5)

    H1(doc, '8. Rekonsiliasi dengan Anggaran Charter Tugas 1')
    P(doc, 'Anggaran Charter Tugas 1 berjumlah Rp24.500.000 yang terdiri atas honor SDM Rp12.000.000, biaya non-SDM '
           'Rp11.500.000, dan kontingensi Rp1.000.000. Estimasi bottom-up Tugas 2 menghasilkan biaya langsung yang '
           'sama persis Rp23.500.000; perbedaan hanya pada perlakuan kontingensi Rp1.000.000, yang dipecah menjadi '
           'contingency reserve Rp940.000 dan management reserve Rp60.000.', align='justify', size=9.5)
    rows = [
        ['Honor SDM (PM, A, B, C, UX)', H.rp(12000000), H.rp(D.SDM_TOTAL), 'Rp0', 'Tarif tetap; komposisi jam bergeser antarperan'],
        ['Cloud dan penyimpanan', H.rp(4800000), H.rp(D.CAT_TOTAL['Infrastruktur cloud dan penyimpanan 6 bulan']), 'Rp0', 'Sama; 6 bulan'],
        ['Lisensi dan tools', H.rp(2500000), H.rp(D.CAT_TOTAL['Lisensi dan tools']), 'Rp0', 'Sama'],
        ['Domain, SSL, Play Store, sertifikat', H.rp(1200000), H.rp(D.CAT_TOTAL['Domain, SSL, akun Play Store, dan sertifikat']), 'Rp0', 'Sama'],
        ['Uji keamanan pihak ketiga', H.rp(2000000), H.rp(D.CAT_TOTAL['Uji keamanan pihak ketiga (ringan)']), 'Rp0', 'Sama'],
        ['Pelatihan, dokumentasi, sosialisasi', H.rp(1000000), H.rp(D.CAT_TOTAL['Pelatihan, dokumentasi, dan sosialisasi']), 'Rp0', 'Sama'],
        ['**Subtotal biaya langsung**', f'**{H.rp(D.DIRECT)}**', f'**{H.rp(D.DIRECT)}**', '**Rp0**', ''],
        ['Kontingensi (Charter 1 baris)', H.rp(1000000), H.rp(D.CONTINGENCY), f'−{H.rp(D.MGMT_RESERVE)}',
         'Dipecah: contingency Rp940.000 + management reserve Rp60.000'],
        ['**Total**', f'**{H.rp(D.BUDGET)}**', f'**{H.rp(D.BASELINE)}**', f'**−{H.rp(D.MGMT_RESERVE)}**', 'Selisih = management reserve sponsor'],
    ]
    add_table(doc, ['Pos anggaran', 'Charter (Rp)', 'Tugas 2 (Rp)', 'Selisih', 'Penjelasan'], rows,
              widths=[4.3, 2.5, 2.5, 1.8, 5.9], font_size=7.9, header_size=7.9,
              align=['left', 'right', 'right', 'right', 'left'])
    caption(doc, 'Tabel 7.7 Rekonsiliasi anggaran Charter dengan Cost Baseline Tugas 2')

    doc.add_page_break()
    H1(doc, '9. Asumsi, Batasan, dan Pengendalian Biaya')
    bullets(doc, [
        '**Tarif honor** adalah asumsi tarif per jam tetap untuk tim mahasiswa (PM Rp10.500; A Rp11.500; B dan C '
        'Rp9.500; UX Rp7.500) dan tidak memuat komponen pajak atau tunjangan di luar skema yang ditetapkan kampus.',
        '**Biaya non-SDM** diestimasi dari harga pasar dan kuota layanan yang tersedia; cloud mencakup enam bulan '
        '(pengembangan, staging, dan pilot), bukan biaya berlangganan tahunan. Tidak ada pembelian perangkat keras '
        'karena perangkat pengujian memakai perangkat pribadi tim dan laboratorium kampus.',
        '**Cadangan kontingensi 4%** bersifat heuristik sementara; pada Tugas 3 cadangan akan dihitung ulang dari '
        'risk register dengan expected monetary value dan simulasi Monte Carlo, serta disesuaikan dengan realisasi '
        'biaya W1–W4.',
        '**Tidak ada eskalasi harga** dalam periode 16 pekan; perubahan kurs atau harga vendor di luar 10% memerlukan '
        'change request.',
        '**Pengendalian biaya** memakai Earned Value Management: rencana nilai (PV) diambil dari Tabel 7.6, nilai '
        'perolehan (EV) dari persentase penyelesaian aktivitas, biaya aktual (AC) dari pencatatan jam dan faktur; '
        'indikator CV = EV − AC dan CPI = EV / AC dilaporkan mingguan mulai W2.',
        '**Batas kewenangan**: PM dapat memindahkan anggaran antaraktivitas dalam satu fase hingga 10% tanpa '
        'mengubah total fase; pencairan contingency dan penggunaan management reserve memerlukan persetujuan sponsor.',
    ], size=9.3)

    doc.save(f'{OUT}/Dokumen7_Estimasi_Biaya_Cost_Baseline_SipresMobile.docx')
    print('doc7 saved')


if __name__ == '__main__':
    build()
