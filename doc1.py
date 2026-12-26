import sys
sys.path.insert(0, '/Users/yonan/Downloads/Tugas2_SipresMobile')
import data as D
import helpers as H
from docx_common import *
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

OUT = '/Users/yonan/Downloads/Tugas2_SipresMobile'


def build():
    doc = new_document(
        'Daftar Aktivitas dan Atribut Aktivitas',
        'Dokumen 1 dari 8',
        'Activity List, Activity Attributes, Dependensi, dan Milestone — Proyek SipresMobile')

    H1(doc, '1. Tujuan dan Ruang Lingkup Dokumen')
    P(doc, 'Dokumen ini menurunkan 36 work package (WP) WBS Tugas 1 menjadi daftar aktivitas '
           'yang dapat dijadwalkan, melengkapi setiap aktivitas dengan atribut, predecessor, jenis '
           'dependensi, lag, sifat dependensi, penanggung jawab, perkiraan usaha, durasi paling mungkin, '
           'dan milestone terkait. Seluruh 36 WP dipetakan satu-ke-satu menjadi aktivitas A01–A36 sehingga '
           'tidak ada work package yang hilang atau ditambah; tujuh milestone Tugas 1 (M1–M7) tetap dipertahankan.', align='justify')
    P(doc, 'Penomoran aktivitas A01–A36 mengikuti urutan kode WBS, sedangkan milestone diberi kode M1–M7. '
           'Nama aktivitas ditulis dalam bentuk kata kerja dan tetap menunjuk kode WBS asal. Perubahan '
           'terhadap WBS Tugas 1 (penanggung jawab, durasi, dukungan lintas peran, dan penegasan level-of-effort) '
           'dirangkum pada Subbagian 1.7 dan dicatat lengkap pada Dokumen 8 (Log Perubahan).', align='justify')

    H1(doc, '1.2 Dasar Penyusunan dan Rekapitulasi WBS')
    P(doc, 'Tabel 1.1 merangkum 36 WP Tugas 1 per fase beserta usaha hasil verifikasi. Total usaha '
           'adalah 1.184 jam dan seluruh WP berada pada rentang 16–56 jam sehingga memenuhi aturan 8/80. '
           'Usaha tersebut menjadi acuan estimasi pada Dokumen 2 dan tidak berubah di Tugas 2.', align='justify')
    rows = []
    for ph in ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7']:
        acts = [a[0] for a in D.ACTS if a[1].startswith(ph)]
        rows.append([ph, D.PHASE[ph], str(len(acts)), H.fnum(D.PHASE_EFFORT[ph]), f'{acts[0]}–{acts[-1]}'])
    rows.append(['', '**Total**', '**36**', '**' + H.fnum(sum(D.PHASE_EFFORT.values())) + '**', 'A01–A36'])
    add_table(doc, ['Kode Fase', 'Nama Fase', 'Jumlah WP', 'Usaha (jam)', 'Rentang ID'], rows,
              widths=[1.6, 7.0, 1.8, 2.2, 3.2], font_size=9, header_size=9,
              align=['center', 'left', 'center', 'right', 'center'])
    caption(doc, 'Tabel 1.1 Rekapitulasi work package WBS Tugas 1 per fase')

    # landscape section for activity list
    new_section(doc, landscape=True)
    H1(doc, '1.3 Daftar Aktivitas dan Atribut Aktivitas')
    P(doc, 'Tabel 1.2 memuat seluruh atribut yang diminta. Kolom Predecessor ditulis per baris dengan format '
           '"ID — jenis+lag — sifat"; contoh "A05 — SS+2 — Discretionary" berarti aktivitas mulai dua hari '
           'setelah A05 dimulai. Tidak ada dependensi SF dalam baseline; seluruh hubungan memakai FS, SS, atau FF. '
           'Durasi M adalah durasi paling mungkin dalam hari kerja yang dipakai untuk jadwal baseline; nilai '
           'optimis (O) dan pesimis (P) dibahas pada Dokumen 3.', align='justify', size=9.5)
    headers = ['ID', 'Kode WBS', 'Nama Aktivitas (kata kerja)', 'Deskripsi Aktivitas',
               'Predecessor — jenis+lag — sifat', 'Milestone', 'PIC', 'Usaha (jam)', 'Durasi M (hari)']
    widths = [0.9, 1.1, 4.9, 6.3, 5.6, 1.5, 1.5, 1.3, 1.4]
    rows = []
    for a in D.ACTS:
        aid = a[0]
        rows.append([aid, a[1], a[2], D.DESC[aid], H.pred_multiline(aid), H.milestone_of(aid),
                     a[3], H.fnum(a[4]), H.fnum(a[5])])
    add_table(doc, headers, rows, widths=widths, font_size=7.2, header_size=7.2,
              align=['center', 'center', 'left', 'left', 'left', 'center', 'center', 'right', 'right'])
    caption(doc, 'Tabel 1.2 Daftar aktivitas dan atribut aktivitas SipresMobile (A01–A36)')

    note_box(doc, 'Catatan pembacaan: **Sifat dependensi** mengikuti definisi standar — **Mandatory** '
                 '(wajib secara logika/teknis), **Discretionary** (pilihan terbaik praktik yang dapat diubah '
                 'dengan risiko tertentu), dan **External** (bergantung pada pihak luar). Pada baseline ini '
                 'seluruh dependensi berstatus Mandatory atau Discretionary; tidak ada dependensi External '
                 'pada level aktivitas karena ketergantungan SIAKAD dan DPO dimodelkan sebagai aktivitas '
                 'internal (A14, A09) dengan asumsi ketersediaan pada W2.', fill='EAF1FB', border='5B7DB1')

    # milestone table landscape
    H1(doc, '1.4 Milestone Proyek')
    P(doc, 'Ketujuh milestone Tugas 1 dipertahankan pada tanggal target yang sama. Kolom "Hari kerja ke-" '
           'menunjukkan indeks EF pada kalender kerja (1 Februari 2027 = hari kerja ke-0). Seluruh milestone '
           'tercapai tepat tanggal berdasarkan forward pass dengan durasi M (lihat Dokumen 4).', align='justify', size=9.5)
    ms_rows = []
    ms_deliv = {'M1': 'D1', 'M2': 'D1, D2', 'M3': 'D3', 'M4': 'D4, D5', 'M5': 'D6', 'M6': 'D7', 'M7': 'D8'}
    ms_crit = {
        'M1': 'Charter v2 disetujui sponsor; rapat kickoff terlaksana; stakeholder register final.',
        'M2': 'SRS, prototipe UX/UI, arsitektur, aturan geofence, dan DPIA disetujui.',
        'M3': 'Backend API dan integrasi SIAKAD read-only siap di staging; uji kontrak awal lulus.',
        'M4': 'Fitur Android dan dashboard web lengkap; siap masuk pengujian sistematis.',
        'M5': 'UAT dosen/Biro Akademik sign-off; uji keamanan selesai; tidak ada temuan kritis/tinggi terbuka.',
        'M6': 'Deployment production selesai dan pilot dua fakultas resmi dimulai.',
        'M7': 'Dokumentasi dan berita acara serah terima ditandatangani; proyek ditutup.',
    }
    for m in D.MILS:
        mid, wbs, name, idx, dt = m
        ms_rows.append([mid, wbs, name, H.date_s(dt), H.fnum(idx), ms_deliv[mid], ms_crit[mid]])
    add_table(doc, ['ID', 'Kode WBS', 'Milestone', 'Tanggal Target', 'Hari Kerja ke-', 'Deliverable', 'Kriteria/Output Utama'],
              ms_rows, widths=[0.9, 1.3, 5.0, 2.5, 1.7, 1.8, 9.6], font_size=8, header_size=8,
              align=['center', 'center', 'left', 'center', 'center', 'center', 'left'])
    caption(doc, 'Tabel 1.3 Milestone proyek dan tanggal target Tugas 1')

    H1(doc, '1.5 Rekapitulasi Aktivitas dan Dependensi')
    dep_counts = {}
    for p, s, t, lag, nat in D.DEPS:
        dep_counts[t] = dep_counts.get(t, 0) + 1
    nat_counts = {}
    for p, s, t, lag, nat in D.DEPS:
        nat_counts[nat] = nat_counts.get(nat, 0) + 1
    lagged = sum(1 for p, s, t, lag, nat in D.DEPS if lag)
    rows = [
        ['FS (Finish-to-Start)', str(dep_counts.get('FS', 0)), 'Penerus mulai setelah pendahulu selesai ditambah lag.'],
        ['SS (Start-to-Start)', str(dep_counts.get('SS', 0)), 'Penerus mulai setelah pendahulu mulai ditambah lag.'],
        ['FF (Finish-to-Finish)', str(dep_counts.get('FF', 0)), 'Penerus selesai tidak lebih awal dari pendahulu selesai ditambah lag.'],
        ['SF (Start-to-Finish)', str(dep_counts.get('SF', 0)), 'Tidak digunakan pada baseline ini.'],
        ['**Total dependensi**', '**' + str(len(D.DEPS)) + '**', f'**{lagged}** dependensi memiliki lag > 0; sisanya lag 0.'],
        ['Mandatory / Discretionary / External', f"{nat_counts.get('Mandatory', 0)} / {nat_counts.get('Discretionary', 0)} / {nat_counts.get('External', 0)}",
         'Sifat melekat pada dependensi, bukan pada aktivitas; satu aktivitas dapat memiliki beberapa sifat.'],
    ]
    add_table(doc, ['Jenis / Sifat', 'Jumlah', 'Keterangan'], rows, widths=[5.2, 2.0, 17.6], font_size=8.5, header_size=8.5,
              align=['left', 'center', 'left'])
    caption(doc, 'Tabel 1.4 Rekapitulasi jenis dan sifat dependensi')

    H1(doc, '1.6 Aktivitas Level-of-Effort dan Dependensi Khusus')
    bullets(doc, [
        '**A03 (1.1.3) — Monitoring, kontrol, dan laporan mingguan.** Aktivitas ini bersifat level-of-effort (LOE): '
        'usaha 32 jam tersebar sepanjang 16 minggu (1 Februari–18 Mei 2027) atau 71 hari kerja, setara ±0,45 jam per hari '
        'kerja. Pada model jadwal, durasinya ditetapkan 71 hari (bukan 16 hari) agar mencakup seluruh periode pemantauan; '
        'PERT memperlakukannya sebagai durasi tetap (O = M = P = 71) karena bukan pekerjaan produk yang bervariasi.',
        '**A04 (1.1.4) — Perubahan dan penutupan proyek.** Aktivitas ini bergantung secara FF pada A35 (pilot) dan A36 '
        '(serah terima) sehingga penutupan tidak boleh selesai sebelum pilot dan serah terima selesai. Sebanyak 12 jam '
        'dari usaha 16 jam dialihkan sebagai dukungan Anggota C untuk penyusunan laporan penutupan (lihat Dokumen 8).',
        '**A35 (1.7.4) — Pilot dua fakultas.** Durasi M ditetapkan 10 hari kerja (3–18 Mei 2027) karena jendela 3–21 Mei 2027 '
        'hanya memiliki 12 hari kerja akibat libur nasional 6, 17, dan 20 Mei 2027; durasi Tugas 1 selama 15 hari tidak muat '
        'dalam kalender dan akan melewati M7. Usaha tetap 48 jam.',
        '**A20 (1.4.4) — Check-in GPS dan QR.** Durasi M ditetapkan 7 hari kerja (bukan 8 hari seperti Tugas 1) agar rangkaian '
        'Android mencapai M4 pada 9 April 2027; usaha tetap 48 jam (intensitas 6,86 jam per hari, masih di bawah kapasitas 7 jam '
        'per hari). Risiko durasi dicatat sebagai aktivitas berisiko tinggi pada Dokumen 3.',
    ], size=9.5)

    H1(doc, '1.7 Koreksi dan Penegasan terhadap WBS Tugas 1')
    P(doc, 'Koreksi berikut tidak mengubah lingkup, kode WBS, maupun jumlah work package. Rincian alasan dan '
           'dampaknya dicatat pada Dokumen 8 (Log Perubahan) dan diterapkan konsisten pada seluruh dokumen Tugas 2.', align='justify', size=9.5)
    rows = [
        ['1', 'Kapasitas kerja tim', 'Tugas 1: 22 jam/pekan; Tugas 2: 35 jam/pekan untuk PM/A/B/C dan 28 jam/pekan untuk UX.',
         'Durasi WBS 32–48 jam dalam 5–8 hari menuntut 6,0–6,86 jam/hari (30–34 jam/pekan); asumsi 22 jam/pekan tidak konsisten.'],
        ['2', 'PIC enam WP', '1.3.2 A→B; 1.3.6 A→C; 1.5.4 C→A; 1.6.3 B→C; 1.7.2 PM→C; 1.7.5 PM→A.',
         'Beban awal A 344 jam dan PM 268 jam overload; realokasi menyeimbangkan beban tanpa mengubah total 1.184 jam.'],
        ['3', 'Dukungan 1.1.4', 'Anggota C mendukung 12 jam penyusunan laporan penutupan; PM 4 jam, C 12 jam.',
         'Beban PM turun 12 jam dan C naik 12 jam; total usaha WP tetap 16 jam.'],
        ['4', 'Durasi 1.4.4 (A20)', '8 → 7 hari kerja; usaha 48 jam; O/M/P = 5/7/9.', 'Menjaga M4 9 April 2027; intensitas 6,86 jam/hari.'],
        ['5', 'Durasi 1.7.4 (A35)', '15 → 10 hari kerja; usaha 48 jam; O/M/P = 8/10/12.', 'Jendela pilot 3–21 Mei hanya 12 hari kerja; 15 hari melewati M7 21 Mei 2027.'],
        ['6', '1.1.3 (A03)', 'Dimodelkan 71 hari kerja sebagai LOE, O=M=P=71.', 'Usaha 32 jam tersebar 16 pekan; durasi 16 hari tidak mencakup periode pemantauan.'],
    ]
    add_table(doc, ['No', 'Item', 'Perubahan pada Tugas 2', 'Alasan ringkas'], rows,
              widths=[0.8, 3.2, 10.8, 10.0], font_size=8, header_size=8,
              align=['center', 'left', 'left', 'left'])
    caption(doc, 'Tabel 1.5 Ringkasan koreksi terhadap WBS dan rencana Tugas 1 (rinci di Dokumen 8)')

    doc.save(f'{OUT}/Dokumen1_Daftar_Aktivitas_SipresMobile.docx')
    print('doc1 saved')


if __name__ == '__main__':
    build()
