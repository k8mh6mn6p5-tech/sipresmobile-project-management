from datetime import date, timedelta
from collections import defaultdict
START=date(2027,2,1)
HOL={date(2027,3,8),date(2027,3,10),date(2027,3,11),date(2027,3,26),date(2027,5,6),date(2027,5,17),date(2027,5,20)}
def is_wd(d): return d.weekday()<5 and d not in HOL
WD=[]; d=START
while len(WD)<90:
    if is_wd(d): WD.append(d)
    d+=timedelta(days=1)
DIDX={d:i for i,d in enumerate(WD)}
def D(s): 
    y,m,dd=map(int,s.split('-')); return date(y,m,dd)
ACT=[
('A01','1.1.1','Menyusun charter v2 dan memimpin kickoff','PM',24,5,'2027-02-01'),
('A02','1.1.2','Menyusun baseline perencanaan terpadu','PM',32,5,'2027-02-08'),
('A03','1.1.3','Mengelola monitoring, kontrol, dan laporan mingguan','PM',32,71,'2027-02-01'),
('A04','1.1.4','Mengelola perubahan dan menutup proyek','PM',16,4,'2027-05-12'),
('A05','1.2.1','Mengelicitasi kebutuhan dan menyusun SRS','C',40,8,'2027-02-08'),
('A06','1.2.2','Merancang UX/UI dan prototipe','UX',56,10,'2027-02-10'),
('A07','1.2.3','Merancang arsitektur sistem dan model data','A',32,5,'2027-02-08'),
('A08','1.2.4','Merumuskan aturan geofence dan presensi','B',24,4,'2027-02-15'),
('A09','1.2.5','Menyusun DPIA dan memperoleh persetujuan privasi','PM',16,3,'2027-02-19'),
('A10','1.3.1','Menyiapkan infrastruktur dan pipeline CI/CD','A',24,4,'2027-02-15'),
('A11','1.3.2','Mengimplementasikan autentikasi SSO dan device binding','B',36,6,'2027-02-19'),
('A12','1.3.3','Membangun sesi presensi dan geofence engine','A',48,8,'2027-02-19'),
('A13','1.3.4','Membangun QR rotasi dan deteksi mock location','A',32,5,'2027-03-18'),
('A14','1.3.5','Mengintegrasikan SIAKAD secara read-only','A',48,8,'2027-03-03'),
('A15','1.3.6','Membangun API laporan, rekap, dan ekspor','C',36,6,'2027-03-03'),
('A16','1.3.7','Menerapkan RBAC dan audit log','A',24,4,'2027-03-25'),
('A17','1.4.1','Menyiapkan proyek aplikasi Android','B',24,4,'2027-03-01'),
('A18','1.4.2','Mengimplementasikan login SSO, profil, dan device binding','B',32,5,'2027-03-05'),
('A19','1.4.3','Membangun jadwal, notifikasi, dan riwayat kehadiran','B',36,6,'2027-03-23'),
('A20','1.4.4','Membangun alur check-in GPS dan pemindai QR','B',48,7,'2027-04-01'),
('A21','1.4.5','Membangun pengajuan izin dan unggah surat','B',24,4,'2027-03-17'),
('A22','1.4.6','Melakukan hardening dan build release Android','B',32,5,'2027-04-12'),
('A23','1.5.1','Menyiapkan proyek dashboard web','C',24,4,'2027-02-18'),
('A24','1.5.2','Membangun dashboard dosen','C',40,7,'2027-03-16'),
('A25','1.5.3','Membangun dashboard admin dan master data','C',40,7,'2027-03-25'),
('A26','1.5.4','Membangun laporan dan monitoring real-time','A',32,5,'2027-04-05'),
('A27','1.6.1','Menyusun test plan dan 120 test case','C',24,4,'2027-02-24'),
('A28','1.6.2','Menjalankan uji fungsional dan regresi','B',40,8,'2027-04-19'),
('A29','1.6.3','Melaksanakan uji lapangan akurasi GPS','C',32,5,'2027-04-19'),
('A30','1.6.4','Memfasilitasi UAT dosen dan Biro Akademik','PM',36,6,'2027-04-22'),
('A31','1.6.5','Melakukan uji keamanan dan verifikasi perbaikan','A',40,6,'2027-04-19'),
('A32','1.7.1','Menyiapkan deployment production dan cut-over','A',24,4,'2027-04-27'),
('A33','1.7.2','Menyusun materi dan menjalankan pelatihan dosen/admin','C',32,5,'2027-04-26'),
('A34','1.7.3','Menjalankan sosialisasi mahasiswa dan pusat bantuan','C',24,4,'2027-05-03'),
('A35','1.7.4','Mendampingi pilot dua fakultas','PM',48,10,'2027-05-03'),
('A36','1.7.5','Menyerahkan dokumentasi dan menutup proyek','A',32,5,'2027-05-11'),
]
MIL=[('M1','1.1.1','Charter v2 disetujui dan kickoff','2027-02-05'),
('M2','1.2.5','Baseline lingkup, desain, dan DPIA disetujui','2027-02-26'),
('M3','1.3.5','Backend dan integrasi SIAKAD siap di staging','2027-03-19'),
('M4','1.5.4','Fitur Android dan web lengkap (feature complete)','2027-04-09'),
('M5','1.6.5','UAT sign-off dan uji keamanan lolos','2027-04-30'),
('M6','1.7.1','Go-live pilot dua fakultas','2027-05-03'),
('M7','1.7.5','Serah terima dan penutupan proyek','2027-05-21')]
# weeks
WEEKS=[]; mon=START
for w in range(1,17):
 days=[x for x in WD if mon<=x<mon+timedelta(days=7)]
 WEEKS.append((w,days)); mon+=timedelta(days=7)
def wk(d):
 for w,days in WEEKS:
  if d in days: return w
load=defaultdict(lambda: defaultdict(float))
print('ID  WBS  Owner Dur Start      Finish     ES  EF  Workdays')
for aid,wbs,name,owner,eff,dur,s in ACT:
 es=DIDX[D(s)]; ef=es+dur
 load[owner][wk(D(s))]+=0 # init
 for i in range(es,ef):
  di=WD[i]; load[owner][wk(di)]+=eff/dur
 print(f'{aid} {wbs} {owner:2} {dur:2} {D(s).strftime("%d %b")} {WD[ef-1].strftime("%d %b")} {es:2} {ef:2} {[WD[i].strftime("%d %b") for i in range(es,ef)]}')
print('\nLOAD')
for r in ['PM','A','B','C','UX']:
 print(r, 'total', round(sum(load[r].values()),1), 'max', round(max(load[r].values()),1), 'avg', round(sum(load[r].values())/16,2))
 print(' '.join(f'W{w}:{load[r][w]:.1f}' for w in range(1,17)))
print('\nMILESTONES')
for mid,wbs,name,s in MIL:
 print(mid,wbs,name,D(s).strftime('%d %b %Y'),'idx',DIDX[D(s)],'workday#',DIDX[D(s)]+1)
