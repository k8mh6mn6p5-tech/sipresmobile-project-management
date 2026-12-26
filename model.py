from datetime import date, timedelta
from collections import defaultdict

START=date(2027,2,1)
HOL={date(2027,3,8),date(2027,3,10),date(2027,3,11),date(2027,3,26),date(2027,5,6),date(2027,5,17),date(2027,5,20)}
def is_wd(d): return d.weekday()<5 and d not in HOL
WD=[]; d=START
while len(WD)<80:
    if is_wd(d): WD.append(d)
    d+=timedelta(days=1)
# map date->index
DIDX={d:i for i,d in enumerate(WD)}
def idx(dt): return DIDX[dt]
def dt(i): return WD[i]

# weeks W1..W16 by Monday
WEEKS=[]; monday=START
for w in range(1,17):
    days=[d for d in WD if monday<=d<monday+timedelta(days=7)]
    WEEKS.append((w,monday,days))
    monday+=timedelta(days=7)

# activities: id,wbs,name,owner,effort,duration,preds(list of (id,type,lag)),sched_es_override
# duration in workdays; preds for info
ACTS=[
 ('A01','1.1.1','Menyusun charter v2 dan memimpin kickoff','PM',24,5,[]),
 ('A02','1.1.2','Menyusun baseline perencanaan terpadu','PM',32,5,[('A01','FS',0)]),
 ('A03','1.1.3','Mengelola monitoring, kontrol, dan laporan mingguan','PM',32,71,[]),
 ('A04','1.1.4','Mengelola perubahan dan menutup proyek','PM',16,4,[]),
 ('A05','1.2.1','Mengelicitasi kebutuhan dan menyusun SRS','C',40,8,[('A01','FS',0)]),
 ('A06','1.2.2','Merancang UX/UI dan prototipe','UX',56,10,[('A05','SS',2)]),
 ('A07','1.2.3','Merancang arsitektur sistem dan model data','A',32,5,[('A05','SS',0)]),
 ('A08','1.2.4','Merumuskan aturan geofence dan presensi','B',24,4,[('A06','SS',5)]),
 ('A09','1.2.5','Menyusun DPIA dan memperoleh persetujuan privasi','PM',16,3,[('A08','FS',0),('A07','FS',0)]),
 ('A10','1.3.1','Menyiapkan infrastruktur dan pipeline CI/CD','A',24,4,[('A07','FS',0)]),
 ('A11','1.3.2','Mengimplementasikan autentikasi SSO dan device binding','B',36,6,[('A10','FS',0)]),
 ('A12','1.3.3','Membangun sesi presensi dan geofence engine','A',48,8,[('A10','FS',0),('A08','FS',0)]),
 ('A13','1.3.4','Membangun QR rotasi dan deteksi mock location','A',32,5,[('A12','FS',0)]),
 ('A14','1.3.5','Mengintegrasikan SIAKAD secara read-only','A',48,8,[('A12','FS',0)]),
 ('A15','1.3.6','Membangun API laporan, rekap, dan ekspor','C',36,6,[('A12','FS',0)]),
 ('A16','1.3.7','Menerapkan RBAC dan audit log','A',24,4,[('A14','FS',0)]),
 ('A17','1.4.1','Menyiapkan proyek aplikasi Android','B',24,4,[('A07','FS',0)]),
 ('A18','1.4.2','Mengimplementasikan login SSO, profil, dan device binding','B',32,5,[('A17','FS',0),('A11','FS',0)]),
 ('A19','1.4.3','Membangun jadwal, notifikasi, dan riwayat kehadiran','B',36,6,[('A18','FS',0)]),
 ('A20','1.4.4','Membangun alur check-in GPS dan pemindai QR','B',48,8,[('A19','FS',0),('A13','FS',0)]),
 ('A21','1.4.5','Membangun pengajuan izin dan unggah surat','B',24,4,[('A19','FS',0)]),
 ('A22','1.4.6','Melakukan hardening dan build release Android','B',32,5,[('A20','FS',0),('A21','FS',0)]),
 ('A23','1.5.1','Menyiapkan proyek dashboard web','C',24,4,[('A07','FS',0)]),
 ('A24','1.5.2','Membangun dashboard dosen','C',40,7,[('A23','FS',0),('A15','FS',0)]),
 ('A25','1.5.3','Membangun dashboard admin dan master data','C',40,7,[('A24','SS',3)]),
 ('A26','1.5.4','Membangun laporan dan monitoring real-time','A',32,5,[('A15','FS',0),('A25','FS',0)]),
 ('A27','1.6.1','Menyusun test plan dan 120 test case','C',24,4,[('A23','FS',0)]),
 ('A28','1.6.2','Menjalankan uji fungsional dan regresi','B',40,8,[('A22','FS',0)]),
 ('A29','1.6.3','Melaksanakan uji lapangan akurasi GPS','C',32,5,[('A22','FS',0)]),
 ('A30','1.6.4','Memfasilitasi UAT dosen dan Biro Akademik','PM',36,6,[('A28','SS',3),('A29','FS',0)]),
 ('A31','1.6.5','Melakukan uji keamanan dan verifikasi perbaikan','A',40,6,[('A22','FS',0)]),
 ('A32','1.7.1','Menyiapkan deployment production dan cut-over','A',24,4,[('A31','FS',0)]),
 ('A33','1.7.2','Menyusun materi dan menjalankan pelatihan dosen/admin','C',32,5,[('A30','SS',2)]),
 ('A34','1.7.3','Menjalankan sosialisasi mahasiswa dan pusat bantuan','C',24,4,[('A30','SS',4)]),
 ('A35','1.7.4','Mendampingi pilot dua fakultas','PM',48,10,[('A32','FS',0)]),
 ('A36','1.7.5','Menyerahkan dokumentasi dan menutup proyek','A',32,5,[('A35','SS',5)]),
]
# manual starts (ES) for now
ES={
'A01':0,'A02':5,'A03':0,'A04':67,'A05':5,'A06':7,'A07':5,'A08':12,'A09':16,
'A10':10,'A11':14,'A12':16,'A13':32,'A14':24,'A15':24,'A16':37,
'A17':14,'A18':20,'A19':25,'A20':37,'A21':31,'A22':46,
'A23':13,'A24':30,'A25':37,'A26':41,'A27':17,
'A28':51,'A29':51,'A30':54,'A31':51,'A32':57,
'A33':56,'A34':58,'A35':61,'A36':66,
}
# note A17 ES14 = Feb19? fix desired start Feb22 = 15
ES['A17']=15

byid={a[0]:a for a in ACTS}
# compute EF
for a in ACTS:
    aid,wbs,name,owner,effort,dur,preds=a
    es=ES[aid]; ef=es+dur
    if ef>73: print('OVER',aid,es,ef,dt(es),dt(ef-1))
# weekly loads
print('\nWEEKLY LOAD per resource (hours)')
res=['PM','A','B','C','UX']
load=defaultdict(lambda: defaultdict(float))
for aid,wbs,name,owner,effort,dur,preds in ACTS:
    es=ES[aid]; ef=es+dur
    # distribute effort over workday indices es..ef-1
    for i in range(es,ef):
        # week number
        w=next(w for w,mon,days in WEEKS if dt(i) in days)
        load[owner][w]+=effort/dur
for r in res:
    print(r, 'total', round(sum(load[r].values()),1), ' | '.join(f'W{w}:{load[r][w]:.1f}' for w in range(1,17)))
print('\nall peak >22:')
for r in res:
    for w in range(1,17):
        if load[r][w]>22.01: print(r,w,round(load[r][w],1))
print('\nactivity dates:')
for aid,wbs,name,owner,effort,dur,preds in ACTS:
    es=ES[aid]; ef=es+dur
    print(aid,wbs,owner,'dur',dur,'ES',es,dt(es).strftime('%d %b'),'EF',ef,dt(ef-1).strftime('%d %b'))
