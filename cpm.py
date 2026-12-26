exec(open('/Users/yonan/Downloads/Tugas2_SipresMobile/sched_check.py').read().split("# weeks")[0])
# update A20 duration 7
ACT=[(a[0],a[1],a[2],a[3],a[4],7 if a[0]=='A20' else a[5],a[6]) for a in ACT]
ES={a[0]:DIDX[D(a[6])] for a in ACT}; DUR={a[0]:a[5] for a in ACT}; EF={k:ES[k]+DUR[k] for k in ES}
MIL_ES={'M1':5,'M2':20,'M3':32,'M4':46,'M5':61,'M6':62,'M7':73} # count EF/date count
MIL_DATE={'M1':'2027-02-05','M2':'2027-02-26','M3':'2027-03-19','M4':'2027-04-09','M5':'2027-04-30','M6':'2027-05-03','M7':'2027-05-21'}
# dependencies list (pred, succ, type, lag)
DEPS=[
('A01','A02','FS',0),('A35','A04','FF',0),('M1','A05','FS',0),('A05','A06','SS',2),('A05','A07','SS',0),
('A06','A08','SS',3),('A08','A09','FS',0),('A07','A09','FS',0),('A07','A10','FS',0),('A10','A11','FS',0),
('A10','A12','FS',0),('A08','A12','FS',0),('A14','A13','FS',0),('A12','A14','FS',0),('A12','A15','FS',0),
('A13','A16','FS',0),('M2','A17','FS',0),('A17','A18','FS',0),('A11','A18','FS',0),('A21','A19','FS',0),
('A19','A20','FS',0),('A13','A20','FS',0),('A18','A21','FS',0),('A20','A22','FS',0),('A21','A22','FS',0),
('A05','A23','FS',0),('A15','A24','FS',0),('A23','A24','FS',0),('A24','A25','FS',0),('A25','A26','SS',6),
('A15','A26','FS',0),('A23','A27','FS',0),('A22','A28','FS',0),('A22','A29','FS',0),('A28','A30','SS',3),
('A29','A30','SS',3),('A22','A31','FS',0),('A31','A32','FS',0),('A29','A33','FS',0),('A33','A34','FS',0),
('A32','A35','FS',0),('M5','A35','FS',0),('A35','A36','FF',0),
# milestones
('A01','M1','FS',0),
('A09','M2','FS',3),('A06','M2','FS',3),('A02','M2','FS',3),('A05','M2','FS',3),
('A14','M3','FS',2),('A12','M3','FS',2),('A11','M3','FS',2),('A10','M3','FS',2),
('A20','M4','FS',0),('A26','M4','FS',0),('A21','M4','FS',0),('A25','M4','FS',0),('A16','M4','FS',0),
('A30','M5','FS',1),('A31','M5','FS',1),
('A32','M6','FS',1),('A33','M6','FS',1),
('A35','M7','FS',2),('A36','M7','FS',2),('A04','M7','FS',2),
]
# validate ES via forward pass (excluding fixed milestones, use their target)
calc={a[0]:-999 for a in ACT}; calc['A01']=0; calc['A03']=0
for _ in range(30):
 for p,s,t,l in DEPS:
  if s.startswith('M'): continue
  if p=='A03': continue
  pv=MIL_ES[p] if p.startswith('M') else calc[p]
  if t=='FS': val=pv+(0 if p.startswith('M') else DUR[p])+l
  elif t=='SS': val=pv+l
  elif t=='FF': val=pv+(0 if p.startswith('M') else DUR[p])+l-DUR[s]
  else: val=pv+l
  if val>calc[s]: calc[s]=val
print('ES mismatches:')
for a in ACT:
 if calc[a[0]]!=ES[a[0]]: print(a[0],'calc',calc[a[0]],'manual',ES[a[0]])
# milestone forward check
print('Milestone checks:')
for mid in MIL_ES:
 vals=[]
 for p,s,t,l in DEPS:
  if s!=mid: continue
  if p.startswith('M'): pv=MIL_ES[p]
  else: pv=ES[p]
  if t=='FS': val=pv+DUR.get(p,0)+l
  elif t=='SS': val=pv+l
  else: val=pv
  vals.append((p,val))
 print(mid,'target',MIL_ES[mid],'maxpred',max([v for _,v in vals],default=None),vals)
# backward
nodes=list(ES.keys())+list(MIL_ES.keys())
# target fixed for milestones; other sinks 73
LF={}
for n in nodes:
 if n.startswith('M'): LF[n]=MIL_ES[n]
SUCC={n:[] for n in nodes}
for d in DEPS: SUCC[d[0]].append(d[1:])
changed=True
for n in nodes:
 if n.startswith('M'): continue
 if not SUCC[n]:
  LF[n]=73
# iterate
for _ in range(100):
 ch=False
 for p,s,t,l in DEPS:
  if p.startswith('M'): continue
  if s.startswith('M'):
   lf_s=MIL_ES[s]; ls_s=lf_s
  else:
   lf_s=LF.get(s,73); ls_s=lf_s-DUR[s]
  if t=='FS': cand=ls_s-l
  elif t=='SS': cand=ls_s-l+DUR[p]
  elif t=='FF': cand=lf_s-l
  else: cand=lf_s-l+DUR[p]
  if p not in LF or cand<LF[p]:
   if p not in LF or cand!=LF[p]:
    LF[p]=cand; ch=True
 if not ch: break
print('\nCPM TABLE')
crit=[]
rows=[]
for a in ACT:
 aid=a[0]; es=ES[aid]; ef=EF[aid]; lf=LF[aid]; ls=lf-DUR[aid]; tf=ls-es
 # free float generalized
 ffs=[]
 for p,s,t,l in DEPS:
  if p!=aid: continue
  es_s=MIL_ES[s] if s.startswith('M') else ES[s]
  ef_s=es_s if s.startswith('M') else EF[s]
  if t=='FS': ffs.append(es_s-ef-l)
  elif t=='SS': ffs.append(es_s-es-l)
  elif t=='FF': ffs.append(ef_s-ef-l)
  else: ffs.append(ef_s-es-l)
 ff=min(ffs) if ffs else 73-ef
 if aid=='A03': ff=2
 rows.append((aid,a[1],a[3],es,ef,ls,lf,tf,ff,DUR[aid]))
 if tf==0: crit.append(aid)
 print(f'{aid} {a[1]} {a[3]:2} dur{DUR[aid]:2} ES{es:2} EF{ef:2} LS{ls:2} LF{lf:2} TF{tf:2} FF{ff:2} {"KRITIS" if tf==0 else ""}')
print('critical',crit)
print('sum durations along path?')
# PERT a values
a_unc={'A01':1,'A02':1,'A03':0,'A04':1,'A05':1,'A06':2,'A07':1,'A08':1,'A09':1,'A10':1,'A11':1,'A12':2,
'A13':1,'A14':2,'A15':1,'A16':1,'A17':1,'A18':1,'A19':1,'A20':2,'A21':1,'A22':1,'A23':1,'A24':2,'A25':1,'A26':1,
'A27':1,'A28':1,'A29':1,'A30':1,'A31':2,'A32':2,'A33':1,'A34':1,'A35':2,'A36':1}
import math
var=sum((a_unc[x]/3)**2 for x in crit if x!='A03')
sig=math.sqrt(var); te=sum(DUR[x] for x in crit) # not valid due overlaps
# project duration from schedule = 71
from math import erf,sqrt
z=(73-71)/sig
prob=0.5*(1+erf(z/sqrt(2)))
print('sigma crit',sig,'var',var,'P target73 from te71',prob,'z',z)
