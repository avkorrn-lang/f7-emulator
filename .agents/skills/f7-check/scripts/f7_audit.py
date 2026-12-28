import json, re, math, collections, pathlib, argparse, sys
import openpyxl as xl, xlrd
from openpyxl.utils import get_column_letter as L
from decimal import Decimal
parser=argparse.ArgumentParser(description="F7 independent acceptance adapter; known 2026 layout")
parser.add_argument("--manifest",type=pathlib.Path,required=True)
parser.add_argument("--recalc-dir",type=pathlib.Path,required=True)
parser.add_argument("--template",type=pathlib.Path,required=True)
parser.add_argument("--profile",type=pathlib.Path,required=True)
parser.add_argument("--out",type=pathlib.Path,required=True)
args=parser.parse_args()
root=args.out.resolve()
root.mkdir(parents=True,exist_ok=True)
manifest=json.loads(args.manifest.read_text(encoding="utf-8"))
for item in manifest:
 item["path"]=str((args.manifest.parent/item["path"]).resolve())
protected={args.manifest.resolve(),args.profile.resolve(),args.template.resolve()}|{pathlib.Path(q["path"]).resolve() for q in manifest}
if (root/"results.json").resolve() in protected:raise ValueError("output collides with source or manifest")
def norm(s):return re.sub(r'\s+','',str(s or '')).upper().replace('С','C').replace('–','-')
def rownumber(x):
 try:return int(x) if float(x)==int(float(x)) else None
 except:return None
def val(x):
 if isinstance(x,bool) or not isinstance(x,(int,float)) or x<0 or not math.isfinite(x): raise ValueError(f'Bad source {x!r}')
 return x
def get_rows(p):
 if p.endswith('.xls'):
  w=xlrd.open_workbook(p);return {s.name:[tuple(s.row_values(i)) for i in range(s.nrows)] for s in w.sheets()}
 w=xl.load_workbook(p,data_only=True,read_only=True)
 result={s.title:list(s.values) for s in w};w.close();return result
def identity(q,rs):
 name=q['title']
 if q['tag']=='new':
  params=dict((r[0],r[1]) for r in rs['Параметры'] if len(r)>1 and r[0])
  h=params.get('Срез')
  if not h:
   h=params.get('Район')
 else:
  h=rs['2100'][3][0]
  h=str(h or '').removeprefix('районы: ').strip()
  if 'область' in name.lower():return 'ОБЛАСТЬ'
 h=str(h or '').strip()
 if 'КУЗНЕЦКИЙ' in h.upper() and 'КУЗНЕЦК' in h.upper():return 'КУЗНЕЦКИЙ'
 if h.lower()=='все' and q['tag']=='new': return 'ОБЛАСТЬ'
 if h.count('Поликлиника №')>=13:
  return 'ПЕНЗА' if 'детская' in h.lower() else 'ГОРПОЛ'
 if 'детская' in h.lower():return 'ДЕТСКАЯ'
 if 'мсч' in h.lower():return 'МСЧ'
 m=re.fullmatch(r'Поликлиника\s*№\s*(\d+)',h,re.I)
 if m:return 'ПОЛ'+m[1]
 return h.upper()
def search(rs,s,n,code=None):
 i=2 if s=='2000' else 1
 found=[(idx+1,r) for idx,r in enumerate(rs[s]) if len(r)>i and rownumber(r[i])==n and (s=='2000' or isinstance(r[0],str)) and (s!='2000' or str(r[1]).strip() in ('М','Ж')) and (code is None or norm(r[2]) in code)]
 assert len(found)==1,(s,n,code,len(found))
 return found[0]
groups=[['TOTAL'],['C01-C09'],['C10','C11-C13'],['C15'],['C16'],['C18'],['C19','C20-C21'],['C22'],['C25'],['C32'],['C33,C34'],['C50'],['C53'],['C61']]
visual=['C00','C01-C09','C10','C20-C21','C43','C44','C50','C53','C69','C73','C51,C52,C60,C62,C63.2']
def code_rows(rs,s):
 out={}
 for i,r in enumerate(rs[s]):
  if len(r)<4 or not isinstance(r[0],str) or not isinstance(r[2],str):continue
  n=rownumber(r[1])
  if n is None:continue
  code=norm(r[2]).replace('C20,C21','C20-C21')
  if n==1: code='TOTAL'
  elif code in ('C00-C96','C00-96'):continue
  if code in out:raise ValueError(('duplicate',s,code))
  out[code]=(i+1,r)
 return out
fresh={};old={};source_paths={};source_rows={}
for q in manifest:
 if q['tag']=='report':continue
 rs=get_rows(q['path']);k=identity(q,rs);tag=q['tag']; dest=fresh if tag=='new' else old
 assert k not in dest,(tag,k)
 a=code_rows(rs,'2100');b=code_rows(rs,'2200')
 def get(group,s,col):
  return sum(val(s[c][1][col-1]) for c in group)
 def column(c):return get(['TOTAL'],b,c)
 def cd(c):return get(['TOTAL'],a,c)
 z=sum(val(search(rs,'2000',n)[1][4]) for n in (1,2))
 pos=[(i,r) for i,r in enumerate(rs['2120']) if tuple(str(v).removesuffix('.0') for v in r[:6])==tuple(map(str,range(1,7)))]
 assert len(pos)==1,(q['title'],pos)
 p=val(rs['2120'][pos[0][0]+1][0])
 dest[k]={'z':z,'det':column(4),'prof':column(5),'stage1':column(7),'stage2':column(8),'stage3':column(9),'stage4':column(10),'dn':cd(5),'death':cd(7),'onreg':cd(8),'five':cd(9),'non_dn':p,'visual':get(visual,b,4),'visual1':get(visual,b,7),'ol_n':[get(g,a,5) for g in groups],'ol_d':[get(g,a,7) for g in groups],'on_n':[get(g,b,4) for g in groups],'on_d':[get(g,b,10) for g in groups]}
 source_paths[tag,k]=q['title'];source_rows[tag,k]=rs
assert fresh.keys()==old.keys() and len(fresh)==45,(fresh.keys()^old.keys(),len(fresh),len(old))
print('source sets',len(fresh),len(old))
district=sorted(k for k in fresh if k.endswith('СКИЙ') or k=='КУЗНЕЦКИЙ')
assert len(district)==27,district
# Verify independent aggregate sources on every used raw number, and all comparable numeric data rows.
aggregate=[]
def sum_sources(tag,keys,agg):
 src=fresh if tag=='new' else old
 for field,v in src[agg].items():
  vv=[src[k][field] for k in keys]
  exp=[sum(a) for a in zip(*vv)] if isinstance(v,list) else sum(vv)
  if v!=exp:aggregate.append((tag,agg,field,exp,v))
for t in ['old','new']:
 sum_sources(t,[k for k in fresh if re.fullmatch(r'ПОЛ\d+',k)],'ГОРПОЛ')
 sum_sources(t,['ГОРПОЛ','ДЕТСКАЯ'],'ПЕНЗА')
 sum_sources(t,district+['МСЧ','ПЕНЗА'],'ОБЛАСТЬ')
print('aggregate used differences',aggregate)
def label(s):
 s=str(s).strip()
 if s in ('Пенз. область','Пензенская область','ОБЛАСТЬ'):return 'ОБЛАСТЬ'
 if s in ('МСЧ №59','г. Заречный'):return 'МСЧ'
 if s in ('Городская пол.','Городская пол-ка','ГБУЗ "Городская поликлиника"'):return 'ГОРПОЛ'
 if s in ('Гор. дет. пол.','Детская пол-ка'):return 'ДЕТСКАЯ'
 if s.startswith('г. Пенза'):return 'ПЕНЗА'
 if s=='М-Сердобинский': return 'МАЛОСЕРДОБИНСКИЙ'
 if s=='Н-Ломовский':return 'НИЖНЕЛОМОВСКИЙ'
 m=re.match(r'Поликлиника[. ]№(\d+)',s)
 if m:return 'ПОЛ'+m[1]
 return s.upper()
zabkeys=['ГОРПОЛ','ДЕТСКАЯ']+district+['МСЧ']
assert len(zabkeys)==30
# Explicit institution names in same order as the output template, not a program invocation.
zabnames=['Городская пол-ка','Детская пол-ка','Башмаковская РБ','Бековская УБ','Белинская РБ','Бессоновская РБ','Вадинская УБ','Городищенская РБ','Земетчинская РБ','Иссинская УБ','Каменская МРБ','Камешкирская УБ','Колышлейская РБ','Кузнецкая МРБ','Лопатинская УБ','Лунинская РБ','М-Сердобинская УБ','Мокшанская РБ','Наровчатская УБ','Неверкинская УБ','Н-Ломовская МРБ','Никольская РБ','Пачелмская УБ','Пензенская РБ','Сердобская МРБ','Сосновоборская УБ','Спасская УБ','Тамалинская УБ','Шемышейская УБ','МСЧ №59']
# Alphabetical sorted district order has Мало... before Мокшан..., etc; verify exact.
assert [label(x).replace(' ', '') for x in ['Городская пол-ка','Детская пол-ка']]==zabkeys[:2]
template=xl.load_workbook(args.template,data_only=True)
tp=template['Лист1'];pm=template['Планмесоб']
# plans keyed by row names via explicit mapping checked against provided template.
cfg=json.loads(args.profile.read_text(encoding='utf-8'))
planmap=cfg['отчёты']['заболеваемость']['план']['соответствие_МО']
plans={str(r[0]).strip():r[13] for r in pm.values if r[0] and len(r)>13}
counts=collections.defaultdict(collections.Counter); diffs=[]; unchecked=[]; suspicious=[]
def pct(n,d):return 100*n/d if d else 0
def chk(s,c,r,exp,why='',rounded=False):
 cell=s.cell(r,c);v=cell.value
 report=active[0];counts[report]['checked']+=1
 if isinstance(v,(int,float)) and math.isclose(v,exp,rel_tol=1e-10,abs_tol=(0.05000001 if rounded else 1e-8)):
  counts[report]['match']+=1
 else:
  counts[report]['different']+=1;diffs.append([report,s.title,cell.coordinate,s.cell(r,1).value,v,exp,why])
def skip(s,c,r,why):
 counts[active[0]]['unverified']+=1;unchecked.append([active[0],s.title,s.cell(r,c).coordinate,s.cell(r,1).value,s.cell(r,c).value,why])
def flag(s,r,c,n,d,meaning):
 if (d==0 and n!=0) or (d!=0 and n>d):
  suspicious.append([active[0],s.title,s.cell(r,c).coordinate,s.cell(r,1).value,meaning,n,d,pct(n,d)])
def check_row(s,r,values,why=''):
 for c,v in values.items():chk(s,c,r,v,why)
def vec(k):
 if k=='ПОЛ10':return ({f:([0]*len(v) if isinstance(v,list) else 0) for f,v in fresh['ГОРПОЛ'].items()},{f:([0]*len(v) if isinstance(v,list) else 0) for f,v in old['ГОРПОЛ'].items()})
 return fresh[k],old[k]
for q in manifest:
 if q['tag']!='report':continue
 name=q['title'];active=[name];p=args.recalc_dir/name
 w=xl.load_workbook(p,data_only=True);orig=xl.load_workbook(q['path'],data_only=False)
 s=w.active
 if name.startswith(('ОЛ ','Онкозапущенность')):
  ol=name.startswith('ОЛ ')
  # Two sheets: the visible table with formulas and mirrored data sheet.
  for s in w:
   dat=s.title=='Данные'
   for r in range(2 if dat else 4,s.max_row+1):
    k=label(s.cell(r,1).value);f,a=vec(k)
    nums=a['ol_n'] if ol else f['on_n'];den=f['ol_d'] if ol else f['on_d']
    for i,(n,d) in enumerate(zip(nums,den)):
     cols=(2+i,16+i,30+i) if dat else (2+3*i,3+3*i,4+3*i)
     chk(s,cols[0],r,n,'2100 E прошлого года' if ol else '2200 D');chk(s,cols[1],r,d,'2100 G текущего года' if ol else '2200 J')
     chk(s,cols[2],r,pct(d,n) if not dat else round(pct(d,n),1),'доля')
     if not dat:flag(s,r,cols[2],d,n,'ОЛ' if ol else 'IV стадия')
 elif name.startswith('ЗНО'):
  for r in range(3,s.max_row+1):
   k=label(s.cell(r,1).value);chk(s,2,r,fresh[k]['z'],'2000 E М+Ж')
 elif name.startswith('Показатели с учетом'):
  for r in range(3,s.max_row+1):
   k=label(s.cell(r,1).value);f=fresh[k];n=f['dn'];d=n+f['non_dn'];check_row(s,r,{2:f['det'],3:f['prof'],4:pct(f['prof'],f['det']),5:n,6:d,7:pct(n,d)})
   flag(s,r,4,f['prof'],f['det'],'активное выявление')
 elif name.startswith('Визуальная'):
  for r in range(2,s.max_row+1):
   k=label(s.cell(r,1).value);f=fresh[k];check_row(s,r,{2:f['det'],3:f['visual'],4:pct(f['visual'],f['det']),5:f['visual1'],6:pct(f['visual1'],f['visual'])})
   flag(s,r,4,f['visual'],f['det'],'визуальные');flag(s,r,6,f['visual1'],f['visual'],'I ст визуальные')
 elif name.startswith(('Показатели область','Показатели поликлиники')):
  city=name.startswith('Показатели поликлиники')
  for r in range(2,s.max_row+1):
   k=label(s.cell(r,1).value);f,a=vec(k)
   if k=='ГОРПОЛ' and city:
    keys=[i for i in fresh if re.fullmatch(r'ПОЛ\d+',i)]
    f={field:sum(fresh[i][field] for i in keys) for field,v in f.items() if not isinstance(v,list)}
    a={field:sum(old[i][field] for i in keys) for field,v in a.items() if not isinstance(v,list)}
   if k=='ПЕНЗА':
    f={field:fresh['ГОРПОЛ'][field]+fresh['ДЕТСКАЯ'][field] for field,v in f.items() if not isinstance(v,list)}
    a={field:old['ГОРПОЛ'][field]+old['ДЕТСКАЯ'][field] for field,v in a.items() if not isinstance(v,list)}
   values={2:f['prof'],3:pct(f['prof'],f['det']),4:f['death'],5:a['dn'],6:pct(f['death'],a['dn']),7:f['onreg'],8:f['five'],9:pct(f['five'],f['onreg']),10:f['det'],11:f['stage1'],12:f['stage2'],13:pct(f['stage1']+f['stage2'],f['det']),14:f['stage3'],15:f['stage4'],16:pct(f['stage4'],f['det'])}
   if city:values[17]=f['non_dn']
   check_row(s,r,values)
   flag(s,r,6,f['death'],a['dn'],'ОЛ');flag(s,r,9,f['five'],f['onreg'],'≥5 лет');flag(s,r,13,f['stage1']+f['stage2'],f['det'],'I-II')
 elif name.startswith('Заболеваемость'):
  locnums=[0,10,4,5,6,13,11,12]; starts=[2,8,13,18,23,28,33,38]
  row_expect={}
  for r,k in zip(range(9,39),zabkeys):
   desc=s.cell(r,1).value;assert desc==zabnames[r-9],(r,desc,zabnames[r-9])
   assert tp.cell(r,1).value==desc
   f=fresh[k];v={}
   for i,(idx,col) in enumerate(zip(locnums,starts)):
    plan=tp.cell(r,col).value or 0;fact=f['on_n'][idx];iv=f['on_d'][idx]
    if i==0:
     pmval=plans[planmap[desc]]
     assert pmval is not None
     v.update({col:plan,col+1:pmval,col+2:fact,col+3:pct(fact,pmval),col+4:iv,col+5:pct(iv,fact)})
    else:v.update({col:plan,col+1:fact,col+2:pct(fact,plan),col+3:iv,col+4:pct(iv,fact)})
   row_expect[r]=v;check_row(s,r,v)
  # Regional total recomputed from individual rows (no city overlap).
  f=fresh['ОБЛАСТЬ'];v={}
  for i,(idx,col) in enumerate(zip(locnums,starts)):
   plan=sum(x[col] for x in row_expect.values());fact=f['on_n'][idx];iv=f['on_d'][idx]
   if i==0:
    pmval=sum(x[col+1] for x in row_expect.values());v.update({col:plan,col+1:pmval,col+2:fact,col+3:pct(fact,pmval),col+4:iv,col+5:pct(iv,fact)})
   else:v.update({col:plan,col+1:fact,col+2:pct(fact,plan),col+3:iv,col+4:pct(iv,fact)})
  check_row(s,39,v,'областная выгрузка и сумма планов')
  # Static rows: facts not derived from the provided 90 forms. Plan data checked against template, formulas independently checked using displayed static fact.
  for r in (41,42,43):
   desc=s.cell(r,1).value
   for i,col in enumerate(starts):
    plan=tp.cell(r,col).value or 0;chk(s,col,r,plan,'Шаблон.xlsx')
    if i==0:
     fact=s.cell(r,col+2).value;iv=s.cell(r,col+4).value;monthly=s.cell(r,col+1).value
     skip(s,col+1,r,'нет отдельного месячного плана');skip(s,col+2,r,'статический факт без исходника');skip(s,col+4,r,'статический IV без исходника')
     chk(s,col+3,r,pct(fact,monthly),'арифметика статичной строки');chk(s,col+5,r,pct(iv,fact),'арифметика статичной строки')
    else:
     fact=s.cell(r,col+1).value;iv=s.cell(r,col+3).value
     skip(s,col+1,r,'статический факт без исходника');skip(s,col+3,r,'статический IV без исходника')
     chk(s,col+2,r,pct(fact,plan),'арифметика статичной строки');chk(s,col+4,r,pct(iv,fact),'арифметика статичной строки')
 else:raise ValueError(name)
 # Check no populated number/formula skipped by audit, including hidden sheets.
 numeric=sum(1 for sh in orig for row in sh for c in row if isinstance(c.value,(int,float)) or c.data_type=='f')
 formulas=sum(1 for sh in orig for row in sh for c in row if c.data_type=='f')
 counts[name]['numeric_total']=numeric;counts[name]['formula_cells']=formulas
 counts[name]['not_covered']=numeric-counts[name]['checked']-counts[name]['unverified']
 w.close();orig.close()
print('counts');print(json.dumps(counts,ensure_ascii=False,indent=2))
print('diffs',len(diffs));print('suspicious',len(suspicious));print('unchecked',len(unchecked))
(root/'results.json').write_text(json.dumps(dict(counts=counts,differences=diffs,unverified=unchecked,alerts=suspicious,aggregate=aggregate,source_files=[dict(period=t,identity=k,file=v) for (t,k),v in source_paths.items()]),ensure_ascii=False,indent=2))

# Fail on any automatic discrepancy or uncovered numeric cell; static rows are separately reported.
if any(d[0].startswith("Заболеваемость") and int(re.search(r"\d+",d[2]).group()) in (41,42,43) for d in diffs):
 print("Manual rows: differences require owner confirmation; not automatically accepted.")
if any(not (d[0].startswith("Заболеваемость") and int(re.search(r"\d+",d[2]).group()) in (41,42,43)) for d in diffs) or any(c["not_covered"] for c in counts.values()) or aggregate:sys.exit(1)
