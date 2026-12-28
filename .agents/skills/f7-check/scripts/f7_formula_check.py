import json,re,openpyxl as xl,argparse,sys
from openpyxl.utils import get_column_letter as L
from pathlib import Path
parser=argparse.ArgumentParser(description="Check formula contracts of the known F7 output layout")
parser.add_argument("--manifest",type=Path,required=True)
args=parser.parse_args(); errors=[];n=0;actual_formula_total=0
for f in json.loads(args.manifest.read_text(encoding='utf-8')):
 if f['tag']!='report':continue
 name=f['title'];w=xl.load_workbook((args.manifest.parent/f['path']).resolve(),data_only=False,keep_links=False);s=w.active
 def check(r,c,choices):
  global n
  n+=1
  v=s.cell(r,c).value
  if v not in choices:errors.append((name,s.cell(r,c).coordinate,v,choices))
 def div(r,c,num,den,syntax='IFERROR'):
  n1=num.format(r=r);d=den.format(r=r);expressions=[f'{n1}/{d}*100',f'{n1}*100/{d}']
  if syntax=='IFERROR':choices=[f'=IFERROR({e},0)' for e in expressions]
  elif syntax=='IF':choices=[f'=IF({d}=0,0,{e})' for e in expressions]
  else:choices=[f'=IF({d}=0,0,{e})' for e in expressions]+[f'=IF({n1}=0,0,{e})' for e in expressions]
  check(r,c,choices)
 if name.startswith(('Онкозапущенность','ОЛ ')):
  for r in range(4,35):
   for c in range(4,44,3):div(r,c,L(c-1)+'{r}',L(c-2)+'{r}')
 elif name.startswith(('Показатели область','Показатели поликлиники')):
  for r in range(2,s.max_row+1):
   for c,a,b in [(3,'B{r}','J{r}'),(6,'D{r}','E{r}'),(9,'H{r}','G{r}'),(13,'(K{r}+L{r})','J{r}'),(16,'O{r}','J{r}')]:div(r,c,a,b,'IF')
 elif name.startswith('Показатели с учетом'):
  for r in range(3,s.max_row+1):
   div(r,4,'C{r}','B{r}','IF');div(r,7,'E{r}','F{r}','IF')
 elif name.startswith('Визуальная'):
  for r in range(2,s.max_row+1):
   div(r,4,'C{r}','B{r}','either');div(r,6,'E{r}','C{r}','IF')
 elif name.startswith('Заболеваемость'):
  for r in list(range(9,40))+[41,42,43]:
   for start in [2,8,13,18,23,28,33,38]:
    i=(start==2); fact=start+(2 if i else 1);den=start+(1 if i else 0);iv=fact+2
    div(r,fact+1,L(fact)+'{r}',L(den)+'{r}');div(r,fact+3,L(iv)+'{r}',L(fact)+'{r}')
    if r==39:
     for c in [start,fact,iv]+([start+1] if i else []):check(r,c,[f'=SUM({L(c)}9:{L(c)}38)'])
 count=sum(c.data_type=='f' for s in w for row in s for c in row)
 actual_formula_total+=count
 print(name,count)
print('total',n,'actual formulas',actual_formula_total,'errors',errors[:10],len(errors));sys.exit(1 if errors or n!=actual_formula_total else 0)
