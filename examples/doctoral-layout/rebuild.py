import csv,io,zipfile,collections as c,statistics as s
from pathlib import Path
out=Path(__file__).resolve().parent
g=c.defaultdict(list)
with zipfile.ZipFile(out/'geometry.zip') as z:
 def read_file(name):
  rows=csv.reader(io.StringIO(z.read(name+'.csv').decode('utf-8-sig')))
  next(rows)
  return list(rows)
 for a in read_file('glyphs'):
  g[a[0],a[2]].append(a[:4]+['']+a[4:])
 rows=read_file('blocks')
def stats(a):
 h=[float(x[13]) for y,x in zip(a,a[1:]) if x[13] and x[5]==y[5]=='汉']
 return round(s.median(h),2) if h else ''
with open(out/'transitions.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow('源编号 纸页 块号 前块 横向起点变化px 纵向中心变化px 上下净距px 相对本页长行距倍数 汉字中心距中位px 汉字数 字母数 数字数 标点等 类别切换次数 墨迹中位高px 汉字密度中位%'.split())
 prev={}
 for a in rows:
  n,p,i=a[:3];x,y,u,v=map(int,a[6:10]);h=(y+v)/2;aa=g[n,i];cs=[q[5] for q in aa]
  d=[(int(q[7])+int(q[9])-int(t[7])-int(t[9]))/2 for t,q in zip(rows,rows[1:]) if q[0]==t[0]==n and float(q[8])-float(q[6])>390 and float(t[8])-float(t[6])>390 and 20<=(int(q[7])+int(q[9])-int(t[7])-int(t[9]))/2<=38] if n not in prev else None
  if n not in prev:prev[n]=(None,None,None,None,s.median(d) if len(d)>=5 else None)
  j,l,m,b,base=prev[n]
  dif=[j,x-l,h-m,y-b,round((h-m)/base,3) if base else ''] if j else ['']*5
  w.writerow([n,p,i,*dif,stats(aa),*[cs.count(k) for k in ['汉','字母','数','标点或其他']],sum(k!=l for k,l in zip(cs,cs[1:])),*a[12:]])
  prev[n]=(i,x,h,v,base)
