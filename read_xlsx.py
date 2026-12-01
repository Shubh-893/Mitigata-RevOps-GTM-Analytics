import zipfile, re, xml.etree.ElementTree as ET
N='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
def read_book(path):
 with zipfile.ZipFile(path) as z:
  ss=[]
  if 'xl/sharedStrings.xml' in z.namelist(): ss=[''.join(x.text or '' for x in s.iter(N+'t')) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))]
  out={}
  for i,s in enumerate(ET.fromstring(z.read('xl/workbook.xml')).iter(N+'sheet'),1):
   rows=[]
   with z.open(f'xl/worksheets/sheet{i}.xml') as f:
    for ev,r in ET.iterparse(f,events=('end',)):
     if r.tag!=N+'row': continue
     d={}
     for c in r:
      if c.tag!=N+'c': continue
      n=0
      for l in re.match('[A-Z]+',c.get('r')).group(): n=n*26+ord(l)-64
      v=c.find(N+'v'); t=c.get('t'); x=v.text if v is not None else None
      if t=='s' and x is not None: x=ss[int(x)]
      elif t=='inlineStr': x=''.join(a.text or '' for a in c.iter(N+'t'))
      elif x is not None and t not in ('str','e','d'): 
       try: x=float(x); x=int(x) if x.is_integer() else x
       except ValueError: pass
      d[n-1]=x
     rows.append([d.get(j) for j in range(max(d,default=-1)+1)]); r.clear()
   out[s.get('name')]=rows
  return out
if __name__=='__main__':
 import sys
 for k,r in read_book(sys.argv[1]).items():
  print('\n',k,len(r)-1); print(r[0]); print(r[1] if len(r)>1 else '')
  if k=='README': print(*r[2:],sep='\n')
