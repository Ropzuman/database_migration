from pathlib import Path
import re
for p in (Path(__file__).resolve().parents[1] / n for n in ('Module1.bas','Module2.bas')):
 t=p.read_text(encoding='utf-8-sig')
 assert max(map(len,t.splitlines()))<1024
 for kind in ['sub','function']:
  assert len(re.findall(r'(?im)^\s*(?:(?:public|private) )?'+kind+' ',t))==len(re.findall(r'(?im)^\s*end '+kind+r'\b',t))
 labels=set(re.findall(r'(?im)^([a-z0-9_]+):',t.lower()))
 assert not set(re.findall(r'(?i)\b(?:goto|resume) ([a-z_]+)',t.lower()))-labels-{'next'}
 print(p,'ok')
count=0
for size in range(1,10):
 for n in [1,2,3,5,9,10,17,100,32769]:
  data=list(range(2,n+2))
  out=[]
  for k,start in enumerate(range(0,n,size)):
   buf=data[start:start+size]
   for rel in range(1,size+1):
    row=2+k*size+rel-1
    val=buf[rel-1] if rel<=len(buf) else None
    assert val==(row if row<=n+1 else None)
    out.append(val)
  assert out==data+[None]*((-n)%size)
  count+=1
print(count,'cases')
