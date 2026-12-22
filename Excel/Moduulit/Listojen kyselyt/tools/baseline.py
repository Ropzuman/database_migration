"""Bundle one local test run without the source database or source macro book."""
import os, re, json, zipfile, datetime, hashlib, sys
from pathlib import Path
from collections import Counter
from verify_list import verify, load_workbook, resolve_sheet
from compare import compare

VERSION='1.5.4-rc1'

def digest(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for part in iter(lambda:f.read(1024*1024),b''):
            h.update(part)
    return h.hexdigest()

def select_run(log,out,source):
    if not log.is_file():
        return [],['Lokitiedosto puuttuu']
    rows=log.read_text(encoding='cp1252',errors='replace').splitlines()
    runs={}
    for line in rows:
        m=re.search(r' '+re.escape(VERSION)+r' Excel(?:32|64) run=([0-9-]+) (.*)',line)
        if m:
            runs.setdefault(m[1],[]).append((line,m[2]))
    candidates=[]
    for run,lines in runs.items():
        events=[e for _,e in lines]
        if any(e.startswith('SaveAs OK ') and e.partition(' output=')[2].casefold()==out.name.casefold() for e in events):
            candidates.append((run,lines,events))
    if len(candidates)!=1:
        return [],[f'Tulostenimellä löytyi {len(candidates)} ajoa. Käytä yksilöllistä nimeä.']
    run,lines,events=candidates[0]
    alerts=[e for e in events if ' WARN' in e or ' ERROR' in e or 'fallback=' in e]
    if ('Source '+source.name).casefold() not in [e.casefold() for e in events]:
        alerts.append('Tarkista lähdekirjan nimi')
    for prefix in ['HaeData START','HaeData OK','Checkout OK','GenPrintout START','Validation records=','SaveAs OK']:
        if sum(e.startswith(prefix) for e in events)!=1:
            alerts.append('Tarkista ajovaihe '+prefix)
    if not events[-1].startswith('SaveAs OK'):
        alerts.append('Ajon loppu epäselvä')
    for e in events:
        if e.startswith('Page area=') and ' vertical=0 ' not in e:
            alerts.append('Tarkista sivujen leveys '+e)
    return [l for l,_ in lines],alerts

def bundle(src,out,ref,footer,log,choose=None,notes=''):
    if any(p.samefile(out) for p in (src,ref) if p) or (ref and src.samefile(ref)):
        raise ValueError('Valitse erilliset tiedostot.')
    stamp=datetime.datetime.now().strftime('%Y%m%d-%H%M%S-%f')
    target=out.with_name('Testi-'+stamp+'.zip')
    rows,alerts=select_run(log,out,src)
    report={'version':VERSION,'source':src.name,'output':out.name,'reference':ref.name if ref else None,
            'notes':notes,'warnings':alerts,'footer':footer,
            'sha256':{k:digest(p) for k,p in [('source',src),('output',out),('reference',ref)] if p}}
    try:
        a=load_workbook(src,data_only=True,keep_links=False)
        b=load_workbook(out,data_only=True,keep_links=False)
        sheet=resolve_sheet(a,b,choose=choose)
        result=verify(a,b,sheet,footer,load_workbook(out,keep_links=False))
        result.update(source=src.name,output=out.name)
        if rows and not any(' Validation records='+str(result['records'])+' ' in l for l in rows):
            alerts.append('Lokin ja tarkistuksen tietuemäärät eivät täsmää')
        del a,b
    except Exception as exc:
        result={'status':'ERROR','error':str(exc)}
    try:
        diff=compare(ref,out) if ref else {'status':'SKIP'}
    except Exception as exc:
        diff={'status':'ERROR','error':str(exc)}
    for key in ['notices','changes']:
        items=diff.get(key,[])
        report[key]=dict(Counter(i['sheet']+' / '+i['check'] for i in items))
    report.update(verification=result['status'],comparison=diff['status'])
    report['status']='FAIL' if result['status']!='PASS' or diff['status']=='ERROR' else ('REVIEW' if alerts or diff['status']!='PASS' else 'PASS')
    with zipfile.ZipFile(target,'x',zipfile.ZIP_DEFLATED) as z:
        for name,obj in [('Yhteenveto',report),('Tarkistus',result),('Vertailu',diff)]:
            z.writestr(name+'.json',json.dumps(obj,ensure_ascii=False,indent=2,default=str))
        if rows:
            z.writestr('Ajo.log','\n'.join(rows)+'\n')
        z.write(out,out.name)
    return target,report

def main():
    from tkinter import Tk,filedialog,messagebox,simpledialog
    root=Tk()
    root.withdraw()
    def pick(title,pattern,optional=False):
        val=filedialog.askopenfilename(title=title,filetypes=[('Excel',pattern)])
        if not val and not optional:
            raise SystemExit(2)
        return Path(val) if val else None
    src=pick('1. Saman ajon tallennettu lähde','*.xlsm')
    out=pick('2. Uusi tuloste, joka sisällytetään ZIP-pakettiin','*.xlsx *.xlsm')
    ref=pick('3. Oikeaksi tiedetty vertailukirja (Peruuta ohittaa vertailun)','*.xlsx *.xlsm',True)
    footer=messagebox.askyesnocancel('Yhteenveto','Oliko AddFooter käytössä?')
    if footer is None:
        return
    notes=simpledialog.askstring('Huomiot','Esikatselu, Rev-suodatus, ympäristö tai muut havainnot (valinnainen)') or ''
    def choose(names):
        text='\n'.join(f'{i}. {n}' for i,n in enumerate(names,1))
        i=simpledialog.askinteger('Tulostearkki','Anna numero\n'+text,minvalue=1,maxvalue=len(names))
        if i is None:
            raise SystemExit(2)
        return names[i-1]
    try:
        target,r=bundle(src,out,ref,footer,Path(os.environ['TEMP'])/('Proense-'+VERSION+'.log'),choose,notes)
        messagebox.showinfo('Testipaketti',f"{r['status']}  |  Tarkistus {r['verification']}  |  Vertailu {r['comparison']}\n"+'\n'.join(r['warnings'][:4])+'\n'+str(target))
    except Exception as exc:
        messagebox.showerror('Paketointi epäonnistui',str(exc))
        return 2

if __name__=='__main__':
    sys.exit(main())
