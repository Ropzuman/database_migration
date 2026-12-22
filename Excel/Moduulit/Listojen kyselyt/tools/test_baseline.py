from baseline import *
from tempfile import TemporaryDirectory
import shutil
from openpyxl import Workbook
from openpyxl.styles import Font
with TemporaryDirectory() as t:
    t=Path(t)
    a,b=t/'a.xlsx',t/'b.xlsx'
    w=Workbook()
    s=w.active
    s.title='Suodatus'
    s['A1']='ABC'
    s['A1'].font=Font(name='Arial',size=10)
    w.save(a)
    for name,strike,want in [('Arial',False,'PASS'),('Arial',True,'FAIL'),('Calibri',False,'FAIL')]:
        s['A1'].font=Font(name=name,size=10,family=2,strike=strike or None)
        w.save(b)
        assert compare(a,b)['status']==want
        assert compare(a,b,True)['status']=='FAIL'
    print('Arial metadata, strikethrough, font name and strict mode OK')
    log=t/'run.log'
    src=t/'Pohja.xlsm'
    events=['HaeData START','Source Pohja.xlsm','HaeData OK','Checkout OK','GenPrintout START','Validation records=266 blocks=266','SaveAs OK save_s=1 output=b.xlsx']
    data=''.join('2026-12-22 12.00.00 '+VERSION+' Excel32 run=123-45 '+e+'\n' for e in events)
    log.write_text(data,encoding='cp1252')
    assert not select_run(log,b,src)[1]
    assert select_run(log,a,src)[1]
    log.write_text(data+data.replace('123-45','124-45'),encoding='cp1252')
    assert select_run(log,b,src)[1]
    log.write_text(data.replace('Validation','Filter fallback=separate_view\n2026-12-22 12.00.00 '+VERSION+' Excel32 run=123-45 Validation'),encoding='cp1252')
    assert 'Filter fallback=separate_view' in select_run(log,b,src)[1]
    print('Synthetic log match, missing run, ambiguous name, fallback OK')
    if len(sys.argv)>1:
        shutil.copy(sys.argv[1],src)
        shutil.copy(sys.argv[2],b)
        target,r=bundle(src,b,Path(sys.argv[3]),False,log)
        with zipfile.ZipFile(target) as z:
            assert z.testzip() is None and set(z.namelist())=={'Yhteenveto.json','Tarkistus.json','Vertailu.json','Ajo.log','b.xlsx'}
            assert z.read('b.xlsx')==b.read_bytes()
        assert r['status']=='REVIEW' and r['verification']==r['comparison']=='PASS',r
        print('Real instrument books with simulated log',r['verification'],r['comparison'],r['notices'])
