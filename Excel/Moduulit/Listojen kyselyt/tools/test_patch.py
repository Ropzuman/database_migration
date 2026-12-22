from compare import compare
from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl import Workbook
with TemporaryDirectory() as t:
    a,b=Path(t)/'a.xlsx',Path(t)/'b.xlsx'
    w=Workbook()
    s=w.active
    s.sheet_format.defaultRowHeight=12.75
    s.column_dimensions['M'].width=6.28515625
    s.column_dimensions['N'].width=6.28515625
    w.save(a)
    from openpyxl import load_workbook
    w=load_workbook(a)
    s=w.active
    s.column_dimensions['M'].min=13
    s.column_dimensions['M'].max=14
    del s.column_dimensions['N']
    s.row_dimensions[1].height=12.75
    w.save(b)
    assert compare(a,b)['status']=='PASS'
    assert compare(a,b,True)['status']=='FAIL'
    w=load_workbook(b)
    s=w.active
    s.column_dimensions['M'].width=7
    s.row_dimensions[1].height=15
    s.print_area='A1:N80'
    w.save(b)
    assert compare(a,b)['differences']==4,compare(a,b)
    print('Equivalent dimensions OK, strict and actual height/width/area changes detected')
