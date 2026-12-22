from openpyxl import Workbook,load_workbook
from openpyxl.utils import get_column_letter
from verify_list import verify
import sys
for multi in (False,True):
    a=Workbook()
    a.active.title='Main'
    a.active['C16']='Custom'
    db=a.create_sheet('DB1')
    db.append(['Rev','Item'])
    for row in [('6','A'),('7','B'),('1','C')]: db.append(row)
    t=a.create_sheet('TEMPLATE')
    t['A4']='&&PAGE_HEADER_START'
    t['A5']='Item'
    t['B5']='Rev'
    t['A6']='&&PAGE_HEADER_END'
    t['A8']='&&DOC_DATA_START'
    for k in range(1,3 if multi else 2):
        m=f'£{k}/2' if multi else '££'
        t.cell(8+k,1,m+'Item')
        t.cell(8+k,2,m+'Rev')
    i=11 if multi else 10
    t.cell(i,1,'&&DOC_DATA_END')
    t.cell(i,2,'&&END')
    b=Workbook()
    s=b.active
    s.title='Custom'
    s.append(['Item','Rev'])
    for row in [('A','6'),('B','7'),('C','1')]:s.append(row)
    s.freeze_panes='A2'
    s.print_title_rows='1:1'
    if multi:
        v=b.create_sheet('Suodatus')
        for row in s.values:v.append(row)
        v.auto_filter.ref='A1:B4'
        s.print_area='A1:B5'
    else:
        s.auto_filter.ref='A1:B4'
        s.print_area='A1:B4'
    report=verify(a,b,footer=False)
    assert report['status']=='PASS',report
    print('Custom layout',report)
    s['B4']='6'
    assert verify(a,b,footer=False)['status']=='FAIL'
