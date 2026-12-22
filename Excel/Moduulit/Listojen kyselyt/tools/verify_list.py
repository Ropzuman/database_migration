"""Verify a saved Proense list against DB1 and TEMPLATE from the same run."""
import argparse, re, json, sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as col

def parse(text):
    if text.startswith('££'):
        return 1,1,text[2:].strip()
    m=re.fullmatch(r'£([1-9])(?:/([1-9])|:)(.+)',text)
    if not m or int(m[1])>int(m[2] or m[1]):
        raise ValueError('TEMPLATE '+text)
    return int(m[1]),int(m[2] or m[1]),m[3].strip()

def equal(a,b):
    if a in (None,'') and b in (None,''):
        return True
    if isinstance(a,str) and type(b) in (float,int):
        return a==str(b)
    if type(a) in (float,int) and isinstance(b,str):
        return str(a)==b
    return type(a)==type(b) and a==b

def resolve_sheet(src,dst,sheet=None,choose=None):
    names=dst.sheetnames
    def match(value):
        if not isinstance(value,str):
            return None
        return next((n for n in names if n.casefold()==value.strip().casefold()),None)
    if sheet is not None:
        selected=match(sheet)
        if selected:
            return selected
        raise ValueError(f'Välilehteä {sheet!r} ei löydy. Vaihtoehdot: '+', '.join(names))
    value=src['Main']['C16'].value if 'Main' in src.sheetnames else None
    selected=match(value)
    if selected:
        return selected
    excluded={'info','revisions','legend','suodatus','suodatus_db1','linking','__staging__','main','db1','db2','errors','template'}
    choices=[n for n in names if n.casefold() not in excluded and dst[n].sheet_state=='visible']
    if len(choices)==1:
        return choices[0]
    choices=choices or names
    if choose:
        return choose(choices)
    raise ValueError('Valitse tulostevälilehti --sheet -valinnalla. Vaihtoehdot: '+', '.join(choices))

def verify(src,dst,sheet=None,footer=None,formulas=None):
    t,db=src['TEMPLATE'],src['DB1']
    sheet=resolve_sheet(src,dst,sheet)
    s=dst[sheet]
    def marker(key):
        hits=[c for c in t._cells.values() if str(c.value).upper()=='&&'+key]
        if len(hits)!=1:
            raise ValueError(f'TEMPLATE &&{key} ({len(hits)})')
        return hits[0]
    start=marker('PAGE_HEADER_START').row+1
    h=marker('PAGE_HEADER_END').row-start
    first=marker('DOC_DATA_START').row+1
    block=marker('DOC_DATA_END').row-first
    width=marker('END').column
    if h<1 or block<1:
        raise ValueError('TEMPLATE layout')
    names=[str(c.value).strip().casefold() for c in db[1]]
    fields=[]
    slots=set()
    sizes=set()
    for r in range(block):
        for j in range(1,width+1):
            v=str(t.cell(first+r,j).value)
            if not v.startswith('£'):
                continue
            slot,size,key=parse(v)
            if names.count(key.casefold())!=1:
                raise ValueError('DB1 '+key)
            slots.add(slot)
            sizes.add(size)
            fields.append((r,j,slot,names.index(key.casefold())+1))
    if len(sizes)!=1 or slots!=set(range(1,max(sizes)+1)):
        raise ValueError('TEMPLATE slots')
    size=max(sizes)
    records=max((r for (r,j),c in db._cells.items() if c.value is not None),default=1)-1
    if records<=0:
        raise ValueError('DB1 empty')
    blocks=(records+size-1)//size
    bottom=h+blocks*block
    problems=[]
    def check(ok,where,why):
        if not ok:
            problems.append([where,why])
    checked=0
    for i in range(blocks):
        for r,j,slot,k in fields:
            index=i*size+slot
            val=db.cell(index+1,k).value if index<=records else None
            cell=s.cell(h+1+i*block+r,j)
            check(equal(val,cell.value),cell.coordinate,f'DB1 {col(k)}{index+1}')
            checked+=1
    check('__STAGING__' not in dst.sheetnames,'STAGING','leftover')
    pane=s.sheet_view.pane
    check(pane is not None and pane.state in ('frozen','frozenSplit') and pane.ySplit==h and not pane.xSplit,'pane',h)
    check(s.print_title_rows==f'$1:${h}'.replace('\\',''),'titles',str(s.print_title_rows))
    def rowheight(tab,i):
        dim=tab.row_dimensions.get(i)
        return dim.height if dim and dim.height else tab.sheet_format.defaultRowHeight
    def column(tab,j):
        for d in tab.column_dimensions.values():
            if d.min and d.min<=j<=(d.max or d.min):
                return d.width,d.hidden
        return tab.sheet_format.defaultColWidth,False
    for j in range(1,width+1):
        a,b=column(t,j),column(s,j)
        check(a[1]==b[1] and (a[0]==b[0] or (a[0] is not None and b[0] is not None and abs(a[0]-b[0])<=0.1)),col(j),'width')
    for i in range(1,bottom+1):
        ref=start+i-1 if i<=h else first+(i-h-1)%block
        check(abs(rowheight(t,ref)-rowheight(s,i))<=0.1,str(i),'height')
    def fit(tab):
        return bool(getattr(tab.sheet_properties.pageSetUpPr,'fitToPage',False))
    check(fit(t)==fit(s),'page','fitToPage')
    for key in ('paperSize','orientation','scale','fitToHeight','fitToWidth'):
        check(getattr(t.page_setup,key)==getattr(s.page_setup,key),'page',key)
    for key in ('left','right','top','bottom','header','footer'):
        check(abs(getattr(t.page_margins,key)-getattr(s.page_margins,key))<0.001,'margin',key)
    view='Suodatus_DB1' if sheet.casefold()=='suodatus' else 'Suodatus'
    if view in dst.sheetnames:
        check(not s.auto_filter.ref,sheet,'unexpected second filter')
        v=dst[view]
        keys=list(dict.fromkeys(k for r,j,slot,k in fields))
        check(v.auto_filter.ref==f'A1:{col(len(keys))}{records+1}',view,'filter')
        for j in range(1,len(keys)+1):
            key=str(v.cell(1,j).value).strip().casefold()
            check(key in names and names.index(key)+1 in keys,view,'header')
            if key in names:
                for r in range(2,records+2):
                    check(equal(db.cell(r,names.index(key)+1).value,v.cell(r,j).value),view+'!'+col(j)+str(r),'DB1')
        check({str(v.cell(1,j).value).strip().casefold() for j in range(1,len(keys)+1)}=={names[k-1] for k in keys},view,'field set')
        check(not any(c.value is not None and (r>records+1 or j>len(keys)) for (r,j),c in v._cells.items()),view,'extra data')
        check(len({c.value for c in v[1]})==len(keys),view,'unique headers')
    else:
        check(block==size==1 and s.auto_filter.ref==f'A{h}:{col(width)}{bottom}',sheet,'filter')
    if footer is None:
        footer=any(c.value is not None for (r,j),c in s._cells.items() if r>bottom)
    last=bottom
    if footer:
        fs=marker('PAGE_FOOTER_START').row+1
        length=marker('PAGE_FOOTER_END').row-fs
        last+=length
        for r in range(length):
            if formulas is not None:
                for j in range(1,width+1):
                    token=str(t.cell(fs+r,j).value).strip().upper()
                    if token.startswith('&&'):
                        kind='COUNTA' if token.startswith('&&COUNTA:') or token[2:] in ('BUS','LOCAL','SOFTWARE') else 'SUM'
                        expected=f'={kind}({col(j)}{h+1}:{col(j)}{bottom})'
                        c=formulas[sheet].cell(bottom+r+1,j)
                        check(c.value==expected,c.coordinate,expected)
                        check(s[c.coordinate].value is not None,c.coordinate,'no cached total')
            check(abs(rowheight(t,fs+r)-rowheight(s,bottom+r+1))<=0.1,str(bottom+r+1),'footer height')
    check(not any(c.value is not None for (r,j),c in s._cells.items() if r>last),sheet,'extra rows')
    area=str(s.print_area).split('!')[-1].replace('$','')
    expected_area=f'A1:{col(width)}{last}'
    check(area==expected_area,'print_area',f'expected={expected_area} actual={area or "missing"}')
    check(not any(c.data_type=='e' for c in s._cells.values()),sheet,'Excel error')
    return dict(version="1.5.4-rc1",header_rows=h,block_rows=block,records_per_block=size,columns=width,
                fields_per_block=len(fields),paper=s.page_setup.paperSize,scale=s.page_setup.scale,
                orientation=s.page_setup.orientation,fit_to_page=fit(s),status='FAIL' if problems else 'PASS',sheet=sheet,records=records,blocks=blocks,checked=checked,
                print_area=area,expected_print_area=expected_area,filter_sheet=view if view in dst.sheetnames else sheet,
                filter_range=dst[view].auto_filter.ref if view in dst.sheetnames else s.auto_filter.ref,
                footer=footer,differences=len(problems),examples=problems[:50])

if __name__=='__main__':
    p=argparse.ArgumentParser()
    p.add_argument('source')
    p.add_argument('output')
    p.add_argument('--sheet')
    p.add_argument('--footer',choices=['yes','no'])
    args=p.parse_args()
    try:
        src=load_workbook(args.source,data_only=True,keep_links=False)
        dst=load_workbook(args.output,data_only=True,keep_links=False)
        result=verify(src,dst,args.sheet,None if args.footer is None else args.footer=='yes',
                      load_workbook(args.output,keep_links=False))
        print(json.dumps(result,ensure_ascii=False,indent=2))
        sys.exit(int(result['differences']>0))
    except Exception as exc:
        print('ERROR',exc,file=sys.stderr)
        sys.exit(2)
