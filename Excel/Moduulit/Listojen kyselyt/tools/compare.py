"""Proense 1.5.4-rc1. Compare two saved Excel outputs, without executing macros."""
from copy import copy
from pathlib import Path
import sys, json, datetime, argparse
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.xml.functions import tostring

STAGE = '__STAGING__'

def xml(obj):
    if obj is None:
        return None
    node = obj.to_tree()
    return None if node is None else tostring(node).decode()

def settings(s,strict=False):
    pane=s.sheet_view.pane
    split=(pane.state,pane.xSplit or 0,pane.ySplit or 0) if pane else None
    out = {'Näkyvyys':s.sheet_state,'Jäädytys':split,
           'Yhdistetyt':sorted(map(str,s.merged_cells.ranges)),
           'Tulostusalue':str(s.print_area),'Otsikkorivit':s.print_title_rows,
           'Otsikkosarakkeet':s.print_title_cols,'Suodatus':s.auto_filter.ref}
    for key in ('page_margins','print_options','HeaderFooter','sheet_format','row_breaks','col_breaks'):
        out[key]=xml(getattr(s,key))
    out['pageSetup']={k:v for k,v in dict(s.page_setup).items() if not k.endswith('}id')}
    out['Sovitus']=xml(s.sheet_properties.pageSetUpPr)
    for name,dims in [('Rivi',s.row_dimensions),('Sarake',s.column_dimensions)]:
        for i,d in dims.items():
            flags=(bool(d.hidden),d.outlineLevel,bool(d.collapsed))
            if strict:
                out[f'{name} {i}']=flags+((d.width,d.min,d.max) if name=='Sarake' else d.height,)
            elif name=='Sarake':
                for idx in range(d.min,d.max+1):
                    out[f'Sarake {get_column_letter(idx)}']=flags+(d.width,)
            else:
                height=s.sheet_format.defaultRowHeight if d.height is None else d.height
                if any(flags) or height!=s.sheet_format.defaultRowHeight:
                    out[f'Rivi {i}']=flags+(height,)
    return out

def value(c):
    if c is None or c.value is None:
        return None
    return (c.data_type,c.value)

def style(c,cache):
    key=c.style_id
    if key not in cache:
        cache[key]=(xml(c.font),xml(c.fill),xml(c.border),xml(c.alignment),
                    c.number_format,xml(c.protection))
    return cache[key]

def family_only(c,d):
    if (c.value is not None or d.value is not None) and (c.font.name != "Arial" or c.parent.title.casefold() not in ("suodatus","suodatus_db1")):
        return False
    f,g=copy(c.font),copy(d.font)
    if not f.name or f.name!=g.name or {f.family,g.family}!={None,2}:
        return False
    f.family=g.family=None
    return f==g

def compare(ref,new,strict=False):
    a,b=[load_workbook(p,keep_links=False) for p in (ref,new)]
    changes=[]
    notices=[]
    count=0
    def check(sheet,where,kind,left,right,info=False):
        if left!=right:
            (notices if info and not strict else changes).append(dict(sheet=sheet,cell=where,check=kind,expected=left,actual=right))
    names=[n for n in a.sheetnames if n.upper()!=STAGE]
    check('','','Välilehdet ja järjestys',names,[n for n in b.sheetnames if n.upper()!=STAGE])
    check('','','STAGING',False,any(n.upper()==STAGE for n in b.sheetnames))
    ac,bc={},{}
    formulas=[]
    for n in names:
        if n not in b.sheetnames:
            continue
        x,y=a[n],b[n]
        sx,sy=settings(x,strict),settings(y,strict)
        for k in sorted(sx.keys()|sy.keys()):
            check(n,'',k,sx.get(k),sy.get(k))
        if sx['Jäädytys']==sy['Jäädytys']:
            check(n,'','Vieritys',x.freeze_panes,y.freeze_panes,True)
        # Sparse union also catches formatted blanks outside the data rectangle.
        for r,j in sorted(x._cells.keys()|y._cells.keys()):
            c,d=x.cell(r,j),y.cell(r,j)
            addr=get_column_letter(j)+str(r)
            count+=1
            check(n,addr,'Arvo, tyyppi tai kaava',value(c),value(d))
            if d.data_type=='e':
                check(n,addr,'Excel-virhe',None,d.value)
            if c.data_type=='f' or d.data_type=='f':
                formulas.append((n,addr))
            left,right=style(c,ac),style(d,bc)
            if left!=right:
                for k,u,v in zip(('Fontti ja yliviivaus','Täyttö','Reunat','Tasaus','Lukumuoto','Suojaus'),left,right):
                    if k=='Fontti ja yliviivaus' and u!=v and family_only(c,d):
                        check(n,addr,'Tyhjän solun fonttiperheen luokitus' if c.value is None and d.value is None else 'Suodatus / Arial-luokitus',u,v,True)
                    else:
                        check(n,addr,k,u,v)
            check(n,addr,'Kommentti',getattr(c.comment,'text',None),getattr(d.comment,'text',None))
    a.close()
    b.close()
    if formulas:
        old,now=[load_workbook(p,data_only=True,keep_links=False) for p in (ref,new)]
        for n,addr in formulas:
            c,d=old[n][addr],now[n][addr]
            check(n,addr,'Kaavan tallennettu tulos',value(c),value(d))
            if d.value is None or d.data_type=='e':
                check(n,addr,'Kaavatulos puuttuu tai on virhe','Laskettu arvo',d.value)
        old.close()
        now.close()
    return {'version':'1.5.4-rc1','status':'FAIL' if changes else 'PASS','reference':Path(ref).name,
            'candidate':Path(new).name,'cells':count,'formulas':len(formulas),
            'strict':strict,'notices':notices,'differences':len(changes),'changes':changes}

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('files',nargs='*',type=Path)
    parser.add_argument('--strict',action='store_true')
    parser.add_argument('--report',type=Path)
    args=parser.parse_args()
    files=args.files
    gui=not files
    if gui:
        from tkinter import Tk, filedialog, messagebox
        root=Tk()
        root.withdraw()
        for title in ['Valitse alkuperäinen vertailutuloste','Valitse uusi 1.5.4-rc1-tuloste']:
            path=filedialog.askopenfilename(title=title,filetypes=[('Excel','*.xlsx *.xlsm')])
            if not path:
                return 2
            files.append(Path(path))
    if len(files)!=2:
        parser.error('Anna vertailutuloste ja uusi tuloste.')
    try:
        if files[0].samefile(files[1]):
            raise ValueError('Valitse kaksi eri tiedostoa.')
        result=compare(*files,strict=args.strict)
        stamp=datetime.datetime.now().strftime('%Y%m%d-%H%M%S-%f')
        target=args.report or files[1].with_name('Vertailu-'+stamp+'.json')
        with target.open('x',encoding='utf-8') as f:
            json.dump(result,f,ensure_ascii=False,indent=2,default=str)
        msg=f"{result['status']} | Soluja {result['cells']} | Kaavoja {result['formulas']} | Eroja {result['differences']} | Huomioita {len(result['notices'])}\n{target}"
        print(msg)
        for item in result["changes"][:10]:
            msg += "\n" + " ".join(str(item[k]) for k in ("sheet","cell","check"))
        if gui:
            messagebox.showinfo('Proense 1.5.4-rc1', msg)
        return int(bool(result['changes']))
    except Exception as exc:
        print('VIRHE',exc,file=sys.stderr)
        if gui:
            messagebox.showerror('Vertailu epäonnistui',str(exc))
        return 2

if __name__=='__main__':
    sys.exit(main())
