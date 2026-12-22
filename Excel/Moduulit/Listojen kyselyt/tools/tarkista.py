from tkinter import simpledialog, Tk, filedialog, messagebox
from pathlib import Path
import json,datetime
from verify_list import resolve_sheet, verify, load_workbook
root=Tk()
root.withdraw()
a=filedialog.askopenfilename(title='Valitse saman ajon tallennettu makrotyökirja',filetypes=[('Excel','*.xlsm')])
if not a: raise SystemExit
b=filedialog.askopenfilename(title='Valitse tarkistettava tuloste',filetypes=[('Excel','*.xlsx *.xlsm')])
if not b: raise SystemExit
footer=messagebox.askyesnocancel('Proense 1.5.4-rc1','Oliko AddFooter käytössä?')
if footer is None: raise SystemExit
def choose(names):
    options='\n'.join(f'{i}. {name}' for i,name in enumerate(names,1))
    i=simpledialog.askinteger('Valitse tulostevälilehti','Anna välilehden numero\n'+options,minvalue=1,maxvalue=len(names))
    if i is None: raise SystemExit
    return names[i-1]
try:
    src=load_workbook(a,data_only=True,keep_links=False)
    dst=load_workbook(b,data_only=True,keep_links=False)
    selected=resolve_sheet(src,dst,choose=choose)
    result=verify(src,dst,sheet=selected,
                  footer=footer,formulas=load_workbook(b,keep_links=False))
    result.update(source=Path(a).name,output=Path(b).name)
    path=Path(b).with_name('Tarkistus-'+datetime.datetime.now().strftime('%Y%m%d-%H%M%S-%f')+'.json')
    with path.open('x',encoding='utf-8') as f:json.dump(result,f,ensure_ascii=False,indent=2)
    messagebox.showinfo('Proense 1.5.4-rc1',f"{result['status']} | {selected} | Tietueita {result['records']} | Kenttiä tarkistettu {result['checked']} | Eroja {result['differences']}\n{path}")
except Exception as exc:
    messagebox.showerror('Tarkistus epäonnistui',str(exc))
    raise SystemExit(2)
