from verify_list import load_workbook,resolve_sheet
from openpyxl import Workbook
import sys
a=Workbook()
a.active.title='Main'
b=load_workbook(sys.argv[1],data_only=True)
assert resolve_sheet(a,b)=='Printout'
a.active['C16']='   '
assert resolve_sheet(a,b)=='Printout'
b.create_sheet('My List')
assert resolve_sheet(a,b,choose=lambda names:names[1])=='My List'
a.active['C16']=' printOUT '
assert resolve_sheet(a,b)=='Printout'
assert resolve_sheet(a,b,'My List')=='My List'
a.active['C16']=None
assert resolve_sheet(a,load_workbook(sys.argv[2]))=='Loop List'
print('Sheet resolution: 6 tests OK (real instrument and loop outputs)')
