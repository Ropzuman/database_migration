"""Optional regression test with a local source and a pre-baseline loop list."""
import sys
from openpyxl import load_workbook
from verify_list import verify

source, previous = sys.argv[1:]
a = load_workbook(source, data_only=True)
b = load_workbook(previous, data_only=True)
s = b['Loop List']
formulas = load_workbook(previous)
old = verify(a, b, footer=True, formulas=formulas)
assert old['checked'] == 5191 and old['differences'] == 7, old
for i in [1, 2, 3, 4, 186]:
    s.row_dimensions[i].height = a['TEMPLATE'].sheet_format.defaultRowHeight
s.auto_filter.ref = 'A6:AC185'
s.print_area = 'A1:AC186'
assert verify(a, b, footer=True, formulas=formulas)['status'] == 'PASS'
for addr in ['A7', 'Z75', 'AC25', 'AB80']:
    original = s[addr].value
    s[addr] = 'ERROR_INJECTED'
    assert verify(a, b, footer=True)['status'] == 'FAIL'
    s[addr] = original
print('Loop list fixture and injected errors OK')
