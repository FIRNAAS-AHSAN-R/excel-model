"""Smoke test for the sheet-tools engine (offline, deterministic)."""
import sys, os, tempfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook
from app import db as appdb
appdb.init_db()

from app.sheet_tools import (propose_fill_series, execute_tool_preview,
                             make_tool_preview, read_grid, propose_sort,
                             propose_calculate, propose_comment,
                             propose_format, propose_copy_range,
                             propose_chart, series_next, propose_fill_custom_list,
                             save_custom_list_from_range, edit_cell,
                             apply_format_direct, set_comment_direct,
                             export_chart_png, cell_detail)

p = tempfile.mktemp(suffix='.xlsx')
wb = Workbook(); ws = wb.active; ws.title = 'Invoices'
ws.append(['Invoice_ID', 'Customer_ID', 'Date', 'Amount', 'Status'])
ws.append(['INV-001', 'C001', '2024-01-01', 11500, 'Paid'])
ws.append(['INV-002', 'C002', '2024-01-02', 9200, 'Pending'])
ws.append(['INV-003', 'C003', '2024-01-03', 12450, 'Paid'])
ws['G2'] = 2; ws['G3'] = 4
wb.save(p)

# 1 fill series: seeds 2,4 in G2:G3 -> G4=6 G5=8
op = propose_fill_series(p, 'Invoices', 'G2:G3', 'G4:G5')
print('fill op:', [v.value for v in op.values])
b = make_tool_preview(p, [op], 'smoke')
r = execute_tool_preview(p, b, b.approval_token)
print('fill exec:', r['success'])
wb2 = load_workbook(p)
assert [wb2['Invoices'][f'G{i}'].value for i in (4, 5)] == [6, 8], 'fill failed'
print('fill OK: G4=6 G5=8')

# 2 custom list
save_custom_list_from_range(p, 'Invoices', 'E2:E4', 'StatusCycle')
op2, lst = propose_fill_custom_list(p, 'Invoices', 'StatusCycle', 'H1:H4')
b2 = make_tool_preview(p, [op2], 'smoke')
execute_tool_preview(p, b2, b2.approval_token)
wb2 = load_workbook(p)
got = [wb2['Invoices'][f'H{i}'].value for i in (1, 2, 3, 4)]
assert got == ['Paid', 'Pending', 'Paid', 'Paid'], got
print('custom list OK:', got)

# 3 sort by Amount desc
op3 = propose_sort(p, 'Invoices', 'Amount', desc=True)
b3 = make_tool_preview(p, [op3], 'smoke')
execute_tool_preview(p, b3, b3.approval_token)
wb2 = load_workbook(p); w = wb2['Invoices']
order = [w.cell(row=i, column=1).value for i in (2, 3, 4)]
assert order == ['INV-003', 'INV-001', 'INV-002'], order
amts = [w.cell(row=i, column=4).value for i in (2, 3, 4)]
assert amts == [12450, 11500, 9200], amts
print('sort OK:', order, amts)

# 4 calculate
op4 = propose_calculate(p, 'Invoices', 'SUM', 'D2:D4', 'D6')
b4 = make_tool_preview(p, [op4], 'smoke')
execute_tool_preview(p, b4, b4.approval_token)
wb2 = load_workbook(p)
assert wb2['Invoices']['D6'].value == '=SUM(D2:D4)'
print('calc OK: D6 =', wb2['Invoices']['D6'].value)

# 5 comment
op5 = propose_comment('Invoices', 'D6', 'total of all three')
b5 = make_tool_preview(p, [op5], 'smoke')
execute_tool_preview(p, b5, b5.approval_token)
wb2 = load_workbook(p)
assert 'total of all three' in (wb2['Invoices']['D6'].comment.text if wb2['Invoices']['D6'].comment else '')
print('comment OK')

# 6 format (color)
op6 = propose_format('Invoices', ['D2', 'D3'], fill='FFD966', bold=True)
b6 = make_tool_preview(p, [op6], 'smoke')
execute_tool_preview(p, b6, b6.approval_token)
wb2 = load_workbook(p)
assert wb2['Invoices']['D2'].fill.start_color.rgb.endswith('FFD966')
assert wb2['Invoices']['D2'].font.b
print('format OK')

# 7 copy range to new sheet (rows were sorted desc: INV-003, INV-001, INV-002)
wb2.create_sheet('Export'); wb2.save(p)
op7 = propose_copy_range(p, 'Invoices', 'A1:D4', 'Export', 'A1')
b7 = make_tool_preview(p, [op7], 'smoke')
execute_tool_preview(p, b7, b7.approval_token)
wb3 = load_workbook(p)
assert wb3['Export']['A1'].value == 'Invoice_ID'
assert wb3['Export']['D4'].value == 9200, wb3['Export']['D4'].value
print('copy OK')

# 8 chart
op8 = propose_chart(p, 'Invoices', 'A2:A4', 'D2:D4', kind='bar', title='Amounts', anchor='F2')
b8 = make_tool_preview(p, [op8], 'smoke')
execute_tool_preview(p, b8, b8.approval_token)
wb4 = load_workbook(p)
charts = getattr(wb4['Invoices'], '_charts', [])
assert charts, 'no chart created'
print('chart OK:', len(charts), 'chart(s)')

# 8b chart PNG export
out = tempfile.mktemp(suffix='.png')
export_chart_png(p, 'Invoices', 0, out)
assert os.path.getsize(out) > 500
print('chart PNG OK:', os.path.getsize(out), 'bytes')

# 9 what-if + direct edit + format toolbar + comment direct
res = edit_cell(p, 'Invoices', 'D2', '9999')
print('edit OK:', res['verified'], 'old->new:', res['old'], '->', res['new'])
try:
    edit_cell(p, 'Invoices', 'D2', '=1+1')
    print('ERROR: formula edit should have been blocked')
except ValueError as e:
    print('formula edit blocked OK')
apply_format_direct(p, 'Invoices', ['D4'], fill='00B050')
set_comment_direct(p, 'Invoices', 'D4', 'checked by Ramesh')
wb5 = load_workbook(p)
assert wb5['Invoices']['D4'].fill.start_color.rgb.endswith('00B050')
print('toolbar format + comment OK')

# 10 grid viewer
g = read_grid(p, 'Invoices')
print('grid: sheets=', g['sheets'], 'cells=', len(g['cells']))
cd = cell_detail(p, 'Invoices', 'D6')
print('cell detail D6:', cd['value'], 'comment:', cd['comment'][:20])

os.unlink(p)
print('ALL SHEET-TOOLS SMOKE TESTS PASSED')
