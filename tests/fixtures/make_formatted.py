"""Creates formatted.xlsx (needs openpyxl): a ballout with styles, formulas, a chart, comments, etc."""
import os
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

wb = Workbook()
ws = wb.active
ws.title = 'Balls & pins'
thin = Side(style='thin', color='FF888888')
box = Border(left=thin, right=thin, top=thin, bottom=thin)
ws['A1'] = 'Ballout rev. C'
ws['A1'].font = Font(size=18, bold=True, color='FFC00000')
ws.merge_cells('A1:E1')
for c, h in enumerate(['Pin', 'X', 'Y', 'Bank', 'Net', 'Voltage', 'Upper', 'Name'], 1):
    cell = ws.cell(3, c, h)
    cell.font = Font(bold=True, color='FFFFFFFF')
    cell.fill = PatternFill('solid', fgColor='FF1F4F86')
    cell.border = box
for i in range(6):
    r = 4 + i
    row = [f'A{i + 1}', i * 0.8, 0, 1 + i // 3, 'OLD' if i == 1 else None, 1.8 if i < 3 else None, f'=UPPER(E{r})', f'IO_{i}']
    for c, v in enumerate(row, 1):
        cell = ws.cell(r, c, v)
        cell.border = box
        if c == 5: cell.fill = PatternFill('solid', fgColor='FFFFF2CC')
        if c == 6: cell.number_format = '0.00" V"'
ws['A4'].comment = Comment('corner ball', 'me')
ws.column_dimensions['A'].width = 24
ws.freeze_panes = 'A4'
ws.auto_filter.ref = 'A3:H9'
ws.conditional_formatting.add('F4:F9', CellIsRule(operator='greaterThan', formula=['3'], font=Font(color='FFFF0000')))
dv = DataValidation(type='list', formula1='"1,2,3"'); dv.add('D4:D9'); ws.add_data_validation(dv)
s2 = wb.create_sheet('Summary')
s2['A1'] = 'Nets'; s2['B1'] = "=COUNTA('Balls & pins'!E4:E9)"
s2['B1'].font = Font(italic=True)
ch = BarChart(); ch.add_data(Reference(ws, min_col=2, min_row=3, max_row=9), titles_from_data=True); s2.add_chart(ch, 'D2')
wb.save(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'formatted.xlsx'))
