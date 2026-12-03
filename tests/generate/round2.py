"""Round 2 test workbooks: different patterns from round 1 (Excel Subtotal/PivotTable exports,
paged printouts, date headers, formulas, units, ...). Run derive.js afterwards.
Needs: pip install openpyxl
Writes tests/files/round2/* and expect.json."""
import sys, os, json, datetime as dt, random
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'files', 'round2')
os.makedirs(OUT, exist_ok=True)
random.seed(11)
EXP = {}
TOWNS = ['Talisay', 'Mandaue', 'Lapu-Lapu', 'Danao', 'Carcar']

def save(wb, name, **exp):
    wb.save(os.path.join(OUT, name)); EXP[name] = exp

def text(name, content, enc='utf-8', **exp):
    with open(os.path.join(OUT, name), 'wb') as f: f.write(content.encode(enc))
    EXP[name] = exp

# 01 Excel Data > Subtotal output: several numeric columns, "X Total" rows, "Grand Total"
wb = Workbook(); ws = wb.active
ws.append(['Province', 'Municipality', 'Male', 'Female', 'Budget'])
tm = tf = tb = 0
for prov, towns in [('Cebu', TOWNS[:3]), ('Bohol', ['Tagbilaran', 'Panglao'])]:
    sm = sf = sb = 0
    for t in towns:
        m, f, b = random.randint(50, 300), random.randint(50, 300), random.randint(10, 90) * 1000
        ws.append([prov, t, m, f, b]); sm += m; sf += f; sb += b
    ws.append([f'{prov} Total', None, sm, sf, sb]); tm += sm; tf += sf; tb += sb
ws.append(['Grand Total', None, tm, tf, tb])
save(wb, '01_excel_subtotal_feature.xlsx', tables=1, rows=5, sums={'Male': tm, 'Female': tf, 'Budget': tb})

# 02 PivotTable copy-paste export
wb = Workbook(); ws = wb.active
ws.append(['Row Labels', 'Sum of Amount', 'Count of Name'])
for t in TOWNS: ws.append([t, random.randint(1, 9) * 1000, random.randint(1, 20)])
ws.append(['(blank)', None, None]); ws.append(['Grand Total', 99999, 99])
save(wb, '02_pivot_table_export.xlsx', tables=1, rows=5, note='Grand Total and the empty (blank) row are left out')

# 03 header row made of real month dates (formatted mmm-yy)
wb = Workbook(); ws = wb.active
ws.append(['Program'] + [dt.date(2026, m, 1) for m in range(1, 7)])
for c in range(2, 8): ws.cell(1, c).number_format = 'mmm-yy'
for p in ['Feeding', 'Housing', 'Health', 'Scholarship']: ws.append([p] + [random.randint(10, 99) for _ in range(6)])
save(wb, '03_date_cells_as_headers.xlsx', tables=1, rows=4, header_count=7, hasHeader=True,
     note='Header row is dates (Jan-26, Feb-26 ...)')

# 04 year headers under a merged group header (Actual 2024/2025, Target 2024/2025)
wb = Workbook(); ws = wb.active
ws.append(['Indicator', 'Actual', None, 'Target', None]); ws.merge_cells('B1:C1'); ws.merge_cells('D1:E1'); ws.merge_cells('A1:A2')
ws.append([None, 2024, 2025, 2024, 2025])
for k in ['Enrolment', 'Completion', 'Teachers']: ws.append([k] + [random.randint(100, 900) for _ in range(4)])
save(wb, '04_years_under_group_header.xlsx', tables=1, rows=3,
     headers=['Indicator', 'Actual – 2024', 'Actual – 2025', 'Target – 2024', 'Target – 2025'])

# 05 formulas: cross-sheet, IF, ROUND, concatenation, percent, date result, VLOOKUP (unsupported), circular
wb = Workbook(); ws = wb.active; ws.title = 'Payroll'
rates = wb.create_sheet('Rates'); rates['A1'] = 'Rate'; rates['B1'] = 0.12
ws.append(['Employee', 'Basic', 'Tax', 'Net', 'Band', 'Code', 'Pay date', 'Lookup', 'Loop'])
for i in range(2, 8):
    ws.append([f'Emp {i}', 15000 + i * 1000, f"=ROUND(B{i}*Rates!$B$1,2)", f'=B{i}-C{i}', f'=IF(B{i}>18000,"High","Low")',
               f'="E-"&B{i}', f'=46030+{i}', f'=VLOOKUP(A{i},Rates!A:B,2,FALSE)', f'=I{i}+1'])
    ws.cell(i, 7).number_format = 'yyyy-mm-dd'
save(wb, '05_formulas_mixed_no_cache.xlsx', tables=1, rows=6,
     types={'Tax': 'number', 'Net': 'number', 'Band': 'text', 'Pay date': 'date'},
     sums={'Tax': round(sum(round((15000 + i * 1000) * 0.12, 2) for i in range(2, 8)), 2),
           'Net': sum((15000 + i * 1000) - round((15000 + i * 1000) * 0.12, 2) for i in range(2, 8))},
     notes_like=['formula result', 'could not be worked out'])

# 06 three side-by-side tables of different heights, each with its own title
wb = Workbook(); ws = wb.active
ws['A1'] = 'Sales'; ws['D1'] = 'Staff'; ws['H1'] = 'Stock'
ws.append(['Month', 'Sales', None, 'Name', 'Role', None, None, 'Item', 'Qty'])
for i in range(6): ws.cell(3 + i, 1, ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'][i]); ws.cell(3 + i, 2, random.randint(1, 99))
for i in range(3): ws.cell(3 + i, 4, f'P{i}'); ws.cell(3 + i, 5, 'Clerk')
for i in range(4): ws.cell(3 + i, 8, f'Item {i}'); ws.cell(3 + i, 9, i * 5)
save(wb, '06_three_side_by_side_titled.xlsx', tables=3, rows_each=[6, 3, 4])

# 07 single table with an empty spacer column (known trade-off)
wb = Workbook(); ws = wb.active
ws.append(['Name', 'Age', None, 'City', 'Amount'])
for i in range(6): ws.append([f'N{i}', 20 + i, None, TOWNS[i % 5], 100 * i])
save(wb, '07_spacer_column_one_table.xlsx', tables=1, rows=6, note='One table with an empty spacer column')

# 08 page-by-page printout: repeated header + "Page x of y" footer, blank rows between pages
wb = Workbook(); ws = wb.active
for page in range(3):
    ws.append(['Name', 'Barangay', 'Amount'])
    for i in range(5): ws.append([f'Person {page * 5 + i}', random.choice(TOWNS), 1000])
    ws.append([f'Page {page + 1} of 3']); ws.append([]); ws.append([])
save(wb, '08_paged_printout.xlsx', tables=1, rows=15, sums={'Amount': 15000})

# 09 category written only on the first row of each group (no merge)
wb = Workbook(); ws = wb.active
ws.append(['Department', 'Employee', 'Salary'])
for d in ['HR', 'IT', 'Finance']:
    for i in range(3): ws.append([d if i == 0 else None, f'{d} person {i}', 20000])
save(wb, '09_fill_down_blanks.xlsx', tables=1, rows=9, note='Department blank under its first row (fill-down style)')

# 10 vertically merged NUMBER cells (one budget shared by a group)
wb = Workbook(); ws = wb.active
ws.append(['Project', 'Activity', 'Budget'])
r = 2
for p, acts, b in [('Water', ['Survey', 'Dig', 'Pipe'], 300000), ('Road', ['Plan', 'Pave'], 500000)]:
    ws.cell(r, 1, p); ws.cell(r, 3, b)
    ws.merge_cells(start_row=r, start_column=1, end_row=r + len(acts) - 1, end_column=1)
    ws.merge_cells(start_row=r, start_column=3, end_row=r + len(acts) - 1, end_column=3)
    for a in acts: ws.cell(r, 2, a); r += 1
save(wb, '10_merged_number_cells.xlsx', tables=1, rows=5, sums={'Budget': 800000},
     note='A merged number shared by several rows must not be counted once per row')

# 11 summary rows: Average / Count / Min / Max at the bottom
wb = Workbook(); ws = wb.active
ws.append(['Student', 'Score'])
sc = [random.randint(70, 99) for _ in range(8)]
for i, s in enumerate(sc): ws.append([f'S{i}', s])
ws.append(['Average', sum(sc) / 8]); ws.append(['Highest', max(sc)]); ws.append(['Lowest', min(sc)]); ws.append(['Count', 8])
save(wb, '11_average_min_max_rows.xlsx', tables=1, rows=8)

# 12 numbers with units and shorthand
wb = Workbook(); ws = wb.active
ws.append(['Item', 'Weight', 'Pieces', 'Value'])
for i in range(1, 6): ws.append([f'Item {i}', f'{i * 2} kg', f'{i} pcs', f'{i * 1.5}M'])
save(wb, '12_numbers_with_units.xlsx', tables=1, rows=5,
     types={'Weight': 'number', 'Pieces': 'number', 'Value': 'number'}, sums={'Weight': 30, 'Pieces': 15, 'Value': 22.5e6})

# 13 accounting exports: trailing minus (SAP), DR/CR, space thousands
wb = Workbook(); ws = wb.active
ws.append(['Account', 'Amount', 'Balance', 'Euro style'])
rows = [('Cash', '1,200.00-', '5,000.00 CR', '1 234,50'), ('Bank', '300.00', '2,000.00 DR', '2 000,00'),
        ('AR', '50.00-', '100.00 CR', '750,25')]
for r_ in rows: ws.append(list(r_))
save(wb, '13_accounting_signs.xlsx', tables=1, rows=3, types={'Amount': 'number', 'Euro style': 'number'},
     sums={'Amount': -950, 'Euro style': 3984.75})

# 14 Filipino / text month dates and dd/mm/yyyy with day > 12
wb = Workbook(); ws = wb.active
ws.append(['Petsa', 'Date (day first)', 'Halaga'])
fil = ['Enero', 'Pebrero', 'Marso', 'Abril', 'Mayo', 'Hunyo']
for i in range(6): ws.append([f'{fil[i]} {i + 5}, 2026', f'{13 + i}/{i + 1:02d}/2026', i * 10])
save(wb, '14_filipino_and_dayfirst_dates.xlsx', tables=1, rows=6, types={'Petsa': 'date', 'Date (day first)': 'date'})

# 15 checkbox exports and ✓ marks
wb = Workbook(); ws = wb.active
ws.append(['Name', 'Attended', 'Paid', 'With ID'])
for i in range(8): ws.append([f'P{i}', i % 3 != 0, '✓' if i % 2 else None, 'TRUE' if i % 4 else 'FALSE'])
save(wb, '15_checkboxes_ticks.xlsx', tables=1, rows=8, roles={'Attended': 'boolean', 'With ID': 'boolean'})

# 16 three-level merged header
wb = Workbook(); ws = wb.active
ws.append(['Area', '2026', None, None, None]); ws.merge_cells('B1:E1')
ws.append([None, 'Q1', None, 'Q2', None]); ws.merge_cells('B2:C2'); ws.merge_cells('D2:E2')
ws.append([None, 'Male', 'Female', 'Male', 'Female'])
ws.merge_cells('A1:A3')
for t in TOWNS: ws.append([t] + [random.randint(1, 50) for _ in range(4)])
save(wb, '16_three_level_header.xlsx', tables=1, rows=5, header_count=5)

# 17 row-number column + remarks column + legend block on the right
wb = Workbook(); ws = wb.active
ws.append(['No.', 'Name', 'Status', 'Remarks', None, 'Legend'])
for i in range(1, 9): ws.append([i, f'Name {i}', random.choice(['A', 'P', 'R']), 'ok' if i % 2 else None])
ws['F2'] = 'A = Approved'; ws['F3'] = 'P = Pending'; ws['F4'] = 'R = Rejected'
save(wb, '17_rownumbers_and_legend.xlsx', main_rows=8, note='Legend block beside the table')

# 18 twenty sheets, odd names
wb = Workbook(); wb.remove(wb.active)
for k in range(20):
    s = wb.create_sheet(f"Brgy {k} - Q'1 (2026)"[:31])
    s.append(['Item', 'Amount']); [s.append([f'x{j}', j]) for j in range(3)]
save(wb, '18_twenty_sheets_odd_names.xlsx', tables=20)

# 19 chart sheet + data sheet
wb = Workbook(); ws = wb.active; ws.title = 'Data'
ws.append(['Town', 'Cases']); [ws.append([t, random.randint(1, 50)]) for t in TOWNS]
cs = wb.create_chartsheet('Chart'); ch = BarChart(); ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=6), titles_from_data=True); cs.add_chart(ch)
save(wb, '19_chartsheet.xlsx', tables=1, rows=5)

# 20 huge text cell + header row with blank first row and blank first column
wb = Workbook(); ws = wb.active
ws['B3'] = 'Code'; ws['C3'] = 'Narrative'; ws['D3'] = 'Cost'
for i in range(4): ws.cell(4 + i, 2, f'C{i}'); ws.cell(4 + i, 3, 'word ' * 6000); ws.cell(4 + i, 4, i)
save(wb, '20_huge_text_cells.xlsx', tables=1, rows=4)

# 21 dates as numbers in "Date" column (no format) and yyyymmdd ints
wb = Workbook(); ws = wb.active
ws.append(['Date', 'Posted', 'Amount'])
for i in range(5): ws.append([46000 + i * 7, int((dt.date(2026, 2, 1) + dt.timedelta(days=i)).strftime('%Y%m%d')), 10])
save(wb, '21_dates_as_plain_numbers.xlsx', tables=1, rows=5, types={'Date': 'date', 'Posted': 'date'})

# 22 two header rows without merge: names + units
wb = Workbook(); ws = wb.active
ws.append(['Item', 'Weight', 'Price']); ws.append([None, '(kg)', '(PHP)'])
for i in range(5): ws.append([f'I{i}', i + 0.5, i * 100])
save(wb, '22_units_row_under_header.xlsx', tables=1, rows=5)

# 23 percent mixes
wb = Workbook(); ws = wb.active
ws.append(['Site', 'Coverage'])
for i, v in enumerate(['45.5 %', '0.62', '80%', '0.9', '100%']): ws.append([f'S{i}', v])
save(wb, '23_percent_mixed_forms.xlsx', tables=1, rows=5, types={'Coverage': 'number'})

# ---- text files ----
text('30_pipe_delimited.txt', 'Name|Town|Amount\nAna|Talisay|100\nBen|Danao|200\nCe|Carcar|300\n', tables=1, rows=3, headers=['Name', 'Town', 'Amount'])
text('31_tab_delimited.txt', 'Name\tTown\tAmount\nAna\tTalisay\t100\nBen\tDanao\t200\n', tables=1, rows=2, headers=['Name', 'Town', 'Amount'])
text('32_utf16_unicode_text.txt', '﻿Pangalan\tBayan\tHalaga\nJosé\tParañaque\t100\nNiño\tBiñan\t200\n', enc='utf-16-le',
     tables=1, rows=2, headers=['Pangalan', 'Bayan', 'Halaga'], note="Excel 'Unicode Text' save")
text('33_report_csv_with_titles.csv', 'Monthly Report\nGenerated: 2026-12-01\n\nName,Town,Amount\nAna,Talisay,100\nBen,Danao,200\nCe,Carcar,300\nTOTAL,,600\n',
     tables=1, rows=3, headers=['Name', 'Town', 'Amount'], sums={'Amount': 600})
text('34_eu_csv_dates_negatives.csv', 'Datum;Betrag;Menge\n05.01.2026;-1.234,50;3\n12.02.2026;2.000,00;4\n28.03.2026;750,25;5\n',
     tables=1, rows=3, types={'Datum': 'date', 'Betrag': 'number'}, sums={'Betrag': 1515.75})
text('35_us_ambiguous_thousands.csv', 'Item,Qty\nA,"1,234"\nB,"2,000"\nC,"15,500"\n', tables=1, rows=3, sums={'Qty': 18734})
text('36_csv_ragged_rows.csv', 'Name,Town,Amount\nAna,Talisay,100,extra\nBen,Danao\nCe,Carcar,300\n', tables=1, rows=3)
text('37_csv_only_header.csv', 'Name,Town,Amount\n', expect_error=True)
text('38_json_renamed.csv', '{"rows":[{"name":"Ana","amount":1},{"name":"Ben","amount":2}]}', note='JSON with a .csv name')
text('39_crlf_mac_cr_endings.csv', 'Name,Amount\rAna,1\rBen,2\rCe,3\r', tables=1, rows=3, note='Old Mac line endings (CR only)')

json.dump(EXP, open(os.path.join(OUT, 'expect.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print(len(EXP))
