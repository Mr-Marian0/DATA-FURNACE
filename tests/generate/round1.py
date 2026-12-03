"""Round 1 test workbooks for DataFurnace (step 1 of 3: round1.py, password.py, derive.js).
Needs: pip install openpyxl
Writes tests/files/round1/*.xlsx and expect.json (the right answer for each file)."""
import sys, os, json, datetime as dt, random
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'files', 'round1')
os.makedirs(OUT, exist_ok=True)
random.seed(7)
EXP = {}
REGIONS = ['Manila', 'Cebu City', 'Davao City', 'Iloilo', 'Baguio']
NAMES = ['Ana Cruz', 'Ben Reyes', 'Carla Santos', 'Dan Lim', 'Ella Tan', 'Fe Garcia', 'Gino Ramos', 'Hana Uy']

def save(wb, name, **exp):
    wb.save(os.path.join(OUT, name)); EXP[name] = exp

def people(n=20):
    rows = []
    for i in range(n):
        rows.append([f'{NAMES[i % 8]} {i}', random.choice(['Male', 'Female']), random.randint(18, 70),
                     random.choice(REGIONS), round(random.uniform(1000, 50000), 2)])
    return rows
HDR = ['Name', 'Sex', 'Age', 'City', 'Amount']

# 01 plain
wb = Workbook(); ws = wb.active; ws.title = 'Data'
ws.append(HDR); [ws.append(r) for r in people(20)]
save(wb, '01_plain.xlsx', tables=1, headers=HDR, rows=20, types={'Age': 'number', 'Amount': 'number', 'City': 'text'})

# 02 title, logo text, report date, total row, signatures
wb = Workbook(); ws = wb.active; ws.title = 'Report'
ws['A1'] = 'REPUBLIC OF THE PHILIPPINES'; ws.merge_cells('A1:E1')
ws['A2'] = 'Department of Social Welfare - Region VII'; ws.merge_cells('A2:E2')
ws['A3'] = 'MASTERLIST OF BENEFICIARIES CY 2026'; ws.merge_cells('A3:E3')
ws['A4'] = 'As of December 3, 2026'
ws.append([]); ws.append(HDR)
data = people(15); [ws.append(r) for r in data]
ws.append(['TOTAL', None, None, None, f'=SUM(E7:E21)'])
ws['E22'].value = sum(r[4] for r in data)  # cached-ish literal
ws.append([]); ws.append(['Prepared by:', None, 'Noted by:'])
ws.append(['Juan Dela Cruz', None, 'Maria Clara'])
ws.append(['Social Worker II', None, 'Regional Director'])
save(wb, '02_titles_totals_signatures.xlsx', tables=1, headers=HDR, rows=15)

# 03 two-row merged group header
wb = Workbook(); ws = wb.active; ws.title = 'Quarterly'
ws.append(['Region', 'Q1', None, None, 'Q2', None, None])
ws.merge_cells('B1:D1'); ws.merge_cells('E1:G1'); ws.merge_cells('A1:A2')
ws.append([None, 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'])
for r in REGIONS: ws.append([r] + [random.randint(100, 900) for _ in range(6)])
save(wb, '03_merged_group_header.xlsx', tables=1, rows=5,
     headers=['Region', 'Q1 – Jan', 'Q1 – Feb', 'Q1 – Mar', 'Q2 – Apr', 'Q2 – May', 'Q2 – Jun'])

# 04 vertically merged category cells
wb = Workbook(); ws = wb.active
ws.append(['Province', 'Municipality', 'Households'])
r = 2
for prov, towns in [('Cebu', ['Talisay', 'Mandaue', 'Lapu-Lapu']), ('Bohol', ['Tagbilaran', 'Panglao'])]:
    ws.cell(r, 1, prov); ws.merge_cells(start_row=r, start_column=1, end_row=r + len(towns) - 1, end_column=1)
    for t in towns: ws.cell(r, 2, t); ws.cell(r, 3, random.randint(100, 999)); r += 1
save(wb, '04_vertical_merged_category.xlsx', tables=1, rows=5, headers=['Province', 'Municipality', 'Households'],
     col_values={'Province': ['Cebu', 'Cebu', 'Cebu', 'Bohol', 'Bohol']})

# 05 no header, numbers only
wb = Workbook(); ws = wb.active
for i in range(10): ws.append([i + 1, random.randint(1, 100), random.random()])
save(wb, '05_no_header_numbers.xlsx', tables=1, rows=10, hasHeader=False)

# 06 two tables stacked, separated by 2 blank rows
wb = Workbook(); ws = wb.active
ws.append(['Item', 'Qty', 'Price']); [ws.append([f'Item {i}', i, i * 10.5]) for i in range(1, 6)]
ws.append([]); ws.append([])
ws.append(['Supplier', 'City', 'Rating']); [ws.append([f'Sup {i}', REGIONS[i], i]) for i in range(4)]
save(wb, '06_two_tables_stacked.xlsx', tables=2, rows_each=[5, 4])

# 07 two tables side by side
wb = Workbook(); ws = wb.active
ws.append(['Item', 'Qty', None, 'Supplier', 'Rating'])
for i in range(1, 6): ws.append([f'Item {i}', i, None, f'Sup {i}', i % 5])
save(wb, '07_two_tables_side_by_side.xlsx', tables=1, rows=5,
     note='Same rows on both sides of an empty column: kept as ONE table on purpose (it could be a spacer column)')

# 08 many sheets: data, hidden, empty, title-only, very hidden
wb = Workbook(); ws = wb.active; ws.title = 'Sales'
ws.append(['Month', 'Sales']); [ws.append([m, random.randint(1, 99)]) for m in ['Jan', 'Feb', 'Mar', 'Apr']]
h = wb.create_sheet('Lookup'); h.append(['Code', 'Label']); [h.append([i, f'L{i}']) for i in range(3)]; h.sheet_state = 'hidden'
wb.create_sheet('Empty')
t = wb.create_sheet('Cover'); t['A1'] = 'Annual Sales Workbook - confidential - prepared for the board'
e = wb.create_sheet('Expenses'); e.append(['Category', 'Cost']); [e.append([c, random.randint(5, 50)]) for c in ['Rent', 'Food', 'Power']]
save(wb, '08_multi_sheet_hidden_empty.xlsx', tables=2, table_sheets=['Sales', 'Expenses'])

# 09 date formats galore
wb = Workbook(); ws = wb.active
ws.append(['Real date', 'Text ISO', 'Text US', 'Text long', 'Serial no fmt', 'Date time', 'Value'])
base = dt.datetime(2026, 1, 1)
for i in range(12):
    d = base + dt.timedelta(days=30 * i)
    ws.append([d.date(), d.strftime('%Y-%m-%d'), d.strftime('%m/%d/%Y'), d.strftime('%B %d, %Y'),
               (d - dt.datetime(1899, 12, 30)).days, d + dt.timedelta(hours=9, minutes=30), i * 3])
save(wb, '09_dates_many_formats.xlsx', tables=1, rows=12,
     types={'Real date': 'date', 'Text ISO': 'date', 'Text US': 'date', 'Text long': 'date', 'Date time': 'date', 'Value': 'number'})

# 10 numbers stored as text / currency / negatives / percent
wb = Workbook(); ws = wb.active
ws.append(['Program', 'Budget', 'Spent', 'Variance', 'Utilization', 'EU amount'])
for i, p in enumerate(['Feeding', 'Housing', 'Health', 'Education']):
    ws.append([p, f'₱{(i + 1) * 125000:,.2f}', f'PHP {(i + 1) * 100000:,}', f'({(i + 1) * 2500:,})', f'{60 + i * 10}%', f'{(i + 1) * 1234},56'])
save(wb, '10_numbers_as_text.xlsx', tables=1, rows=4,
     types={'Budget': 'number', 'Spent': 'number', 'Variance': 'number', 'Utilization': 'number', 'EU amount': 'number'},
     sums={'Budget': 1250000, 'Spent': 1000000, 'Variance': -25000})

# 11 real number formats: currency, percent, accounting, thousands
wb = Workbook(); ws = wb.active
ws.append(['Branch', 'Revenue', 'Margin', 'Accounting'])
for i, b in enumerate(REGIONS):
    ws.append([b, 10000 * (i + 1), 0.1 * (i + 1), 0 if i == 2 else -500 * i])
    ws.cell(i + 2, 2).number_format = '"₱"#,##0.00'; ws.cell(i + 2, 3).number_format = '0.0%'
    ws.cell(i + 2, 4).number_format = '_(* #,##0_);_(* (#,##0);_(* "-"??_);_(@_)'
save(wb, '11_cell_number_formats.xlsx', tables=1, rows=5, roles={'Margin': 'percent'}, sums={'Revenue': 150000})

# 12 mixed types, errors, booleans
wb = Workbook(); ws = wb.active
ws.append(['ID', 'Score', 'Passed', 'Remarks'])
vals = [95, 'N/A', 88, '#DIV/0!', 70, None, 'absent', 60]
for i, v in enumerate(vals): ws.append([i + 1, v, i % 2 == 0, 'ok' if i % 3 else 'check'])
ws['B5'] = '=1/0'  # real error formula
save(wb, '12_mixed_errors_booleans.xlsx', tables=1, rows=8)

# 13 formulas without cached values (generated by a script, never opened in Excel)
wb = Workbook(); ws = wb.active
ws.append(['Item', 'Qty', 'Price', 'Line total'])
for i in range(1, 7): ws.append([f'Part {i}', i, 12.5 * i, f'=B{i + 1}*C{i + 1}'])
save(wb, '13_formulas_no_cached_values.xlsx', tables=1, rows=6, types={'Line total': 'number'},
     note='Formulas written by a script (no saved results)')

# 14 data far from A1
wb = Workbook(); ws = wb.active
for i, h in enumerate(HDR): ws.cell(50, 10 + i, h)
for r, row in enumerate(people(8)):
    for c, v in enumerate(row): ws.cell(51 + r, 10 + c, v)
save(wb, '14_offset_J50.xlsx', tables=1, rows=8, headers=HDR, headerRow=50)

# 15 unicode / emoji / line breaks in headers
wb = Workbook(); ws = wb.active
hdr = ['Pangalan\n(Buong pangalan)', '城市', 'المبلغ', 'Rating ⭐', 'Edad']
ws.append(hdr)
for i in range(6): ws.append([f'Tao {i}', random.choice(['北京', '上海']), i * 100, '⭐' * (i % 5 + 1), 20 + i])
save(wb, '15_unicode_headers.xlsx', tables=1, rows=6)

# 16 duplicate / blank / numeric (year) headers
wb = Workbook(); ws = wb.active
ws.append(['Indicator', 2022, 2023, 2024, 2025])
for k in ['Enrolment', 'Dropouts', 'Graduates', 'Teachers']: ws.append([k] + [random.randint(100, 5000) for _ in range(4)])
save(wb, '16_year_headers.xlsx', tables=1, rows=4, headers=['Indicator', '2022', '2023', '2024', '2025'],
     note='Header row is mostly numbers (years)')

wb = Workbook(); ws = wb.active
ws.append(['Name', 'Amount', None, 'Amount', 'Name'])
for i in range(5): ws.append([f'N{i}', i, f'x{i}', i * 2, f'M{i}'])
save(wb, '17_duplicate_blank_headers.xlsx', tables=1, rows=5)

# 18 single blank rows inside data, and a 3-blank gap inside data
wb = Workbook(); ws = wb.active
ws.append(HDR)
for i, row in enumerate(people(12)):
    ws.append(row)
    if i == 3: ws.append([])
save(wb, '18_single_blank_rows_in_data.xlsx', tables=1, rows=12)
wb = Workbook(); ws = wb.active
ws.append(HDR)
rows = people(12)
for row in rows[:6]: ws.append(row)
ws.append([]); ws.append([]); ws.append([])
for row in rows[6:]: ws.append(row)
save(wb, '19_big_gap_inside_data.xlsx', tables=1, rows=12,
     note='Same table broken by 3 blank rows (continues with no header)')

# 20 single column / single row / header only / empty / title only
wb = Workbook(); ws = wb.active; ws.append(['Barangay']); [ws.append([b]) for b in ['Lahug', 'Mabolo', 'Lahug', 'Guadalupe', 'Lahug']]
save(wb, '20_single_column.xlsx', tables=1, rows=5)
wb = Workbook(); ws = wb.active; ws.append(HDR); ws.append(people(1)[0])
save(wb, '21_single_data_row.xlsx', tables=1, rows=1)
wb = Workbook(); ws = wb.active; ws.append(HDR)
save(wb, '22_header_only.xlsx', tables=0, expect_error=True)
wb = Workbook(); save(wb, '23_empty_workbook.xlsx', tables=0, expect_error=True)
wb = Workbook(); ws = wb.active; ws['A1'] = 'Nothing to see here'; ws['A3'] = 'Instructions: fill in the form below'
save(wb, '24_title_only.xlsx', tables=0, expect_error=True)

# 25 cross-tab with grand total row and column
wb = Workbook(); ws = wb.active
ws.append(['Region', 'Jan', 'Feb', 'Mar', 'Grand Total'])
tot = [0, 0, 0, 0]
for r in REGIONS:
    v = [random.randint(10, 99) for _ in range(3)]; ws.append([r] + v + [sum(v)])
    for k in range(3): tot[k] += v[k]
    tot[3] += sum(v)
ws.append(['Grand Total'] + tot)
save(wb, '25_crosstab_grand_totals.xlsx', tables=1, rows=5)

# 26 transposed (headers down column A)
wb = Workbook(); ws = wb.active
for label, vals in [('Name', NAMES[:5]), ('Age', [30, 41, 25, 36, 52]), ('City', REGIONS)]: ws.append([label] + list(vals))
save(wb, '26_transposed.xlsx', tables=1, rows=5, note='Headers run down column A instead of across row 1')

# 27 typos, stray spaces, case
wb = Workbook(); ws = wb.active
ws.append(['  Nmae ', 'Gender', 'Muncipality', 'Ammount'])
for i in range(12):
    ws.append([NAMES[i % 8] + '  ', random.choice(['Male', 'male', 'MALE', 'Femal', 'F', 'Female ']),
               random.choice(['Talisay', 'Talisy', 'Mandaue', 'Mandue', 'Mandaue City']), 100 + i])
save(wb, '27_typos_spaces_case.xlsx', tables=1, rows=12)

# 28 Excel Table object with totals row, hidden rows & columns, autofilter
wb = Workbook(); ws = wb.active
ws.append(HDR); [ws.append(r) for r in people(10)]
ws.append(['Total', None, None, None, '=SUBTOTAL(109,Table1[Amount])'])
tab = Table(displayName='Table1', ref='A1:E12', totalsRowCount=1)
tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium9', showRowStripes=True)
ws.add_table(tab); ws.row_dimensions[4].hidden = True; ws.column_dimensions['B'].hidden = True
save(wb, '28_table_object_hidden_rows.xlsx', tables=1, rows=10, headers=HDR)

# 29 rich text + hyperlinks + comments-ish long text
wb = Workbook(); ws = wb.active
ws.append(['Project', 'Link', 'Description', 'Cost'])
for i in range(5):
    ws.cell(i + 2, 1, CellRichText([TextBlock(InlineFont(b=True), 'Proj '), f'{i}']))
    c = ws.cell(i + 2, 2, f'site {i}'); c.hyperlink = f'https://example.com/{i}'
    ws.cell(i + 2, 3, 'A very long description of the project that goes on and on ' * 4)
    ws.cell(i + 2, 4, 1000 * i)
save(wb, '29_richtext_hyperlinks_longtext.xlsx', tables=1, rows=5, col_values={'Project': ['Proj 0', 'Proj 1', 'Proj 2', 'Proj 3', 'Proj 4']})

# 30 subtotal rows per group (outline)
wb = Workbook(); ws = wb.active
ws.append(['Office', 'Staff', 'Salary'])
for off in ['HR', 'IT']:
    s = 0
    for i in range(3): v = 20000 + i * 1000; s += v; ws.append([off, f'{off} staff {i}', v])
    ws.append([f'{off} Subtotal', None, s])
ws.append(['Grand Total', None, 2 * 63000])
save(wb, '30_group_subtotals.xlsx', tables=1, rows=6, sums={'Salary': 126000})

# 31 section label rows
wb = Workbook(); ws = wb.active
ws.append(['Name', 'Age', 'Amount'])
for sec in ['DISTRICT 1', 'DISTRICT 2']:
    ws.append([sec]);
    for i in range(3): ws.append([f'{sec} p{i}', 30 + i, 100])
save(wb, '31_section_label_rows.xlsx', tables=1, rows=6, headers=['Section', 'Name', 'Age', 'Amount'])

# 32 whole-row merged title across many columns + styled empty cells far away
wb = Workbook(); ws = wb.active
ws['A1'] = 'BIG TITLE'; ws.merge_cells('A1:Z1')
ws.append([]); ws.append(HDR); [ws.append(r) for r in people(5)]
ws['AZ5000'].fill = PatternFill('solid', fgColor='FFFF00')  # styled but empty
save(wb, '32_wide_merge_styled_empty.xlsx', tables=1, rows=5, headers=HDR)

# 33 one blank row between title and header (no 2-row gap)
wb = Workbook(); ws = wb.active
ws['A1'] = 'Inventory Report'; ws['A2'] = 'Generated 2026-12-01'
ws.append([]); ws.append(['SKU', 'Product', 'Stock', 'Reorder level'])
for i in range(8): ws.append([f'SKU-{1000 + i}', f'Product {i}', random.randint(0, 50), 10])
save(wb, '33_title_single_blank_header.xlsx', tables=1, rows=8, headers=['SKU', 'Product', 'Stock', 'Reorder level'])

# 34 times and durations
wb = Workbook(); ws = wb.active
ws.append(['Task', 'Start time', 'Duration'])
for i in range(5):
    ws.append([f'T{i}', dt.time(8 + i, 15), dt.timedelta(hours=i, minutes=30)])
save(wb, '34_times_durations.xlsx', tables=1, rows=5)

# 35 ID-like numeric columns, phone numbers, zip codes with leading zeros
wb = Workbook(); ws = wb.active
ws.append(['Employee No', 'Zip', 'Phone', 'Salary'])
for i in range(6): ws.append([2023000 + i, '0' + str(1000 + i), '09171234' + str(100 + i), 25000 + i * 500])
save(wb, '35_id_numbers.xlsx', tables=1, rows=6, roles_not={'Employee No': 'measure'})

# 36 big: 60k rows x 12 cols. Too big for the repo, so tests/run.js builds it in memory.
EXP['36_big_60k_rows.xlsx'] = dict(tables=1, rows=60000, build='big60k')

# 37 wide: 350 columns
wb = Workbook(); ws = wb.active
ws.append(['Name'] + [f'Q{k}' for k in range(1, 350)])
for i in range(20): ws.append([f'R{i}'] + [random.randint(1, 5) for _ in range(349)])
save(wb, '37_wide_350_cols.xlsx', tables=1, rows=20)

# 38 header row with merged cells horizontally (single-row header that spans 2 cols)
wb = Workbook(); ws = wb.active
ws.append(['Name', 'Address', None, 'Contact'])
ws.merge_cells('B1:C1')
for i in range(5): ws.append([f'P{i}', f'{i} Rizal St', 'Cebu', f'0917{i}'])
save(wb, '38_header_merge_spans_two_cols.xlsx', tables=1, rows=5)

# 39 form-style (label: value pairs) not a table
wb = Workbook(); ws = wb.active
for k, v in [('Name:', 'Juan'), ('Age:', 34), ('Address:', 'Cebu'), ('Date filed:', dt.date(2026, 3, 1))]: ws.append([k, v])
save(wb, '39_form_label_value.xlsx', note='Key–value form, not a table (any graceful result is fine)')

# 40 long text sheet with header row of sentences (survey responses)
wb = Workbook(); ws = wb.active
ws.append(['Timestamp', 'How satisfied are you with the services provided by the office this year?', 'Any comments or suggestions for improvement?'])
for i in range(10): ws.append([dt.datetime(2026, 5, 1, 8, i), random.choice(['Very satisfied', 'Satisfied', 'Neutral']), 'Faster processing please' if i % 2 else None])
save(wb, '40_survey_long_headers.xlsx', tables=1, rows=10,
     note='Google-Forms-style export: question text as column names')

# made by password.py
EXP['50_password_protected.xlsx'] = dict(expect_error=True, error_like='password')

with open(os.path.join(OUT, 'expect.json'), 'w', encoding='utf-8') as f:
    json.dump(EXP, f, ensure_ascii=False, indent=1)
print(len(EXP), 'workbooks')
