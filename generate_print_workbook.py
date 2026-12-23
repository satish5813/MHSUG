import json
from datetime import date
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.page import PageMargins

ROOT = Path(r'D:\MHS_CERt_PATH_UG')
DATA = ROOT / 'branches.json'
OUT = ROOT / 'KLEF_UG_All_Departments_Career_Pathways_A3.xlsx'
AS_OF = date(2026, 12, 22)

branches = json.loads(DATA.read_text(encoding='utf-8'))

navy = '1F2937'
red = 'C8102E'
light = 'F5F6F8'
line = 'D1D5DB'
white = 'FFFFFF'

thin = Side(style='thin', color=line)
border = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()
wb.remove(wb.active)


def cert_options(d, key, joiner):
    """Both either/or credentials for one level: the listed one plus its same-level alternative."""
    opts = [c for c in (d.get(key), (d.get('alt') or {}).get(key)) if c]
    return joiner.join(opts) if opts else '—'


def setup_sheet(ws, title, subtitle, end_col):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 75
    ws.sheet_view.zoomScaleNormal = 75
    ws.freeze_panes = 'A6'
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    c = ws.cell(1, 1, title)
    c.font = Font(name='Aptos Display', size=18, bold=True, color=white)
    c.fill = PatternFill('solid', fgColor=navy)
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    c = ws.cell(2, 1, subtitle)
    c.font = Font(name='Aptos', size=10, italic=True, color='4B5563')
    c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[2].height = 30

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=end_col)
    c = ws.cell(3, 1, f'Salary / placement data: policy or market source snapshot · Print date: {AS_OF.strftime("%d %b %Y")}')
    c.font = Font(name='Aptos', size=9, color='9F1239')
    c.fill = PatternFill('solid', fgColor='FEF2F4')
    c.alignment = Alignment(horizontal='left', vertical='center')

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.45, bottom=0.45, header=0.2, footer=0.2)
    ws.oddFooter.center.text = f'KLEF Skill Development · {title} · Page &P of &N'
    ws.oddFooter.right.text = f'As of {AS_OF.strftime("%d %b %Y")}'
    ws.print_title_rows = '1:5'


def add_header(ws, row, headers):
    ws.row_dimensions[row].height = 32
    for col, text in enumerate(headers, 1):
        c = ws.cell(row, col, text)
        c.font = Font(name='Aptos', size=9, bold=True, color=white)
        c.fill = PatternFill('solid', fgColor=navy)
        c.border = border
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def add_table(ws, start_row, end_row, end_col, name):
    if end_row < start_row:
        return
    ref = f'A{start_row}:{chr(64 + end_col)}{end_row}'
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)


# Overview
ws = wb.create_sheet('Overview')
setup_sheet(ws, 'KLEF UG Career Pathways', 'Print-ready overview of all departments and domains · A3 landscape', 10)
headers = ['Department', 'Full name', 'Cohort', 'Faculty', 'Avg placement', 'Top CTC', 'Domain count', 'Priority domains', 'Salary source date', 'Career workbook status']
add_header(ws, 5, headers)
for r, b in enumerate(branches, 6):
    values = [
        b['short'], b['name'], b.get('cohort'), b.get('faculty'),
        f"₹{b.get('averageCTC', '—')} LPA", b.get('topCTCLabel', f"₹{b.get('topCTC')}L"),
        len(b['domains']), sum(1 for d in b['domains'] if d.get('priority')),
        b.get('salarySourceDate', 'Policy / market source'), 'Complete'
    ]
    for c, value in enumerate(values, 1):
        cell = ws.cell(r, c, value)
        cell.border = border
        cell.alignment = Alignment(vertical='top', wrap_text=True)
        cell.font = Font(name='Aptos', size=9)
    ws.row_dimensions[r].height = 30
add_table(ws, 5, 5 + len(branches), 10, 'DepartmentOverview')
for col, width in enumerate([16,36,12,12,20,24,14,16,30,18], 1):
    ws.column_dimensions[chr(64+col)].width = width
ws.auto_filter.ref = f'A5:J{5+len(branches)}'
ws.print_area = f'A1:J{5+len(branches)}'

# Department sheets
for b in branches:
    ws = wb.create_sheet(b['short'][:31])
    setup_sheet(ws, f"{b['short']} · {b['name']}", b.get('tagline', 'Career pathway, certifications, CTC, roles and hiring companies'), 8)
    summary = [
        ('Cohort', b.get('cohort', '—')), ('Faculty', b.get('faculty', '—')),
        ('Average placement', f"₹{b.get('averageCTC', '—')} LPA"),
        ('Top CTC', b.get('topCTCLabel', f"₹{b.get('topCTC')}L")),
        ('Source date', b.get('salarySourceDate', 'Policy / market source')), ('Domains', len(b['domains']))
    ]
    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=8)
    ws.cell(4,1,'  |  '.join(f'{k}: {v}' for k,v in summary)).font = Font(name='Aptos', size=9, bold=True, color='374151')
    ws.cell(4,1).alignment = Alignment(wrap_text=True, vertical='center')

    headers = ['Domain', 'Priority', 'Top CTC', 'L0 → L3 Certification Path\n(either option per level)', 'Tools / Technologies', 'Hiring Companies', 'Capstone', 'Source']
    add_header(ws, 5, headers)
    for r, d in enumerate(b['domains'], 6):
        source = ', '.join(d.get('resources', []))
        cert_path = '\n'.join(f"{k}  {cert_options(d, k, '  OR  ')}" for k in ('L0', 'L1', 'L2', 'L3'))
        values = [d['domain'], 'Priority' if d.get('priority') else 'Standard', f"₹{d.get('topCTC')}L", cert_path, ', '.join(d.get('tools',[])), ', '.join(d.get('companies',[])), d.get('capstone',''), source]
        for c, value in enumerate(values, 1):
            cell = ws.cell(r,c,value)
            cell.border = border
            cell.alignment = Alignment(vertical='top', wrap_text=True, horizontal='left')
            cell.font = Font(name='Aptos', size=8)
        ws.row_dimensions[r].height = 128
        if d.get('priority'):
            ws.cell(r,2).fill = PatternFill('solid', fgColor='FEF2F4')
            ws.cell(r,2).font = Font(name='Aptos', size=8, bold=True, color='9F1239')
    add_table(ws, 5, 5+len(b['domains']), 8, f"{b['short'].replace(' ','')[:20]}Domains")
    widths=[28,11,11,54,28,32,34,18]
    for col,width in enumerate(widths,1):
        ws.column_dimensions[chr(64+col)].width=width
    ws.print_area=f'A1:H{5+len(b["domains"])}'

# Master Index
ws = wb.create_sheet('Master Index')
setup_sheet(ws, 'Master Index', 'All departments, domains, role bands, CTC, companies and tools', 8)
ws.page_setup.fitToHeight = 0
headers=['Department','Domain','Priority','Role / Career','Top CTC','L0 → L3 Path\n(either option per level)','Hiring Companies','Tools']
add_header(ws,5,headers)
r=6
for b in branches:
    for d in b['domains']:
        role=d.get('role') or 'Career role mapped in policy domain'
        cert_path = '\n'.join(f"{k}  {cert_options(d, k, '  OR  ')}" for k in ('L0', 'L1', 'L2', 'L3'))
        values=[b['short'],d['domain'],'Yes' if d.get('priority') else 'No',role,f"₹{d.get('topCTC')}L",cert_path,', '.join(d.get('companies',[])),', '.join(d.get('tools',[]))]
        for c,value in enumerate(values,1):
            cell=ws.cell(r,c,value)
            cell.border=border
            cell.alignment=Alignment(vertical='top',wrap_text=True)
            cell.font=Font(name='Aptos',size=8)
        ws.row_dimensions[r].height=104
        r+=1
add_table(ws,5,r-1,8,'MasterIndex')
widths=[14,26,10,28,10,56,34,30]
for col,width in enumerate(widths,1): ws.column_dimensions[chr(64+col)].width=width
ws.print_area=f'A1:H{r-1}'

# Source documents
ws=wb.create_sheet('Source Documents')
setup_sheet(ws,'Policy & Source Documents','Supplied source PDFs and Y26 MBA academic reference',4)
add_header(ws,5,['Document','Purpose','Local project path','Web / PDF status'])
source_rows=[
    ('BBA-LLB Strategic Policy Book','BBA-LLB career domains, CTC, certifications and companies','BBA_LLB_Strategic_Policy_Book_2026_2030.pdf','Available'),
    ('B.Sc Agriculture Certifications Addendum V2','Six agriculture domains and 31-industry certification ecosystem','BSc_Agriculture_Certifications_Addendum_V2.pdf','Available'),
    ('Y26 MBA Master Document','Trimester credential sequence and course mapping','https://y26mba.klef.in/','External reference'),
]
for r,row in enumerate(source_rows,6):
    for c,value in enumerate(row,1):
        cell=ws.cell(r,c,value)
        cell.border=border
        cell.alignment=Alignment(vertical='top',wrap_text=True)
        cell.font=Font(name='Aptos',size=9)
    ws.row_dimensions[r].height=42
for c,width in enumerate([38,52,58,18],1): ws.column_dimensions[chr(64+c)].width=width
ws.print_area='A1:D8'

wb.save(OUT)

check=load_workbook(OUT)
print(f'Workbook created: {OUT}')
print(f'Sheets: {check.sheetnames}')
print(f'Departments: {len(branches)}; Domains: {sum(len(b["domains"]) for b in branches)}')
