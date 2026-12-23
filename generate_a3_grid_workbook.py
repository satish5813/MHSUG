"""Build the A3 grid-style (#) department pathway workbook.

Reads branches.json and writes excel/KLEF_UG_Department_Pathway_Grid_A3.xlsx:
one A3 landscape poster sheet per department (domains across, pathway rows down),
an all-departments overview grid, and a flat master-data sheet.
"""
import io
import json
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

ROOT = Path(__file__).resolve().parent
DATA = ROOT / 'branches.json'
OUT_DIR = ROOT / 'excel'
BW = 'bw' in sys.argv[1:]   # `python generate_a3_grid_workbook.py bw` -> light black-and-white edition
OUT = OUT_DIR / ('KLEF_UG_Department_Pathway_Grid_A3_BW.xlsx' if BW else 'KLEF_UG_Department_Pathway_Grid_A3.xlsx')
LOGO_KL = ROOT / 'Havish new_logo_KL logo1 (1).png'
LOGO_SD = ROOT / 'Skill Development Logo-01.png'
AS_OF = date.today()

FONT = 'Calibri'
NAVY = '1F2937'
INK = '111827'
GREY = '4B5563'
LINE = '9CA3AF'
SOFT = 'F3F4F6'
WHITE = 'FFFFFF'
GOLD = 'F59E0B'
GOLD_SOFT = 'FEF3C7'

SUB = 60            # sub-columns in the grid area (divisible by 3, 4, 5, 6)
SUB_W = 2.7         # starting width of one sub-column (Excel units); tuned per sheet
LABEL_W = 16        # width of the row-label column A
PAGE_RATIO = 1.48   # usable A3 landscape width / height
BW_ACCENT = 'CFCFD2'
if BW:  # light greys, black text, crisp hairlines: prints cleanly on a mono printer
    NAVY = 'E4E4E7'
    LINE = '6B7280'
    SOFT = 'F4F4F5'
    GOLD = 'B4B4BA'
    GOLD_SOFT = 'F4F4F5'
    HEAD2 = 'D4D4D8'
    GREY = '27272A'   # secondary text must stay near-black on a mono printer
else:
    HEAD2 = GREY
LEVELS = [('L0', 'FOUNDATION'), ('L1', 'ASSOCIATE'), ('L2', 'PROFESSIONAL'), ('L3', 'SPECIALIST')]


def cert_options(d, key, joiner):
    """Both either/or credentials for one level: the listed one plus its same-level alternative."""
    opts = [c for c in (d.get(key), (d.get('alt') or {}).get(key)) if c]
    return joiner.join(opts) if opts else '—'


# ---------- helpers ----------
def fix(value):
    """Repair UTF-8 text that was saved as cp1252 mojibake (â‚¹ -> ₹, Â· -> ·)."""
    if isinstance(value, str):
        try:
            return value.encode('cp1252').decode('utf-8')
        except (UnicodeEncodeError, UnicodeDecodeError):
            return value
    if isinstance(value, list):
        return [fix(v) for v in value]
    if isinstance(value, dict):
        return {k: fix(v) for k, v in value.items()}
    return value


def tint(hex_color, amount):
    """Mix a colour with white; amount=1 is pure white."""
    h = hex_color.lstrip('#')
    rgb = [int(h[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(f'{round(c + (255 - c) * amount):02X}' for c in rgb)


def shade(hex_color, amount):
    """Mix a colour with black; amount=1 is pure black."""
    h = hex_color.lstrip('#')
    rgb = [int(h[i:i + 2], 16) for i in (0, 2, 4)]
    return ''.join(f'{round(c * (1 - amount)):02X}' for c in rgb)


def luminance(hex_color):
    h = hex_color.lstrip('#')
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return 0.299 * r + 0.587 * g + 0.114 * b


def accent_of(b):
    return BW_ACCENT if BW else b['accent'].lstrip('#')


def dark_of(accent):
    return INK if BW else shade(accent, 0.35)


def side(color=LINE, style='thin'):
    return Side(style=style, color=color)


def box(ws, r1, c1, r2, c2, value='', *, size=9, bold=False, italic=False, color=INK,
        fill=None, h='left', v='center', wrap=True, border_color=LINE, border=True, indent=0):
    """Merge a block, write the value and style every cell in it."""
    if BW:  # keep text readable whatever fill the layout asked for
        if luminance(fill or WHITE) < 128:
            color = WHITE
        elif luminance(color) > 150:
            color = INK
    if r1 != r2 or c1 != c2:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    edge = side(border_color)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            if fill:
                cell.fill = PatternFill('solid', fgColor=fill)
            if border:
                cell.border = Border(
                    left=edge if c == c1 else None, right=edge if c == c2 else None,
                    top=edge if r == r1 else None, bottom=edge if r == r2 else None)
    cell = ws.cell(r1, c1, value)
    cell.font = Font(name=FONT, size=size, bold=bold, italic=italic, color=color)
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)
    return cell


def lines_needed(text, width_px, size, bold=False):
    char_px = size * (0.7 if bold else 0.66)          # conservative average glyph width
    per_line = max(4, int((width_px - 10) / char_px))
    total = 0
    for para in str(text).split('\n'):
        words, cur, n = para.split(' '), 0, 1
        for w in words:
            if cur and cur + 1 + len(w) > per_line:
                n += 1
                cur = len(w)
            else:
                cur += (1 if cur else 0) + len(w)
        total += n
    return total


def row_height(texts_with_px, size=9, minimum=18, pad=7, bold=False):
    most = max((lines_needed(t, px, size, bold) for t, px in texts_with_px), default=1)
    return max(minimum, most * size * 1.33 + pad)


def frame(ws, r1, c1, r2, c2):
    """Draw a medium black frame round a block without disturbing inner borders."""
    heavy = Side(style='medium', color='000000')
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            if r in (r1, r2) or c in (c1, c2):
                cell = ws.cell(r, c)
                old = cell.border
                cell.border = Border(
                    left=heavy if c == c1 else old.left, right=heavy if c == c2 else old.right,
                    top=heavy if r == r1 else old.top, bottom=heavy if r == r2 else old.bottom)
        # merged blocks can drop their right edge, so draw it from the neighbouring column too
        ws.cell(r, c2 + 1).border = Border(left=heavy)
        ws.column_dimensions[get_column_letter(c2 + 1)].width = 0.5


def setup_print(ws, footer_title, fit_height=1):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 8  # A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = BW and fit_height == 1
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.3, bottom=0.45, header=0.15, footer=0.2)
    ws.oddFooter.left.text = '&8KLEF · Skill Development'
    ws.oddFooter.center.text = f'&8{footer_title} · Page &P of &N'
    ws.oddFooter.right.text = f'&8Data snapshot {AS_OF.strftime("%d %b %Y")}'


_logo_cache = {}


def load_logo(path, height_px):
    """Return an openpyxl image scaled to height_px, or None if unavailable."""
    try:
        from PIL import Image as PILImage
        from openpyxl.drawing.image import Image as XLImage
        key = (path, height_px)
        if key not in _logo_cache:
            im = PILImage.open(path).convert('RGBA')
            if BW:  # greyscale logo, alpha kept
                alpha = im.getchannel('A')
                im = im.convert('L').convert('RGBA')
                im.putalpha(alpha)
            bbox = im.getbbox()
            if bbox:
                im = im.crop(bbox)
            scale = (height_px * 3) / im.height     # 3x for crisp print
            im = im.resize((max(1, round(im.width * scale)), height_px * 3), PILImage.LANCZOS)
            buf = io.BytesIO()
            im.save(buf, format='PNG', optimize=True)
            _logo_cache[key] = (buf.getvalue(), round(im.width / 3))
        data, width_px = _logo_cache[key]
        img = XLImage(io.BytesIO(data))
        img.height = height_px
        img.width = width_px
        return img
    except Exception as exc:  # logos are decoration; the workbook is still complete
        print(f'  (logo skipped: {path.name}: {exc})')
        return None


def lpa(value):
    return f'₹{value} LPA'


def bullets(items):
    return '\n'.join(f'• {i}' for i in items)


def banner(ws, last_col, title, strap, accent, subtitle, tagline):
    """Rows 1-3: white logo band, accent department band, tagline."""
    ws.row_dimensions[1].height = 58
    box(ws, 1, 1, 1, last_col, title, size=24, bold=True, color=NAVY, h='center', border=False)
    kl = load_logo(LOGO_KL, 66)
    if kl:
        ws.add_image(kl, 'A1')
    sd = load_logo(LOGO_SD, 72)
    if sd:
        ws.add_image(sd, f'{get_column_letter(last_col - (3 if last_col > 20 else 0))}1')
    ws.row_dimensions[2].height = 34
    box(ws, 2, 1, 2, last_col, subtitle, size=17, bold=True, color=WHITE, fill=accent,
        h='center', border_color=accent)
    ws.row_dimensions[3].height = 24
    box(ws, 3, 1, 3, last_col, tagline, size=10, italic=True, color=GREY, fill=tint(accent, 0.9),
        h='center', border_color=tint(accent, 0.6))
    return strap


# ---------- data ----------
branches = fix(json.loads(DATA.read_text(encoding='utf-8')))
wb = Workbook()
wb.remove(wb.active)


# ---------- department poster sheets ----------
def department_sheet(b, sub_w, index):
    SUB_W = sub_w
    SUB_PX = SUB_W * 7 + 5
    accent = accent_of(b)
    dark = dark_of(accent)
    ws = wb.create_sheet(b['short'][:31], index)
    ws.sheet_properties.tabColor = b['accent'].lstrip('#')
    last = 1 + SUB
    ws.column_dimensions['A'].width = LABEL_W
    for c in range(2, last + 1):
        ws.column_dimensions[get_column_letter(c)].width = SUB_W

    banner(ws, last, 'KLEF · UG CAREER PATHWAY GRID', None, accent,
           f"{b['short']}  ·  {b['name']}", b.get('tagline', ''))

    domains = b['domains']
    matrix = b.get('matrix', [])
    n = len(domains)
    span = SUB // n
    span_px = span * SUB_PX

    def dcols(i):
        return 2 + i * span, 1 + (i + 1) * span

    # KPI tiles
    ws.row_dimensions[4].height = 6
    priority_n = sum(1 for d in domains if d.get('priority'))
    kpis = [('COHORT', f"{b.get('cohort', '—')} students"), ('FACULTY', str(b.get('faculty', '—'))),
            ('AVERAGE PLACEMENT', f"₹{b.get('averageCTC', '—')} LPA"),
            ('TOP CTC BAND', b.get('topCTCLabel', lpa(b.get('topCTC')))),
            ('CAREER DOMAINS', str(n)), ('PRIORITY DOMAINS', f'★ {priority_n}')]
    ws.row_dimensions[5].height = 15
    box(ws, 5, 1, 6, 1, 'AT A GLANCE', size=9, bold=True, color=WHITE, fill=NAVY, h='center', border_color=NAVY)
    tile = SUB // len(kpis)
    kpi_h = 26
    for i, (label, val) in enumerate(kpis):
        c1, c2 = 2 + i * tile, 1 + (i + 1) * tile
        box(ws, 5, c1, 5, c2, label, size=8, bold=True, color=GREY, fill=SOFT, h='center')
        box(ws, 6, c1, 6, c2, val, size=13, bold=True, color=dark, fill=WHITE, h='center')
        kpi_h = max(kpi_h, row_height([(val, tile * SUB_PX)], size=13, minimum=26))
    ws.row_dimensions[6].height = kpi_h
    ws.row_dimensions[7].height = 6

    # Domain header
    r = 8
    ws.row_dimensions[r].height = 16
    ws.row_dimensions[r + 1].height = row_height([(d['domain'], span_px) for d in domains], size=12, minimum=34)
    box(ws, r, 1, r + 1, 1, 'CAREER\nDOMAIN  →', size=9, bold=True, color=WHITE, fill=NAVY, h='center', border_color=NAVY)
    for i, d in enumerate(domains):
        c1, c2 = dcols(i)
        if d.get('priority'):
            box(ws, r, c1, r, c2, f'DOMAIN {i + 1:02d}   ★ PRIORITY', size=8, bold=True, color=INK, fill=GOLD,
                h='center', border_color=dark)
        else:
            box(ws, r, c1, r, c2, f'DOMAIN {i + 1:02d}', size=8, bold=True, color=WHITE,
                fill=WHITE if BW else dark,
                h='center', border_color=dark)
        box(ws, r + 1, c1, r + 1, c2, d['domain'], size=12, bold=True, color=WHITE, fill=accent,
            h='center', border_color=dark)
    r += 2

    def grid_row(label, values, *, size=9, bold=False, color=INK, fill=WHITE, label_fill=NAVY,
                 label_color=WHITE, h='left', minimum=20, v='top'):
        nonlocal r
        box(ws, r, 1, r, 1, label, size=9, bold=True, color=label_color, fill=label_fill, h='center',
            border_color=LINE)
        for i, val in enumerate(values):
            c1, c2 = dcols(i)
            box(ws, r, c1, r, c2, val, size=size, bold=bold, color=color, fill=fill, h=h, v=v)
        ws.row_dimensions[r].height = row_height([(val, span_px) for val in values], size=size,
                                                 minimum=minimum, bold=bold)
        r += 1

    roles = [d.get('role') or (matrix[i].get('role') if i < len(matrix) else '') or '—' for i, d in enumerate(domains)]
    grid_row('CAREER ROLE', roles, bold=True, color=dark, fill=tint(accent, 0.92), h='center', v='center', minimum=28)
    grid_row('TOP CTC', [lpa(d.get('topCTC', '—')) for d in domains], size=14, bold=True, color=accent,
             h='center', v='center', minimum=26)
    if any(d.get('openings') for d in domains):
        grid_row('MARKET OPENINGS', [f"{d['openings']:,} openings" if d.get('openings') else '—' for d in domains],
                 color=GREY, h='center', v='center')
    if any(d.get('startLPA') for d in domains):
        grid_row('STARTING CTC', [lpa(d['startLPA']) if d.get('startLPA') else '—' for d in domains],
                 color=GREY, h='center', v='center')
    grid_row('FOCUS', [d.get('focus') or '—' for d in domains], color=GREY)

    # Certification ladder L0 -> L3, deepening tint
    for step, (key, name) in enumerate(LEVELS):
        strength = [0.55, 0.38, 0.2, 0.0][step]
        grid_row(f'{key} · {name}\nany one of the two', [cert_options(d, key, '\n— or —\n') for d in domains], bold=True,
                 fill=tint(accent, [0.95, 0.9, 0.84, 0.78][step]), label_fill=tint(accent, strength),
                 label_color=INK if step < 2 else WHITE, h='center', v='center', minimum=28)

    if any(d.get('certifications') for d in domains):
        grid_row('CERTIFICATIONS\nprovider · fee · salary band',
                 [bullets(d.get('certifications', [])) or '—' for d in domains], size=8)
    grid_row('TOOLS &\nTECHNOLOGIES', [' · '.join(d.get('tools', [])) or '—' for d in domains])
    grid_row('HIRING\nCOMPANIES', [' · '.join(d.get('companies', [])) or '—' for d in domains],
             fill=tint(accent, 0.95))
    grid_row('CAPSTONE', [d.get('capstone') or '—' for d in domains], color=GREY)

    def section(title):
        nonlocal r
        ws.row_dimensions[r].height = 6
        r += 1
        box(ws, r, 1, r, last, title, size=11, bold=True, color=WHITE, fill=NAVY, border_color=NAVY, indent=1)
        ws.row_dimensions[r].height = 20
        r += 1

    def cards(labels, columns):
        """columns: list of per-card value lists, one entry per label row."""
        nonlocal r
        k = len(columns)
        w = SUB // k
        for j, (label, style) in enumerate(labels):
            box(ws, r, 1, r, 1, label, size=9, bold=True, color=WHITE, fill=NAVY, h='center')
            vals = [col[j] for col in columns]
            for i, val in enumerate(vals):
                box(ws, r, 2 + i * w, r, 1 + (i + 1) * w, val, **style)
            ws.row_dimensions[r].height = row_height([(val, w * SUB_PX) for val in vals],
                                                     size=style.get('size', 9), minimum=20)
            r += 1

    tiers = b.get('tiers', [])
    if tiers:
        section('PLACEMENT TIERS  ·  salary band, typical roles and recruiters')
        cards([('TIER', dict(size=11, bold=True, color=WHITE, fill=accent, h='center', border_color=dark)),
               ('CTC BAND', dict(size=13, bold=True, color=dark, h='center')),
               ('ROLES', dict(size=9, v='top')),
               ('RECRUITERS', dict(size=9, v='top', color=GREY, fill=tint(accent, 0.95)))],
              [[t['tier'], f"₹{t['ctc']} LPA", ' · '.join(t.get('roles', [])), ' · '.join(t.get('companies', []))]
               for t in tiers])

    years = b.get('policyYears', [])
    if years:
        section('YEAR-WISE ROADMAP')
        cards([('STAGE', dict(size=11, bold=True, color=WHITE, fill=accent, h='center', border_color=dark)),
               ('FOCUS', dict(size=9, italic=True, color=dark, fill=tint(accent, 0.92), h='center')),
               ('MILESTONES', dict(size=9, v='top'))],
              [[y['label'], y.get('focus', ''), bullets(y.get('items', []))] for y in years])

    ws.row_dimensions[r].height = 6
    r += 1
    notes = []
    if b.get('policyNote'):
        notes.append(f"Note: {b['policyNote']}")
    notes.append(f"Salary source: {b.get('salarySourceDate', 'policy / market snapshot')}  ·  "
                 'Level key: L0 = foundation, L1 = associate, L2 = professional, L3 = specialist  ·  Each level lists two equivalent certifications: complete either one  ·  '
                 '★ = priority domain')
    note = '\n'.join(notes)
    box(ws, r, 1, r, last, note, size=8, italic=True, color=GREY, fill=GOLD_SOFT if b.get('policyNote') else SOFT,
        border_color=LINE, indent=1)
    ws.row_dimensions[r].height = row_height([(note, LABEL_W * 7 + SUB * SUB_PX)], size=8, minimum=16)

    if BW:
        frame(ws, 2, 1, r, last)
        frame(ws, 2, 1, 3, last)
    ws.print_area = f'A1:{get_column_letter(last + BW)}{r}'
    setup_print(ws, f"{b['short']} · Career Pathway Grid")
    ws.freeze_panes = 'B10'
    width_pt = (LABEL_W * 7 + 5 + SUB * SUB_PX) * 0.75
    height_pt = sum(ws.row_dimensions[i].height or 15 for i in range(1, r + 1))
    return ws, width_pt / height_pt


# ---------- overview ----------
def overview_sheet():
    ws = wb.create_sheet('All Departments', 0)
    ws.sheet_properties.tabColor = NAVY
    max_d = max(len(b['domains']) for b in branches)
    widths = [24, 10, 10, 14, 22] + [27] * max_d
    last = len(widths)
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    px = [w * 7 + 5 for w in widths]

    total_domains = sum(len(b['domains']) for b in branches)
    banner(ws, last, 'KLEF · UG CAREER PATHWAY GRID', None, NAVY,
           'ALL DEPARTMENTS AT A GLANCE',
           f'{len(branches)} departments  ·  {total_domains} career domains  ·  '
           f"{sum(b.get('cohort', 0) for b in branches)} students  ·  "
           f"top mapped CTC ₹{max(b.get('topCTC', 0) for b in branches)} LPA")
    ws.row_dimensions[4].height = 8

    r = 5
    heads = ['DEPARTMENT', 'COHORT', 'FACULTY', 'AVG CTC\n(LPA)', 'TOP CTC BAND'] + [f'DOMAIN {i + 1:02d}' for i in range(max_d)]
    for c, text in enumerate(heads, 1):
        box(ws, r, c, r, c, text, size=10, bold=True, color=WHITE, fill=NAVY, h='center', border_color=NAVY)
    ws.row_dimensions[r].height = 30
    r += 1
    for b in branches:
        accent = accent_of(b)
        dark = dark_of(accent)
        box(ws, r, 1, r, 1, f"{b['short']}\n{b['name']}", size=10, bold=True, color=WHITE, fill=accent,
            h='center', border_color=dark)
        box(ws, r, 2, r, 2, b.get('cohort', '—'), size=12, bold=True, color=dark, h='center')
        box(ws, r, 3, r, 3, b.get('faculty', '—'), size=12, bold=True, color=dark, h='center')
        box(ws, r, 4, r, 4, f"₹{b.get('averageCTC', '—')}", size=12, bold=True, color=dark, h='center')
        top = b.get('topCTCLabel', lpa(b.get('topCTC')))
        box(ws, r, 5, r, 5, top, size=9, bold=True, color=dark, h='center')
        texts = [(f"{b['short']}\n{b['name']}", px[0]), (top, px[4])]
        for i in range(max_d):
            c = 6 + i
            if i < len(b['domains']):
                d = b['domains'][i]
                star = '★ ' if d.get('priority') else ''
                text = f"{star}{d['domain']}\n{lpa(d.get('topCTC', '—'))}"
                box(ws, r, c, r, c, text, size=9, bold=bool(d.get('priority')), color=INK,
                    fill=tint(accent, 0.72 if d.get('priority') else 0.92), h='center')
                texts.append((text, px[c - 1]))
            else:
                box(ws, r, c, r, c, '—', size=9, color=LINE, fill=SOFT, h='center')
        ws.row_dimensions[r].height = row_height(texts, size=10, minimum=50)
        r += 1

    ws.row_dimensions[r].height = 10
    r += 1
    box(ws, r, 1, r, last, 'PLACEMENT TIERS BY DEPARTMENT  ·  salary band and typical roles',
        size=11, bold=True, color=WHITE, fill=NAVY, border_color=NAVY, indent=1)
    ws.row_dimensions[r].height = 22
    r += 1
    # three tier blocks across columns B..last
    free = last - 1
    w3 = free // 3
    blocks = [(2 + i * w3, 1 + (i + 1) * w3 if i < 2 else last) for i in range(3)]
    box(ws, r, 1, r, 1, 'DEPARTMENT', size=10, bold=True, color=WHITE, fill=NAVY, h='center', border_color=NAVY)
    for (c1, c2), name in zip(blocks, ['PREMIUM TIER', 'CORE TIER', 'ENTRY / VOLUME TIER']):
        box(ws, r, c1, r, c2, name, size=10, bold=True, color=WHITE, fill=HEAD2, h='center', border_color=NAVY)
    ws.row_dimensions[r].height = 22
    r += 1
    for b in branches:
        accent = accent_of(b)
        dark = dark_of(accent)
        box(ws, r, 1, r, 1, b['short'], size=11, bold=True, color=WHITE, fill=accent, h='center', border_color=dark)
        texts = []
        for (c1, c2), t in zip(blocks, b.get('tiers', [])):
            text = f"₹{t['ctc']} LPA   ·   {t['tier']}\n{' · '.join(t.get('roles', []))}"
            box(ws, r, c1, r, c2, text, size=9, color=INK, fill=tint(accent, 0.93), h='center')
            texts.append((text, sum(px[c1 - 1:c2])))
        ws.row_dimensions[r].height = row_height(texts, size=9, minimum=32)
        r += 1

    ws.row_dimensions[r].height = 8
    r += 1
    box(ws, r, 1, r, last,
        '★ and deeper tint = priority domain  ·  Domain cells show the top mapped CTC  ·  '
        'Each department has its own A3 sheet with the full L0 → L3 certification ladder, tools, recruiters and capstone  ·  '
        'Salary figures are policy / market snapshots, not guarantees.',
        size=9, italic=True, color=GREY, fill=SOFT, h='center')
    ws.row_dimensions[r].height = 22
    if BW:
        frame(ws, 2, 1, r, last)
        frame(ws, 2, 1, 3, last)
    ws.print_area = f'A1:{get_column_letter(last + BW)}{r}'
    setup_print(ws, 'All Departments · Career Pathway Grid')


# ---------- master data ----------
def master_sheet():
    ws = wb.create_sheet('Master Data')
    ws.sheet_properties.tabColor = GREY
    heads = ['Department', 'Domain', 'Priority', 'Career role', 'Top CTC\n(LPA)', 'Market\nopenings',
             'L0 · Foundation\n(either one)', 'L1 · Associate\n(either one)', 'L2 · Professional\n(either one)', 'L3 · Specialist\n(either one)',
             'Tools & technologies', 'Hiring companies', 'Capstone', 'Projects']
    widths = [13, 26, 9, 26, 9, 11, 24, 24, 24, 24, 30, 34, 36, 36]
    last = len(heads)
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    box(ws, 1, 1, 1, last, 'KLEF · UG CAREER PATHWAYS  ·  MASTER DATA  (all departments, all domains)',
        size=16, bold=True, color=WHITE, fill=NAVY, border_color=NAVY, indent=1)
    ws.row_dimensions[1].height = 32
    for c, text in enumerate(heads, 1):
        box(ws, 2, c, 2, c, text, size=10, bold=True, color=WHITE, fill=HEAD2, h='center', border_color=NAVY)
    ws.row_dimensions[2].height = 30
    r = 3
    for b in branches:
        accent = accent_of(b)
        matrix = b.get('matrix', [])
        for i, d in enumerate(b['domains']):
            role = d.get('role') or (matrix[i].get('role') if i < len(matrix) else '') or '—'
            vals = [b['short'], d['domain'], '★ Yes' if d.get('priority') else 'No', role,
                    d.get('topCTC'), d.get('openings') or '—',
                    *[cert_options(d, key, '\nor  ') for key, _ in LEVELS],
                    ', '.join(d.get('tools', [])), ', '.join(d.get('companies', [])), d.get('capstone', ''),
                    '\n'.join(f"• {p['title']}" for p in d.get('projects', []))]
            stripe = tint(accent, 0.94) if i % 2 == 0 else WHITE
            for c, val in enumerate(vals, 1):
                cell = box(ws, r, c, r, c, val, size=9, fill=stripe, v='top',
                           h='center' if c in (3, 5, 6) else 'left')
                if c == 6 and isinstance(val, int):
                    cell.number_format = '#,##0'
            box(ws, r, 1, r, 1, b['short'], size=9, bold=True, color=WHITE, fill=accent, h='center')
            ws.row_dimensions[r].height = row_height(
                [(str(v), widths[c] * 7 + 5) for c, v in enumerate(vals)], size=9, minimum=30)
            r += 1
    ws.freeze_panes = 'C3'
    ws.auto_filter.ref = f'A2:{get_column_letter(last)}{r - 1}'
    ws.print_area = f'A1:{get_column_letter(last + BW)}{r - 1}'
    if BW:
        frame(ws, 1, 1, r - 1, last)
    ws.print_title_rows = '1:2'
    setup_print(ws, 'Master Data', fit_height=0)


overview_sheet()
for index, branch in enumerate(branches, 1):
    # Widen the grid until the sheet matches the A3 landscape shape, so the page is filled.
    sub_w = SUB_W
    for _ in range(8):
        sheet, ratio = department_sheet(branch, sub_w, index)
        if abs(ratio - PAGE_RATIO) < 0.03:
            break
        wb.remove(sheet)
        sub_w = round(sub_w * (PAGE_RATIO / ratio) ** 0.6, 2)
    else:
        sheet, ratio = department_sheet(branch, sub_w, index)
    print(f'  {branch["short"]}: sub-column width {sub_w}, shape {ratio:.2f}')
master_sheet()

OUT_DIR.mkdir(exist_ok=True)
wb.save(OUT)
print(f'Workbook created: {OUT}')
print(f'Sheets: {wb.sheetnames}')
print(f'Departments: {len(branches)}; Domains: {sum(len(b["domains"]) for b in branches)}')
