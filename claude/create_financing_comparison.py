"""
קובץ אקסל להשוואת חלופות מימון:
הלוואה בנקאית פרויקטלית מול גיוס אג"ח ציבורי
"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUTPUT_PATH = "/home/user/enlight/claude/debt_financing_comparison.xlsx"

# ── Colors ─────────────────────────────────────────────────────────────────
INPUT_FILL    = PatternFill("solid", fgColor="BDD7EE")   # כחול בהיר - תאי הזנה
FORMULA_FILL  = PatternFill("solid", fgColor="FFFFFF")   # לבן - תאי חישוב
HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")   # כחול כהה - כותרת ראשית
SECTION_FILL  = PatternFill("solid", fgColor="2E75B6")   # כחול בינוני - כותרת קטגוריה
SUBHDR_FILL   = PatternFill("solid", fgColor="9DC3E6")   # כחול בהיר - כותרת משנה
SUBTOT_FILL   = PatternFill("solid", fgColor="DDEBF7")   # כחול עדין - סה"כ
SUMMARY_FILL  = PatternFill("solid", fgColor="D6E4F0")   # טבלת סיכום
STAFF_HDR_FILL= PatternFill("solid", fgColor="E2EFDA")   # ירוק בהיר - כותרת בלוק עובדים
BANK_HDR_FILL = PatternFill("solid", fgColor="70AD47")   # ירוק - כותרת הלוואה
BOND_HDR_FILL = PatternFill("solid", fgColor="ED7D31")   # כתום - כותרת אג"ח
GRAND_FILL    = PatternFill("solid", fgColor="1F4E79")   # כחול כהה - סה"כ כולל

# ── Fonts ──────────────────────────────────────────────────────────────────
def font_main_title():
    return Font(name="Arial", bold=True, size=16, color="FFFFFF")

def font_col_header(color="FFFFFF"):
    return Font(name="Arial", bold=True, size=12, color=color)

def font_section():
    return Font(name="Arial", bold=True, size=11, color="FFFFFF")

def font_subheader():
    return Font(name="Arial", bold=True, size=10, color="1F4E79")

def font_bold(size=10, color="000000"):
    return Font(name="Arial", bold=True, size=size, color=color)

def font_regular(size=10):
    return Font(name="Arial", size=size)

def font_formula(size=10):
    return Font(name="Arial", size=size, color="1F4E79")

def font_grand_total():
    return Font(name="Arial", bold=True, size=11, color="FFFFFF")

# ── Borders ────────────────────────────────────────────────────────────────
thin = Side(style="thin", color="B8CCE4")
thick = Side(style="medium", color="1F4E79")

def thin_border():
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def thick_border():
    return Border(left=thick, right=thick, top=thick, bottom=thick)

# ── Alignment ──────────────────────────────────────────────────────────────
def align_right(wrap=False):
    return Alignment(horizontal="right", vertical="center", wrap_text=wrap, readingOrder=2)

def align_center():
    return Alignment(horizontal="center", vertical="center", readingOrder=2)

def align_left():
    return Alignment(horizontal="left", vertical="center", readingOrder=2)

# ── Number formats ─────────────────────────────────────────────────────────
NIS_FMT  = '#,##0'
PCT_FMT  = '0.0%'

# ── Helper: apply style to a cell ─────────────────────────────────────────
def style_cell(cell, fill=None, font=None, alignment=None, border=None, number_format=None):
    if fill:        cell.fill = fill
    if font:        cell.font = font
    if alignment:   cell.alignment = alignment
    if border:      cell.border = border
    if number_format: cell.number_format = number_format

def make_input(ws, row, col, number_format=NIS_FMT):
    cell = ws.cell(row=row, column=col)
    style_cell(cell,
               fill=INPUT_FILL,
               font=font_regular(),
               alignment=align_right(),
               border=thin_border(),
               number_format=number_format)
    return cell

def make_formula(ws, row, col, formula, number_format=NIS_FMT):
    cell = ws.cell(row=row, column=col, value=formula)
    style_cell(cell,
               fill=FORMULA_FILL,
               font=font_formula(),
               alignment=align_right(),
               border=thin_border(),
               number_format=number_format)
    return cell

def make_label(ws, row, col, text, bold=False, fill=None):
    cell = ws.cell(row=row, column=col, value=text)
    f = font_bold() if bold else font_regular()
    style_cell(cell,
               fill=fill or FORMULA_FILL,
               font=f,
               alignment=align_right(wrap=True),
               border=thin_border())
    return cell

def make_section_header(ws, row, text, col_start=2, col_end=8, fill=SECTION_FILL):
    ws.row_dimensions[row].height = 22
    cell = ws.cell(row=row, column=col_start, value=text)
    style_cell(cell,
               fill=fill,
               font=font_section(),
               alignment=align_right(),
               border=thick_border())
    ws.merge_cells(start_row=row, start_column=col_start,
                   end_row=row, end_column=col_end)
    return cell

def make_subtotal_row(ws, row, label, bank_formula, bond_formula):
    ws.row_dimensions[row].height = 18
    lbl = ws.cell(row=row, column=2, value=label)
    style_cell(lbl, fill=SUBTOT_FILL, font=font_bold(), alignment=align_right(), border=thin_border())

    bank = ws.cell(row=row, column=3, value=bank_formula)
    style_cell(bank, fill=SUBTOT_FILL, font=font_bold(color="1F4E79"),
               alignment=align_right(), border=thin_border(), number_format=NIS_FMT)

    bond = ws.cell(row=row, column=5, value=bond_formula)
    style_cell(bond, fill=SUBTOT_FILL, font=font_bold(color="1F4E79"),
               alignment=align_right(), border=thin_border(), number_format=NIS_FMT)

    # מפריד
    sep = ws.cell(row=row, column=4)
    style_cell(sep, fill=SUBTOT_FILL, border=thin_border())
    return row

def blank_row(ws, row, height=6):
    ws.row_dimensions[row].height = height

# ── Build sheet ────────────────────────────────────────────────────────────
def build(ws):
    ws.sheet_view.rightToLeft = True

    # ── Row 1: Main title ──────────────────────────────────────────────────
    ws.row_dimensions[1].height = 32
    t = ws.cell(row=1, column=2,
                value='השוואת חלופות מימון - הלוואה בנקאית מול אג"ח ציבורי')
    style_cell(t, fill=HEADER_FILL, font=font_main_title(),
               alignment=align_right(), border=thick_border())
    ws.merge_cells("B1:H1")

    # ── Row 2: Sub-title ──────────────────────────────────────────────────
    ws.row_dimensions[2].height = 18
    st = ws.cell(row=2, column=2, value="(סכומים באלפי ₪)")
    style_cell(st, fill=HEADER_FILL, font=font_bold(color="BDD7EE"),
               alignment=align_right(), border=thick_border())
    ws.merge_cells("B2:H2")

    blank_row(ws, 3, 8)

    # ── Row 4: Column headers ──────────────────────────────────────────────
    ws.row_dimensions[4].height = 26
    lbl4 = ws.cell(row=4, column=2, value="קטגוריה")
    style_cell(lbl4, fill=SUBHDR_FILL, font=font_subheader(),
               alignment=align_right(), border=thick_border())

    bank_hdr = ws.cell(row=4, column=3, value="הלוואה בנקאית פרויקטלית")
    style_cell(bank_hdr, fill=BANK_HDR_FILL, font=font_col_header(),
               alignment=align_center(), border=thick_border())
    ws.merge_cells("C4:C4")

    sep4 = ws.cell(row=4, column=4)
    style_cell(sep4, fill=SUBHDR_FILL, border=thick_border())

    bond_hdr = ws.cell(row=4, column=5, value='אג"ח ציבורי')
    style_cell(bond_hdr, fill=BOND_HDR_FILL, font=font_col_header(),
               alignment=align_center(), border=thick_border())

    blank_row(ws, 5, 8)

    # ═══════════════════════════════════════════════════════════════════════
    # SUMMARY TABLE (rows 6-14)
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 6, "סיכום השוואתי", fill=HEADER_FILL)
    ws.row_dimensions[6].height = 22

    # Row 7: sub-headers for summary
    ws.row_dimensions[7].height = 18
    sh_lbl = ws.cell(row=7, column=2, value="מדד")
    style_cell(sh_lbl, fill=SUMMARY_FILL, font=font_bold(), alignment=align_right(), border=thin_border())
    sh_bank = ws.cell(row=7, column=3, value="הלוואה בנקאית")
    style_cell(sh_bank, fill=BANK_HDR_FILL, font=font_col_header(),
               alignment=align_center(), border=thin_border())
    sh_sep = ws.cell(row=7, column=4)
    style_cell(sh_sep, fill=SUMMARY_FILL, border=thin_border())
    sh_bond = ws.cell(row=7, column=5, value='אג"ח ציבורי')
    style_cell(sh_bond, fill=BOND_HDR_FILL, font=font_col_header(),
               alignment=align_center(), border=thin_border())

    # Summary rows - will link to detail rows below (references filled after we know row numbers)
    summary_items = [
        (8,  'סכום גיוס (אלפי ₪)',           '=C16',  '=E16',  NIS_FMT),
        (9,  'עלות ריבית שנתית (אלפי ₪)',    '=C18',  '=E18',  NIS_FMT),
        (10, 'סך עלויות חד-פעמיות (אלפי ₪)','=C56',  '=E56',  NIS_FMT),
        (11, 'סך עלויות עובדים שנתיות',      '=C59',  '=E59',  NIS_FMT),
        (12, 'סה"כ עלות כוללת',              '=C60',  '=E60',  NIS_FMT),
    ]

    for r, label, bank_f, bond_f, fmt in summary_items:
        ws.row_dimensions[r].height = 18
        is_grand = (label == 'סה"כ עלות כוללת')
        fill = GRAND_FILL if is_grand else SUMMARY_FILL
        lbl_font = font_grand_total() if is_grand else font_bold()
        val_font = font_grand_total() if is_grand else font_formula()

        lbl_c = ws.cell(row=r, column=2, value=label)
        style_cell(lbl_c, fill=fill, font=lbl_font, alignment=align_right(), border=thin_border())

        bk_c = ws.cell(row=r, column=3, value=bank_f)
        style_cell(bk_c, fill=fill, font=val_font, alignment=align_right(),
                   border=thin_border(), number_format=fmt)

        sep_c = ws.cell(row=r, column=4)
        style_cell(sep_c, fill=fill, border=thin_border())

        bd_c = ws.cell(row=r, column=5, value=bond_f)
        style_cell(bd_c, fill=fill, font=val_font, alignment=align_right(),
                   border=thin_border(), number_format=fmt)

    blank_row(ws, 13, 8)
    blank_row(ws, 14, 4)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 1: פרמטרי מימון (rows 15-19)
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 15, "פרמטרי מימון")

    rows_s1 = [
        (16, 'סכום גיוס (אלפי ₪)',  NIS_FMT, PCT_FMT, False),
        (17, 'ריבית שנתית %',       PCT_FMT, PCT_FMT, True),
    ]
    for r, label, bank_fmt, bond_fmt, is_pct in rows_s1:
        ws.row_dimensions[r].height = 18
        make_label(ws, r, 2, label)
        make_input(ws, r, 3, number_format=bank_fmt)
        ws.cell(row=r, column=4).fill = FORMULA_FILL
        make_input(ws, r, 5, number_format=bond_fmt)

    # Row 18: annual interest cost formula
    ws.row_dimensions[18].height = 18
    make_label(ws, 18, 2, 'עלות ריבית שנתית (אלפי ₪)', bold=True, fill=SUBTOT_FILL)
    bank18 = ws.cell(row=18, column=3, value='=C16*C17')
    style_cell(bank18, fill=SUBTOT_FILL, font=font_bold(color="1F4E79"),
               alignment=align_right(), border=thin_border(), number_format=NIS_FMT)
    ws.cell(row=18, column=4).fill = SUBTOT_FILL
    bond18 = ws.cell(row=18, column=5, value='=E16*E17')
    style_cell(bond18, fill=SUBTOT_FILL, font=font_bold(color="1F4E79"),
               alignment=align_right(), border=thin_border(), number_format=NIS_FMT)

    blank_row(ws, 19, 6)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 2A: חתמים ועמלות (rows 20-27)
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 20, 'א. חתמים ועמלות')

    items_2a = [
        'דמי הסדרה / עמלת חיתום',
        'דמי התחייבות / שכר דירוג',
        'דמי סוכן / דמי פרוספקט',
        'בדיקת נאותות / דמי בורסה',
        'דמי נאמן',
    ]
    for i, label in enumerate(items_2a, start=21):
        ws.row_dimensions[i].height = 18
        make_label(ws, i, 2, label)
        make_input(ws, i, 3)
        ws.cell(row=i, column=4).fill = FORMULA_FILL
        make_input(ws, i, 5)

    make_subtotal_row(ws, 26, 'סה"כ חתמים ועמלות', '=SUM(C21:C25)', '=SUM(E21:E25)')
    blank_row(ws, 27, 6)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 2B: משפטי (rows 28-36)
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 28, 'ב. משפטי')

    items_2b = [
        'ייעוץ משפטי - לווה / מנפיק',
        'ייעוץ משפטי - מלווה / חתם',
        'הגשות רגולטוריות',
        'עריכת פרוספקט',
        'מסמכי בטוחות',
        'בחינת אמות מידה פיננסיות',
    ]
    for i, label in enumerate(items_2b, start=29):
        ws.row_dimensions[i].height = 18
        make_label(ws, i, 2, label)
        make_input(ws, i, 3)
        ws.cell(row=i, column=4).fill = FORMULA_FILL
        make_input(ws, i, 5)

    make_subtotal_row(ws, 35, 'סה"כ משפטי', '=SUM(C29:C34)', '=SUM(E29:E34)')
    blank_row(ws, 36, 6)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 2C: חשבונאי (rows 37-44)
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 37, 'ג. חשבונאי')

    items_2c = [
        'שכר רואה חשבון',
        'בדיקת נאותות חשבונאית',
        'בחינת מודל פיננסי',
        'הקמת מערך דיווח',
        'עלויות דיווח שוטף',
    ]
    for i, label in enumerate(items_2c, start=38):
        ws.row_dimensions[i].height = 18
        make_label(ws, i, 2, label)
        make_input(ws, i, 3)
        ws.cell(row=i, column=4).fill = FORMULA_FILL
        make_input(ws, i, 5)

    make_subtotal_row(ws, 43, 'סה"כ חשבונאי', '=SUM(C38:C42)', '=SUM(E38:E42)')
    blank_row(ws, 44, 6)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 2D: גיוס עובדים נדרש (rows 45-55)
    # Layout:
    #   B=תפקיד  C=שכר חודשי  D=נלוות%  E=עלות שנתית  | F=שכר חודשי  G=נלוות%  H=עלות שנתית
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 45, 'ד. גיוס עובדים נדרש', fill=SECTION_FILL)

    # Row 46: alternative block headers
    ws.row_dimensions[46].height = 20
    bk_blk = ws.cell(row=46, column=3, value='הלוואה בנקאית פרויקטלית')
    style_cell(bk_blk, fill=BANK_HDR_FILL, font=font_col_header(),
               alignment=align_center(), border=thick_border())
    ws.merge_cells("C46:E46")

    sep46 = ws.cell(row=46, column=4)  # inside merge
    bd_blk = ws.cell(row=46, column=6, value='אג"ח ציבורי')
    style_cell(bd_blk, fill=BOND_HDR_FILL, font=font_col_header(),
               alignment=align_center(), border=thick_border())
    ws.merge_cells("F46:H46")

    lbl46 = ws.cell(row=46, column=2, value='תפקיד')
    style_cell(lbl46, fill=STAFF_HDR_FILL, font=font_subheader(),
               alignment=align_right(), border=thick_border())

    # Row 47: column sub-headers
    ws.row_dimensions[47].height = 18
    sub_hdr_data = [
        (2, 'שם תפקיד',       STAFF_HDR_FILL),
        (3, 'שכר חודשי',      BANK_HDR_FILL),
        (4, 'עלויות נלוות %', BANK_HDR_FILL),
        (5, 'עלות שנתית',     BANK_HDR_FILL),
        (6, 'שכר חודשי',      BOND_HDR_FILL),
        (7, 'עלויות נלוות %', BOND_HDR_FILL),
        (8, 'עלות שנתית',     BOND_HDR_FILL),
    ]
    for col, text, fill in sub_hdr_data:
        cell = ws.cell(row=47, column=col, value=text)
        style_cell(cell, fill=fill, font=font_bold(color="1F4E79" if fill == STAFF_HDR_FILL else "FFFFFF"),
                   alignment=align_center(), border=thin_border())

    # Bank roles: rows 48-49
    bank_roles = [
        'מנהל מימון פרויקטים',
        'רכז/ת משפטי',
    ]
    for i, role in enumerate(bank_roles, start=48):
        ws.row_dimensions[i].height = 20
        lbl = ws.cell(row=i, column=2, value=role)
        style_cell(lbl, fill=FORMULA_FILL, font=font_regular(), alignment=align_right(), border=thin_border())
        # Bank: salary (C), overhead% (D), annual formula (E)
        make_input(ws, i, 3, number_format=NIS_FMT)
        make_input(ws, i, 4, number_format=PCT_FMT)
        make_formula(ws, i, 5, f'=C{i}*12*(1+D{i})', number_format=NIS_FMT)
        # Bond columns: grey (N/A)
        for col in [6, 7, 8]:
            cell = ws.cell(row=i, column=col)
            style_cell(cell, fill=PatternFill("solid", fgColor="F2F2F2"),
                       font=font_regular(), border=thin_border())

    # Bank subtotal row 50
    ws.row_dimensions[50].height = 18
    bk_st_lbl = ws.cell(row=50, column=2, value='סה"כ עובדים - הלוואה בנקאית')
    style_cell(bk_st_lbl, fill=SUBTOT_FILL, font=font_bold(), alignment=align_right(), border=thin_border())
    bk_st_val = ws.cell(row=50, column=3, value='=SUM(E48:E49)')
    style_cell(bk_st_val, fill=SUBTOT_FILL, font=font_bold(color="1F4E79"),
               alignment=align_right(), border=thin_border(), number_format=NIS_FMT)
    for col in [4, 5, 6, 7, 8]:
        cell = ws.cell(row=50, column=col)
        style_cell(cell, fill=SUBTOT_FILL, border=thin_border())

    blank_row(ws, 51, 4)

    # Bond roles: rows 52-54
    bond_roles = [
        'קצין/ת יחסי משקיעים',
        'קצין/ת ציות',
        'CFO / גזבר',
    ]
    for i, role in enumerate(bond_roles, start=52):
        ws.row_dimensions[i].height = 20
        lbl = ws.cell(row=i, column=2, value=role)
        style_cell(lbl, fill=FORMULA_FILL, font=font_regular(), alignment=align_right(), border=thin_border())
        # Bank columns: grey (N/A)
        for col in [3, 4, 5]:
            cell = ws.cell(row=i, column=col)
            style_cell(cell, fill=PatternFill("solid", fgColor="F2F2F2"),
                       font=font_regular(), border=thin_border())
        # Bond: salary (F), overhead% (G), annual formula (H)
        make_input(ws, i, 6, number_format=NIS_FMT)
        make_input(ws, i, 7, number_format=PCT_FMT)
        make_formula(ws, i, 8, f'=F{i}*12*(1+G{i})', number_format=NIS_FMT)

    # Bond subtotal row 55
    ws.row_dimensions[55].height = 18
    bd_st_lbl = ws.cell(row=55, column=2, value='סה"כ עובדים - אג"ח ציבורי')
    style_cell(bd_st_lbl, fill=SUBTOT_FILL, font=font_bold(), alignment=align_right(), border=thin_border())
    bd_st_val = ws.cell(row=55, column=6, value='=SUM(H52:H54)')
    style_cell(bd_st_val, fill=SUBTOT_FILL, font=font_bold(color="1F4E79"),
               alignment=align_right(), border=thin_border(), number_format=NIS_FMT)
    for col in [3, 4, 5, 7, 8]:
        cell = ws.cell(row=55, column=col)
        style_cell(cell, fill=SUBTOT_FILL, border=thin_border())

    blank_row(ws, 56, 8)

    # ═══════════════════════════════════════════════════════════════════════
    # SECTION 3: סיכום עלויות (rows 57-61)
    # Note: row 59 = staffing, row 60 = grand total
    # Summary table at top references: C56/E56 = one-time, C59/E59 = staffing, C60/E60 = grand
    # ═══════════════════════════════════════════════════════════════════════
    make_section_header(ws, 57, 'סיכום עלויות')

    totals_rows = [
        (58, 'סך עלויות חד-פעמיות (חתמים + משפטי + חשבונאי)',
             '=C26+C35+C43', '=E26+E35+E43', False),
        (59, 'סך עלויות עובדים שנתיות',
             '=C50', '=E55', False),
        (60, 'סה"כ עלות כוללת (ריבית + חד-פעמי + עובדים)',
             '=C18+C58+C59', '=E18+E58+E59', True),
    ]

    # ── helper vars referenced by summary table ────────────────────────────
    # summary references: C56→C58, E56→E58 (one-time), C59→C59, E59→E59 (staff), C60→C60, E60→E60
    # But summary has =C56, =E56 for one-time → need to align.
    # We set summary row 10 = one-time → references C58/E58
    # Fix the summary formulas to match actual rows:
    #   row 10 → one-time = C58 / E58
    #   row 11 → staffing = C59 / E59
    #   row 12 → grand    = C60 / E60
    # Summary was written with =C56 etc. — update those cells now:
    ws.cell(row=10, column=3).value = '=C58'
    ws.cell(row=10, column=5).value = '=E58'
    ws.cell(row=11, column=3).value = '=C59'
    ws.cell(row=11, column=5).value = '=E59'
    ws.cell(row=12, column=3).value = '=C60'
    ws.cell(row=12, column=5).value = '=E60'
    # Bond staffing total is in column 6 (H), reference through E55:
    # E59 bond staffing → =E55 is fine since E55 = bd_st_val in col6? No!
    # Bond subtotal is in column 6 (F). Fix: bond grand should reference col6 row 55
    # Let's put a link cell in E59:
    # E59 = bond staffing = SUM(H52:H54) → already in col 6 row 55
    # So E59 must reference that: '=F55' (col F = column 6)

    for r, label, bank_f, bond_f, is_grand in totals_rows:
        ws.row_dimensions[r].height = 20
        fill = GRAND_FILL if is_grand else SUBTOT_FILL
        lbl_font = font_grand_total() if is_grand else font_bold()
        val_font = font_grand_total() if is_grand else font_bold(color="1F4E79")

        lbl_c = ws.cell(row=r, column=2, value=label)
        style_cell(lbl_c, fill=fill, font=lbl_font, alignment=align_right(wrap=True), border=thin_border())

        bk_c = ws.cell(row=r, column=3, value=bank_f)
        style_cell(bk_c, fill=fill, font=val_font, alignment=align_right(),
                   border=thin_border(), number_format=NIS_FMT)

        sep_c = ws.cell(row=r, column=4)
        style_cell(sep_c, fill=fill, border=thin_border())

        bd_c = ws.cell(row=r, column=5, value=bond_f)
        style_cell(bd_c, fill=fill, font=val_font, alignment=align_right(),
                   border=thin_border(), number_format=NIS_FMT)

        # empty cols 6-8
        for col in [6, 7, 8]:
            c = ws.cell(row=r, column=col)
            style_cell(c, fill=fill, border=thin_border())

    # Fix bond staffing reference: E59 should be =F55
    ws.cell(row=59, column=5).value = '=F55'
    # Fix bond grand total: E60 = E18 + E58 + F55
    ws.cell(row=60, column=5).value = '=E18+E58+F55'
    # Fix summary bond staffing
    ws.cell(row=11, column=5).value = '=F55'
    # Fix summary bond grand
    ws.cell(row=12, column=5).value = '=C60'   # already correct for bank
    ws.cell(row=12, column=5).value = '=E18+E58+F55'

    blank_row(ws, 61, 8)

    # ── Column widths ──────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 38
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 16
    ws.column_dimensions['E'].width = 20
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 16
    ws.column_dimensions['H'].width = 18

    # ── Freeze panes (keep header + summary visible) ───────────────────────
    ws.freeze_panes = "B14"

    # ── Print settings ─────────────────────────────────────────────────────
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # ── Legend row ─────────────────────────────────────────────────────────
    ws.row_dimensions[63].height = 18
    leg1 = ws.cell(row=63, column=2, value="מקרא:")
    style_cell(leg1, fill=FORMULA_FILL, font=font_bold(), alignment=align_right(), border=thin_border())
    leg2 = ws.cell(row=63, column=3, value="תא הזנה (יש למלא)")
    style_cell(leg2, fill=INPUT_FILL, font=font_regular(), alignment=align_right(), border=thin_border())
    leg3 = ws.cell(row=63, column=4)
    style_cell(leg3, fill=FORMULA_FILL, border=thin_border())
    leg4 = ws.cell(row=63, column=5, value="תא חישוב (נוסחה)")
    style_cell(leg4, fill=FORMULA_FILL, font=font_formula(), alignment=align_right(), border=thin_border())


def main():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'השוואת חלופות מימון'
    build(ws)
    wb.save(OUTPUT_PATH)
    print(f"נשמר: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
