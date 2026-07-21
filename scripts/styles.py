"""Shared Excel styling utilities for transition trackers."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation

# === COLORS ===
NAVY = "1F3864"
DARK_BLUE = "2E5090"
HEADER_BLUE = "4472C4"
LIGHT_BLUE = "D6E4F0"
GREEN = "70AD47"
LIGHT_GREEN = "E2EFDA"
ORANGE = "ED7D31"
LIGHT_ORANGE = "FCE4D6"
RED = "C00000"
LIGHT_RED = "FFC7CE"
YELLOW = "FFC000"
LIGHT_YELLOW = "FFF2CC"
GRAY = "808080"
LIGHT_GRAY = "F2F2F2"
WHITE = "FFFFFF"
BLACK = "000000"

# === FONTS ===
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=NAVY)
SUBTITLE_FONT = Font(name="Calibri", size=12, bold=True, color=DARK_BLUE)
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
SUBHEADER_FONT = Font(name="Calibri", size=10, bold=True, color=NAVY)
BODY_FONT = Font(name="Calibri", size=10, color=BLACK)
BODY_FONT_GRAY = Font(name="Calibri", size=10, color=GRAY)
LINK_FONT = Font(name="Calibri", size=10, color="0563C1", underline="single")

# === FILLS ===
HEADER_FILL = PatternFill(start_color=HEADER_BLUE, end_color=HEADER_BLUE, fill_type="solid")
NAVY_FILL = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
GREEN_FILL = PatternFill(start_color=GREEN, end_color=GREEN, fill_type="solid")
LIGHT_GREEN_FILL = PatternFill(start_color=LIGHT_GREEN, end_color=LIGHT_GREEN, fill_type="solid")
ORANGE_FILL = PatternFill(start_color=ORANGE, end_color=ORANGE, fill_type="solid")
LIGHT_ORANGE_FILL = PatternFill(start_color=LIGHT_ORANGE, end_color=LIGHT_ORANGE, fill_type="solid")
RED_FILL = PatternFill(start_color=RED, end_color=RED, fill_type="solid")
LIGHT_RED_FILL = PatternFill(start_color=LIGHT_RED, end_color=LIGHT_RED, fill_type="solid")
LIGHT_BLUE_FILL = PatternFill(start_color=LIGHT_BLUE, end_color=LIGHT_BLUE, fill_type="solid")
LIGHT_YELLOW_FILL = PatternFill(start_color=LIGHT_YELLOW, end_color=LIGHT_YELLOW, fill_type="solid")
LIGHT_GRAY_FILL = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")
WHITE_FILL = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")

# === ALIGNMENT ===
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)

# === BORDERS ===
THIN_BORDER = Border(
    left=Side(style="thin", color=GRAY),
    right=Side(style="thin", color=GRAY),
    top=Side(style="thin", color=GRAY),
    bottom=Side(style="thin", color=GRAY),
)
BOTTOM_BORDER = Border(bottom=Side(style="medium", color=NAVY))


def setup_sheet(ws, title, headers, col_widths=None):
    """Standard sheet setup: title row + header row + formatting."""
    ws.sheet_properties.tabColor = HEADER_BLUE

    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 35

    # Header row
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    ws.row_dimensions[2].height = 30

    # Column widths
    if col_widths:
        for col_idx, width in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Freeze panes below header
    ws.freeze_panes = "A3"

    # Auto-filter
    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{ws.max_row or 100}"

    return 3  # first data row


def write_data_rows(ws, start_row, data, num_cols=None):
    """Write rows of data with standard body formatting."""
    for row_idx, row_data in enumerate(data, start_row):
        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = BODY_FONT
            cell.alignment = LEFT_WRAP
            cell.border = THIN_BORDER
        # Alternate row shading
        if row_idx % 2 == 0:
            for col_idx in range(1, (num_cols or len(row_data)) + 1):
                ws.cell(row=row_idx, column=col_idx).fill = LIGHT_GRAY_FILL
    return start_row + len(data)


def add_status_validation(ws, col_letter, start_row, end_row, options=None):
    """Add dropdown data validation for status columns."""
    if options is None:
        options = "Not Started,In Progress,Completed,Delayed,At Risk,Blocked"
    else:
        options = ",".join(options)
    dv = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True)
    dv.error = "Please select a valid status"
    dv.errorTitle = "Invalid Status"
    dv.prompt = "Select status"
    dv.promptTitle = "Status"
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{start_row}:{col_letter}{end_row}")


def add_rag_validation(ws, col_letter, start_row, end_row):
    """Add RAG status dropdown."""
    add_status_validation(ws, col_letter, start_row, end_row, ["Green", "Amber", "Red"])


def add_percent_validation(ws, col_letter, start_row, end_row):
    """Add percentage data validation."""
    dv = DataValidation(type="whole", operator="between", formula1="0", formula2="100")
    dv.error = "Enter a number between 0 and 100"
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{start_row}:{col_letter}{end_row}")


def add_conditional_rag(ws, col_letter, start_row, end_row):
    """Add conditional formatting for RAG status cells."""
    green_rule = CellIsRule(operator="equal", formula=['"Green"'],
                           fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
                           font=Font(color="006100"))
    amber_rule = CellIsRule(operator="equal", formula=['"Amber"'],
                            fill=PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),
                            font=Font(color="9C6500"))
    red_rule = CellIsRule(operator="equal", formula=['"Red"'],
                          fill=LIGHT_RED_FILL, font=Font(color="9C0006"))
    rng = f"{col_letter}{start_row}:{col_letter}{end_row}"
    ws.conditional_formatting.add(rng, green_rule)
    ws.conditional_formatting.add(rng, amber_rule)
    ws.conditional_formatting.add(rng, red_rule)


def add_status_conditional(ws, col_letter, start_row, end_row):
    """Add conditional formatting for status cells."""
    rules = [
        ("Completed", "C6EFCE", "006100"),
        ("In Progress", "D6E4F0", "2E5090"),
        ("Not Started", "F2F2F2", "808080"),
        ("Delayed", "FFEB9C", "9C6500"),
        ("At Risk", "FCE4D6", "C65911"),
        ("Blocked", "FFC7CE", "9C0006"),
    ]
    rng = f"{col_letter}{start_row}:{col_letter}{end_row}"
    for status, bg, fg in rules:
        rule = CellIsRule(operator="equal", formula=[f'"{status}"'],
                          fill=PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
                          font=Font(color=fg))
        ws.conditional_formatting.add(rng, rule)


def add_section_header(ws, row, col_start, col_end, text):
    """Add a merged section header row."""
    ws.merge_cells(start_row=row, start_column=col_start, end_row=row, end_column=col_end)
    cell = ws.cell(row=row, column=col_start, value=text)
    cell.font = SUBTITLE_FONT
    cell.fill = LIGHT_BLUE_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = BOTTOM_BORDER
    ws.row_dimensions[row].height = 25
    return row + 1
