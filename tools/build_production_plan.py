"""
Builds the Production Plan workbook (template with fictional sample data).

    python tools/build_production_plan.py [output.xlsx]

Everything the reader sees is formula-driven from the input sheets
(Projects, Milestones, Risks & Issues, Team, Change Log, Settings), so the
workbook keeps working after it is generated: add a row, and the Dashboard
and Timeline update.
"""
import sys
import re
import textwrap
import json
import datetime as dt

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter as L
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.chart import DoughnutChart, BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import (Paragraph, ParagraphProperties,
                                   CharacterProperties, Font as DFont)
from openpyxl.worksheet.properties import PageSetupProperties

_args = [a for a in sys.argv[1:]]
DATA_FILE = None
if "--data" in _args:
    i = _args.index("--data")
    DATA_FILE = _args[i + 1]
    del _args[i:i + 2]
LANG = "en"
if "--lang" in _args:
    i = _args.index("--lang")
    LANG = _args[i + 1]
    del _args[i:i + 2]
assert LANG in ("en", "ar"), "--lang must be en or ar"
AR = LANG == "ar"
OUT = _args[0] if _args else ("Production_Plan_Template_AR.xlsx" if AR else "Production_Plan_Template.xlsx")

# --------------------------------------------------------------------------
# Palette
# --------------------------------------------------------------------------
NAVY = "0E2841"       # banner / primary
NAVY2 = "1B3A5C"
TEAL = "156082"       # input headers / accent
SLATE = "4A5568"      # automatic-column headers
BG = "F2F4F7"         # dashboard background
WHITE = "FFFFFF"
LINE = "D9DEE5"
LINE2 = "E9EDF2"
TEXT = "1F2937"
MUTED = "6B7280"
CALC_FILL = "F5F7FA"
INPUT_HINT = "EAF3F8"

HEALTH = {  # name: (strong, tint, text, gantt_done, gantt_remaining)
    "On Track":    ("1E8E4E", "DDF2E5", "17663A", "1E8E4E", "A7DDBC"),
    "At Risk":     ("E3A008", "FFF4D1", "8A5A00", "D99A06", "F7DC8A"),
    "Delayed":     ("D23C3C", "FBE1E1", "A11D1D", "D23C3C", "F2A9A9"),
    "Not Started": ("94A3B8", "EEF1F5", "475569", "94A3B8", "CBD5E1"),
    "Completed":   ("2F6FB5", "DCE9F7", "1F4F86", "2F6FB5", "A9C6E8"),
    "Cancelled":   ("6B7280", "E5E7EB", "4B5563", "9CA3AF", "D1D5DB"),
}
HEALTH_ORDER = ["Delayed", "At Risk", "On Track", "Not Started", "Completed", "Cancelled"]
STATUS = {  # name: (tint, text)
    "Not Started": ("EEF1F5", "475569"),
    "In Progress": ("DDF0F6", "0E5C7A"),
    "In Review":   ("ECE6F8", "5B3A9E"),
    "Rework":      ("FDE8D7", "A04A0B"),
    "On Hold":     ("F1ECE0", "6B5B2E"),
    "Completed":   ("DCE9F7", "1F4F86"),
    "Cancelled":   ("E5E7EB", "4B5563"),
}
STATUS_LIST = list(STATUS)
ACTIVE_STATUSES = ["In Progress", "In Review", "Rework", "On Hold"]
PRIORITY = {  # name: (tint, text)
    "Critical": ("FBE1E1", "9B1C1C"),
    "High":     ("FDEBD3", "A54B00"),
    "Medium":   ("E3EEF8", "1F4F86"),
    "Low":      ("EEF1F5", "4B5563"),
}
PRIORITY_LIST = list(PRIORITY)

DATE_FMT = "dd/mm/yyyy" if AR else "dd-mmm-yy"  # Arabic: numeric (month names follow the locale/calendar)
DEADLINE_FMT = '0" days left";[Red]0" days late";"Due today"'

# capacities
P0, P1 = 7, 66          # Projects data rows (60 projects)
M0, M1 = 7, 106         # Milestones rows (100)
R0, R1 = 7, 56          # Risks rows (50)
T0, T1 = 7, 31          # Team rows (25)
C0, C1 = 7, 56          # Change log rows (50)
NPROJ = P1 - P0 + 1
WEEKS = 52



# --------------------------------------------------------------------------
# Style helpers
# --------------------------------------------------------------------------
def F(size=10, bold=False, color=TEXT, italic=False, name="Arial"):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)


def FILL(c):
    return PatternFill("solid", fgColor=c)


def S(c=LINE, style="thin"):
    return Side(style=style, color=c)


def AL(h="left", v="center", wrap=False, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)


def block(ws, r1, c1, r2=None, c2=None, value=None, font=None, fill=None,
          align=None, top=None, bottom=None, left=None, right=None, fmt=None):
    """Merge (if >1 cell), then style every cell and set the anchor value."""
    r2 = r2 or r1
    c2 = c2 or c1
    if (r1, c1) != (r2, c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            if fill:
                cell.fill = fill
            if any([top, bottom, left, right]):
                cell.border = Border(top=top if r == r1 else None,
                                     bottom=bottom if r == r2 else None,
                                     left=left if c == c1 else None,
                                     right=right if c == c2 else None)
    a = ws.cell(r1, c1)
    if value is not None:
        a.value = value
    if font:
        a.font = font
    if align:
        a.alignment = align
    if fmt:
        a.number_format = fmt
    return a


def paint(ws, r1, c1, r2, c2, fill):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).fill = fill


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def banner(ws, title, subtitle, c1, c2, row=2):
    ws.row_dimensions[row].height = 34
    ws.row_dimensions[row + 1].height = 20
    block(ws, row, c1, row, c2, title, F(18, True, WHITE), FILL(NAVY), AL("left", "center", indent=1))
    block(ws, row + 1, c1, row + 1, c2, subtitle, F(9.5, False, "C9D6E6"), FILL(NAVY), AL("left", "top", indent=1))
    ws.row_dimensions[row + 2].height = 4
    paint(ws, row + 2, c1, row + 2, c2, FILL(TEAL))


def header_row(ws, row, c1, headers, fill_color, height=32, notes=None):
    ws.row_dimensions[row].height = height
    for i, h in enumerate(headers):
        c = ws.cell(row, c1 + i, h)
        c.font = F(9, True, WHITE)
        c.fill = FILL(fill_color)
        c.alignment = AL("center", "center", wrap=True)
        c.border = Border(left=S("FFFFFF"), right=S("FFFFFF"))
        if notes and h in notes:
            cm = Comment(notes[h], "Production Plan")
            cm.width, cm.height = 300, 130
            c.comment = cm


def cf(ws, rng, formula, fill=None, font=None, border=None, stop=False):
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=[formula], fill=fill, font=font, border=border, stopIfTrue=stop))


def dv_list(ws, rng, source, strict=True, title=None, prompt=None, err=None):
    if source.startswith("="):
        source = source[1:]  # OOXML stores the formula without "="
    dv = DataValidation(type="list", formula1=source, allow_blank=True)
    dv.showErrorMessage = strict
    dv.errorStyle = "stop" if strict else "information"
    if err:
        dv.error, dv.errorTitle = err, "Please pick from the list"
    if prompt:
        dv.prompt, dv.promptTitle, dv.showInputMessage = prompt, title or "", True
    dv.add(rng)
    ws.add_data_validation(dv)


def dv_date(ws, rng, prompt):
    dv = DataValidation(type="date", operator="between",
                        formula1="DATE(2020,1,1)", formula2="DATE(2040,12,31)", allow_blank=True)
    dv.error, dv.errorTitle, dv.showErrorMessage = "Enter a date, e.g. 15/12/2026", "Date expected", True
    dv.prompt, dv.promptTitle, dv.showInputMessage = prompt, "Date", True
    for part in rng.split():
        dv.add(part)
    ws.add_data_validation(dv)


def name(wb, nm, ref):
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)


def setup_print(ws, landscape=True, fit_width=True, paper=9):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = paper
    if fit_width:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddFooter.left.text = "&8&A"
    ws.oddFooter.right.text = "&8Page &P of &N"


def ix(sheet, col, rowexpr="ROW()"):
    """Row-aligned lookup that survives row deletions: INDEX(Sheet!$X:$X,ROW())."""
    return f"INDEX({sheet}!${col}:${col},{rowexpr})"


def rich(sz=900, bold=False, color=MUTED):
    cp = CharacterProperties(sz=sz, b=bold, solidFill=color, latin=DFont(typeface="Arial"),
                             cs=DFont(typeface="Arial"))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def chart_frame(ch):
    ch.roundedCorners = False
    ch.graphical_properties = GraphicalProperties(solidFill=WHITE, ln=LineProperties(noFill=True))


MONTHS = '"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"'


def year_lbl(col):
    """Year under the Gantt month name: '27 in English, 2027 in Arabic."""
    return f"YEAR({col}$7)" if AR else f'"\'"&RIGHT(YEAR({col}$7),2)'


def month_label(ref):
    return f'CHOOSE(MONTH({ref}),{MONTHS})&" "&RIGHT(YEAR({ref}),2)'


# --------------------------------------------------------------------------
# SAMPLE DATA - entirely fictional, so the template shows how every view
# looks. Replace it in the workbook (see the Guide sheet).
# A JSON file passed with --data overrides any block below (used by tests).
# --------------------------------------------------------------------------
d = dt.date
SETTINGS = {
    "department": "[Department name]",
    "title": "Production Plan",
    "period": "[Reporting period]",
    "status_date": d(2026, 12, 31),
    "lookahead": 30,
    "timeline_start": None,
    "weekend": "Fri-Sat",
    "prepared_by": None,
    "amber": 0.10,
    "red": 0.20,
}
TEAM = [  # name, role, capacity (max active projects)
    ("Team Member 1", "Project Manager", 4),
    ("Team Member 2", "AR/VR Developer", 3),
    ("Team Member 3", "Video Producer", 3),
    ("Team Member 4", "3D Artist", 2),
    ("Team Member 5", "Instructional Designer", 3),
]
PROJECTS = [
    # name, program, type, lead, priority, phase, status, start, end, forecast/actual end, % complete, notes
    ("Project Alpha", "Program A", "AR Experience", "Team Member 1", "High", "Production", "In Progress",
     d(2026, 10, 1), d(2027, 2, 28), None, 0.65, "Sample: scenes 6-10 in production."),
    ("Project Bravo", "Program A", "VR Experience", "Team Member 2", "Critical", "Production", "In Progress",
     d(2026, 9, 15), d(2027, 1, 31), d(2027, 2, 28), 0.50, "Sample: scope increased - change request pending."),
    ("Project Charlie", "Program B", "Video Production", "Team Member 3", "Medium", "Review & QA", "In Review",
     d(2026, 11, 1), d(2027, 1, 15), None, 0.85, "Sample: with the reviewer for comments."),
    ("Project Delta", "Program B", "Interactive Content", "Team Member 4", "High", "Post-Production", "Rework",
     d(2026, 10, 1), d(2027, 1, 20), None, 0.80, "Sample: fixing review comments."),
    ("Project Echo", "Program C", "3D Model Library", "Team Member 4", "Low", "Production", "On Hold",
     d(2026, 11, 15), d(2027, 3, 31), None, 0.20, "Sample: paused pending a budget decision."),
    ("Project Foxtrot", "Program C", "Application", "Team Member 1", "Medium", "Closed", "Completed",
     d(2026, 8, 1), d(2026, 11, 30), d(2026, 12, 10), 1.00, "Sample: delivered 10 days late."),
    ("Project Golf", "Program A", "XR Experience", "Team Member 2", "High", "Closed", "Completed",
     d(2026, 7, 1), d(2026, 10, 31), d(2026, 10, 31), 1.00, "Sample: delivered on time."),
    ("Project Hotel", "Program B", "E-Learning Module", "Team Member 3", "Medium", "Initiation", "Not Started",
     d(2027, 1, 10), d(2027, 4, 30), None, None, "Sample: kick-off planned."),
    ("Project India", "Program C", "Graphics & Animation", "Team Member 5", "Low", "Pre-Production", "In Progress",
     d(2026, 12, 1), d(2027, 3, 15), None, 0.25, "Sample: style frames in progress."),
    ("Project Juliet", "Program A", "AR Experience", "Team Member 5", "Critical", "Initiation", "Not Started",
     d(2027, 2, 1), d(2027, 5, 31), None, None, ""),
    ("Project Kilo", "Program B", "Video Production", "Team Member 1", "Medium", "Post-Production", "In Progress",
     d(2026, 11, 1), d(2027, 1, 25), None, 0.70, "Sample: final edit."),
    ("Project Lima", "Program C", "Other", "Team Member 3", "Low", "Closed", "Cancelled",
     d(2026, 9, 1), d(2026, 12, 15), None, 0.30, "Sample: cancelled by the sponsor."),
    ("Project Mike", "Program A", "Video Production", "Team Member 4", "High", "Delivery", "In Progress",
     d(2026, 9, 1), d(2026, 12, 15), None, 0.85, "Sample: awaiting final approval."),
]
MILESTONES = [  # project, milestone, planned, actual, owner, notes
    ("Project Alpha", "Storyboard approval", d(2026, 10, 20), d(2026, 10, 18), "Team Member 1", ""),
    ("Project Alpha", "Beta review", d(2027, 1, 20), None, "Team Member 1", ""),
    ("Project Bravo", "Prototype sign-off", d(2026, 11, 30), d(2026, 12, 14), "Team Member 2", ""),
    ("Project Delta", "SME review complete", d(2026, 12, 20), None, "Team Member 4", ""),
    ("Project Hotel", "Script approval", d(2027, 2, 15), None, "Team Member 3", ""),
    ("Project Kilo", "Final cut approval", d(2027, 1, 18), None, "Team Member 1", ""),
]
RISKS = [
    # type, project, description, P, I, owner, response, due, status, raised
    ("Risk", "Project Bravo", "Sample: the key reviewer has limited availability in January.",
     4, 4, "Team Member 2", "Book review slots now; agree a backup reviewer.", d(2027, 1, 10), "Open", d(2026, 12, 1)),
    ("Issue", "Project Mike", "Sample: final approval is pending and the planned end date has passed.",
     5, 3, "Team Member 4", "Escalate to the sponsor; enter a forecast end date.", d(2027, 1, 7), "Open", d(2026, 12, 16)),
    ("Dependency", "Project Delta", "Sample: needs 3D assets from Project Echo, which is on hold.",
     3, 4, "Team Member 4", "Agree placeholder assets so Delta can continue.", d(2027, 1, 15), "Open", d(2026, 12, 5)),
    ("Risk", "Portfolio", "Sample: Team Member 4 leads three active projects against a capacity of two.",
     4, 3, "Team Member 1", "Rebalance assignments on the Team sheet.", d(2027, 1, 5), "In Progress", d(2026, 12, 20)),
    ("Risk", "Project Echo", "Sample: the budget decision may slip to next quarter.",
     3, 3, "Team Member 4", "Raise it at the next steering meeting.", None, "Monitoring", d(2026, 11, 20)),
    ("Assumption", "Portfolio", "Sample: VR test hardware is available from February.",
     2, 3, "Team Member 2", "Confirm the delivery date with IT.", None, "Open", d(2026, 12, 1)),
    ("Issue", "Project Foxtrot", "Sample: delivered 10 days late after rework.",
     5, 2, "Team Member 1", "Lessons learned recorded.", None, "Closed", d(2026, 12, 10)),
]
CHANGES = [
    # date, project, type, description, reason, impact days, requested by, approved by, decision, decision date
    (d(2026, 12, 5), "Project Bravo", "Schedule",
     "Sample: move the end date from 31-Jan-27 to 28-Feb-27 after two extra scenes were added.",
     "Client requested additional scenes.", 28, "Team Member 2", "", "Pending", None),
    (d(2026, 11, 10), "Project Echo", "Resource", "Sample: pause the project until the budget is confirmed.",
     "Budget not yet approved.", 0, "Team Member 4", "Sponsor", "Approved", d(2026, 11, 12)),
]
TYPES = ["AR Experience", "VR Experience", "XR Experience", "Video Production", "3D Model Library",
         "Interactive Content", "Application", "Graphics & Animation", "E-Learning Module", "Other"]
PHASES = ["Initiation", "Pre-Production", "Production", "Post-Production", "Review & QA", "Delivery", "Closed"]
PROGRAMS = ["Program A", "Program B", "Program C"]
HOLIDAYS = []  # (name, date)


def _dates(v):
    """Turn ISO date strings from a JSON data file back into dates."""
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
        return dt.date.fromisoformat(v)
    if isinstance(v, list):
        return tuple(_dates(x) for x in v)
    if isinstance(v, dict):
        return {k: _dates(x) for k, x in v.items()}
    return v


if DATA_FILE:
    with open(DATA_FILE) as fh:
        _over = json.load(fh)
    for _k, _v in _over.items():
        _v = _dates(_v)
        if _k == "settings":
            SETTINGS.update(_v)
        else:
            globals()[_k.upper()] = list(_v)
assert len(PROJECTS) <= 60 and len(MILESTONES) <= 100 and len(RISKS) <= 50 and len(TEAM) <= 25


# ==========================================================================
wb = Workbook()
ws_dash = wb.active
ws_dash.title = "Dashboard"
ws_proj = wb.create_sheet("Projects")
ws_tl = wb.create_sheet("Timeline")
ws_ms = wb.create_sheet("Milestones")
ws_rk = wb.create_sheet("Risks & Issues")
ws_team = wb.create_sheet("Team")
ws_chg = wb.create_sheet("Change Log")
ws_set = wb.create_sheet("Settings")
ws_guide = wb.create_sheet("Guide")
ws_calc = wb.create_sheet("Calc")
RK = "'Risks & Issues'"

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
ws_dash.sheet_properties.tabColor = NAVY
ws_tl.sheet_properties.tabColor = NAVY
for ws in (ws_proj, ws_ms, ws_rk, ws_team, ws_chg):
    ws.sheet_properties.tabColor = TEAL
ws_set.sheet_properties.tabColor = "8A94A6"
ws_guide.sheet_properties.tabColor = "1E8E4E"

# ==========================================================================
# SETTINGS
# ==========================================================================
ws = ws_set
widths(ws, {"A": 2, "B": 36, "C": 24, "D": 78, "E": 3, "F": 24, "G": 22, "H": 22,
            "I": 3, "J": 28, "K": 14, "L": 10})
banner(ws, "Settings & Lists",
       "Report settings, health thresholds and the dropdown lists used across the workbook. "
       "White cells are editable; grey cells calculate automatically.", 2, 11)


def section(ws, row, c1, c2, text, color=NAVY):
    ws.row_dimensions[row].height = 22
    block(ws, row, c1, row, c2, text, F(10, True, color), None, AL("left", "bottom"),
          bottom=S(TEAL, "medium"))


section(ws, 5, 2, 4, "REPORT SETTINGS")
settings_rows = [
    # row, label, value, note, is_input, fmt
    (6, "Department / team name", SETTINGS["department"], "Shown in every report header.", True, None),
    (7, "Plan title", SETTINGS["title"], "", True, None),
    (8, "Reporting period", SETTINGS["period"], "Free text shown on the Dashboard (e.g. 'January 2027', 'Q1 2027').", True, None),
    (9, "Status date (data date)", SETTINGS["status_date"],
     "Date your progress figures are valid for. Leave BLANK to always use today's date.", True, DATE_FMT),
    (10, "Effective status date", "=IF(C9=\"\",TODAY(),C9)", "Automatic - used by every calculation.", False, DATE_FMT),
    (11, "Look-ahead window (days)", SETTINGS["lookahead"], "How far ahead the Dashboard looks for deliveries, kick-offs and milestones.", True, "0"),
    (12, "Timeline start (optional)", SETTINGS["timeline_start"],
     "Blank = earliest project start (at most 26 weeks before the status date).", True, DATE_FMT),
    (13, "Effective timeline start", None, "Automatic - first day of the work week.", False, DATE_FMT),
    (14, "Weekend", SETTINGS["weekend"], "Used for working-day counts and to align Timeline weeks.", True, None),
    (15, "Weekend shift (helper)", '=MATCH(C14,{"Sat-Sun","Fri-Sat","Thu-Fri"},0)-1', "Automatic.", False, "0"),
    (16, "Prepared by", SETTINGS["prepared_by"], "Optional - shown in the Dashboard footer.", True, None),
]
for row, label, value, note, is_input, fmt in settings_rows:
    ws.row_dimensions[row].height = 20
    ws.cell(row, 2, label).font = F(10, False, TEXT)
    c = ws.cell(row, 3, value)
    c.font = F(10, is_input, TEXT if is_input else MUTED)
    c.fill = FILL(WHITE if is_input else CALC_FILL)
    c.border = Border(top=S(), bottom=S(), left=S(), right=S())
    c.alignment = AL("center")
    if fmt:
        c.number_format = fmt
    ws.cell(row, 4, note).font = F(9, False, MUTED, italic=True)
    for col in (2, 4):
        ws.cell(row, col).alignment = AL("left", "center", wrap=(col == 4))
        ws.cell(row, col).border = Border(bottom=S(LINE2))
week_start_day = "CHOOSE($C$15+1,2,1,7)"  # Sat-Sun -> Mon, Fri-Sat -> Sun, Thu-Fri -> Sat
anchor = f"MAX(MIN(Projects!$J${P0}:$J${P1}),$C$10-182)"
ws["C13"] = (f"=IF($C$12<>\"\",$C$12-MOD(WEEKDAY($C$12,1)-{week_start_day},7),"
             f"IF(COUNT(Projects!$J${P0}:$J${P1})=0,$C$10-MOD(WEEKDAY($C$10,1)-{week_start_day},7),"
             f"{anchor}-MOD(WEEKDAY({anchor},1)-{week_start_day},7)))")
dv_list(ws, "C14", '"Fri-Sat,Sat-Sun,Thu-Fri"', True, "Weekend", "Pick your organisation's weekend.")
dv_date(ws, "C9 C12", "Enter a date, or leave blank.")
dvl = DataValidation(type="whole", operator="between", formula1="0", formula2="365", allow_blank=True)
dvl.error, dvl.showErrorMessage = "Enter a number of days between 0 and 365.", True
dvl.add("C11")
ws.add_data_validation(dvl)

section(ws, 18, 2, 4, "HEALTH (RAG) THRESHOLDS")
for row, label, val, note in [
    (19, "At Risk when behind plan by at least", SETTINGS["amber"],
     "Variance = % complete minus % of time elapsed. 10 points behind or more turns amber."),
    (20, "Delayed when behind plan by at least", SETTINGS["red"],
     "20 points behind or more turns red. Past the planned end (not completed) is always Delayed."),
]:
    ws.row_dimensions[row].height = 20
    ws.cell(row, 2, label).font = F(10)
    c = ws.cell(row, 3, val)
    c.font, c.number_format, c.alignment = F(10, True), "0%", AL("center")
    c.border = Border(top=S(), bottom=S(), left=S(), right=S())
    ws.cell(row, 4, note).font = F(9, False, MUTED, italic=True)
    ws.cell(row, 4).alignment = AL("left", "center", wrap=True)
    ws.cell(row, 2).alignment = AL("left", "center")
dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1")
dv.error, dv.errorTitle, dv.showErrorMessage = "Enter a percentage between 0% and 100%, e.g. 10%.", "Percentage", True
dv.add("C19:C20")
ws.add_data_validation(dv)
ws.row_dimensions[21].height = 20
block(ws, 21, 2, 21, 4,
      "Also: Rework, On Hold or a forecast end later than the baseline = at least At Risk. Full rules: Guide.",
      F(9, False, MUTED, italic=True), None, AL("left", "center", wrap=True))

# Editable lists
section(ws, 5, 6, 8, "DROPDOWN LISTS (add, rename or remove freely)")
for i, (hdr, items) in enumerate([("Deliverable Types", TYPES), ("Production Phases", PHASES),
                                   ("Programs / Books", PROGRAMS)]):
    col = 6 + i
    c = ws.cell(6, col, hdr)
    c.font, c.fill, c.alignment = F(9, True, WHITE), FILL(TEAL), AL("center")
    for r in range(7, 27):
        cell = ws.cell(r, col, items[r - 7] if r - 7 < len(items) else None)
        cell.font = F(10)
        cell.border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
# List_Type / List_Phase / List_Program / List_Team are defined with the Calc sheet (gap-proof lists)
ws.row_dimensions[27].height = 44
block(ws, 27, 6, 27, 8, "Add new items in the empty cells below each list. Blank cells are skipped in the dropdowns. "
      "Keep the starting phase first and the closing phase last: the Data Check uses them.",
      F(9, False, MUTED, italic=True), None, AL("left", "center", wrap=True))

section(ws, 5, 10, 11, "PUBLIC HOLIDAYS")
for col, hdr in ((10, "Holiday"), (11, "Date")):
    c = ws.cell(6, col, hdr)
    c.font, c.fill, c.alignment = F(9, True, WHITE), FILL(TEAL), AL("center")
for r in range(7, 37):
    h = HOLIDAYS[r - 7] if r - 7 < len(HOLIDAYS) else (None, None)
    ws.cell(r, 10, h[0]).font = F(10)
    c = ws.cell(r, 11, h[1])
    c.font, c.number_format, c.alignment = F(10), DATE_FMT, AL("center")
    for col in (10, 11):
        ws.cell(r, col).border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
    ws.cell(r, 12, f"=IF(ISNUMBER(K{r}),K{r}+$C$15,1)")
ws.column_dimensions["L"].hidden = True
dv_date(ws, "K7:K36", "Holiday date (excluded from working-day counts).")
ws.row_dimensions[37].height = 20
block(ws, 37, 10, 37, 11, "Excluded from working-day counts.",
      F(9, False, MUTED, italic=True), None, AL("left", "center", wrap=True))

for r in range(6, 38):
    if ws.row_dimensions[r].height is None:
        ws.row_dimensions[r].height = 18
name(wb, "StatusDate", "Settings!$C$10")
name(wb, "LookAhead", "Settings!$C$11")
name(wb, "GanttStart", "Settings!$C$13")
name(wb, "WkShift", "Settings!$C$15")
name(wb, "AmberPts", "Settings!$C$19")
name(wb, "RedPts", "Settings!$C$20")
name(wb, "HolidaysShifted", "Settings!$L$7:$L$36")
ws.freeze_panes = "A5"
setup_print(ws)

# ==========================================================================
# TEAM
# ==========================================================================
ws = ws_team
widths(ws, {"A": 2, "B": 26, "C": 24, "D": 14, "E": 13, "F": 13, "G": 13, "H": 18, "I": 17})
banner(ws, "Team & Workload",
       "List your team once: names appear in the 'Project Lead' dropdowns. Workload is counted automatically "
       "from active projects.", 2, 9)
ws.row_dimensions[5].height = 20
block(ws, 5, 2, 5, 4, "TEAM  -  type here", F(9, True, TEAL), None, AL("left", "bottom"), bottom=S(TEAL, "medium"))
block(ws, 5, 5, 5, 9, "WORKLOAD  -  automatic", F(9, True, SLATE), None, AL("left", "bottom"), bottom=S(SLATE, "medium"))
header_row(ws, 6, 2, ["Name", "Role", "Capacity\n(max active projects)"], TEAL, 34)
header_row(ws, 6, 5, ["Active Projects", "Critical / High", "At Risk / Delayed", "Load", "Load Status"], SLATE, 34)
for r in range(T0, T1 + 1):
    ws.row_dimensions[r].height = 19
    if r - T0 < len(TEAM):
        for j, v in enumerate(TEAM[r - T0]):
            ws.cell(r, 2 + j, v if v != "" else None)
    for col in range(2, 10):
        c = ws.cell(r, col)
        c.font = F(10)
        c.border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
        c.alignment = AL("left" if col <= 3 else "center")
        if col >= 5:
            c.fill = FILL(CALC_FILL)
    nm = f"$B{r}"
    ws.cell(r, 5, f'=IF({nm}="","",COUNTIFS(Projects!$F${P0}:$F${P1},{nm},Calc!$K${P0}:$K${P1},1))')
    ws.cell(r, 6, f'=IF({nm}="","",COUNTIFS(Projects!$F${P0}:$F${P1},{nm},Projects!$G${P0}:$G${P1},"Critical",Calc!$S${P0}:$S${P1},1)'
                  f'+COUNTIFS(Projects!$F${P0}:$F${P1},{nm},Projects!$G${P0}:$G${P1},"High",Calc!$S${P0}:$S${P1},1))')
    ws.cell(r, 7, f'=IF({nm}="","",COUNTIFS(Projects!$F${P0}:$F${P1},{nm},Projects!$W${P0}:$W${P1},"At Risk")'
                  f'+COUNTIFS(Projects!$F${P0}:$F${P1},{nm},Projects!$W${P0}:$W${P1},"Delayed"))')
    ws.cell(r, 8, f'=IF(OR({nm}="",N($D{r})=0),"",E{r}/$D{r})').number_format = "0%"
    ws.cell(r, 9, f'=IF(H{r}="","",IF(H{r}>1,"Over-allocated",IF(H{r}=1,"At capacity","Available")))')
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="20", allow_blank=True)
dv.error, dv.showErrorMessage = "Enter a whole number between 1 and 20.", True
dv.add(f"D{T0}:D{T1}")
ws.add_data_validation(dv)
rng = f"I{T0}:I{T1}"
cf(ws, rng, f'$I{T0}="Over-allocated"', FILL(HEALTH["Delayed"][1]), F(10, True, HEALTH["Delayed"][2]))
cf(ws, rng, f'$I{T0}="At capacity"', FILL(HEALTH["At Risk"][1]), F(10, True, HEALTH["At Risk"][2]))
cf(ws, rng, f'$I{T0}="Available"', FILL(HEALTH["On Track"][1]), F(10, True, HEALTH["On Track"][2]))
ws.conditional_formatting.add(f"H{T0}:H{T1}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                         end_value=1.5, color="5B8DB8", showValue=True))
ws.row_dimensions[T1 + 2].height = 22
ws.cell(T1 + 2, 2, "Active projects without a lead").font = F(10, True)
c = ws.cell(T1 + 2, 5, f'=COUNTIFS(Calc!$K${P0}:$K${P1},1,Projects!$F${P0}:$F${P1},"")')
c.font, c.alignment = F(10, True, HEALTH["Delayed"][2]), AL("center")
ws.cell(T1 + 3, 2, "Capacity = how many active projects (In Progress, In Review, Rework, On Hold) a person "
                   "can run at once. Load above 100% means over-allocated.").font = F(9, False, MUTED, italic=True)
ws.freeze_panes = "C7"
ws.auto_filter.ref = f"B6:I{T1}"
setup_print(ws)

# ==========================================================================
# PROJECTS (main input register)
# ==========================================================================
ws = ws_proj
cols = {
    "A": 2, "B": 9, "C": 28, "D": 12, "E": 19, "F": 18, "G": 10, "H": 15, "I": 12.5,
    "J": 11, "K": 11.5, "L": 12, "M": 10, "N": 11, "O": 38,
    "P": 9, "Q": 9, "R": 10, "S": 7.5, "T": 8.5, "U": 14, "V": 9.5, "W": 12, "X": 30,
}
widths(ws, cols)
banner(ws, "Project Register",
       "Add a project by typing in the next empty row: fill the white columns (* = required). "
       "Grey columns, the Dashboard and the Timeline update automatically.", 2, 24)
ws.row_dimensions[5].height = 20
block(ws, 5, 2, 5, 15, "PROJECT INPUT  -  type here", F(9, True, TEAL), None, AL("left", "bottom"),
      bottom=S(TEAL, "medium"))
block(ws, 5, 16, 5, 24, "AUTOMATIC  -  calculated, do not type", F(9, True, SLATE), None, AL("left", "bottom"),
      bottom=S(SLATE, "medium"))
in_headers = ["ID", "Project Name *", "Program / Book", "Deliverable Type", "Project Lead *", "Priority *",
              "Phase", "Status *", "Start Date *", "End Date *\n(baseline)", "Forecast /\nActual End",
              "% Complete *", "Health\nOverride", "Notes / Next Step"]
calc_headers = ["Duration\n(days)", "Planned %\n(to date)", "Schedule\nVariance", "SPI", "Slip\n(days)",
                "Deadline", "Work Days\nLeft", "Health", "Data Check"]
notes = {
    "ID": "Pre-numbered and stable. Keep it with the project when sorting.",
    "Project Name *": "Short, unique name. Used to link milestones and risks.",
    "Program / Book": "Optional grouping (e.g. a program, book or client). Pick from the list or type a new one.",
    "Deliverable Type": "What is being produced. Edit the list in Settings.",
    "Project Lead *": "One accountable person. Names come from the Team sheet (you can also type).",
    "Priority *": "Critical / High / Medium / Low. Definitions are in the Guide.",
    "Phase": "Where the work is in the production lifecycle (see the Guide). Descriptive only: it does not "
             "change Health. A finished project is Closed.",
    "Status *": "Lifecycle status. Fixed list: the health rules depend on it.",
    "Start Date *": "Planned start (baseline).",
    "End Date *\n(baseline)": "Approved planned end date. Do not overwrite when it slips: put the new date in "
                              "'Forecast / Actual End' and log approved re-baselines in the Change Log.",
    "Forecast /\nActual End": "Optional. While running: when you now expect to finish (if different). "
                              "When completed: the actual finish date.",
    "% Complete *": "Physical progress of the deliverable (0-100%). Update at every status date.",
    "Health\nOverride": "Optional. Only if your judgement differs from the automatic health. "
                        "Leave blank to use the calculation.",
    "Notes / Next Step": "One line: the next action, blocker or decision needed.",
    "Duration\n(days)": "Calendar days from start to baseline end.",
    "Planned %\n(to date)": "Share of the baseline duration elapsed at the status date - where the project "
                            "should be if progress were linear.",
    "Schedule\nVariance": "% complete minus planned %. Negative = behind plan.",
    "SPI": "Schedule Performance Index = % complete / planned %. 1.00 = on plan, below 1 = behind.",
    "Slip\n(days)": "Forecast/actual end minus baseline end. Positive = late.",
    "Deadline": "Calendar days until (or past) the baseline end date, from the status date.",
    "Work Days\nLeft": "Working days from the status date to the forecast (or baseline) end, excluding the "
                       "weekend and holidays set in Settings.",
    "Health": "Automatic RAG status (or your override). Rules are in Settings and the Guide.",
    "Data Check": "Flags missing or contradictory data, e.g. a Closed phase with an open status. "
                  "The rules are in the Guide.",
}
header_row(ws, 6, 2, in_headers, TEAL, 34, notes)
header_row(ws, 6, 16, calc_headers, SLATE, 34, notes)

for i, r in enumerate(range(P0, P1 + 1)):
    ws.row_dimensions[r].height = 19
    p = PROJECTS[i] if i < len(PROJECTS) else None
    ws.cell(r, 2, f"PRJ-{i + 1:03d}")
    if p:
        (nm, prog, typ, lead, prio, phase, status, start, end, fc, pct, note) = p[:12]
        override = p[12] if len(p) > 12 else None  # optional 13th item: health override
        vals = [nm, prog or None, typ, lead or None, prio or None, phase, status, start, end, fc, pct,
                override or None, note or None]
        for j, v in enumerate(vals):
            ws.cell(r, 3 + j, v)
    # formulas
    ws.cell(r, 16, f'=IF(OR($C{r}="",$J{r}="",$K{r}=""),"",$K{r}-$J{r}+1)')
    ws.cell(r, 17, f'=IF(OR($C{r}="",$J{r}="",$K{r}=""),"",IF(StatusDate<$J{r},0,IF(StatusDate>=$K{r},1,'
                   f'(StatusDate-$J{r}+1)/($K{r}-$J{r}+1))))')
    ws.cell(r, 18, f'=IF(OR($C{r}="",$Q{r}=""),"",N($M{r})-$Q{r})')
    ws.cell(r, 19, f'=IF(OR($C{r}="",$Q{r}=""),"",IF(N($Q{r})=0,"",N($M{r})/$Q{r}))')
    ws.cell(r, 20, f'=IF(OR($C{r}="",$K{r}="",$L{r}=""),"",$L{r}-$K{r})')
    ws.cell(r, 21, f'=IF(OR($C{r}="",$K{r}="",$I{r}="Completed",$I{r}="Cancelled"),"",$K{r}-StatusDate)')
    tgt = f'IF(N($L{r})>0,$L{r},N($K{r}))'
    ws.cell(r, 22, f'=IF(OR($C{r}="",$I{r}="Completed",$I{r}="Cancelled"),"",IF({tgt}=0,"",'
                   f'IF({tgt}<StatusDate,0,NETWORKDAYS(StatusDate+WkShift,{tgt}+WkShift,HolidaysShifted))))')
    ws.cell(r, 23, (
        f'=IF($C{r}="","",IF($I{r}="Completed","Completed",IF($I{r}="Cancelled","Cancelled",IF($N{r}<>"",$N{r},'
        f'IF(AND($K{r}<>"",StatusDate>$K{r}),"Delayed",'
        f'IF(AND($J{r}<>"",StatusDate<$J{r},OR($I{r}="Not Started",$I{r}="")),"Not Started",'
        f'IF($K{r}="",IF(OR($I{r}="Rework",$I{r}="On Hold"),"At Risk","On Track"),'
        f'IF(ROUND(N($R{r}),4)<=-RedPts,"Delayed",'
        f'IF(OR(ROUND(N($R{r}),4)<=-AmberPts,$I{r}="Rework",$I{r}="On Hold",N($T{r})>0),"At Risk","On Track")))))))))'))
    raw = ix("Calc", "AP")  # the rules are in Calc column AP
    ws.cell(r, 24, f'=IF($C{r}="","",IF({raw}="","OK",LEFT({raw},LEN({raw})-2)))')

    for col in range(2, 25):
        c = ws.cell(r, col)
        c.font = F(10, col == 3)
        c.border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
        c.alignment = AL("left" if col in (3, 4, 5, 6, 8, 15, 24) else "center", "center")
        if col >= 16:
            c.fill = FILL(CALC_FILL)
            c.font = F(10, col == 23, "374151")
    ws.cell(r, 2).font = F(9, False, MUTED)
    ws.cell(r, 24).font = F(9, False, "8A5A00")
    for col in (10, 11, 12):
        ws.cell(r, col).number_format = DATE_FMT
    ws.cell(r, 13).number_format = "0%"
    ws.cell(r, 17).number_format = "0%"
    ws.cell(r, 18).number_format = "+0%;[Red]-0%;0%"
    ws.cell(r, 19).number_format = "0.00"
    ws.cell(r, 20).number_format = '[Red]+0;-0;"on time"'
    ws.cell(r, 21).number_format = DEADLINE_FMT
    ws.cell(r, 22).number_format = "0"

rows = f"{P0}:{P1}"
dv_list(ws, f"D{P0}:D{P1}", "=List_Program", False, "Program / Book",
        "Optional. Pick or type a new group (add it to Settings to keep the list tidy).")
dv_list(ws, f"E{P0}:E{P1}", "=List_Type", True, "Deliverable Type", "Pick a type (edit the list in Settings).",
        "Pick from the list. To add a new type, add it on the Settings sheet first.")
dv_list(ws, f"F{P0}:F{P1}", "=List_Team", False, "Project Lead", "Pick from the Team sheet, or type a name.")
dv_list(ws, f"G{P0}:G{P1}", '"' + ",".join(PRIORITY_LIST) + '"', True, "Priority",
        "Critical / High / Medium / Low", "Choose Critical, High, Medium or Low.")
dv_list(ws, f"H{P0}:H{P1}", "=List_Phase", True, "Phase",
        "Production lifecycle phase (see the Guide). A finished project is Closed.",
        "Pick from the list. To add a phase, add it on the Settings sheet first.")
dv_list(ws, f"I{P0}:I{P1}", '"' + ",".join(STATUS_LIST) + '"', True, "Status",
        "Lifecycle status (fixed list).", "Choose a status from the list.")
dv_date(ws, f"J{P0}:L{P1}", "Enter a date, e.g. 15/12/2026.")
dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
dvp.error, dvp.errorTitle, dvp.showErrorMessage = "Enter a percentage between 0% and 100%, e.g. 75%.", "% Complete", True
dvp.prompt, dvp.promptTitle, dvp.showInputMessage = "Type e.g. 75% (with the % sign).", "% Complete", True
dvp.add(f"M{P0}:M{P1}")
ws.add_data_validation(dvp)
dv_list(ws, f"N{P0}:N{P1}", '"On Track,At Risk,Delayed"', True, "Health Override",
        "Leave blank unless you need to override the automatic health.", "Choose On Track, At Risk or Delayed.")

# conditional formats
for colr in ("F", "G", "I", "J", "K", "M"):
    cf(ws, f"{colr}{P0}:{colr}{P1}", f'AND($C{P0}<>"",${colr}{P0}="")', FILL("FFF4C2"), None)
ws.conditional_formatting.add(f"B{P0}:B{P1}", FormulaRule(formula=[f'$C{P0}=""'], font=F(9, False, "C4CAD3")))
for h, (strong, tint, txt, *_rest) in HEALTH.items():
    cf(ws, f"W{P0}:W{P1}", f'$W{P0}="{h}"', FILL(tint), F(10, True, txt))
for s, (tint, txt) in STATUS.items():
    cf(ws, f"I{P0}:I{P1}", f'$I{P0}="{s}"', FILL(tint), F(10, False, txt))
for pr, (tint, txt) in PRIORITY.items():
    cf(ws, f"G{P0}:G{P1}", f'$G{P0}="{pr}"', FILL(tint), F(10, True, txt))
cf(ws, f"X{P0}:X{P1}", f'$X{P0}="OK"', None, F(9, True, HEALTH["On Track"][2]))
cf(ws, f"S{P0}:S{P1}", f'AND(ISNUMBER($S{P0}),$S{P0}<0.9)', None, F(10, True, HEALTH["Delayed"][2]))
ws.conditional_formatting.add(f"M{P0}:M{P1}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                         end_value=1, color="7FB2D6", showValue=True))
ws.freeze_panes = "D7"
ws.auto_filter.ref = f"B6:X{P1}"
setup_print(ws, paper=8)

# ==========================================================================
# MILESTONES
# ==========================================================================
ws = ws_ms
widths(ws, {"A": 2, "B": 26, "C": 36, "D": 13, "E": 13, "F": 18, "G": 36, "H": 15, "I": 13})
banner(ws, "Milestones",
       "Key checkpoints inside each project (storyboard approval, SME review, beta, final delivery...). "
       "They appear as diamonds on the Timeline and in the Dashboard look-ahead.", 2, 9)
ws.row_dimensions[5].height = 20
block(ws, 5, 2, 5, 7, "MILESTONE  -  type here", F(9, True, TEAL), None, AL("left", "bottom"), bottom=S(TEAL, "medium"))
block(ws, 5, 8, 5, 9, "AUTOMATIC", F(9, True, SLATE), None, AL("left", "bottom"), bottom=S(SLATE, "medium"))
header_row(ws, 6, 2, ["Project *", "Milestone / Deliverable *", "Planned Date *", "Actual Date", "Owner", "Notes"],
           TEAL, 30)
header_row(ws, 6, 8, ["Status", "Variance\n(days)"], SLATE, 30)
for r in range(M0, M1 + 1):
    ws.row_dimensions[r].height = 19
    if r - M0 < len(MILESTONES):
        for j, v in enumerate(MILESTONES[r - M0]):
            ws.cell(r, 2 + j, v if v != "" else None)
    for col in range(2, 10):
        c = ws.cell(r, col)
        c.font = F(10)
        c.border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
        c.alignment = AL("left" if col in (2, 3, 6, 7) else "center")
        if col >= 8:
            c.fill = FILL(CALC_FILL)
    ws.cell(r, 4).number_format = DATE_FMT
    ws.cell(r, 5).number_format = DATE_FMT
    ws.cell(r, 8, f'=IF(OR($B{r}="",$C{r}=""),"",IF($E{r}<>"",IF($D{r}="","Achieved",IF($E{r}<=$D{r},"Achieved","Achieved late")),'
                  f'IF($D{r}="","No date",IF($D{r}<StatusDate,"Overdue",IF($D{r}<=StatusDate+LookAhead,"Due soon","Upcoming")))))')
    c = ws.cell(r, 9, f'=IF(OR($C{r}="",$D{r}=""),"",IF($E{r}<>"",$E{r}-$D{r},IF(StatusDate>$D{r},StatusDate-$D{r},"")))')
    c.number_format = '[Red]+0" late";0" early";"on time"'
for st, key in (("Achieved", "Completed"), ("Achieved late", "At Risk"), ("Overdue", "Delayed"),
                ("Due soon", "At Risk"), ("Upcoming", "Not Started")):
    cf(ws, f"H{M0}:H{M1}", f'$H{M0}="{st}"', FILL(HEALTH[key][1]), F(10, True, HEALTH[key][2]))
name(wb, "List_Projects", f"OFFSET(Calc!$P${P0},0,0,MAX(1,COUNT(Calc!$O${P0}:$O${P1})),1)")
dv_list(ws, f"B{M0}:B{M1}", "=List_Projects", True, "Project", "Pick the project (from the Projects sheet).",
        "Pick a project name from the list (it must exist on the Projects sheet).")
dv_date(ws, f"D{M0}:E{M1}", "Enter a date, e.g. 15/12/2026.")
dv_list(ws, f"F{M0}:F{M1}", "=List_Team", False, "Owner", "Pick from the Team sheet, or type a name.")
ws.freeze_panes = "C7"
ws.auto_filter.ref = f"B6:I{M1}"
setup_print(ws)

# ==========================================================================
# RISKS & ISSUES (RAID log)
# ==========================================================================
ws = ws_rk
widths(ws, {"A": 2, "B": 8, "C": 12.5, "D": 20, "E": 46, "F": 11, "G": 10, "H": 16, "I": 44, "J": 11.5,
            "K": 12.5, "L": 11.5, "M": 8, "N": 10, "O": 4, "P": 3, "Q": 12, "R": 9, "S": 9, "T": 9, "U": 9, "V": 9})
banner(ws, "Risks & Issues Log (RAID)",
       "Risks = might happen. Issues = happening now (probability 5). Assumptions & Dependencies are logged here too. "
       "Score = Probability x Impact.", 2, 22)
ws.row_dimensions[5].height = 20
block(ws, 5, 2, 5, 12, "LOG  -  type here", F(9, True, TEAL), None, AL("left", "bottom"), bottom=S(TEAL, "medium"))
block(ws, 5, 13, 5, 14, "AUTOMATIC", F(9, True, SLATE), None, AL("left", "bottom"), bottom=S(SLATE, "medium"))
rnotes = {
    "Probability\n(1-5)": "1 = rare, 2 = unlikely, 3 = possible, 4 = likely, 5 = almost certain / already happening (issues).",
    "Impact\n(1-5)": "1 = negligible, 2 = minor, 3 = moderate (some slip), 4 = major (deadline missed), "
                     "5 = severe (deliverable fails / management escalation).",
    "Type": "Risk, Issue, Assumption or Dependency.",
}
header_row(ws, 6, 2, ["ID", "Type", "Project", "Description", "Probability\n(1-5)", "Impact\n(1-5)", "Owner",
                      "Response / Mitigation", "Due Date", "Status", "Raised"], TEAL, 34, rnotes)
header_row(ws, 6, 13, ["Score", "Rating"], SLATE, 34)
for i, r in enumerate(range(R0, R1 + 1)):
    ws.row_dimensions[r].height = 30
    ws.cell(r, 2, f"R-{i + 1:03d}")
    if i < len(RISKS):
        for j, v in enumerate(RISKS[i]):
            ws.cell(r, 3 + j, v if v != "" else None)
    for col in range(2, 15):
        c = ws.cell(r, col)
        c.font = F(9.5)
        c.border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
        c.alignment = AL("left" if col in (4, 5, 8, 9) else "center", "center", wrap=col in (4, 5, 9))
        if col >= 13:
            c.fill = FILL(CALC_FILL)
    ws.cell(r, 2).font = F(9, False, MUTED)
    ws.cell(r, 10).number_format = DATE_FMT
    ws.cell(r, 12).number_format = DATE_FMT
    ws.cell(r, 13, f'=IF(OR($E{r}="",N($F{r})=0,N($G{r})=0),"",$F{r}*$G{r})')
    ws.cell(r, 14, f'=IF($M{r}="","",IF($M{r}>=15,"High",IF($M{r}>=8,"Medium","Low")))')
    ws.cell(r, 15, f'=IF(OR($M{r}="",$K{r}="Closed"),"",(100-$M{r})*1000+ROW()-{R0 - 1})')
ws.column_dimensions["O"].hidden = True
ws.conditional_formatting.add(f"B{R0}:B{R1}", FormulaRule(formula=[f'$E{R0}=""'], font=F(9, False, "C4CAD3")))
for rt, key in (("High", "Delayed"), ("Medium", "At Risk"), ("Low", "On Track")):
    cf(ws, f"N{R0}:N{R1}", f'$N{R0}="{rt}"', FILL(HEALTH[key][1]), F(10, True, HEALTH[key][2]))
cf(ws, f"K{R0}:K{R1}", f'$K{R0}="Closed"', None, F(9.5, False, "9CA3AF"))
cf(ws, f"C{R0}:C{R1}", f'$C{R0}="Issue"', None, F(9.5, True, HEALTH["Delayed"][2]))
cf(ws, f"C{R0}:C{R1}", f'$C{R0}="Risk"', None, F(9.5, True, HEALTH["At Risk"][2]))
dv_list(ws, f"C{R0}:C{R1}", '"Risk,Issue,Assumption,Dependency"', True, "Type", "Risk, Issue, Assumption or Dependency",
        "Choose Risk, Issue, Assumption or Dependency.")
dv_list(ws, f"D{R0}:D{R1}", "=List_Projects", False, "Project", "Pick a project, or type 'Portfolio'.")
dvn = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True)
dvn.error, dvn.showErrorMessage = "Enter a whole number from 1 to 5.", True
dvn.add(f"F{R0}:G{R1}")
ws.add_data_validation(dvn)
dv_list(ws, f"H{R0}:H{R1}", "=List_Team", False, "Owner", "Who manages this item.")
dv_list(ws, f"K{R0}:K{R1}", '"Open,In Progress,Monitoring,Closed"', True, "Status", "Open / In Progress / Monitoring / Closed",
        "Choose Open, In Progress, Monitoring or Closed.")
dv_date(ws, f"J{R0}:J{R1} L{R0}:L{R1}", "Enter a date, e.g. 15/12/2026.")

# risk matrix (open items)
block(ws, 5, 17, 5, 22, "RISK MATRIX  -  open items", F(9, True, NAVY), None, AL("left", "bottom"),
      bottom=S(TEAL, "medium"))
ws.row_dimensions[6].height = 34
block(ws, 6, 17, 6, 22, "Count of open risks & issues by probability (across) and impact (down)",
      F(8.5, False, MUTED, italic=True), None, AL("left", "center", wrap=True))
for k, imp in enumerate(range(5, 0, -1)):
    r = 7 + k
    c = ws.cell(r, 17, f"Impact {imp}")
    c.font, c.alignment = F(8.5, True, MUTED), AL("right", "center")
    for p in range(1, 6):
        score = p * imp
        zone = "Delayed" if score >= 15 else ("At Risk" if score >= 8 else "On Track")
        cell = ws.cell(r, 17 + p, f'=IF(COUNTIFS($F${R0}:$F${R1},{p},$G${R0}:$G${R1},{imp},$K${R0}:$K${R1},"<>Closed",'
                                  f'$E${R0}:$E${R1},"<>")=0,"",COUNTIFS($F${R0}:$F${R1},{p},$G${R0}:$G${R1},{imp},'
                                  f'$K${R0}:$K${R1},"<>Closed",$E${R0}:$E${R1},"<>"))')
        cell.fill = FILL(HEALTH[zone][1])
        cell.font = F(11, True, HEALTH[zone][2])
        cell.alignment = AL("center", "center")
        cell.border = Border(top=S(WHITE, "medium"), bottom=S(WHITE, "medium"), left=S(WHITE, "medium"),
                             right=S(WHITE, "medium"))
for p in range(1, 6):
    c = ws.cell(12, 17 + p, f"P{p}")
    c.font, c.alignment = F(8.5, True, MUTED), AL("center")
ws.cell(13, 18, "Probability →").font = F(8.5, False, MUTED, italic=True)
for r in range(7, 12):
    ws.row_dimensions[r].height = 30
ws.freeze_panes = "E7"
ws.auto_filter.ref = f"B6:N{R1}"
setup_print(ws, paper=8)

# ==========================================================================
# CHANGE LOG
# ==========================================================================
ws = ws_chg
widths(ws, {"A": 2, "B": 9, "C": 12, "D": 20, "E": 13, "F": 58, "G": 36, "H": 11, "I": 18, "J": 18, "K": 12, "L": 12})
banner(ws, "Change Log  (change control & baselines)",
       "Record every approved change to scope, dates or resources. When a new end date is approved, update the "
       "project's baseline End Date and log it here.", 2, 12)
ws.row_dimensions[5].height = 6
header_row(ws, 6, 2, ["CR ID", "Date", "Project", "Change Type", "Description of Change", "Reason",
                      "Schedule\nImpact (days)", "Requested By", "Approved By", "Decision", "Decision Date"], TEAL, 34)
for i, r in enumerate(range(C0, C1 + 1)):
    ws.row_dimensions[r].height = 30
    ws.cell(r, 2, f"CR-{i + 1:03d}")
    if i < len(CHANGES):
        for j, v in enumerate(CHANGES[i]):
            ws.cell(r, 3 + j, v if v != "" else None)
    for col in range(2, 13):
        c = ws.cell(r, col)
        c.font = F(9.5)
        c.border = Border(bottom=S(LINE2), left=S(LINE2), right=S(LINE2))
        c.alignment = AL("left" if col in (4, 6, 7, 9, 10) else "center", "center", wrap=col in (6, 7))
    ws.cell(r, 2).font = F(9, False, MUTED)
    ws.cell(r, 3).number_format = DATE_FMT
    ws.cell(r, 12).number_format = DATE_FMT
    ws.cell(r, 8).number_format = '+0;-0;0'
ws.row_dimensions[C0].height = 54
ws.conditional_formatting.add(f"B{C0}:B{C1}", FormulaRule(formula=[f'$F{C0}=""'], font=F(9, False, "C4CAD3")))
for st, key in (("Approved", "On Track"), ("Rejected", "Delayed"), ("Pending", "At Risk")):
    cf(ws, f"K{C0}:K{C1}", f'$K{C0}="{st}"', FILL(HEALTH[key][1]), F(9.5, True, HEALTH[key][2]))
dv_list(ws, f"D{C0}:D{C1}", "=List_Projects", False, "Project", "Pick a project, or type 'Portfolio'.")
dv_list(ws, f"E{C0}:E{C1}", '"Scope,Schedule,Resource,Quality,Baseline,Other"', True, "Change Type",
        "Scope / Schedule / Resource / Quality / Baseline / Other", "Pick a change type from the list.")
dv_list(ws, f"K{C0}:K{C1}", '"Pending,Approved,Rejected"', True, "Decision", "Pending / Approved / Rejected",
        "Choose Pending, Approved or Rejected.")
dv_date(ws, f"C{C0}:C{C1} L{C0}:L{C1}", "Enter a date, e.g. 15/12/2026.")
ws.freeze_panes = "C7"
ws.auto_filter.ref = f"B6:L{C1}"
setup_print(ws)

# ==========================================================================
# CALC (hidden helper sheet - rows 7..66 align with Projects rows)
# ==========================================================================
ws = ws_calc
ws.sheet_state = "hidden"
calc_hdr = ["Name", "Has", "Health", "Status", "Priority", "HealthRank", "PrioRank", "EndKey", "DashKey",
            "StartKey", "IsActive", "Duration", "EV", "PV", "RunCount", "CompactName", "Lead", "PlannedActive",
            "IsOpen", "ActualActive", "EvDate", "EvType", "EvProject", "EvDetail", "EvKey"]
for i, h in enumerate(calc_hdr):
    ws.cell(6, 1 + i, h).font = F(9, True)
ws["A4"] = "Helper calculations for Dashboard and Timeline. Do not edit."
health_arr = "{" + ",".join(f'"{h}"' for h in HEALTH_ORDER) + "}"
prio_arr = "{" + ",".join(f'"{p}"' for p in PRIORITY_LIST) + "}"
for r in range(P0, P1 + 1):
    ws.cell(r, 1, f'={ix("Projects", "C")}&""')
    ws.cell(r, 2, f'=IF(A{r}="",0,1)')
    ws.cell(r, 3, f'={ix("Projects", "W")}&""')
    ws.cell(r, 4, f'={ix("Projects", "I")}&""')
    ws.cell(r, 5, f'={ix("Projects", "G")}&""')
    ws.cell(r, 6, f'=IF(B{r}=0,"",IFERROR(MATCH(C{r},{health_arr},0),7))')
    ws.cell(r, 7, f'=IFERROR(MATCH(E{r},{prio_arr},0),5)')
    ws.cell(r, 8, f'=IF(N({ix("Projects", "K")})=0,99999,{ix("Projects", "K")}-40000)')
    ws.cell(r, 9, f'=IF(B{r}=0,"",F{r}*10000000000+G{r}*1000000000+H{r}*1000+ROW()-{P0 - 1})')
    ws.cell(r, 10, f'=IF(B{r}=0,"",IF(N({ix("Projects", "J")})=0,99999,{ix("Projects", "J")}-40000)*1000+ROW()-{P0 - 1})')
    ws.cell(r, 11, f'=IF(B{r}=0,0,IF(OR(D{r}="In Progress",D{r}="In Review",D{r}="Rework",D{r}="On Hold"),1,0))')
    ws.cell(r, 12, f'=MAX(0,N({ix("Projects", "P")}))')
    ws.cell(r, 13, f'=IF(AND(K{r}=1,ISNUMBER({ix("Projects", "Q")})),N({ix("Projects", "M")})*L{r},0)')
    ws.cell(r, 14, f'=IF(AND(K{r}=1,ISNUMBER({ix("Projects", "Q")})),{ix("Projects", "Q")}*L{r},0)')
    ws.cell(r, 15, f'=IF(B{r}=1,COUNTIF($B${P0}:B{r},1),"")')
    ws.cell(r, 16, f'=IFERROR(INDEX($A${P0}:$A${P1},MATCH(ROW()-{P0 - 1},$O${P0}:$O${P1},0)),"")')
    ws.cell(r, 17, f'={ix("Projects", "F")}&""')
    ws.cell(r, 18, f'=IF(AND(K{r}=1,ISNUMBER({ix("Projects", "Q")})),{ix("Projects", "Q")},"")')
    ws.cell(r, 19, f'=IF(AND(B{r}=1,D{r}<>"Completed",D{r}<>"Cancelled"),1,0)')
    ws.cell(r, 20, f'=IF(R{r}="","",N({ix("Projects", "M")}))')

# Events (look-ahead): kick-offs rows 7-66, deliveries 67-126, milestones 127-226
E_K0, E_D0, E_M0 = P0, P0 + NPROJ, P0 + 2 * NPROJ
E_END = E_M0 + (M1 - M0)
win = "{d}>=StatusDate,{d}<=StatusDate+LookAhead"
for r in range(E_K0, E_D0):  # kick-offs
    ws.cell(r, 21, f'=IF(A{r}="","",IF(N({ix("Projects", "J")})=0,"",{ix("Projects", "J")}))')
    ws.cell(r, 22, "Kick-off")
    ws.cell(r, 23, f'=A{r}')
    ws.cell(r, 24, f'=IF(Q{r}="","Planned start","Planned start  (lead: "&Q{r}&")")')
    ws.cell(r, 25, f'=IF(AND(U{r}<>"",OR(D{r}="Not Started",D{r}=""),{win.format(d=f"N(U{r})")}),'
                   f'(U{r}-40000)*1000+ROW()-{P0 - 1},"")')
off = NPROJ
for r in range(E_D0, E_M0):  # deliveries
    pr = f"ROW()-{off}"
    ws.cell(r, 21, f'=IF({ix("Calc", "A", pr)}="","",IF(N({ix("Projects", "K", pr)})=0,"",{ix("Projects", "K", pr)}))')
    ws.cell(r, 22, "Delivery")
    ws.cell(r, 23, f'={ix("Calc", "A", pr)}')
    ws.cell(r, 24, f'="Due  (currently "&{ix("Calc", "C", pr)}&")"')
    ws.cell(r, 25, f'=IF(AND(U{r}<>"",{ix("Calc", "D", pr)}<>"Completed",{ix("Calc", "D", pr)}<>"Cancelled",'
                   f'{win.format(d=f"N(U{r})")}),(U{r}-40000)*1000+ROW()-{P0 - 1},"")')
moff = E_M0 - M0
for r in range(E_M0, E_END + 1):  # milestones
    mr = f"ROW()-{moff}"
    ws.cell(r, 21, f'=IF(OR({ix("Milestones", "B", mr)}="",{ix("Milestones", "C", mr)}=""),"",'
                   f'IF(N({ix("Milestones", "D", mr)})=0,"",{ix("Milestones", "D", mr)}))')
    ws.cell(r, 22, "Milestone")
    ws.cell(r, 23, f'={ix("Milestones", "B", mr)}&""')
    ws.cell(r, 24, f'={ix("Milestones", "C", mr)}&""')
    ws.cell(r, 25, f'=IF(AND(U{r}<>"",N({ix("Milestones", "E", mr)})=0,{win.format(d=f"N(U{r})")}),'
                   f'(U{r}-40000)*1000+ROW()-{P0 - 1},"")')
for r in range(E_K0, E_END + 1):
    ws.cell(r, 21).number_format = DATE_FMT

# Gap-proof dropdown lists (columns AF..AM): blank rows in a source list are skipped
DD_LISTS = [("List_Type", "Settings", "F", 7, 26), ("List_Phase", "Settings", "G", 7, 26),
            ("List_Program", "Settings", "H", 7, 26), ("List_Team", "Team", "B", T0, T1)]
for li, (nm_, sh, col, s0, s1) in enumerate(DD_LISTS):
    kc, vc = 32 + 2 * li, 33 + 2 * li
    kl, vl = L(kc), L(vc)
    n = s1 - s0 + 1
    ws.cell(6, kc, nm_ + " #").font = F(9, True)
    ws.cell(6, vc, nm_).font = F(9, True)
    for i in range(n):
        r = P0 + i
        ws.cell(r, kc, f'=IF(LEN({sh}!${col}${s0 + i})=0,"",MAX(${kl}${P0 - 1}:{kl}{r - 1})+1)')
        ws.cell(r, vc, f'=IFERROR(INDEX({sh}!${col}${s0}:${col}${s1},MATCH({i + 1},${kl}${P0}:${kl}${P0 + n - 1},0)),"")')
    name(wb, nm_, f"OFFSET(Calc!${vl}${P0},0,0,MAX(1,MAX(Calc!${kl}${P0}:${kl}${P0 + n - 1})),1)")

# First and last phase of the (compacted) phase list, used by the Data Check rules (column AO)
ws.cell(6, 40, "Phase").font = F(9, True)
ws.cell(7, 40, "First")
ws.cell(8, 40, "Last")
ws.cell(7, 41, f"=$AI${P0}")
ws.cell(8, 41, f'=INDEX($AI${P0}:$AI${P0 + 19},MAX(1,MAX($AH${P0}:$AH${P0 + 19})))&""')
name(wb, "PhaseFirst", "Calc!$AO$7")
name(wb, "PhaseLast", "Calc!$AO$8")

# Data Check rules (column AP, row-aligned with Projects). Each problem adds "<message>, ".
ws.cell(6, 42, "DataCheck").font = F(9, True)
for r in range(P0, P1 + 1):
    H, I, J, K, Lc, M = (ix("Projects", c) for c in "HIJKLM")
    rules = [
        (f'{ix("Projects", "F")}=""', "No lead"),
        (f'{ix("Projects", "G")}=""', "No priority"),
        (f'{I}=""', "No status"),
        (f'{J}=""', "No start date"),
        (f'{K}=""', "No end date"),
        (f'AND(N({J})>0,N({K})>0,N({K})<N({J}))', "End before start"),
        (f'AND(N({J})>0,N({Lc})>0,N({Lc})<N({J}))', "Forecast/actual end before start"),
        (f'AND(N({M})>=1,{I}<>"Completed")', "100% but not Completed"),
        (f'AND({I}="Completed",N({M})<1)', "Completed below 100%"),
        (f'AND({I}="Not Started",N({M})>0)', "Not Started but progress above 0%"),
        (f'AND({I}="Completed",N({Lc})=0)', "Completed without actual end date"),
        (f'AND({I}="Completed",N({Lc})>StatusDate)', "Actual end after status date"),
        (f'AND({H}<>"",{H}=PhaseLast,{I}<>"",{I}<>"Completed",{I}<>"Cancelled")', "Closed phase but status open"),
        (f'AND({I}="Completed",{H}<>"",PhaseLast<>"",{H}<>PhaseLast)', "Completed but phase not Closed"),
        (f'AND({I}="Not Started",{H}<>"",PhaseFirst<>"",{H}<>PhaseFirst)', "Not Started but phase under way"),
    ]
    body = "&".join(f'IF({cond},"{msg}, ","")' for cond, msg in rules)
    ws.cell(r, 42, f'=IF(A{r}="","",{body})')

# Aggregates for charts (columns AA..AD)
AGG = 27  # AA
ws.cell(6, AGG, "Health")
ws.cell(6, AGG + 1, "Projects")
DONUT = ["On Track", "At Risk", "Delayed", "Not Started", "Completed"]
for i, h in enumerate(DONUT):
    r = 7 + i
    ws.cell(r, AGG, h)
    ws.cell(r, AGG + 1, f'=COUNTIF($C${P0}:$C${P1},AA{r})')
ws.cell(15, AGG, "Status")
ws.cell(15, AGG + 1, "Projects")
for i, s in enumerate(STATUS_LIST):
    r = 16 + i
    ws.cell(r, AGG, s)
    ws.cell(r, AGG + 1, f'=COUNTIF($D${P0}:$D${P1},AA{r})')
ws.cell(25, AGG, "Period")
ws.cell(25, AGG + 1, "Open projects due")
ws.cell(25, AGG + 2, "From")
ws.cell(25, AGG + 3, "To")
ws.cell(26, AGG, "Overdue")
ws.cell(26, AGG + 1, f'=COUNTIFS($S${P0}:$S${P1},1,Projects!$K${P0}:$K${P1},"<"&StatusDate)')
for m in range(5):
    r = 27 + m
    frm = "StatusDate" if m == 0 else f"DATE(YEAR(StatusDate),MONTH(StatusDate)+{m},1)"
    ws.cell(r, AGG + 2, f"={frm}").number_format = DATE_FMT
    ws.cell(r, AGG + 3, f"=DATE(YEAR(StatusDate),MONTH(StatusDate)+{m + 1},0)").number_format = DATE_FMT
    ws.cell(r, AGG, f"={month_label(f'AC{r}')}")
    ws.cell(r, AGG + 1, f'=COUNTIFS($S${P0}:$S${P1},1,Projects!$K${P0}:$K${P1},">="&AC{r},'
                        f'Projects!$K${P0}:$K${P1},"<="&AD{r})')
ws.cell(32, AGG, "Later")
ws.cell(32, AGG + 1, f'=COUNTIFS($S${P0}:$S${P1},1,Projects!$K${P0}:$K${P1},">"&AD31)')
ws.cell(33, AGG, "No date")
ws.cell(33, AGG + 1, f'=COUNTIFS($S${P0}:$S${P1},1,Projects!$K${P0}:$K${P1},"")')

# ==========================================================================
# TIMELINE (Gantt)
# ==========================================================================
ws = ws_tl
TL0 = 13  # column M
TL1 = TL0 + WEEKS - 1
G0, G1 = 8, 8 + NPROJ - 1
widths(ws, {"A": 3, "B": 9, "C": 26, "D": 15, "E": 10, "F": 10, "G": 8, "H": 11.5, "I": 10, "J": 10, "K": 10, "L": 1.5})
for c in range(TL0, TL1 + 1):
    ws.column_dimensions[L(c)].width = 4.8 if AR else 3.4  # Arabic month names are longer
for col in ("A", "I", "J", "K"):
    ws.column_dimensions[col].hidden = True
banner(ws, "Production Timeline",
       "Weekly Gantt view, sorted by start date. Bar colour = health; dark part = work done; "
       "hatched = running past the baseline end. Fully automatic.", 2, TL1)
# legend row 5
ws.row_dimensions[5].height = 18
legend = [("On Track", HEALTH["On Track"][3]), ("At Risk", HEALTH["At Risk"][3]), ("Delayed", HEALTH["Delayed"][3]),
          ("Not Started", HEALTH["Not Started"][4]), ("Completed", HEALTH["Completed"][3])]
c = ws.cell(5, 2, "Legend:")
c.font = F(8.5, True, MUTED)
# put legend chips in the timeline area for even spacing
chip_col = TL0
for label, color in legend:
    ws.cell(5, chip_col).fill = FILL(color)
    ws.cell(5, chip_col + 1, label).font = F(8.5, False, TEXT)
    chip_col += 5
ws.cell(5, chip_col).fill = PatternFill("darkUp", fgColor="D23C3C", bgColor="FFFFFF")
ws.cell(5, chip_col + 1, "Past baseline end").font = F(8.5, False, TEXT)
chip_col += 7
c = ws.cell(5, chip_col, "◆")
c.font, c.alignment = F(9, True, NAVY), AL("center")
ws.cell(5, chip_col + 1, "Milestone").font = F(8.5, False, TEXT)
chip_col += 5
c = ws.cell(5, chip_col, "▼")
c.font, c.alignment = F(9, True, "D23C3C"), AL("center")
ws.cell(5, chip_col + 1, "Status date week").font = F(8.5, False, TEXT)
c = ws.cell(5, 3, "Light part of a bar = remaining work")
c.font = F(8.5, False, MUTED, italic=True)

ws.row_dimensions[6].height = 26
ws.row_dimensions[7].height = 30
# header
hdrs = ["ID", "Project", "Lead", "Start", "End", "Progress", "Health"]
for i, h in enumerate(hdrs):
    cell = ws.cell(7, 2 + i, h)
    cell.font, cell.fill, cell.alignment = F(9, True, WHITE), FILL(NAVY), AL("center", "center")
for c in range(TL0, TL1 + 1):
    col_l = L(c)
    if c == TL0:
        ws.cell(7, c, "=GanttStart")
        ws.cell(6, c, f'=CHOOSE(MONTH({col_l}$7),{MONTHS})&CHAR(10)&{year_lbl(col_l)}')
    else:
        prev = L(c - 1)
        ws.cell(7, c, f"={prev}7+7")
        ws.cell(6, c, f'=IF(MONTH({col_l}$7)<>MONTH({prev}$7),CHOOSE(MONTH({col_l}$7),{MONTHS})&CHAR(10)&{year_lbl(col_l)},"")')
    hc = ws.cell(7, c)
    hc.number_format = "dd"
    hc.font, hc.fill, hc.alignment = F(7.5, False, WHITE), FILL(NAVY2), AL("center", "center")
    mc = ws.cell(6, c)
    mc.font, mc.alignment = F(7.5, True, NAVY), AL("left", "bottom", wrap=True)
ws.cell(6, 2, "Week starting:").font = F(8, False, MUTED, italic=True)
for r in range(G0, G1 + 1):
    ws.row_dimensions[r].height = 18
    k = r - G0 + 1
    ws.cell(r, 1, f'=IF({k}>COUNT(Calc!$J${P0}:$J${P1}),"",MATCH(SMALL(Calc!$J${P0}:$J${P1},{k}),Calc!$J${P0}:$J${P1},0))')
    ws.cell(r, 2, f'=IF($A{r}="","",INDEX(Projects!$B${P0}:$B${P1},$A{r}))')
    ws.cell(r, 3, f'=IF($A{r}="","",INDEX(Projects!$C${P0}:$C${P1},$A{r}))')
    ws.cell(r, 4, f'=IF($A{r}="","",IF(INDEX(Projects!$F${P0}:$F${P1},$A{r})="","Unassigned",INDEX(Projects!$F${P0}:$F${P1},$A{r})))')
    ws.cell(r, 5, f'=IF($A{r}="","",IF(N(INDEX(Projects!$J${P0}:$J${P1},$A{r}))=0,"",INDEX(Projects!$J${P0}:$J${P1},$A{r})))')
    ws.cell(r, 6, f'=IF($A{r}="","",IF(N(INDEX(Projects!$K${P0}:$K${P1},$A{r}))=0,"",INDEX(Projects!$K${P0}:$K${P1},$A{r})))')
    ws.cell(r, 7, f'=IF($A{r}="","",N(INDEX(Projects!$M${P0}:$M${P1},$A{r})))')
    ws.cell(r, 8, f'=IF($A{r}="","",INDEX(Projects!$W${P0}:$W${P1},$A{r}))')
    # helpers: I = bar end, J = progress date, K = baseline end (or status date if open-ended)
    ws.cell(r, 11, f'=IF(OR($A{r}="",$E{r}=""),"",IF($F{r}="",MAX($E{r},StatusDate),MAX($E{r},$F{r})))')
    ws.cell(r, 9, f'=IF(OR($A{r}="",$E{r}=""),"",MAX($K{r},N(INDEX(Projects!$L${P0}:$L${P1},$A{r})),'
                  f'IF(AND(OR($H{r}="Delayed",$H{r}="At Risk",$H{r}="On Track"),$K{r}<StatusDate),StatusDate,0)))')
    ws.cell(r, 10, f'=IF(OR($A{r}="",$E{r}=""),"",IF($G{r}>=1,$I{r}+7,$E{r}+$G{r}*($K{r}-$E{r}+1)))')
    for c in range(2, 9):
        cell = ws.cell(r, c)
        cell.font = F(9, c == 3, TEXT if c != 2 else MUTED)
        cell.alignment = AL("left" if c in (3, 4) else "center", "center")
    for c in (5, 6):
        ws.cell(r, c).number_format = DATE_FMT
    ws.cell(r, 7).number_format = "0%"
    for c in range(TL0, TL1 + 1):
        cl = L(c)
        cell = ws.cell(r, c, f'=IF($C{r}="","",IF(COUNTIFS(Milestones!$B${M0}:$B${M1},$C{r},'
                             f'Milestones!$D${M0}:$D${M1},">="&{cl}$7,Milestones!$D${M0}:$D${M1},"<"&({cl}$7+7))>0,"◆",""))')
        cell.font = F(8, True, NAVY)
        cell.alignment = AL("center", "center")

grid = f"{L(TL0)}{G0}:{L(TL1)}{G1}"
tl = L(TL0)
inbar = f'AND($E{G0}<>"",{tl}$7<=$I{G0},{tl}$7+6>=$E{G0})'
cf(ws, grid, f'AND({inbar},{tl}$7>$K{G0})',
   PatternFill("darkUp", fgColor="D23C3C", bgColor="FFFFFF"), None, None, True)
for h, (_s, _t, _x, done, remain) in HEALTH.items():
    cf(ws, grid, f'AND({inbar},(MAX({tl}$7,$E{G0})+MIN({tl}$7+6,$I{G0}))/2<$J{G0},$H{G0}="{h}")',
       FILL(done), F(8, True, WHITE), None, True)
for h, (_s, _t, _x, done, remain) in HEALTH.items():
    cf(ws, grid, f'AND({inbar},$H{G0}="{h}")', FILL(remain), None, None, True)
status_wk = f'AND(StatusDate>={tl}$7,StatusDate<{tl}$7+7)'
cf(ws, grid, f'AND({status_wk},$C{G0}<>"")', FILL("FDECEC"), None, Border(left=S("D23C3C"), right=S("D23C3C")))
cf(ws, f"{L(TL0)}7:{L(TL1)}7", status_wk, FILL("D23C3C"), F(7.5, True, WHITE))
cf(ws, f"{L(TL0)}6:{L(TL1)}6", f'AND(StatusDate>={tl}$7,StatusDate<{tl}$7+7)', None, F(8.5, True, "D23C3C"))
for h, (strong, tint, txt, *_r) in HEALTH.items():
    cf(ws, f"H{G0}:H{G1}", f'$H{G0}="{h}"', FILL(tint), F(9, True, txt))
cf(ws, f"D{G0}:D{G1}", f'$D{G0}="Unassigned"', None, F(9, False, "B0B7C3", italic=True))
# row separators only where a project exists (added last so other rules take precedence)
cf(ws, f"B{G0}:{L(TL1)}{G1}", f'$C{G0}<>""', None, None, Border(bottom=S(LINE2)))
ws.conditional_formatting.add(f"G{G0}:G{G1}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                         end_value=1, color="7FB2D6", showValue=True))
ws.freeze_panes = ws.cell(G0, TL0)
setup_print(ws, paper=8)
ws.page_setup.fitToHeight = 1
ws.print_title_rows = "6:7"
ws.sheet_view.zoomScale = 90

# ==========================================================================
# DASHBOARD
# ==========================================================================
ws = ws_dash
UNITS = 53
U0 = 2  # unit 0 = column B


def U(u):
    return U0 + u


ws.column_dimensions["A"].width = 2.5
for u in range(UNITS):
    ws.column_dimensions[L(U(u))].width = 2.86
ws.column_dimensions[L(U(UNITS))].width = 2.5
LAST = U(UNITS)  # right margin column
HID = LAST + 2   # hidden helper columns start
for c in range(HID, HID + 3):
    ws.column_dimensions[L(c)].hidden = True
paint(ws, 1, 1, 70, LAST, FILL(BG))

# banner
ws.row_dimensions[1].height = 10
ws.row_dimensions[2].height = 36
ws.row_dimensions[3].height = 22
ws.row_dimensions[4].height = 4
block(ws, 2, U(0), 2, U(34), '=Settings!$C$6&"  |  "&Settings!$C$7', F(20, True, WHITE), FILL(NAVY),
      AL("left", "center", indent=1))
block(ws, 3, U(0), 3, U(34), '="Portfolio Status Report  -  "&Settings!$C$8', F(11, False, "C9D6E6"), FILL(NAVY),
      AL("left", "top", indent=1))
block(ws, 2, U(35), 2, U(52), "STATUS DATE", F(9, True, "9FB3CC"), FILL(NAVY), AL("right", "bottom", indent=1))
block(ws, 3, U(35), 3, U(52),
      f'=DAY(StatusDate)&" "&CHOOSE(MONTH(StatusDate),{MONTHS})&" "&YEAR(StatusDate)' if AR else "=StatusDate",
      F(14, True, WHITE), FILL(NAVY), AL("right", "top", indent=1), fmt="dd mmmm yyyy")
paint(ws, 4, U(0), 4, U(52), FILL(TEAL))

# data-quality line
ws.row_dimensions[5].height = 8
ws.row_dimensions[6].height = 20
DQ_CODE = f"${L(HID)}$6"   # 0 = no projects, 1 = all OK, 2 = projects to fix
DQ_N = f"${L(HID + 1)}$6"     # number of projects whose Data Check is not OK
ws.cell(6, HID + 1, f'=COUNTIFS(Calc!$B${P0}:$B${P1},1,Projects!$X${P0}:$X${P1},"<>OK")')
ws.cell(6, HID, f'=IF(COUNT(Calc!$O${P0}:$O${P1})=0,0,IF({DQ_N}=0,1,2))')
block(ws, 6, U(0), 6, U(52), f'=CHOOSE({DQ_CODE}+1,"Data check: no projects yet - add them on the Projects sheet.",'
                             f'"Data check: all projects have complete and consistent data.",'
                             f'"Data check: "&{DQ_N}&" project(s) to fix - see the Data Check column on the Projects sheet.")',
      F(9, True, "8A5A00"), None, AL("left", "center", indent=1))
cf(ws, f"{L(U(0))}6:{L(U(52))}6", f'{DQ_CODE}=1', None, F(9, True, HEALTH["On Track"][2]))
cf(ws, f"{L(U(0))}6:{L(U(52))}6", f'{DQ_CODE}<>1', FILL("FFF4D1"), None)
ws.row_dimensions[7].height = 8


def kpi(row, k, label, value, caption, accent, value_color=NAVY, fmt=None):
    c1, c2 = U(9 * k), U(9 * k + 7)
    ws.row_dimensions[row].height = 20
    ws.row_dimensions[row + 1].height = 22
    ws.row_dimensions[row + 2].height = 18
    ws.row_dimensions[row + 3].height = 18
    block(ws, row, c1, row, c2, label, F(8.5, True, MUTED), FILL(WHITE), AL("left", "center", indent=1),
          top=S(accent, "thick"))
    block(ws, row + 1, c1, row + 2, c2, value, F(24, True, value_color), FILL(WHITE), AL("left", "center", indent=1),
          fmt=fmt)
    block(ws, row + 3, c1, row + 3, c2, caption, F(8, False, MUTED), FILL(WHITE), AL("left", "center", indent=1))
    return ws.cell(row + 1, c1)


tot = f"COUNT(Calc!$O${P0}:$O${P1})"
act = f"SUM(Calc!$K${P0}:$K${P1})"
done = f'COUNTIF(Calc!$D${P0}:$D${P1},"Completed")'
openp = f"SUM(Calc!$S${P0}:$S${P1})"
kpi(8, 0, "TOTAL PROJECTS", f"={tot}", "in the production plan", NAVY)
kpi(8, 1, "ACTIVE", f"={act}", "currently in production", TEAL)
kpi(8, 2, "COMPLETED", f"={done}", f'=IF({tot}=0,"",ROUND({done}/{tot}*100,0)&"% of all projects")', HEALTH["Completed"][0])
kpi(8, 3, "NOT STARTED", f'=COUNTIF(Calc!$D${P0}:$D${P1},"Not Started")', "in the pipeline", HEALTH["Not Started"][0])
kpi(8, 4, "AVG. PROGRESS (ACTIVE)", f'=IF(COUNT(Calc!$T${P0}:$T${P1})=0,"-",AVERAGE(Calc!$T${P0}:$T${P1}))',
    f'=IF(COUNT(Calc!$R${P0}:$R${P1})=0,"no dated active projects","vs "&ROUND(AVERAGE(Calc!$R${P0}:$R${P1})*100,0)&"% planned to date")',
    TEAL, fmt="0%")
spi = kpi(8, 5, "SPI  (SCHEDULE INDEX)",
          f'=IF(SUM(Calc!$N${P0}:$N${P1})=0,"-",SUM(Calc!$M${P0}:$M${P1})/SUM(Calc!$N${P0}:$N${P1}))',
          "1.00 = on plan, below 1 = behind", NAVY, fmt="0.00")
spi_rng = f"{L(U(45))}9:{L(U(52))}10"
cf(ws, spi_rng, f'AND(ISNUMBER(${L(U(45))}$9),${L(U(45))}$9<0.9)', None, F(24, True, HEALTH["Delayed"][0]))
cf(ws, spi_rng, f'AND(ISNUMBER(${L(U(45))}$9),${L(U(45))}$9<1)', None, F(24, True, HEALTH["At Risk"][0]))
cf(ws, spi_rng, f'ISNUMBER(${L(U(45))}$9)', None, F(24, True, HEALTH["On Track"][0]))
ws.row_dimensions[12].height = 10
share = lambda h: f'=IF({openp}=0,"",ROUND(COUNTIF(Calc!$C${P0}:$C${P1},"{h}")/{openp}*100,0)&"% of open projects")'
kpi(13, 0, "ON TRACK", f'=COUNTIF(Calc!$C${P0}:$C${P1},"On Track")', share("On Track"), HEALTH["On Track"][0],
    HEALTH["On Track"][0])
kpi(13, 1, "AT RISK", f'=COUNTIF(Calc!$C${P0}:$C${P1},"At Risk")', share("At Risk"), HEALTH["At Risk"][0],
    HEALTH["At Risk"][0])
kpi(13, 2, "DELAYED", f'=COUNTIF(Calc!$C${P0}:$C${P1},"Delayed")', share("Delayed"), HEALTH["Delayed"][0],
    HEALTH["Delayed"][0])
kpi(13, 3, '="DUE IN NEXT "&LookAhead&" DAYS"',
    f'=COUNTIFS(Projects!$U${P0}:$U${P1},">=0",Projects!$U${P0}:$U${P1},"<="&LookAhead)',
    "open projects due to finish", TEAL, TEAL)
kpi(13, 4, "OPEN ISSUES", f'=COUNTIFS({RK}!$C${R0}:$C${R1},"Issue",{RK}!$K${R0}:$K${R1},"<>Closed")',
    "from the Risks & Issues log", "A04A0B", "A04A0B")
kpi(13, 5, "OPEN RISKS", f'=COUNTIFS({RK}!$C${R0}:$C${R1},"Risk",{RK}!$K${R0}:$K${R1},"<>Closed")',
    f'=COUNTIFS({RK}!$C${R0}:$C${R1},"Risk",{RK}!$N${R0}:$N${R1},"High",{RK}!$K${R0}:$K${R1},"<>Closed")&" rated High"',
    "5B3A9E", "5B3A9E")
ws.row_dimensions[17].height = 12


def sec_title(row, u1, u2, text):
    ws.row_dimensions[row].height = 24
    block(ws, row, U(u1), row, U(u2), text, F(10, True, NAVY), FILL(WHITE), AL("left", "center", indent=1),
          bottom=S(LINE))


# charts row
CH_TOP, CH_ROWS = 18, 14
for (u1, u2, t) in ((0, 16, "SCHEDULE HEALTH"), (18, 34, "PROJECTS BY STATUS"),
                    (36, 52, "DELIVERY PIPELINE  (open projects by end date)")):
    sec_title(CH_TOP, u1, u2, t)
    paint(ws, CH_TOP + 1, U(u1), CH_TOP + CH_ROWS, U(u2), FILL(WHITE))
for r in range(CH_TOP + 1, CH_TOP + CH_ROWS + 1):
    ws.row_dimensions[r].height = 17
CH_W_CM = 17 * 22 / 96 * 2.54 - 0.25
CH_H_CM = (CH_ROWS * 17 * 96 / 72) / 96 * 2.54 - 0.15

# doughnut
ch = DoughnutChart(holeSize=58)
chart_frame(ch)
data = Reference(ws_calc, min_col=AGG + 1, min_row=6, max_row=6 + len(DONUT))
cats = Reference(ws_calc, min_col=AGG, min_row=7, max_row=6 + len(DONUT))
ch.add_data(data, titles_from_data=True)
ch.set_categories(cats)
s = ch.series[0]
for i, h in enumerate(DONUT):
    pt = DataPoint(idx=i)
    pt.graphicalProperties = GraphicalProperties(solidFill=HEALTH[h][0], ln=LineProperties(solidFill=WHITE, w=19050))
    s.dPt.append(pt)
s.dLbls = DataLabelList()
s.dLbls.showVal = True
for a in ("showSerName", "showCatName", "showPercent", "showLegendKey", "showLeaderLines"):
    setattr(s.dLbls, a, False)
s.dLbls.numFmt = "0;;;"
s.dLbls.txPr = rich(1100, True, WHITE)
ch.legend.position = "r"
ch.legend.overlay = False
ch.legend.txPr = rich(900, False, TEXT)
ch.title = None
ch.width, ch.height = CH_W_CM, CH_H_CM
ch.plot_visible_only = False
ws.add_chart(ch, f"{L(U(0))}{CH_TOP + 1}")


def bar_chart(cat_ref, data_ref, colors, horizontal):
    b = BarChart()
    b.type = "bar" if horizontal else "col"
    chart_frame(b)
    b.add_data(data_ref, titles_from_data=True)
    b.set_categories(cat_ref)
    b.gapWidth = 55
    b.legend = None
    b.title = None
    sr = b.series[0]
    for i, col in enumerate(colors):
        pt = DataPoint(idx=i)
        pt.graphicalProperties = GraphicalProperties(solidFill=col, ln=LineProperties(noFill=True))
        sr.dPt.append(pt)
    sr.graphicalProperties = GraphicalProperties(solidFill=TEAL)
    sr.dLbls = DataLabelList()
    sr.dLbls.showVal = True
    for a in ("showSerName", "showCatName", "showPercent", "showLegendKey"):
        setattr(sr.dLbls, a, False)
    sr.dLbls.numFmt = "0;;;"
    sr.dLbls.position = "outEnd"
    sr.dLbls.txPr = rich(900, True, TEXT)
    b.x_axis.delete = False
    b.y_axis.delete = True
    b.y_axis.majorGridlines = None
    b.x_axis.majorGridlines = None
    b.x_axis.txPr = rich(850, False, TEXT)
    b.x_axis.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=LINE))
    b.x_axis.majorTickMark = "none"
    b.y_axis.scaling.min = 0
    if horizontal:
        b.x_axis.scaling.orientation = "maxMin"
    if AR:  # right-to-left: bars grow leftwards / time runs right to left
        if horizontal:
            b.y_axis.scaling.orientation = "maxMin"
        else:
            b.x_axis.scaling.orientation = "maxMin"
    b.width, b.height = CH_W_CM, CH_H_CM
    b.plot_visible_only = False
    return b


ch2 = bar_chart(Reference(ws_calc, min_col=AGG, min_row=16, max_row=15 + len(STATUS_LIST)),
                Reference(ws_calc, min_col=AGG + 1, min_row=15, max_row=15 + len(STATUS_LIST)),
                [STATUS[s][1] for s in STATUS_LIST], True)
ws.add_chart(ch2, f"{L(U(18))}{CH_TOP + 1}")
pipe_colors = [HEALTH["Delayed"][0]] + ["2F7FA8"] * 5 + ["7FA9C6", "A0AAB8"]
ch3 = bar_chart(Reference(ws_calc, min_col=AGG, min_row=26, max_row=33),
                Reference(ws_calc, min_col=AGG + 1, min_row=25, max_row=33), pipe_colors, False)
ch3.x_axis.txPr = rich(760, False, TEXT)  # 8 categories: slightly smaller labels so "Overdue" fits
ws.add_chart(ch3, f"{L(U(36))}{CH_TOP + 1}")

# project status table
TB = CH_TOP + CH_ROWS + 2      # section title row
ws.row_dimensions[TB - 1].height = 12
sec_title(TB, 0, 52, "PROJECT STATUS  -  most critical first (Delayed, At Risk, On Track, Not Started, Completed)")
TABLE = [  # header, units, source formula (idx in $HID), fmt, align
    ("#", 1), ("Project", 8), ("Lead", 5), ("Priority", 3), ("Status", 4), ("Start", 3), ("End", 3),
    ("Planned", 3), ("Actual", 4), ("Var.\n(pts)", 3), ("Deadline", 4), ("Health", 4), ("Notes / Next Step", 8)]
TH = TB + 1
ws.row_dimensions[TH].height = 28
spans = []
u = 0
for h, w in TABLE:
    spans.append((u, u + w - 1))
    block(ws, TH, U(u), TH, U(u + w - 1), h, F(8.5, True, WHITE), FILL(NAVY),
          AL("left" if h in ("Project", "Lead", "Notes / Next Step") else "center", "center", wrap=True,
             indent=1 if h in ("Project", "Lead", "Notes / Next Step") else 0))
    u += w
NROWS = 15
IDX = L(HID)
for k in range(1, NROWS + 1):
    r = TH + k
    ws.row_dimensions[r].height = 24
    ws.cell(r, HID, f'=IF({k}>COUNT(Calc!$I${P0}:$I${P1}),"",MATCH(SMALL(Calc!$I${P0}:$I${P1},{k}),Calc!$I${P0}:$I${P1},0))')
    gi = lambda col: f"INDEX(Projects!${col}${P0}:${col}${P1},${IDX}{r})"
    vals = [
        f'=IF(${IDX}{r}="","",{k})',
        f'=IF(${IDX}{r}="","",{gi("C")})',
        f'=IF(${IDX}{r}="","",IF({gi("F")}="","Unassigned",{gi("F")}))',
        f'=IF(${IDX}{r}="","",IF({gi("G")}="","-",{gi("G")}))',
        f'=IF(${IDX}{r}="","",{gi("I")})',
        f'=IF(${IDX}{r}="","",IF(N({gi("J")})=0,"-",{gi("J")}))',
        f'=IF(${IDX}{r}="","",IF(N({gi("K")})=0,"-",{gi("K")}))',
        f'=IF(${IDX}{r}="","",IF({gi("Q")}="","-",{gi("Q")}))',
        f'=IF(${IDX}{r}="","",N({gi("M")}))',
        f'=IF(${IDX}{r}="","",IF({gi("R")}="","-",ROUND({gi("R")}*100,0)))',
        f'=IF(${IDX}{r}="","",IF({gi("U")}="",IF({gi("I")}="Completed","Done","-"),{gi("U")}))',
        f'=IF(${IDX}{r}="","",{gi("W")})',
        f'=IF(${IDX}{r}="","",{gi("O")}&"")',
    ]
    fmts = [None, None, None, None, None, DATE_FMT, DATE_FMT, "0%", "0%", "+0;[Red]-0;0", DEADLINE_FMT, None, None]
    for (u1, u2), v, fm, (h, _w) in zip(spans, vals, fmts, TABLE):
        left = h in ("Project", "Lead", "Notes / Next Step")
        block(ws, r, U(u1), r, U(u2), v,
              F(9, h in ("Project", "Health"), MUTED if h in ("#",) else TEXT),
              FILL(WHITE), AL("left" if left else "center", "center", wrap=h == "Notes / Next Step",
                              indent=1 if left else 0), fmt=fm, bottom=S(LINE2))
    ws.cell(r, U(spans[12][0])).font = F(8, False, "4B5563")
TR0, TR1 = TH + 1, TH + NROWS


def span_rng(i):
    return f"{L(U(spans[i][0]))}{TR0}:{L(U(spans[i][1]))}{TR1}"


hcol = f"${L(U(spans[11][0]))}{TR0}"
for h, (strong, tint, txt, *_r) in HEALTH.items():
    cf(ws, span_rng(11), f'{hcol}="{h}"', FILL(tint), F(9, True, txt))
scol = f"${L(U(spans[4][0]))}{TR0}"
for s_, (tint, txt) in STATUS.items():
    cf(ws, span_rng(4), f'{scol}="{s_}"', FILL(tint), F(8.5, False, txt))
pcol = f"${L(U(spans[3][0]))}{TR0}"
for p_, (tint, txt) in PRIORITY.items():
    cf(ws, span_rng(3), f'{pcol}="{p_}"', None, F(9, True, txt))
lcol = f"${L(U(spans[2][0]))}{TR0}"
cf(ws, span_rng(2), f'{lcol}="Unassigned"', None, F(9, False, "B0B7C3", italic=True))
ws.conditional_formatting.add(span_rng(8), DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1,
                                                       color="7FB2D6", showValue=True))
ws.conditional_formatting.add(span_rng(7), FormulaRule(formula=["TRUE"], font=F(9, False, MUTED)))
FN = TR1 + 1
ws.row_dimensions[FN].height = 18
block(ws, FN, U(0), FN, U(52),
      f'=IF({tot}>{NROWS},"Showing the {NROWS} most critical of "&{tot}&" projects - full list on the Projects sheet.",'
      f'"Var. = % complete minus % of time elapsed (percentage points). Deadline counts from the status date to the baseline end.")',
      F(8, False, MUTED, italic=True), FILL(WHITE), AL("left", "center", indent=1))

# look-ahead & risks panels
PB = FN + 2
ws.row_dimensions[PB - 1].height = 12
sec_title(PB, 0, 25, None)
ws.cell(PB, U(0)).value = '="LOOK-AHEAD  -  next "&LookAhead&" days"'
sec_title(PB, 27, 52, "TOP OPEN RISKS & ISSUES  (by score)")
PH = PB + 1
ws.row_dimensions[PH].height = 22
LA = [("Date", 3), ("Event", 3), ("Project", 7), ("Detail", 13)]
RKT = [("Rating", 3), ("Type", 3), ("Project", 6), ("Description", 14)]


def panel_headers(start_u, cols):
    out = []
    u = start_u
    for h, w in cols:
        out.append((u, u + w - 1))
        left = h in ("Project", "Detail", "Description")
        block(ws, PH, U(u), PH, U(u + w - 1), h, F(8.5, True, WHITE), FILL(NAVY2),
              AL("left" if left else "center", "center", indent=1 if left else 0))
        u += w
    return out


la_spans = panel_headers(0, LA)
rk_spans = panel_headers(27, RKT)
NP = 6
IDX2, IDX3 = L(HID + 1), L(HID + 2)
for j in range(1, NP + 1):
    r = PH + j
    ws.row_dimensions[r].height = 30
    ws.cell(r, HID + 1, f'=IF({j}>COUNT(Calc!$Y${E_K0}:$Y${E_END}),"",MATCH(SMALL(Calc!$Y${E_K0}:$Y${E_END},{j}),'
                        f'Calc!$Y${E_K0}:$Y${E_END},0))')
    ws.cell(r, HID + 2, f'=IF({j}>COUNT({RK}!$O${R0}:$O${R1}),"",MATCH(SMALL({RK}!$O${R0}:$O${R1},{j}),'
                        f'{RK}!$O${R0}:$O${R1},0))')
    ev = lambda col: f"INDEX(Calc!${col}${E_K0}:${col}${E_END},${IDX2}{r})"
    la_vals = [f'=IF(${IDX2}{r}="",IF({j}=1,"-",""),{ev("U")})',
               f'=IF(${IDX2}{r}="","",{ev("V")})',
               f'=IF(${IDX2}{r}="",IF({j}=1,"Nothing scheduled in this window.",""),{ev("W")})',
               f'=IF(${IDX2}{r}="","",{ev("X")})']
    for (u1, u2), v, (h, _w) in zip(la_spans, la_vals, LA):
        left = h in ("Project", "Detail")
        block(ws, r, U(u1), r, U(u2), v, F(9, h == "Project", TEXT), FILL(WHITE),
              AL("left" if left else "center", "center", wrap=True, indent=1 if left else 0),
              fmt=DATE_FMT if h == "Date" else None, bottom=S(LINE2))
    rk = lambda col: f"INDEX({RK}!${col}${R0}:${col}${R1},${IDX3}{r})"
    rk_vals = [f'=IF(${IDX3}{r}="","",{rk("N")})',
               f'=IF(${IDX3}{r}="","",{rk("C")})',
               f'=IF(${IDX3}{r}="",IF({j}=1,"No open risks or issues.",""),{rk("D")}&"")',
               f'=IF(${IDX3}{r}="","",{rk("E")})']
    for (u1, u2), v, (h, _w) in zip(rk_spans, rk_vals, RKT):
        left = h in ("Project", "Description")
        block(ws, r, U(u1), r, U(u2), v, F(8.5 if h == "Description" else 9, h == "Project", TEXT), FILL(WHITE),
              AL("left" if left else "center", "center", wrap=True, indent=1 if left else 0), bottom=S(LINE2))
P_R0, P_R1 = PH + 1, PH + NP
ev_col = f"${L(U(la_spans[1][0]))}{P_R0}"
for evn, key in (("Delivery", "Completed"), ("Kick-off", "On Track"), ("Milestone", "At Risk")):
    cf(ws, f"{L(U(la_spans[1][0]))}{P_R0}:{L(U(la_spans[1][1]))}{P_R1}", f'{ev_col}="{evn}"',
       FILL(HEALTH[key][1]), F(8.5, True, HEALTH[key][2]))
rt_col = f"${L(U(rk_spans[0][0]))}{P_R0}"
for rt, key in (("High", "Delayed"), ("Medium", "At Risk"), ("Low", "On Track")):
    cf(ws, f"{L(U(rk_spans[0][0]))}{P_R0}:{L(U(rk_spans[0][1]))}{P_R1}", f'{rt_col}="{rt}"',
       FILL(HEALTH[key][1]), F(9, True, HEALTH[key][2]))
ty_col = f"${L(U(rk_spans[1][0]))}{P_R0}"
cf(ws, f"{L(U(rk_spans[1][0]))}{P_R0}:{L(U(rk_spans[1][1]))}{P_R1}", f'{ty_col}="Issue"', None,
   F(9, True, HEALTH["Delayed"][2]))
cf(ws, f"{L(U(rk_spans[1][0]))}{P_R0}:{L(U(rk_spans[1][1]))}{P_R1}", f'{ty_col}="Risk"', None,
   F(9, True, HEALTH["At Risk"][2]))
FOOT = P_R1 + 2
ws.row_dimensions[FOOT - 1].height = 10
ws.row_dimensions[FOOT].height = 18
block(ws, FOOT, U(0), FOOT, U(52),
      '="Health is calculated automatically from the schedule at the status date (rules: Guide sheet).'
      '   Source: Projects, Milestones and Risks & Issues sheets."&IF(Settings!$C$16="","","   Prepared by: "&Settings!$C$16)',
      F(8, False, MUTED, italic=True), None, AL("left", "center", indent=1))
ws.print_area = f"A1:{L(LAST)}{FOOT}"
setup_print(ws, paper=9)
ws.page_setup.fitToHeight = 1
ws.sheet_view.zoomScale = 100

# ==========================================================================
# GUIDE
# ==========================================================================
ws = ws_guide
GUIDE_W = {"A": 2, "B": 5, "C": 28, "D": 30, "E": 30, "F": 30, "G": 22}
widths(ws, GUIDE_W)
banner(ws, "Guide  -  how to use this production plan",
       "Everything visual is automatic. You only maintain the white cells on Projects (plus Milestones, "
       "Risks & Issues, Team and Change Log when needed).", 2, 7)
row = 6
g_units = []  # (first row, kind) of each guide block - used to keep blocks together when printing


def g_section(title):
    global row
    g_units.append((row, "section"))
    ws.row_dimensions[row].height = 26
    block(ws, row, 2, row, 7, title, F(12, True, NAVY), None, AL("left", "bottom"), bottom=S(TEAL, "medium"))
    row += 1


def g_text(text, bold=False, height=None, color=TEXT, size=10):
    global row
    g_units.append((row, "text"))
    lines = max(1, len(text) // 120 + 1)
    ws.row_dimensions[row].height = height or 15 * lines + 4
    block(ws, row, 3, row, 7, text, F(size, bold, color), None, AL("left", "center", wrap=True))
    row += 1


def g_steps(steps):
    global row
    g_units.append((row, "table"))
    for i, (title, body) in enumerate(steps, 1):
        lines = max(1, len(body) // 105 + 1)
        ws.row_dimensions[row].height = 15 * lines + 6
        c = ws.cell(row, 2, i)
        c.font, c.fill, c.alignment = F(11, True, WHITE), FILL(TEAL), AL("center", "center")
        ws.cell(row, 3, title).font = F(10, True, NAVY)
        ws.cell(row, 3).alignment = AL("left", "center", wrap=True, indent=1)
        block(ws, row, 4, row, 7, body, F(10), None, AL("left", "center", wrap=True))
        for cc in range(2, 8):
            ws.cell(row, cc).border = Border(bottom=S(LINE2))
        row += 1


def g_lines(text, c1, c2, bold):
    """Wrapped line count of a cell spanning columns c1..c2 (about 1.05 characters per width unit)."""
    cap = sum(GUIDE_W[L(c)] for c in range(c1, c2 + 1)) * (0.95 if bold else 1.05) - 2
    return max(1, len(textwrap.wrap(str(text), int(cap))))


def g_table(headers, rows_, fills=None, col_spans=None):
    global row
    g_units.append((row, "table"))
    col_spans = col_spans or [(3, 3), (4, 7)]
    ws.row_dimensions[row].height = 22
    for (c1, c2), h in zip(col_spans, headers):
        block(ws, row, c1, row, c2, h, F(9, True, WHITE), FILL(NAVY), AL("left", "center", indent=1))
    row += 1
    for i, vals in enumerate(rows_):
        lines = max(g_lines(v, c1, c2, j == 0) for j, (v, (c1, c2)) in enumerate(zip(vals, col_spans)))
        ws.row_dimensions[row].height = 14 * lines + 6
        for j, ((c1, c2), v) in enumerate(zip(col_spans, vals)):
            fl = None
            ft = F(9.5, j == 0)
            if fills and j == 0 and fills[i]:
                fl = FILL(fills[i][0])
                ft = F(9.5, True, fills[i][1])
            block(ws, row, c1, row, c2, v, ft, fl, AL("left", "center", wrap=True, indent=1), bottom=S(LINE2))
        row += 1


g_section("1.  Your routine (about 10 minutes, weekly or monthly)")
g_steps([
    ("Set the status date", "Settings > Status date: the date your figures are valid for (e.g. the last day of the "
                            "month). Leave it blank to always use today. Also update 'Reporting period'."),
    ("Update each project", "Projects sheet: update % Complete, Status, Phase and the Notes / Next Step line. "
                            "If a project will finish late, enter the new date in 'Forecast / Actual End' "
                            "(keep the baseline End Date as approved)."),
    ("Log milestones, risks and issues", "Add or close items on the Milestones and Risks & Issues sheets. "
                                         "Every Delayed project should have an issue with an owner and an action."),
    ("Record approved changes", "When management approves a new date or scope, change the project's baseline "
                                "End Date and add a line to the Change Log."),
    ("Check the Data Check column", "Projects > Data Check (last column) flags missing data and contradictions, "
                                    "e.g. a Closed phase with an open status (rules in section 5). The Dashboard's "
                                    "yellow bar shows how many projects need fixing until every row is OK."),
    ("Present", "Open the Dashboard (and Timeline). File > Print or Export to PDF: the Dashboard is set to one "
                "landscape page."),
])
row += 1
g_section("2.  Adding a new project")
g_text("Go to the first empty row on the Projects sheet (IDs are pre-numbered) and fill the white cells. "
       "Required: Project Name, Project Lead, Priority, Status, Start Date, End Date and % Complete. "
       "Everything else is optional. Dropdowns appear when you click a cell. Example row:")
g_table(["Column", "Example", "Tip"], [
    ("ID", "PRJ-014", "Already filled in - just use the next empty row."),
    ("Project Name *", "Project Oscar", "Short and unique."),
    ("Program / Book", "Program A", "Optional grouping; type a new one if needed."),
    ("Deliverable Type", "AR Experience", "Dropdown (edit the list in Settings)."),
    ("Project Lead *", "Team Member 2", "One accountable person (from the Team sheet)."),
    ("Priority *", "High", "Critical / High / Medium / Low."),
    ("Phase", "Pre-Production", "Dropdown (edit the list in Settings)."),
    ("Status *", "In Progress", "Fixed list."),
    ("Start Date *  /  End Date *", "04/01/2027  /  15/03/2027", "Type dates as day/month/year."),
    ("% Complete *", "10%", "Type the % sign."),
    ("Notes / Next Step", "Storyboard approved; modelling started.", "One line: next action or blocker."),
], col_spans=[(3, 3), (4, 5), (6, 7)])
g_text("Rules of thumb: do not insert or delete rows inside the tables - use the next empty row. "
       "To drop a project set its Status to Cancelled (keeps the history), or clear the row's white cells. "
       "Capacity: 60 projects, 100 milestones, 50 risks/issues, 25 team members.", color=MUTED, size=9.5)
row += 1
g_section("3.  How Health (RAG) is calculated - checked in this order")
g_table(["Result", "Rule"], [
    ("Completed / Cancelled", "Status is Completed or Cancelled."),
    ("Override", "If 'Health Override' is filled, it wins (use sparingly, explain in Notes)."),
    ("Delayed", "Status date is after the baseline End Date and the project is not completed."),
    ("Not Started", "Status is Not Started and the start date is still in the future."),
    ("Delayed", "Schedule variance is 20 points or more behind plan (threshold in Settings)."),
    ("At Risk", "10 points or more behind plan, OR status is Rework / On Hold, OR the forecast end is later than "
                "the baseline."),
    ("On Track", "Everything else. Projects without an end date can only be On Track or At Risk - set an end date."),
], fills=[(HEALTH["Completed"][1], HEALTH["Completed"][2]), ("EEF1F5", "374151"),
          (HEALTH["Delayed"][1], HEALTH["Delayed"][2]), (HEALTH["Not Started"][1], HEALTH["Not Started"][2]),
          (HEALTH["Delayed"][1], HEALTH["Delayed"][2]), (HEALTH["At Risk"][1], HEALTH["At Risk"][2]),
          (HEALTH["On Track"][1], HEALTH["On Track"][2])])
row += 1
g_section("4.  Status, phase, priority and key terms")
g_table(["Status", "Meaning"], [
    ("Not Started", "Approved and scheduled, work has not begun."),
    ("In Progress", "Being produced."),
    ("In Review", "With SME / quality review or client approval."),
    ("Rework", "Returned from review; changes being made."),
    ("On Hold", "Paused by decision or blocked by a dependency."),
    ("Completed", "Delivered and accepted (set % Complete to 100%)."),
    ("Cancelled", "Stopped; kept for the record."),
], fills=[STATUS[s] for s in STATUS_LIST])
row += 1
g_table(["Phase", "What happens - examples", "Usual status"], [
    ("Initiation", "Request received; goals, scope and lead agreed; approval to start.",
     "Not Started, then In Progress"),
    ("Pre-Production", "Planning and design: script, storyboard, style frames, asset list, technical design.",
     "In Progress"),
    ("Production", "Building the content: filming, 3D modelling, animation, AR/VR development, voice-over.",
     "In Progress (On Hold if paused)"),
    ("Post-Production", "Finishing what was produced. Video: editing, colour, sound mix, subtitles, motion "
                        "graphics. Apps and 3D: integration, polishing, optimisation, bug fixing.", "In Progress"),
    ("Review & QA", "Checking against the requirements: SME / client review, device testing.",
     "In Review (Rework if sent back)"),
    ("Delivery", "Handing over the final version: files exported, uploaded or published; awaiting sign-off.",
     "In Progress or In Review"),
    ("Closed", "Accepted and formally closed: sign-off received, files archived, lessons learned.",
     "Completed (or Cancelled)"),
], col_spans=[(3, 3), (4, 5), (6, 7)])
g_text("Phase only describes where the work is - it does not change Health, which comes from Status, the dates and "
       "% Complete. A finished project is Phase = Closed and Status = Completed. A cancelled project can keep the "
       "phase it stopped in. The Data Check (section 5) flags a Phase and Status that contradict each other.",
       color=MUTED, size=9.5)
row += 1
g_table(["Priority", "Definition"], [
    ("Critical", "Management commitment or hard external deadline; protected resources."),
    ("High", "Important deadline linked to a book/program release."),
    ("Medium", "Planned work with some flexibility in timing."),
    ("Low", "Nice to have; can move if capacity is needed elsewhere."),
], fills=[PRIORITY[p] for p in PRIORITY_LIST])
row += 1
g_table(["Term", "Meaning"], [
    ("Baseline", "The approved Start and End dates. Changed only through the Change Log."),
    ("Forecast / Actual End", "Your current expectation (or the real finish date). The gap to the baseline is Slip."),
    ("Planned %", "Share of the baseline duration elapsed at the status date: where the project should be."),
    ("Schedule Variance", "% Complete minus Planned %. -14 means 14 percentage points behind plan."),
    ("SPI", "Schedule Performance Index = % Complete / Planned %. The Dashboard figure is weighted by project "
            "duration (earned value / planned value)."),
    ("Look-ahead", "Kick-offs, deliveries and milestones due in the next N days (Settings)."),
    ("RAID", "Risks, Assumptions, Issues, Dependencies - the Risks & Issues sheet."),
])
row += 1
g_section("5.  Data Check - keeping the register complete and consistent")
g_text("The Data Check column (last column on Projects) shows OK when a row is complete and consistent; "
       "otherwise it lists every problem found. The Dashboard's yellow bar shows how many projects need fixing. "
       "The phase rules use the first and last phase of the list in Settings (Initiation and Closed), so if you "
       "edit that list keep the starting phase first and the closing phase last.", color=TEXT, size=9.5)
g_table(["Data Check message", "What to do"], [
    ("No lead / No priority / No status / No start date / No end date", "Fill in the missing required field."),
    ("End before start", "Correct the Start Date or the baseline End Date."),
    ("Forecast/actual end before start", "Correct the Forecast / Actual End date."),
    ("100% but not Completed", "If the work has been accepted, set Status to Completed and Phase to Closed. "
                               "Otherwise lower % Complete."),
    ("Completed below 100%", "Set % Complete to 100% - or, if work remains, choose the status that fits."),
    ("Not Started but progress above 0%", "Work has begun: set Status to In Progress - or reset % Complete to 0%."),
    ("Completed without actual end date", "Enter the real finish date in Forecast / Actual End."),
    ("Actual end after status date", "A finished project cannot end in the future: correct the actual end date "
                                     "(or the status date in Settings)."),
    ("Closed phase but status open", "Closed means accepted and archived: set Status to Completed (or Cancelled) "
                                     "- or move Phase back to where the work really is."),
    ("Completed but phase not Closed", "Set Phase to Closed."),
    ("Not Started but phase under way", "If work has begun, set Status to In Progress; otherwise set Phase back "
                                        "to Initiation."),
])
row += 1
g_section("6.  Reading the Dashboard and the Timeline")
g_text("Everything on the Dashboard is calculated from the Projects, Milestones and Risks & Issues sheets at the "
       "status date (Settings). Top row of cards, left to right, then the charts and lists below:",
       color=TEXT, size=9.5)
g_table(["Item", "What it shows - how to read it"], [
    ("Total / Active / Completed / Not Started", "Number of projects by status. Active = In Progress, In Review, "
                                                 "Rework or On Hold."),
    ("Avg. progress (active)", "Average % Complete of the active projects that have dates, compared with their "
                               "average Planned % - where they should be today if work ran evenly from start to end."),
    ("SPI (schedule index)", "Work done / work planned to date for the active projects, weighted by duration. 1.00 = on "
                             "plan; 0.88 = about 12% less done than planned. Red below 0.90, amber below 1.00."),
    ("On Track / At Risk / Delayed", "Number of projects with each health (section 3) and their share of the open "
                                     "projects."),
    ("Due in next N days", "Open projects whose baseline End Date falls within the look-ahead window (Settings)."),
    ("Open issues / Open risks", "Items on Risks & Issues that are not Closed. 'Rated High' = score 15 or more."),
    ("Schedule health (doughnut)", "Health of all projects except Cancelled."),
    ("Projects by status (bars)", "Number of projects in each status."),
    ("Delivery pipeline (bars)", "Open projects by baseline End Date: Overdue (end date passed, not completed), this "
                                 "month, the next four months, Later and No date. A tall Overdue or single-month bar "
                                 "shows where the pressure is."),
    ("Project status table", "The 15 most critical projects: Delayed first, then At Risk, On Track, Not Started and "
                             "Completed, each sorted by priority and deadline. Planned = where it should be, Actual = "
                             "% Complete, Var. = Actual minus Planned in percentage points (negative = behind), "
                             "Deadline = days to the baseline end."),
    ("Look-ahead", "Kick-offs, deliveries and milestones due in the look-ahead window, soonest first."),
    ("Top open risks & issues", "The open risks and issues with the highest scores: rating, type, project and "
                                "description."),
    ("Yellow bar at the top", "Number of projects whose Data Check is not OK (section 5). Shown in green when "
                              "all are OK."),
    ("Timeline sheet", "One bar per project from start to end, coloured by health. Dark part = work done (% Complete); "
                       "hatched = running past the baseline end; diamond = milestone; the week of the status date is "
                       "marked in red."),
])
row += 1
g_section("7.  Milestones, risks, team load and change requests")
g_table(["Milestone status", "Meaning"], [
    ("Achieved", "Actual date entered, on or before the planned date."),
    ("Achieved late", "Actual date entered, after the planned date."),
    ("Overdue", "Planned date has passed and no actual date is entered."),
    ("Due soon", "Due within the look-ahead window (Settings)."),
    ("Upcoming", "Due later than the look-ahead window."),
    ("No date", "No planned date entered yet."),
], fills=[(HEALTH[k][1], HEALTH[k][2]) if k else None
          for k in ("Completed", "At Risk", "Delayed", "At Risk", "Not Started", None)])
row += 1
g_table(["Risks & Issues", "Meaning"], [
    ("Risk", "Something that might happen and would hurt the project, e.g. a key animator may leave."),
    ("Issue", "A problem happening now, e.g. the client has not sent the content. Use probability 5."),
    ("Assumption", "Something the plan takes as true that is not confirmed, e.g. the venue is available for filming."),
    ("Dependency", "Something the project needs from others, e.g. approved text from the curriculum team."),
    ("Score and rating", "Score = Probability x Impact (1-25). High = 15-25, Medium = 8-14, Low = 1-7. The scale "
                         "for each is in the column notes on the Risks & Issues sheet."),
    ("Status", "Open = no action yet; In Progress = response under way; Monitoring = response done, still watching; "
               "Closed = no longer a concern (drops off the Dashboard)."),
])
row += 1
g_table(["Team load status", "Meaning"], [
    ("Available", "Leads fewer active projects than their capacity (load below 100%)."),
    ("At capacity", "Leads exactly as many active projects as their capacity (100%)."),
    ("Over-allocated", "Leads more active projects than their capacity: rebalance or re-plan."),
], fills=[(HEALTH[k][1], HEALTH[k][2]) for k in ("On Track", "At Risk", "Delayed")])
row += 1
g_text("Change Log: log a change when it is requested (Decision = Pending) and record the decision later. Only an "
       "approved change updates the Projects sheet. Schedule Impact = days the end date moves (+ later, - earlier).",
       color=TEXT, size=9.5)
g_table(["Change Type", "Use it when", "Example"], [
    ("Scope", "What will be delivered changes: content added, removed or changed.",
     "Two extra scenes added; the Arabic voice-over dropped."),
    ("Schedule", "A start, end or milestone date moves, with the same deliverable.",
     "End date moved from 31 Jan to 28 Feb because the reviewer is away."),
    ("Resource", "People, budget, equipment or suppliers change.",
     "Project paused until the budget is approved; an external studio hired."),
    ("Quality", "The required standard or acceptance criteria change.",
     "Video required in 4K instead of HD; captions added for accessibility."),
    ("Baseline", "The whole plan is reset: management approves new baseline Start and End dates.",
     "Project re-planned after a three-month hold. Update Start and End Date on Projects."),
    ("Other", "Anything that fits none of the above.",
     "Project moved to another program; project lead changed; project cancelled."),
], col_spans=[(3, 3), (4, 5), (6, 7)])
row += 1
g_section("8.  Common questions")
g_table(["Question", "Answer"], [
    ("A name or item is missing from a dropdown.", "Add it first: people on the Team sheet; deliverable types, phases "
                                                   "and programs on Settings. Lead and Program also accept typed values."),
    ("Excel rejects a date, or a date shows as a number.", "Type the date in your computer's date format, e.g. "
                                                           "15/12/2026. If it shows as a number, format the cell as "
                                                           "a date (Home > Number format > Short Date)."),
    ("Excel rejects my % Complete.", "Type it with the % sign (75%) or as a decimal (0.75)."),
    ("How do I remove a project?", "Set Status to Cancelled to keep the history, or clear its white cells. "
                                   "Never delete the row."),
    ("Can I insert rows or columns?", "No - use the next empty row. Capacity: 60 projects, 100 milestones, 50 risks "
                                      "and issues, 25 team members, 50 change requests."),
    ("A project finished. What do I change?", "Status = Completed, % Complete = 100%, Phase = Closed, and the real "
                                              "finish date in Forecast / Actual End. Keep the baseline End Date: the "
                                              "difference is shown as Slip."),
    ("Management approved a new end date.", "Log it in the Change Log as Approved, then update the baseline End Date "
                                            "on Projects (and clear Forecast / Actual End if it is now the same)."),
    ("Health looks wrong for a project.", "Check its dates, % Complete and Status against the rules in section 3. "
                                          "If your judgement still differs, use Health Override and explain why in "
                                          "Notes."),
    ("The Dashboard does not change.", "Check Settings > Status date (blank = today). In Excel set Formulas > "
                                       "Calculation Options > Automatic; if the file opened in Protected View, "
                                       "click Enable Editing."),
    ("Can I filter or sort?", "Use the filter buttons in the header rows to look at a subset, then clear the filter. "
                              "No need to sort: the Dashboard and Timeline sort automatically."),
    ("What is the hidden Calc sheet?", "Helper calculations for the Dashboard and Timeline. Do not unhide or edit it."),
])
row += 1
g_section("9.  Project-management practices built into this workbook")
g_table(["Practice", "Where"], [
    ("Single source of truth", "One register (Projects) feeds every view; no copy-pasting between reports."),
    ("Baseline vs. forecast", "Baseline End Date is kept; slips are shown separately (Slip, hatched bars)."),
    ("Objective, documented RAG", "Health is calculated from the schedule with thresholds in Settings."),
    ("Earned-value schedule metrics", "Planned %, Schedule Variance and SPI per project and for the portfolio."),
    ("Accountability", "One lead per project; Data Check flags gaps and contradictions."),
    ("Prioritisation", "Defined priority levels; Dashboard sorts by health, then priority, then deadline."),
    ("Resource management", "Team sheet compares active projects with each person's capacity."),
    ("Risk & issue management", "RAID log with probability x impact scoring and a risk matrix."),
    ("Change control", "Change Log records every approved change and re-baseline."),
    ("Look-ahead planning", "Dashboard lists what is starting, due or reaching a milestone soon."),
    ("Working calendar", "Weekend and public holidays drive working-days-left."),
])
row += 1
g_section("10.  Sample data - starting your own plan")
g_text("The template is filled with fictional sample data (Project Alpha to Project Mike, Team Member 1 to 5, "
       "and 'Sample:' milestones, risks and change requests) so you can see how every view looks. "
       "To start your own plan, select these ranges and press Delete (do not delete rows or columns):",
       color=TEXT, size=9.5)
g_table(["Sheet", "Clear these cells", "Then"], [
    ("Projects", "C7:O66", "Type your projects from row 7 down."),
    ("Team", "B7:D31", "Add your team first so names appear in the Lead dropdowns."),
    ("Milestones", "B7:G106", "Optional."),
    ("Risks & Issues", "C7:L56", "Optional, but log an issue for every Delayed project."),
    ("Change Log", "C7:L56", "Optional."),
    ("Settings", "C6, C8, C9 and the Programs list (H7:H26)", "Enter your department, period, status date and programs."),
], col_spans=[(3, 3), (4, 5), (6, 7)])
setup_print(ws, landscape=False)


def g_paginate(cap=1090):
    """Insert page breaks so a section heading stays with its first table and no table is split.
    cap = printable page height in sheet points at the fit-to-width scale (about 1150 in Excel and LibreOffice)."""
    bounds = [r for r, _ in g_units] + [row]
    kinds = [k for _, k in g_units]
    hts = lambda a, b: sum(ws.row_dimensions[r].height or 15 for r in range(a, b))
    used, i = hts(1, bounds[0]), 0
    while i < len(g_units):
        j = i
        if kinds[i] == "section":  # heading + intro texts + first table + its notes
            while j + 1 < len(kinds) and kinds[j + 1] == "text":
                j += 1
            if j + 1 < len(kinds) and kinds[j + 1] == "table":
                j += 1
        if kinds[j] == "table":
            while j + 1 < len(kinds) and kinds[j + 1] == "text":
                j += 1
        h = hts(bounds[i], bounds[j + 1])
        if used > 0 and used + h > cap:
            ws.row_breaks.append(Break(id=bounds[i] - 1))
            used = 0
        used += h
        i = j + 1


g_paginate()

# --------------------------------------------------------------------------
wb.active = 0
for wsx in wb.worksheets:
    wsx.sheet_view.tabSelected = wsx is ws_dash
wb.calculation.fullCalcOnLoad = True
wb.properties.creator = None
wb.properties.lastModifiedBy = None
wb.properties.title = "Production Plan Template"
if AR:
    from i18n_ar import localize
    missing = localize(wb)
    if missing and not DATA_FILE:
        with open(OUT + ".missing.json", "w", encoding="utf-8") as fh:
            json.dump(sorted(missing), fh, ensure_ascii=False, indent=1)
        print(f"WARNING: {len(missing)} strings without an Arabic translation -> {OUT}.missing.json")
wb.save(OUT)


def patch_chart_labels(path):
    """openpyxl omits sourceLinked on data-label number formats, so viewers fall
    back to the cell format and print zero labels. Mark the format as our own."""
    import os
    import shutil
    import tempfile
    import zipfile
    tmp = tempfile.mktemp(suffix=".xlsx", dir=os.path.dirname(os.path.abspath(path)))
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/charts/chart"):
                data = data.replace(b'<numFmt formatCode="0;;;"/>',
                                    b'<numFmt formatCode="0;;;" sourceLinked="0"/>')
            zout.writestr(item, data)
    shutil.move(tmp, path)


patch_chart_labels(OUT)
print("saved", OUT)
