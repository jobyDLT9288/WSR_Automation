"""Builds the weekly data-feed workbook that is filled in each week and uploaded to Template mode.

    python make_data_feed_template.py            # writes Data_Feed_Templates/WSR_Data_Feed_Template.xlsx

How the workbook works:
  * Sheet 1 is the INDEX: one row per sheet, saying what data that sheet holds. The app reads it first, so it
    knows what every sheet is, and warns you if the Index and the real sheets disagree.
  * Then one sheet per DATA SOURCE (Incidents, Change Requests, ...). You paste the raw export into each. There are no
    pre-made columns and no summary tables: trends, KPIs, breakdowns and ageing are worked out from the raw rows.
  * A new source is a new sheet: add it in Excel, paste the export at A1, and add one row to the Index.
  * Report_Info and Notes hold the few things that are in no export (the period, change restrictions, next steps).
  * README (last tab) explains how to fill the file. The app never reads it as data.

To change the starter sheets, edit SOURCES below and run this script again.
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT_DIR = Path(__file__).parent / "Data_Feed_Templates"
FILE_NAME = "WSR_Data_Feed_Template.xlsx"
VERSION = "3.0"

TEAL, LABEL_GREY, EDGE, HINT = "164E5E", "EEF2F4", "C9D3D8", "6B7385"

# (sheet name, tab colour, what to paste, what the Index says it contains). Add a line to add a starter source.
SOURCES = [
    ("Incidents", "1F4E79", "the incident export (ServiceNow or similar)",
     "Incident export: one row per incident."),
    ("Change Requests", "2E7D32", "the change request export",
     "Change request export: one row per change request."),
    ("Service Requests", "00838F", "the service request export",
     "Service request export: one row per service request."),
    ("Vulnerabilities", "B71C1C", "the vulnerability scanner export",
     "Vulnerability scanner export: one row per finding."),
]

REPORT_INFO = [
    ("Report title", "WTA: Weekly Status Report", "Cover slide title."),
    ("Reporting week start", None, "First day of the week, YYYY-MM-DD."),
    ("Reporting week end", None, "Last day of the week, YYYY-MM-DD."),
    ("Reporting period label", None, "Exactly as it should read on the cover and footer, e.g. 23 – 29 November 2026."),
    ("Prepared by", None, "Name or team."),
]

# the Index rows for the sheets that are not paste-in exports
INDEX_ABOUT = {
    "Index": "This sheet. One row per sheet in this file, saying what it holds. Add a row whenever you add a sheet.",
    "Report_Info": "Reporting period and who prepared the report (facts that are in no export).",
    "Notes": "Free-text context that is in no export: change restrictions, KT status, blockers, next steps, SLA remarks.",
    "README": "How to fill in this file. Not data; ignored by the generator.",
}


def _header(cell):
    cell.fill = PatternFill("solid", fgColor=TEAL)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def sheet_order() -> list[str]:
    return ["Index"] + [s[0] for s in SOURCES] + ["Report_Info", "Notes", "README"]


def _index(wb):
    ws = wb.active
    ws.title = "Index"
    ws.sheet_properties.tabColor = "000000"
    heads = ("Sheet no.", "Sheet name", "What it contains", "Notes for the generator")
    for c, h in enumerate(heads, 1):
        _header(ws.cell(row=1, column=c, value=h))
    tip = Comment("Optional. Anything that helps read the sheet: what a column means, which date is the resolved date, "
                  "units, rows to ignore. The generator follows these notes.", "WSR data feed")
    tip.width, tip.height = 280, 90
    ws.cell(row=1, column=4).comment = tip
    about = {name: text for name, _, _, text in SOURCES}
    about.update(INDEX_ABOUT)
    for no, name in enumerate(sheet_order(), 1):
        ws.cell(row=no + 1, column=1, value=no).alignment = Alignment(horizontal="center", vertical="top")
        ws.cell(row=no + 1, column=2, value=name).font = Font(bold=True)
        ws.cell(row=no + 1, column=3, value=about[name]).alignment = Alignment(vertical="top", wrap_text=True)
    for r in range(len(sheet_order()) + 2, 40):           # room for new sheets: just keep filling rows
        ws.cell(row=r, column=3).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(row=r, column=4).alignment = Alignment(vertical="top", wrap_text=True)
    for r in range(2, 40):
        ws.cell(row=r, column=4).alignment = Alignment(vertical="top", wrap_text=True)
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = Border(bottom=Side(style="thin", color=EDGE))
    ws.column_dimensions["A"].width = 11
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 80
    ws.column_dimensions["D"].width = 64
    ws.freeze_panes = "A2"


def _source_sheet(wb, name, color, what):
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = color
    # One instruction in A1 only. Pasting an export at A1 replaces it; if it is left, the app ignores it
    # because a header is the first row with at least two filled cells.
    hint = ws.cell(row=1, column=1, value=f"Paste {what} here: select A1 and paste, including its header row. This line is replaced.")
    hint.font = Font(italic=True, color=HINT)
    ws.column_dimensions["A"].width = 24
    for col in "BCDEFGHIJKLMNOPQRSTUVWXYZ":
        ws.column_dimensions[col].width = 20
    ws.freeze_panes = "A2"


def _report_info(wb):
    ws = wb.create_sheet("Report_Info")
    ws.sheet_properties.tabColor = TEAL
    for c, h in enumerate(("Field", "Value", "Notes"), 1):
        _header(ws.cell(row=1, column=c, value=h))
    for r, (field, value, note) in enumerate(REPORT_INFO, 2):
        label = ws.cell(row=r, column=1, value=field)
        label.fill = PatternFill("solid", fgColor=LABEL_GREY)
        label.font = Font(bold=True)
        ws.cell(row=r, column=2, value=value)
        ws.cell(row=r, column=3, value=note).font = Font(color=HINT)
        for c in (1, 2, 3):
            ws.cell(row=r, column=c).border = Border(bottom=Side(style="thin", color=EDGE))
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 44
    ws.column_dimensions["C"].width = 70
    ws.freeze_panes = "A2"


def _notes(wb):
    ws = wb.create_sheet("Notes")
    ws.sheet_properties.tabColor = "455A64"
    for c, h in enumerate(("Topic", "Note"), 1):
        _header(ws.cell(row=1, column=c, value=h))
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 120
    for r in range(2, 202):                       # room for 200 notes, already wrapped
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"


def _readme(wb):
    ws = wb.create_sheet("README")
    ws.sheet_properties.tabColor = "9E9E9E"
    rows = [
        ("Topic", "Details"),
        ("What this is", "The weekly data feed for the WSR generator. Each sheet is one data source: you paste the raw export into "
                         "it. The generator works out the KPIs, trends, breakdowns and ageing itself, so you do not enter any totals "
                         "or charts by hand."),
        ("The Index", "Sheet 1 lists every sheet and what it holds. The generator reads it first, so it understands each sheet "
                      "before it fills the report. Use the 'Notes for the generator' column for anything that helps read a sheet, "
                      "e.g. which date column is the resolved date. If the Index and the real sheets disagree, the upload screen "
                      "tells you."),
        ("Each week", "Start from a fresh copy of this file and save it as WSR_Data_Feed_<week ending date>.xlsx. For each data "
                      "sheet, select cell A1 and paste the export (include its header row). Delete last week's rows first."),
        ("A new data source", "Add a sheet (right-click a tab > Insert, or copy a tab). Name it for what it is, e.g. Patching, "
                              "Alerts, Problem Records. Paste the export at A1 with its header row. Then add one row to the Index: "
                              "the sheet's number, its name and what it contains. No columns to define, nothing to configure."),
        ("Empty sheets", "Fine. An empty sheet means 'no data this week'."),
        ("Report_Info", "The few facts that are in no export: reporting period, who prepared it. Fill the Value column."),
        ("Notes", "Free text for context that is in no export: change restrictions, KT status, blockers, next steps, SLA remarks. "
                  "One note per row with a short Topic. Add as many rows as you need."),
        ("New slides", "Something new this week? Put its data in a sheet, list it in the Index, then in the app use 'Add a new "
                       "slide' and describe what you want to see."),
        ("Keep in mind", "Keep the header row directly above the data (no blank rows between). Use real dates where you can. "
                         "Leave cells empty when you don't know; don't use formulas, enter values. Keep this README as the last tab: "
                         "the generator ignores it."),
        ("Version", f"{VERSION}, generated {date.today().isoformat()} by make_data_feed_template.py."),
    ]
    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if r == 1:
                _header(cell)
            elif c == 1:
                cell.font = Font(bold=True)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 110
    ws.freeze_panes = "A2"


def build(path: Path) -> Path:
    wb = Workbook()
    _index(wb)
    for name, color, what, _ in SOURCES:
        _source_sheet(wb, name, color, what)
    _report_info(wb)
    _notes(wb)
    _readme(wb)
    assert wb.sheetnames == sheet_order(), wb.sheetnames       # the Index rows and the tabs must agree
    wb.properties.title = "WSR weekly data feed"
    wb.properties.creator = "WSR Automation"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


if __name__ == "__main__":
    out = build(OUT_DIR / FILE_NAME)
    print(f"Wrote {out}  (Index, {len(SOURCES)} source sheets, Report_Info, Notes, README)")
