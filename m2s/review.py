"""Step 7 (human): write the Review workbook.

The workbook is a copy of the backlog plus a Review sheet. Each proposed change is a group
of rows (one row per field) with the quote it's based on. The reviewer sets Decision to
Approve, Edit (after changing the yellow Proposed cells) or Reject. Nothing touches the
backlog until `python -m m2s apply` reads those decisions.
"""

from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
EDIT_FILL = PatternFill("solid", fgColor="FFF2CC")
NEW_FILL = PatternFill("solid", fgColor="E2EFDA")
UPD_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

REVIEW_COLS = [
    ("Change ID", 10), ("Action", 9), ("Story", 13), ("Epic", 18), ("Field", 16),
    ("Current", 45), ("Proposed (edit me)", 55), ("Evidence from the meeting", 45),
    ("Said by", 20), ("Time", 9), ("Why", 35), ("Checks", 35), ("Decision", 11), ("Reviewer notes", 25),
]
FIELD_KEYS = [("short_description", "Short description"), ("description", "Description"), ("acceptance_criteria", "Acceptance criteria")]
GROUP_COLS = [1, 2, 3, 4, 8, 9, 10, 11, 12, 13, 14]  # merged across a change's rows


def ac_text(v):
    if isinstance(v, list):
        return "\n".join(f"{i}. {line.strip()}" for i, line in enumerate(v, 1))
    return str(v)


def _header(ws, cols):
    for i, (name, width) in enumerate(cols, 1):
        c = ws.cell(row=1, column=i, value=name)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = width
    ws.freeze_panes = "A2"


def _table_sheet(wb, title, cols, rows):
    ws = wb.create_sheet(title)
    _header(ws, cols)
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = WRAP
            c.border = BOX
    return ws


def write_review(stories_path, out_path, run):
    wb = load_workbook(stories_path)
    stories = {r[0].value: r for r in wb["Stories"].iter_rows(min_row=2) if r[0].value}
    col = {c.value: i for i, c in enumerate(wb["Stories"][1])}

    ws = wb.create_sheet("Review", 0)
    _header(ws, REVIEW_COLS)
    dv = DataValidation(type="list", formula1='"Approve,Edit,Reject"', allow_blank=True)
    ws.add_data_validation(dv)

    row = 2
    for p in run["changes"]:
        if p["action"] == "update":
            cur = stories[p["target_story"]]
            epic = cur[col["Epic"]].value
            fields = [(label, cur[col[label]].value, ac_text(p["changes"][key])) for key, label in FIELD_KEYS if key in p["changes"]]
        else:
            st = p["new_story"]
            epic = st.get("epic", "")
            fields = [(label, "", ac_text(st[key])) for key, label in FIELD_KEYS]
        first = row
        fill = UPD_FILL if p["action"] == "update" else NEW_FILL
        for label, current, proposed in fields:
            ws.cell(row=row, column=5, value=label)
            ws.cell(row=row, column=6, value=current)
            ws.cell(row=row, column=7, value=proposed).fill = EDIT_FILL
            row += 1
        values = {
            1: p["change_id"], 2: p["action"].upper(), 3: p.get("target_story") or "(new)", 4: epic,
            8: "\n".join([f"\"{p['quote']}\""] + [f"Also: \"{a['quote']}\" ({a['speaker']}, {a['time']})" for a in p.get("also_quotes", [])]),
            9: f"{p['speaker']} ({p['side']})", 10: p["time"], 11: p["reason"],
            12: "\n".join(f"- {w}" for w in p["warnings"]) or "OK", 13: None, 14: None,
        }
        for c, v in values.items():
            ws.cell(row=first, column=c, value=v)
            if row - 1 > first:
                ws.merge_cells(start_row=first, start_column=c, end_row=row - 1, end_column=c)
        ws.cell(row=first, column=2).fill = fill
        dv.add(ws.cell(row=first, column=13))
        for r in range(first, row):
            for c in range(1, len(REVIEW_COLS) + 1):
                ws.cell(row=r, column=c).alignment = WRAP
                ws.cell(row=r, column=c).border = BOX

    _table_sheet(wb, "Open questions", [("Question", 50), ("Raised by", 22), ("Time", 9), ("Evidence from the meeting", 60)],
                 [[q["summary"], f"{q['speaker']} ({q['side']})", q["time"], f"\"{q['quote']}\""]
                  for q in run["questions"] + run.get("followups", [])])
    _table_sheet(wb, "Not stories", [("Item", 50), ("Why it's not a story", 30), ("Said by", 22), ("Time", 9), ("Evidence", 55)],
                 [[n["summary"], n["why"], f"{n['speaker']} ({n['side']})", n["time"], f"\"{n['quote']}\""] for n in run["not_stories"]])
    _table_sheet(wb, "No change", [("Item", 50), ("Already covered by", 14), ("Why", 50), ("Evidence", 50)],
                 [[n["summary"], n["target_story"], n["reason"], f"\"{n['quote']}\""] for n in run["no_change"]])
    _table_sheet(wb, "Dropped by checks", [("Item", 50), ("Reason", 45), ("What the model claimed", 60)],
                 [[d.get("summary", ""), d["drop_reason"], f"{d.get('quote_cue', '')}: \"{d.get('quote', '')}\""] for d in run["dropped"]])

    info = wb.create_sheet("Run info")
    for r in [
        ("How to review", "For each change in the Review sheet, set Decision to Approve, Edit or Reject. "
                          "To edit, change the yellow 'Proposed' cells first, then pick Edit. "
                          "Then run:  python -m m2s apply <this file>"),
        ("Transcript", run["transcript"]), ("Backlog", run["stories"]), ("Model", run["model"]),
        ("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Proposed changes", len(run["changes"])), ("Open questions", len(run["questions"]) + len(run.get("followups", []))),
        ("Merged duplicates", sum(len(m["merged"]) for m in run.get("merges", []))),
        ("Not stories", len(run["not_stories"])), ("No change needed", len(run["no_change"])),
        ("Dropped by checks", len(run["dropped"])),
    ]:
        info.append(list(r))
    info.column_dimensions["A"].width = 20
    info.column_dimensions["B"].width = 100
    for row_cells in info.iter_rows():
        row_cells[0].font = Font(bold=True)
        row_cells[1].alignment = WRAP

    wb.active = 0
    wb.save(out_path)
