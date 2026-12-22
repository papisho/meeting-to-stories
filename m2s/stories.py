"""Read the existing backlog from Excel.

In production this would read the rm_story table in ServiceNow (Table API or the
ServiceNow connector). For this prototype the backlog lives in an Excel sheet, which the
assignment allows.
"""

from openpyxl import load_workbook

FIELDS = ["Number", "Epic", "Short description", "Description", "Acceptance criteria", "State", "Story points"]


def load_stories(path, sheet="Stories"):
    wb = load_workbook(path, read_only=True)
    ws = wb[sheet]
    rows = ws.iter_rows(values_only=True)
    header = [h for h in next(rows)]
    missing = [f for f in FIELDS[:5] if f not in header]
    if missing:
        raise ValueError(f"Stories sheet is missing columns: {missing}")
    stories = []
    for row in rows:
        if not row or not row[0]:
            continue
        s = {h: ("" if v is None else v) for h, v in zip(header, row)}
        stories.append(s)
    wb.close()
    return stories


def story_text(s):
    return f"{s['Number']} | Epic: {s['Epic']}\nShort description: {s['Short description']}\nDescription: {s['Description']}\nAcceptance criteria:\n{s['Acceptance criteria']}"
