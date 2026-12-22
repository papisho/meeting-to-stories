"""Step 8 (code): apply only what a person approved.

Reads the Decision column of the Review sheet. Approve or Edit applies the (possibly edited)
Proposed text; Reject and blank are skipped. New stories get the next story number and
start in Draft. If two approved changes update the same story, nothing is written: the
second would silently overwrite the first, so the reviewer has to pick one (or merge them by
hand into one row) first. Every applied change is written to a Change log sheet, and the story's
"Change notes" column records where the change came from, so there's always a trail
back to the meeting.

In ServiceNow this step would be a PATCH/POST on the rm_story table (Table API) or the
ServiceNow connector's update/create record actions, with the same audit note as a work note.
"""

import re
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Alignment

APPLY = {"approve", "approved", "edit", "edited"}


class ConflictError(Exception):
    """Two approved changes target the same story."""


def find_conflicts(groups):
    """{story: [change ids]} for every story that more than one approved update targets."""
    by_story = {}
    for g in groups:
        if g["decision"] in APPLY and g["action"] == "update":
            by_story.setdefault(g["story"], []).append(g["change_id"])
    return {story: ids for story, ids in by_story.items() if len(ids) > 1}


def read_decisions(ws):
    groups, cur = [], None
    header = [c.value for c in ws[1]]
    ix = {name: i for i, name in enumerate(header)}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[ix["Change ID"]]:
            cur = {
                "change_id": row[ix["Change ID"]], "action": str(row[ix["Action"]]).lower(),
                "story": row[ix["Story"]], "epic": row[ix["Epic"]],
                "decision": (row[ix["Decision"]] or "").strip().lower(),
                "evidence": row[ix["Evidence from the meeting"]], "said_by": row[ix["Said by"]],
                "fields": {},
            }
            groups.append(cur)
        if cur and row[ix["Field"]]:
            cur["fields"][row[ix["Field"]]] = row[ix["Proposed (edit me)"]] or ""
    return groups


def apply_review(review_path, out_path, source_label="meeting"):
    wb = load_workbook(review_path)
    groups = read_decisions(wb["Review"])
    conflicts = find_conflicts(groups)
    if conflicts:  # checked before anything is changed or saved
        detail = "; ".join(f"{', '.join(ids)} all update {story}" for story, ids in sorted(conflicts.items()))
        raise ConflictError(f"Nothing was written. Approved changes conflict: {detail}. "
                            "Approve only one change per story (edit it to include the other's text if needed), "
                            "set the others to Reject, and run apply again.")
    ws = wb["Stories"]
    header = [c.value for c in ws[1]]
    if "Change notes" not in header:
        ws.cell(row=1, column=len(header) + 1, value="Change notes")
        header.append("Change notes")
    col = {h: i + 1 for i, h in enumerate(header)}
    rows = {ws.cell(row=r, column=1).value: r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value}
    next_num = max(int(re.sub(r"\D", "", n)) for n in rows) + 1

    log = wb["Change log"] if "Change log" in wb.sheetnames else wb.create_sheet("Change log")
    if log.max_row == 1 and log.cell(row=1, column=1).value is None:
        log.append(["Change ID", "Action", "Story", "Field", "Old value", "New value", "Decision", "Applied at"])

    counts = {"applied": 0, "rejected": 0, "not_reviewed": 0}
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    for g in groups:
        if g["decision"] not in APPLY:
            counts["rejected" if g["decision"].startswith("reject") else "not_reviewed"] += 1
            continue
        if g["action"] == "update":
            r = rows.get(g["story"])
            if r is None:
                print(f"  ! {g['change_id']}: story {g['story']} not found, skipped")
                continue
            number = g["story"]
        else:
            number = f"STRY00{next_num}"
            next_num += 1
            r = ws.max_row + 1
            ws.cell(row=r, column=col["Number"], value=number)
            ws.cell(row=r, column=col["Epic"], value=g["epic"])
            ws.cell(row=r, column=col["State"], value="Draft")
            rows[number] = r
        for field, new in g["fields"].items():
            old = ws.cell(row=r, column=col[field]).value
            ws.cell(row=r, column=col[field], value=new)
            log.append([g["change_id"], g["action"].upper(), number, field, old, new, g["decision"].capitalize(), now])
        note = f"{now}: {g['action']} via {g['change_id']} from {source_label}, {g['said_by']}: {g['evidence']}"
        prev = ws.cell(row=r, column=col["Change notes"]).value
        ws.cell(row=r, column=col["Change notes"], value=f"{prev}\n{note}" if prev else note)
        for c in range(1, len(header) + 1):
            ws.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top")
        counts["applied"] += 1

    ws.column_dimensions[ws.cell(row=1, column=col["Change notes"]).column_letter].width = 60
    wb.active = wb.sheetnames.index("Stories")
    wb.save(out_path)
    return counts
