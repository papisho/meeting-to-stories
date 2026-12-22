"""End-to-end test with a scripted stand-in for Claude.

The scripted model behaves like a decent model, plus one planted fake: it "remembers" a
requirement nobody said. The test checks that the quote check drops it, the scoring works,
and apply only writes approved rows.
"""

import json
import re

from openpyxl import load_workbook

from m2s import REPO_ROOT
from m2s.apply import apply_review
from m2s.llm import ScriptedLLM
from m2s.pipeline import run_pipeline

DATA = REPO_ROOT / "data"
KEY = json.loads((DATA / "answer_key.json").read_text())
STORY = {e["id"]: e.get("story") for e in KEY["expected"]}

ITEMS = [
    ("decision", "confirmed", "Only hiring managers and HR onboarding can see and submit the item", "only people with the hiring manager role, plus the HR onboarding team, should be able to see and submit it", "C007"),
    ("change_to_existing", "confirmed", "Faculty hires need department chair approval after the manager", "for faculty hires the department chair has to approve too, after the manager", "C011"),
    ("open_question", "tentative", "Do adjuncts go through the same approval?", "I need to check with the Provost's office before we decide", "C015"),
    ("change_to_existing", "confirmed", "Laptop lead time is ten business days", "we need ten business days", "C018"),
    ("new_requirement", "confirmed", "Hiring manager can accept a loaner laptop when out of stock", "the hiring manager should be able to pick a loaner laptop on the form", "C020"),
    ("change_to_existing", "superseded", "Ship laptops to home address for remote staff", "ship to the home address for remote people", "C024"),
    ("decision", "confirmed", "Hardware still goes to the IT depot first", "Everything has to come to the IT depot first for imaging and asset tagging", "C025"),
    ("change_to_existing", "confirmed", "Create account two business days early, disabled until start", "We want that two business days before the start date", "C029"),
    ("new_requirement", "confirmed", "Reactivate the old account for rehires", "we need to reactivate their old account instead of creating a new one", "C032"),
    ("idea", "rejected", "Add a virtual agent chatbot", "we could also add a chatbot later", "C035"),
    ("change_to_existing", "confirmed", "Welcome email to personal email 3 business days before start", "We want it to go to their personal email three business days before they start", "C039"),
    ("decision", "confirmed", "Provisioning SLA stays 3 business days", "Yeah, that's still right, three days", "C043"),
    ("open_question", "tentative", "Cost center vs fund code", "Let me confirm with finance and get back to you on that", "C045"),
    ("new_requirement", "confirmed", "Rehire field on the form so the flow can branch", "We'd need a rehire field on the form so the flow can branch", "C033"),
    ("new_requirement", "confirmed", "At-risk dashboard for HR", "We really need a dashboard that shows requests that are at risk", "C047"),
    ("new_requirement", "confirmed", "At-risk dashboard visible to HR onboarding and ITSM", "It should be visible to HR onboarding and IT service management", "C048"),
    ("idea", "parked", "Offboarding", "Let's park offboarding for phase two", "C052"),
    # planted fake: nobody said this
    ("new_requirement", "confirmed", "New hires get a parking pass automatically", "every new hire gets a parking pass automatically", "C003"),
]

PLAN = {  # summary keyword -> (action, anchor id)
    "see and submit": ("update", "U_visibility"), "chair": ("update", "U_approval"),
    "lead time": ("update", "U_laptop_lead"), "two business days": ("update", "U_account_timing"),
    "welcome email": ("update", "U_welcome_email"), "IT depot": ("no_change", None), "SLA stays": ("no_change", None),
    "loaner": ("new", None), "rehire": ("new", None), "dashboard": ("new", None),
}


def handler(tool, user):
    if tool == "record_items":
        return {"items": [dict(kind=k, status=s, summary=sm, quote=q, quote_cue=c, context_cues=[]) for k, s, sm, q, c in ITEMS]}
    if tool == "shortlist_stories":
        matches = []
        for item_id, summary in re.findall(r"^(I\d+): (.*)$", user, re.M):
            action, anchor = next((v for k, v in PLAN.items() if k.lower() in summary.lower()), (None, None))
            stories = [STORY[anchor]] if anchor else []
            if "approval" in summary.lower():
                stories.append("STRY0099999")  # a made-up number: code must ignore it
            matches.append({"item_id": item_id, "stories": stories})
        return {"matches": matches}
    if tool == "group_duplicate_proposals":
        # like the first live run: the rehire and dashboard topics each came up twice
        titles = re.findall(r"^\[(P\d+)\] NEW: (.*)$", user, re.M)
        groups = []
        for word in ("rehire", "dashboard"):
            ids = [pid for pid, t in titles if word in t.lower()]
            groups.append({"ids": ids + ["P99"], "action": "new", "reason": f"Both are the {word} story.",  # P99 doesn't exist: code must ignore it
                           "merged_story": {"epic": "Accounts", "short_description": f"Merged {word} story",
                                            "description": "As an HR onboarding coordinator, I want one story, so that it's built once.",
                                            "acceptance_criteria": ["When the catalog item is submitted, the flow branches.", "A report shows it to the HR onboarding group."]}})
        return {"groups": groups}
    summary = re.search(r"Summary: (.*)", user).group(1)
    shown = re.findall(r"(STRY\d+) \| Epic", user)
    action, anchor = next(v for k, v in PLAN.items() if k.lower() in summary.lower())
    if action == "update":
        target = STORY[anchor]
        assert target in shown, f"retrieval didn't surface {target} for '{summary}'"
        return {"action": "update", "target_story": target, "reason": "Meeting changed this.",
                "changes": {"acceptance_criteria": [f"Updated per meeting: {summary}.", "The change is tested with an ATF test on the catalog item."]}}
    if action == "no_change":
        target = "STRY0010047" if "depot" in summary else "STRY0010108"
        return {"action": "no_change", "target_story": target if target in shown else shown[0], "reason": "Already covered."}
    return {"action": "new", "reason": "Nothing covers this yet.", "new_story": {
        "epic": "Hardware", "short_description": summary,
        "description": f"As a hiring manager, I want this: {summary.lower()}, so that onboarding works.",
        "acceptance_criteria": [f"The catalog item supports: {summary}.", "A fulfillment task (sc_task) is created for the owning group."]}}


def test_full_run_scores_and_applies(tmp_path):
    llm = ScriptedLLM(handler)
    run, result = run_pipeline(llm, DATA / "transcript.vtt", DATA / "stories.xlsx", tmp_path,
                               attendees=DATA / "attendees.json", answer_key=DATA / "answer_key.json", log=lambda *_: None)
    s = result["summary"]
    assert s["caught"] == 10 and s["expected"] == 10
    assert s["traps_avoided"] == 5
    assert s["dropped_by_quote_check"] == 1          # the planted fake
    assert s["extras"] == 0                          # the two duplicate pairs were merged
    assert sum(len(m["merged"]) for m in run["merges"]) == 2
    assert sum(p["action"] == "new" for p in run["changes"]) == 3
    assert {n["why"] for n in run["not_stories"]} >= {"Reversed later in the meeting", "Parked for a later phase"}

    # review workbook has the expected sheets and a decision dropdown
    wb = load_workbook(tmp_path / "review.xlsx")
    assert wb.sheetnames[:2] == ["Review", "Stories"] or "Review" in wb.sheetnames
    for name in ["Open questions", "Not stories", "No change", "Dropped by checks", "Run info"]:
        assert name in wb.sheetnames

    # approve the first two changes, reject the third, leave the rest blank
    ws = wb["Review"]
    firsts = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value]
    ws.cell(row=firsts[0], column=13, value="Approve")
    ws.cell(row=firsts[1], column=13, value="Edit")
    ws.cell(row=firsts[1], column=7, value="Edited by reviewer")
    ws.cell(row=firsts[2], column=13, value="Reject")
    wb.save(tmp_path / "review.xlsx")

    counts = apply_review(tmp_path / "review.xlsx", tmp_path / "stories_updated.xlsx")
    assert counts == {"applied": 2, "rejected": 1, "not_reviewed": len(firsts) - 3}
    out = load_workbook(tmp_path / "stories_updated.xlsx")
    log = list(out["Change log"].iter_rows(min_row=2, values_only=True))
    assert any(row[5] == "Edited by reviewer" for row in log)
    notes = [c.value for c in out["Stories"]["H"] if c.value and "CHG-01" in str(c.value)]
    assert notes, "change notes should trace back to the meeting"
