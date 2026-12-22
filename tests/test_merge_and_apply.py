"""Tests for merging proposals, the apply safety net and the rule 8 rewrite flag.

The second live run proposed two updates to STRY0010040 (account timing and rehires) plus a
new rehire story. Approving both updates would have let the second undo the first.
"""

import re

import pytest
from openpyxl import load_workbook

from m2s import REPO_ROOT
from m2s.apply import ConflictError, apply_review
from m2s.llm import ScriptedLLM
from m2s.merge import merge_proposals
from m2s.parse import load_transcript
from m2s.propose import validate
from m2s.review import write_review
from m2s.stories import load_stories

DATA = REPO_ROOT / "data"
STORIES = load_stories(DATA / "stories.xlsx")
BY_NUM = {s["Number"]: s for s in STORIES}
UTTS = load_transcript(DATA / "transcript.vtt", DATA / "attendees.json")
ACCOUNT = "STRY0010040"


def proposal(action, cue, quote, summary, story="", changes=None, new_story=None, questions=()):
    p = {"item_id": f"I{cue}", "action": action, "reason": "From the meeting.", "quote": quote, "quote_cue": cue,
         "context_cues": [], "speaker": "Dev Patel", "side": "customer", "time": "00:04:03", "summary": summary,
         "candidates": [story] if story else [], "open_questions": list(questions), "target_story": story}
    if action == "update":
        p["changes"] = changes
    else:
        p["new_story"] = new_story
    return p


def three_proposals():
    timing = proposal("update", "C029", "We want that two business days before the start date", "Account timing", ACCOUNT,
                      {"acceptance_criteria": ["The network account is created 2 business days before the start date, disabled.",
                                               "The username follows the standard first initial + last name format."]})
    rehire_update = proposal("update", "C032", "we need to reactivate their old account", "Rehires reactivate", ACCOUNT,
                             {"acceptance_criteria": ["The network account is created on the start date.",
                                                      "When the hire is a rehire, the flow reactivates the old account."]},
                             questions=["How is a rehire matched to the old account?"])
    rehire_new = proposal("new", "C033", "We'd need a rehire field on the form so the flow can branch", "Rehire field",
                          new_story={"epic": "Accounts and identity", "short_description": "Add rehire field",
                                     "description": "As a hiring manager, I want to mark rehires, so that the old account is reused.",
                                     "acceptance_criteria": ["The catalog item has a rehire variable.", "The flow branches on it."]})
    return [timing, rehire_update, rehire_new]


def scripted(groups):
    seen = []

    def handler(tool, user):
        assert tool == "group_duplicate_proposals"
        seen.append(user)
        return {"groups": groups}
    return ScriptedLLM(handler), seen


def test_two_updates_to_one_story_become_one_merged_update():
    merged_ac = ["The network account is created 2 business days before the start date, disabled.",
                 "When the hire is a rehire, the flow reactivates the old account instead of creating one."]
    llm, seen = scripted([{"ids": ["P1", "P2", "P42"], "action": "update", "target_story": ACCOUNT,
                           "merged_story": {"acceptance_criteria": merged_ac}, "reason": "Same story."}])
    out, merges, skipped = merge_proposals(llm, three_proposals(), STORIES, UTTS)
    # the prompt tells Claude which proposals collide
    assert "P1, P2 all update STRY0010040" in seen[0]
    assert re.search(r"^\[P1\] UPDATE STRY0010040", seen[0], re.M) and re.search(r"^\[P3\] NEW:", seen[0], re.M)
    updates = [p for p in out if p["action"] == "update"]
    assert len(updates) == 1 and updates[0]["changes"] == {"acceptance_criteria": merged_ac}
    kept = updates[0]
    assert kept["quote_cue"] == "C029" and "C032" in kept["context_cues"]
    assert kept["also_quotes"][0]["quote"] == "we need to reactivate their old account"
    assert kept["open_questions"] == ["How is a rehire matched to the old account?"]
    assert len(merges) == 1 and merges[0]["story"] == ACCOUNT and not skipped
    assert any(p["action"] == "new" for p in out)  # the rehire story wasn't in the group


def test_update_and_new_story_merge_and_claude_picks_new():
    story = {"epic": "Accounts and identity", "short_description": "Reactivate the existing account for rehires",
             "description": "As an identity administrator, I want rehires' old accounts reactivated, so that nobody gets two usernames.",
             "acceptance_criteria": ["The catalog item has a rehire variable.",
                                     "When it's set, the Flow Designer flow reactivates the old account and creates no new one."]}
    llm, _ = scripted([{"ids": ["P3", "P2"], "action": "new", "merged_story": story, "reason": "Same rehire work."}])
    out, merges, skipped = merge_proposals(llm, three_proposals(), STORIES, UTTS)
    assert [p["action"] for p in out] == ["update", "new"]
    new = out[1]
    assert new["new_story"]["short_description"] == story["short_description"] and new["target_story"] == ""
    assert new["also_quotes"][0]["quote"] == "we need to reactivate their old account"
    assert new["open_questions"] == ["How is a rehire matched to the old account?"]
    assert out[0]["quote_cue"] == "C029"  # the timing update survives on its own, so no conflict left


def test_code_refuses_merges_that_break_the_rules():
    other = proposal("update", "C018", "we need ten business days", "Lead time", "STRY0010048",
                     {"acceptance_criteria": ["Lead time is 10 business days.", "Admins can override it."]})
    props = three_proposals() + [other]
    llm, _ = scripted([
        {"ids": ["P1", "P4"], "action": "update", "target_story": ACCOUNT,              # two different stories
         "merged_story": {"acceptance_criteria": ["x y z w", "a b c d"]}, "reason": "r"},
        {"ids": ["P2", "P3"], "action": "update", "target_story": "STRY0010001",        # story nobody targeted
         "merged_story": {"acceptance_criteria": ["x y z w", "a b c d"]}, "reason": "r"},
        {"ids": ["P2", "P3"], "action": "new", "merged_story": {"short_description": "Incomplete"}, "reason": "r"},
        {"ids": ["P1", "P99"], "action": "update", "merged_story": {}, "reason": "r"},  # only one real id
    ])
    out, merges, skipped = merge_proposals(llm, props, STORIES, UTTS)
    assert out == props and merges == []
    whys = " | ".join(s["why"] for s in skipped)
    assert "different stories" in whys and "none of the grouped updates targeted" in whys and "missing" in whys


def _review_with_two_updates(tmp_path):
    changes = three_proposals()
    for i, p in enumerate(changes, 1):
        p["change_id"], p["warnings"] = f"CHG-{i:02d}", []
    run = {"transcript": "t", "stories": "s", "model": "m", "changes": changes, "no_change": [], "questions": [],
           "followups": [], "merges": [], "not_stories": [], "dropped": []}
    path = tmp_path / "review.xlsx"
    write_review(DATA / "stories.xlsx", path, run)
    return path


def _decide(path, decisions):
    wb = load_workbook(path)
    ws = wb["Review"]
    firsts = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value]
    for r, d in zip(firsts, decisions):
        ws.cell(row=r, column=13, value=d)
    wb.save(path)


def test_apply_stops_when_two_approved_changes_update_the_same_story(tmp_path):
    path = _review_with_two_updates(tmp_path)
    out = tmp_path / "stories_updated.xlsx"
    _decide(path, ["Approve", "Edit", "Approve"])
    with pytest.raises(ConflictError, match=r"Nothing was written.*CHG-01, CHG-02 all update STRY0010040"):
        apply_review(path, out)
    assert not out.exists()

    # rejecting one of them clears the conflict
    _decide(path, ["Approve", "Reject", "Approve"])
    assert apply_review(path, out) == {"applied": 2, "rejected": 1, "not_reviewed": 0}


def test_rule8_flags_rewrites_the_meeting_does_not_explain():
    cur = BY_NUM["STRY0010081"]  # Send welcome email to new hire
    item = {"item_id": "I12", "quote": "q", "quote_cue": "C039", "speaker": "Dev Patel", "side": "customer", "time": "", "summary": "s"}
    meeting = next(u.text for u in UTTS if u.id == "C039")

    def flags(changes):
        p, err = validate({"action": "update", "target_story": cur["Number"], "changes": changes, "reason": "r"}, item, [cur], meeting)
        assert err is None
        return p["flags"]

    # small edit: fine
    assert flags({"short_description": "Send welcome email to new hire's personal email"}) == []
    # rewritten, but with words from the meeting (the meeting changed it): fine
    assert flags({"short_description": "Personal email three business days before they start with first-day instructions"}) == []
    # rewritten with words nobody said: flagged, not blocked
    f = flags({"description": "As a people operations partner, I want a branded greeting campaign, so that engagement improves."})
    assert len(f) == 1 and "description" in f[0] and "rule 8" in f[0]


def test_followups_drop_rewordings_of_the_same_question():
    from m2s.pipeline import dedupe_questions
    qs = [{"summary": s} for s in [
        "How should a rehire's old account be identified (for example, by Employee ID or previous username)?",
        "How should a rehire's old account be identified (for example, by a previous username or an ID number)?",
        "How should ServiceNow identify the department chair for a faculty hire?",
        "Which ServiceNow group or role identifies the members of the HR onboarding team?",
        "How should ServiceNow know that the standard model is out of stock?",
    ]]
    kept = [q["summary"] for q in dedupe_questions(qs)]
    assert len(kept) == 4 and kept[0] == qs[0]["summary"] and qs[1]["summary"] not in kept


def test_update_warnings_already_in_the_current_story_are_labelled():
    from m2s.lint import lint_proposals
    cur = BY_NUM[ACCOUNT]  # names no ServiceNow artifact before any change
    p = proposal("update", "C029", "We want that two business days before the start date", "Account timing", ACCOUNT,
                 {"acceptance_criteria": ["The network account is created 2 business days before the start date, disabled.",
                                          "The account is enabled on the morning of the start date."]})
    p["change_id"] = "CHG-01"
    lint_proposals([p], STORIES)
    assert p["warnings"] and all(w.startswith("Already in the current story") for w in p["warnings"]), p["warnings"]
    # a warning the change itself introduces is not labelled
    p2 = proposal("update", "C029", "q", "s", ACCOUNT, {"acceptance_criteria": ["Fast", "Make it easy for everyone"]})
    p2["change_id"] = "CHG-02"
    lint_proposals([p2], STORIES)
    assert any(w.startswith("AC 1 is too short") for w in p2["warnings"])
