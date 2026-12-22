"""Step 6 (code): check proposals against the story rules.

The per-story rules live in the Claude skill (skills/servicenow-story-writer), so the
same checker works inside this pipeline and on its own. This module adds the checks that
need the whole backlog: possible duplicates and two proposals touching the same story.
Warnings don't block anything. They show up in the Review sheet for the human.
"""

import importlib.util
import re
from collections import Counter

from . import REPO_ROOT
from .match import tokenize

SKILL_DIR = REPO_ROOT / "skills" / "servicenow-story-writer"

_spec = importlib.util.spec_from_file_location("check_story", SKILL_DIR / "scripts" / "check_story.py")
_check = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_check)
check_story = _check.check_story
split_ac = _check.split_ac


def story_rules_text():
    """The '## Story rules' section of SKILL.md, used inside the Claude prompt."""
    md = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
    m = re.search(r"## Story rules\n(.*)", md, re.S)
    return m.group(1).strip() if m else md


# Words that show up in half the backlog ("Add ... variable to the catalog item"), so sharing
# them says nothing about two stories being the same. The first run flagged 13 unrelated
# "Add ... variable" stories as duplicates because of these.
TEMPLATE_WORDS = set(tokenize("add new create update variable field catalog item form story request "
                              "onboarding hire hiring manager show allow user set"))


def jaccard(a, b):
    sa = set(tokenize(a)) - TEMPLATE_WORDS
    sb = set(tokenize(b)) - TEMPLATE_WORDS
    if len(sa & sb) < 2:
        return 0.0
    return len(sa & sb) / max(len(sa | sb), 1)


def lint_proposals(proposals, stories):
    by_num = {s["Number"]: s for s in stories}
    targets = Counter(p["target_story"] for p in proposals if p["action"] == "update")
    news = [p for p in proposals if p["action"] == "new"]
    for p in proposals:
        warnings = list(p.get("flags", []))  # from propose.py validation (rule 8)
        if p["action"] == "new":
            st = p["new_story"]
            warnings += check_story(st)
            close = sorted(((jaccard(st["short_description"], s["Short description"]), s) for s in stories),
                           key=lambda x: -x[0])
            for score, s in close[:2]:
                if score >= 0.5:
                    warnings.append(f"Possible duplicate of {s['Number']} ('{s['Short description']}')")
            for o in news:
                text = lambda x: f"{x['new_story']['short_description']} {x['new_story']['description']}"
                if o is not p and jaccard(text(p), text(o)) >= 0.4:
                    warnings.append(f"May overlap with {o['change_id']} (also a new story); review them together")
        elif p["action"] == "update":
            cur = by_num[p["target_story"]]
            merged = {
                "short_description": p["changes"].get("short_description", cur["Short description"]),
                "description": p["changes"].get("description", cur["Description"]),
                "acceptance_criteria": p["changes"].get("acceptance_criteria", cur["Acceptance criteria"]),
            }
            # Warnings the current story already has aren't caused by this update; rule 8 says
            # keep the existing wording, so they're labelled instead of blamed on the change.
            before = set(check_story({"short_description": cur["Short description"], "description": cur["Description"],
                                      "acceptance_criteria": cur["Acceptance criteria"]}))
            warnings += [w if w not in before else f"Already in the current story, not caused by this change: {w}"
                         for w in check_story(merged)]
            if targets[p["target_story"]] > 1:
                warnings.append(f"Another proposal also changes {p['target_story']}; review them together")
        p["warnings"] = warnings
    return proposals
