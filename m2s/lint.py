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


def jaccard(a, b):
    sa, sb = set(tokenize(a)), set(tokenize(b))
    return len(sa & sb) / max(len(sa | sb), 1)


def lint_proposals(proposals, stories):
    by_num = {s["Number"]: s for s in stories}
    targets = Counter(p["target_story"] for p in proposals if p["action"] == "update")
    for p in proposals:
        warnings = []
        if p["action"] == "new":
            st = p["new_story"]
            warnings += check_story(st)
            for s in stories:
                if jaccard(st["short_description"], s["Short description"]) >= 0.5:
                    warnings.append(f"Possible duplicate of {s['Number']} ('{s['Short description']}')")
        elif p["action"] == "update":
            cur = by_num[p["target_story"]]
            merged = {
                "short_description": p["changes"].get("short_description", cur["Short description"]),
                "description": p["changes"].get("description", cur["Description"]),
                "acceptance_criteria": p["changes"].get("acceptance_criteria", cur["Acceptance criteria"]),
            }
            warnings += check_story(merged)
            if targets[p["target_story"]] > 1:
                warnings.append(f"Another proposal also changes {p['target_story']}; review them together")
        p["warnings"] = warnings
    return proposals
