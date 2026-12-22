"""Deterministic story checker (no AI). Standard library only, so it runs anywhere.

Usage:
    python check_story.py story.json
where story.json has: short_description, description, acceptance_criteria (list or numbered text).
Prints a JSON list of warnings; empty list means the story passed.
"""

import json
import re
import sys

VAGUE = ["user-friendly", "user friendly", "easy", "easily", "fast", "quickly", "intuitive", "seamless",
         "robust", "appropriate", "appropriately", "properly", "as needed", "etc", "efficient", "simple", "accessible", "handled"]

BARE_DAYS = re.compile(r"\b(\d+|one|two|three|four|five|six|seven|eight|nine|ten)\s+days?\b", re.I)

SN_TERMS = re.compile(
    r"\b(catalog item|variable|user criteria|role|acl|flow designer|flow|subflow|notification|email|sla|report|"
    r"dashboard|ui policy|client script|business rule|approval|task|assignment group|form|portal|"
    r"knowledge|import set|transform map|atf|[a-z]+_[a-z_]+)\b", re.I)

CUSTOMIZE = re.compile(r"\b(modify|change|edit|customi[sz]e)\b.{0,30}\b(out[- ]of[- ]box|ootb|oob|baseline)\b", re.I)

DESC_RE = re.compile(r"^\s*as an? .+?, i want .+?, so that .+", re.I | re.S)


def split_ac(ac):
    if isinstance(ac, list):
        lines = ac
    else:
        lines = [l for l in str(ac).splitlines() if l.strip()]
    return [re.sub(r"^\s*(\d+[.)]|[-*])\s*", "", l).strip() for l in lines if l.strip()]


def check_story(story):
    warnings = []
    short = str(story.get("short_description", "")).strip()
    desc = str(story.get("description", "")).strip()
    ac = split_ac(story.get("acceptance_criteria", []))

    if not short:
        warnings.append("Missing short description")
    elif len(short) > 100:
        warnings.append(f"Short description is {len(short)} characters (keep under 100)")
    elif short.endswith("."):
        warnings.append("Short description ends with a period")

    if not DESC_RE.match(desc):
        warnings.append("Description isn't in 'As a ..., I want ..., so that ...' form")
    elif re.match(r"^\s*as an? user\b", desc, re.I):
        warnings.append("Description uses the generic role 'user'; name the real role")

    if len(ac) < 2:
        warnings.append(f"Only {len(ac)} acceptance criteria (need 2 to 7)")
    elif len(ac) > 7:
        warnings.append(f"{len(ac)} acceptance criteria (keep to 7 or fewer; maybe split the story)")
    for i, line in enumerate(ac, 1):
        if len(line.split()) < 4:
            warnings.append(f"AC {i} is too short to test: '{line}'")
        low = f" {line.lower()} "
        hits = [w for w in VAGUE if re.search(rf"\b{re.escape(w)}\b", low)]
        if hits:
            warnings.append(f"AC {i} uses vague wording: {', '.join(hits)}")
        if BARE_DAYS.search(line):
            warnings.append(f"AC {i} says days without 'business' or 'calendar'")

    if not SN_TERMS.search(" ".join([short, desc] + ac)):
        warnings.append("Doesn't name any ServiceNow artifact (catalog item, variable, role, flow, table...)")
    if CUSTOMIZE.search(" ".join([desc] + ac)):
        warnings.append("Asks to modify out-of-box behavior; prefer configuration")
    return warnings


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("usage: python check_story.py story.json")
    with open(sys.argv[1], encoding="utf-8") as f:
        print(json.dumps(check_story(json.load(f)), indent=2))
