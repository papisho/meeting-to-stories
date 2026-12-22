"""Step 5b (Claude + code): merge proposals that describe the same change.

The first live run showed a real weakness: when a customer comes back to a topic later in
the meeting ("oh, and for rehires..."), extraction finds two items and the agent proposes
two stories for one change. The second run showed the same thing with updates: two
proposals rewrote the same story (STRY0010040), and approving both would have let the
second one silently undo the first.

So this step looks at every proposal, updates as well as new stories:

- two updates to the same story become one merged update
- an update and a new story about the same work become one proposal, and Claude picks
  whether it's an update or a new story

Deciding "are these the same change?" and writing the merged text are judgment calls, so
Claude does both in ONE call. Everything else is code: checking the ids it returns, that a
merged update targets a story one of the proposals already targeted, that a merged story is
complete, carrying over the other quotes and open questions, and logging the merge so the
reviewer can see it happened.
"""

from collections import defaultdict

from .propose import rewrite_flags, unchanged_fields_removed
from .stories import story_text

SYSTEM = """You review proposed backlog changes from one meeting. Each proposal is either an
UPDATE to one existing story or a NEW story. Find the ones that describe the same piece of
work, for example two stories that both add a rehire field and branch, a dashboard story plus
a separate story about who can see that dashboard, or two updates to the same story.

Rules:
- Every story may be updated by at most one proposal once you're done. If two updates
  target the same story, put them in one group, unless one of them is really the same work
  as a NEW story; then group it with that new story instead.
- Group only true duplicates or parts of one story that a team would build and test
  together. Don't group proposals just because they share an epic or a topic word.
- For each group, pick the action:
  - "update": the merged change belongs in an existing story. target_story must be a story
    that one of the grouped updates already targets. Give only the fields that change, with
    their full new text. Keep the existing story's wording wherever the meeting didn't change it.
  - "new": the work isn't covered by an existing story. Give the complete story: epic,
    short_description, description and acceptance_criteria.
- The merged text keeps every detail from the group, using the meeting's exact wording for
  numbers and units. Don't add anything that isn't in the proposals.
- Leave out proposals that have no duplicate. An empty list of groups is a fine answer."""

TOOL = {
    "name": "group_duplicate_proposals",
    "description": "Groups of proposals that should be one change, each with the merged result.",
    "input_schema": {
        "type": "object",
        "properties": {
            "groups": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "ids": {"type": "array", "items": {"type": "string"}},
                        "action": {"type": "string", "enum": ["update", "new"]},
                        "target_story": {"type": "string", "description": "For update: the story number."},
                        "merged_story": {
                            "type": "object",
                            "description": "For update: only the fields that change. For new: the complete story.",
                            "properties": {
                                "epic": {"type": "string"},
                                "short_description": {"type": "string"},
                                "description": {"type": "string"},
                                "acceptance_criteria": {"type": "array", "items": {"type": "string"}},
                            },
                        },
                        "reason": {"type": "string"},
                    },
                    "required": ["ids", "action", "merged_story", "reason"],
                },
            }
        },
        "required": ["groups"],
    },
}

STORY_FIELDS = ("short_description", "description", "acceptance_criteria")


def _ac(v):
    return "\n".join(f"  - {a}" for a in v) if isinstance(v, list) else str(v)


def _show(pid, p, by_num):
    quote = f"Meeting quote: \"{p['quote']}\" ({p['speaker']})"
    if p["action"] == "new":
        st = p["new_story"]
        return (f"[{pid}] NEW: {st['short_description']}\nEpic: {st.get('epic', '')}\n{st['description']}\n"
                f"Acceptance criteria:\n{_ac(st['acceptance_criteria'])}\n{quote}")
    changed = "\n".join(f"{k}:\n{_ac(v)}" for k, v in p["changes"].items())
    return (f"[{pid}] UPDATE {p['target_story']}: {p['summary']}\nCurrent story:\n{story_text(by_num[p['target_story']])}\n"
            f"Proposed changes:\n{changed}\n{quote}")


def merge_proposals(llm, proposals, stories, utterances=()):
    """Returns (proposals, merges, skipped). Only 'new' and 'update' proposals are considered.

    skipped lists the groups Claude suggested that the code refused, with the reason.
    """
    by_num = {s["Number"]: s for s in stories}
    cand = [(f"P{i}", p) for i, p in enumerate((p for p in proposals if p["action"] in ("new", "update")), 1)]
    if len(cand) < 2:
        return proposals, [], []

    same_target = defaultdict(list)
    for pid, p in cand:
        if p["action"] == "update":
            same_target[p["target_story"]].append(pid)
    notes = [f"{', '.join(ids)} all update {num}." for num, ids in same_target.items() if len(ids) > 1]
    user = "<proposals>\n" + "\n\n".join(_show(i, p, by_num) for i, p in cand) + "\n</proposals>"
    if notes:
        user += "\n\nCode check: " + " ".join(notes) + " At most one proposal may update each story."
    out = llm.call_tool(SYSTEM, user, TOOL)

    by_id = dict(cand)
    order = [i for i, _ in cand]
    by_cue = {u.id: u for u in utterances}
    taken, drop, merges, skipped = set(), set(), [], []
    for g in out.get("groups", []):
        ids = [i for i in dict.fromkeys(g.get("ids", [])) if i in by_id and i not in taken]
        if len(ids) < 2:
            continue
        ids.sort(key=order.index)
        group = [by_id[i] for i in ids]
        targets = list(dict.fromkeys(p["target_story"] for p in group if p["action"] == "update"))
        st = {k: v for k, v in (g.get("merged_story") or {}).items() if v}
        action = g.get("action")

        if action == "update":
            target = g.get("target_story") or (targets[0] if len(targets) == 1 else "")
            if target not in targets:
                skipped.append({"ids": ids, "why": f"merged update targets {target or 'no story'}, "
                                                    f"which none of the grouped updates targeted ({', '.join(targets) or 'none'})"})
                continue
            if len(targets) > 1:
                skipped.append({"ids": ids, "why": f"grouped updates target different stories ({', '.join(targets)})"})
                continue
            changes = unchanged_fields_removed({k: st[k] for k in STORY_FIELDS if k in st}, by_num[target])
            if not changes:
                skipped.append({"ids": ids, "why": "merged update changes nothing"})
                continue
            keep = next(p for p in group if p["action"] == "update")
            keep["changes"] = changes
            keep["flags"] = rewrite_flags(changes, by_num[target], _meeting_text(group, by_cue))
        elif action == "new":
            missing = [k for k in STORY_FIELDS if k not in st]
            first_new = next((p for p in group if p["action"] == "new"), None)
            if missing and (first_new is None or targets):  # don't silently drop an update's changes
                skipped.append({"ids": ids, "why": f"merged new story is missing {', '.join(missing)}"})
                continue
            keep = first_new or group[0]
            if not missing:
                st.setdefault("epic", keep.get("new_story", {}).get("epic", "") or by_num.get(keep.get("target_story"), {}).get("Epic", ""))
                keep["new_story"] = {k: st[k] for k in ("epic", *STORY_FIELDS)}
            keep["action"], keep["target_story"] = "new", ""
            keep.pop("changes", None)
            keep.pop("flags", None)
        else:
            skipped.append({"ids": ids, "why": f"unknown action {action!r}"})
            continue

        others = [p for p in group if p is not keep]
        for o in others:
            keep["context_cues"] = sorted({*keep["context_cues"], o["quote_cue"], *o["context_cues"]} - {keep["quote_cue"]})
            keep.setdefault("also_quotes", []).append({"quote": o["quote"], "speaker": o["speaker"], "time": o["time"]})
            keep["open_questions"] = list(dict.fromkeys(keep.get("open_questions", []) + o.get("open_questions", [])))
        keep["reason"] += f" Merged with {len(others)} other proposal(s) about the same change: {g.get('reason', '')}".rstrip(": ")
        merges.append({"kept": keep["summary"], "action": keep["action"], "story": keep.get("target_story") or "(new)",
                       "merged": [o["summary"] for o in others], "reason": g.get("reason", "")})
        taken.update(ids)
        drop.update(id(o) for o in others)
    return [p for p in proposals if id(p) not in drop], merges, skipped


def _meeting_text(group, by_cue):
    cues = {c for p in group for c in (p["quote_cue"], *p["context_cues"])}
    return " ".join(by_cue[c].text for c in sorted(cues) if c in by_cue)
