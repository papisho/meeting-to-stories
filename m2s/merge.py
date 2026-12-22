"""Step 5b (Claude + code): merge new-story proposals that describe the same change.

The first live run showed a real weakness: when a customer comes back to a topic later in
the meeting ("oh, and for rehires..."), extraction finds two items and the agent proposes
two new stories for one change. A reviewer would reject one of them, but it's noise.

Deciding "are these the same change?" is a judgment call, so Claude does it in ONE call
over all new proposals. Everything else is code: checking the ids it returns, keeping the
first proposal, carrying over the other quotes and open questions, and logging the merge
so the reviewer can see it happened.
"""

SYSTEM = """You review proposed NEW backlog stories from one meeting and find the ones that
describe the same piece of work (for example, two stories that both add a rehire field and
branch, or a dashboard story plus a separate story about who can see that dashboard).

Group only true duplicates or parts of one story that a team would build and test together.
Don't group stories just because they share an epic or a topic word. For each group, write
ONE merged story that keeps every detail from the group, using the meeting's exact wording
for numbers and units. Leave out stories that have no duplicate."""

TOOL = {
    "name": "group_duplicate_stories",
    "description": "Groups of proposals that should be one story, each with a merged story.",
    "input_schema": {
        "type": "object",
        "properties": {
            "groups": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "ids": {"type": "array", "items": {"type": "string"}},
                        "merged_story": {
                            "type": "object",
                            "properties": {
                                "epic": {"type": "string"},
                                "short_description": {"type": "string"},
                                "description": {"type": "string"},
                                "acceptance_criteria": {"type": "array", "items": {"type": "string"}},
                            },
                        },
                        "reason": {"type": "string"},
                    },
                    "required": ["ids", "merged_story", "reason"],
                },
            }
        },
        "required": ["groups"],
    },
}


def _show(pid, p):
    st = p["new_story"]
    ac = "\n".join(f"  - {a}" for a in st["acceptance_criteria"]) if isinstance(st["acceptance_criteria"], list) else st["acceptance_criteria"]
    return (f"[{pid}] {st['short_description']}\nEpic: {st.get('epic', '')}\n{st['description']}\n"
            f"Acceptance criteria:\n{ac}\nMeeting quote: \"{p['quote']}\" ({p['speaker']})")


def merge_new(llm, proposals):
    """Returns (proposals, merges). Only 'new' proposals are considered."""
    new = [(f"P{i}", p) for i, p in enumerate((p for p in proposals if p["action"] == "new"), 1)]
    if len(new) < 2:
        return proposals, []
    out = llm.call_tool(SYSTEM, "<proposals>\n" + "\n\n".join(_show(i, p) for i, p in new) + "\n</proposals>", TOOL)

    by_id = dict(new)
    order = [i for i, _ in new]
    taken, drop, merges = set(), set(), []
    for g in out.get("groups", []):
        ids = [i for i in dict.fromkeys(g.get("ids", [])) if i in by_id and i not in taken]
        if len(ids) < 2:
            continue
        ids.sort(key=order.index)
        keep, others = by_id[ids[0]], [by_id[i] for i in ids[1:]]
        st = g.get("merged_story") or {}
        if all(st.get(f) for f in ("short_description", "description", "acceptance_criteria")):
            st.setdefault("epic", keep["new_story"].get("epic", ""))
            keep["new_story"] = st
        for o in others:
            keep["context_cues"] = sorted({*keep["context_cues"], o["quote_cue"], *o["context_cues"]})
            keep.setdefault("also_quotes", []).append({"quote": o["quote"], "speaker": o["speaker"], "time": o["time"]})
            keep["open_questions"] = list(dict.fromkeys(keep.get("open_questions", []) + o.get("open_questions", [])))
        keep["reason"] += f" Merged with {len(others)} other proposal(s) about the same change: {g.get('reason', '')}".rstrip(": ")
        merges.append({"kept": keep["summary"], "merged": [o["summary"] for o in others], "reason": g.get("reason", "")})
        taken.update(ids)
        drop.update(id(o) for o in others)
    return [p for p in proposals if id(p) not in drop], merges
