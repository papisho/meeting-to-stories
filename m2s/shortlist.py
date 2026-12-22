"""Step 4b (Claude): shortlist related stories using a compact backlog index.

Keyword search alone misses stories that use different words. In our test data,
"department chair approval for faculty hires after the manager" ranks the "Manager approval
for new hire requests" story 13th, because 'approval' and 'manager' appear all over the backlog.

So we also give Claude a one-line-per-story index (number | epic | short description) and
ask it, in ONE call for all items, which stories each item probably touches. That's about
10 words per story, so even 500 stories stays cheap. For thousands of stories you'd swap
this for semantic search (embeddings), e.g. ServiceNow AI Search.

Code then checks every number it returns actually exists.
"""

SYSTEM = """You match meeting items to existing backlog stories. For each item, list up to 3
story numbers from the index that the item most likely changes or duplicates. Return an
empty list if nothing is related. Only use numbers that appear in the index."""

TOOL = {
    "name": "shortlist_stories",
    "description": "For each item, the related story numbers.",
    "input_schema": {
        "type": "object",
        "properties": {
            "matches": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "item_id": {"type": "string"},
                        "stories": {"type": "array", "items": {"type": "string"}},
                    },
                    "required": ["item_id", "stories"],
                },
            }
        },
        "required": ["matches"],
    },
}


def backlog_index(stories):
    return "\n".join(f"{s['Number']} | {s['Epic']} | {s['Short description']}" for s in stories)


def shortlist(llm, items, stories):
    if not items:
        return {}
    user = (
        "<items>\n" + "\n".join(f"{it['item_id']}: {it['summary']}" for it in items) + "\n</items>\n\n"
        f"<backlog_index>\n{backlog_index(stories)}\n</backlog_index>"
    )
    out = llm.call_tool(SYSTEM, user, TOOL)
    valid = {s["Number"] for s in stories}
    ids = {it["item_id"] for it in items}
    result = {}
    for m in out.get("matches", []):
        if m.get("item_id") in ids:
            result[m["item_id"]] = [n for n in m.get("stories", []) if n in valid][:3]
    return result
