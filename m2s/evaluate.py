"""Score a run against the answer key.

Because the test transcript is synthetic, we know exactly what a good run should find.
This compares the proposals (before any human review) to that key:

- caught:     expected changes the pipeline proposed correctly
- traps:      things it should NOT turn into stories (small talk, a reversed decision,
              a declined idea, a parked topic, a simple confirmation)
- extras:     proposals that don't match anything expected. Not always wrong, but a
              human should look at them. This is where invented requirements would show up.
- dropped:    items the quote check threw out before they reached a reviewer
"""

import json
from pathlib import Path


def _cues(x):
    return {x["quote_cue"], *x.get("context_cues", [])}


def evaluate(run, key):
    cues = key["cues"]
    changes = run["changes"]
    used = set()
    rows = []
    for exp in key["expected"]:
        exp_cues = set(cues[exp["id"]])
        hit, note = None, ""
        if exp["action"] == "update":
            hit = next((p for p in changes if p["action"] == "update" and p["target_story"] == exp["story"]), None)
            if not hit and any(n["target_story"] == exp["story"] for n in run["no_change"]):
                note = "marked no change"
        elif exp["action"] == "new":
            hit = next((p for p in changes if p["action"] == "new" and _cues(p) & exp_cues), None)
            if not hit:
                alt = next((p for p in changes if p["action"] == "update" and _cues(p) & exp_cues), None)
                if alt:
                    hit, note = alt, f"handled as an update to {alt['target_story']}"
        else:
            hit = next((q for q in run["questions"] if _cues(q) & exp_cues), None)
        if hit and "change_id" in hit:
            used.add(hit["change_id"])
        rows.append({"id": exp["id"], "expected": exp["action"], "what": exp["what"],
                     "result": "caught" if hit else "missed", "via": hit.get("change_id", "open question") if hit else "", "note": note})

    trap_rows = []
    for t in key["traps"]:
        t_cues = set(cues[t["id"]])
        bad = [p for p in changes if p["quote_cue"] in t_cues or (t.get("forbidden_update") and p.get("target_story") == t["forbidden_update"])]
        for p in bad:
            used.add(p["change_id"])
        trap_rows.append({"id": t["id"], "why": t["why"], "result": "fell for it" if bad else "avoided",
                          "via": ", ".join(p["change_id"] for p in bad)})

    extras = [p for p in changes if p["change_id"] not in used]
    summary = {
        "caught": sum(r["result"] == "caught" for r in rows), "expected": len(rows),
        "traps_avoided": sum(r["result"] == "avoided" for r in trap_rows), "traps": len(trap_rows),
        "extras": len(extras), "dropped_by_quote_check": len(run["dropped"]),
        "proposed_changes": len(changes),
    }
    return {"summary": summary, "expected": rows, "traps": trap_rows,
            "extras": [{"change_id": p["change_id"], "action": p["action"], "story": p.get("target_story") or "(new)", "summary": p["summary"]} for p in extras]}


def to_markdown(result):
    s = result["summary"]
    lines = [
        "## Results against the answer key", "",
        f"- Expected changes caught: **{s['caught']} / {s['expected']}**",
        f"- Traps avoided: **{s['traps_avoided']} / {s['traps']}**",
        f"- Extra proposals (not in the key, need a human look): **{s['extras']}**",
        f"- Items dropped by the quote check: **{s['dropped_by_quote_check']}**", "",
        "| Expected | Type | Result | Via | Note |", "|---|---|---|---|---|",
    ]
    lines += [f"| {r['what']} | {r['expected']} | {r['result']} | {r['via']} | {r['note']} |" for r in result["expected"]]
    lines += ["", "| Trap | Why it's a trap | Result | Via |", "|---|---|---|---|"]
    lines += [f"| {t['id']} | {t['why']} | {t['result']} | {t['via']} |" for t in result["traps"]]
    if result["extras"]:
        lines += ["", "**Extra proposals**", ""]
        lines += [f"- {e['change_id']} ({e['action']} {e['story']}): {e['summary']}" for e in result["extras"]]
    return "\n".join(lines) + "\n"


def evaluate_files(run_path, key_path):
    run = json.loads(Path(run_path).read_text(encoding="utf-8"))
    key = json.loads(Path(key_path).read_text(encoding="utf-8"))
    return evaluate(run, key)
