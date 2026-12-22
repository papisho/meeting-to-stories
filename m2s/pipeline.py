"""Runs the whole thing: transcript + backlog in, Review workbook out."""

import json
import re
from pathlib import Path

from .evaluate import evaluate, to_markdown
from .extract import extract_items, gate, why_not
from .lint import lint_proposals
from .match import StoryIndex, tokenize
from .merge import merge_proposals
from .parse import load_transcript
from .propose import propose_for_item
from .review import write_review
from .shortlist import shortlist
from .stories import load_stories
from .verify import verify_items


def run_pipeline(llm, transcript, stories_path, out_dir, attendees=None, answer_key=None, log=print):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    utterances = load_transcript(transcript, attendees)
    stories = load_stories(stories_path)
    log(f"1. Parsed {len(utterances)} transcript lines; loaded {len(stories)} stories")

    items = extract_items(llm, utterances)
    log(f"2. Claude found {len(items)} candidate items")

    items, dropped = verify_items(items, utterances)
    log(f"3. Quote check: kept {len(items)}, dropped {len(dropped)}")

    to_propose, questions, not_stories = [], [], []
    for it in items:
        route = gate(it)
        if route == "propose":
            to_propose.append(it)
        elif route == "question":
            questions.append(it)
        else:
            not_stories.append({**it, "why": why_not(it)})
    log(f"   Routing: {len(to_propose)} to propose, {len(questions)} open questions, {len(not_stories)} not stories")

    index = StoryIndex(stories)
    epics = sorted({s["Epic"] for s in stories})
    shortlists = shortlist(llm, to_propose, stories)
    proposals = []
    for it in to_propose:
        p, err = propose_for_item(llm, it, utterances, index, epics, shortlists.get(it["item_id"], []))
        if err:
            dropped.append({**it, "drop_reason": err})
        else:
            proposals.append(p)
    proposals, merges, skipped_merges = merge_proposals(llm, proposals, stories, utterances)
    if merges:
        log(f"   Merged {sum(len(m['merged']) for m in merges)} duplicate proposal(s)")
    for sk in skipped_merges:
        log(f"   Merge of {', '.join(sk['ids'])} refused by code: {sk['why']}")
    changes = [p for p in proposals if p["action"] in ("new", "update")]
    no_change = [p for p in proposals if p["action"] == "no_change"]
    for i, p in enumerate(changes, 1):
        p["change_id"] = f"CHG-{i:02d}"
    lint_proposals(changes, stories)
    # questions the agent hit while drafting: they go to the Open questions sheet, not into the story
    followups = [{"summary": q, "speaker": "Agent", "side": f"while drafting {p['change_id']}",
                  "time": p["time"], "quote": p["quote"], "change_id": p["change_id"]}
                 for p in changes for q in p.get("open_questions", [])]
    followups = dedupe_questions(followups)
    log(f"4-6. Proposed {len(changes)} changes ({sum(p['action'] == 'new' for p in changes)} new, "
        f"{sum(p['action'] == 'update' for p in changes)} updates), {len(no_change)} no change, "
        f"{len(followups)} follow-up questions")

    run = {
        "transcript": str(transcript), "stories": str(stories_path), "model": llm.model,
        "items": items, "changes": changes, "no_change": no_change, "questions": questions,
        "followups": followups, "merges": merges, "skipped_merges": skipped_merges, "not_stories": not_stories, "dropped": dropped,
    }
    (out_dir / "run.json").write_text(json.dumps(run, indent=2), encoding="utf-8")
    review_path = out_dir / "review.xlsx"
    write_review(stories_path, review_path, run)
    log(f"7. Review workbook: {review_path}")

    result = None
    if answer_key:
        key = json.loads(Path(answer_key).read_text(encoding="utf-8"))
        result = evaluate(run, key)
        (out_dir / "eval.md").write_text(to_markdown(result), encoding="utf-8")
        s = result["summary"]
        log(f"   Score: caught {s['caught']}/{s['expected']}, traps avoided {s['traps_avoided']}/{s['traps']}, "
            f"extras {s['extras']}, dropped by quote check {s['dropped_by_quote_check']}  ({out_dir / 'eval.md'})")
    return run, result


def dedupe_questions(questions, threshold=0.6):
    """Drop follow-up questions that ask the same thing as an earlier one.

    Merging two proposals can carry over two wordings of one question, e.g. "How should a
    rehire's old account be identified (for example, by Employee ID or previous username)?"
    and the same question with "(for example, by a previous username or an ID number)".
    The examples in brackets are left out of the comparison, and questions whose remaining
    words overlap by 60% or more count as the same.
    """
    kept, keys = [], []
    for q in questions:
        key = set(tokenize(re.sub(r"\([^)]*\)", " ", q["summary"])))
        if any(key == k or len(key & k) / max(len(key | k), 1) >= threshold for k in keys):
            continue
        kept.append(q)
        keys.append(key)
    return kept
