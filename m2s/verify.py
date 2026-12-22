"""Step 3 (code): "no quote, no change."

Every item has to quote the transcript. This check is plain string matching, not AI:
if the quote isn't really in the cue it points to, the item is dropped and logged.
This is the main guard against the model inventing requirements.

We also overwrite the speaker and side from the transcript itself, so the model can't
misattribute who said something.
"""

import re

MIN_QUOTE_WORDS = 3


def normalize(s):
    s = s.lower().replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')
    s = re.sub(r"[^a-z0-9' ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def check_quote(quote, cue_text):
    q = normalize(quote)
    if len(q.split()) < MIN_QUOTE_WORDS:
        return False, f"quote shorter than {MIN_QUOTE_WORDS} words"
    if q not in normalize(cue_text):
        return False, "quote not found in the cited line"
    return True, ""


def verify_items(items, utterances):
    by_id = {u.id: u for u in utterances}
    kept, dropped = [], []
    for it in items:
        cue = by_id.get(it.get("quote_cue", ""))
        if cue is None:
            dropped.append({**it, "drop_reason": f"cites a line that doesn't exist ({it.get('quote_cue')})"})
            continue
        ok, reason = check_quote(it.get("quote", ""), cue.text)
        if not ok:
            dropped.append({**it, "drop_reason": reason, "cue_text": cue.text})
            continue
        it["speaker"], it["side"], it["time"] = cue.speaker, cue.side, cue.start
        it["context_cues"] = [c for c in it.get("context_cues", []) if c in by_id and c != cue.id]
        kept.append(it)
    return kept, dropped
