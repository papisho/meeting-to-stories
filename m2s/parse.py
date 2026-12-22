"""Step 1 (code): turn a Teams transcript into numbered lines with speaker and side.

Teams transcripts from Microsoft Graph come as WebVTT, where each cue looks like:

    33d9ae79-.../12-0
    00:00:03.120 --> 00:00:10.043
    <v Jordan Lee>Okay I think we're recording now.</v>

We give every cue a short id (C001, C002, ...) so the model can point at exact lines
and code can check them later. A plain "Name: text" file also works, for people who
paste notes instead of uploading a .vtt.
"""

import json
import re
from dataclasses import dataclass, asdict
from pathlib import Path

TIME_RE = re.compile(r"(\d{1,2}:\d{2}:\d{2}[.,]\d{3})\s*-->\s*(\d{1,2}:\d{2}:\d{2}[.,]\d{3})")
VOICE_RE = re.compile(r"<v\s+([^>]+)>(.*?)(?:</v>|$)", re.S)
PLAIN_RE = re.compile(r"^\s*([A-Z][\w .'-]{1,40}):\s+(.+)$")


@dataclass
class Utterance:
    id: str
    start: str
    speaker: str
    side: str  # "customer", "consultant" or "unknown"
    text: str

    def to_dict(self):
        return asdict(self)


def _side(speaker, attendees):
    return attendees.get(speaker, {}).get("side", "unknown")


def parse_vtt(text, attendees=None):
    attendees = attendees or {}
    utterances = []
    for block in re.split(r"\n\s*\n", text.replace("\r\n", "\n")):
        lines = [l for l in block.strip().split("\n") if l.strip()]
        time_idx = next((i for i, l in enumerate(lines) if TIME_RE.search(l)), None)
        if time_idx is None:
            continue  # header ("WEBVTT") or a NOTE block
        start = TIME_RE.search(lines[time_idx]).group(1).replace(",", ".")
        body = " ".join(lines[time_idx + 1:]).strip()
        m = VOICE_RE.search(body)
        speaker, said = (m.group(1).strip(), m.group(2).strip()) if m else ("Unknown", body)
        said = re.sub(r"<[^>]+>", "", said).strip()  # drop any leftover tags
        if not said:
            continue
        utterances.append(Utterance(f"C{len(utterances) + 1:03d}", start[:8], speaker, _side(speaker, attendees), said))
    return utterances


def parse_plain(text, attendees=None):
    attendees = attendees or {}
    utterances = []
    for line in text.splitlines():
        m = PLAIN_RE.match(line)
        if m:
            speaker = m.group(1).strip()
            utterances.append(Utterance(f"C{len(utterances) + 1:03d}", "", speaker, _side(speaker, attendees), m.group(2).strip()))
    return utterances


def load_transcript(path, attendees_path=None):
    attendees = json.loads(Path(attendees_path).read_text(encoding="utf-8")) if attendees_path else {}
    text = Path(path).read_text(encoding="utf-8")
    utts = parse_vtt(text, attendees) if text.lstrip().startswith("WEBVTT") else parse_plain(text, attendees)
    if not utts:
        raise ValueError(f"No transcript lines found in {path}")
    return utts


def format_for_prompt(utterances):
    """One line per cue, e.g. [C007 00:02:13] Maria Gonzalez (customer): ..."""
    return "\n".join(f"[{u.id} {u.start}] {u.speaker} ({u.side}): {u.text}" for u in utterances)
