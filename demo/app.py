"""Consultant review desk for meeting-to-stories runs.

The hosted app opens a recorded workshop or replays a recorded analysis with no
API key. A person approves, edits, or rejects each proposed change, then applies
approved rows to a per-session copy of the backlog.
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
from pathlib import Path

import streamlit as st
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from m2s.apply import ConflictError, apply_review  # noqa: E402
from m2s.parse import load_transcript  # noqa: E402

DISPLAY_COLS = ["Short description", "Description", "Acceptance criteria", "State"]
DECISIONS = ["Not reviewed", "Approve", "Edit", "Reject"]

WORKSHOPS = {
    "sample": {
        "id": "sample",
        "title": "Kestrel Valley University",
        "subtitle": "New hire IT onboarding workshop",
        "detail": "141 starter stories. Recorded meeting 1 run.",
        "run_dir": ROOT / "runs" / "sample",
        "transcript": ROOT / "data" / "transcript.vtt",
        "attendees": ROOT / "data" / "attendees.json",
        "stories": ROOT / "data" / "stories.xlsx",
        "answer_key": ROOT / "data" / "answer_key.json",
    },
    "meeting2": {
        "id": "meeting2",
        "title": "Harborline Transit",
        "subtitle": "Facilities and fleet work orders",
        "detail": "103 starter stories. Recorded meeting 2 run.",
        "run_dir": ROOT / "runs" / "meeting2",
        "transcript": ROOT / "data2" / "transcript.vtt",
        "attendees": ROOT / "data2" / "attendees.json",
        "stories": ROOT / "data2" / "stories.xlsx",
        "answer_key": ROOT / "data2" / "answer_key.json",
    },
}

CSS = """
<style>
    .block-container { padding-top: 1.4rem; max-width: 1120px; }
    h1, h2, h3 { color: #0B1F3A; letter-spacing: -0.02em; }
    .m2s-kicker {
        color: #E0A106; font-size: 0.78rem; font-weight: 700;
        letter-spacing: 0.14em; text-transform: uppercase; margin-bottom: 0.35rem;
    }
    .m2s-hero {
        background: #0B1F3A; color: #F6F4F0; padding: 1.6rem 1.8rem 1.5rem;
        border-radius: 14px; margin-bottom: 1.2rem;
    }
    .m2s-hero h1 { color: #FFFFFF; margin: 0 0 0.45rem 0; font-size: 2rem; }
    .m2s-hero p { color: #D7DEE8; margin: 0; max-width: 46rem; line-height: 1.5; }
    .m2s-step {
        background: #FFFFFF; border: 1px solid #E4E0D8; border-radius: 12px;
        padding: 0.9rem 1rem; min-height: 7.2rem;
    }
    .m2s-step .num { color: #E0A106; font-weight: 700; font-size: 0.85rem; }
    .m2s-step .label { color: #0B1F3A; font-weight: 650; margin-top: 0.25rem; }
    .m2s-step .hint { color: #5C6B7A; font-size: 0.88rem; margin-top: 0.2rem; }
    .m2s-card {
        background: #FFFFFF; border: 1px solid #E4E0D8; border-radius: 12px;
        padding: 1rem 1.1rem 0.4rem; margin-bottom: 0.4rem;
    }
    .m2s-quote {
        border-left: 3px solid #E0A106; padding: 0.15rem 0 0.15rem 0.8rem;
        color: #0B1F3A; margin: 0.4rem 0 0.7rem 0;
    }
    section[data-testid="stSidebar"],
    div[data-testid="stSidebar"],
    [data-testid="stSidebar"] > div {
        background: #0B1F3A !important;
    }
    [data-testid="stSidebar"] * { color: #F6F4F0 !important; }
    [data-testid="stSidebar"] .stButton button {
        background: #E0A106 !important; color: #0B1F3A !important; border: 0;
    }
</style>
"""


def _init_state():
    defaults = {
        "page": "landing",
        "workshop_id": None,
        "workdir": None,
        "run": None,
        "blocks": [],
        "decisions": {},
        "proposed": {},
        "notes": {},
        "utterances": [],
        "pipeline_logs": [],
        "api_calls": None,
        "pipeline_mode": "",
        "workshop_meta": None,
        "source_run_dir": None,
        "apply_msg": "",
        "apply_err": "",
        "before_after": None,
        "review_summary": None,
        "apply_confirm": False,
        "review_nonce": 0,
        "upload_msg": "",
        "upload_err": "",
        "upload_out": None,
        "upload_before_after": None,
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)


def _load_dotenv(path=ROOT / ".env"):
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            if "=" in line and not line.lstrip().startswith("#"):
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def _live_enabled():
    _load_dotenv()
    return bool(os.environ.get("ANTHROPIC_API_KEY"))


def _current_meta():
    meta = st.session_state.get("workshop_meta")
    if meta:
        return meta
    return WORKSHOPS.get(st.session_state.get("workshop_id") or "", {})


def _cleanup_temp(path):
    if not path:
        return
    resolved = Path(path).resolve()
    temp_root = Path(tempfile.gettempdir()).resolve()
    if temp_root in resolved.parents or resolved == temp_root:
        shutil.rmtree(resolved, ignore_errors=True)


def _reset_to_landing():
    _cleanup_temp(st.session_state.get("workdir"))
    source = st.session_state.get("source_run_dir")
    if source and Path(source).resolve() != Path(st.session_state.get("workdir") or "").resolve():
        _cleanup_temp(source)
    for key in list(st.session_state.keys()):
        del st.session_state[key]
    _init_state()


def _speaker_line(speaker, side, time):
    who = speaker or "Unknown speaker"
    if side:
        who = f"{who} ({side})"
    if time:
        return f"{who} at {time}"
    return who


def _parse_blocks(review_path: Path, run: dict):
    by_id = {c["change_id"]: c for c in run.get("changes", [])}
    blocks = []
    wb = load_workbook(review_path, read_only=True)
    ws = wb["Review"]
    cur = None
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            if cur:
                blocks.append(cur)
            cid = row[0]
            meta = by_id.get(cid, {})
            cur = {
                "change_id": cid,
                "action": row[1],
                "story": row[3],
                "epic": row[2],
                "quote": meta.get("quote", row[7] or ""),
                "quote_cue": meta.get("quote_cue", ""),
                "speaker": meta.get("speaker", ""),
                "side": meta.get("side", ""),
                "time": meta.get("time", row[9] or ""),
                "reason": meta.get("reason", row[10] or ""),
                "warnings": meta.get("warnings", []),
                "note": row[13] or "",
                "fields": [],
            }
        if cur and row[4]:
            cur["fields"].append(
                {"label": row[4], "current": row[5] or "", "proposed": row[6] or ""}
            )
    if cur:
        blocks.append(cur)
    wb.close()
    return blocks


def _resolve_path(raw):
    path = Path(raw)
    return path if path.is_absolute() else ROOT / path


def _load_workshop_transcript(run):
    transcript = _resolve_path(run.get("transcript") or "")
    attendees = transcript.parent / "attendees.json"
    attendees_path = attendees if attendees.exists() else None
    return [u.to_dict() for u in load_transcript(transcript, attendees_path)]


def _open_run(
    workshop_id: str,
    run_dir: Path,
    pipeline_logs=None,
    api_calls=None,
    pipeline_mode="",
    workshop_meta=None,
):
    work = Path(tempfile.mkdtemp(prefix="m2s-demo-"))
    run = json.loads((Path(run_dir) / "run.json").read_text(encoding="utf-8"))
    stories_src = _resolve_path(run["stories"])
    shutil.copy(stories_src, work / "stories.xlsx")
    shutil.copy(Path(run_dir) / "review.xlsx", work / "review.xlsx")
    transcript_src = _resolve_path(run["transcript"])
    if transcript_src.exists():
        shutil.copy(transcript_src, work / transcript_src.name)
        run = {**run, "transcript": str(work / transcript_src.name)}
        attendees_src = transcript_src.parent / "attendees.json"
        if attendees_src.exists():
            shutil.copy(attendees_src, work / "attendees.json")
    blocks = _parse_blocks(work / "review.xlsx", run)
    utterances = _load_workshop_transcript(run)
    for key in list(st.session_state.keys()):
        if (
            str(key).startswith("dec-")
            or str(key).startswith("prop-")
            or str(key).startswith("note-")
            or str(key).startswith("apply-confirm")
            or str(key) == "followup-draft"
            or str(key) == "change-kind-filter"
            or str(key) == "not-reviewed-only"
        ):
            del st.session_state[key]
    for block in blocks:
        st.session_state[f"dec-{block['change_id']}"] = "Not reviewed"
        st.session_state[f"note-{block['change_id']}"] = block.get("note") or ""
    st.session_state.update(
        page="review",
        workshop_id=workshop_id,
        workdir=work,
        run=run,
        blocks=blocks,
        decisions={b["change_id"]: "Not reviewed" for b in blocks},
        proposed={
            b["change_id"]: {f["label"]: f["proposed"] for f in b["fields"]}
            for b in blocks
        },
        notes={b["change_id"]: b.get("note") or "" for b in blocks},
        utterances=utterances,
        pipeline_logs=list(pipeline_logs or []),
        api_calls=api_calls,
        pipeline_mode=pipeline_mode,
        workshop_meta=workshop_meta or WORKSHOPS.get(workshop_id),
        source_run_dir=str(Path(run_dir)),
        apply_msg="",
        apply_err="",
        before_after=None,
        review_summary=None,
        apply_confirm=False,
        review_nonce=int(st.session_state.get("review_nonce") or 0) + 1,
    )


def _open_workshop(workshop_id: str):
    _open_run(workshop_id, WORKSHOPS[workshop_id]["run_dir"], workshop_meta=WORKSHOPS[workshop_id])


def _replay_workshop(workshop_id: str):
    from m2s.llm import DEFAULT_MODEL, LLM
    from m2s.pipeline import run_pipeline

    meta = WORKSHOPS[workshop_id]
    work = Path(tempfile.mkdtemp(prefix="m2s-replay-"))
    logs = []
    llm = LLM(meta["run_dir"] / "llm_cache", model=DEFAULT_MODEL, replay=True)
    run_pipeline(
        llm,
        meta["transcript"],
        meta["stories"],
        work,
        attendees=meta["attendees"],
        answer_key=meta["answer_key"],
        log=logs.append,
    )
    logs.append(f"Claude API calls made: {llm.calls} (replay)")
    _open_run(
        workshop_id,
        work,
        pipeline_logs=logs,
        api_calls=llm.calls,
        pipeline_mode="replay",
        workshop_meta=meta,
    )


def _copy_into(src, dest):
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy(src, dest)
    return dest


def _analyze_live(transcript, stories, attendees, answer_key, meta):
    from m2s.llm import DEFAULT_MODEL, LLM
    from m2s.pipeline import run_pipeline

    source = Path(tempfile.mkdtemp(prefix="m2s-live-"))
    transcript_path = _copy_into(transcript, source / Path(transcript).name)
    stories_path = _copy_into(stories, source / "stories.xlsx")
    attendees_path = None
    if attendees:
        attendees_path = _copy_into(attendees, source / "attendees.json")
    logs = []
    llm = LLM(source / "llm_cache", model=DEFAULT_MODEL, replay=False)
    run_pipeline(
        llm,
        transcript_path,
        stories_path,
        source,
        attendees=attendees_path,
        answer_key=answer_key,
        log=logs.append,
    )
    logs.append(f"Claude API calls made: {llm.calls}")
    _open_run(
        meta["id"],
        source,
        pipeline_logs=logs,
        api_calls=llm.calls,
        pipeline_mode="live",
        workshop_meta=meta,
    )


def _write_review(workdir: Path):
    wb = load_workbook(workdir / "review.xlsx")
    ws = wb["Review"]
    firsts = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value]
    for row_start, block in zip(firsts, st.session_state["blocks"]):
        cid = block["change_id"]
        dec = st.session_state["decisions"].get(cid)
        if dec and dec != "Not reviewed":
            ws.cell(row=row_start, column=13, value=dec)
        note = st.session_state.get("notes", {}).get(cid, "")
        ws.cell(row=row_start, column=14, value=note or None)
        props = st.session_state["proposed"].get(cid, {})
        r = row_start
        while r <= ws.max_row:
            label = ws.cell(row=r, column=5).value
            if not label:
                r += 1
                continue
            if label in props:
                ws.cell(row=r, column=7, value=props[label])
            r += 1
            if r <= ws.max_row and ws.cell(row=r, column=1).value:
                break
    wb.save(workdir / "review.xlsx")


def _story_snapshot(path: Path):
    wb = load_workbook(path, read_only=True)
    ws = wb["Stories"]
    header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    rows = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[0]:
            rows[row[0]] = {h: ("" if v is None else v) for h, v in zip(header, row)}
    wb.close()
    return rows


def _field_diffs(before_row, after_row):
    diffs = []
    for col in DISPLAY_COLS:
        old = "" if before_row is None else (before_row.get(col, "") or "")
        new = after_row.get(col, "") or ""
        if str(old) != str(new):
            diffs.append((col, old, new))
    return diffs


def _changed_stories(before, after):
    updated = []
    created = []
    for num, row in after.items():
        if num not in before:
            created.append(num)
        elif _field_diffs(before[num], row):
            updated.append(num)
    return updated, created


def _apply_workbook(review_path: Path, out_path: Path, source_label: str):
    before = _story_snapshot(review_path)
    counts = apply_review(review_path, out_path, source_label=source_label)
    after = _story_snapshot(out_path)
    updated, created = _changed_stories(before, after)
    return counts, before, after, updated, created


def _render_header(title, body):
    st.markdown(
        f'<div class="m2s-hero"><div class="m2s-kicker">Internship prototype</div>'
        f"<h1>{title}</h1><p>{body}</p></div>",
        unsafe_allow_html=True,
    )


def _render_steps():
    steps = [
        ("01", "Load workshop", "Open a recorded meeting and its starter backlog."),
        ("02", "Review evidence", "Each proposal keeps the quote, speaker, and time."),
        ("03", "Decide", "Approve, edit, or reject. Nothing writes yet."),
        ("04", "Apply to a copy", "Only approved rows update a session copy of the backlog."),
    ]
    cols = st.columns(4)
    for col, (num, label, hint) in zip(cols, steps):
        col.markdown(
            f'<div class="m2s-step"><div class="num">{num}</div>'
            f'<div class="label">{label}</div><div class="hint">{hint}</div></div>',
            unsafe_allow_html=True,
        )


def _render_landing():
    _render_header(
        "Meeting to Stories",
        "Turn a customer workshop into proposed ServiceNow stories. "
        "A person reviews every change before the backlog is updated. "
        "This desk uses recorded runs, so it needs no API key.",
    )
    _render_steps()
    st.write("")
    st.subheader("Open a recorded workshop")
    st.caption("Both meetings are synthetic. Pick one to start the review.")
    cols = st.columns(2)
    for col, meta in zip(cols, WORKSHOPS.values()):
        with col:
            st.markdown(
                f'<div class="m2s-card"><div class="m2s-kicker">{meta["subtitle"]}</div>'
                f'<h3>{meta["title"]}</h3><p>{meta["detail"]}</p></div>',
                unsafe_allow_html=True,
            )
            if st.button(f"Open {meta['title']}", key=f"open-{meta['id']}", type="primary"):
                _open_workshop(meta["id"])
                st.rerun()

    st.write("")
    st.subheader("Replay analysis")
    st.caption(
        "Re-run the recorded Claude steps for a meeting. This uses the saved responses, "
        "so it makes 0 API calls, then opens the review desk."
    )
    replay_cols = st.columns(2)
    for col, meta in zip(replay_cols, WORKSHOPS.values()):
        with col:
            if st.button(f"Replay {meta['title']}", key=f"replay-{meta['id']}"):
                try:
                    with st.spinner(f"Replaying {meta['title']}..."):
                        _replay_workshop(meta["id"])
                    st.rerun()
                except (Exception, SystemExit) as e:
                    st.error(f"Could not replay this workshop: {e}")

    if _live_enabled():
        st.write("")
        st.subheader("Analyze a workshop")
        st.caption(
            "Local only. Uses ANTHROPIC_API_KEY from .env to run Claude on a bundled "
            "meeting or on files you upload, then opens the review desk."
        )
        if st.button("Analyze a workshop", type="primary"):
            st.session_state["page"] = "analyze"
            st.rerun()

    st.write("")
    st.subheader("Already reviewed in Excel?")
    st.caption(
        "Upload a review workbook with Decision values filled in. "
        "Apply writes only approved rows to a copy of that file."
    )
    if st.button("Upload a review workbook"):
        st.session_state["page"] = "upload"
        st.rerun()

    st.divider()
    st.caption(
        "Replay uses the recorded Claude responses and needs no API key. "
        "Excel stands in for ServiceNow."
    )


def _reviewed_count():
    decisions = st.session_state.get("decisions", {})
    return sum(1 for v in decisions.values() if v and v != "Not reviewed")


def _unfinished_count():
    return sum(
        1
        for block in st.session_state.get("blocks") or []
        if st.session_state.get("decisions", {}).get(block["change_id"], "Not reviewed")
        in (None, "", "Not reviewed")
    )


def _unfinished_message(count):
    if count == 1:
        return "1 change is still Not reviewed."
    return f"{count} changes are still Not reviewed."


def _decision_counts():
    counts = {"Approve": 0, "Edit": 0, "Reject": 0, "Not reviewed": 0}
    for block in st.session_state.get("blocks") or []:
        dec = st.session_state.get("decisions", {}).get(block["change_id"], "Not reviewed")
        if dec not in counts:
            dec = "Not reviewed"
        counts[dec] += 1
    return counts


def _followup_count(run):
    return len(run.get("questions") or []) + len(run.get("followups") or [])


def _render_sidebar():
    meta = _current_meta()
    with st.sidebar:
        st.markdown("**Meeting to Stories**")
        if meta:
            st.write(meta["title"])
            st.caption(meta["subtitle"])
            total = len(st.session_state.get("blocks") or [])
            st.write(f"Reviewed {_reviewed_count()} of {total}")
        if st.button("Back to workshops"):
            _reset_to_landing()
            st.rerun()
        if st.session_state.get("page") == "review" and st.button("Reset this review"):
            workshop_id = st.session_state["workshop_id"]
            work = st.session_state.get("workdir")
            source = st.session_state.get("source_run_dir")
            logs = list(st.session_state.get("pipeline_logs") or [])
            calls = st.session_state.get("api_calls")
            mode = st.session_state.get("pipeline_mode") or ""
            meta = _current_meta()
            if work:
                shutil.rmtree(work, ignore_errors=True)
            if mode in ("replay", "live") and source and Path(source).exists():
                _open_run(
                    workshop_id,
                    Path(source),
                    pipeline_logs=logs,
                    api_calls=calls,
                    pipeline_mode=mode,
                    workshop_meta=meta,
                )
            else:
                _open_workshop(workshop_id)
            st.rerun()


def _quote_neighbors(cue_id):
    rows = st.session_state.get("utterances") or []
    idx = next((i for i, row in enumerate(rows) if row.get("id") == cue_id), None)
    if idx is None:
        return []
    return rows[max(0, idx - 1) : idx + 2]


def _render_change(block, index):
    cid = block["change_id"]
    action = str(block["action"] or "").upper()
    title = f"{cid}  ·  {action}  ·  {block['story']}"
    with st.expander(title, expanded=(index == 0)):
        st.markdown(
            f"**Said by:** {_speaker_line(block['speaker'], block['side'], block['time'])}"
        )
        st.markdown(f'<div class="m2s-quote">"{block["quote"]}"</div>', unsafe_allow_html=True)
        neighbors = _quote_neighbors(block.get("quote_cue") or "")
        if neighbors:
            cue = block.get("quote_cue") or ""
            st.caption(f"Transcript context around {cue}")
            for row in neighbors:
                mark = "Cited line" if row.get("id") == cue else "Nearby line"
                st.markdown(
                    f"**{row.get('id')}** · {mark} · "
                    f"{_speaker_line(row.get('speaker', ''), row.get('side', ''), row.get('start', ''))}"
                )
                st.write(row.get("text") or "")
        st.write(block["reason"])
        if block["warnings"]:
            st.warning("\n".join(f"- {w}" for w in block["warnings"]))
        dec_key = f"dec-{cid}"
        if dec_key not in st.session_state:
            st.session_state[dec_key] = st.session_state["decisions"].get(cid, "Not reviewed")
        choice = st.radio(
            "Decision",
            options=DECISIONS,
            horizontal=True,
            key=dec_key,
        )
        st.session_state["decisions"][cid] = choice
        for field in block["fields"]:
            left, right = st.columns(2)
            with left:
                st.caption(f"Current {field['label']}")
                st.text(field["current"] or "(empty)")
            with right:
                key = f"prop-{cid}-{field['label']}"
                if key not in st.session_state:
                    st.session_state[key] = st.session_state["proposed"][cid][field["label"]]
                val = st.text_area(
                    f"Proposed {field['label']}",
                    height=140 if field["label"] == "Acceptance criteria" else 90,
                    key=key,
                )
                st.session_state["proposed"][cid][field["label"]] = val
        note_key = f"note-{cid}"
        if note_key not in st.session_state:
            st.session_state[note_key] = st.session_state.get("notes", {}).get(cid, "")
        note = st.text_area(
            "Reviewer notes",
            height=70,
            key=note_key,
        )
        st.session_state.setdefault("notes", {})[cid] = note


def _followup_draft(run, workshop_title):
    rows = list(run.get("questions") or []) + list(run.get("followups") or [])
    lines = [
        f"Subject: Follow-up from the {workshop_title} workshop",
        "",
        "Hi,",
        "",
        "Thanks for the workshop. These items still need an answer before the stories can be finished:",
        "",
    ]
    for i, q in enumerate(rows, 1):
        lines.append(f"{i}. {q.get('summary', '')}")
        who = _speaker_line(q.get("speaker", ""), q.get("side", ""), q.get("time", ""))
        if who:
            lines.append(f"   {who}")
        if q.get("quote"):
            lines.append(f'   "{q["quote"]}"')
        lines.append("")
    lines.extend(
        [
            "Please reply with the answers when you can. The backlog stays unchanged until then.",
            "",
            "Thanks",
        ]
    )
    return "\n".join(lines)


def _render_questions(run):
    rows = list(run.get("questions") or []) + list(run.get("followups") or [])
    if not rows:
        st.info("No open questions from this meeting.")
        return
    st.caption("These are ready to send as a follow-up. The backlog does not change until they are answered.")
    for i, q in enumerate(rows, 1):
        st.markdown(f"**{i}. {q.get('summary', '')}**")
        st.caption(_speaker_line(q.get("speaker", ""), q.get("side", ""), q.get("time", "")))
        if q.get("quote"):
            st.markdown(f'<div class="m2s-quote">"{q["quote"]}"</div>', unsafe_allow_html=True)
    meta = _current_meta()
    draft = _followup_draft(run, meta.get("title") or "workshop")
    st.subheader("Follow-up draft")
    st.caption("Copy this into email. Every open question and quote from this meeting is included.")
    st.text_area("Follow-up draft", value=draft, height=320, key="followup-draft")


def _render_not_stories(run):
    rows = run.get("not_stories") or []
    if not rows:
        st.info("Nothing was left out of the story list.")
        return
    st.caption("Ideas, parked topics, and reversed decisions stay out of the backlog on purpose.")
    for item in rows:
        st.markdown(f"**{item.get('summary', '')}**")
        st.write(item.get("why", ""))
        st.caption(_speaker_line(item.get("speaker", ""), item.get("side", ""), item.get("time", "")))
        if item.get("quote"):
            st.markdown(f'<div class="m2s-quote">"{item["quote"]}"</div>', unsafe_allow_html=True)


def _render_no_change(run):
    rows = run.get("no_change") or []
    if not rows:
        st.info("No confirmed items were already covered.")
        return
    st.caption("The customer confirmed these, and the current backlog already covers them.")
    for item in rows:
        target = item.get("target_story") or ""
        st.markdown(f"**{item.get('summary', '')}**")
        if target:
            st.caption(f"Already covered by {target}")
        st.write(item.get("reason", ""))
        if item.get("quote"):
            st.markdown(f'<div class="m2s-quote">"{item["quote"]}"</div>', unsafe_allow_html=True)


def _render_dropped(run):
    rows = run.get("dropped") or []
    if not rows:
        st.success("The quote check dropped nothing in this recorded run.")
        return
    for item in rows:
        st.markdown(f"**{item.get('summary', '')}**")
        st.write(item.get("drop_reason", ""))
        if item.get("quote"):
            st.markdown(
                f'<div class="m2s-quote">{item.get("quote_cue", "")}: "{item["quote"]}"</div>',
                unsafe_allow_html=True,
            )


def _render_review_summary(summary):
    st.subheader("Review summary")
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Approved", summary["Approve"])
    c2.metric("Edited", summary["Edit"])
    c3.metric("Rejected", summary["Reject"])
    c4.metric("Not reviewed", summary["Not reviewed"])
    c5.metric("Follow-ups", summary["followups"])


def _render_results(before, after, updated, created):
    st.subheader("Backlog changes")
    if not updated and not created:
        st.info("No story fields changed.")
        return
    for num in updated + created:
        label = "new story" if num not in before else "updated"
        st.markdown(f"**{num}** ({label})")
        diffs = _field_diffs(before.get(num), after[num])
        for col, old, new in diffs:
            left, right = st.columns(2)
            with left:
                st.caption(f"{col} before")
                st.text(old or "(empty)")
            with right:
                st.caption(f"{col} after")
                st.text(new or "(empty)")


def _download_pair(review_path: Path, updated_path: Path, prefix: str):
    c1, c2 = st.columns(2)
    if review_path.exists():
        c1.download_button(
            "Download reviewed workbook",
            data=review_path.read_bytes(),
            file_name=f"{prefix}-review.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    if updated_path.exists():
        c2.download_button(
            "Download updated backlog",
            data=updated_path.read_bytes(),
            file_name=f"{prefix}-stories-updated.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


def _render_review():
    meta = _current_meta()
    run = st.session_state["run"]
    workdir = st.session_state["workdir"]
    _render_header(
        meta["title"],
        f"{meta['subtitle']}. Review the recorded proposals, then apply approved rows to a copy of the backlog.",
    )
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Proposed changes", len(run.get("changes") or []))
    m2.metric("Open questions", len(run.get("questions") or []) + len(run.get("followups") or []))
    m3.metric("Left out", len(run.get("not_stories") or []))
    m4.metric("Already covered", len(run.get("no_change") or []))
    logs = st.session_state.get("pipeline_logs") or []
    if logs:
        calls = st.session_state.get("api_calls")
        mode = st.session_state.get("pipeline_mode") or "replay"
        label = "Replay analysis" if mode == "replay" else "Analysis"
        with st.expander(f"{label} log", expanded=True):
            if calls is not None:
                st.caption(f"Claude API calls made: {calls}" + (" (replay)" if mode == "replay" else ""))
            st.code("\n".join(logs), language=None)

    tabs = st.tabs(["Changes", "Open questions", "Not stories", "No change", "Dropped by checks"])
    with tabs[0]:
        f1, f2 = st.columns([2, 1])
        with f1:
            kind = st.radio(
                "Show",
                options=["All", "Update", "New"],
                horizontal=True,
                key="change-kind-filter",
            )
        with f2:
            only_open = st.checkbox("Not reviewed only", key="not-reviewed-only")
        visible = []
        for block in st.session_state["blocks"]:
            action = str(block.get("action") or "").lower()
            if kind == "Update" and action != "update":
                continue
            if kind == "New" and action != "new":
                continue
            dec = st.session_state["decisions"].get(block["change_id"], "Not reviewed")
            if only_open and dec not in (None, "", "Not reviewed"):
                continue
            visible.append(block)
        if not visible:
            st.info("No changes match these filters.")
        for i, block in enumerate(visible):
            _render_change(block, i)
        unfinished = _unfinished_count()
        can_apply = True
        if unfinished:
            st.warning(_unfinished_message(unfinished))
            can_apply = st.checkbox(
                "Apply anyway with unfinished reviews",
                key=f"apply-confirm-{st.session_state.get('review_nonce', 0)}",
            )
        elif "still Not reviewed" in (st.session_state.get("apply_err") or ""):
            st.session_state["apply_err"] = ""
        if st.button("Apply approved changes", type="primary"):
            st.session_state["apply_msg"] = ""
            st.session_state["apply_err"] = ""
            st.session_state["before_after"] = None
            st.session_state["review_summary"] = None
            if unfinished and not can_apply:
                st.session_state["apply_err"] = (
                    f"{_unfinished_message(unfinished)} "
                    "Decide each change, or confirm that you want to apply anyway."
                )
            else:
                try:
                    _write_review(workdir)
                    out = workdir / "stories_updated.xlsx"
                    counts, before, after, updated, created = _apply_workbook(
                        workdir / "review.xlsx", out, source_label="review desk"
                    )
                    story_word = "story" if len(updated) == 1 else "stories"
                    st.session_state["apply_msg"] = (
                        f"Applied {counts['applied']}, rejected {counts['rejected']}, "
                        f"not reviewed {counts['not_reviewed']}. "
                        f"Updated {len(updated)} {story_word}; {len(created)} new."
                    )
                    st.session_state["before_after"] = (before, after, updated, created)
                    summary = _decision_counts()
                    summary["followups"] = _followup_count(run)
                    st.session_state["review_summary"] = summary
                except ConflictError as e:
                    st.session_state["apply_err"] = str(e)
        if st.session_state.get("apply_err"):
            st.error(st.session_state["apply_err"])
        if st.session_state.get("apply_msg"):
            st.success(st.session_state["apply_msg"])
        if st.session_state.get("review_summary"):
            _render_review_summary(st.session_state["review_summary"])
        if st.session_state.get("before_after"):
            before, after, updated, created = st.session_state["before_after"]
            _render_results(before, after, updated, created)
            _download_pair(workdir / "review.xlsx", workdir / "stories_updated.xlsx", meta["id"])
    with tabs[1]:
        _render_questions(run)
    with tabs[2]:
        _render_not_stories(run)
    with tabs[3]:
        _render_no_change(run)
    with tabs[4]:
        _render_dropped(run)


def _render_upload():
    _render_header(
        "Apply a reviewed workbook",
        "Upload a review.xlsx that already has Approve, Edit, or Reject in the Decision column. "
        "The file stays in this session. Nothing is sent to ServiceNow.",
    )
    uploaded = st.file_uploader("Review workbook", type=["xlsx"])
    if uploaded and st.button("Apply approved rows", type="primary"):
        st.session_state["upload_msg"] = ""
        st.session_state["upload_err"] = ""
        st.session_state["upload_out"] = None
        st.session_state["upload_before_after"] = None
        work = Path(tempfile.mkdtemp(prefix="m2s-upload-"))
        review_path = work / "review.xlsx"
        review_path.write_bytes(uploaded.getvalue())
        out = work / "stories_updated.xlsx"
        try:
            counts, before, after, updated, created = _apply_workbook(
                review_path, out, source_label="uploaded review"
            )
            story_word = "story" if len(updated) == 1 else "stories"
            st.session_state["upload_msg"] = (
                f"Applied {counts['applied']}, rejected {counts['rejected']}, "
                f"not reviewed {counts['not_reviewed']}. "
                f"Updated {len(updated)} {story_word}; {len(created)} new."
            )
            st.session_state["upload_out"] = out
            st.session_state["upload_before_after"] = (before, after, updated, created)
            st.session_state["workdir"] = work
        except ConflictError as e:
            st.session_state["upload_err"] = str(e)
        except Exception as e:
            st.session_state["upload_err"] = f"Could not apply this workbook: {e}"
    if st.session_state.get("upload_err"):
        st.error(st.session_state["upload_err"])
    if st.session_state.get("upload_msg"):
        st.success(st.session_state["upload_msg"])
    if st.session_state.get("upload_before_after"):
        before, after, updated, created = st.session_state["upload_before_after"]
        _render_results(before, after, updated, created)
        out = st.session_state.get("upload_out")
        if out and Path(out).exists():
            st.download_button(
                "Download updated workbook",
                data=Path(out).read_bytes(),
                file_name="stories-updated.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    if st.button("Back to workshops"):
        _reset_to_landing()
        st.rerun()


def _render_analyze():
    if not _live_enabled():
        st.session_state["page"] = "landing"
        st.rerun()
        return
    _render_header(
        "Analyze a workshop",
        "Local Claude run. Pick a bundled meeting or upload a transcript and backlog. "
        "The review desk opens when the analysis finishes.",
    )
    source = st.radio(
        "Workshop source",
        options=["Kestrel Valley University", "Harborline Transit", "Upload my files"],
        key="analyze-source",
    )
    transcript = stories = attendees = answer_key = None
    meta = None
    if source == "Upload my files":
        transcript_file = st.file_uploader("Transcript (.vtt or plain text)", type=["vtt", "txt"])
        stories_file = st.file_uploader("Backlog stories.xlsx", type=["xlsx"])
        attendees_file = st.file_uploader("Optional attendees.json", type=["json"])
        ready = bool(transcript_file and stories_file)
        meta = {
            "id": "custom",
            "title": "Uploaded workshop",
            "subtitle": (transcript_file.name if transcript_file else "Custom transcript"),
            "detail": "Live analysis of uploaded files.",
        }
    else:
        workshop_id = "sample" if source.startswith("Kestrel") else "meeting2"
        bundled = WORKSHOPS[workshop_id]
        transcript = bundled["transcript"]
        stories = bundled["stories"]
        attendees = bundled["attendees"]
        answer_key = bundled["answer_key"]
        meta = bundled
        ready = True
        st.caption(bundled["detail"])

    if st.button("Run analysis", type="primary", disabled=not ready):
        work = Path(tempfile.mkdtemp(prefix="m2s-upload-src-"))
        try:
            if source == "Upload my files":
                transcript = work / (transcript_file.name or "transcript.vtt")
                transcript.write_bytes(transcript_file.getvalue())
                stories = work / "stories.xlsx"
                stories.write_bytes(stories_file.getvalue())
                attendees = None
                if attendees_file:
                    attendees = work / "attendees.json"
                    attendees.write_bytes(attendees_file.getvalue())
                answer_key = None
            with st.spinner("Running Claude on this workshop..."):
                _analyze_live(transcript, stories, attendees, answer_key, meta)
            st.rerun()
        except (Exception, SystemExit) as e:
            st.error(f"Could not analyze this workshop: {e}")
        finally:
            shutil.rmtree(work, ignore_errors=True)

    if st.button("Back to workshops"):
        _reset_to_landing()
        st.rerun()


st.set_page_config(page_title="Meeting to Stories", layout="wide")
st.markdown(CSS, unsafe_allow_html=True)
_load_dotenv()
_init_state()

page = st.session_state["page"]
if page != "landing":
    _render_sidebar()

if page == "landing":
    _render_landing()
elif page == "review":
    _render_review()
elif page == "upload":
    _render_upload()
elif page == "analyze":
    _render_analyze()
else:
    _render_landing()
