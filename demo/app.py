"""Consultant review desk for recorded meeting-to-stories runs. No API key.

The hosted app opens a recorded workshop, lets a person approve, edit, or reject
each proposed change, then applies approved rows to a per-session copy of the
backlog. Live Claude runs stay in the CLI.
"""

from __future__ import annotations

import json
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

DISPLAY_COLS = ["Short description", "Description", "Acceptance criteria", "State"]
DECISIONS = ["Not reviewed", "Approve", "Edit", "Reject"]

WORKSHOPS = {
    "sample": {
        "id": "sample",
        "title": "Kestrel Valley University",
        "subtitle": "New hire IT onboarding workshop",
        "detail": "141 starter stories. Recorded meeting 1 run.",
        "run_dir": ROOT / "runs" / "sample",
    },
    "meeting2": {
        "id": "meeting2",
        "title": "Harborline Transit",
        "subtitle": "Facilities and fleet work orders",
        "detail": "103 starter stories. Recorded meeting 2 run.",
        "run_dir": ROOT / "runs" / "meeting2",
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
        "apply_msg": "",
        "apply_err": "",
        "before_after": None,
        "upload_msg": "",
        "upload_err": "",
        "upload_out": None,
        "upload_before_after": None,
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)


def _reset_to_landing():
    work = st.session_state.get("workdir")
    if work:
        shutil.rmtree(work, ignore_errors=True)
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
                "speaker": meta.get("speaker", ""),
                "side": meta.get("side", ""),
                "time": meta.get("time", row[9] or ""),
                "reason": meta.get("reason", row[10] or ""),
                "warnings": meta.get("warnings", []),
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


def _open_workshop(workshop_id: str):
    meta = WORKSHOPS[workshop_id]
    work = Path(tempfile.mkdtemp(prefix="m2s-demo-"))
    run = json.loads((meta["run_dir"] / "run.json").read_text(encoding="utf-8"))
    shutil.copy(ROOT / run["stories"], work / "stories.xlsx")
    shutil.copy(meta["run_dir"] / "review.xlsx", work / "review.xlsx")
    blocks = _parse_blocks(work / "review.xlsx", run)
    for key in list(st.session_state.keys()):
        if str(key).startswith("dec-") or str(key).startswith("prop-"):
            del st.session_state[key]
    for block in blocks:
        st.session_state[f"dec-{block['change_id']}"] = "Not reviewed"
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
        apply_msg="",
        apply_err="",
        before_after=None,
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
        "Live analysis stays in the command line (`python -m m2s run`). "
        "This page is the human review step. Excel stands in for ServiceNow."
    )


def _reviewed_count():
    decisions = st.session_state.get("decisions", {})
    return sum(1 for v in decisions.values() if v and v != "Not reviewed")


def _render_sidebar():
    meta = WORKSHOPS.get(st.session_state.get("workshop_id") or "", {})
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
            if work:
                shutil.rmtree(work, ignore_errors=True)
            _open_workshop(workshop_id)
            st.rerun()


def _render_change(block, index):
    cid = block["change_id"]
    action = str(block["action"] or "").upper()
    title = f"{cid}  ·  {action}  ·  {block['story']}"
    with st.expander(title, expanded=(index == 0)):
        st.markdown(
            f"**Said by:** {_speaker_line(block['speaker'], block['side'], block['time'])}"
        )
        st.markdown(f'<div class="m2s-quote">"{block["quote"]}"</div>', unsafe_allow_html=True)
        st.write(block["reason"])
        if block["warnings"]:
            st.warning("\n".join(f"- {w}" for w in block["warnings"]))
        choice = st.radio(
            "Decision",
            options=DECISIONS,
            horizontal=True,
            key=f"dec-{cid}",
        )
        st.session_state["decisions"][cid] = choice
        for field in block["fields"]:
            left, right = st.columns(2)
            with left:
                st.caption(f"Current {field['label']}")
                st.text(field["current"] or "(empty)")
            with right:
                key = f"prop-{cid}-{field['label']}"
                val = st.text_area(
                    f"Proposed {field['label']}",
                    value=st.session_state["proposed"][cid][field["label"]],
                    height=140 if field["label"] == "Acceptance criteria" else 90,
                    key=key,
                )
                st.session_state["proposed"][cid][field["label"]] = val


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
    meta = WORKSHOPS[st.session_state["workshop_id"]]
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

    tabs = st.tabs(["Changes", "Open questions", "Not stories", "No change", "Dropped by checks"])
    with tabs[0]:
        for i, block in enumerate(st.session_state["blocks"]):
            _render_change(block, i)
        if st.button("Apply approved changes", type="primary"):
            st.session_state["apply_msg"] = ""
            st.session_state["apply_err"] = ""
            st.session_state["before_after"] = None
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
            except ConflictError as e:
                st.session_state["apply_err"] = str(e)
        if st.session_state.get("apply_err"):
            st.error(st.session_state["apply_err"])
        if st.session_state.get("apply_msg"):
            st.success(st.session_state["apply_msg"])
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


st.set_page_config(page_title="Meeting to Stories", layout="wide")
st.markdown(CSS, unsafe_allow_html=True)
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
else:
    _render_landing()
