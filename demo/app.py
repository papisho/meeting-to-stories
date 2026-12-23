"""Review the recorded runs/sample proposals in a browser. No API key.

Reads runs/sample/run.json and runs/sample/review.xlsx, keeps all writes under a
per-session temp folder, and calls m2s.apply.apply_review on that copy only.
"""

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

SAMPLE = ROOT / "runs" / "sample"


def _ensure_session():
    if "workdir" in st.session_state:
        return
    work = Path(tempfile.mkdtemp(prefix="m2s-demo-"))
    run = json.loads((SAMPLE / "run.json").read_text(encoding="utf-8"))
    shutil.copy(ROOT / run["stories"], work / "stories.xlsx")
    shutil.copy(SAMPLE / "review.xlsx", work / "review.xlsx")
    by_id = {c["change_id"]: c for c in run["changes"]}
    blocks = []
    wb = load_workbook(work / "review.xlsx", read_only=True)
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
                "quote": meta.get("quote", ""),
                "speaker": f"{meta.get('speaker', '')} ({meta.get('side', '')})".strip(" ()"),
                "time": meta.get("time", ""),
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
    st.session_state.update(
        workdir=work,
        run=run,
        blocks=blocks,
        decisions={b["change_id"]: None for b in blocks},
        proposed={b["change_id"]: {f["label"]: f["proposed"] for f in b["fields"]} for b in blocks},
        apply_msg="",
        apply_err="",
    )


def _write_review(workdir: Path):
    wb = load_workbook(workdir / "review.xlsx")
    ws = wb["Review"]
    firsts = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value]
    for row_start, block in zip(firsts, st.session_state["blocks"]):
        cid = block["change_id"]
        dec = st.session_state["decisions"].get(cid)
        if dec:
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
            rows[row[0]] = {h: v for h, v in zip(header, row)}
    wb.close()
    return rows


st.set_page_config(page_title="Meeting to Stories (replay demo)", layout="wide")
st.title("Meeting to Stories")
st.caption(
    "Replay demo over the recorded Kestrel Valley workshop (`runs/sample`). "
    "Decisions are written to a temp folder for this session only; nothing updates the repo."
)

_ensure_session()
run = st.session_state["run"]
workdir = st.session_state["workdir"]

col_a, col_b, col_c = st.columns(3)
col_a.metric("Proposed changes", len(run["changes"]))
col_b.metric("Open questions", len(run.get("questions", [])) + len(run.get("followups", [])))
col_c.metric("Model", run.get("model", ""))

for block in st.session_state["blocks"]:
    with st.expander(f"{block['change_id']} — {block['action']} — {block['story']}", expanded=False):
        st.markdown(f"**Said by:** {block['speaker']} at {block['time']}")
        st.markdown(f"> \"{block['quote']}\"")
        st.markdown(block["reason"])
        if block["warnings"]:
            st.warning("\n".join(f"- {w}" for w in block["warnings"]))
        cid = block["change_id"]
        choice = st.radio(
            "Decision",
            options=["", "Approve", "Edit", "Reject"],
            key=f"dec-{cid}",
            horizontal=True,
        )
        st.session_state["decisions"][cid] = choice or None
        for field in block["fields"]:
            key = f"prop-{cid}-{field['label']}"
            val = st.text_area(
                f"{field['label']} (current vs proposed)",
                value=st.session_state["proposed"][cid][field["label"]],
                height=120 if field["label"] == "Acceptance criteria" else 80,
                key=key,
            )
            st.session_state["proposed"][cid][field["label"]] = val
            with st.popover("Current text"):
                st.text(field["current"] or "(empty)")

if st.button("Apply approved changes", type="primary"):
    st.session_state["apply_msg"] = ""
    st.session_state["apply_err"] = ""
    try:
        _write_review(workdir)
        before = _story_snapshot(workdir / "stories.xlsx")
        out = workdir / "stories_updated.xlsx"
        shutil.copy(workdir / "stories.xlsx", out)
        counts = apply_review(workdir / "review.xlsx", out, source_label="replay demo")
        after = _story_snapshot(out)
        changed = [n for n in after if n in before and before[n] != after[n]]
        new_nums = [n for n in after if n not in before]
        st.session_state["apply_msg"] = (
            f"Applied {counts['applied']}, rejected {counts['rejected']}, "
            f"not reviewed {counts['not_reviewed']}. Updated {len(changed)} stories; "
            f"{len(new_nums)} new."
        )
        st.session_state["before_after"] = (before, after, changed, new_nums)
    except ConflictError as e:
        st.session_state["apply_err"] = str(e)

if st.session_state.get("apply_err"):
    st.error(st.session_state["apply_err"])
if st.session_state.get("apply_msg"):
    st.success(st.session_state["apply_msg"])

if st.session_state.get("before_after"):
    before, after, changed, new_nums = st.session_state["before_after"]
    st.subheader("Backlog changes")
    for num in changed + new_nums:
        label = "new story" if num not in before else "updated"
        st.markdown(f"**{num}** ({label})")
        cols = ["Short description", "Description", "Acceptance criteria", "State"]
        for c in cols:
            if c not in after[num]:
                continue
            old = before.get(num, {}).get(c, "")
            new = after[num].get(c, "")
            if str(old) != str(new):
                st.text(f"{c}: was → now (see workbook in session temp dir)")

st.divider()
st.caption(f"Session files: `{workdir}`")