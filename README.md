# Meeting to Stories

A small prototype I built to test my approach to Workpact's AI internship challenge: take a customer meeting transcript plus an existing backlog of agile stories, and propose new stories or updates for a human to review before anything gets written.

It's not the product. In real life this would run as a Copilot Studio agent with the backlog in ServiceNow (see [How this maps to Workpact's stack](#how-this-maps-to-workpacts-stack)). I built it to check whether my ideas actually hold up, especially the "no quote, no change" rule, and to get real numbers instead of guessing.

## The main idea

Use AI only where judgment is needed, and make everything else plain code that does the same thing every time.

```mermaid
flowchart LR
    A[Parse transcript] --> B[Extract items]:::ai --> C[Check quotes] --> D[Find related stories]:::ai
    D --> E[Propose change]:::ai --> M[Merge duplicates]:::ai --> F[Check story rules] --> G[Human review in Excel]:::human --> H[Apply approved only]
    classDef ai fill:#EEEDFE,stroke:#534AB7
    classDef human fill:#E1F5EE,stroke:#0F6E56
```

Purple steps call Claude, green is a person, everything else is regular Python.

| Step | Who | What it does |
|---|---|---|
| 1. Parse | code | Reads the Teams .vtt transcript, numbers each line (C001...), tags each speaker as customer or consultant |
| 2. Extract | Claude | Lists requirements, changes, decisions, open questions and ideas. Each one has to copy an exact quote and say which line it came from, and how firm it was (confirmed, tentative, rejected, parked, superseded) |
| 3. Check quotes | code | If the quote isn't really in that line, the item is dropped. Also resets the speaker from the transcript so the model can't misattribute who said what |
| Route | code | Only confirmed items become proposals. Open questions go to their own list. Ideas, parked topics and reversed decisions go to a "Not stories" list with the reason |
| 4. Find related | code + Claude | Keyword search (BM25) plus one Claude call that shortlists related stories from a compact index of the whole backlog |
| 5. Propose | Claude | For each item: new story, update specific fields of one story, or no change. Story rules come from the skill file |
| 5b. Merge | Claude + code | Merges proposals that describe the same change (new or update) into one. Claude groups them and writes the merged text; code checks the ids and targets and keeps every quote |
| 6. Check rules | code | Story format, testable acceptance criteria, vague words, ServiceNow specifics, possible duplicates |
| 7. Review | human | Excel workbook with a Review sheet: current vs proposed, the quote, and Approve / Edit / Reject |
| 8. Apply | code | Writes only approved rows, logs every change, and adds a note on the story pointing back to the meeting. Refuses to write anything if two approved changes update the same story |

## Results

I ran it live 3 times on the test meeting with claude-sonnet-5-6. Each run fixed what the review of the last one found. The recorded run is in `runs/sample`, so `--replay` reproduces it for free; the older runs are in `runs/v1-first-run` and `runs/v2-second-run` for comparison.

| Run | Expected changes caught | Traps avoided | Extra proposals | Follow-up questions | What changed |
|---|---|---|---|---|---|
| v1 | 10 / 10 | 5 / 5 | 2 | not tracked yet | first live run |
| v2 | 10 / 10 | 5 / 5 | 1 | 2 | merge step for new stories, stricter acceptance criteria rules, follow-up questions go to their own sheet |
| v3 | 10 / 10 | 5 / 5 | **0** | 4 | merge step also covers updates, `apply` blocks two changes to the same story |

No quote was ever dropped by the quote check in a live run, but the tests plant a fake one to make sure it would be.

What the reviews found, and what I did about it:

- **v1 split one change into two stories.** The customer came back to rehires and the dashboard later in the meeting, so the agent wrote 2 stories for each. I added a merge step: one Claude call groups proposals that are the same work, and code checks the ids and keeps every quote as evidence.
- **v1's duplicate warnings were noise.** It flagged 13 unrelated "Add ... variable" stories, because they share template words. The check now ignores those words.
- **v1 wrote "3 days" when the meeting said "3 business days".** The story checker now flags days without "business" or "calendar".
- **v2 overcorrected on questions.** Telling the agent to ask instead of guess gave far too many follow-up questions, which nobody would read. Capped it at 2 real blockers per story; v2 ended with 2.
- **v2 had a worse bug: two updates to the same story.** Approving both meant the second silently undid the first. The merge step now covers updates too, and `apply` refuses to write if two approved changes hit one story. That's a code rule, so it holds even if the model misses the duplicate.

The score stayed 10/10 the whole time; the improvements were in what a reviewer has to clean up. That's the part a score on a test meeting doesn't show, which is why every run also got a read-through of the actual stories.

## Try it

**Windows (PowerShell)**

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

# Replay the recorded workshop run (no API key)
python -m m2s run --replay runs/sample

# Or run meeting 1 live with Claude
Copy-Item .env.example .env   # then set ANTHROPIC_API_KEY
python -m m2s run

python -m m2s apply output/review.xlsx

pytest
```

**macOS / Linux**

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

python -m m2s run --replay runs/sample

cp .env.example .env
python -m m2s run

python -m m2s apply output/review.xlsx

pytest
```

**Browser review desk** — recorded meeting 1 and meeting 2, plus replay:

Live: [meeting-to-stories.streamlit.app](https://meeting-to-stories.streamlit.app/)

```powershell
pip install -r demo/requirements.txt
streamlit run demo/app.py
```

Open a recorded workshop, add reviewer notes, filter the change list, and apply approved rows to a session copy. Apply waits if any row is still Not reviewed, unless you confirm. Each quote shows the cited transcript line and its neighbors. The Open questions tab builds a follow-up draft you can copy. After apply, the desk shows approved / edited / rejected / not reviewed counts.

**Replay analysis** re-runs the recorded Claude steps in the browser and prints the same parse → extract → quote check → route → propose → merge → review log as the CLI. It uses the saved responses, so it makes 0 API calls. The hosted app stays on recorded review and replay.

**Local live analyze.** Install the root requirements, put `ANTHROPIC_API_KEY` in `.env`, and run Streamlit from this repo. The landing page then shows **Analyze a workshop** for meeting 1, meeting 2, or an uploaded transcript, `stories.xlsx`, and optional `attendees.json`. Do not put the key in Streamlit Cloud secrets. The public app does not prompt for a key and does not show Analyze.

You can also upload a `review.xlsx` that already has Decision values.

Use your own files with `--transcript`, `--stories`, `--attendees`, and `--answer-key` (`none` to skip scoring). A plain `Name: text` transcript also works if you don't have a .vtt.

## The review workbook

| Sheet | What's in it |
|---|---|
| Review | One block per proposed change: current text, proposed text (editable), the quote, who said it, the checks, and a Decision dropdown |
| Open questions | Things the customer still has to answer. Basically a ready-made follow-up email |
| Not stories | Ideas, parked topics and reversed decisions, with the reason, so the reviewer can see what was left out on purpose |
| No change | Things the meeting confirmed that the backlog already covers |
| Dropped by checks | Anything the quote check or validation threw out, with what the model claimed |
| Stories | The backlog itself (this is what `apply` updates) |

I picked Excel for the review because consultants already use it, it's easy to scan 20 changes at once, and the file never has to leave SharePoint.

## Test data

Everything in `data/` is made up, generated by `scripts/make_data.py`: a fictional university (Kestrel Valley University) in a requirements workshop for new hire IT onboarding in ServiceNow. There are 141 starter stories and a 56-line Teams-style transcript.

Since I wrote the transcript, I know what the right answers are (`data/answer_key.json`):

- **5 updates** to existing stories (for example, laptop lead time going from 5 to 10 business days)
- **3 new stories** (loaner laptops, rehires, an at-risk dashboard)
- **2 open questions** (adjunct faculty approvals, cost center vs fund code)
- **5 traps** it should *not* turn into stories: small talk, a decision that gets reversed a minute later, a consultant's idea the customer turned down, a topic parked for phase 2, and the customer just confirming something that's already in a story

## Second test meeting (`data2/`)

This is also **synthetic**. I wrote the Harborline Transit facilities/fleet workshop transcript and answer key myself before running the pipeline (`scripts/make_data2.py` helped generate the 103-story backlog and VTT shell; the meeting content and expected results are mine). The domain is ServiceNow work orders, not new-hire onboarding, so it is a separate check from `data/`.

One live run with the same prompts as meeting 1 is recorded in `runs/meeting2` (see `runs/meeting2/eval.md` for scores). The answer key includes a **shortlist probe**: the line about the night supervisor signing off before anyone rolls a truck shares few words with the target story title, so BM25 alone should miss it.

```powershell
python -m m2s run --transcript data2/transcript.vtt --attendees data2/attendees.json --stories data2/stories.xlsx --answer-key data2/answer_key.json --out output/meeting2 --record runs/meeting2
```

Submissions sent before this meeting was added are unchanged on git tag `submitted-baseline`.

## Design choices

- **No quote, no change.** The model has to point to an exact line and copy a quote from it, and plain string matching checks it. This is the main guard against made-up requirements, and it's cheap and deterministic.
- **Who said it matters.** A customer saying "we need" is a requirement; a consultant saying "we could" is an idea until a customer agrees. The speaker comes from the transcript, not the model.
- **Hybrid search for big backlogs.** With hundreds of stories, sending everything for every item is slow and makes the model more likely to grab the wrong story. Keyword search alone missed one of the five update targets in the test data, because "department chair approval for faculty" doesn't share many words with "Manager approval for new hire requests". So Claude also gets a one-line-per-story index (about 10 words each) and shortlists candidates in a single call. For thousands of stories I'd switch that to semantic search.
- **Updates are field-level.** Reviewers see exactly which field changed, current vs proposed, not a whole rewritten story.
- **The story rules are a reusable skill.** `skills/servicenow-story-writer` has the rules (SKILL.md) and a code checker. The pipeline uses both, and the same skill could be used by any Claude agent writing stories, including later when stories are used to drive development.
- **Record and replay.** Every Claude response is cached, so a run can be replayed exactly, and anyone can check the results without an API key.
- **Transcript text is treated as data.** The prompts say so, and the worst a meeting line can do is produce a proposal that a human still has to approve.

## How this maps to Workpact's stack

| Here | In production |
|---|---|
| `python -m m2s run` | Consultant messages a Copilot Studio agent in Teams / Microsoft 365 Copilot |
| `transcript.vtt` file | Teams transcript pulled with Microsoft Graph (`/onlineMeetings/{id}/transcripts`), or a file upload |
| `stories.xlsx` | ServiceNow `rm_story` table (Table API or the ServiceNow connector); Excel on SharePoint for now |
| Claude calls | Prompt/agent steps in a Copilot Studio agent flow, with the model chosen per client (default Microsoft models, or Claude where allowed) |
| Quote check, routing, story rules | Deterministic flow steps (expressions) or a small function |
| Review sheet | Same Excel review sheet on SharePoint, or Copilot Studio's human review step for small batches |
| `apply` | ServiceNow create/update record on `rm_story` (new stories in Draft) with a work note linking to the meeting, using an integration account limited to the story editor role |

## Limits and what I'd do next

- Both test meetings are synthetic and I wrote the transcripts and answer keys myself (`data/` and `data2/`), so they are still easier than real workshops. Next step would be a few real past meetings where consultants already wrote the "right" stories.
- Some acceptance criteria still depend on details the meeting didn't settle (like what "out of stock" means for the loaner laptop). Those show up as follow-up questions instead of guesses, but a person still has to answer them.
- Merging is a judgment call by Claude. If it misses a duplicate, the checker warns and `apply` blocks conflicting updates, but the reviewer still has to reject one.
- It doesn't handle several meetings over time yet (a later meeting reversing an earlier one).
- Transcription errors on ServiceNow terms (CMDB, catalog item) could hurt matching; a small glossary would help.
- Excel stands in for ServiceNow here. The real version would write to `rm_story` through the ServiceNow connector or Table API (see the stack section above).

## How I built it

I used Claude to research the ServiceNow and Copilot Studio side and plan the design, and Claude Code to help write the code and review each live run against the stories. The design decisions, the test meeting, and reading the actual outputs were mine. That's also how I'd expect to work on this team: AI does the drafting, a person checks it, and code enforces the rules that can't be left to judgment.

## Project layout

```
m2s/            the pipeline (parse, extract, verify, match, shortlist, propose, merge, lint, review, apply, evaluate)
  merge.py      merges proposals that describe the same change (new or update)
  apply.py      writes approved rows only; refuses two approved changes to the same story
skills/         servicenow-story-writer skill (rules + deterministic checker)
data/           meeting 1 synthetic transcript, attendees, backlog, answer key
data2/          meeting 2 (Harborline Transit work orders), same shape
demo/           Streamlit review desk over recorded runs (demo/requirements.txt)
scripts/        make_data.py, make_data2.py (regenerate synthetic data folders)
runs/sample/    meeting 1 recorded Claude responses + outputs
runs/meeting2/  meeting 2 live run outputs + cache
tests/          tests for the code-only parts + an end-to-end test with a scripted model
```
