"""Command line entry point.

    python -m m2s run                       # live run with Claude (needs ANTHROPIC_API_KEY)
    python -m m2s run --replay runs/sample  # re-run from a recorded run, no API key needed
    python -m m2s apply output/review.xlsx  # apply the rows a person approved
    python -m m2s eval output/run.json      # score a run against the answer key
"""

import argparse
import os
from pathlib import Path

from . import REPO_ROOT


def load_dotenv(path=REPO_ROOT / ".env"):
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            if "=" in line and not line.lstrip().startswith("#"):
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def main():
    load_dotenv()
    data = REPO_ROOT / "data"
    ap = argparse.ArgumentParser(prog="m2s", description="Meeting transcript -> proposed backlog changes for human review")
    sub = ap.add_subparsers(dest="cmd", required=True)

    r = sub.add_parser("run", help="Analyze a transcript and write the Review workbook")
    r.add_argument("--transcript", default=data / "transcript.vtt")
    r.add_argument("--attendees", default=data / "attendees.json")
    r.add_argument("--stories", default=data / "stories.xlsx")
    r.add_argument("--answer-key", default=data / "answer_key.json", help="Score the run (use 'none' to skip)")
    r.add_argument("--out", default=REPO_ROOT / "output")
    r.add_argument("--record", default=REPO_ROOT / "runs" / "latest", help="Folder to save Claude's responses in")
    r.add_argument("--replay", help="Re-run from a recorded folder instead of calling Claude")
    r.add_argument("--model", default=None)

    a = sub.add_parser("apply", help="Apply approved rows from a Review workbook")
    a.add_argument("review")
    a.add_argument("--out", default=None)

    e = sub.add_parser("eval", help="Score a run.json against the answer key")
    e.add_argument("run_json")
    e.add_argument("--answer-key", default=data / "answer_key.json")

    args = ap.parse_args()

    if args.cmd == "run":
        from .llm import DEFAULT_MODEL, LLM
        from .pipeline import run_pipeline
        folder = Path(args.replay or args.record)
        llm = LLM(folder / "llm_cache", model=args.model or DEFAULT_MODEL, replay=bool(args.replay))
        key = None if str(args.answer_key).lower() == "none" else args.answer_key
        run_pipeline(llm, args.transcript, args.stories, args.out, attendees=args.attendees, answer_key=key)
        if not args.replay:  # keep a copy of the outputs next to the recorded responses
            import shutil
            for name in ("review.xlsx", "run.json", "eval.md"):
                if (Path(args.out) / name).exists():
                    shutil.copy(Path(args.out) / name, folder / name)
        print(f"Claude API calls made: {llm.calls}" + (" (replay)" if args.replay else f"; responses and outputs saved in {folder}"))
    elif args.cmd == "apply":
        from .apply import ConflictError, apply_review
        out = args.out or str(Path(args.review).with_name("stories_updated.xlsx"))
        try:
            counts = apply_review(args.review, out)
        except ConflictError as e:
            raise SystemExit(f"Error: {e}")
        print(f"Applied {counts['applied']}, rejected {counts['rejected']}, not reviewed {counts['not_reviewed']} -> {out}")
    elif args.cmd == "eval":
        from .evaluate import evaluate_files, to_markdown
        print(to_markdown(evaluate_files(args.run_json, args.answer_key)))


if __name__ == "__main__":
    main()
