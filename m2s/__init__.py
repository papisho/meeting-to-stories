"""Meeting to Stories: turn a meeting transcript into proposed changes to an agile backlog.

Claude makes the judgment calls (what counts as a requirement, how to word a story).
Plain code does everything that has to be the same every time (parsing, quote checks,
matching, story rules, writing to Excel).
"""

from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
