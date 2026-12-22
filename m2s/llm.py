"""Small wrapper around the Claude API.

Two things worth knowing:

1. Structured output: every call forces Claude to answer through a "tool" with a JSON
   schema, so we always get JSON in a known shape instead of free text to parse.

2. Record / replay: every response is saved to a cache folder keyed by a hash of the
   request. `--replay` re-runs the whole pipeline from that cache with no API key, which
   makes results reproducible and lets reviewers run it for free.
"""

import hashlib
import json
import os
from pathlib import Path

DEFAULT_MODEL = os.environ.get("M2S_MODEL", "claude-sonnet-5-6")


class LLM:
    def __init__(self, cache_dir, model=DEFAULT_MODEL, replay=False):
        self.model = model
        self.replay = replay
        self.cache_dir = Path(cache_dir)
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.calls = 0
        self._client = None

    def _key(self, system, user, tool):
        blob = json.dumps({"model": self.model, "system": system, "user": user, "tool": tool}, sort_keys=True)
        return hashlib.sha256(blob.encode()).hexdigest()[:24]

    def _get_client(self):
        if self._client is None:
            try:
                import anthropic
            except ImportError as e:
                raise SystemExit("The anthropic package isn't installed. Run: pip install -r requirements.txt") from e
            if not os.environ.get("ANTHROPIC_API_KEY"):
                raise SystemExit("ANTHROPIC_API_KEY isn't set. Add it to your environment or a .env file, or use --replay.")
            self._client = anthropic.Anthropic()
        return self._client

    def call_tool(self, system, user, tool, max_tokens=4000):
        """Ask Claude to answer by calling `tool`. Returns the tool input (a dict)."""
        path = self.cache_dir / f"{self._key(system, user, tool)}.json"
        if path.exists():
            return json.loads(path.read_text(encoding="utf-8"))["output"]
        if self.replay:
            raise SystemExit(f"Replay mode: no cached response for this request ({path.name}). "
                             "The prompt or data changed since the recorded run.")
        sys_msg = system + f"\n\nAnswer only by calling the {tool['name']} tool."
        block = None
        for _ in range(2):
            resp = self._get_client().messages.create(
                model=self.model, max_tokens=max_tokens, system=sys_msg,
                tools=[tool], tool_choice={"type": "auto"},
                messages=[{"role": "user", "content": user}],
            )
            self.calls += 1
            block = next((x for x in resp.content if x.type == "tool_use" and x.name == tool["name"]), None)
            if block is not None:
                break
        if block is None:
            raise SystemExit(f"Claude didn't call {tool['name']} after 2 tries.")
        path.write_text(json.dumps({"model": self.model, "tool": tool["name"], "output": block.input}, indent=2), encoding="utf-8")
        return block.input


class ScriptedLLM:
    """Stand-in used by the tests: answers with a Python function instead of calling Claude."""

    def __init__(self, handler):
        self.handler = handler
        self.model = "scripted-test-model"
        self.calls = 0

    def call_tool(self, system, user, tool, max_tokens=4000):
        self.calls += 1
        return self.handler(tool["name"], user)
