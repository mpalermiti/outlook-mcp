"""Offline size check for intent answers: recorded results, as sent then and as sent now.

    uv run python scripts/intent_answer_sizes.py RUN_DIR [RUN_DIR ...]

Each RUN_DIR holds Claude Code transcripts (`stream.jsonl`, stream-json output), as
the project's eval harness records them, anywhere below it. Every intent tool result
in them is read as the agent saw it ("before"), parsed, and re-rendered the way this
checkout sends it ("after"): `envelope.lighten`, then `envelope.wire`. The report is
characters per tool, mean, 90th percentile and total, and the total over all tools.

What it measures is the answer's form, not its content: the same envelopes, with
the same items, before and after. Changes that alter what a call reads or lists show
up in the eval, not here. Reads only; no Graph, no account.
"""

from __future__ import annotations

import argparse
import json
import statistics
import sys
from collections import defaultdict
from pathlib import Path

from outlook_mcp.intents import envelope

INTENT_TOOLS = (
    "outlook_find",
    "outlook_agenda",
    "outlook_open_loops",
    "outlook_catch_up",
    "outlook_brief",
)


def _results(transcript: Path):
    """Yield ``(tool, text)`` for each intent tool result in one transcript."""
    names: dict[str, str] = {}
    with transcript.open(encoding="utf-8") as lines:
        for line in lines:
            event = json.loads(line)
            content = (event.get("message") or {}).get("content")
            if not isinstance(content, list):
                continue
            for block in content:
                if block.get("type") == "tool_use":
                    names[block["id"]] = block["name"].rsplit("__", 1)[-1]
                elif block.get("type") == "tool_result":
                    tool = names.get(block.get("tool_use_id"))
                    if tool not in INTENT_TOOLS:
                        continue
                    body = block.get("content")
                    if isinstance(body, list):
                        body = "".join(b.get("text", "") for b in body)
                    if isinstance(body, str):
                        yield tool, body


def _p90(values: list[int]) -> int:
    ordered = sorted(values)
    return ordered[min(len(ordered) - 1, int(0.9 * len(ordered)))]


def measure(dirs: list[Path]) -> dict[str, dict[str, list[int]]]:
    """Characters per result, before and after, by tool. Errors are skipped."""
    sizes: dict[str, dict[str, list[int]]] = defaultdict(lambda: {"before": [], "after": []})
    for directory in dirs:
        for transcript in sorted(directory.rglob("stream.jsonl")):
            for tool, text in _results(transcript):
                try:
                    env = json.loads(text)
                except ValueError:
                    continue  # a tool error's text, not an answer
                if not isinstance(env, dict) or "sections" not in env:
                    continue
                sizes[tool]["before"].append(len(text))
                sizes[tool]["after"].append(len(envelope.wire(envelope.lighten(env))))
    return sizes


def report(sizes: dict[str, dict[str, list[int]]]) -> str:
    head = f"{'tool':20} {'n':>5} {'before mean':>12} {'p90':>8} {'after mean':>11} {'p90':>8}"
    rows = [head + f" {'total before':>13} {'total after':>12} {'change':>7}"]
    totals = [0, 0]
    for tool in INTENT_TOOLS:
        if tool not in sizes:
            continue
        before, after = sizes[tool]["before"], sizes[tool]["after"]
        totals[0] += sum(before)
        totals[1] += sum(after)
        rows.append(
            f"{tool:20} {len(before):5} {statistics.mean(before):12.0f} {_p90(before):8} "
            f"{statistics.mean(after):11.0f} {_p90(after):8} {sum(before):13} {sum(after):12} "
            f"{100 * (sum(after) - sum(before)) / sum(before):6.0f}%"
        )
    if totals[0]:
        change = 100 * (totals[1] - totals[0]) / totals[0]
        rows.append(
            f"{'all':20} {'':5} {'':12} {'':8} {'':11} {'':8} {totals[0]:13} {totals[1]:12} "
            f"{change:6.0f}%"
        )
    return "\n".join(rows)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("dirs", nargs="+", type=Path, help="directories holding stream.jsonl")
    args = parser.parse_args(argv)
    sizes = measure(args.dirs)
    if not sizes:
        print("no intent tool results found", file=sys.stderr)
        return 1
    print(report(sizes))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
