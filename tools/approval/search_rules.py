"""Search the rule registry from the command line - SUGGESTIONS ONLY: nothing is applied or written to the registry.

    .venv\\Scripts\\python tools\\approval\\search_rules.py "payout after 3 yrs" [--mode hybrid|word|meaning] [--top 8] [--json]
"""
import argparse
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
for _folder in (os.path.join(ROOT, "tools", "wording_proposer"), ROOT):
    if _folder not in sys.path:
        sys.path.append(_folder)

import embedder  # noqa
from registry import search  # noqa


def main(argv=None):
    ap = argparse.ArgumentParser(description="Search the rule registry (suggestions only: nothing is applied).")
    ap.add_argument("query")
    ap.add_argument("--mode", choices=search.MODES, default="hybrid")
    ap.add_argument("--top", type=int, default=8)
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    docs = search.documents()
    model, why = embedder.for_mode(a.mode)
    got = search.search(a.query, docs, mode=a.mode, top=a.top, embedder=model, reason=why)
    if a.json:
        print(json.dumps(got, ensure_ascii=False, indent=1))
        return 0
    off = f"; meaning search is off: {got['note']}" if got["note"] else ""
    print(f"{len(got['results'])} of {len(docs)} entries ({got['mode']} search{off})")
    for n, r in enumerate(got["results"], 1):
        print(f"{n:2}. {'all insurers' if r['insurer'] == '*' else r['insurer']} | {r['ruling']} | {r['date']}\n    {r['text'][:200]}")
        if r["differs"]:
            print(f"    !! DIFFERS - {search.describe(r['differs'])}")
    return 0


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    raise SystemExit(main())
