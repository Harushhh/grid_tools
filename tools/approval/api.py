"""The approval queue for the web app: one JSON request on stdin, one JSON answer on stdout (python -I -X utf8 tools\\approval\\api.py).

    {"op": "view", "show": "pending" | "all", "web_rules": [...]}
    {"op": "decide", "item": id, "action": "permanent" | "keep_flagged" | "one_off" | "escalate", "value": ..., "note": "", "scope": "script" | "insurer"}
    {"op": "bulk", "items": [ids], "action": ..., "value": ..., "note": ""}
    {"op": "undo", "item": id}
    {"op": "similar", "mode": "hybrid" | "word" | "meaning"}      the three nearest past rulings of every pending cluster  (read-only; registry/search.py)
    {"op": "search", "q": text, "mode": ...}                      search the registry                                   (read-only)

An item is always re-read from disk by its id: nothing the page sends about it is trusted.  The web server calls this only for a signed-in person."""
import contextlib
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
for path in (os.path.join(ROOT, "tools"), ROOT):                    # `python -I` leaves the script's own folder off sys.path
    if path not in sys.path:
        sys.path.insert(0, path)
sys.path.append(os.path.join(ROOT, "tools", "wording_proposer"))    # last, so its module names shadow nothing

from approval import board, config, decide, masters  # noqa
from registry import search  # noqa
import embedder  # noqa


def handle(request):
    op = request.get("op")
    web_rules = request.get("web_rules")
    if op == "view":
        return board.view("all" if request.get("show") == "all" else "pending", web_rules=web_rules)
    if op in ("decide", "bulk"):
        ids = [request.get("item")] if op == "decide" else list(request.get("items") or [])[:200]
        if not ids or not all(isinstance(i, str) and i for i in ids):
            raise config.ApprovalError("no item was named")
        names, done, failed = masters.Names(), [], []
        for item_id in ids:
            try:
                item, run = board.find(item_id, web_rules=web_rules)
                record = decide.decide(item, request.get("action"), run=run, value=request.get("value"), note=request.get("note", ""),
                                       scope=request.get("scope", "script"), names=names, web_rules=web_rules)
                done.append({"item": item_id, "action": record["action"], "title": record["title"]})
            except config.ApprovalError as e:
                if op == "decide":
                    raise
                failed.append({"item": item_id, "error": str(e)})
        return {"done": done, "failed": failed}
    if op == "undo":
        item_id = request.get("item")
        _, run = board.find(item_id, web_rules=web_rules)
        return {"undone": decide.undo(item_id, run=run)}
    if op in ("similar", "search"):                                  # suggestions to read: nothing is applied or written to the registry
        mode = request.get("mode") if request.get("mode") in search.MODES else "hybrid"
        if op == "similar":
            pending = [i for i in board.view("pending", web_rules=web_rules)["items"] if i["kind"] != "standing_review"]       # the clusters, not the bulk list of standing reasons
            queries = {i["id"]: (i.get("name") or i.get("title", ""), [i.get("entry_id")]) for i in pending}
            model, why = embedder.for_mode(mode)
            got = search.search_many(queries, search.rulings(search.documents()), mode=mode, top=3, strict=True, embedder=model, reason=why)
            return {"similar": got["results"], "mode": got["mode"], "note": got["note"]}
        q = str(request.get("q") or "").strip()[:500]
        if not q:
            raise config.ApprovalError("type what to search for")
        docs = search.documents()
        model, why = embedder.for_mode(mode)
        return dict(search.search(q, docs, mode=mode, top=20, embedder=model, reason=why), total=len(docs))
    raise config.ApprovalError(f"unknown request {op!r}")


def main():
    out = sys.stdout
    with contextlib.redirect_stdout(sys.stderr):                    # whatever a library prints never mixes into the answer
        try:
            request = json.load(sys.stdin)
            answer = dict(handle(request), ok=True)
        except config.ApprovalError as e:
            answer = {"ok": False, "error": str(e)}
        except Exception as e:                                       # a bug or a broken file: say so, never half an answer
            import traceback
            traceback.print_exc()
            answer = {"ok": False, "error": f"the queue failed: {type(e).__name__}: {str(e)[:300]}", "crash": True}
    out.write(json.dumps(answer, ensure_ascii=False))
    out.write("\n")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
