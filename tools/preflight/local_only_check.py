"""The local-only rule (the person, 30 Nov 2026): no automated script, batch run or the web app may send insurer notes
or labels to a hosted model. Interactive Claude Code sessions are permitted and are not checked here.

    .venv\\Scripts\\python.exe tools\\preflight\\local_only_check.py

Checks the web app's advisor settings (webapp\\.env and this process's environment, as the app reads them) and searches
the project's runtime code for hosted-model addresses and libraries. A key is never printed. Exit code 2 when a hosted
channel is switched on or unexpected hosted code is found. A change to webapp\\.env applies after a restart of the app."""
import argparse
import glob
import os
import re
import sys
from urllib.parse import urlsplit

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DEFAULT_HOSTS = {"openai": "api.groq.com", "anthropic": "api.anthropic.com"}      # webapp/src/advisor.js
LOOPBACK = {"localhost", "127.0.0.1", "::1"}
HOSTED = re.compile(r"api\.(?:groq|anthropic|openai|mistral|cohere)\.(?:com|ai)|openrouter\.ai|generativelanguage\.googleapis|api\.together\.xyz", re.I)
SDK = re.compile(r"^\s*(?:from|import)\s+(openai|anthropic|groq|cohere|mistralai|google\.generativeai|google\.genai)\b", re.M)
RUNTIME = ["*.py", "grid_core/**/*.py", "registry/**/*.py", "tools/**/*.py", "webapp/server.js", "webapp/src/**/*.js", "webapp/py/**/*.py"]
GATED = {"webapp/src/advisor.js": "the web app's advisor: it runs only with ADVISOR=1 and a key (checked above)"}
SELF = "tools/preflight/local_only_check.py"


def read_env(path):
    values = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8-sig") as fh:
            for line in fh:
                m = re.match(r"\s*([A-Z_][A-Z0-9_]*)\s*=(.*)$", line.rstrip("\r\n"))
                if m and not line.lstrip().startswith("#"):
                    values[m.group(1)] = m.group(2).strip().strip('"').strip("'")
    return values


def host_of(base, provider):
    return (urlsplit(base).hostname or base) if base else DEFAULT_HOSTS.get(provider, "unknown")


def is_local(host):
    return host.lower() in LOOPBACK or host.lower().endswith(".localhost")


def advisor_channels(env):
    """[(which, host)] of the model services the web app would call with these settings (webapp/src/config.js)."""
    if env.get("ADVISOR") != "1":
        return []
    own, claude = env.get("ADVISOR_API_KEY"), env.get("ANTHROPIC_API_KEY")
    provider = (env.get("ADVISOR_PROVIDER") or ("anthropic" if claude and not own else "openai")).strip().lower()
    out = []
    if own or (provider == "anthropic" and claude):
        out.append(("advisor", host_of(env.get("ADVISOR_BASE_URL") if own else env.get("ANTHROPIC_BASE_URL"), provider)))
    if env.get("ADVISOR_FALLBACK_API_KEY"):
        second = (env.get("ADVISOR_FALLBACK_PROVIDER") or "openai").strip().lower()
        out.append(("fallback advisor", host_of(env.get("ADVISOR_FALLBACK_BASE_URL"), second)))
    return out


def check_settings(env_file, process_env):
    env = read_env(env_file)
    env.update({k: v for k, v in process_env.items() if k.startswith(("ADVISOR", "ANTHROPIC"))})    # the environment wins over the file
    channels = advisor_channels(env)
    problems = [f"web app {which} is ON and hosted ({host})" for which, host in channels if not is_local(host)]
    notes = [f"web app {which} is on, on this machine ({host})" for which, host in channels if is_local(host)]
    if not channels:
        notes.append("web app advisor: off")
    if env.get("ADVISOR_AUTO_APPLY") == "1":
        (problems if problems else notes).append("web app auto-apply is switched on" + ("" if channels else " (does nothing while the advisor is off)"))
    return problems, notes


def check_code(root):
    problems, notes = [], []
    seen = set()
    for pattern in RUNTIME:
        for path in glob.glob(os.path.join(root, pattern), recursive=True):
            rel = os.path.relpath(path, root).replace(os.sep, "/")
            if rel in seen or rel == SELF or "node_modules" in rel or rel.startswith((".venv/", "backups/")):
                continue
            seen.add(rel)
            with open(path, encoding="utf-8", errors="replace") as fh:
                text = fh.read()
            found = sorted({m.group(0).lower() for m in HOSTED.finditer(text)} | {f"library {m.group(1)}" for m in SDK.finditer(text)})
            if found:
                (notes if rel in GATED else problems).append(f"{rel}: {', '.join(found)}" + (f" - {GATED[rel]}" if rel in GATED else ""))
            if re.search(r"google\.colab|colab_files", text) and (rel.endswith("_to_config.py") or rel == "grid_core/engine.py"):      # the engine holds the converters' Colab code
                seen.add("colab")
    if "colab" in seen:
        notes.append("the converters can also run in Google Colab, which would upload a grid to Google: run them on this machine")
    return problems, notes, len(seen - {"colab"})


def main(argv=None):
    ap = argparse.ArgumentParser(description="Is any automated part of the project sending data to a hosted model?")
    ap.add_argument("--root", default=ROOT)
    ap.add_argument("--env-file", help="default: <root>\\webapp\\.env")
    a = ap.parse_args(argv)
    p1, n1 = check_settings(a.env_file or os.path.join(a.root, "webapp", ".env"), os.environ)
    p2, n2, files = check_code(a.root)
    for line in p1 + p2:
        print("PROBLEM  " + line)
    for line in n1 + n2:
        print("note     " + line)
    print(f"{files} runtime files searched: " + ("LOCAL-ONLY RULE BROKEN" if p1 or p2 else "no hosted channel found"))
    return 2 if p1 or p2 else 0


if __name__ == "__main__":
    sys.exit(main())
