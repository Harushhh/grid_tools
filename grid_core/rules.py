"""grid_core.rules - the registry hook of the converters (PLAN_90_AUTOMATION.md, Phase 2).

What it does today: the approved rules of registry\\rules_registry.json are fed to the two channels every converter already reads from the web app,
GRID_ALIASES_FILE (a name the master lacks -> the name to write) and GRID_STANDING_NOTES_FILE (the notes the person resolved). A channel the caller set (the web app does)
is never touched: that file wins. Only a channel that is NOT set - a run from the command line - gets the registry's rules, the same content the web app would have passed,
because the registry was imported from the web app's memory.

Neutral by construction: GRID_REGISTRY=off, no registry file (a fresh clone: the real file is git-ignored), an empty registry, or no approved entry for this converter leave
the converter's _env_json exactly as it was - not wrapped. Unreviewed and disabled entries are never read (the person approves in Phase 4). A registry file that exists but cannot
be read never stops a run: the converter goes on without rules and the run's warnings say so.

GRID_REGISTRY_FILE names another registry file (the tests). Nothing here writes; the registry is read once, when the converter is imported.
Scope: an entry applies to a converter when it sits in the converter's insurer namespace or in the global one ("*") and its script is empty or this converter's.
"""
import copy
import importlib.util
import os
import re

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_FILE = os.path.join(ROOT, "registry", "rules_registry.json")
ENV_MODE = "GRID_REGISTRY"
ENV_FILE = "GRID_REGISTRY_FILE"
OFF = ("off", "0", "false", "no")
ALIAS_CHANNEL = "GRID_ALIASES_FILE"
NOTES_CHANNEL = "GRID_STANDING_NOTES_FILE"
CHANNELS = (ALIAS_CHANNEL, NOTES_CHANNEL)

_MODULE = None


def registry_module():
    """registry\\registry.py loaded by its file path: the converters run with `python -I`, and a package of that name elsewhere must never shadow it."""
    global _MODULE
    if _MODULE is None:
        spec = importlib.util.spec_from_file_location("grid_core_registry", os.path.join(ROOT, "registry", "registry.py"))
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _MODULE = mod
    return _MODULE


def enabled(env=None):
    env = os.environ if env is None else env
    return str(env.get(ENV_MODE, "")).strip().lower() not in OFF


def registry_file(env=None):
    env = os.environ if env is None else env
    return str(env.get(ENV_FILE, "")).strip() or DEFAULT_FILE


class Rules:
    """The approved entries one converter may use, read once. Build it with Rules.load(); insurer=None reads every namespace (the tools)."""

    def __init__(self, insurer=None, script=None, entries=(), categories=None, problem="", path=""):
        self.insurer, self.script, self.problem, self.path = insurer, script, problem, path
        self.categories = copy.deepcopy(categories or {})
        self.left_out = 0                                   # approved aliases the channel file cannot express (a column / product scope): listed, never guessed
        self._entries = [(section, namespace, e) for section, namespace, e in entries]

    @classmethod
    def load(cls, insurer=None, script=None, env=None):
        env = os.environ if env is None else env
        if not enabled(env):
            return cls(insurer, script)
        path = registry_file(env)
        if not os.path.exists(path):
            return cls(insurer, script, path=path)
        try:
            reg = registry_module().Registry.load(path, missing_ok=True)
        except Exception as e:                               # RegistryError, an unreadable file: the run goes on without rules and says so
            return cls(insurer, script, path=path, problem=f"{type(e).__name__}: {str(e)[:200]}")
        keep = []
        for namespace, section, e in reg.entries():
            if e["status"] != "approved":
                continue
            if insurer is not None and namespace not in (insurer, "*"):
                continue
            if script is not None and e["scope"]["script"] not in (None, script):
                continue
            keep.append((section, namespace, e))
        return cls(insurer, script, keep, (reg.doc.get("taxonomy") or {}).get("blocker_categories"), path=path)

    def of(self, section):
        """[(namespace, entry)] of one section, the most general first (global, insurer-wide, this script), then by id: a more specific entry is applied later and wins."""
        def rank(item):
            namespace, e = item
            return ((0 if namespace == "*" else 1) + (1 if e["scope"]["script"] else 0), e["id"])
        return sorted(((ns, e) for sec, ns, e in self._entries if sec == section), key=rank)

    def aliases(self):
        """{"rto": {name in the grid: master group}, "makes": {...}} - the form of GRID_ALIASES_FILE. Only plain mappings: one with a column, product or sub-product scope
        has no place in that file and is counted in .left_out instead of being applied wider than the person approved."""
        out, self.left_out = {"rto": {}, "makes": {}}, 0
        for _, e in self.of("aliases"):
            d = e["data"]
            if d.get("action") != "map" or d.get("name_kind") not in out:
                continue
            if d.get("column") or d.get("products") or d.get("sub_products"):
                self.left_out += 1
                continue
            out[d["name_kind"]][d["from"]] = d["to"]
        return out

    def resolved_notes(self):
        """[note text] - the form of GRID_STANDING_NOTES_FILE: what the person explained ('explain') or said needs no action ('ignore'); the converters never flag these again."""
        out, seen = [], set()
        for _, e in self.of("standing_notes"):
            d = e["data"]
            if d.get("action") in ("ignore", "explain") and d["text"] not in seen:
                seen.add(d["text"])
                out.append(d["text"])
        return out

    def blocker_rules(self):
        """[(order, id, category, regex, namespace)] of the approved blocker patterns, first match wins (the order of the old blockers file); case ignored, searched."""
        out = []
        for ns, e in self.of("wording_rules"):
            d = e["data"]
            if d.get("kind") == "blocker_pattern":
                out.append((d["order"], e["id"], d["category"], re.compile(d["pattern"], re.I), ns))
        return sorted(out, key=lambda t: (t[0], t[1]))

    def rulings(self):
        """[(id, regex, ruling, resolver, date, namespace)] of the approved rulings (a decision on a whole family of notes)."""
        out = []
        for ns, e in self.of("standing_notes"):
            d = e["data"]
            if d.get("action") == "ruling":
                out.append((e["id"], re.compile(d["pattern"], re.I), d["ruling"], d["resolver"], d["date"], ns))
        return out

    def lookup(self, section, key):
        """The approved entry of this converter's scope with this key, the most specific one, or None: the call for a decision point that has no channel yet."""
        found = [e for _, e in self.of(section) if e["key"] == key]
        return found[-1] if found else None

    def summary(self):
        counts = {}
        for section, _, _ in self._entries:
            counts[section] = counts.get(section, 0) + 1
        return counts

    def feeds(self):
        """{channel: data} for the channels this registry has something for; empty when there is nothing to apply."""
        feed = {}
        aliases = self.aliases()
        if aliases["rto"] or aliases["makes"]:
            feed[ALIAS_CHANNEL] = aliases
        notes = self.resolved_notes()
        if notes:
            feed[NOTES_CHANNEL] = notes
        return feed


def attach(ns, insurer, script, env=None):
    """Wrap the converter's _env_json (in `ns`, its globals()) so that an unset channel falls back to the registry. Returns the Rules; ns is left untouched
    when there is nothing to apply (off, no file, empty, nothing approved for this converter)."""
    rules = Rules.load(insurer, script, env)
    feed = rules.feeds()
    if not feed and not rules.problem:
        return rules
    original = ns["_env_json"]

    def _env_json(name, default):
        if name not in CHANNELS or os.environ.get(name):          # another file, or the channel the caller set (the web app): its file wins
            return original(name, default)
        if rules.problem:
            warning = "the rule registry was not applied (" + rules.problem + ")"
            warnings = ns.get("RUN_WARNINGS")
            if isinstance(warnings, list) and warning not in warnings:
                warnings.append(warning)
            return original(name, default)
        return copy.deepcopy(feed[name]) if name in feed else original(name, default)

    _env_json.__wrapped__ = original
    ns["_env_json"] = _env_json
    return rules
