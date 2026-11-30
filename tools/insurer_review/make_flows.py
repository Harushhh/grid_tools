"""Writes the nine per-insurer review flows: .claude/workflows/<insurer>-review.js.  Each is a thin wrapper that hands its insurer's name to the shared engine (insurer-review-engine.js); everything
insurer-specific lives in the insurer's profile (tools/insurer_review/profiles/<insurer>.json), its skill and its playbook, so there is one place to keep true.

    python tools/insurer_review/make_flows.py           write the wrappers
    python tools/insurer_review/make_flows.py --check   say whether the files on disk are what the profiles give

Run a flow with the Workflow tool:  Workflow({name: "godigit-review", args: {mode: "audit", verified: "...csv", generated: "...csv", inputs: {grid: "...xlsx"}, from_date: "01/11/2026", to_date: "31/03/2030"}})
or with the slash command  /review-insurer godigit <verified.csv> <generated.csv> <grid>."""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import profile_schema as ps  # noqa: E402

ROOT = ps.ROOT
FLOWS = os.path.join(ROOT, ".claude", "workflows")


def wrapper(profile):
    key = profile["insurer"]
    scripts = [s["file"] for s in profile["scripts"]]
    many = len(scripts) > 1
    inputs = "; ".join(f"{s['file']}: " + ", ".join(i["name"] for i in s["inputs"]) for s in profile["scripts"])
    desc = (f"{profile['display_name']}: compare the generated CSV with your manually verified CSV, find where {'the converters fell' if many else 'the converter fell'} short, fix {'them' if many else 'it'} by rules, "
            f"sync the skill and playbook, and verify")
    return "\n".join([
        "export const meta = {",
        f"  name: '{key}-review',",
        f"  description: {json.dumps(desc)},",
        f"  whenToUse: {json.dumps('You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of ' + profile['display_name'])},",
        "}",
        "",
        f"// {profile['display_name']}: scripts {', '.join(scripts)}.  Inputs by name ({inputs}).",
        f"// Everything specific to this insurer is in tools/insurer_review/profiles/{key}.json, {profile['skill']} and {profile['playbook_md']}.",
        "// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...)." + ("  Give args.script: this insurer has two scripts." if many else ""),
        f"return await workflow('insurer-review-engine', Object.assign({{}}, args || {{}}, {{ insurer: '{key}' }}))",
        "",
    ])


def main(argv):
    if any(a in ("-h", "--help") for a in argv):
        print(__doc__)
        return 0
    unknown = [a for a in argv if a != "--check"]
    if unknown:                                         # like make_profiles.py: anything but --check used to write every flow
        print(f"unknown option(s) {' '.join(unknown)}: run with no option to write the flows, or --check to compare them. Nothing was written.", file=sys.stderr)
        return 2
    os.makedirs(FLOWS, exist_ok=True)
    stale = 0
    for key in ps.INSURERS:
        with open(os.path.join(ps.PROFILES, key + ".json"), encoding="utf-8") as fh:
            text = wrapper(json.load(fh))
        path = os.path.join(FLOWS, key + "-review.js")
        if "--check" in argv:
            same = os.path.exists(path) and open(path, encoding="utf-8").read() == text
            print(("ok     " if same else "STALE  ") + os.path.relpath(path, ROOT))
            stale += not same
        else:
            with open(path, "w", encoding="utf-8", newline="\n") as fh:
                fh.write(text)
            print("written", os.path.relpath(path, ROOT))
    return 1 if stale else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
