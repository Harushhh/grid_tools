"""Copy the shared question / safeguard block into the converters that still carry a private copy of it.

    python sync_shared.py grid_core/engine.py          # the normal way: the block lives ONCE, in grid_core/engine.py
    python sync_shared.py liberty_grid_to_config.py    # the older way: edit the copy in ONE script that still carries it; the engine and the others follow

The block (Asker, the cell reader, ManualReview, the CSV writer, the masters ...) is grid_core/engine.py since Phase 2 of PLAN_90_AUTOMATION.md. A converter that installs it
(`grid_core.install(globals(), ...)`) carries no copy: it is skipped here and cannot be the source. A converter that does not yet carries the same text between its
'# %% --- QUESTIONS' and '# %% --- READING THE ...' headings; check_regressions.py fails when such a copy differs from the others or from grid_core/engine.py.
"""
import glob
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CORE = os.path.join(HERE, "grid_core", "engine.py")
BLOCK = re.compile(r"^# %% -+ QUESTIONS\n.*?(?=^# %% -+ READING THE )", re.S | re.M)
CORE_BLOCK = re.compile(r"^# %% -+ QUESTIONS\n.*", re.S | re.M)          # in the engine the block runs to the end of the file
INSTALL = re.compile(r"^grid_core\.install\(globals\(\)", re.M)


def read(path):
    with open(path, encoding="utf-8") as fh:
        return fh.read()


def write(path, text):
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    source = os.path.abspath(os.path.join(HERE, sys.argv[1]))
    from_core = os.path.exists(CORE) and os.path.samefile(source, CORE)
    text = read(source)
    if from_core:
        found = CORE_BLOCK.search(text)
    else:
        if INSTALL.search(text):
            sys.exit(f"{sys.argv[1]} installs grid_core and carries no copy of the block: edit grid_core/engine.py, then run  python sync_shared.py grid_core/engine.py")
        found = BLOCK.search(text)
    if not found:
        sys.exit(f"no shared block found in {sys.argv[1]}")
    block = found.group(0)
    if not from_core and os.path.exists(CORE):                            # keep the engine equal to the copy that was edited
        core = read(CORE)
        new_core, n = CORE_BLOCK.subn(lambda m: block, core, count=1)
        if n == 1 and new_core != core:
            write(CORE, new_core)
            print("updated grid_core/engine.py")
    for path in sorted(glob.glob(os.path.join(HERE, "*_to_config.py"))):
        if os.path.samefile(path, source):
            continue
        target = read(path)
        if INSTALL.search(target):
            print(f"skipped {os.path.basename(path)}: it installs grid_core and carries no copy")
            continue
        new, n = BLOCK.subn(lambda m: block, target, count=1)
        if n != 1:
            print(f"SKIPPED {os.path.basename(path)}: no shared block found")
            continue
        if new != target:
            write(path, new)
            print(f"updated {os.path.basename(path)}")
        else:
            print(f"already identical: {os.path.basename(path)}")


if __name__ == "__main__":
    main()
