"""RETIRED (5 Dec 2026): there is nothing left to sync.

The shared block (the question layer, the cell readers, ManualReview, the CSV writer, the masters ...) lives ONCE, in grid_core/engine.py, and every converter installs it
with `grid_core.install(globals(), ...)` (Phase 2 of PLAN_90_AUTOMATION.md). Edit grid_core/engine.py and run check_regressions.py: no converter carries a copy to refresh, and
check_regressions.py fails when one carries a private copy of the block again.

This file stays only so that an old habit, a document or a chat that still says `python sync_shared.py ...` gets this answer. It changes no file.
"""
import sys

print(__doc__.strip())
sys.exit(0)
