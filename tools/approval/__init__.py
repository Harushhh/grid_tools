"""The monthly run and its approval queue (PLAN_90_AUTOMATION.md, Phase 4).  See README.md in this folder.

    config.py    where things are, and which converters there are
    runstore.py  one run = one folder under runs\\ (never inside output\\)
    ledger.py    what has already been decided: the rule registry, the web app's memory, this month's choices
    items.py     what waits for a decision, built from a conversion, the registry and a testers' review
    decide.py    the person's four actions - the only code here that writes the rule registry
    board.py     the queue: every item with its status, the biggest first
    api.py       the same, as JSON on stdin / stdout for the web app

Nothing here changes a converter or grid_core, reads a rate, or lets a model decide anything.
"""
