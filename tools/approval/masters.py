"""The portal's group names, read by the converters' own code: grid_core's engine run on its own (no registry hook), so the API reader, the workbook reader and the name
comparison are exactly a converter's.  Make / model groups come from the portal's API when it answers (its settings are in .env, which this never prints), else from the exported
workbook; RTO groups come from the workbook (the portal has no RTO API).  GRID_MASTER_SOURCE=excel or GRID_MASTER_DIR keeps it to the workbooks (the tests).  Reads only."""
import datetime
import difflib
import math
import os
import re
import sys
import time
import traceback

from . import config

_ENGINE = None


def engine():
    """grid_core's engine in a namespace of its own; its MASTER_DIR and .env are those of this folder"""
    global _ENGINE
    if _ENGINE is None:
        import numpy as np
        import pandas as pd
        if config.ROOT not in sys.path:
            sys.path.insert(0, config.ROOT)
        import grid_core
        ns = {name: None for name in grid_core.HOST_NAMES}
        ns.update(__name__="grid_core_names", __file__=os.path.join(config.ROOT, "run_month.py"), EXCEL_EXTS=(".xlsx", ".xlsm", ".xlsb", ".xls"), IN_COLAB=False,
                  KEY_COLUMNS=[], OUTPUT_FOLDER="output", difflib=difflib, dt=datetime, math=math, np=np, os=os, pd=pd, re=re, sys=sys, time=time, traceback=traceback)
        grid_core.install(ns)
        _ENGINE = ns
    return _ENGINE


def use_api(env=None):
    env = os.environ if env is None else env
    return not str(env.get("GRID_MASTER_DIR", "")).strip() and str(env.get("GRID_MASTER_SOURCE", "")).strip().lower() != "excel"


def load(kind, live=True, ns=None):
    """({group name: entries}, where it came from) of one master ('rto' or 'makes'); ApprovalError when neither source can be read"""
    ns = ns or engine()
    why = ""
    if kind == "makes" and live and use_api():
        try:
            url, key = ns["_api_settings"]()
            return ns["_makes_from_api"](url, key), {"source": "api", "file": "the portal's make / model API", "modified": config.today()}
        except ns["GridError"] as e:
            why = str(e)
    folder = os.environ.get("GRID_MASTER_DIR") or ns["MASTER_DIR"]
    path = ns["_find_master"](folder, ("rto", "master") if kind == "rto" else ("make", "model", "master"))
    if not path:
        raise config.ApprovalError(f"no {'RTO' if kind == 'rto' else 'make / model'} master workbook in {folder}" + (f", and {why}" if why else ""))
    where = {"source": "excel", "file": os.path.basename(path), "modified": datetime.date.fromtimestamp(os.path.getmtime(path)).isoformat()}
    if why:
        where["api_unavailable"] = why
    return ns["_read_master"](path), where


class Names:
    """the master names, each list loaded once when first asked"""

    def __init__(self, live=True):
        self.live, self._loaded = live, {}

    def groups(self, kind):
        if kind not in self._loaded:
            self._loaded[kind] = load(kind, self.live)
        return self._loaded[kind]

    def missing(self, kind, value):
        """the parts of a comma list that are not groups, each with the master's spelling when only capitals or a stray '_' or space differ"""
        groups, _ = self.groups(kind)
        loose = {str(g).strip(" _").lower(): g for g in groups}
        out = []
        for part in [p.strip() for p in str(value or "").split(",") if p.strip()]:
            if part not in groups:
                out.append((part, loose.get(part.strip(" _").lower())))
        return out

    def require(self, kind, value):
        """a person's mapping target: every part must be a group of the master, spelled as the master spells it"""
        if not str(value or "").strip().strip(","):
            raise config.ApprovalError("give the group of the master this name stands for")
        bad = self.missing(kind, value)
        if bad:
            part, near = bad[0]
            _, where = self.groups(kind)
            raise config.ApprovalError(f"'{part}' is not a group of the master ({where['file']})" + (f": the master spells it '{near}'" if near else "") + "; a name is never guessed")

    def known(self, column, value):
        """the question tools\\feedback asks before a rename"""
        kind = "rto" if column == "new_rto_list" else "makes"
        return bool(str(value or "").strip()) and not self.missing(kind, value)

    def near(self, kind, name, n=5):
        try:
            groups, _ = self.groups(kind)
        except config.ApprovalError:
            return []
        return difflib.get_close_matches(str(name), [str(g) for g in groups], n=n, cutoff=0.6)
