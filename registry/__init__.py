"""The unified rule registry (Phase 1 of PLAN_90_AUTOMATION.md): see registry.py, migrate_legacy.py and README.md."""
from .registry import (APPROVERS, DEFAULT_PATH, GLOBAL, INSURERS, SCHEMA, SECTIONS, STATUSES, STORES, Conflict, InvalidEntry, Registry, RegistryError,
                       data_problems, dumps, empty_doc, entry_problems, fold_key, fold_name, fold_note, identity, keep_key, make_id, note_key, validate)

__all__ = ["APPROVERS", "DEFAULT_PATH", "GLOBAL", "INSURERS", "SCHEMA", "SECTIONS", "STATUSES", "STORES", "Conflict", "InvalidEntry", "Registry",
           "RegistryError", "data_problems", "dumps", "empty_doc", "entry_problems", "fold_key", "fold_name", "fold_note", "identity", "keep_key",
           "make_id", "note_key", "validate"]
