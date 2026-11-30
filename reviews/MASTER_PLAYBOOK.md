# Master grid-converter playbook

**Status:** given by you on 30 Nov 2026 as the target for every insurer. **Not implemented yet.** No converter follows a new rule from this file until you approve the plan in [AI_RESOLVER_PROPOSAL_20261130.md](AI_RESOLVER_PROPOSAL_20261130.md), which also numbers the places where these rules differ from what the converters and your accepted uploads do today.

**Goal:** the converter pipeline and the local AI edge-case agent think and operate like your manual conversion workflow, targeting 95%+ clean automation, with the remaining 5% staged for quick review.

**Scope:** all insurers. Label and text driven only: no cell references.

## Rules (your wording)

- **Month-over-Month Pre-Flight Diff:** Before converting a new monthly file, diff it against last month's raw Excel to flag any new/changed make/model conditions, new/edited footnotes/remarks, and any changes to RTO cluster mappings.
- **Excel Reading Rules:** Ignore hidden sheets, hidden rows, and hidden columns completely. Ignore cell colours/highlights by default (unless an explicitly approved insurer playbook specifies one). Determine footnote scope strictly from what the note text explicitly states.
- **Blanks / Zeroes / Special Text:** Upload blanks, `NA`, `Declined`, `Restricted`, `0%`, and `Nil` as active `0%` payout rows (never drop). Route special text (`CC`, `On Approval`, `Special Grid`, etc.) to the Review Sheet so the AI agent reads any linked lists/footnotes and drafts upload-ready CSV rows.
- **Rate Column Routing (`Net` / `OD` / `TP`):**
  - `sub_product == 1+5` -> `Net`
  - `sub_product == STP` -> `TP`
  - `sub_product == SAOD` -> `OD`
  - `sub_product == 1+1` -> `OD` if `product == Private Car`, else `Net`
  - `sub_product == 1+3` -> `OD` if `product == Private Car`, else `Net`
- **Conflicts & Math:** If two rules conflict, always choose the **lower rate**. Floor all payout rates at `0%` (never negative). Keep **exact decimals** (no rounding).
- **Exclusions & Splitting:** For `"All except X"` clauses, match an existing exclusion group in `make_model_master` first; otherwise subtract excluded items into a comma-separated list or tag exact exclusions clearly in the review sheet. Always split combined cell values (`Petrol / CNG`, `1+1 & SAOD`, etc.) into separate rows.
- **Context-Aware Age Bands:** Defaults: `New` = `0-1`, `Old` = `1-99`, `All Ages` = `0-99`. Always resolve an RTO/segment's full age set together using `.01` boundaries so bands are contiguous without overlap (e.g., `New=10%`, `Upto 5=20%`, `>5 yrs=45%` -> `0-1 @ 10%`, `1-5.01 @ 20%`, `5.01-99 @ 45%`).
- **Hard Pre-Upload Sanity Checks:** Enforce `min < max` on all range fields (`age_min < age_max`, `cc_min < cc_max`, etc.) and verify every `make_group` exists verbatim in `make_model_master`.
- **Review Sheet Audit Columns:** Every AI-drafted row in the `"AI readings"` review sheet must include `raw_note_text`, `confidence_and_reason`, and `exact_rule_applied` alongside the upload CSV columns.
