# Master grid-converter playbook

**Status:** given by you on 30 Nov 2026 as the target for every insurer; two rules added the same day. The Stage 0 tools check uploads and grids against it (`tools\preflight\`). **No converter has been changed to follow it yet**: each rule is switched on insurer by insurer, with its row differences shown to you first.

**Goal:** the converter pipeline and the local AI edge-case agent think and operate like your manual conversion workflow, targeting 95%+ clean automation, with the remaining 5% staged for quick review.

**Scope:** all insurers. Label and text driven only: no cell references. Model use is local and offline in every automated script, batch run and the web app; interactive Claude Code sessions are permitted (your decisions of 25 and 30 Nov).

## Rules

- **Month-over-Month Pre-Flight Diff:** Before converting a new monthly file, diff it against last month's raw Excel to flag any new/changed make/model conditions, new/edited footnotes/remarks, and any changes to RTO cluster mappings.
- **Excel Reading Rules:** Ignore hidden sheets, hidden rows, and hidden columns completely. Ignore cell colours/highlights by default (unless an explicitly approved insurer playbook specifies one). Determine footnote scope strictly from what the note text explicitly states.
- **Blanks / Zeroes / Special Text:** Upload blanks, `NA`, `Declined`, `Restricted`, `0%`, and `Nil` as active `0%` payout rows (never drop). Route special text (`CC`, `On Approval`, `Special Grid`, etc.) to the Review Sheet so the AI agent reads any linked lists/footnotes and drafts upload-ready CSV rows.
- **Rate Column Routing (`Net` / `OD` / `TP`):**
  - `sub_product == 1+5` -> `Net`
  - `sub_product == STP` -> `TP`
  - `sub_product == SAOD` -> `OD`
  - `sub_product == 1+1` -> `OD` if `product == Private Car`, else `Net`
  - `sub_product == 1+3` -> `OD` if `product == Private Car`, else `Net`
- **IRDA Payout Override:** Whenever a row or grid specifies an **IRDA payout**, always write it under **`OD` at `15%`** (overriding the general `sub_product` `Net`/`OD`/`TP` routing table). This matches Magma's current behaviour.
  - **Note modifiers apply on top of the base (your answer, 30 Nov):** IRDA base is always 15% on OD, and Magma has an explicit sheet note deducting `-2%` when `CPA = Yes` (`15% - 2% = 13%`). It is a standard note modifier on top of the 15% base, not an exception to the rule.
- **Conflicts & Math:** If two rules conflict, always choose the **lower rate**. Floor all payout rates at `0%` (never negative). Keep **exact decimals** (no rounding).
- **Exclusions & Splitting:** For `"All except X"` clauses, match an existing exclusion group in `make_model_master` first; otherwise subtract excluded items into a comma-separated list or tag exact exclusions clearly in the review sheet. Always split combined cell values (`Petrol / CNG`, `1+1 & SAOD`, etc.) into separate rows.
- **Context-Aware Age Bands:** Defaults: `New` = `0-1`, `Old` = `1-99`, `All Ages` = `0-99`. Always resolve an RTO/segment's full age set together using `.01` boundaries so bands are contiguous without overlap (e.g., `New=10%`, `Upto 5=20%`, `>5 yrs=45%` -> `0-1 @ 10%`, `1-5.01 @ 20%`, `5.01-99 @ 45%`).
- **Strict `>` Symbol Age-Band Rule:** Whenever an insurer explicitly uses the **`>` symbol** (such as Liberty's `New`, `>1 to 5`, `>5 to 10`, `>10`), shift every `>X` boundary by `+.01` (`0–1.01`, `1.01–5.01`, `5.01–10.01`, `10.01–99`). Standard `New` / `Upto X` ranges without `>` keep `0–1` and `1–5.01`.
  - **Liberty's oldest bands (your answer, 30 Nov):** keep the existing upper age limits (`15.01`, `20.01`, `25.01`) as they are today rather than changing them to `99`.
- **Hard Pre-Upload Sanity Checks:** Enforce `min < max` on all range fields (`age_min < age_max`, `cc_min < cc_max`, etc.) and verify every `make_group` exists verbatim in `make_model_master`.
- **Review Sheet Audit Columns:** Every AI-drafted row in the `"AI readings"` review sheet must include `raw_note_text`, `confidence_and_reason`, and `exact_rule_applied` alongside the upload CSV columns.

## Open points

Each stays as the converters write it today until you answer. The open questions are numbered in `reviews\AI_RESOLVER_PROPOSAL_20261130.md`.
