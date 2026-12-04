# Playbook alignment, insurer by insurer (1 Dec 2026)

**No converter was changed.** Measured on the 12 uploads verified on 30 Nov, with today's upload check (the IRDA rules included). Hidden content was measured by converting each grid twice in a disposable copy, as it is and with hidden sheets, rows and columns emptied.

| Upload | Routing differences | Age bands | Make names not in the master | Hidden content | Declined as 0% rows | Needs |
|---|---|---|---|---|---|---|
| Liberty (September) | none | follows the `>` rule and your limits | none | none in this grid | writes them | the 43.5T flag removal (Stage 0b) |
| Magma (October) | none: its OD rows are the IRDA base, or the base less the CPA note | none flagged | none | 1 sheet and 1 column: **no card depends on them** | writes them | the CPA cut is a fixed number in the code |
| Royal Sundaram GCV (22 Oct) | none | none flagged | none | none | writes them | the North discount rules (skipped) |
| Royal Sundaram Private Car | none | none flagged | none | 1 sheet, already skipped | writes them | question 8: exact decimals (7 grid cells) |
| United India (October) | 62 rows | none flagged | none | a PDF | leaves out rows that exist only through a missing annexure | questions 4, 5 |
| Shriram broker (November) | 55 rows (50 are "OD + TP" cells) | 27 overlaps to judge | 15 rows: "new mapping" warning | none | writes none; leaves out declined RTOs and car or taxi EV rows | questions 4, 5 |
| Shriram two-wheeler (October) | 3 rows | none flagged | 214 rows: "new mapping" warning | none | writes them | question 4 |
| Go Digit (November) | 564 rows (two-wheeler 1+5 on OD) | 2 overlaps | 192 | 17 columns: **no card depends on them** | writes them | question 4; its 18 Nov work is still unapproved |
| SBI (November) | none | none flagged | 6,820 (a group you confirmed, and the MB Class rows) | 1 sheet and 2 columns: **no card depends on them** | writes them | a newer make master |
| IndusInd (November) | none | none flagged | 730 | 1 row: **no card depends on it** (the converter reads it on purpose and warns) | writes them | a newer make master |
| ICICI, commercial vehicle (not touched) | none | 40 gaps, 10 overlaps | 10 | not measured | writes them | question 6; its own session |
| ICICI, car and two-wheeler (not touched) | none | none flagged | none | 28 hidden rows in the car grid, not measured | writes them | its own session |

`min < max` holds in every upload, and no upload row carries a combined value. The age-band check now judges each segment's ages across its discount bands; its earlier Go Digit "gaps" were the check's own error.

## What can move, in order

1. **First, the make / model master API work** (uncommitted in every converter) should be committed, so a playbook change does not mix with it.
2. **Hidden content** for Magma, SBI, Go Digit and IndusInd changes no card today. It needs a small converter change each; for IndusInd it reverses the choice to read hidden rows.
3. **Shriram** (the pilot) after your answers to questions 4 and 5, each with its row differences first.
4. The rest, insurer by insurer, as questions 6, 8 and 9 are answered.
