# Lessons learned

Read this before changing any script. Add a short entry after every fix (newest first): what the grid did, what
broke, what the fix is, and the test that now covers it. The point is that the same surprise is never debugged twice.

## How these entries are written
`YYYY-MM  insurer  - symptom`  then **Cause**, **Fix**, **Covered by**.

---

## 2026-12  All eleven converters  - The shared block was pasted into every converter, so each change to it was an 11-file edit
**Cause:** The question layer, the cell readers, ManualReview, the CSV writer and the masters (1,747 lines) were copied into all 11 converters and kept equal by sync_shared.py (retired 5 Dec 2026). The block is five parts that call each other in both directions and share module state, and the tests patch nine of its names on the converter modules, so importing it as an ordinary module would have stopped every patch and every script override from reaching its functions, without an error.
**Fix:** (5 Dec 2026, the user's design: Go Digit, ICICI and Shriram broker first, the other eight after the pilot was approved, the same day) grid_core/engine.py holds the block verbatim; grid_core.install(globals(), insurer, script) compiles it under its real file path and executes it in the converter's OWN namespace, so the names, the per-module run state, the script overrides (RTO_NAMES, MAKE_DEFINITIONS, a global write in a script function) and the test patches behave as when it was pasted. Traps met: the first string of an executed file replaces the converter's __doc__ (the engine starts with comments only); python -I leaves the script's folder off the module path (each converter puts its own folder first, and install refuses a converter and a grid_core from different folders); a converter's future flags do not reach code compiled with dont_inherit (none uses one, a test says so); a name the engine needs from the converter (Magma's EXCEL_EXTS) defined only BELOW the install call makes install refuse the converter (the one literal moved into the settings above it); building the stanza with the % operator swallowed one % of the '# %%' cell-marker heading in the first three converters (the roll-out tool now uses str.replace and tests/grid_core_tests.py compares the 11 stanzas); the stanza's first line read __file__ bare while the engine and install() guard every use of it, so a converter pasted into a notebook cell died with a NameError before install (found while verifying the roll-out, fixed in all 11 the same day; a test runs the stanza under python -I -c, which has no __file__); the Dockerfile and a web app test that read the converters' text had to follow. check_regressions.py (check_structure) now demands that every converter installs grid_core and carries no copy; sync_shared.py is a retired stub.
**Covered by:** tests/grid_core_tests.py (174 checks, all 11 converters); check_regressions.py: all 26 regression outputs byte-identical to the baseline copies; mutation runs of the guards
**Rule:** Edit the shared block once, in grid_core/engine.py (nothing to sync); never give the engine a docstring or a first-line string; a new converter takes the install stanza of an existing one, defines the names the engine needs ABOVE it, and gets its row in CONVERTERS in tests/grid_core_tests.py.

## 2026-12  Shriram  - Zero-dep wording was read one spelling at a time, and 'with ZD' / 'with and without' were silently misread
**Cause:** The broker rules knew 'nil dep' and 'zero dep' only: 'With ZD' lost its 2-letter word without a flag (zero dep dropped), 'with and without nil dep' was read as without only (the words 'with' and 'and' are ignored), and 'SMP add-on' with a hyphen was not the SMP T&C. Other converters refused or flagged the wordings (safe) but each kept its own spelling list.
**Fix:** One vocabulary in the shared block (zd_plain, ZD_BOTH_RX, split_zd_both, SHORT_RULE_WORDS): ZD / Zero Dep / Zero Depth / Zero Depreciation / Nil Dep / Nil Depth are one thing, NZD and w/o = without, 'with and without' = a YES row and a NO row (STP NA). Shriram, IndusInd, ICICI, Go Digit, SBI and Royal Sundaram readers call it.
**Covered by:** tests/zd_rule_tests.py (85 checks: the vocabulary against all 11 scripts, each reader, the user's SMP example through build); 22 of 26 regression outputs byte-identical
**Rule:** A reader never keeps its own spelling list for zero dep; a short note about it is never dropped as a label; both = two rows.

## 2026-12  Shriram  - A higher discount slab was written from 0 over a lower slab it could meet
**Cause:** Slabs chain only between rows with an identical key; an add-on slab over bases split by weight band, make group, NCB or nil dep starts at 0, so one policy matches two payouts. The person set some such floors by hand, not alike for rows that read alike.
**Fix:** (1 Dec 2026) open_slabs flagged those rows 'Discount floor not set'; (2 Dec 2026) the user gave the rule - a slab that overlaps a lower slab of its segment starts at the HIGHEST lower limit (their example: 'GCCV LCV up to 3500' at 90% over sub-slabs of 80 and 75 = 80 to 90) - and `set_discount_floors` sets it, listed in the review sheet 'Discount floors set'. Rows are compared per RTO name (their own column), never per state alone: Bangalore / other than Bangalore and Chennai / other than Chennai are other areas, and rows of other makes never collide.
**Covered by:** tests/shriram_tests.py (NCB, add-on, other make group, other weight band, nil dep, STP, the user's Punjab example, November grid); the four broker regression cases moved on tariff_min of the 27 floor rows only and were re-blessed on 2 Dec 2026 (the user's yes)
**Rule:** Where two discount slabs collide, the higher one starts at the highest lower limit; where it cannot be told which rows collide (another make, another area) nothing is set.

## 2026-12  Shriram  - A misspelt state dropped its rows on the raw grid
**Cause:** STATE_AREAS knew 'KERELA' but not 'HIMANCHAL PRADESH' or 'ASSAM' alone; those rate rows were left out with only a warning. The person's working copy hid it: a row with a working RTO name is converted whatever its state says.
**Fix:** STATE_SPELLINGS reads the misspelt state as the state (said in a warning, before any rule compares rows of a state); ASSAM added to STATE_AREAS.
**Covered by:** tests/shriram_tests.py (spelling, ASSAM, November grid warning); on the raw November grid 30 more rows equal the person's export, none lost
**Rule:** A spelling of a state seen in a grid is added as an explicit alias and said in a warning, never matched loosely; check the raw grid as well as the working copy.

## 2026-11  icici  - A grid note on the standing list hid a rate-band rule
**Cause:** The Two-Wheeler note on the maximum scooter discount sat in STANDING_NOTES (no action); the user applied it by hand as the discount band of every scooter own-damage row.
**Fix:** apply_scooter_discount reads the cap from the note; a changed cap follows the number, extra words keep it flagged; STANDING_WHY now holds the reason for every standing note with a number or a limit.
**Covered by:** tests/icici_tests.py (scooter cap, STANDING_WHY barrier)
**Rule:** A standing (no action) entry holding a number or a limit needs a written reason; test the standing list against the person's corrections in every review.

## 2026-11  sbi  - The web advisor's name rule: only the same name written differently is applied
**Cause:** autopilot compared only the sorted numbers of the missing and the suggested name, so a dropped word, a changed sign (above / below) or another order passed; a saved answer was replayed unchecked
**Fix:** webapp autopilot: words, numbers and signs must match in order (capitals and separators may differ); a run drops an advisor answer that fails this and asks about the name again
**Covered by:** webapp/test/autopilot.test.js: the Supro swap and five other lookalikes stay open, two respellings apply, a saved swap is not replayed
**Rule:** An answer applied without a person must match on everything but spelling; list what may differ, never what must, and check saved answers again

## 2026-11  sbi  - The web app advisor mapped the Supro group back to the old group in a real run
**Cause:** autopilot name rule compares only the numbers of the missing and suggested names; auto-apply was on
**Fix:** kept_name rule for the new group (comes before any suggestion); the name rule itself was fixed the same day (the entry above)
**Covered by:** webapp/test/keep_flagged.test.js and keep_flagged.e2e.test.js; a rehearsal run with the saved memory ends done with the Supro groups kept
**Rule:** A name the master lacks stays flagged: never accept a lookalike on numbers alone

## 2026-11  sbi  - The user applied two SBI notes by hand: Mahindra Supro make groups and tractor RTO declines
**Cause:** The Supro sentence was a standing note and the tractor 'Decline Rto's' line was only flagged; a short note beside a long product label would also have been read as the label
**Fix:** read_model_additions and read_rto_declines (whole-sentence readers, applied only when every part is known), the standing entry removed, gone-note warnings, collect_notes keeps a short rule as the note
**Covered by:** tests/sbi_tests.py (125 checks; both rules mutation-tested), the October and November grids compared old against new: only make groups, the 30 MH - Rest tractor cells and remarks move
**Rule:** A text silenced as standing is a claim that nothing needs doing: every review tests it against the corrections

## 2026-11  godigit  - Unattended runs: a pandas-2.2-only argument and a monthly question for the car slab
**Cause:** drop_d_placeholders passed include_groups to GroupBy.apply, which pandas below 2.2 hands to the function (a TypeError); every grid without the '1-3 Lac' volume slab stopped a --no-prompt run at a question the user had answered the same way before; volume_key dropped '<' and '>', so '< 5 Lacs' and '> 5 Lacs' were one slab
**Fix:** the two columns are picked before apply (no include_groups); PC_VOLUME_SLABS preference order plus --pc-slab, an unknown slab is still asked about; volume_key keeps the comparison signs and treats Lacs / Lakh as Lac
**Covered by:** tests/godigit_tests.py (the volume-slab paths a to d and the command-line hand-over); tests/godigit_d_tests.py; the November upload is byte-identical under --no-prompt
**Rule:** an automatic fallback may only follow an order the user set; before matching a label by a squeezed key, check that two different labels cannot squeeze to the same key

## 2026-11  documentation tooling  - Column letter lists written without the word column passed the documentation check
**Cause:** the check only caught letters that followed the word column; three lists and a range of column letters written without it sat in AGENT_CONTEXT.md and the check said the documents were clean
**Fix:** cellref_lint now also catches a range, or three or more letters, that run left to right, unless all are state codes, header words or roman numerals, the whole alphabet, or letters that number jobs, zones, categories and the like; the seven places were rewritten with the sheets' own headings
**Covered by:** tests/insurer_docs_tests.py (108 checks; removing any guard in a copy of the check makes a test fail); skills, insurer-review and IndusInd suites pass

## 2026-11  indusind  - The user's final November CSV: a new taxi make group and 32 payout slips
**Cause:** their corrected export names the other-makes taxi group of a newer make master and writes payout 0 on low-payin diesel taxi rows
**Fix:** asked once each: the group name in MAKE_SETS changed (flagged until the master is refreshed, with how it is made in Make groups to create); the payout rule kept; the case compares with the final CSV
**Covered by:** tests/indusind_tests.py final-CSV section (276 checks), case indusind_nov26

## 2026-11  all  - Documentation named places in a grid by cell address, row number and column letter
**Cause:** Playbooks, failure write-ups and spot-check recipes cited grid positions (column letters, row numbers, cell addresses, column ranges) that the next month's layout moves, so the text went stale and a spot-check recipe pointed at the wrong cell.
**Fix:** Every position was rewritten as labels and rules; each insurer got a dedicated reference file next to its skill; cellref_lint.py finds the forbidden forms in any markdown file of the project.
**Covered by:** tests/insurer_docs_tests.py (94 checks), check_regressions.py (dedicated references + lint), the refusal in learn.py lesson / note / skill
**Rule:** A place in a grid is named by its labels (title words, header chain, row label) and by the rule that finds it, never by an address; a number is checked by labels, not by address.

## 2026-11  indusind  - October 2026 workbook: another layout generation; the November reader exited 0 with 8 of 30 columns read
**Cause:** a top row of group titles made one header name its product twice, the nil dep / fuel / age / deal / Private Car / Kaali Peeli wordings were new, and a refused column only produced a warning
**Fix:** the header grammar merges agreeing product texts and refuses conflicts, reads the new wordings by their words, treats Private Car columns as another product, warns INCOMPLETE first, pairs leftover comparison rows by the card, and uses the workbook's RTO List for did-you-mean hints; November stays byte-identical
**Covered by:** tests/indusind_tests.py October section (272 checks), case indusind_oct26, shift subject indusind_oct

## 2026-11  indusind  - New converter for the IndusInd General (Reliance) TC grid, built header-driven in one pass
**Cause:** the user asked for a script, a dedicated skill and a markdown reference for the Reliance / IndusInd grid, after sending the November workbook and their own export of it; the export is a portal export (11,304 CV rows from 01-11-2026 + 79 Private Car rows of 13-10-2026), its 1,440 rows with two make names carry a trailing space, and its diesel-taxi values of 17 regions are the NEXT grid row's
**Fix:** indusind_grid_to_config.py reads the table by its region header and the merged header chain by the words of each text (segment / leaf / make label, every word used up, a word nobody understands refuses that column), the conditional readings only fire on their wording, the other product sheets go to 'Not written', the text sheets are scoped notes; the user's seven decisions of 20 Nov 2026 are in the skill, INDUSIND_GRID.md and the decision log
**Covered by:** case indusind_nov26 (11,270 of the export's 11,304 CV rows equal; 34 diesel taxi / 157 Indore / 79 earlier Private Car rows listed), tests/indusind_tests.py 158 checks, structure-shift subject indusind (15 operators), the shared-block suites with the script added
**Rule:** a new converter reads headers by their words and refuses what it cannot place (P-66); a note's scope is the product it names, never fewer rows (P-67); the grid wins over the user's export and the differences are listed (decision 25 Oct 2026)

## 2026-11  godigit  - Make / fuel / CPA / cc wordings and whole parts of the workbook were applied nowhere and mentioned nowhere
**Cause:** The CV grid readers mapped a make / body / segment text by a few known words and sent everything else to a default (all makes, all fuels, no CPA, any cc) with no flag: LCV makes (Mahindra and AL, Non Mahindra, TATA Intra), fuels named in a make or body text (All make CNG, Oil Tanker CNG, taxi Diesel / Non diesel/ Electric / All), CPA (with / without CPA, E-Rickshaw), the PCV 3W makes, a taxi cc band written <=1500 without spaces, PCV2W rows written for PCV 3W; settle_duplicates dropped the flags of the rows it dropped; a sheet (2W Grid 5+5) and blocks of columns (the car sheet new-business tables and notes) were not read and not mentioned. The lowest-rate rule hid most of it (772 entries).
**Fix:** read_wordings reads every wording by an exact table (GOODS_MAKE_READINGS, HCV_MAKE_READINGS, PCV23_MAKE_READINGS, TAXI_SEGMENT grammar, cpa_of) and FLAGS the rest; the review workbook gets Wording readings, Unread parts (audit_unread) and Notes read; settle_duplicates merges the flags; PCV2W rows are for PCV 2W only (without ZD = is_zd NO) and give their cluster's PCV3W rows to PCV 3W alone; five make groups the master lacks are listed with their definitions. Then fixed the same day (the user answered 'Yes, fix it' to: should a D stop beating a real rate of another row?): drop_d_placeholders drops a D zero card when another row gives a rate for the same entry at the same or a higher discount cap, or when its own CD1 band overlaps the rate (193 entries in November, October unchanged; review sheet 'D ignored'; tests/godigit_d_tests.py, 17 checks).
**Covered by:** tests/godigit_wording_tests.py (44 checks: every reading, an unknown wording flagged, flags kept through duplicates, the real November workbook: 221 wordings, the five not applied, the unread parts and notes), godigit_cd1_tests.py (828 flagged), godigit_tests.py (158, October against the user upload unchanged); regression godigit_oct26 (rates identical, remarks only) and godigit_nov26 (changed, awaiting the bless).
**Rule:** Nothing about a condition is silent: read it, or flag it on its rows and list it in the review workbook.

## 2026-11  all  - Structure shifts: the harness found 15 silent wrong files and 11 needless stops in the first audit; one new stop broke a standing user rule
**Cause:** Readers trusted a position (a fixed column, a fixed number of title lines, the first blank row, the exact sheet name, the first column that says a field), so a re-laid-out grid either gave a different file in silence (RSA GCV / Private Car, ICICI CV / Private Car / Two-Wheeler / new Two-Wheeler, a copy of a column, United's reworded heading) or stopped for no reason (Magma, Liberty, RSA GCV). My first fix also made a repeated RSA cluster column a stop, which overrode the user's lowest-rate rule of 27 Oct 2026 and crashed rsa_tests / pvtcar_tests; I reverted it.
**Fix:** AGENT_CONTEXT P-61 .. P-64: anchor cell found by its words and read relative to it, a blank row does not end a table, two sheets stop the run, a payin column there twice gives the lowest payin (the user, 12 Nov 2026), names read by their words (Magma slab_of, ICICI tw_oem_key, Liberty sheet_by_columns), United's _is_new_head and 'a table it cannot read stops'. Tests: tests/shiftlib.py + structure_shift_tests.py (13 scripts x 17 operators), united_shift_tests.py, twin_column_tests.py, structure_helpers_tests.py; the Magma / Liberty rename tests now rename a sheet the words cannot resolve and gained cases for the automatic path.
**Covered by:** check_regressions ALL OK (the two Go Digit baselines were blessed by the user on 11 Nov 2026); tests/run_tests.py; tests/structure_shift_tests.py
**Rule:** Before turning a silent behaviour into a stop, grep the tests, the decision log, CLAUDE.md and docs/ for a standing user rule that already covers it (the lowest-rate rule covers a repeated entry); a stop needs the user's say-so when it replaces such a rule.

## 2026-11  godigit  - 100% automation of the Go Digit discount texts and taxi makes (10 Nov 2026)
**Cause:** the November grid carried 73 CD1 wordings, 10 taxi make texts, 2 text-typed cells, notes with a stated scope and 3 new weight bands that no reader knew: 16,690 rows were written for the whole discount range and flagged, i.e. the grid still needed a person every month. The user: 100% automation, zero human intervention, no mistakes.
**Fix:** a grammar for the CD1 text (cd1_read), a grammar for the taxi make column (taxi_make_parts), applied notes with a stated slice (tp_decline_slice), gvw_of / weight_cell, text-typed fractions, the TATA cell without its dash, MISP a standing decision, the staff-bus seat note in 'Not written'; tests/godigit_cd1_tests.py (55 checks). While proving it the closed-range-wins rule (F-50) and the left-out-group-with-payout rule (F-51) changed 17 grid rows (overlap) and 1 grid row (a left-out group) of the accepted November file.
**Covered by:** check_regressions: godigit_oct26 identical in every column except the remarks flags for 53,208 of 53,212 rows (the 4 others are the HR_Bad third-party split, equal to the user's upload); godigit_nov26 16,690 -> 436 flagged, every moved row classified against the accepted file (6,155 whole-range rows replaced, 446 taxi fallback rows, 165 overlap / chain / TW rows); 10 openpyxl spot checks from the raw cells; baselines BLESSED by the user on 11 Nov 2026 ('Yes, bless v2').
**Rule:** Flagging is for what cannot be read, not for what can: new wordings are read by a grammar that refuses what it does not understand (never guesses), and every automatic reading is listed in the review workbook.

## 2026-11  godigit  - November 2026 workbook: every sheet renamed or redesigned - the position readers would have misread three tables without a word
**Cause:** Go Digit sent a 'communication grid' (Nov26_communication_grid.xlsx: 13 sheets, all visible, NOT password-protected; the .xls sent with it was the October workbook again). Every sheet was renamed or redesigned: 'Avg CD2' now sits in front of 'Max CD2' (two-wheeler 1+1, SATP, 1+5, car TP; last month's figures are under 'Avg CD2'), the SATP payout is no longer split by CPA, a new-business block sits to the left of the car sheet with its own Cluster column in another row order, the car volume slabs collapsed to '> 5 Lacs', the car TP table gained a column before its note. The script stopped at 'more than one sheet fits' (name words found nothing, and the header fallback fits the 1+1 and the 1+5 sheet alike) - and behind that stop it would have read 1+5 (Avg as the payout, the Max figure as the formula type), the car TP table (the Avg figure as a 'grid note' on 538 rows) and the car comp / SAOD sheet (the first Cluster column against the second block's rates) without stopping. Two slips of my own on the way: a spot-check script used df.product (a pandas method, not the column), and the first doc-edit command died on shell quoting.
**Fix:** godigit_agency_to_config.py reads by headers (P-56): Spec + find_table (aliases, typo tolerance, forbidden fields, the sheet name only breaks a tie), block_ranges, title_texts / classify_title for the groups, warn_unread, table_missing (stop with expected / found, or write without it on the person's say), choose_payout (two payout columns = one numbered question per run, P-57; the user answered 'Avg CD2' the same day and it became the setting PAYOUT_MEASURE), the volume-slab question, the age-band table checked (P-58), mapping and remarks sheets found by what they say. A SATP payout without the CPA split is one row per entry, is_cpa NA. October is byte-identical, also from the real encrypted .xls.
**Covered by:** tests/godigit_tests.py (158 checks: renamed / shifted / spaced / reversed tables, Max-Avg answers, the slab question, missing tables, the real November workbook with independent openpyxl spot-checks; six put-back mutations of the old behaviour are caught), tests/working_list_tests.py (96), check_regressions ALL OK (godigit_oct26 unchanged; case godigit_nov26 added = the accepted November output)
**Rule:** Never count cells from a header; find a table by what its header row says and a column by its own header. A heading that changes a figure's meaning ('CD2' -> 'Max CD2' + 'Avg CD2') is a question for the user, never a default. A file the user sends as 'this month's' may be last month's: compare its cells with the regression input before deciding which is which.

## 2026-11  icici  - first build from four workbooks: cells that are sentences, the person's own columns, Private Car On OD
**Cause:** New insurer (job C). The CV grid's cells are small sentences (`OLD:10%,NEW:0%`, `TATA|M&M:55%,OTHERS:35%`, `COMP|NEW|NZD:25%`, `CC`) and the user's uploads hold conventions the grid does not state (a zero card per cluster, no row for OTHERS:0%, hand-keyed Council Call rows, 8-decimal Private Car rates, the portal's group names). Three slips on the way: the first Private Car build wrote 1+1 as On Net and a check that summed the rates did not see it; the August / September grids carry the user's own `RTO` column right after the cluster column (`#N/A` cells, fractions) and it was taken for the cluster column; rates were rounded to 2 decimals where the user's upload has 8.
**Fix:** `icici_grid_to_config.py`: a cell grammar + box algebra (P-53), make groups composed from the master (P-54), the unit decided per table (P-55), `pick_cluster_column` (F-45), `PI_TYPE_PC` (F-44), `RATE_DECIMALS = 8`, `WRITE_OTHERS_ZERO = False`, Council Call cells listed in the review workbook; `insurer_vertical` = `ICICI-RB-Offline` on every row (the user, 4 Nov 2026).
**Covered by:** regression `icici_cv_oct26`, `icici_pc_tw_nov26`, `icici_cv_nov26`; `tests/icici_tests.py` (105 checks, nine put-back bugs caught); the four shared-block suites list the script; layout snapshots `icici_*`.
**Rule:** Check a build against the user's upload COLUMN BY COLUMN, never by sums; a column the person added to a grid is not data; run the older months' grids through a new script; a cell the script cannot read is listed with its reason, never guessed.

## 2026-11  shriram  - November upload: the rows the user fixed by hand (302 flagged notes), a nil-dep payout dropped in silence, a cc range read as an RTO code, 52 =#REF! RTO names written as the RTO list
**Cause:** The first November build (6,393 rows, 302 flagged) was corrected by the user in the file and in the portal (rates_export (75).csv). Their edits were: (1) make groups for notes the script had only flagged - 'Bolero Model only' GCV_4W_BOLERO (20 rows), 'Except Bolero Model & New Mahindra' and, because AP has Bolero-only rows, the Mahindra rows of the AP row 'Except New Mahindra' = Mahindra_ex_Bolero, taxi 'swift dzire model excluded / declined for RJ-14' = ..._EX_DZIRE, 'For RJ-14 and for Maruti Suzuki-Swift Dzire' = SWIFT_DZIRE, 'Kaali peeli taxi ambassador model only' = Ambasador (without nil dep), 'EXCLUDING M &M make' = SHRIRAM_PCV_4W_0-7_EX_MAHINDRA_JUNE26, Bihar 'M & M(All CC) & Others makes-Greater than 1500 CC (EXCEPT MARUTI make)' split into Mahindra / others above 1500 cc / OTHER THAN M&M up to 1500 cc, Gujarat cars next to 'Only EECO' = the group without EECO; (2) the T&C 'NCB >=20%' for UP 'NCB Cases 20% and Above'; (3) 'for NIL dep cases payout is 40%' - the script wrote the zero-dep rows at the cell's 42.5 and DROPPED the 40 (the leftover check looked at words, never at numbers); (4) all 302 'Manual Review Required' remarks cleared, 217 of those rows untouched = notes that only describe what changed since last month ('PO redcued by 1%', 'Dic by 5% & PO increased by 7.5%', 'New Addition'); (5) RTO names. Found by the review, not by the user: 'EXCLUDING 1001 CC TO 1500 CC.' was read as 'excluding RTO code 10' and the real condition dropped; 'Except NIL dep cases' was read as WITH nil dep; 'excluded for RJ-14' as 'for RJ-14' (the only RTO); 'SA- OD not allowed' (a space) was not read; 'GCCV 3W EXCEPT E-CART OTHER THAN DIESEL' still wrote Diesel rows (the October upload had none for MP / RJ). The user's grid also had 52 RTO working-list cells holding the formula =#REF! and the script wrote '#REF!' as the RTO list of 305 rows.
**Fix:** Rules (RULES / MAKE_TABLE / CARVE_GROUPS in shriram_broker_grid_to_config.py): every item above is read, with the user's own group names; a row that prices ONE make alone ('Only EECO', 'Bolero Model only') takes that make out of the other rows of the same state, product and sub-product whose band overlaps (Ctx.prepare / alone / carve_pc; said in a warning); the zero-dep payin and the cell's payout become two rows (with / without nil dep; on STP they meet on one entry and the lowest wins); a cc range left out splits the band (split_cc); the remark check flags a LEFTOVER NUMBER as well as leftover words (read_remarks); RTO-code patterns refuse '1001 CC' and '10 years'; notes made only of change words (is_change_note, typos included) are standing; shared block: an Excel error (#REF!, #N/A ...) in the RTO working-list cell is no record (working_value / WORKING_ERRORS, said in the run line) and unknown_notes lets a short two-word text with a decline / exclude / not allowed word through (the SBI 'In PCV 3W EV Decline' case; the 25-character floor stays for labels). Result on the same grid: 6,397 rows, 15 flagged (only the three make groups the 25 Oct master export lacks), against the user's export 54 new / 45 removed / 3 changed (every one explained in the case note).
**Covered by:** tests/shriram_tests.py (199 checks, 20 mutations caught), tests/working_list_tests.py (96), tests/review_tests.py (94); regression case shriram_nov26 (the user's grid with its 52 =#REF! cells + their export) and the re-blessed shriram_oct26 / shriram_sep26 / shriram_sep26_addendum
**Rule:** A number a rule did not use up is a rule nobody read: flag it (words AND numbers). Never read a phrase by its first number or code (1001 CC is not RTO 10). 'Except X' is the opposite of 'X'. An Excel error in a cell the person types is no value. When the user fixes flagged rows by hand, those fixes are the rules for the next month - but ask the master export to be refreshed when they created groups since.

## 2026-11  sbi  - The DL +2% note: from flagged to applied (the user's hand edit became logic)
**Cause:** The note 'additional 2%- DL Registration Vehical 2.5 to 3.5 Segment Only' was flagged from the first build: it names a state and a tonnage, and the build could not know whether 'DL registration' meant the DL codes or the whole DL - NCR cluster. The user then added the 2 points by hand to all 480 GCV 4W 2.5-3.5 t rows of the November upload (the October upload had left them out), which showed what they wanted, and spelled out the scope: only GCV 4W, cc inside 2500.01-3500.01 (any of the three band forms).
**Fix:** sbi_grid_to_config.py: read_uplifts() reads the whole sentence (points, state, tonnage) - a qualifier after it keeps the note unread and flagged; Ctx finds the clusters that hold the state's RTOs and Ctx.uplift() gives the points to the GCV 4W weight bands inside the tonnage, after the CV slab, never to a blank cell; the report's decisions line names the cluster and the other states' RTOs in it; LAST_UPLIFTS warns when the note is gone; a state no cluster holds is warned about and the note stays flagged. November now equals the user's export on those 480 rows; the October case moved on purpose (400 shared rows +2; the other 80 rows of the band are the SATP-above-5-years rows with the 25.01 age cap, which have no key in the October upload) and was re-blessed.
**Covered by:** tests/sbi_tests.py (108 checks, 15 new for this): with and without the note on the same workbook (all 480 band rows +2, nothing else moves), the three band forms, Comp and SATP, one cell read from the workbook, no CV slab, a blank cell, '3%', another wording and a trailing qualifier (flagged, no points), a state no cluster holds, the vanished-note warning, the decisions line, the GCV-only label, the real October grid. Mutation-tested: points switched off fails 5, tonnage ignored fails 2, trailing qualifier accepted fails 1. Regression sbi_oct26 (changed: 648, flagged 9,792).
**Rule:** When the user repeats by hand what a flagged note asked for, turn it into logic - but only after they have said the scope. Read the sentence whole (a qualifier is never dropped), apply it to the rows the sentence names and to nothing else, keep a blank cell blank, and say in the report what was applied and where, including what the unit (a cluster) also contains.

## 2026-11  sbi  - November upload: PCV 3W Electric rows written although the grid declines EV, and a premium slab taken off every two-wheeler payout
**Cause:** (1) The November grid added the note 'In PCV 3W EV Decline'. The only rule about declined fuels was worded for GCV ('Electric declined for all GCV'), so 216 PCV 3W Electric rows were written; and the note was not even flagged, because the shared unknown_notes() ignores any text under 25 characters (it was meant for labels) and this note has 20. (2) 'Pvt Car Slab' and 'CV Slab' are the only slab notes; the first build put the two-wheelers under the Private Car slab by analogy (listed as 'assumed, awaiting the user') and the question itself said 'Private Car / Two-Wheeler', so every two-wheeler payin was 1 point too low (248 rows, 400 more were zero cards).
**Fix:** sbi_grid_to_config.py: read_fuel_declines() - ONE reader for every 'fuel X is declined' note, any product, any fuel, by clause and by full match (P-49) - and Ctx.add leaves a declined fuel out of that product's rows; LAST_FUEL_DECLINES warns when a decline of the last grid is gone; GCV Electric keeps its question (rule_gone). Whole notes that no rule read are flagged from 8 characters (MIN_NOTE_CHARS), the leftover of a note a rule has read still needs 25. Two-wheelers: slab family 'tw' = 0.0, the slab question is about the Private Car grid only, and the run says in its decisions that two-wheelers have no slab. The October regression case moved on purpose: 248 two-wheeler rows +1 (re-blessed with the user's confirmation). After the fix the November output equals the user's corrected export except four things that are theirs (DL +2, MB Class, TW user_id, MISCD MH group).
**Covered by:** tests/sbi_tests.py (93 checks; 14 new): the reader on 10 phrasings it must apply and 8 look-alikes it must refuse, the PCV 3W and taxi builds, the short flagged note, the two-wheeler as printed under every Private Car slab, the question wording, the real October grid (only the 248 TW rows +1). Mutation-tested: re-introducing the TW slab fails 7 checks, ignoring non-GCV declines fails 2, the 25-character floor fails 1. Regression sbi_oct26 (changed: 248).
**Rule:** A deduction or addition applies ONLY to the family a note names; a family no note names is written as the grid prints it - never extend an adjustment by analogy ('TW is like Private Car'). Write a rule for the CONCEPT (a fuel is declined for a product), not for the sentence that carried it last month, and when a restriction is reported missing ask which other products and fuels could say the same and cover them in the same fix. A note that decides which rows exist is never dropped for being short.

## 2026-11  sbi  - First build of the SBI General broker grid (102,604-row answer key)
**Cause:** a new insurer: one wide rate sheet (54 clusters x 111 labelled columns under 5 rows of merged headers), a High-End enabler sheet, an RTO mapping and ~60 text notes - many of them rules ('Pvt Car Slab', 'reduction of 5% on NON NCB', 'lesser by 3% for vehicle age 1-10 Years & Below 1 Year is zero', declined-cluster lists, RTO-level overrides). The user's instruction: everything is text-driven, no cell addresses, SBI changes the layout.
**Fix:** sbi_grid_to_config.py (9th script, shared block unchanged): `RateTable` reads each column's header as a chain of distinct texts (P-46); blocks found by regexes; the text scanner `read_rules` (P-47); the declined-cluster notes cross-checked with the cells (P-48); the premium slab asked every month; the AP 'non doable RTOs' group found by its RTO codes. A prototype that rebuilt the export from my reading of the grid reproduced every block on the first or second try, so the work went into robustness (reworded / missing notes, shifted layout, unknown columns), not into the numbers.
**Covered by:** tests/sbi_tests.py (79 checks, workbooks built from the real grid), the shared-block suites now run against 9 scripts, regression case sbi_oct26 (106,644 rows; against the upload 94,176 keys equal and not one payin / payout differs)
**Traps:** (1) the header levels of a merged header must be counted from the LEAF row or from a de-duplicated chain - counting rows from the top broke the moment the sheet was shifted 3 rows down; (2) `DataFrame.product` is a method, use `df["product"]`; (3) a label cell like 'Tw' is only 2 characters - the notes collector must not drop short labels; (4) `\b` in a normal string literal is a backspace (F-38); (5) the upload's own mapping can differ from the document in places nobody notices (the 2.5-3.5 t SATP age 20.01 vs 25 years, High-End CNG / LPG with Petrol): list every difference, never bend the script to the upload.
**Rule:** Rebuild the answer key from your reading of the grid in a scratch prototype first (one block at a time, diff by category), settle every difference with the user or the document, THEN write the script around header words and note words.

## 2026-10  shriram x2 + godigit  - the RTO working list (user's instruction, 31 Oct 2026)
**Symptom:** "we are facing a lot of issues with creating RTO conditions" - the lookups (master group by content, declined RTOs, UW remarks, Go Digit group names) keep missing what the person means. **Decision:** the person writes the RTO name of each grid row
in a column headed RTO inside the grid; the converters use it strictly, blank = the old lookup, no column = unchanged. **Traps found while building:** (1) Go Digit scopes the `CV Remarks` section notes (staff bus, HCV) by looking for `_HCV_` in the
group name - a typed name loses that scope, so the rows keep a hidden `_grp`; (2) side-by-side blocks: the NEAREST RTO column of block 2 can be the right-edge column of block 1 - a block takes the first column inside its own range; (3) the 1+5 and car TP
tables are read by offset from 'Cluster': a column inserted inside them silently shifts every cell - refused with a warning; (4) the car TP sheet's header row names the right-hand block, not the first block; (5) a corporate bus has two RTO scopes with
different payouts, one name cannot say both; (6) the addendum already carries the person's own RTO / MAKE mapping columns that were always ignored - still ignored. **Covered by:** `tests/working_list_tests.py` (76 checks), every regression case unchanged.

## 2026-10  all (VS Code)  - Go Digit and both Shriram scripts were missing from VS Code's Run and Debug list
**Cause:** a new script is only found in VS Code through .vscode/launch.json (Run and Debug, F5) and .vscode/tasks.json (Run Task); both still listed only Liberty, Magma, RSA x2 and United, so the user could not start Shriram (broker, two-wheeler) or Go Digit from the dropdown
**Fix:** three launch entries and three tasks added in the same pattern ('<name>  (asks me what it needs)', the .venv python, cwd output); README lists all eight, and its Go Digit example is back inside its code block; AGENT_CONTEXT 5.3 and the grid-converter skill now name the VS Code entries as part of a new script
**Covered by:** checked by a script that resolves every entry (program, interpreter, cwd exist; all eight *_to_config.py have a launch entry and a task) and by starting the three scripts the way VS Code does (they ask for the file); the dropdown itself was not clicked
**Rule:** a new *_to_config.py is not finished until it has a launch entry, a task and a line in README; check with: every *_to_config.py in the folder appears in .vscode/launch.json

## 2026-10  liberty (tests)  - run_tests --all: the two Liberty suites crashed reading the review workbook as the upload
**Cause:** since 27 Oct colab_download also downloads the review workbook, and the fake download in liberty_tests.py / liberty_interactive_tests.py kept only the LAST file, so they tried to read the .xlsx as CSV (UnicodeDecodeError); found on 29 Oct when the slow suites were run after the shared-block change - the cause pre-dates it (the 10:34 backup has the same loop)
**Fix:** the fake download keeps the last .csv; the scripts were not touched
**Covered by:** tests/liberty_tests.py (20 checks) and tests/liberty_interactive_tests.py (46 checks) pass; the other fourteen suites of run_tests.py --all passed in the same run
**Rule:** a test double that records 'the downloaded file' must pick the upload CSV: the review workbook is downloaded with it; run the SLOW suites (--all) whenever the shared block or the download / review code changes

## 2026-10  all (web app)  - A web app around the converters: service mode in the shared block, memory-first answers
**Cause:** the user asked for a Node.js app with cards for what a script cannot decide and a rule memory that answers by itself next time; the scripts ask on a keyboard, and their 'Manual review notes' mix the grid's own text with the scripts' own checks (name not in the master, a rule that could not be read), and a long note is cut short in the flag
**Fix:** service mode in the shared block (GRID_SERVICE / QUESTIONS / ANSWERS / ALIASES / STANDING_NOTES / REPORT files; questions have an exact id and a digit-free fingerprint); the report says which flag was made from which grid text (grid_note, also when cut short) so only those can be 'no action needed'; the web app's standing notes match by EQUALITY (the scripts' own phrases still by containment); the Node app (webapp, README inside) runs the unchanged converters as child processes
**Covered by:** tests/service_tests.py (170 checks across all eight scripts, in run_tests.py), webapp npm test (memory, API, runner, advisor stand-in, end-to-end: CSV byte-identical to regression/baseline.json, memory answers the second job, password never stored, name / note rules applied next upload); check_regressions ALL OK after every shared-block change
**Rule:** a script must ask only through Asker (the app sees nothing else); an agent applies a stored answer only for the same or a very similar question whose chosen option still exists, a name mapping only to a group that is in the master, a 'no action' note only for the same text - never on a guess; nothing applied by itself without a visible, reversible record

## 2026-10  godigit  - First build of the Go Digit agency grid (47,532-row answer key)
**Cause:** a new insurer: one workbook with commercial vehicles (discount-band grid CD1 / CD2), two-wheelers (1+1 / SATP, 1+5, SAOD) and Private Car, 14 of 26 sheets hidden, the user's October upload as the answer key
**Fix:** godigit_agency_to_config.py (8th script, shared block unchanged): readers by header text, the band table of P-38, rules read from the CV Remarks sheet, groups resolved to the master's spelling, review workbook sheets for missing groups / rows not written / lowest rate chosen / manual-review notes
**Covered by:** tests/godigit_tests.py (75 checks), tests/lowest_rate_tests.py (now 8 scripts), regression case godigit_oct26 (53,210 rows; against the upload 46,854 keys equal with the same rates)
**Rule:** Reverse-engineer from the answer key one block at a time (one cluster, then one segment, then the whole sheet) and diff by category; list every difference instead of bending the script to the upload.

## 2026-10  godigit  - The password-protected '.xls' is an encrypted .xlsx
**Cause:** the workbook Delhi_PAN_India_Agency.xls has the streams EncryptionInfo / EncryptedPackage (Office strong encryption of an .xlsx); xlrd cannot open it and Excel's SaveAs keeps the password unless it is cleared first
**Fix:** godigit_agency_to_config.py: book_from_bytes sniffs zip / OLE, asks msoffcrypto-tool whether the OLE file is encrypted, decrypts with the password (--password, GRID_PASSWORD or a hidden prompt) and reads the .xlsx inside; wrong / missing password and a missing package stop with a plain message; msoffcrypto-tool is in requirements.txt
**Covered by:** tests/godigit_tests.py (an encrypted workbook is built in the test and read with the right, a wrong and no password); regression case godigit_oct26 uses the workbook saved without the password
**Rule:** Look at the bytes, not the extension. Never write a password into a file, a doc or a memory.

## 2026-10  united  - the April 2026 circular: another heading, merged labels that stop short, annexures in a new layout
**What the document is:** United's April 2026 `Commission structure.pdf` (16 pages, effective 01/04/2026): Fire, Engg, Motor, Misc, Rural, Marine, Oil & Energy and Health tables; the Motor tables are the same family as July's (bordered, merged cells) but the new column is headed **"Maximum proposed Commission/Brokerage % w.e.f. 01/04/2026"** next to "Existing Pay-out (w.e.f. 01-01-2026)".
**What broke (one at a time):** `no payout found in the PDF` (heading wording); then class / band labels missing on some rows (the merged "Good Carrying Vehicle" / "Upto 150 CC" cell reaches only part of its rows) and "GOOD CARRYING" / "Misc Vehicles" section titles unknown to `dispatch` and `products_of`; `Sub Annexure-2` (hyphen) not read as the qualifier; the annexure tables have no "RTOs" heading cell (new layout); Taxis name no Package / SATP; the Private Car policy names `SATP` / `Package/SAOD/SATP`; text 'outside the tables' of a page with two tables flagged the other table's text on every row.
**Fix:** `_is_new_head` accepts the heading; labels carried down and completed by band (P-35); `read_annexure_grid` reads Sub Annexure 2 (GVW blocks A / B / C, RTO codes per state, the merged commission) and Sub Annexure 3 (cities, `All RTOs except KL 15`, `except diesel upto 1500cc`); `CIRCULAR_GROUPS[2026-04-01]` names the master's `...Annexure-2` and `UNITED_CAR_RTO_*Annexure3` groups, `None` where the master has none (those payouts are not written and are flagged); outside text is taken once per page (the six notes printed under the Private Car table stay flagged on every row: scoping them to the page's products was tried and dropped - a rule under one table may concern all products). The master's own preferred-RTO groups equal the RTO lists read from the PDF (28 / 91 / 58 codes; 83 + Kerala for the cities) - an independent check of the reader.
**Compared with the user's May upload** (United rows, `regression/references/united_may26_rates_export.csv`; same payouts, from_date 01-05-2026): 333 shared keys, same rates except ~20 GCV rows where May's file looks wrong; the rest are conventions (PCV 2W class, School Bus text, Private Car by cc segments, 1+5 New rows, Other Bus STP).
**Covered by:** regression case `united_apr26` (451 rows; 471 flagged in the run report, which counts before the 20 identical repeated rows are resolved), `tests/united_apr_tests.py` (38 checks read off the PDF), `tests/fuzz_united.py ... apr` (400 cases, 0 failures); the July / August / October cases and their suites (74 / 25 / 26) are unchanged. **Rule:** a new circular layout is fixed by widening the readers, never by guessing a value; whatever the master cannot hold is flagged.

## 2026-10  all  - One review workbook per run, one folder per insurer
**Cause:** each run left up to five side CSVs next to the upload (groups to create, rows not written, lowest-rate choices ...) in one flat output folder; the user asked for one Excel with sheets and insurer folders
**Fix:** shared block: add_sheet / write_review / default_output / review_path, write_csv writes the CSV then the workbook, check_names lists missing RTO / make groups for every script, ManualReview() resets the run lists; the Shriram scripts register their lists with collect_gaps
**Covered by:** tests/lowest_rate_tests.py (14 checks x 7 scripts), shriram_tests.py and shriram_2w_tests.py (the October workbook), all regression cases unchanged (they compare the CSV only)
**Rule:** The portal takes only .csv: the upload file is always a CSV. Everything the person must read goes into the single review workbook; a new list is a new sheet via add_sheet, never a new file.

## 2026-10  all  - Repeated keys: the lowest payin wins in every script, nothing is asked
**Cause:** the shared resolve_duplicates asked the person (keep first / last / all) whenever rows repeated a key; the user's standing rule is 'if the rate grid contains two different rates for the same entry, always select the lower rate'
**Fix:** shared block (synced to all seven scripts): resolve_duplicates keeps the lowest payin (identical payins = one row), logs the choice (LAST_LOWEST + ask.decide) and write_csv writes <out>_lowest_rate_chosen.csv; four tests that asserted the old question were rewritten
**Covered by:** tests/lowest_rate_tests.py (63), rsa_tests / pvtcar_tests / united_tests / liberty_interactive_tests (rewritten), every regression case unchanged
**Rule:** A business rule that decides a conflict belongs in the shared block, not in one script, and its tests must run against every script's copy of that block.

## 2026-10  shriram  - STP has no NCB or zero dep; two rates for one entry -> the lowest
**Cause:** the grid splits a P & L row into 'NCB cases' / 'Without NCB' (and 'Zero dep' / 'Without Zero Dep') rows; the broker script kept the ZD split on the STP row and wrote both STP payouts for the NCB pair (flagged), so the STP entries contradicted each other (90 rows / 45 keys in October)
**Fix:** STP rows: is_ncb NA, is_zd NA; settle_duplicates writes the lowest payin of an entry and lists the choice (both Shriram scripts)
**Covered by:** tests/shriram_tests.py (STP / NCB / lowest-rate checks), tests/shriram_2w_tests.py, regression cases shriram_oct26 / shriram_sep26 / shriram_sep26_addendum (re-blessed on purpose: October 6,710 -> 6,643 rows)
**Rule:** A column that does not apply to a policy type is NA, and rows that then meet on one key are settled by the user's rule (lowest), never by writing both.

## 2026-10  shriram  - The monthly GCV addendum overrides grid rows and the script did not read it
**Cause:** Shriram sends an addendum workbook (SEPT 26: 17 rows 'w.e.f 1st Sep', e.g. AP / Odisha / Jharkhand payouts +2.5..+17.5, new GVW bands, STP 'New Addition' rows); the user's upload applied it, the broker script read only the grid, so 95 of 125 payin differences and several band / tariff differences against the user's September GCV 4W upload were the addendum
**Fix:** shriram_broker_grid_to_config.py --addendum: read_addendum + apply_addendum (a covering set of addendum bands replaces the grid row for the policy parts it names; partial overlaps are written and flagged, never trimmed)
**Covered by:** tests/shriram_tests.py (11 checks on FakeWB grids + temp addendum files), regression case shriram_sep26_addendum
**Rule:** Ask for the insurer's addendum / circular update every month and compare the script's output with the user's own upload to find what the document set is missing.

## 2026-10  shriram  - The broker grid's rate sheet is renamed every month (GRID SEP' 26 / GRID OCT' 26)
**Cause:** find_grid_sheet only recognised the names "GRID OCT' 26" and "GRID"; the September workbook's "GRID SEP' 26" was unknown, and the 'PCV 6+1 Short-term policy' sheet has the identical header, so the script asked (or, with --no-prompt, stopped) 'more than one sheet looks like the rate table'
**Fix:** shriram_broker_grid_to_config.py: any sheet called GRID <month> ' <yy> counts as named, and the short-term policy sheet (never converted) is skipped
**Covered by:** tests/shriram_tests.py (2 checks on FakeWB sheets), regression cases shriram_sep26 / shriram_2w_sep26 (the untouched September grids)
**Rule:** A sheet name that carries the month is matched by its prefix, never by the exact name; a sheet with the same header that the script does not convert must not be a candidate.

## 2026-10  shriram  - Two-wheeler grid: swapped headers, fixed-rupee payouts, a decline sheet that lives in another workbook
**Cause:** the New Business sheet labels its columns BODY TYPE / POLICY TYPE the wrong way round; the Rollover payout column mixes %, '35 ON OD', IRDA and 'Rs. 250' (the portal's pi_type has no flat amount); the RTOs Shriram declines for every product are in the BROKER grid's PAN India sheet, not in the TW workbook; the user's own mapping (September working file) names make/RTO groups the master export lacks
**Fix:** shriram_2w_to_config.py: body_of classifies by content, parse_npo + rate_for write a fixed rupee amount as a flat card (pi_flat_amount, rates 0, pi_type by policy: user's mapping 27 Oct) and leave IRDA on STP / withdrawn to <out>_not_written.csv, read_declines takes --broker-grid or a dated built-in copy with a warning, make/RTO groups the master lacks are flagged and listed in <out>_groups_to_create.csv, scope_of keeps only codes with a real state prefix ('before 15th' is not RE15)
**Covered by:** tests/shriram_2w_tests.py (66), tests/shriram_2w_working_compare.py, regression case shriram_2w_oct26
**Rule:** A rate with no percentage form (IRDA without a TP rate) is never converted by guess: no row, listed for the user. A fixed rupee amount goes into the flat-amount column with the policy's pi_type, flagged, once the user has chosen that. When a rule depends on a sheet of another workbook, read it from there if given and say which copy was used.

## 2026-10  Shriram  - New insurer: Shriram broker grid (first build, 26 Oct 2026)
**Cause:** A new grid with 630 free-text rows (53 product wordings, 220 distinct remarks) and decline lists in separate sheets; the answer key (the user's portal export) covers every product except Two-Wheeler; the first files the user sent were their own hand-cut working sheets, not the insurer's grid.
**Fix:** shriram_broker_grid_to_config.py: product table + payout / age / GVW readers, a rule list for the UW remarks (anything unread is flagged whole), RTO scope resolved to the master group with EXACTLY the remaining RTOs (state minus the declined RTOs of the sheets), discount slabs chained into tariff bands, contradicting grid rows written and flagged, make names in the master's spelling. Iterated against the export from 74% to 85% of its keys.
**Covered by:** tests/shriram_tests.py (97 checks) and regression case shriram_oct26 (first build, baseline not user-verified)
**Rule:** Ask for the document as the insurer sent it; resolve declines by content against the master, never by rebuilding the user's hand-made group names; Electric / hazardous / contradicting-row choices are settings or flags, confirmed with the user.

## 2026-10  united  - transcribed scan still stopped: 'this PDF is a scan'
**Cause:** after the October scan was transcribed the user ran the PDF again in VS Code (typing its path, as always) and got the same STOPPED message: the transcription lived in regression/inputs and was only used when passed as the grid, which the user's run never does
**Fix:** find_transcription(pdf): a JSON next to the PDF, in transcriptions/ or in regression/inputs/ whose source_sha256 equals the SHA-256 of the PDF's bytes is used automatically (a renamed copy is found, a different scan with the same name never is); build() logs 'This PDF is a scan: using its transcription ...'; without one the stop message names the JSON route and the source_sha256 key; the October transcription carries its source_sha256; the regression case united_oct26 now runs the PDF itself
**Covered by:** tests/united_oct_tests.py (26 checks: found by hash, built from the PDF = built from the JSON, renamed copy found, a different scan stops with the full message); regression case united_oct26
**Rule:** make the user's normal run work; do not rely on them knowing a different command

## 2026-10  united  - an annexure missing from the circular: apply nothing, carry nothing over
**Cause:** the October PDF has no Sub Annexure pages although two GCV payouts say '(Except RTOs listed in Sub Annexure 2 where commission would be 56.5%)' and August had a 40% preferred-city annexure; the first October build left those payouts unwritten (5 states with no 2000-3500 kg row, all GCV rows flagged) and asked the user for the annexure pages or whether to reuse August's
**Fix:** the user's answer: if it is not in the grid, do not apply annexures. specs_for now writes such a payout for the whole state(s) (no EX group, no preferred-RTO group) and hands (text, spec) to build(), which flags exactly those rows (20) and warns 'applied without its annexure'; the 40% Private Car rows stay unwritten (they exist only through the annexure); nothing is read from an earlier circular
**Covered by:** united_oct26 (496 rows, 168 flagged), tests/united_oct_tests.py, the July test 'Sub Annexure 3 table missing from the PDF' (now 'written for the whole states, flagged')
**Rule:** an annexure that is not in the document is not applied and not remembered from an earlier one (AGENT_CONTEXT.md rule 11)

## 2026-10  united  - the October circular is a scan - 'no bordered table found in the PDF'
**Cause:** 04001051.pdf has 7 pages, each one picture with no text layer and no table (cover letter, Fire & Engineering, five Motor tables), so pdfplumber finds nothing to read; the script's old message ('is it a scanned image or a different document?') did not say what to do. Once transcribed, the new wording also tripped three readers: 'Seating Capacity <= 10' (the bands knew only 'PCC'), 'Two Wheeler (PCV)' (the class knew only 'Two Wheeled'), and a Taxis row that says 'Both Package policy & Stand-Alone Third Party policy (SATP)' (only 'package' was recognised, so STP was dropped); the Private Car table now has Existing + Revised Commission columns and 'Non Electric & Electric - SAOD'.
**Fix:** read_pdf: a PDF whose pages are all pictures stops with 'this PDF is a scan ... render the pages, transcribe to a .json, run with that file'; read_transcription turns a JSON of rows/cells (spans as {t, rs, cs}) into synthetic table cells so every reader is reused; the three wording fixes; extract_car_revised takes the 'Revised Commission' heading cell when it is a cell; car_policies returns the fuels (Non Electric & Electric = all five); render_pages.py in the skill renders the pages. The tables were read off the images on 26 Oct 2026 (regression/inputs/united_oct26.json); the PDF has NO Sub Annexure pages, so the GCV 2000-3500 kg MP/TN/UP/HR 15% and Rajasthan 35% payouts and the 40% Private Car rows are not written and are flagged on their rows (the user is asked for the annexure pages). (Superseded the same day by the entry above: the user ruled that an annexure not in the document is not applied, so those two GCV payouts are written for the whole states, flagged.)
**Covered by:** regression case united_oct26 (476 rows, 340 flagged), tests/united_oct_tests.py (23 checks incl. the transcription reader and the scan stop); united (74) and august (25) suites and both fuzzers unchanged
**Rule:** an all-picture PDF is a transcription job, not a parser bug; after reading any new circular diff its labels against dispatch() and make label matching tolerant of wording

## 2026-10  united  - the August circular (a different layout) and the scanned cover letter nobody had read
**What the August PDF (`04001041.pdf`, dated 30.07.2026, effective 01-08-2026) changed:** (1) the new column is headed "Revised Pay-out (w.e.f. ...)", not "Pay-out" - the script found no payout at all;
(2) the Private Car table is a different table: policy type (Bundled 1+3 / Package, Long term Package 3+3, SATP, Long term liability / SAOD / Electric) x cc band x states, ONE column "Revised Commission",
no existing column, no make groups, no fuel column, and the heading cell of that last column has no border, so pdfplumber returns no cell for it (read as "right of the States column"); (3) GCV:
GVW <= 2000 split UP 50 / others 60, 2000-3500 split four ways with Rajasthan "(Except RTOs listed in Sub Annexure 2 where commission would be 56.5%)", > 40000 other states 5 -> 2.5; (4) the annexures
were renumbered: Sub Annexure 2 = 31 Rajasthan RTOs (GCV), Sub Annexure 3 = the 40% Private Car RTOs (was 4) - the July GCV annexure 3 is gone; (5) the portal's groups for them are new
(`UNITED_RJ_*_AUG26`, `UNITED_CAR_RTO_Annexure3`, `UNITED_CAR_RTO_EX_Annexure3`).
**Fix:** `_is_new_head` (any "Pay-out" / "Revised Pay-out" heading), `extract_car_revised` + `car_specs_revised` (+ `car_policies`, `car_cc`), `read_states` accepts a bare "All" and any "(Except RTOs listed in Sub
Annexure N ...)", the annexure number is read from the page (`no`) and used in messages, and the portal's groups are looked up per circular by the date the new column takes effect: `circular_groups(date)` -
the July constants for 01-07-2026, `CIRCULAR_GROUPS` for 01-08-2026, nothing for another date (the rows that need a group are then not written and a warning says so, instead of silently using last month's).
Package (1+1) rows for SOME states overlap the 40% RTOs and the master has no group to keep them apart: written for the states, flagged (14 rows, the note names the states that hold 40% RTOs).
**Master vs circular:** `UNITED_RJ_GCV4W_2T-3.5T_Annexure-2` holds 27 RTOs: 13 of the circular's 31 are missing (RJ12 RJ16 RJ35 RJ37 RJ40 RJ41 RJ42 RJ43 RJ44 RJ49 RJ53 RJ55 RJ59, which are then in NO Rajasthan
group) and it has 9 the circular does not list (RJ03 RJ13 RJ14 RJ18 RJ20 RJ23 RJ25 RJ32 RJ60); `UNITED_RJ_EX_Annexure2_AUG26` (68) is exact. `UNITED_CAR_RTO_Annexure3` lacks RJ06 RJ07 RJ19 RJ27 and has AP39 AP40;
`UNITED_CAR_RTO_EX_Annexure3` lacks the same 99 Madhya Pradesh RTOs as the July one. All flagged on the rows that use them.
**THE MISS:** page 1 of the July AND August PDFs is a scanned cover letter (87 images, no text, no table). The script ignored it, and so did I in July - so my statement "the circular does not say which
policy types the 40% covers", and the user's decision "Package 1+1 only" on it (26 Oct), rested on a page nobody had read. The letter says: item 2 - the structure applies to all policy types (New, Renewal, Rollover
and SATP) unless specifically mentioned otherwise; item 3 - commission on Net Premium (OD & TP); item 5 - the 40% for the preferred city RTOs, no policy type excluded; (July item 6: the additional incentives of
Sub Annexure 2 are not paid in those RTOs; August item 6: they are merged into the revised structure and withdrawn). **Fix:** `read_pdf` records pages with no table (`TableList.untabled`) and `build` warns
that a scanned cover page was not read; every month look at it (`page.to_image(...)`). The user was shown the letter and asked again whether the 40% covers 1+3 / STP: answer (26 Oct 2026) "Keep the 40% on Package 1+1 only for both months" - a confirmed decision, `CAR_ANNEX4_POLICIES` stays `("1+1",)` and the outputs did not change.
**Covered by:** regression case `united_aug26` (511 rows, no upload to compare with: dates 01/08-31/08/2026 as in July), `tests/united_aug_tests.py` (25 checks), `tests/fuzz_united.py ... aug` (0 failures in 600
cases; July 0 in 800), `tests/united_tests.py` (the date-mismatch test now uses 01-09-2026: a circular without known groups).

## 2026-10  liberty / magma  - the master lists are global: both scripts now write the master's group names
**Instruction (25 Oct 2026, later the same day):** "the Make/Model Master and RTO Master are global reference files; their mapping logic must be applied universally across all insurers we are automating."
**What the scripts did:** wrote the grid's own geography / cluster name (`ANDHRA PRADESH - 1 KV`, `DL NCR`); the portal's groups are prefixed, so the user's uploads (and the portal) had `LIBERTY_PC_TW_APR26_ANDHRA_PRADESH_-_1_KV`,
`MAGMA_APR26_DL_NCR`. **Fix:** the name is now built in the script: Magma `RTO_PREFIX = "MAGMA_APR26_"`; Liberty `RTO_PREFIX[sheet]` (PC TW / TW SATP / PC SATP -> `LIBERTY_PC_TW_APR26_`, CV <7.5T ->
`LIBERTY_GCV_4W_<7.5T_APR26_`, CV >7.5T -> `LIBERTY_GCV_4W>7.5T_APR26_`; the prefix follows the sheet the CONFIGURED name points to, so a sheet the person redirected still gets the right family) + geo with
spaces as `_`; the Pan India Private Car rows stay `ALLINDIA`. `APR26` is when the groups were made, not the grid's month - change a prefix only when the master gets new groups under another one.
Both scripts call `check_names` before `review.report`, so a name the master lacks is flagged in `remarks` and never mapped. The prefix per sheet was read off the user's own September upload (it used exactly these three).
**Result:** Magma October: all 114 clusters are in the master and equal the user's re-upload name for name (0 flags). Liberty September and July: every geo is in the master except, on the CV >7.5T sheet only,
ASSAM (master: `...>7.5T_APR26_Assam`) and TELANGANA (master: `...>7.5T_APR26_TELANGANA_` with a trailing underscore) - 140 rows each are flagged on top of the HCV3 note (the flagged-row totals stay 5,880 / 5,600
because those rows already carried it). `Masters.near` now also ignores a stray leading / trailing `_` or space (still only a hint). The rates and every other column are unchanged: reversing the names reproduces the
old baseline hash exactly. **Trap found on the way:** several Liberty / Magma checks compared against a raw geo and passed on an EMPTY selection (`(bad["pi_net_rate"] == 0).all()`, `ap(df) == ap(base)` with both
empty) - they now assert the selection is not empty.
**Covered by:** `tests/review_tests.py` (names of every row, the master flags for ASSAM / TELANGANA, an unknown Liberty geo and an unknown Magma cluster are written under the prefix and flagged); regression cases
`liberty_sep26`, `liberty_jul26`, `magma_oct26` (re-blessed); `tests/liberty_tests.py`, `liberty_interactive_tests.py`, `magma_interactive_tests.py` (names updated).
**Also fixed the same day:** `read_annexure` (United) crashed with `StopIteration` when the "Commission" column heading of an annexure was missing or renamed - the commission is now simply absent and the existing
"annexure without a commission" handling applies (found by `tests/fuzz_united.py`, whose output check also predated Private Car and rejected `1+3` and the Annexure 4 groups).

## 2026-10  all scripts / united  - the master lists become the authority for names; United Private Car built from the PDF's segments
**Instruction (25 Oct 2026):** the user supplied `rto_master.xlsx` (5,828 RTO groups: name -> RTO codes) and `make_model_master (5).xlsx` (595 make / model groups) "to fix the current mapping
inaccuracies"; scripts must follow them strictly, and anything unmapped (a new make, an RTO not in the list) is flagged, never inferred. They live in `master\` (copied; refresh by dropping a new export in).
**What the masters showed:** (1) the names of the RSA PC, Liberty (reference upload), Magma and United uploads are in them, except `ASHOK` (master: `Ashok`, 33,696 RSA GCV rows) and `Private_Car_All`
(master: `Private_Car_ALL`, United). (2) Liberty and Magma WRITE the grid's own geography names (`DELHI - NCR`, `CG1`), not master names - the portal's groups are prefixed (`MAGMA_APR26_AP`); wired in later the same day, see the next entry up.
(3) United: the master's Sub Annexure 3 groups hold exactly the RTOs the circular lists (173 and 265), the "other RTOs" groups equal "all RTOs of those states minus those", `UNITED_CAR_RTO_Annexure4_JULY26`
holds exactly the circular's 180 RTOs - BUT `UNITED_CAR_RTO_EX_Annexure4_JULY26` lacks the 99 Madhya Pradesh RTOs that ALLINDIA has (so a Package policy registered there matches no rate of that group),
the 7-makes group `CAR_Tata_..._Kia` lacks 7 models of those makes in `Private_Car_ALL` (lower-case entries such as 'honda city 1.5', 'hyundai creta 1.6 s'), and the other-makes group lacks `CITROEN`.
**Fix:** the shared block has `Masters`, `load_masters`, `check_names` (flags names not in the masters on their rows, with the master's spelling as a hint for capitals-only differences); RSA GCV / RSA Private Car /
United call it; RSA GCV now writes `TATA,Ashok` (regression case re-blessed: 33,696 rows move from `ASHOK` to `Ashok`, rates unchanged); United's `master_checks` flags master groups that do not hold what the circular
says. **Trap:** an openpyxl read-only workbook keeps the file open (locked on Windows) until `close()`.
**United Private Car (the user chose "follow the PDF's segments for every policy type, list every difference"):** rows by cc / fuel / make group as a partition of non-electric vehicles - segment 1 diesel up to 1500 cc;
segment 2 above 2500 cc except the 7 makes (all four non-electric fuels); segment 3 = the 7 makes above 2500 cc, other non-diesel up to 2500 cc, diesel 1500-2500 cc; Electric and SAOD "all vehicles" - for New 1+3 (10 / 10 / 27.5),
Package 1+1 (5 / 5 / 20), SAOD (12), SATP STP (5 / 5 / 20), Electric 27.5 / 17. Sub Annexure 4 (40%, "all segments except diesel up to 1500 CC", `CAR_ANNEX4_POLICIES` default 1+1 only - the circular does not say
which policy types; the user's first answer to that question was the master files, and on 26 Oct 2026 they decided: Package 1+1 only, as in the July upload - the "scope unclear" remark on the other
Private Car rows was removed that day); other policy types use ALLINDIA. Dates: a payout equal in
the Existing and the new column keeps 01/04/2026, the Annexure 4 rows and changed payouts take from_date. 3+3 is not written (no sub_product).
**Differences from the July upload's 36 Private Car rows:** make group `Private_Car_All` -> `Private_Car_ALL`; New / SAOD / SATP on ALLINDIA instead of the EX Annexure 4 group (and the upload has none for the
Annexure 4 cities); Diesel added for the above-2500 cc segments (upload: CNG, LPG, Petrol only); the "other segments" up to 2500 cc (non-diesel) and diesel 1500-2500 cc added (the upload has none); diesel up
to 1500 cc inside the Annexure 4 RTOs added at 5%; Annexure 4 rows dated 01-07-2026 (PDF) instead of 01-04-2026; Electric: one row per policy type at 17 (PDF "all business types") instead of an Old (age 1-99)
/ New (age 0-1) split with `add_tnc` and a 22.5 for New that the PDF does not contain; the upload's SAOD rows only for the EX group.
**Covered by:** regression case `united_jul26` (457 rows; 90 only here, 43 only in the upload, 5 date-only changes); `tests/united_tests.py` (74 checks: partition, rates, dates, Annexure 4 scope, master flags);
`tests/review_tests.py` (shared master functions in all five scripts).

## 2026-10  united  - first build: the "Revised commission structure" PDF (first PDF input)
**What the document is:** United's Motor commission circular for July 2026 - 13 pages of bordered tables. Sections (title cell, header with "Existing Pay-out (w.e.f. 01-04-2026)" and
"Pay-out (w.e.f. 01-07-2026)", each a Commission + States pair): Two Wheelers, Passenger Carrying (4W PCV by passenger band, 2W, 3W, school buses, taxis), Goods Carrying (GVW bands a-k),
Miscellaneous / Motor Trade / CPA, Private Car (Existing | new only), Sub Annexure 2 (extra incentive by channel), Sub Annexure 3 (preferred RTOs of MP / TN / UP / HR / RJ by GVW band, with
a Commission % cell) and Sub Annexure 4 (Private Car, 40% RTOs). Label cells are merged over several payouts and the states cell is merged over several payouts too.
**Reading it:** `pdftotext -layout` jumbles the merged cells (the Private Car table and the goods tables could not be read reliably); `pdftotext -table` (Xpdf in Git for Windows) is better
but exists only on this PC. `pdfplumber` gives every cell with its box: each new-column payout is joined to its states cell and its labels by the cell that covers its vertical centre.
**Conventions taken from the July upload (354 rows, 0 differences):** class / make group / product names (`CLASSES`); 1+1 = On Net, STP = On TP for every payout (a payout with no
separate SATP row is used for both), TW also SAOD (On OD) and 1+5 New; GVW band = cc_min / cc_max in kg with the .01 step, passenger band = sc_min / sc_max (first band starts at the
class's "> 6 Passengers"), fuels from the band wording ("All Fuel" 5, "Except EV" 4, "Electric Vehicles" Electric only; TW Petrol + Electric); E-Cart = GCV 3W / Goods Carrying Rickshaw /
Electric; "All States" -> `ALLINDIA`; "Other than above States" = the 40 codes minus those named by the other payouts of the same band (Uttarakhand = UA,UK; Odisha OD,OR; Telangana TG,TS);
"(Except RTOs listed in Sub Annexure 3)" -> the portal group of the other RTOs of those states, the annexure's preferred RTOs -> their own group at the annexure's commission;
`user_id` empty; to_date as typed (31/07/2026); ambulances `add_tnc` 'Ambulances', the other MISCD 'EX:Ambulances'.
**Where the July upload differs from the PDF (the user chose: follow the PDF and list the differences):** School Bus - the PDF says 62.5% for All States, the upload has a 9-state list (the 3W list);
PCV 3W - the PDF has Madhya Pradesh 25% and "other states" 40%, the upload has no MP row and MP inside the 40% list; GCV 3500-7500 kg - Pondicherry is in the 10% text but in no row of the upload;
the two Sub Annexure 3 preferred-RTO groups have 1+1 rows in the upload but no STP rows. The Private Car rows of the upload (36, dated 01-04-2026) follow their own choices: Sub Annexure 4's 40% only for
1+1, the segments of the table as rows for the 7 makes above 2500 cc / the other makes above 2500 cc / diesel up to 1500 cc / SAOD / Electric, none for "other segments" up to 2500 cc, and
Electric SAOD / STP "New" rows at 22.5 that the PDF does not contain - so the first build did not convert the Private Car table (done afterwards: see the entry above).
**Not written (no sub_product / class in the upload):** TW Long Term Package (5+5), Motor Trade, Standalone CPA - warned about and carried in `remarks` on their product's rows.
**Covered by:** regression case `united_jul26` (404 rows; 50 rows only here, 56 only in the upload, 0 changed; 56 rows flagged), `tests/united_tests.py` (51 checks), `tests/fuzz_united.py` (200 cases, 0 failures).
**Trap:** a pdfplumber cell's `x0` can be a fraction below the column edge (414.8 vs 415) - compare columns with a 1-point tolerance (`_inside`).

## 2026-10  rsa  - Private Car, September grid: the top-variant extra became a "Top Variant Models Drive" block
**What changed in the notes (Sept grid, all four region sheets):** October's one flat line "Additional 2% payout for the Top Variant Models" is, in September, a block:
"Top Varient Models Drive - This payout is over & above the Grid payout - Eligible Makes ..." then **With NCB:** "Base payout  4% additional", "25% business share from Top variant
models.  Base + 1% additional", "50% business share ...  Base + 2% additional"; **Without NCB:** "Base payout  2% additional" and the same two steps. The grid cells themselves
were also 1 point higher With NCB and 2-6 points higher Without NCB than October's.
**What the user's September upload does (rates_export (59).csv, matched key by key, 0 differences):** the top-variant group = cell + the BASE-payout extra only: **+4 With NCB, +2 Without NCB**; the business-share
steps are not in the upload (they depend on the agent's business mix, like the VLI tables). New car: top variants 30 / 32 / 35 = the grid, other makes 28 flat (so the "write" choice of October matches September too).
**Fix:** `read_rules` reads the Drive block (a "With / Without NCB:" heading, then a "Base payout" cell, then the "N% additional" cell - read in order, so the layout can move) into `Reading.top_ncb`;
`Reading.extra_for(ncb)` gives the extra per NCB (the flat note still works for October). A flat note and a Drive block that disagree, or two different values for one heading, are a conflict: no extra, whole sheet
flagged. A missing value for one NCB leaves just those rows without an extra and flagged. "Eligible Makes ..." is read as the makes of the top-variant group (a different list flags the top-variant rows).
The other lines of the block are standing notes - including the two business-share lines WITH their percentages, so a step with another percentage is flagged.
**Rounding trap found on the way:** STP cells such as 0.3312502263 (-> 33.13) and 0.0972495944 (-> 9.72) were first rounded to 4 decimals (33.1250 / 9.7250) and so looked like ties; the upload has 33.13 and 9.72.
Rounding to 2 decimals is now done once, from the full-precision cell, with a true half going up (Excel style); the Python `round()` half-to-even case (33.125 -> 33.12) is avoided.
**About the September upload itself:** it has no engine-size bands on the Comp / SAOD / New rows (every row is cc 0-99999; rows with equal rates across the three bands were merged, and Delhi NCR and the New rows,
whose rates differ by engine size, have 3 rows with the SAME key and different rates) - October's file has the bands, and so does this script. The STP rows have bands in both months. September's period is 01-09-2026 to 30-09-2026.
**Covered by:** regression case `rsa_pvtcar_sep26` (19,620 rows, none flagged); `tests/pvtcar_tests.py` compares the whole September upload per (cluster, sub_product, NCB, fuel, make group) - 0 differences - and covers the Drive block's variants.

## 2026-10  rsa  - first build of the Private Car script (`rsa_pvtcar_to_config.py`)
**What the grid is:** four region sheets (West / North / East / South): Comp (1+1) / SAOD / New car down the side by engine size (Upto 1000, 1000-1500, >1500) and
With / Without NCB, clusters across, fractions; a "Top End Variant List" sheet; a "Pvt Car STP" sheet (RTO division x engine size, Diesel and Non Diesel columns); a hidden helper sheet.
**Reverse-engineered from the October upload (17,430 rows, 0 differences):** top-variant make group (`ROYAL_SEP26_Skoda_TATA_..._SPE`) = cell + 2 (the note
"Additional 2% payout for the Top Variant Models"), every other make (`..._EX_...`) = the cell; New car rows only for the top-variant group, at the cell (no +2);
five fuels with the same rate; age 0-99; tariff 0-100.01; is_ncb YES / NO / NA; PO = PI - 7 floor 0; STP: `STP` rows, make group `Private_Car_ALL`, On TP,
Diesel column for Diesel and Non Diesel for Petrol / CNG / LPG / Electric; **rates rounded to 2 decimals** (the grid has 0.1303743... -> 13.04, PO 6.04).
**Naming traps:** `new_rto_list` = prefix + `PVT_CAR_` (Comp / SAOD / New) or `PVT_STP_CAR_` (STP) + name. The portal's spelling differs from the grid for
Baroda -> VADODARA, Delhi NCR / DELHI -> `Delhi_NCR`, Bhuvaneshwar -> BHUBANESWAR, Vishakapatnam -> VISAKHAPATANAM, Ernakulam -> `ERNAKULAM/KOCHI`, `Mysore`, `Vijayawada`,
`ANDAMAN_and_NICOBAR` (mixed case kept); text in brackets is dropped ("Hubli (KA-25&63)" -> HUBLI), a name over two lines is joined, `REST OF  TELANGANA` keeps its double space.
Those are `CLUSTER_NAME_EXCEPTIONS`; a header spelt a new way gets the default name and may not exist in the portal.
**Differences from the October upload (reported every run, not hidden):** (1) the grid has 3 North-East clusters (ARUNACHAL_PRADESH_MANIPUR_NAGALAND_TRIPURA, JORHAT_DIBRUGARH_TINSUKIA,
MEGHALAYA_MIZORAM_SIKKIM) that the upload left out - 405 rows are written for them; their RTO groups must exist in the portal. (2) The note "Any other make New car payout will be 28% flat":
the upload had no New rows for other makes. **The user chose (24 Oct 2026) to write them** (`OTHER_MAKES_NEW = "write"`): 1,785 rows in the EX group at the note's flat rate (28, PO 21), every cc band and fuel, is_ncb NA.
If the note is missing / unreadable / two notes disagree in a sheet, no such rows are written for that sheet and its New rows are flagged. `"flag"` gives the October upload's rows and flags the New rows.
**Notes:** read = "Additional N%", "other make New car payout N% flat", the makes of the New car / top-variant notes (a make added or dropped flags the top-variant rows: the portal's make
group needs the same change). Standing (no action): titles and the volume-linked payout (VLI) tables and exemptions - the upload carries the base payout only. Anything else rule-sized is flagged,
on the clusters it names (a state also brings in every Priority-City column, because the sheet does not say which state those cities are in) or on the whole sheet.
**Covered by:** regression case `rsa_pvtcar_oct26` (19,620 rows, none flagged; 2,190 rows more than the October upload, 0 removed, 0 changed) and `tests/pvtcar_tests.py` (flag mode included; 91 checks with the September ones).

## 2026-10  web app + all scripts  - the memory must act at once (user's instruction, 31 Oct 2026)
**Symptom:** the Memory page showed 6 rules 'used 23 times' and the CSV did not change. **Cause:** an explanation (`note_explanation`) was only shown on the card next time; no code passed it to a converter, and a flag made by a converter's own check
(rounding, MISP, 'Few RTOs declined') could not be switched off at all. **Fix:** explained and dismissed notes are RESOLVED (`resolved_keys`, `ManualReview.flag`), matched with numbers folded (`fold_note`), RTO codes excepted.
**Decisions made executable the same day:** Go Digit writes a discount limit as the SHEET SHOWS it (first read as 'always round down': 4 rows moved the wrong way; the user said "as it is written in the sheet" - the noisy cells are formatted '0%' and show 50 / 40 / 60, the genuine 67.5 is a '0.00%' cell). Against the first build ONE row changes: tariff_max 68.01 -> 67.51, which the first build had wrongly rounded; Shriram writes the hazardous note into add_tnc (3,370 rows of the October grid; the
comparison with an earlier upload then differs on those keys because add_tnc is part of the key). **Trap:** `resolved_keys` cached the list per run; a test that rewrites the file within one process must see the change - the cache key is
(path, mtime, size). **Covered by:** `tests/resolved_notes_tests.py`, `webapp/test/notes.test.js`, the end-to-end test 'the memory acts at once' (7 Go Digit notes explained / dismissed -> 0 flagged rows, also in a fresh upload).

## 2026-10  shriram  - master mode and master_builder.py (user's instruction, 31 Oct 2026)
**Instruction:** validate RTO codes against the master (later an API); a code set the master has -> paste the mapped name; one it lacks -> do not break the pipeline, leave 'New changes found, new mapping needs to be created: [Sheet Name] - [RTOs]' in the
RTO / make column; then an agent reads those warnings and writes the Excel with `rto_name` (lowercase, `[insurer]_[month]_[region/condition]`, no spaces / commas) and `rto_cluster` (comma-separated codes, no spaces).
**Built:** `RTO_NAMES = "master"` (Shriram default), `master_text` / `split_cell` / `check_master_names` / `masters_from_api` in the shared block, `master_builder.py`. **September grid:** 229 rows (14 distinct RTO sets) get a warning - they were the rows
the group mode widened to the whole state with a remark - and `master_builder.py` makes 14 groups from them; with those groups in the master the same grid gives no warning. **Traps:** (1) a test fixture whose header lacks 'RTO Code' broke the
header-driven reader: a table with no usable header is now read from its VALUES (the column of RTO codes) and the run says so; (2) a test that mutates the scripts' files while a long suite runs invalidates that run - never edit during a verification.
**Make master (same day, "same like the RTO format"):** the make warning carries the group's DEFINITION (`TW_ALL_EX_TVS = TW_ALL except TVS`), not 1,200 entries per row; `master_builder.py` builds `make_model_name` / `make_model_cluster` from the make master
and lists groups with no definition (KOMAKI, OLA, SIMPLE_ENERGY: new electric makes whose models the master does not have). **Trap:** the converter looked a make up by NAME, so the agent's lowercase name never closed the loop - `make_group_by_content`.
**Covered by:** `tests/master_pipeline_tests.py` (53 checks, including the whole loop on the real September and October 2W grids).

## 2026-10  shriram  - side sheets found by their headers, not by name and position (user's instruction, 30 Oct 2026)
**Instruction:** "remove hardcoded references ... the agent must identify data blocks dynamically regardless of cell positions". **Audit:** the docs have no cell references; the main rate tables were already found by header
words (a probe that moves them gives the same CSV); the side sheets (`Declined-Excluded`, `PAN India`, `Metro RTO Codes`) were found by exact name and read by column position, so a renamed sheet or an inserted column changed
`new_rto_list` (declined RTOs no longer taken out) with at most one warning. **Fix:** P-43 in the shared block (`find_tables` / `pick_table` / `sheet_like`), used by both Shriram scripts; `_read_master` reads the master export by its headers.
**Trap found while testing:** openpyxl's `insert_cols` / `insert_rows` do not move merged cells, which silently drops the merged text (the PAN India product cell) - a test that shifts a workbook must move the merges itself.
**Covered by:** `tests/layout_shift_tests.py` (26 checks: helpers + 13 shifted real grids that must give the same CSV).

## 2026-10  all scripts  - new_rto_list carries only the cluster name (user's instruction, 30 Oct 2026)
**Instruction:** "stop inserting individual RTOs into the CSV; only populate the overarching cluster name (like DL_Delhi, GJ_ABS, West UP Open); I will take care of mapping and grouping the RTOs and Makes myself".
Confirmed for all eight scripts after being shown that rows of different segments (HCV / LCV / MCV) with one cluster then share a name, and that the regression baselines change.
**What changed:** `new_rto_list` = the cluster as the grid writes it (spaces kept, a comma -> `_`); no insurer / month / segment prefix; no RTO check against the master (flags and the
'RTO groups to create' sheet gone, the web app asks about no RTO name); Shriram x2 and United then also write the CONDITION after the cluster name (same day, the user: plain English, with the exact part, product and sub-product): `GCV4W_AP_EX_27 - Condition: the insurer declines some RTOs of this state for this product so they are left out - Part: AP without AP27 - Product: GCV 4W - Sub-product: 1+1 - Policy type: Renew - Fuel: Petrol - Vehicle age: 0 to 15.01 years - Engine cc: 2000.01 to 2800.01 - Seating capacity: 0 to 999 - Make group: ... - Discount band: 0 to 80.01` (the vehicle details are added at write time from the finished row, so a later change of the row - NCB, tariff chain - shows in the cell; cells reach ~600 characters). A single-RTO group (`RJ41`) is never the name (the state is). Rows with different conditions are different keys, so the lowest-rate rule no longer merges a specific-RTO row into a whole-state row (the October grid keeps its 6,643 rows). Make names are unchanged. **Old behaviour:** `GRID_RTO_NAMES=group`.
**Trap to know:** a cluster the grid lists under several segments now has one name (Go Digit: 252 group names -> 132 cluster names), and a specific-RTO row written for the whole state can carry a
higher payout than the state's other rows - the remark says so, read it before uploading.
**Covered by:** `tests/cluster_names_tests.py`, regression cases re-saved in the new mode (compared with the old mode: only `new_rto_list` and the RTO flags in `remarks` differ).

## 2026-10  all scripts  - notes the script cannot apply go to the remarks column (user's standing instruction)
**Instruction (23 Oct 2026):** do not write fallback logic for geography / weight combinations a note does not mention; if a note or text rule
cannot be turned into logic, do not guess, hallucinate or halt - flag the rows it may affect with `Manual Review Required: [the note text]` in the
remarks column, because the user needs the insurer to confirm such points and will map those rates by hand afterwards.
**Implemented once, shared by Liberty, Magma and RSA:** `ManualReview` + `unknown_notes` in the shared block (`sync_shared.py` copies it).
RSA: the questions and the "use last month's value" fallbacks for unreadable notes are gone; a rule the notes do not give gets a neutral value
(no reduction / no extra / one discount band up to 100.01) and its rows are flagged; unread text and the NORTH region-discount notes are flagged on the
clusters and make groups they name (a state brings in all its clusters; NCR or no place named = the whole sheet - a superset, never fewer rows);
a New CV reduction whose weight limits do not clearly cover a band leaves that band uncut and flagged. Liberty / Magma: text above the tables
(Liberty) or in the guideline sheets (Magma) that is not in `STANDING_NOTES` is flagged on that sheet's rows - e.g. Liberty's "HCV3 upto 43.5T for the
GEOs highlighted in green" (a colour-based rule) on the CV >7.5T rows; a standing note whose number or meaning changes becomes new and is flagged.
`STANDING_NOTES` (in each script) are notes already known to need no action - disclaimers, rules already inside the grid's cells, rules the portal
handles in its make / RTO groups. That list was drafted from the October/September grids and is the user's to edit.
**Covered by:** regression cases carry an expected `flagged` count (Liberty 5,880 / 5,600, RSA 21,168, Magma 0); `check_regressions.py` fails a
script without the safeguard; the comparison with an earlier upload ignores `remarks` and the regression runner says when ONLY remarks differ.
**Rule:** every future script must use `ManualReview` - flag, never guess, never ask about a note, never stop for one.

## 2026-10  rsa  - V2 grid (effective 22 Oct): the notes changed and the old script mis-read them silently
**What changed in the notes:** New CV cut now depends on weight (EAST: -1 up to 12 ton, same above; NORTH and SOUTH: -2 up to 12 ton, -1 above);
"This is effective from 22nd Oct 2026"; WEST says "The existing 1st Oct 2026 grid continues"; the NORTH region-discount notes got longer (new
clauses by weight and cluster, a note 16 for Rajasthan). The grid cells of EAST, NORTH and SOUTH changed too.
**The hazard:** the first version took the FIRST "N% lower" in the New CV note and applied it to every weight - the second half ("above 12 ton,
1% lower") was swallowed by another pattern without a trace. Matching a number is not understanding a sentence.
**Fix:** each pattern now consumes exactly the words it understands; leftover text with a number is classified (region-discount note, or unread) and
unread text is asked about / stops a run without a keyboard. New CV cuts are per weight band. Effective dates are read and compared with
from_date (asked if they differ). "Existing grid continues" is read; the setting `UNCHANGED_SHEETS` decides (the user chose "include").
Wordings covered: lower / less / reduced by / deduction of / higher / extra, "3%", "three percent", "3 points", "w.e.f.", "valid till".
**Covered by:** regression case `rsa_gcv4w_v2_oct22`; the notes test suite (48 checks) and `grid_doctor.py check`, which now diffs note text.
**Still open:** the NORTH region-discount notes (user will brief; a skill is planned).

## 2026-10  rsa  - first build of the GCV 4W comprehensive script
**What the grid is:** four sheets (WEST / EAST / NORTH / SOUTH), weight bands down the side, one "Old" row per band, clusters across; the
values are fractions. TATA & AL / Old / without Nil Dep is the cell; everything else comes from the notes under each sheet.
**Reverse-engineered from the October upload (16,848 rate rows per fuel, 0 differences):** make cuts (Eicher -3, others -5), Nil Dep -2,
New CV -2 (EAST -1) only when the grid cell is **above** 10 (a cell of exactly 10 is NOT cut), TATA & AL +2 in the lower discount band only when the
cell is above 0, everything floored at 0, PO = PI - 7 floor 0, all four fuels identical.
**Traps found while testing:** (1) the header finder matched a note that says "all tonnages" - it now needs a short cell with 3+ filled cells beside
it; (2) a band label without digits ("D. Heavy") ended the table and silently dropped the bands below it - a row with numbers is a band;
(3) cluster `JORHAT,DIBRUGARH,TINSUKIA` must become `JORHAT_DIBRUGARH_TINSUKIA` (commas split `new_rto_list`), `DADRA & NAGAR HAVELI` -> `DADRA_AND_NAGAR_HAVELI`,
and `REST OF  TELANGANA` keeps its double space -> `REST_OF__TELANGANA`; (4) "48 Ton and above" is an open band.
**Not applied (same as the October upload):** the NORTH notes 7-11 (lower maximum discounts for MP / Rajasthan / Haryana / NCR / UP clusters, no +2 there).
They are printed as a NOTICE every run; applying them needs a decision from the user.
**Not in this grid:** the 36 Electric `OTHER_THAN_CV_<state>` rows of the October upload (they show as "removed" in the comparison).
**Covered by:** regression case `rsa_gcv4w_oct26`.

## 2026-10  liberty  - four geos "have no < 1.5L row" although the sheet has them
**Cause:** GOA and the three MAHARASHTRA geos write the slab as `<1.5L` (no space); every other geo writes `< 1.5L`.
Comparison was exact text, so those four looked like a missing slab and were silently left out of the CV >7.5T rows.
**Fix:** slab names and column headers are compared ignoring spaces and capitals (`slab_key`, `label_key`).
**Covered by:** regression case `liberty_jul26` (23,154 rows; GOA 7.5-12T bands 39/39/41/43).
**Rule:** never compare grid labels as raw text; and never drop rows silently - turn "missing" into a question.

## 2026-07  liberty  - "slab 'Ashish Dogra' appears twice"
**Cause:** the July grid added SPOC / ZH (person-name) columns next to the slab column, so "the column after the geo"
was no longer the slab column.
**Fix:** the slab column is found by its header text (`Volume Slab`), not by position; duplicate headers are asked about only if used.
**Covered by:** `liberty_jul26`.
**Rule:** find columns by header label, never by position.

## 2026-07  liberty  - no Electric column in "PC SATP"
**Cause:** the grid had no `EV / All KWH` column this month.
**Fix:** the script asks. Option "Electric same as Petrol" uses the three Petrol columns, each keeping its cc band.
**Covered by:** `liberty_jul26` (answers `"", "5", "y"`).
**Rule:** a missing column is a question for the user, never a guess and never a silent 0.

## 2026-12  all converters  - a standing note's match ignores numbers and comparison signs (found 7 Dec 2026, not changed)
**Cause:** `fold_key` turns every number outside an RTO code or a list into one mark and then drops every sign, so a rule written for `<10 age` also silences `>10 age`, and `+2%` and `-2%` are one note. Percentages were meant to be folded (31 Oct 2026); ages, tonnage and comparisons were not named.
**Fix:** none yet: it is in the shared block and the user decides. The approval card warns before such a rule is made, and `run_month.py` warns when a run silences a note whose condition differs from its rule.
**Rule:** do not rely on that match to keep opposite conditions apart.

## Standing rules from the user (do not re-litigate)
- A note or text rule a script cannot apply is NEVER guessed, asked about or allowed to stop the run: the rows it may affect get
  `Manual Review Required: [note text]` in `remarks` (all scripts, present and future). No fallback logic for combinations a note does not mention.
- Dates are typed DD/MM/YYYY and written into every row.
- Rates come only from the grid file. The script must not ask for a rate. The one fixed exception: Pan India Private Car
  comprehensive / SAOD = 27 / 25 on ALLINDIA (a setting, must never be dropped).
- `po_* = max(pi_* - 7, 0)`; `IRDA` -> `On OD` 15 (13 for 2W when CPA = Yes).
- Liberty slabs: `50k-1.5L` for PC/TW, `< 1.5L` for CV. Liberty `id` = 1 on every row; Magma `id` = 1..N.
- Magma: clusters added or removed between months must not stop the run. `new_rto_list` WAS the master's group name (`RTO_PREFIX` + cluster; Liberty: prefix by sheet + geo, 26 Oct 2026); since 30 Oct 2026 it is the bare cluster name (see that entry).
- Units: Liberty grid cells are fractions (0.25 = 25%, output x100); Magma cells are already percent.
- A new or odd cell value (new text, negative CPA cut, unreadable cell) = a question with clear options, never a crash and never a guess.
- STP rows: `is_ncb` and `is_zd` are ALWAYS `NA` on an STP row, in every script (27 Oct and 4 Nov 2026: "there should be always NA in NCB and ZD if it is STP"). `check_regressions.py` fails a case that breaks it (`stp_violations`).
- A restriction written in a grid's remarks (a fuel, a make, a body type, an age) is APPLIED by the script when its scope is clear - "I want my agent to understand all this and automatically take such decisions" (4 Nov 2026). Flagging is for what cannot be read, not for what can.
- Standard RTO workflow, every insurer (28 Nov 2026): compare each month's RTO list with the last one used; unchanged clusters reuse last month's portal group names; changed or new clusters are flagged for the user to create, upload and name. Not built yet (design: `docs/names-and-masters.md`).
- Zero depreciation, every insurer (2 Dec 2026): ZD, Zero Dep, Zero Depth, Zero Depreciation, Nil Dep and Nil Depth are one thing; "with" = `is_zd` YES, "without" / NZD = NO, "with and without" = a YES row and a NO row; STP is always NA. One vocabulary in the shared block (`zd_plain`, `ZD_BOTH_RX`, `split_zd_both`).
- Colliding discount slabs (2 Dec 2026, Shriram): a slab that overlaps a lower slab of its segment starts at the highest lower limit ('GCCV LCV up to 3500' at 90% over sub-slabs of 80 / 75 = 80 to 90).
- Shriram RTO names (2 Dec 2026): no reuse-last-month workflow; the person adds an RTO column to the grid and the converter uses it exactly as typed - never question a name in it ("as I told you").
- After EVERY run the MD files and the insurer's own skill are brought up to date: `AGENT_CONTEXT.md` (playbook, patterns, failures, decision log, "Last updated"), `CLAUDE.md`, `README.md`, and `.claude/skills/<insurer>-grid/SKILL.md` through `learn.py skill` - one skill per insurance company, loaded together with `grid-converter` (4 Nov 2026: "make sure you are updating the MD file and creating a skill insurance company wise, for our agent to understand"). A new script gets its skill in the same job; `tests/skills_tests.py` and `check_regressions.py` fail without it. The user's corrected exports are reviewed the way `grid-converter` section 5b (Job E) says.
