"""The CURATED facts of the insurer profiles: what the repository cannot give mechanically (make_profiles.py reads the rest from --help, regression/cases.json, the tests, the web-app registry and the
structure-shift subjects).  Keep every statement true and short; where a decision of the user is involved the skill and the playbook hold it - say where, do not copy it.  No cell address, row number or
column letter anywhere (the profile checker refuses them).  Every symbol listed must exist in the insurer's script (the checker greps for it)."""

COMMON_NOTES = [
    "A verified CSV is the user's corrected portal export: it is the TARGET. A difference is explained by a rule the grid's own WORDS give - never by an address, a row number, a month or a typed value.",
    "Where the verified file contradicts what the document says (a hand slip, a value that is in no cell or note of the grid) the converter is NOT bent to it: list it, ask the user once, record the answer as a decision.",
    "Never overwrite anything under output\\; rebuilds go to a scratch folder. Never bless a baseline to hide a difference; blessing is the user's decision.",
]

FACTS = {
    "godigit": dict(
        display_name="Go Digit General",
        scripts={"godigit_agency_to_config.py": dict(
            product="all products of the workbook (commercial vehicles, two-wheelers, Private Car)",
            inputs={"--grid": dict(name="grid", kind="xlsx_or_xls", required=True, notes="the agency workbook; a password-protected one is decrypted with msoffcrypto - the password comes from --password or the environment variable GRID_PASSWORD and is never stored", secret_env="GRID_PASSWORD")})},
        user_managed_columns=["id", "remarks"],
        naming="new_rto_list = the grid's own cluster name (cluster mode); a column headed RTO typed into the grid is written exactly as typed; make groups are the master's spelling and a group the master lacks is written by name and listed with its definition (MAKE_DEFINITIONS)",
        where_logic_lives=[
            dict(topic="discount (CD1) texts per age group", symbols=["cd1_read", "cd1_lex", "cd1_columns", "cd1_learned_slots"], how_to_extend="a new wording family gets a reader beside cd1_read that refuses what it does not understand; add the wording with its hand-checked slots to the table in tests/godigit_cd1_tests.py"),
            dict(topic="make / body / segment wordings of the CV grid", symbols=["read_wordings", "GOODS_MAKE_READINGS", "HCV_MAKE_READINGS", "PCV23_MAKE_READINGS", "TAXI_SEGMENT", "taxi_make_parts", "cpa_of"], how_to_extend="an exact table or a refusing pattern; an unread wording is flagged on its rows, never defaulted; test in tests/godigit_wording_tests.py"),
            dict(topic="notes of the remarks sheet", symbols=["read_cv_remarks", "STANDING_NOTES", "STANDING_WHY", "notes_table", "tp_decline_slice"], how_to_extend="a note that can be turned into logic gets a reader; one that needs no action goes into STANDING_NOTES with its reason in STANDING_WHY"),
            dict(topic="row emission and duplicates", symbols=["emit_cv", "settle_duplicates", "drop_d_placeholders", "MAKE_DEFINITIONS"], how_to_extend="the lowest payin of one card key wins; a declined placeholder never beats a real rate")],
        tracing=dict(grid_row_id="each CV grid row is an object g (its position in its sheet is g.r, plus g.cluster, g.cd1 and the eight comprehensive and eight third-party payout cells) passed to emit_cv",
                     hook="emit_cv (all upload rows of one grid row) or settle_duplicates (the rows before the lowest-payin settlement)", notes="a throw-away tracer in the scratch folder wraps one of them and records the grid row beside every output row"),
        notes=["The two Go Digit regression cases hold the 11 Nov baselines while the 18 Nov wording work is unblessed: they are red before any change - compare bytes against the committed script, not against the baseline."]),
    "shriram": dict(
        display_name="Shriram General (SGIC)",
        scripts={
            "shriram_broker_grid_to_config.py": dict(product="the broker grid: every product except two-wheelers",
                inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the BROKER GRID workbook: the rate sheet plus the decline sheets"),
                        "--addendum": dict(name="addendum", kind="xlsx", required=False, notes="the monthly addendum workbook whose rows override grid rows (its own RTO / MAKE mapping columns are ignored by decision)")}),
            "shriram_2w_to_config.py": dict(product="the two-wheeler grid (new business and rollover; the SAOD sheet is not converted)",
                inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the 2W NEWROLLOVER workbook"),
                        "--broker-grid": dict(name="broker_grid", kind="xlsx", required=False, notes="the broker grid, for its PAN India sheet (the RTOs taken out); a built-in copy is used with a warning when it is missing")})},
        user_managed_columns=["id", "remarks"],
        naming="RTO_NAMES = master mode: a scope equal to a master RTO group gets the master's name, one the master lacks becomes the plain text 'New changes found, new mapping needs to be created: <sheet> - <codes>'; a column headed RTO typed into the grid (the person's working list) is written exactly as typed; make names are the master's spelling",
        where_logic_lives=[
            dict(topic="broker grid: the UW REMARKS reader and the row classification", symbols=["RULES", "classify", "parse_po", "parse_age", "convert_row", "read_grid"], how_to_extend="a rule uses up the words it understands; leftover words or numbers stay flagged; add the wording to tests/shriram_tests.py"),
            dict(topic="broker grid: RTO scope, addendum, make carving, declined products", symbols=["Rtos", "apply_addendum", "CARVE_GROUPS", "decline_product_notes", "settle_duplicates", "HAZARDOUS_MODE", "is_change_note", "STANDING_NOTES"], how_to_extend="the scope is the master group that holds exactly the RTOs; a make-only row leaves its make out of the other rows of its state"),
            dict(topic="two-wheeler grid", symbols=["convert_nb", "convert_ro", "scope_of", "body_of", "FLAT_PI_TYPES", "FLAT_PO_SHARE", "rto_for"], how_to_extend="a flat rupee card keeps its mapping (FLAT_PI_TYPES); test in tests/shriram_2w_tests.py")],
        tracing=dict(grid_row_id="a grid row is numbered by its position in the rate sheet; addendum rows are numbered 10000 plus their position; two-wheeler rows carry the number of their sheet row",
                     hook="settle_duplicates sees every output row with its grid row number (broker); convert_nb / convert_ro return the rows of one grid row (two-wheeler)", notes="the 4 Nov 2026 corrections (302 hand-fixed rows) were found this way: AGENT_CONTEXT.md section 7.6, P-51, P-52, F-42"),
        notes=["The user's own RTO and MAKE mapping columns beside a grid are their working data: see the playbook before treating a difference in a name as a defect."]),
    "sbi": dict(
        display_name="SBI General",
        scripts={"sbi_grid_to_config.py": dict(product="the broker grid: one wide rate sheet plus the high-end enabler and the declined lists",
            inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the broker grid workbook; the two premium-slab questions are answered with --pc-slab and --cv-slab (asked every month by decision)")},
            # the rebuild passes the slabs by NAME and asks nothing: positional answers stopped a user's run that asked other questions (30 Nov 2026); another month's slabs: --set pc-slab=... --set cv-slab=...
            recipe_named=["--pc-slab", "1L-3L", "--cv-slab", "3L-4.99L"])},
        user_managed_columns=["id", "remarks", "user_id"],
        naming="new_rto_list = the cluster name of the grid (cluster mode: 'MH - M'); in group mode SBI_OCT26_<cluster>; two-wheeler rows always carry user_id 2966 by decision, the user's own export may carry another id on them",
        where_logic_lives=[
            dict(topic="rules read from the notes of the grid", symbols=["read_rules", "RULE_TABLE", "read_fuel_declines", "read_uplifts", "read_declines", "note_scope", "STANDING_NOTES", "LAST_KNOWN"], how_to_extend="a rule is found by the words of its note and its number is taken from the note; the words it understands are used up and a number left over is flagged; a rule whose note has gone is asked about"),
            dict(topic="the blocks of the wide rate sheet", symbols=["RateTable", "GCV_BLOCKS", "find_cols", "Ctx"], how_to_extend="a block is found by header regexes over the chain of merged header texts, never by position; a labelled column that no rule reads is warned about"),
            dict(topic="declined make / model lists", symbols=["DECLINE_FINGERPRINT"], how_to_extend="a changed list is warned about so the portal's make groups get a look")],
        tracing=dict(grid_row_id="an output card is created by Ctx.add for one cluster and one labelled column; the label chain of that column and the cluster name are the grid position", hook="Ctx.add (one call per output card)", notes="emit_gcv, emit_pc, emit_taxi, emit_tw and the other emit_ functions call it per block"),
        notes=["Premium slabs are a monthly user decision (--pc-slab / --cv-slab); two-wheelers have no slab."]),
    "icici": dict(
        display_name="ICICI Lombard",
        scripts={"icici_grid_to_config.py": dict(product="four workbooks recognised by their sheets: the CV grid, the Private Car grid, the Two-Wheeler grid and the new Two-Wheeler grid",
            inputs={"--grid": dict(name="grid", kind="xlsx", required=True, repeatable=True, notes="once per workbook; each file is recognised by what its sheets say (classify_workbook); --cv-grid / --pc-grid / --tw-grid / --tw-new-grid are the explicit forms"),
                    })},
        user_managed_columns=["id", "remarks"],
        naming="new_rto_list = the grid's cluster name (GRID_RTO_NAMES=group writes the portal's group names of the user's uploads); insurer_vertical = ICICI-RB-Offline on every row by decision",
        where_logic_lives=[
            dict(topic="the cell language of the CV grid", symbols=["parse_cell", "regions", "classify_segment", "MakeNames", "note_mask", "twin_groups"], how_to_extend="a cell is read as typed clauses over boxes (policy, zero dep, places, body, makes, age); an unknown word refuses the cell into 'Not written', never a guess"),
            dict(topic="workbook recognition and product rows", symbols=["classify_workbook", "PI_TYPE_PC", "RATE_DECIMALS", "emit_cv", "emit_pc", "emit_tw_old", "emit_tw_new", "STANDING_NOTES"], how_to_extend="new sheets are found by header words; rates keep 8 decimals")],
        tracing=dict(grid_row_id="a CV card comes from one cluster and one segment header (emit_cv_cell gets the cluster, the header chain, the raw cell text and its location label); Private Car and two-wheeler cards come from their sheet's column titles", hook="emit_cv_cell (CV) and emit_pc / emit_tw_old / emit_tw_new", notes="Council Call cells are listed in their own sheet and never rated by decision"),
        notes=["The CV grid and the Private Car / two-wheeler workbooks have separate start dates (per-workbook date options)."]),
    "liberty": dict(
        display_name="Liberty General",
        scripts={"liberty_grid_to_config.py": dict(product="the branch grid: PC / TW comprehensive and SAOD, TW and PC SATP, CV below and above 7.5 T",
            inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the Liberty Branch Grid workbook; cells are fractions (x100); the Pan India Private Car rows are fixed by decision")})},
        user_managed_columns=["id", "remarks"],
        naming="new_rto_list = the master's group name: RTO_PREFIX of the sheet plus the geo, spaces -> underscore; the Pan India Private Car rows stay ALLINDIA; a geo the master lacks is flagged, never mapped",
        where_logic_lives=[dict(topic="sheet blocks, volume slabs and geos", symbols=["_blocks", "Block", "sheet_by_columns", "RTO_PREFIX", "STANDING_NOTES"], how_to_extend="blocks are found by the words of their headers; duplicate columns ask; the volume slab is a label of the block, not a position")],
        tracing=dict(grid_row_id="rows come per sheet block, per geo and per volume slab; the block object knows its sheet and its header words", hook="the block loop that turns one block into upload rows", notes="the unit is a fraction in the grid (0.25 = 25) and po = pi - 7"),
        notes=[]),
    "magma": dict(
        display_name="Magma General",
        scripts={"magma_grid_to_config.py": dict(product="the comprehensive grid plus the SATP grid",
            inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the comprehensive workbook (premium slabs are its sheet names)"),
                    "--satp": dict(name="satp", kind="any_workbook", required=True, notes="the SATP workbook (.xlsb or .xlsx)")})},
        user_managed_columns=["id", "remarks"],
        naming="new_rto_list = RTO_PREFIX plus the cluster name, spaces -> underscore; the cluster names of the grid equal the user's re-upload",
        where_logic_lives=[dict(topic="UW cluster tables and premium slabs", symbols=["find_uw_header", "Table", "slab_of", "_continues", "RTO_PREFIX", "STANDING_NOTES"], how_to_extend="the table is found by its header words and read relative to it; a blank row inside a table does not end it; the slab is read from the sheet name by words")],
        tracing=dict(grid_row_id="rows come per UW cluster row of a slab sheet; the Table object knows its header row and column offsets", hook="the loop that turns one table into upload rows", notes="cells are already percent"),
        notes=[]),
    "rsa": dict(
        display_name="Royal Sundaram (RSA)",
        scripts={
            "rsa_gcv4w_comp_to_config.py": dict(product="GCV 4W comprehensive: one sheet per region; the notes under each sheet carry the adjustments",
                inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the comprehensive workbook, one sheet per region (WEST / EAST / NORTH / SOUTH)")}),
            "rsa_pvtcar_to_config.py": dict(product="Private Car: four region sheets, the Top End Variant List and the Pvt Car STP sheet",
                inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the Private Car workbook")})},
        user_managed_columns=["id", "remarks"],
        naming="new_rto_list = RTO_PREFIX plus the cluster name (spaces and commas -> underscore; Private Car adds PVT_CAR_ or PVT_STP_CAR_ and follows CLUSTER_NAME_EXCEPTIONS); the master spells the Tata / Ashok make group TATA,Ashok",
        where_logic_lives=[
            dict(topic="GCV 4W notes under each region sheet", symbols=["read_rules", "P_NEW", "P_EFF", "P_VALID", "find_header", "_band_follows", "UNCHANGED_SHEETS", "STANDING_NOTES"], how_to_extend="several wordings per rule (3% lower, reduced by 3, deduction of three); every pattern uses up the words it understands and a number left over is flagged; add a pattern and a test in tests/rsa_tests_notes.py"),
            dict(topic="Private Car notes, top-variant makes and cluster names", symbols=["CLUSTER_NAME_EXCEPTIONS", "MAKES_TOP", "MAKES_OTHER", "OTHER_MAKES_NEW", "note_scope"], how_to_extend="the extra for the top-variant make group and the flat New rate are read from their notes; a new header spelling is a portal-group risk")],
        tracing=dict(grid_row_id="rows come per region sheet, per cluster row and per weight / premium band of the sheet; the sheet name and the cluster label are the grid position", hook="the loop that turns one cluster row into upload rows in each script", notes="the NORTH region-specific discount notes are flagged and not applied by decision"),
        notes=["The two RSA scripts share one playbook file; give the review flow the product that the verified CSV holds."]),
    "united": dict(
        display_name="United India Insurance",
        scripts={"united_commission_to_config.py": dict(product="the 'Revised commission structure' circular (Motor Department, Sub Annexures)",
            inputs={"--grid": dict(name="grid", kind="pdf_or_json", required=True, notes="the circular PDF; a scanned circular is read through a transcription .json found by the PDF's SHA-256 (or given instead); page one's scanned cover letter must be read by a person")})},
        user_managed_columns=["id", "remarks"],
        naming="state codes from STATE_CODES ('All States' = ALLINDIA); the portal's RTO groups differ per circular and come from CIRCULAR_GROUPS by the date the new column takes effect; user_id is empty by decision",
        where_logic_lives=[dict(topic="tables, sections, annexures and the Private Car table", symbols=["read_pdf", "extract_sections", "dispatch", "specs_for", "car_specs", "extract_car", "circular_groups", "CIRCULAR_GROUPS", "ANNEX3_GROUPS", "read_transcription", "_is_new_head", "master_checks", "STATE_CODES"], how_to_extend="cells are joined to their labels by POSITION in the PDF's boxes, never by text order; an annexure that is not in the document is not applied; a new circular gets its CIRCULAR_GROUPS entry")],
        tracing=dict(grid_row_id="a payout cell of the new column is joined to its states cell and its class / band labels; the section title and the band label identify it", hook="specs_for (the row specifications of one section) and emit (one specification becomes upload rows)", notes="rows that cite an annexure missing from the document are written for the whole state and flagged"),
        notes=["There is no grid_doctor layout check for PDFs."]),
    "indusind": dict(
        display_name="IndusInd General (Reliance General)",
        scripts={"indusind_grid_to_config.py": dict(product="the commercial-vehicle sheet of the TC / PO grid for brokers (other product sheets are listed, not converted)",
            inputs={"--grid": dict(name="grid", kind="xlsx", required=True, notes="the broker grid workbook; a layout generation is recognised by its headers, not by its sheet name")})},
        user_managed_columns=["id", "remarks"],
        naming="new_rto_list = the bare region name (cluster rule); GRID_RTO_NAMES=group writes the RELIANCE_SEPT26_<region> names; the make groups are the master's own taxi groups",
        where_logic_lives=[dict(topic="the merged header and its columns", symbols=["find_anchor", "RateTable", "classify_chain", "MAKE_SETS", "STANDING_NOTES"], how_to_extend="a header text is classified by its words and every word is used up; a word nobody understands refuses that column (warned, listed in Unread parts), never a guess")],
        tracing=dict(grid_row_id="rows come per region and per classified payout column; the region name and the header chain are the grid position", hook="the loop that turns one region row into its 157 cards", notes="hygiene recoveries and specific deals flag every row by the user's decision"),
        notes=[]),
}
