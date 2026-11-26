export const meta = {
  name: 'icici-review',
  description: "ICICI Lombard: compare the generated CSV with your manually verified CSV, find where the converter fell short, fix it by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of ICICI Lombard",
}

// ICICI Lombard: scripts icici_grid_to_config.py.  Inputs by name (icici_grid_to_config.py: grid, cv-grid, pc-grid, tw-grid, tw-new-grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/icici.json, .claude/skills/icici-grid/SKILL.md and ICICI_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'icici' }))
