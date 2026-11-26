export const meta = {
  name: 'sbi-review',
  description: "SBI General: compare the generated CSV with your manually verified CSV, find where the converter fell short, fix it by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of SBI General",
}

// SBI General: scripts sbi_grid_to_config.py.  Inputs by name (sbi_grid_to_config.py: grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/sbi.json, .claude/skills/sbi-grid/SKILL.md and SBI_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'sbi' }))
