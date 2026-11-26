export const meta = {
  name: 'united-review',
  description: "United India Insurance: compare the generated CSV with your manually verified CSV, find where the converter fell short, fix it by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of United India Insurance",
}

// United India Insurance: scripts united_commission_to_config.py.  Inputs by name (united_commission_to_config.py: grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/united.json, .claude/skills/united-grid/SKILL.md and UNITED_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'united' }))
