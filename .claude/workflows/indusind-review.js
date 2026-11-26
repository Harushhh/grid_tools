export const meta = {
  name: 'indusind-review',
  description: "IndusInd General (Reliance General): compare the generated CSV with your manually verified CSV, find where the converter fell short, fix it by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of IndusInd General (Reliance General)",
}

// IndusInd General (Reliance General): scripts indusind_grid_to_config.py.  Inputs by name (indusind_grid_to_config.py: grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/indusind.json, .claude/skills/indusind-grid/SKILL.md and INDUSIND_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'indusind' }))
