export const meta = {
  name: 'shriram-review',
  description: "Shriram General (SGIC): compare the generated CSV with your manually verified CSV, find where the converters fell short, fix them by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of Shriram General (SGIC)",
}

// Shriram General (SGIC): scripts shriram_broker_grid_to_config.py, shriram_2w_to_config.py.  Inputs by name (shriram_broker_grid_to_config.py: grid, addendum; shriram_2w_to_config.py: grid, broker_grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/shriram.json, .claude/skills/shriram-grid/SKILL.md and SHRIRAM_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).  Give args.script: this insurer has two scripts.
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'shriram' }))
