export const meta = {
  name: 'rsa-review',
  description: "Royal Sundaram (RSA): compare the generated CSV with your manually verified CSV, find where the converters fell short, fix them by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of Royal Sundaram (RSA)",
}

// Royal Sundaram (RSA): scripts rsa_gcv4w_comp_to_config.py, rsa_pvtcar_to_config.py.  Inputs by name (rsa_gcv4w_comp_to_config.py: grid; rsa_pvtcar_to_config.py: grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/rsa.json, .claude/skills/rsa-grid/SKILL.md and RSA_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).  Give args.script: this insurer has two scripts.
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'rsa' }))
