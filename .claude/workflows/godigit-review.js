export const meta = {
  name: 'godigit-review',
  description: "Go Digit General: compare the generated CSV with your manually verified CSV, find where the converter fell short, fix it by rules, sync the skill and playbook, and verify",
  whenToUse: "You have, for one month and one product: the manually verified CSV, the generated CSV and the raw grid of Go Digit General",
}

// Go Digit General: scripts godigit_agency_to_config.py.  Inputs by name (godigit_agency_to_config.py: grid).
// Everything specific to this insurer is in tools/insurer_review/profiles/godigit.json, .claude/skills/godigit-grid/SKILL.md and GODIGIT_GRID.md.
// args: see insurer-review-engine.js (mode audit | fix | full, verified, generated, inputs, from_date, to_date, ref, answers, env, decisions ...).
return await workflow('insurer-review-engine', Object.assign({}, args || {}, { insurer: 'godigit' }))
