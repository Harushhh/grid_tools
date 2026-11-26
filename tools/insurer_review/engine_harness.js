// Runs the review ENGINE (a workflow script) with FAKE agents, so that the control flow of a review - intake, audit, analysis, the decisions only a person can make, fix, docs, verify, the guards and
// the repair rounds - is tested without a model and without a single token.  The real agents are only as good as their prompts, so the prompts are recorded too: a test can assert what an agent is told.
//
//   node engine_harness.js <engine.js> <scenario.json>
//
// scenario = { "args": { ... },                          the args of the workflow, as the Workflow tool would pass them
//              "agents": { "<label>": <answer> } }       the fake answer of the agent with this label; "<prefix>*" answers every label that starts with the prefix (the longest prefix wins);
//                                                        an answer that is a LIST gives one answer per call (the last one repeats); {"$null": true} = the agent died (null); {"$throw": "text"} = the call throws
// Prints ONE json line: { "result": what the engine returned, "error": text or null, "calls": [{label, phase, effort, schema, prompt}], "phases": [...], "logs": [...] }
'use strict'
const fs = require('fs')
const vm = require('vm')

const [, , enginePath, scenarioPath] = process.argv
if (!enginePath || !scenarioPath) {
  console.error('usage: node engine_harness.js <engine.js> <scenario.json>')
  process.exit(2)
}
// the engine is a workflow script: `export const meta = {...}` then a body with top-level await / return; run it as the body of an async function with the hooks as parameters
const source = fs.readFileSync(enginePath, 'utf8').replace(/^export\s+const\s+meta\s*=/m, 'const meta =')
const scenario = JSON.parse(fs.readFileSync(scenarioPath, 'utf8'))
const calls = []
const phases = []
const logs = []
const used = {}

function answerFor(label) {
  const table = scenario.agents || {}
  let key = Object.prototype.hasOwnProperty.call(table, label) ? label : null
  if (key === null) {
    const stars = Object.keys(table).filter((k) => k.endsWith('*') && label.startsWith(k.slice(0, -1))).sort((a, b) => b.length - a.length)
    key = stars.length ? stars[0] : null
  }
  if (key === null) throw new Error('the scenario has no fake answer for the agent "' + label + '"')
  let v = table[key]
  if (Array.isArray(v)) {
    const i = Math.min(used[key] || 0, v.length - 1)
    used[key] = (used[key] || 0) + 1
    v = v[i]
  }
  return v
}

async function agent(prompt, opts) {
  opts = opts || {}
  const label = opts.label || 'agent'
  calls.push({ label, phase: opts.phase || null, effort: opts.effort || null, schema: opts.schema ? Object.keys(opts.schema.properties || {}) : null, prompt })
  const v = answerFor(label)
  if (v && v.$throw) throw new Error(v.$throw)
  if (v && v.$null) return null
  return JSON.parse(JSON.stringify(v))                    // the engine gets its own copy, as it gets a fresh object from a real agent
}

async function parallel(thunks) {
  return Promise.all(thunks.map(async (t) => { try { return await t() } catch (e) { return null } }))
}

async function pipeline(items, ...stages) {
  return Promise.all(items.map(async (item, i) => {
    try {
      let prev = item
      for (const s of stages) prev = await s(prev, item, i)
      return prev
    } catch (e) { return null }
  }))
}

let fn
try {
  fn = vm.runInThisContext('(async function (args, agent, parallel, pipeline, phase, log, workflow, budget) {\n' + source + '\n})', { filename: enginePath })
} catch (e) {
  process.stdout.write(JSON.stringify({ result: null, error: 'SYNTAX: ' + String(e && e.message || e), calls, phases, logs }) + '\n')
  process.exit(1)
}

;(async () => {
  let result = null
  let error = null
  try {
    result = await fn(
      scenario.args, agent, parallel, pipeline,
      (t) => { phases.push(String(t)) },
      (m) => { logs.push(String(m)) },
      async () => { throw new Error('workflow() is not available in the harness') },
      { total: null, spent: () => 0, remaining: () => Infinity },
    )
  } catch (e) {
    error = String(e && e.message || e)
  }
  process.stdout.write(JSON.stringify({ result, error, calls, phases, logs }) + '\n')
})()
