import fs from 'node:fs';
import path from 'node:path';
import { createAdvisor } from './src/advisor.js';
import { createApp } from './src/app.js';
import { advisorSettings, config } from './src/config.js';

function die(message) {
  console.error(`\nCannot start: ${message}\n`);
  process.exit(1);
}

if (!config.appPassword && !config.insecure) {
  die('set GRID_APP_PASSWORD (the one password of the app). For local development only you can set GRID_APP_INSECURE=1 instead: no password, and the server listens on 127.0.0.1 only.');
}
if (config.appPassword && config.appPassword.length < 8) die('GRID_APP_PASSWORD must have at least 8 characters.');
if (!fs.existsSync(path.join(config.gridTools, 'liberty_grid_to_config.py'))) die(`the converter scripts were not found in ${config.gridTools} (set GRID_TOOLS_DIR).`);
if (path.isAbsolute(config.python) && !fs.existsSync(config.python)) die(`the Python interpreter ${config.python} does not exist (set PYTHON).`);

const wanted = advisorSettings({
  on: process.env.ADVISOR === '1',
  provider: process.env.ADVISOR_PROVIDER, apiKey: process.env.ADVISOR_API_KEY, baseUrl: process.env.ADVISOR_BASE_URL, model: process.env.ADVISOR_MODEL,
  anthropicKey: process.env.ANTHROPIC_API_KEY, anthropicBaseUrl: process.env.ANTHROPIC_BASE_URL,
  fallback: {
    provider: process.env.ADVISOR_FALLBACK_PROVIDER, apiKey: process.env.ADVISOR_FALLBACK_API_KEY,
    baseUrl: process.env.ADVISOR_FALLBACK_BASE_URL, model: process.env.ADVISOR_FALLBACK_MODEL,
  },
});
for (const warning of wanted.warnings) console.warn(warning);
const advisor = wanted.options ? createAdvisor(wanted.options) : null;
if (advisor) {
  const { provider, fallback } = wanted.options;
  console.log(`Advisor on (${provider}${fallback ? `, with a ${fallback.provider} fallback` : ''}): cards memory cannot answer may carry a suggestion${config.advisorAutoApply ? '.' : ' (never applied by itself).'}`);
}
if (config.advisorAutoApply) {
  console.log(advisor
    ? `Auto-apply on: a suggestion with ${Math.round(config.advisorAutoThreshold * 100)}% confidence or more, within the safety limits, answers its card for that job only. Check the upload before using it.`
    : 'ADVISOR_AUTO_APPLY=1 does nothing while the advisor is off.');
}
const { app, agent, masters } = createApp({ config, advisor });
const host = process.env.HOST || (config.insecure ? '127.0.0.1' : '0.0.0.0');
const server = app.listen(config.port, host, () => {
  console.log(`Grid agent on http://${host === '0.0.0.0' ? 'localhost' : host}:${config.port}  (converters: ${config.gridTools}, data: ${config.dataDir})`);
  if (config.insecure) console.log('GRID_APP_INSECURE=1: no password is asked. Use this on your own computer only.');
  masters.ensure().then((m) => {
    if (!m.loaded()) console.warn('Warning: the master lists (RTO / make-model) could not be read from the master folder; names cannot be checked or mapped until they can.');
  });
});

server.requestTimeout = 15 * 60 * 1000;          // a 150 MB upload over a slow line takes longer than node's default 5 minutes

async function stop() {
  console.log('\nStopping: waiting for the running jobs to finish their current run...');
  server.close();
  const timer = setTimeout(() => process.exit(0), 60 * 1000);
  timer.unref();
  await agent.idle();
  process.exit(0);
}
process.on('SIGINT', stop);
process.on('SIGTERM', stop);
