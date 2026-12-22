/*
 * config.js
 * --------------------------------------------------------------------------
 * Loads the settings that must not be committed: email recipients, signature,
 * Google Sheet ID, MYTO shares and tariff.
 *
 * Copy config.example.json to config.local.json and fill in the real values.
 * config.local.json is git-ignored. Without it the example values are used, so
 * the scripts still run, but regional MYTO, revenue and recipients are NOT real.
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');

const LOCAL = path.join(__dirname, 'config.local.json');
const EXAMPLE = path.join(__dirname, 'config.example.json');

const read = p => JSON.parse(fs.readFileSync(p, 'utf8'));
const hasLocal = fs.existsSync(LOCAL);
if (!hasLocal) console.warn('config.local.json not found: using PLACEHOLDER values from config.example.json.');
const config = { ...read(EXAMPLE), ...(hasLocal ? read(LOCAL) : {}) };

for (const key of ['mytoPercent', 'mytoPercentBeforeZaria']) {
  const sum = Object.values(config[key]).reduce((a, b) => a + b, 0);
  if (Math.abs(sum - 100) > 1e-6) throw new Error(`${key} must add up to 100 (now ${sum})`);
}

module.exports = config;
