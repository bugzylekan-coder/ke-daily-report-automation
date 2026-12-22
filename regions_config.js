/*
 * regions_config.js
 * --------------------------------------------------------------------------
 * Single place for the regional split of the dashboard.
 *
 * From 9 December 2026 Zaria region was carved out of Kaduna region, giving
 * five regions. Every 33kV feeder under Zaria TS ('33KV Reading' rows 32-39,
 * subtotal Z40) and every 11kV feeder of the SABON GARI, ZARIA CITY and SAMARU
 * area offices belongs to Zaria.
 *
 * Reports dated before ZARIA_FROM keep Zaria inside Kaduna (the Zaria column of
 * Load Monitoring stays blank for those days).
 *
 * Load Monitoring layout (LM below; region order KADUNA, ZAMFARA, SOKOTO, KEBBI, ZARIA):
 *   rows 1-5   live block A-H (B..F regions, G total, H GWh);
 *              month-to-date summary N (label) / O (MWh) / P (GWh)
 *   rows 8-49  this month   Actual B..F | spacer G | Day H, MYTO I..M
 *              last month   Day P, Actual Q..U | spacer V | Day W, MYTO X..AB
 *   (blank spacer columns G and V added 10 Dec 2026)
 * --------------------------------------------------------------------------
 */
const ZARIA_FROM = '2026-12-09';               // first report date with five regions

const REGIONS = ['KADUNA', 'ZAMFARA', 'SOKOTO', 'KEBBI', 'ZARIA'];

// MYTO share of the day's allocation ('HOURLY LOAD'!$C$27), in percent.
// The real shares are not in the repo: set them in config.local.json (see
// config.js). Each set of five values must add up to 100.
const CONFIG = require('./config');
const MYTO_PROVISIONAL = false;
const MYTO_PC = CONFIG.mytoPercent;
const MYTO_PC_BEFORE_ZARIA = CONFIG.mytoPercentBeforeZaria;

const ZARIA_33KV = [
  '33KV PZ', '33KV KUDAN', '33KV SOBA', '33KV KOFAN DOKA', '33KV HANWA',
  '33KV AVIATION', '33KV ZARIA WATER WORKS (DEDICATED)', '33KV MAKARFI',
];
const ZARIA_11KV = [
  '11KV GRA ZAR', '11KV CANTEEN', '11KV SABON GARIN ZAR', '11KV WUSASA', '11KV ZARIA CITY',
  '11KV TEACHING HOSPITAL ZAR', '11KV GASKIYA', '11KV KOFAN KIBO', '11KV DAM', '11KV ABU',
  '11KV NNPC ZAR', '11KV SAMARU', '11KV SHIKA', '11KV MAKARFI',
];
const ZARIA_AREAS = ['SABON GARI', 'ZARIA CITY', 'SAMARU'];

const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
const Z33 = new Set(ZARIA_33KV.map(norm));
const ZAREA = new Set(ZARIA_AREAS.map(norm));

// iso = 'YYYY-MM-DD'
const zariaActive = iso => String(iso) >= ZARIA_FROM;
const isoOf = (day, monthIdx, year) =>
  `${year}-${String(monthIdx + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
const mytoPc = iso => (zariaActive(iso) ? MYTO_PC : MYTO_PC_BEFORE_ZARIA);

// Region of an interruption record from its feeder / area office, or null when
// the Zaria rule does not apply (the caller keeps its own region then).
function zariaRegionOf(iso, feeder, area) {
  if (!zariaActive(iso)) return null;
  if (Z33.has(norm(feeder)) || ZAREA.has(norm(area))) return 'ZARIA';
  return null;
}

// Load Monitoring column letters (see the header comment)
const LM = {
  ACT: ['B', 'C', 'D', 'E', 'F'],          // this month's actual
  MYT: ['I', 'J', 'K', 'L', 'M'],          // this month's MYTO
  PACT: ['Q', 'R', 'S', 'T', 'U'],         // last month's actual
  PMYT: ['X', 'Y', 'Z', 'AA', 'AB'],       // last month's MYTO
  SUM_LABEL: 'N', SUM_VAL: 'O', SUM_GWH: 'P',   // rows 2-5 month-to-date summary
  PREV_LABEL: 'P',                          // last month's ledger day/label column
};

module.exports = {
  LM, ZARIA_FROM, REGIONS, MYTO_PROVISIONAL, MYTO_PC, MYTO_PC_BEFORE_ZARIA,
  ZARIA_33KV, ZARIA_11KV, ZARIA_AREAS, zariaActive, isoOf, mytoPc, zariaRegionOf,
};
