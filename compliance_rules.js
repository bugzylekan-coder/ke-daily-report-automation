/*
 * compliance_rules.js
 * --------------------------------------------------------------------------
 * Rules shared by the two places that compute supply compliance:
 * populate_dashboard.js (the workbook's Supply Compliance sheet) and
 * extract.js (the HTML dashboard and the email). They must agree, so the rules
 * live here rather than being written twice.
 *
 * TIED FEEDERS. When a feeder's load is carried on another feeder, operations
 * write "TIED TO <feeder>" across its hourly cells instead of readings. The
 * feeder then shows 0 hours of supply and used to be scored "Not Complied",
 * which reads as a supply failure when it is nothing of the sort - there is
 * simply no separate reading to judge. Those feeders are now excluded from
 * both the numerator and the denominator, and their remark says why.
 *
 * NAME ALIASES. A few feeders are spelled differently in the load-reading
 * sheets and the compliance listing, so the lookup missed and the feeder was
 * scored at 0 hours. Aliases map the variants onto one key.
 * --------------------------------------------------------------------------
 */

const norm = s => String(s == null ? '' : s).replace(/\s+/g, ' ').replace(/-+$/, '').trim().toUpperCase();

// misspelling in the source -> the name the compliance listing uses
const ALIASES = {
  '11KV GOVERNMNET HOUSE ZAM': '11KV GOVERNMENT HOUSE ZAM',
  '11KV GOVERNMENT HOUSE ZAM': '11KV GOVERNMENT HOUSE ZAM',
};

const canon = s => ALIASES[norm(s)] || norm(s);

// A reading row is "tied" when its hourly cells carry the TIED TO marker
// instead of numbers. `cells` is the row's 24 hourly values.
const TIED_RE = /\bTIED\b/i;
function isTiedRow(cells) {
  return (cells || []).some(v => typeof v === 'string' && TIED_RE.test(v));
}

const TIED_REMARK = 'Tied - carried on another feeder';

module.exports = { norm, canon, ALIASES, isTiedRow, isTied: isTiedRow, TIED_REMARK };
