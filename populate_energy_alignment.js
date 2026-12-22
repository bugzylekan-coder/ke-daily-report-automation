#!/usr/bin/env node
/*
 * populate_energy_alignment.js
 * --------------------------------------------------------------------------
 * Populate ENERGY_ALIGNMENT_<MONTH>_2026.xlsx from load-reading sources using ExcelJS.
 *
 * Usage:
 *   node populate_energy_alignment.js [last_day]
 *   e.g. node populate_energy_alignment.js 30
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

// At a month rollover: copy the previous month's workbook to the new name, then
// move these four constants on. The first run converts the inherited identity
// (day tabs, VLOOKUP tab refs, title) - see convertIdentity() below.
const MONTH_NAME = 'December';
const MONTH_MM = '12';
const PREV_NAME = 'November';
const PREV_MM = '11';

const ROOT = __dirname;
const WB_PATH = path.join(ROOT, 'output', `ENERGY_ALIGNMENT_${MONTH_NAME.toUpperCase()}_2026.xlsx`);
const S33_PATH = path.join(ROOT, 'sources', '33kV.xlsx');
const S11_PATH = path.join(ROOT, 'sources', '11kV.xlsx');

const ALIAS_33 = {
  '33KV GWAGWADA LEG': '33KV GWAGWADA',
  '33KV TURUNKU/IGAAI LEG': '33KV TURUNKU/IGABI LEG',
};
const ALIAS_11 = {
  '11KV NTA': '11KV NTA SOK',
  'STARTIMES': '11KV STARTIMES SOK',
  '11KV STARTIMES': '11KV STARTIMES SOK',
  'L': '11KV MAKARFI ROAD',
};
const BLANK_33 = new Set([
  '33KV OLAM AR', '33KV AIRPORT (TRAPCO) LEG',
  '33KV KUDAN AR', '33KV KWARE LEG',
]);

const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').replace(/-+$/, '').trim().toUpperCase();

const is33Feeder = name => name.startsWith('33KV') || name === 'T2A' || name === 'T2B';

function cellVal(c) {
  const v = c.value;
  if (v && typeof v === 'object') {
    if ('result' in v) return v.result;
    if ('text' in v) return v.text;
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    return null;
  }
  return v;
}

// Convert a workbook inherited from the previous month onto this month's
// identity: rename the DD-<PREV_MM>-26 day tabs, repoint the summary sheets'
// VLOOKUPs at the renamed tabs, and retitle the Energy Alignment sheet. This is
// idempotent - once converted there is nothing left matching PREV_MM, so every
// later run of the month is a no-op.
function convertIdentity(wb) {
  const dayTab = new RegExp(`^(\\d\\d)-${PREV_MM}-26$`);
  let renamed = 0;
  for (const ws of wb.worksheets) {
    const m = ws.name.match(dayTab);
    if (m) { ws.name = `${m[1]}-${MONTH_MM}-26`; renamed++; }
  }

  const refRe = new RegExp(`(\\d\\d)-${PREV_MM}-26`, 'g');
  let remapped = 0;
  for (const name of ['HoS', 'Avrg Load', 'Peak Load', 'Energy(MWHr)']) {
    const ws = wb.getWorksheet(name);
    if (!ws) continue;
    ws.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        const v = cell.value;
        // a formula arrives as { formula, result }; plain text as a string
        if (v && typeof v === 'object' && typeof v.formula === 'string') {
          if (!v.formula.includes(`-${PREV_MM}-26`)) return;
          cell.value = { formula: v.formula.replace(refRe, `$1-${MONTH_MM}-26`), result: v.result };
          remapped++;
        } else if (typeof v === 'string' && v.includes(`-${PREV_MM}-26`)) {
          cell.value = v.replace(refRe, `$1-${MONTH_MM}-26`);
          remapped++;
        }
      });
    });
  }

  const ea = wb.getWorksheet('Energy Alignment');
  if (ea) {
    const a1 = ea.getCell('A1').value;
    if (typeof a1 === 'string' && a1.includes(PREV_NAME)) {
      ea.getCell('A1').value = a1.split(PREV_NAME).join(MONTH_NAME);
    }
  }

  if (renamed || remapped) {
    console.log(`Identity: renamed ${renamed} day tab(s), remapped ${remapped} formula ref(s) ` +
                `from ${PREV_NAME} (${PREV_MM}) to ${MONTH_NAME} (${MONTH_MM})`);
  }
}

async function runEA(lastDay) {
  if (!lastDay) {
    const yest = new Date();
    yest.setDate(yest.getDate() - 1);
    lastDay = yest.getDate();
  }

  console.log(`Populating Energy Alignment for ${MONTH_NAME} days 1..${lastDay}`);

  const wb33 = new ExcelJS.Workbook();
  await wb33.xlsx.readFile(S33_PATH);
  const wb11 = new ExcelJS.Workbook();
  await wb11.xlsx.readFile(S11_PATH);

  function src_33(day) {
    const ws = wb33.getWorksheet('Day' + day);
    if (!ws) return null;
    const out = new Map();
    for (let r = 3; r <= ws.rowCount; r++) {
      const f = norm(cellVal(ws.getCell(r, 2)));
      if (!is33Feeder(f)) continue;
      const hours = [];
      for (let c = 3; c <= 26; c++) hours.push(cellVal(ws.getCell(r, c)));
      out.set(f, hours);
    }
    return out;
  }

  function src_11(day) {
    const ws = wb11.getWorksheet('Day' + day);
    if (!ws) return null;
    const out = new Map();
    for (let r = 2; r <= ws.rowCount; r++) {
      let f = norm(cellVal(ws.getCell(r, 3)));
      if (ALIAS_11[f]) f = ALIAS_11[f];
      if (!f.startsWith('11KV')) continue;
      const area = norm(cellVal(ws.getCell(r, 2)));
      const hours = [];
      for (let c = 5; c <= 28; c++) hours.push(cellVal(ws.getCell(r, c)));
      out.set(area + '|' + f, hours);
      if (!out.has(f)) out.set(f, hours);
    }
    return out;
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(WB_PATH);

  convertIdentity(wb);

  const dayTabs = wb.worksheets
    .map(w => w.name)
    .filter(n => new RegExp('^\\d\\d-' + MONTH_MM + '-26$').test(n))
    .sort();

  const populated = [];
  const blanked = [];
  const unmatched = {};

  for (const tab of dayTabs) {
    const day = parseInt(tab.slice(0, 2), 10);
    const ws = wb.getWorksheet(tab);
    const d33 = day <= lastDay ? src_33(day) : null;
    const d11 = day <= lastDay ? src_11(day) : null;
    const active = (day <= lastDay && d33 !== null && d11 !== null);

    let n33 = 0, n11 = 0;
    for (let r = 2; r <= ws.rowCount; r++) {
      const c = norm(cellVal(ws.getCell(r, 3)));
      if (!is33Feeder(c) && !c.startsWith('11KV')) continue;

      for (let col = 5; col <= 28; col++) {
        ws.getCell(r, col).value = null;
      }

      if (!active) continue;

      if (is33Feeder(c)) {
        if (BLANK_33.has(c)) continue;
        const key = ALIAS_33[c] || c;
        const hours = d33.get(key);
        if (!hours) {
          (unmatched[day] = unmatched[day] || []).push(c);
          continue;
        }
        for (let i = 0; i < 24; i++) {
          ws.getCell(r, 5 + i).value = hours[i];
        }
        n33++;
      } else {
        const area = norm(cellVal(ws.getCell(r, 2)));
        const hours = d11.get(area + '|' + c) || d11.get(c);
        if (!hours) {
          (unmatched[day] = unmatched[day] || []).push(c);
          continue;
        }
        for (let i = 0; i < 24; i++) {
          ws.getCell(r, 5 + i).value = hours[i];
        }
        n11++;
      }
    }

    if (active) populated.push({ day, n33, n11 });
    else blanked.push(day);
  }

  await wb.xlsx.writeFile(WB_PATH);
  console.log(`Saved -> ${WB_PATH}`);
  console.log('Populated days:', populated.map(p => `Day ${p.day} (33KV:${p.n33}, 11KV:${p.n11})`).join(', '));
  console.log('Blanked days:', blanked);
  if (Object.keys(unmatched).length > 0) {
    console.log('Unmatched feeders:', unmatched);
  } else {
    console.log('Unmatched feeders: 0');
  }
}

const argDay = process.argv[2] ? parseInt(process.argv[2], 10) : null;
runEA(argDay).catch(err => {
  console.error('Error in Energy Alignment:', err);
  process.exit(1);
});
