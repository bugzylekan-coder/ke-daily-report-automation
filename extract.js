// Reusable extraction for the KE Network HTML report.
// Reads a built KE_Network_Dashboard_<date>.xlsx workbook and returns the data
// object consumed by report_template.html / generate_report.js.
// Usage as module:  const { extractWorkbook } = require('./extract');
// Usage as CLI:     node extract.js "output/KE_Network_Dashboard_16 JUNE 2026.xlsx"
const ExcelJS = require('exceljs');
const { canon, isTiedRow, TIED_REMARK } = require('./compliance_rules');

function num(c){
  if (c == null) return null;
  let x = c.value;
  if (x == null) return null;
  if (typeof x === 'number') return x;
  if (x instanceof Date) return (x.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
  if (typeof x === 'object'){ if (typeof x.result === 'number') return x.result; return null; }
  const s = String(x).trim();
  if (/^[-+]?[\d,]*\.?\d+$/.test(s)) {
    const n = Number(s.replace(',', '.'));
    return Number.isFinite(n) ? n : null;
  }
  return null;
}
function txt(c){
  if (c == null) return '';
  let x = c.value;
  if (x == null) return '';
  if (x instanceof Date) return x.toISOString();
  if (typeof x === 'object'){
    if (x.result !== undefined) return String(x.result);
    if (x.text !== undefined) return x.text;
    if (x.richText) return x.richText.map(r=>r.text).join('');
    return '';
  }
  return String(x).trim();
}
const round = (n,d=2)=> n==null?null:Math.round(n*10**d)/10**d;
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];

// Leg/section "feeders" whose load is already captured inside a parent feeder's
// reading. Counting them again double-counts energy, so they are EXCLUDED from the
// Load-Reading energy report: 33kV feeder ranking/detail, energy-by-band shares and
// area-office energy. This is an analysis-level exclusion only — the raw 33KV Reading
// sheet still holds their actual hourly readings.
const EXCLUDE_33 = new Set(['GWAGWADA','KACHIA LEG','TURUNKU/IGABI LEG','DANMANI LEG']);
const normFeeder = s => String(s==null?'':s).replace(/^33KV\s*/i,'').replace(/\s+/g,' ').trim().toUpperCase();
const isExcluded33 = name => EXCLUDE_33.has(normFeeder(name));

function isoFromCell(c){
  const v = c && c.value;
  if (v instanceof Date) return v.getUTCFullYear()+'-'+String(v.getUTCMonth()+1).padStart(2,'0')+'-'+String(v.getUTCDate()).padStart(2,'0');
  const s = txt(c);
  const m = s && s.match(/(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : null;
}

async function extractWorkbook(workbookPath, isoDateFallback){
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(workbookPath);
  const out = {};

  const r33 = wb.getWorksheet('33KV Reading');
  const hl  = wb.getWorksheet('HOURLY LOAD');
  const lm  = wb.getWorksheet('Load Monitoring');
  // last month's actual ledger: Q..U (cols 17-21) since the spacer columns were
  // added on 10 Dec 2026; P..T (16-20) in workbooks published before that
  const spaced = String(lm.getCell('H9').value || '').trim() === 'Region';
  const PREV_C = spaced ? [17, 18, 19, 20, 21] : [16, 17, 18, 19, 20];
  const oi  = wb.getWorksheet('Offtake and interruption');

  // ---- report date (Offtake&interruption G1) ----
  const iso = isoFromCell(oi.getCell(1,7)) || isoDateFallback;
  const [Y,M,D] = iso.split('-').map(Number);
  const dLocal = new Date(Y, M-1, D);                 // local midnight -> stable weekday
  // Previous month, used ONLY for the month name/year labels. Day 0 of the current month
  // = the last day of the previous month, so this never overflows the way (Y, M-2, D) does
  // — e.g. 31 July with (Y, M-2, 31) becomes 31 June, which JS rolls forward to 1 July and
  // mislabels the comparison month as "July". (auto year rollover still handled)
  const prev = new Date(Y, M-1, 0);

  // ---- hour labels ----
  const hourLabels = [];
  for (let r=3; r<=26; r++) hourLabels.push(txt(r33.getCell(r,32)).replace(/\s+/g,' ').trim());
  out.hourLabels = hourLabels;

  // ---- hourly load vs myto vs generation/allocation ----
  const hourly = [];
  for (let r=3; r<=26; r++) hourly.push({ load: round(num(hl.getCell(r,2))), myto: round(num(hl.getCell(r,3))) });
  for (let i=0;i<24;i++){
    const col=i+2;
    hourly[i].generation = round(num(r33.getCell(86,col)));
    hourly[i].allocation = round(num(r33.getCell(85,col)));
    hourly[i].label = hourLabels[i] || '';
  }
  out.hourly = hourly;

  // ---- KPI summary ----
  // Hours with no load reading (e.g. a grid collapse) count as zero supply,
  // and peak/min labels come from the real hour index, not the filtered list.
  const withLoad = hourly.map((h,i)=>i).filter(i=>hourly[i].load!=null);
  const loads = withLoad.map(i=>hourly[i].load);
  const noLoadIdx = withLoad.length ? hourly.map((h,i)=>i).filter(i=>hourly[i].load==null || hourly[i].load===0) : [];
  const peak = Math.max(...loads);
  const min = noLoadIdx.length ? 0 : Math.min(...loads);
  const avg = noLoadIdx.length ? loads.reduce((a,b)=>a+b,0)/24 : loads.reduce((a,b)=>a+b,0)/loads.length;
  const spanLabel = idx => { if (!idx.length) return ''; const parts=[]; let st=idx[0], pv=idx[0];
    const lbl=(x,y)=>{ const f=String(hourLabels[x]||'').split(' - ')[0], t=String(hourLabels[y]||'').split(' - ')[1]||''; return t?f+' - '+t:f; };
    for (const i of idx.slice(1).concat([null])) { if (i===pv+1) { pv=i; continue; } parts.push(lbl(st,pv)); st=pv=i; }
    return parts.join(', '); };
  out.summary = {
    date: iso,
    weekday: dLocal.toLocaleDateString('en-GB',{weekday:'long'}),
    dateLong: dLocal.toLocaleDateString('en-GB',{day:'2-digit',month:'long',year:'numeric'}),
    curMonthName: MONTHS[M-1],
    prevMonthName: MONTHS[prev.getMonth()],
    curMonthLabel: MONTHS[M-1]+' '+Y,
    prevMonthLabel: MONTHS[prev.getMonth()]+' '+prev.getFullYear(),
    totalEnergy: round(num(r33.getCell(84,26))),
    mytoAllocation: round(num(r33.getCell(85,26))),
    peakLoad: round(peak),
    minLoad: round(min),
    avgLoad: round(avg),
    loadFactor: round(avg/peak*100,1),
    peakHour: hourLabels[withLoad[loads.indexOf(peak)]],
    minHour: noLoadIdx.length ? spanLabel(noLoadIdx) : hourLabels[withLoad[loads.indexOf(min)]],
    noLoadHours: noLoadIdx.length,
    noLoadSpan: spanLabel(noLoadIdx),
    genAvg: round(hourly.reduce((a,b)=>a+(b.generation||0),0)/24),
    cumMTD: round((()=>{ let s=0; for(let r=11;r<=10+D;r++) for(let c=2;c<=6;c++) s+=num(lm.getCell(r,c))||0; return s; })()),
    cumPrevMTD: round((()=>{ let s=0; for(let r=11;r<=10+D;r++) for(const c of PREV_C) s+=num(lm.getCell(r,c))||0; return s; })()),
    mtdVariance: null,
  };
  const sm = out.summary;
  sm.energyDiff = round(sm.totalEnergy - sm.mytoAllocation);
  sm.energyDiffPct = round(sm.energyDiff / sm.mytoAllocation * 100);
  sm.mtdVariance = round(sm.cumMTD - sm.cumPrevMTD);
  sm.mtdVariancePct = sm.cumPrevMTD ? round(sm.mtdVariance / sm.cumPrevMTD * 100) : null;

  // ---- region actual vs MYTO ----
  // Load Monitoring B3:E3 (Actual) group the '33KV Reading' injection subtotals into states:
  //   KADUNA ='33KV Reading'!Z16+Z31+Z40+Z83 | ZAMFARA =Z48+Z61 | SOKOTO =Z56 | KEBBI =Z73+Z78
  // Those subtotal cells are themselves =SUM(Z..) over their feeder rows and, like every
  // formula in the book, carry NO cached result after populate_dashboard.js rewrites the sheet
  // via JSZip — so resolve each reference down to the leaf feeder rows, which DO hold cached
  // numbers. Following the sheet's own formula keeps this correct if the grouping is re-cut.
  // B4:E4 (Myto) remains a flat percentage of the day allocation ('HOURLY LOAD'!$C$27*n%).
  // From 2026-12-09 ZARIA (Zaria TS, Z40) is a fifth region in column F; for earlier days F3
  // holds no formula and ZARIA is left out (it is still inside KADUNA).
  const REGION_PC_FALLBACK = require('./regions_config').MYTO_PC_BEFORE_ZARIA;
  const regCols = {KADUNA:2, ZAMFARA:3, SOKOTO:4, KEBBI:5, ZARIA:6};
  const fml    = c => c.formula || (c.value && typeof c.value==='object' && c.value.formula) || '';
  const zRefs  = f => (String(f).match(/Z(\d+)/g) || []).map(s=>+s.slice(1));
  const resolveZ = (row, depth=0) => {
    if (depth > 4) return 0;                                  // cycle guard
    const cell = r33.getCell(row, 26);
    const refs = zRefs(fml(cell));
    if (refs.length) return refs.reduce((s,r)=> s + resolveZ(r, depth+1), 0);
    return num(cell) || 0;
  };

  out.regions = Object.entries(regCols).filter(([name,col]) =>
    name !== 'ZARIA' || (txt(lm.getCell(2,col)).toUpperCase() === 'ZARIA' && zRefs(fml(lm.getCell(3,col))).length)
  ).map(([name,col])=>{
    const fA = fml(lm.getCell(3,col));
    const refs = zRefs(fA);
    let actual;
    if (refs.length){
      actual = refs.reduce((s,r)=> s + resolveZ(r), 0);
    } else {                                                  // legacy percentage-of-total form
      const mm = String(fA).match(/\*\s*([\d.]+)\s*%/);
      const pc = (mm ? parseFloat(mm[1]) : REGION_PC_FALLBACK[name]) / 100;
      actual = sm.totalEnergy==null ? null : sm.totalEnergy*pc;
    }
    const fM = fml(lm.getCell(4,col)), mmM = String(fM).match(/\*\s*([\d.]+)\s*%/);
    const pcM = (mmM ? parseFloat(mmM[1]) : REGION_PC_FALLBACK[name]) / 100;
    const myto = sm.mytoAllocation==null ? null : sm.mytoAllocation*pcM;
    return { region:name, actual:round(actual), myto:round(myto),
             diff:round((actual||0)-(myto||0)), pct: myto?round((actual-myto)/myto*100):null };
  });

  // ---- MTD daily trend (current month cols 2-6 vs prev month PREV_C) ----
  const mtd = [];
  for (let r=11; r<=41; r++){
    const day=num(lm.getCell(r,1)); if (day==null) break;
    const cur=[2,3,4,5,6].reduce((s,c)=>s+(num(lm.getCell(r,c))||0),0);
    const pv =PREV_C.reduce((s,c)=>s+(num(lm.getCell(r,c))||0),0);
    mtd.push({ day, cur: cur?round(cur):null, prev: pv?round(pv):null });
  }
  out.mtdTrend = mtd;

  // ---- 33KV interruptions by region ----
  const intrRegions=[]; let grand=null;
  for (let r=4; r<=70; r++){
    const name=txt(oi.getCell(r,1)); if(!name) continue;
    if (/^grand total/i.test(name)){
      grand={ keCount:num(oi.getCell(r,2))||0, keLoss:round(num(oi.getCell(r,4))||0), tcnCount:num(oi.getCell(r,5))||0, tcnLoss:round(num(oi.getCell(r,7))||0), total:num(oi.getCell(r,8))||0 };
      break;
    }
    if (/^33kv|^11kv|feeders/i.test(name)) continue;
    if (!/^(KADUNA|ZAMFARA|GUSAU|KEBBI|SOKOTO|ZARIA)$/i.test(name)) continue;
    const rName = /^GUSAU$/i.test(name) ? 'ZAMFARA' : name;
    intrRegions.push({ region:rName, keCount:num(oi.getCell(r,2))||0, keLoss:round(num(oi.getCell(r,4))||0), tcnCount:num(oi.getCell(r,5))||0, tcnLoss:round(num(oi.getCell(r,7))||0), total:num(oi.getCell(r,8))||0 });
  }
  out.interruptionsByRegion = intrRegions;
  out.interruptionsTotal = grand || {keCount:0,keLoss:0,tcnCount:0,tcnLoss:0,total:0};

  // ---- Long Duration events ----
  const ld = wb.getWorksheet('Long Duration');
  const events=[];
  for (let r=2; r<=ld.actualRowCount; r++){
    const feeder=txt(ld.getCell(r,3)); if(!feeder) continue;
    events.push({ region:txt(ld.getCell(r,1)), areaOffice:txt(ld.getCell(r,2)), feeder, type:txt(ld.getCell(r,4)),
      loadLoss:round(num(ld.getCell(r,7))||0), durationHrs:round(num(ld.getCell(r,15))||0),
      reason:txt(ld.getCell(r,16)), resolution:txt(ld.getCell(r,17)), weather:txt(ld.getCell(r,18)) });
  }
  out.longDuration = events;

  // ---- supply compliance by band ----
  // The workbook uses TWO VLOOKUPs in Supply Compliance col F ("Actual Hours")
  // depending on whether the feeder is an 11kV or a 33kV-dedicated one:
  //   • 11kV rows:  VLOOKUP(B:B,'11KV Reading'!B:AE,27,0)
  //                  → 11KV Reading col 2 → col AB (=COUNTIF(D:AA,">0")), 0-23 max
  //   • 33kV rows:  VLOOKUP(B:B,'33KV Reading'!A:AD,30,0)
  //                  → 33KV Reading col 1 → col 30 ("HOURS OF SUPPLY"), cached
  // Both formula caches in the .xlsx are STALE (Excel only recomputes on open via
  // fullCalcOnLoad), and the cached Remark text (G col, shared formula) is stale
  // too — so the I3:L7 pivot in the workbook shows the wrong numbers until Excel
  // is opened. Recompute here directly from the per-feeder hourly readings, using
  // the same source-of-truth columns the workbook uses:
  //   • 11kV: COUNTIF('11KV Reading'!D:AA,">0") for the matching row
  //   • 33kV: 33KV Reading col 30 ("HOURS OF SUPPLY") — already a number, but
  //           also stale; compute COUNTIF('33KV Reading'!B:Y,">0") to be safe
  //           (B:Y = cols 2..25 = the 24 hourly readings).
  // BandHos: A=20, B=16, C=12, D=8, E=4. Complied if Actual >= Expected.
  // History: pre-2026-06-25 this code only built an 11kV map and dropped all 64
  // dedicated 33kV rows into Not Complied — confirmed wrong vs the live pivot.
  const bh = wb.getWorksheet('BandHos');
  const expHrs = {};
  for (let r=1; r<=bh.actualRowCount; r++){
    const b=txt(bh.getCell(r,1)).trim().toUpperCase(), h=num(bh.getCell(r,2));
    if (b && h!=null) expHrs[b]=h;
  }
  const fullKey = s => String(s==null?'':s).replace(/\s+/g,' ').trim().toUpperCase();
  // 11kV map: count of D:AA > 0 per 11KV Reading row (any prefix — empty rows give 0)
  const tiedFeeders = new Set();   // feeders carried on another feeder
  const supply11 = {};
  const k11c = wb.getWorksheet('11KV Reading');
  for (let r=2; r<=k11c.actualRowCount; r++){
    const f=txt(k11c.getCell(r,2));
    if (!f) continue;
    const cells=[]; for(let c=4;c<=27;c++) cells.push(txt(k11c.getCell(r,c)));
    if (isTiedRow(cells)) tiedFeeders.add(canon(f));
    let h=0; for(let c=4;c<=27;c++){ const v=num(k11c.getCell(r,c)); if(v!=null && v>0) h++; }
    supply11[canon(f)] = h;
  }
  // 33kV map: count of B:Y > 0 per 33KV Reading row
  const supply33 = {};
  for (let r=3; r<=83; r++){
    const f=txt(r33.getCell(r,1));
    if (!f) continue;
    const cells=[]; for(let c=2;c<=25;c++) cells.push(txt(r33.getCell(r,c)));
    if (isTiedRow(cells)) tiedFeeders.add(canon(f));
    let h=0; for(let c=2;c<=25;c++){ const v=num(r33.getCell(r,c)); if(v!=null && v>0) h++; }
    supply33[canon(f)] = h;
  }
  const scWs = wb.getWorksheet('Supply Compliance');
  const compAgg = {};
  for (let r=2; r<=scWs.actualRowCount; r++){
    const feeder=txt(scWs.getCell(r,2)), band=txt(scWs.getCell(r,3)).trim().toUpperCase();
    if (!feeder || !band) continue;
    const exp=expHrs[band]; if (exp==null) continue;
    const k=canon(feeder);
    if (tiedFeeders.has(k)) continue;   // tied feeders have no reading of their own to judge
    // A name can exist in BOTH maps (e.g. "T2A": 33KV Reading has 24 real hrs, but
    // 11KV Reading also has a row with empty D:AA → 0). The non-zero map is the
    // authoritative one; falling back on "exists" alone picks the 0 for ~3 feeders.
    const act = Math.max(supply33[k] || 0, supply11[k] || 0);
    if (!compAgg[band]) compAgg[band]={complied:0,notComplied:0,total:0};
    compAgg[band].total++;
    if (act>=exp) compAgg[band].complied++; else compAgg[band].notComplied++;
  }
  out.complianceBands = Object.keys(compAgg).sort().map(band=>{
    const v=compAgg[band];
    return { band, complied:v.complied, notComplied:v.notComplied, total:v.total, rate: v.total?round(v.complied/v.total*100):0 };
  });
  const tComp=out.complianceBands.reduce((s,b)=>s+b.complied,0), tAll=out.complianceBands.reduce((s,b)=>s+b.total,0);
  out.complianceOverall = { complied:tComp, notComplied:tAll-tComp, total:tAll, rate: tAll?round(tComp/tAll*100):0 };

  // ---- transmission-source maps ----
  const aoSheet = wb.getWorksheet('AO Energy');
  const feederTS={}, aoTS={};
  for (let r=2; r<=aoSheet.actualRowCount; r++){
    const reg=txt(aoSheet.getCell(r,2));
    const f=txt(aoSheet.getCell(r,3)).replace(/^33KV\s*/i,'').trim();
    const a=txt(aoSheet.getCell(r,5));
    if (reg){ if(f) feederTS[f.toUpperCase()]=reg; if(a) aoTS[a]=reg; }
  }
  const tsLabel = ts => ts==='KADUNA'?'Kaduna TS':ts==='SHIRORO'?'Shiroro TS':ts;

  // ---- 33KV feeder detail + band ----
  const ea = wb.getWorksheet('Energy Analysis');
  const bandMap={};
  for (let r=2; r<=ea.actualRowCount; r++){
    const f=txt(ea.getCell(r,1)); if(!f) continue;
    const b=txt(ea.getCell(r,2)); if(b) bandMap[f.toUpperCase()]=b;
  }
  const feeders=[];
  for (let r=3; r<=83; r++){
    const name=txt(r33.getCell(r,1)); if(!name) continue;
    if (/^total|allocation|generation/i.test(name)) continue;
    if (isExcluded33(name)) continue;                  // leg already counted in parent feeder
    const energy=num(r33.getCell(r,26));
    let status='In Service';
    if (energy==null){
      const vals=[]; for(let c=2;c<=25;c++) vals.push(txt(r33.getCell(r,c)));
      const tied=vals.find(v=>/tied to/i.test(v));
      if (tied) status=tied.toUpperCase();
      else if (vals.every(v=>v==='OS')) status='Out of Service';
      else if (vals.filter(v=>v==='FO').length>12) status='Forced Outage';
      else status='No Reading';
    }
    const key=name.replace(/^33KV\s*/i,'').trim().toUpperCase();
    feeders.push({ feeder:name.replace(/^33KV\s*/i,'').trim(), fullName:name, band:bandMap[name.toUpperCase()]||'',
      energy:round(energy), peak:round(num(r33.getCell(r,28))), avg:round(num(r33.getCell(r,27))),
      min:round(num(r33.getCell(r,29))), hours:num(r33.getCell(r,30)), status, source:tsLabel(feederTS[key]||'') });
  }
  out.feeders33 = feeders;

  // ---- energy by band (33kV & 11kV) ----
  // The band-share pivots (Energy Analysis F/G and I/J) read #DIV/0! until Excel
  // recalculates, so derive the shares from feeder energy directly:
  //   33kV: sum non-excluded 33kV feeder energy (feeders33) by band
  //   11kV: sum each 11kV feeder's 24-hour energy (11KV Reading) by band
  const agg33={}, agg11={}; let tot33=0, tot11=0;
  for (const f of feeders){ if(f.energy==null||!f.band) continue; agg33[f.band]=(agg33[f.band]||0)+f.energy; tot33+=f.energy; }
  const k11b = wb.getWorksheet('11KV Reading');
  for (let r=2; r<=k11b.actualRowCount; r++){
    const f=txt(k11b.getCell(r,2)); if(!/^11KV/i.test(f)) continue;
    const band=txt(k11b.getCell(r,3)).trim().toUpperCase(); if(!band) continue;
    let e=0,any=false; for(let c=4;c<=27;c++){ const v=num(k11b.getCell(r,c)); if(v!=null){ e+=v; any=true; } }
    if(!any) continue;
    agg11[band]=(agg11[band]||0)+e; tot11+=e;
  }
  out.energyByBand33 = Object.keys(agg33).sort().map(b=>({band:b, pct: tot33?round(agg33[b]/tot33*100,2):0}));
  out.energyByBand11 = Object.keys(agg11).sort().map(b=>({band:b, pct: tot11?round(agg11[b]/tot11*100,2):0}));

  // ---- area office energy ----
  // The AO Energy I/J pivot (energy per area office) is a stale formula, so rebuild
  // it: each AO Energy row maps a 33kV feeder (col C) to an area office (col E) with a
  // sharing % (col F); area-office energy = feeder energy × share, summed per office.
  // Excluded leg feeders are skipped (their load is already in the parent feeder).
  const feederEnergy = {};
  for (const f of feeders){ if(f.energy!=null) feederEnergy[normFeeder(f.fullName)] = f.energy; }
  const aoAgg={};
  for (let r=2; r<=aoSheet.actualRowCount; r++){
    const feeder=txt(aoSheet.getCell(r,3)), ao=txt(aoSheet.getCell(r,5)), share=num(aoSheet.getCell(r,6));
    if (!feeder || !ao || /grand/i.test(ao)) continue;
    if (isExcluded33(feeder)) continue;
    const fe=feederEnergy[normFeeder(feeder)];
    if (fe==null) continue;
    aoAgg[ao]=(aoAgg[ao]||0) + fe*(share==null?1:share);
  }
  out.areaOffices = Object.keys(aoAgg).map(name=>({name, energy:round(aoAgg[name]), source:tsLabel(aoTS[name]||'')}));
  out.businessUnits = [];   // not consumed by the HTML/email; pivot source is stale

  return out;
}

module.exports = { extractWorkbook };

// CLI mode
if (require.main === module){
  const fs = require('fs');
  const path = process.argv[2] || 'output/KE_Network_Dashboard_16 JUNE 2026.xlsx';
  extractWorkbook(path).then(out=>{
    fs.writeFileSync('dashboard_data.json', JSON.stringify(out,null,2));
    console.log('WROTE dashboard_data.json from', path);
    console.log('date', out.summary.date, out.summary.weekday, '| energy', out.summary.totalEnergy,
      '| interruptions', out.summary.intr, out.interruptionsTotal.total, '| feeders', out.feeders33.length);
  }).catch(e=>{ console.error(e); process.exit(1); });
}
