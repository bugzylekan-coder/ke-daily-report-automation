// Generates the interactive HTML dashboard + the Management/CTO email from a
// built KE_Network_Dashboard_<date>.xlsx workbook.
// Run AFTER populate_dashboard.js (which builds the workbook).
//
//   node generate_report.js                 -> yesterday (default)
//   node generate_report.js 16 JUNE 2026    -> a specific date
//   node generate_report.js "output/KE_Network_Dashboard_16 JUNE 2026.xlsx"
//
// Writes (in output/):
//   KE_Network_Dashboard_<DD_MONTH_YYYY>.html   (self-contained dashboard)
//   Daily_Report_Email_<DD_MONTH_YYYY>.txt       (ready-to-send email)
const fs = require('fs');
const path = require('path');
const { extractWorkbook } = require('./extract');

const DIR = __dirname;
const OUT = path.join(DIR, 'output');
const MONTHS = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY','AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];

// Email recipients and signature come from config.local.json (see config.js)
const CONFIG = require('./config');
const TO = CONFIG.emailTo;
const CC = CONFIG.emailCc;
const fmt  = (n,d=1)=> n==null||isNaN(n) ? '—' : Number(n).toLocaleString('en-US',{minimumFractionDigits:d,maximumFractionDigits:d});
const fmt0 = n => n==null?'—':Math.round(n).toLocaleString('en-US');
const sign = (n,d=1)=> (n>=0?'+':'')+fmt(n,d);

function resolveWorkbook(argv){
  const a = argv[2];
  if (a && /\.xlsx$/i.test(a)) return path.isAbsolute(a) ? a : path.join(DIR, a);
  let DD, MON, YYYY;
  if (a && /^\d{1,2}$/.test(a)){            // explicit "DD MONTH YYYY"
    DD = String(parseInt(a,10)).padStart(2,'0');
    MON = (argv[3]||'').toUpperCase();
    YYYY = parseInt(argv[4],10);
    if (!MONTHS.includes(MON) || !YYYY){ console.error('Usage: node generate_report.js [DD MONTH YYYY] | [path.xlsx]'); process.exit(1); }
  } else {                                  // default: yesterday
    const d = new Date(); d.setDate(d.getDate()-1);
    DD = String(d.getDate()).padStart(2,'0');
    MON = MONTHS[d.getMonth()];
    YYYY = d.getFullYear();
  }
  return path.join(OUT, `KE_Network_Dashboard_${DD} ${MON} ${YYYY}.xlsx`);
}

function buildEmail(d){
  const s = d.summary;
  const g = d.interruptionsTotal;
  const co = d.complianceOverall;
  const loadLost = (g.keLoss||0)+(g.tcnLoss||0);
  const topRegion = [...d.interruptionsByRegion].sort((a,b)=>b.total-a.total)[0];
  const otherRegions = [...d.interruptionsByRegion].filter(r=>r!==topRegion).sort((a,b)=>b.total-a.total);
  const topFeeders = [...d.feeders33].filter(f=>f.energy!=null).sort((a,b)=>b.energy-a.energy).slice(0,5);
  const topAO = [...d.areaOffices].sort((a,b)=>b.energy-a.energy).slice(0,4);
  const bandStr = d.complianceBands.map(b=>`${b.band} ${fmt(b.rate,1)}%`).join(' | ');
  const bigOutage = [...d.longDuration].sort((a,b)=>b.loadLoss-a.loadLoss)[0];
  const regLine = r => `  ${(r.region+':').padEnd(9)}${fmt(r.actual,1).padStart(9)}  vs ${fmt(r.myto,1).padStart(8)}   (${sign(r.diff,1)})`;
  const htmlName = `KE_Network_Dashboard_${s.date.split('-').reverse().map((x,i)=>i===1?MONTHS[+x-1]:x).join('_')}.html`;
  const subject = `Daily Network Operations Report — ${s.weekday}, ${s.dateLong} (Yesterday)`;

  const L = [];   // message body only — To/Cc/Subject are separate Gmail fields
  L.push(`Dear Sir`);
  L.push(``);
  L.push(`I am sharing with you the network's operational performance report for`);
  L.push(`${s.weekday}, ${s.dateLong} (33kV/11kV load, energy, interruptions, supply`);
  L.push(`compliance and feeder-level detail).`);
  L.push(``);
  L.push(`All Area Managers are kindly requested to review the attached document for`);
  L.push(`their information and insight.`);
  L.push(``);
  L.push(`----------------------------------------------------------------------`);
  L.push(`EXECUTIVE SUMMARY`);
  L.push(`----------------------------------------------------------------------`);
  L.push(`• Energy delivered: ${fmt(s.totalEnergy,1)} MWh against a MYTO allocation of ${fmt(s.mytoAllocation,0)} MWh`);
  L.push(`  — a ${s.energyDiff>=0?'surplus':'shortfall'} of ${fmt(Math.abs(s.energyDiff),1)} MWh (${sign(s.energyDiffPct,1)}%), i.e. ${fmt(s.totalEnergy/s.mytoAllocation*100,1)}% of allocation met.`);
  L.push(`• Peak system load: ${fmt(s.peakLoad,1)} MW (${s.peakHour}); minimum ${fmt(s.minLoad,1)} MW (${s.minHour});`);
  L.push(`  24-hour average ${fmt(s.avgLoad,1)} MW (load factor ${fmt(s.loadFactor,1)}%).`);
  if (s.noLoadHours) L.push(`• No load was recorded for ${s.noLoadHours} hour${s.noLoadHours>1?'s':''} (${s.noLoadSpan}); these hours count as zero supply in the average.`);
  L.push(`• Month-to-date (${s.curMonthName}): ${fmt0(s.cumMTD)} MWh vs ${fmt0(s.cumPrevMTD)} MWh for the same period in`);
  L.push(`  ${s.prevMonthName} — ${s.mtdVariance>=0?'up':'down'} ${fmt0(Math.abs(s.mtdVariance))} MWh (${sign(s.mtdVariancePct,1)}%).`);
  L.push(``);
  L.push(`----------------------------------------------------------------------`);
  L.push(`ENERGY BY STATE REGION (Actual vs MYTO, MWh)`);
  L.push(`----------------------------------------------------------------------`);
  d.regions.forEach(r=>L.push(regLine(r)));
  L.push(`  ${'Total:'.padEnd(9)}${fmt(s.totalEnergy,1).padStart(9)}  vs ${fmt(s.mytoAllocation,1).padStart(8)}   (${sign(s.energyDiff,1)})`);
  L.push(``);
  L.push(`----------------------------------------------------------------------`);
  L.push(`RELIABILITY — 33kV INTERRUPTIONS`);
  L.push(`----------------------------------------------------------------------`);
  L.push(`• ${g.total} interruptions logged (KE/distribution: ${g.keCount}; TCN/transmission: ${g.tcnCount});`);
  L.push(`  total load lost ~${fmt(loadLost,1)} MW.`);
  if (topRegion) L.push(`• Most affected region: ${cap(topRegion.region)} (${topRegion.total} events).` + (otherRegions.length?` Others: ${otherRegions.map(r=>cap(r.region)+' '+r.total).join(', ')}.`:''));
  L.push(`• ${d.longDuration.length} long-duration forced outages (>3 hrs) recorded.` + (bigOutage?` The largest was`:''));
  if (bigOutage) L.push(`  ${bigOutage.feeder} (${cap(bigOutage.region)}) — ${fmt(bigOutage.loadLoss,1)} MW lost over ${fmt(bigOutage.durationHrs,1)} hrs (${(bigOutage.reason||'—').toLowerCase()}).`);
  L.push(``);
  L.push(`----------------------------------------------------------------------`);
  L.push(`SERVICE-LEVEL (SUPPLY) COMPLIANCE`);
  L.push(`----------------------------------------------------------------------`);
  L.push(`• Overall compliance: ${fmt(co.rate,1)}% — ${co.complied} of ${co.total} monitored feeders met expected`);
  L.push(`  daily supply hours; ${co.notComplied} did not.`);
  L.push(`• By band: ${bandStr}.`);
  L.push(``);
  L.push(`----------------------------------------------------------------------`);
  L.push(`TOP CONTRIBUTORS`);
  L.push(`----------------------------------------------------------------------`);
  L.push(`• Highest-energy 33kV feeders: ${topFeeders.map(f=>`${cap(f.feeder)} (${fmt(f.energy,1)} MWh)`).join(', ')}.`);
  L.push(`• Highest-energy area offices: ${topAO.map(a=>`${cap(a.name)} (${fmt(a.energy,1)} MWh)`).join(', ')}.`);
  L.push(``);
  L.push(`The attached dashboard allows drill-down by feeder, band, and transmission`);
  L.push(`source.`);
  L.push(``);
  L.push(`Kind regards,`);
  L.push(``);
  CONFIG.emailSignature.forEach(line => L.push(line));
  const body = L.join('\n')+'\n';

  // human-readable .txt = header block + body
  const hdr = [
    `To:        ${TO.join(', ')}`,
    `Cc:        ${CC.join(', ')}`,
    `From:      Network Operations / System Operations`,
    `Date:      ${new Date().toLocaleDateString('en-GB',{day:'2-digit',month:'long',year:'numeric'})}`,
    `Subject:   ${subject}`,
    ``,
    `Attachment: ${htmlName} (interactive dashboard)`,
    ``, ``,
  ].join('\n');

  return { to:TO, cc:CC, subject, body, htmlName, txt: hdr + body };
}
function cap(s){ return (s||'').replace(/\w\S*/g, t=>t.charAt(0).toUpperCase()+t.slice(1).toLowerCase()); }

(async () => {
  const wbPath = resolveWorkbook(process.argv);
  if (!fs.existsSync(wbPath)){ console.error('Workbook not found:', wbPath, '\nRun populate_dashboard.js first.'); process.exit(1); }

  const data = await extractWorkbook(wbPath);
  const s = data.summary;
  const stamp = `${s.date.split('-')[2]}_${MONTHS[+s.date.split('-')[1]-1]}_${s.date.split('-')[0]}`;

  // ---- HTML dashboard ----
  let tpl = fs.readFileSync(path.join(DIR,'report_template.html'),'utf8');
  // logo_b64.txt holds the logo as a data URI. It is optional and not in the repo:
  // without it the header shows a transparent 1x1 image.
  const logoPath = path.join(DIR,'logo_b64.txt');
  const logo = fs.existsSync(logoPath) ? fs.readFileSync(logoPath,'utf8').trim()
    : 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
  tpl = tpl.replace('__DATA__', JSON.stringify(data)).replace('__LOGO__', logo);
  if (tpl.includes('__DATA__')||tpl.includes('__LOGO__')) throw new Error('placeholder not replaced');
  const htmlPath = path.join(OUT, `KE_Network_Dashboard_${stamp}.html`);
  fs.writeFileSync(htmlPath, tpl);

  // ---- email (human-readable .txt + structured meta for the Gmail-draft step) ----
  const email = buildEmail(data);
  const emailPath = path.join(OUT, `Daily_Report_Email_${stamp}.txt`);
  fs.writeFileSync(emailPath, email.txt);
  const metaPath = path.join(OUT, `email_meta_${stamp}.json`);
  fs.writeFileSync(metaPath, JSON.stringify({
    to: email.to, cc: email.cc, subject: email.subject, body: email.body,
    attachment: path.basename(htmlPath), attachmentPath: htmlPath, date: s.date, stamp,
  }, null, 2));

  console.log('Report date     :', s.weekday+',', s.dateLong);
  console.log('Energy delivered:', fmt(s.totalEnergy,1), 'MWh ('+sign(s.energyDiffPct,1)+'% vs MYTO)');
  console.log('Interruptions   :', data.interruptionsTotal.total, '| Compliance', fmt(data.complianceOverall.rate,1)+'%');
  console.log('HTML  ->', path.basename(htmlPath));
  console.log('Email ->', path.basename(emailPath));
  console.log('Meta  ->', path.basename(metaPath));
})().catch(e=>{ console.error(e); process.exit(1); });
