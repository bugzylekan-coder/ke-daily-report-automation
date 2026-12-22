// Creates a Gmail DRAFT (recipients + body + HTML dashboard attachment) from the
// email_meta_<stamp>.json produced by generate_report.js. Run AFTER generate_report.js.
//
//   node create_gmail_draft.js                 -> yesterday (default)
//   node create_gmail_draft.js 16 JUNE 2026    -> a specific date
//   node create_gmail_draft.js --dry-run [..]  -> build the message but DON'T call Gmail
//
// Requires one-time setup: credentials.json + token.json (see gmail_auth.js).
// It creates a DRAFT only — it never sends. Review/send happens in Gmail.
const fs = require('fs');
const path = require('path');
const { google } = require('googleapis');

const DIR = __dirname;
const OUT = path.join(DIR, 'output');
const MONTHS = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY','AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];

function resolveStamp(argv){
  const a = argv.find(x => /^\d{1,2}$/.test(x));
  if (a){
    const i = argv.indexOf(a);
    const DD = String(parseInt(a,10)).padStart(2,'0');
    const MON = (argv[i+1]||'').toUpperCase();
    const YYYY = parseInt(argv[i+2],10);
    if (!MONTHS.includes(MON) || !YYYY){ console.error('Usage: node create_gmail_draft.js [DD MONTH YYYY] [--dry-run]'); process.exit(1); }
    return `${DD}_${MON}_${YYYY}`;
  }
  const d = new Date(); d.setDate(d.getDate()-1);
  return `${String(d.getDate()).padStart(2,'0')}_${MONTHS[d.getMonth()]}_${d.getFullYear()}`;
}

function encHeader(s){ // RFC 2047 for non-ASCII (em-dash etc.)
  return /[^\x00-\x7F]/.test(s) ? '=?UTF-8?B?'+Buffer.from(s,'utf8').toString('base64')+'?=' : s;
}
function wrap76(b64){ return b64.replace(/(.{76})/g,'$1\r\n'); }

function buildRaw(meta){
  const boundary = 'ke_dashboard_' + Date.now();
  const htmlPath = fs.existsSync(meta.attachmentPath) ? meta.attachmentPath : path.join(OUT, meta.attachment);
  if (!fs.existsSync(htmlPath)) throw new Error('Attachment not found: '+htmlPath);
  const htmlB64 = wrap76(fs.readFileSync(htmlPath).toString('base64'));
  const bodyB64 = wrap76(Buffer.from(meta.body,'utf8').toString('base64'));
  const lines = [
    `To: ${meta.to.join(', ')}`,
    `Cc: ${meta.cc.join(', ')}`,
    `Subject: ${encHeader(meta.subject)}`,
    `MIME-Version: 1.0`,
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
    ``,
    `--${boundary}`,
    `Content-Type: text/plain; charset="UTF-8"`,
    `Content-Transfer-Encoding: base64`,
    ``,
    bodyB64,
    `--${boundary}`,
    `Content-Type: text/html; charset="UTF-8"; name="${meta.attachment}"`,
    `Content-Transfer-Encoding: base64`,
    `Content-Disposition: attachment; filename="${meta.attachment}"`,
    ``,
    htmlB64,
    `--${boundary}--`,
    ``,
  ];
  return Buffer.from(lines.join('\r\n'),'utf8').toString('base64').replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'');
}

function authClient(){
  const credP = path.join(DIR,'credentials.json'), tokP = path.join(DIR,'token.json');
  if (!fs.existsSync(credP) || !fs.existsSync(tokP)){
    console.error('Gmail not authorized yet. Place credentials.json and run: node gmail_auth.js');
    process.exit(2);
  }
  const c = JSON.parse(fs.readFileSync(credP,'utf8')); const k = c.installed || c.web;
  const o = new google.auth.OAuth2(k.client_id, k.client_secret, 'http://localhost:4179');
  o.setCredentials(JSON.parse(fs.readFileSync(tokP,'utf8')));
  return o;
}

(async () => {
  const dry = process.argv.includes('--dry-run');
  const stamp = resolveStamp(process.argv);
  const metaPath = path.join(OUT, `email_meta_${stamp}.json`);
  if (!fs.existsSync(metaPath)){ console.error('Missing', path.basename(metaPath), '— run generate_report.js first.'); process.exit(1); }
  const meta = JSON.parse(fs.readFileSync(metaPath,'utf8'));

  const raw = buildRaw(meta);
  console.log('Recipients : To', meta.to.length, '| Cc', meta.cc.length);
  console.log('Subject    :', meta.subject);
  console.log('Attachment :', meta.attachment);
  console.log('Message    :', (raw.length/1024).toFixed(1), 'KB (base64 raw)');

  if (dry){ console.log('DRY RUN — Gmail not contacted, no draft created.'); return; }

  const gmail = google.gmail({ version:'v1', auth: authClient() });
  const res = await gmail.users.drafts.create({ userId:'me', requestBody:{ message:{ raw } } });
  console.log('Gmail draft created ✔  draftId:', res.data.id);
  console.log('Open Gmail → Drafts to review and send.');
})().catch(e => { console.error('Draft creation failed:', e.message || e); process.exit(1); });
