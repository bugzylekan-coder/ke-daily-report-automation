// ONE-TIME Gmail authorization for the daily report draft automation.
//
// Setup (do this once):
//   1. In Google Cloud Console (console.cloud.google.com), create/select a project,
//      enable the "Gmail API", then create an OAuth client ID of type "Desktop app".
//   2. Download its JSON and save it here as:  credentials.json
//   3. Run:  node gmail_auth.js
//      A URL prints — open it, sign in with the mailbox that should hold the drafts,
//      and approve the "compose/manage drafts" permission. This writes token.json.
//
// After that, create_gmail_draft.js runs headless (token auto-refreshes).
const fs = require('fs');
const path = require('path');
const http = require('http');
const { google } = require('googleapis');

const DIR = __dirname;
const PORT = 4179;
const REDIRECT = `http://localhost:${PORT}`;
const SCOPES = ['https://www.googleapis.com/auth/gmail.compose']; // create/manage drafts only

function loadCreds(){
  const p = path.join(DIR, 'credentials.json');
  if (!fs.existsSync(p)){
    console.error('Missing credentials.json. Download an OAuth "Desktop app" client JSON');
    console.error('from Google Cloud Console (Gmail API enabled) and save it here as credentials.json.');
    process.exit(1);
  }
  const c = JSON.parse(fs.readFileSync(p,'utf8'));
  const k = c.installed || c.web;
  if (!k || !k.client_id) { console.error('credentials.json is not a valid OAuth client file.'); process.exit(1); }
  return { client_id:k.client_id, client_secret:k.client_secret };
}

(async () => {
  const { client_id, client_secret } = loadCreds();
  const oAuth2 = new google.auth.OAuth2(client_id, client_secret, REDIRECT);
  const url = oAuth2.generateAuthUrl({ access_type:'offline', prompt:'consent', scope:SCOPES });

  console.log('\n=== Gmail authorization ===');
  console.log('1) Open this URL in your browser and approve access:\n');
  console.log('   ' + url + '\n');
  console.log(`2) Waiting for the redirect on ${REDIRECT} ...`);

  const code = await new Promise((resolve) => {
    const server = http.createServer((req, res) => {
      try {
        const u = new URL(req.url, REDIRECT);
        const code = u.searchParams.get('code');
        if (code){
          res.end('Authorization received. You can close this tab and return to the terminal.');
          server.close(); resolve(code);
        } else { res.end('Waiting for authorization code...'); }
      } catch { res.end('…'); }
    }).listen(PORT);
  });

  const { tokens } = await oAuth2.getToken(code);
  fs.writeFileSync(path.join(DIR,'token.json'), JSON.stringify(tokens,null,2));
  console.log('\nSaved token.json — Gmail draft automation is now authorized. ✔');
  process.exit(0);
})().catch(e => { console.error('Authorization failed:', e.message); process.exit(1); });
