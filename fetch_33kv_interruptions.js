/*
 * fetch_33kv_interruptions.js
 * --------------------------------------------------------------------------
 * Fetches the 33kV Interruption workbook from Google Sheets into
 * sources/interruptions.xlsx for Kaduna Electric daily operations.
 *
 * The sheet ID comes from "interruptionSheetId" in config.local.json (see
 * config.js) or from the command line. With no ID set, only the local
 * fallbacks are used.
 *
 * Fetch Strategy (Strict Priority Order):
 *   1. Direct HTTPS export from Google Sheets (works automatically when link-sharing
 *      is set to "Anyone with the link can view").
 *   2. gsheets CLI export (works with authenticated user session).
 *   3. Fallback to ~/Downloads: picks up the latest "33kV Interruption*.xlsx"
 *      downloaded from the browser if remote fetch is not yet permitted.
 *
 * Usage:
 *   node fetch_33kv_interruptions.js [sheetId] [targetPath]
 * --------------------------------------------------------------------------
 */

const fs = require('fs');
const path = require('path');
const https = require('https');
const http = require('http');
const os = require('os');
const { execSync } = require('child_process');

const DEFAULT_SHEET_ID = require('./config').interruptionSheetId;
const ROOT = __dirname;
const DEFAULT_TARGET = path.join(ROOT, 'sources', 'interruptions.xlsx');
const DL_DIR = path.join(os.homedir(), 'Downloads');

function downloadUrl(url, maxRedirects = 5) {
  return new Promise((resolve, reject) => {
    if (maxRedirects <= 0) return reject(new Error('Too many redirects'));
    const client = url.startsWith('https') ? https : http;
    const req = client.get(url, { headers: { 'User-Agent': 'Mozilla/5.0' } }, res => {
      if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
        let loc = res.headers.location;
        if (loc.startsWith('/')) {
          const u = new URL(url);
          loc = `${u.protocol}//${u.host}${loc}`;
        }
        return resolve(downloadUrl(loc, maxRedirects - 1));
      }
      if (res.statusCode !== 200) {
        return resolve({ statusCode: res.statusCode, buffer: null });
      }
      const chunks = [];
      res.on('data', chunk => chunks.push(chunk));
      res.on('end', () => {
        resolve({ statusCode: 200, buffer: Buffer.concat(chunks) });
      });
    });
    req.on('error', reject);
    req.setTimeout(60000, () => {
      req.destroy();
      reject(new Error('Download timed out'));
    });
  });
}

function isValidXlsx(buffer) {
  return buffer && buffer.length > 1000 && buffer.slice(0, 4).toString('hex') === '504b0304';
}

function safeCopyFile(src, dst) {
  try {
    if (fs.existsSync(dst)) {
      try { fs.unlinkSync(dst); } catch (e) {
        const tmp = dst + '.' + Date.now() + '.bak';
        try { fs.renameSync(dst, tmp); try { fs.unlinkSync(tmp); } catch (_) {} } catch (_) {}
      }
    }
    fs.copyFileSync(src, dst);
  } catch (err) {
    execSync(`cmd /c copy /y "${src}" "${dst}"`, { stdio: 'ignore' });
  }
}

async function fetch33kVInterruptions(sheetId = DEFAULT_SHEET_ID, targetPath = DEFAULT_TARGET) {
  const targetDir = path.dirname(targetPath);
  if (!fs.existsSync(targetDir)) {
    fs.mkdirSync(targetDir, { recursive: true });
  }

  if (sheetId) {
    console.log(`[33kV Interruption Feed] Fetching source for Sheet ID: ${sheetId}...`);

    // --- Strategy 1: Direct HTTPS export ---
    const exportUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=xlsx`;
    try {
      console.log(`  -> Trying direct Google Sheets export...`);
      const res = await downloadUrl(exportUrl);
      if (res.statusCode === 200 && isValidXlsx(res.buffer)) {
        fs.writeFileSync(targetPath, res.buffer);
        const kb = (fs.statSync(targetPath).size / 1024).toFixed(0);
        console.log(`  ✓ Successfully fetched 33kV Interruption directly from Google Sheets! (${kb} KB -> ${path.relative(ROOT, targetPath)})`);
        return { success: true, method: 'direct_https', path: targetPath };
      } else {
        console.log(`  ℹ Direct export returned HTTP ${res.statusCode} (Sheet is restricted or requires authentication).`);
      }
    } catch (err) {
      console.log(`  ℹ Direct export attempt encountered: ${err.message}`);
    }

    // --- Strategy 2: gsheets CLI ---
    try {
      console.log(`  -> Trying gsheets CLI export...`);
      execSync(`gsheets readonly export ${sheetId} "${targetPath}" --format xlsx`, { stdio: 'pipe' });
      if (fs.existsSync(targetPath)) {
        const buf = fs.readFileSync(targetPath);
        if (isValidXlsx(buf)) {
          const kb = (fs.statSync(targetPath).size / 1024).toFixed(0);
          console.log(`  ✓ Successfully exported 33kV Interruption via gsheets CLI! (${kb} KB -> ${path.relative(ROOT, targetPath)})`);
          return { success: true, method: 'gsheets_cli', path: targetPath };
        }
      }
    } catch (err) {
      console.log(`  ℹ gsheets CLI not authenticated or unavailable.`);
    }
  } else {
    console.log('[33kV Interruption Feed] No interruptionSheetId configured; using local files only.');
  }

  // --- Strategy 3: Local Downloads fallback ---
  if (fs.existsSync(DL_DIR)) {
    console.log(`  -> Checking ~/Downloads for latest browser download...`);
    const files = fs.readdirSync(DL_DIR);
    const matches = files.filter(f => /33KV Interruption.*\.xlsx$/i.test(f)).map(f => {
      const full = path.join(DL_DIR, f);
      return { file: full, name: f, mtime: fs.statSync(full).mtimeMs };
    }).sort((a, b) => b.mtime - a.mtime);

    if (matches.length > 0) {
      const latest = matches[0];
      safeCopyFile(latest.file, targetPath);
      const kb = (fs.statSync(targetPath).size / 1024).toFixed(0);
      console.log(`  ✓ Copied latest 33kV Interruption from Downloads: ${latest.name} (${kb} KB)`);
      return { success: true, method: 'downloads_fallback', path: targetPath, sourceFile: latest.name };
    }
  }

  // Final check: existing cached file
  if (fs.existsSync(targetPath)) {
    const kb = (fs.statSync(targetPath).size / 1024).toFixed(0);
    console.log(`  ⚠️ Using existing cached 33kV Interruption file on disk (${kb} KB)`);
    return { success: true, method: 'cached_disk', path: targetPath };
  }

  throw new Error(`Unable to fetch or locate 33kV Interruption source workbook for sheet ${sheetId}.`);
}

module.exports = {
  fetch33kVInterruptions,
  DEFAULT_SHEET_ID
};

if (require.main === module) {
  const argSheetId = process.argv[2] || DEFAULT_SHEET_ID;
  const argTarget = process.argv[3] || DEFAULT_TARGET;
  fetch33kVInterruptions(argSheetId, argTarget)
    .then(() => process.exit(0))
    .catch(err => {
      console.error('❌ Error fetching 33kV interruptions:', err.message);
      process.exit(1);
    });
}
