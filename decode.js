/*
 * decode.js — decode a Drive `download_file_content` result into an .xlsx file.
 *
 * The Google-Drive connector returns the exported workbook as base64 JSON.
 * For large files the harness saves that JSON to a tool-result file and prints
 * its path. Pass that path here to write the real .xlsx.
 *
 * Usage:  node decode.js <toolResultJsonPath> <outFile.xlsx>
 *
 * Accepts either the raw saved JSON ({content,id,mimeType,title}) or a plain
 * base64 string.
 */
const fs = require('fs');

const [, , inPath, outPath] = process.argv;
if (!inPath || !outPath) {
  console.error('Usage: node decode.js <toolResultJsonPath> <outFile.xlsx>');
  process.exit(1);
}

let raw = fs.readFileSync(inPath, 'utf8').trim();
let b64;
try {
  const j = JSON.parse(raw);
  b64 = j.content || j.fileContent || j;
} catch {
  b64 = raw; // already a bare base64 string
}
if (typeof b64 !== 'string') throw new Error('No base64 content found in ' + inPath);

fs.writeFileSync(outPath, Buffer.from(b64, 'base64'));
const kb = (fs.statSync(outPath).size / 1024).toFixed(0);
console.log(`Wrote ${outPath} (${kb} KB)`);
