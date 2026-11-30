/**
 * Static build for the NIMC GAP public site (Cloudflare Pages).
 *
 * Source of truth for the site is public/. This script copies it into dist/
 * after checking that the four live GAS URLs, the exact GAS footer text, the
 * modal iframe markup, the GAS framing settings, and the post certificate
 * QR/verification support are all still present.
 *
 * No dependencies. Run: npm run build
 */
const fs = require('fs');
const path = require('path');

const ROOT = path.resolve(__dirname, '..');
const SRC = path.join(ROOT, 'public');
const OUT = path.join(ROOT, 'dist');

const FOOTER = '&copy; 2026 Capacity Building and Support. All rights reserved.';
const PRE = 'https://script.google.com/macros/s/AKfycbxD3LXPcltOr1IauHvyDkX25idEvx1SAyYMjLVpjqrvNraWxt7YwPKPPn8YVMzVTy_xGw/exec';
const POST = 'https://script.google.com/macros/s/AKfycbzSwclb147G3x8-MIniPFBgCn3-XCVKp61lk-dLokKfJlTQr_dSJrOXH0-zn4OaQ1SJ/exec';
const URLS = [PRE, PRE + '?page=dashboard', POST, POST + '?page=dashboard'];

function fail(message) {
  throw new Error('Build check failed: ' + message);
}

function read(relativePath) {
  const full = path.join(ROOT, relativePath);
  if (!fs.existsSync(full)) fail('missing file ' + relativePath);
  return fs.readFileSync(full, 'utf8');
}

function copyDir(from, to, skip) {
  fs.mkdirSync(to, { recursive: true });
  for (const entry of fs.readdirSync(from, { withFileTypes: true })) {
    if (skip && skip.has(entry.name)) continue;
    const src = path.join(from, entry.name);
    const dest = path.join(to, entry.name);
    if (entry.isDirectory()) copyDir(src, dest, skip);
    else fs.copyFileSync(src, dest);
  }
}

if (!fs.existsSync(SRC) || !fs.statSync(SRC).isDirectory()) fail('public/ directory not found');

for (const required of [
  'public/index.html',
  'public/styles.css',
  'public/_headers',
  'public/assets/Logo_CNL.png',
  'public/assets/Logo_NIMC.png',
  'public/assets/CBS_Logo_green.png',
  'public/audio/music1.mp3',
  'Pre_Code.gs',
  'Post_Code.gs',
  'Pre_index.html',
  'Post_index.html'
]) {
  if (!fs.existsSync(path.join(ROOT, required))) fail('missing file ' + required);
}

const site = read('public/index.html');
for (const url of URLS) {
  if (!site.includes(url)) fail('missing GAS URL in public/index.html: ' + url);
}
if (!site.includes(FOOTER)) fail('footer text does not match the GAS footer exactly');
if (!site.includes('<dialog') || !site.includes('id="appFrame"')) fail('modal iframe markup is missing');
if (/Open in new tab|dialogNewTab|btn--ghost/.test(site)) fail('new-tab fallback should be removed from the dialog header');

for (const gs of ['Pre_Code.gs', 'Post_Code.gs']) {
  const code = read(gs);
  const framed = code.match(/setXFrameOptionsMode\(HtmlService\.XFrameOptionsMode\.ALLOWALL\)/g) || [];
  if (framed.length < 2) fail(gs + ' must allow framing in both doGet() branches');
}

const postCode = read('Post_Code.gs');
if (!postCode.includes('{{QR_CODE}}') ||
    !postCode.includes('verify=') ||
    !postCode.includes('Certificate_Verification_Log')) {
  fail('post certificate QR/verification support is missing');
}

for (const html of ['Pre_index.html', 'Post_index.html']) {
  if (read(html).includes('<base target="_top">')) {
    fail(html + ' still has <base target="_top">; it breaks the modal iframe');
  }
}

fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
copyDir(SRC, OUT, new Set(['README.md']));
fs.copyFileSync(path.join(OUT, 'index.html'), path.join(OUT, '404.html'));

console.log('Built dist/ from public/ (' + URLS.length + ' GAS links checked, footer checked, framing checked).');
