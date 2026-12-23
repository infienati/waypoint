/* ======================================================================
   build-site.js: builds the public website into the "dist" folder.

   The hosting platform runs this by itself every time the project
   changes (through "npm run build" in package.json). Nobody needs to run
   it by hand.

   What it does:
     1. Reads private/dataset.xlsx (the file the programme owners edit and upload).
     2. Turns it into site-data.js, exactly as private/make-site-data.html
        does: only the sheets the site reads, with email addresses encoded.
     3. Copies only the public web files into dist/, next to site-data.js.
        The Excel files, the private folder, docs and this script are never
        copied, so learners cannot download them.

   If dataset.xlsx is missing or broken, the build stops with a clear
   message. The platform then keeps the last working version of the site
   live, so a bad upload does not break the site.

   It needs no extra software: it uses Node.js (already on the platform)
   and the Excel reader that is already in vendor/xlsx.full.min.js.
   ====================================================================== */
'use strict';

const fs = require('fs');
const path = require('path');

const ROOT = __dirname;
const OUT = path.join(ROOT, 'dist');

// The Excel file the programme owners update. The first one found is used.
// .dockerignore must NOT exclude it, or the build cannot see it.
const DATASET_PLACES = ['private/dataset.xlsx', 'dataset.xlsx'];

// Files at the top of the project that the website needs.
// Files in this list that do not exist are simply skipped.
const PUBLIC_FILES = [
  'index.html', 'app.js', 'styles.css',
  'logo.png', 'logo.svg', 'favicon.ico', 'favicon.png', 'favicon.svg'
];
// Folders that are copied whole (only the file types listed below).
const PUBLIC_FOLDERS = ['vendor', 'images', 'img', 'assets'];
const PUBLIC_TYPES = ['.js', '.css', '.png', '.svg', '.jpg', '.jpeg', '.gif', '.webp', '.ico', '.woff', '.woff2', '.txt'];

// These must never be published, whatever else changes.
const NEVER_PUBLISH = /\.(xlsx|xlsm|xlsb|xls|csv|ods)$/i;

// Sheets left out of site-data.js (the site does not read them).
const SKIP = ['read me', 'column guide', 'dropdown lists'];

function stop(message) {
  console.error('');
  console.error('==================================================================');
  console.error(' THE SITE WAS NOT UPDATED');
  console.error(' ' + message.split('\n').join('\n '));
  console.error(' The live site keeps its last working version.');
  console.error('==================================================================');
  console.error('');
  process.exit(1);
}

function norm(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }

// Same as make-site-data.html: "enc:" + base64 of the reversed address (UTF-8).
function encodeEmail(v) {
  return 'enc:' + Buffer.from(v.split('').reverse().join(''), 'utf8').toString('base64');
}

// Today's date in Singapore, for example "15 Dec 2026".
function today() {
  return new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', timeZone: 'Asia/Singapore' });
}

// Same steps as build() in private/make-site-data.html.
function build(XLSX, wb, fileName) {
  const sheets = {};
  let emails = 0, programmes = 0;
  wb.SheetNames.forEach(function (name) {
    if (SKIP.indexOf(norm(name)) !== -1) return;
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false, blankrows: true });
    while (rows.length && !rows[rows.length - 1].some(function (c) { return String(c).trim(); })) rows.pop();
    if (!rows.length) return;
    const emailCols = [];
    rows[0].forEach(function (h, i) { if (/email/i.test(h)) emailCols.push(i); });
    rows.slice(1).forEach(function (r) {
      emailCols.forEach(function (i) {
        const v = String(r[i] || '').trim();
        if (v && v.indexOf('@') !== -1) { r[i] = encodeEmail(v); emails++; }
      });
    });
    if (norm(name) === 'programme index') programmes = rows.slice(1).filter(function (r) { return r.some(function (c) { return String(c).trim(); }); }).length;
    sheets[name] = rows;
  });
  if (!Object.keys(sheets).some(function (n) { return norm(n) === 'programme index'; })) {
    throw new Error('This file has no "Programme Index" sheet, so it does not look like the right dataset.');
  }
  const data = { source: 'dataset.xlsx', updated: today(), sheets: sheets };
  const text = '/* Made from ' + fileName.replace(/\*\//g, '') + ' on ' + data.updated + ' by build-site.js. Do not edit by hand: edit private/dataset.xlsx and build again. */\n' +
    'window.ROADMAP_DATA = ' + JSON.stringify(data) + ';\n';
  return { text: text, programmes: programmes, emails: emails, sheetCount: Object.keys(sheets).length };
}

function copyFile(rel) {
  if (NEVER_PUBLISH.test(rel)) return false;
  const dest = path.join(OUT, rel);
  fs.mkdirSync(path.dirname(dest), { recursive: true });
  fs.copyFileSync(path.join(ROOT, rel), dest);
  return true;
}

function copyFolder(rel) {
  const src = path.join(ROOT, rel);
  if (!fs.existsSync(src) || !fs.statSync(src).isDirectory()) return 0;
  let n = 0;
  fs.readdirSync(src, { withFileTypes: true }).forEach(function (e) {
    const child = rel + '/' + e.name;
    if (e.name.startsWith('.')) return;
    if (e.isDirectory()) { n += copyFolder(child); return; }
    if (PUBLIC_TYPES.indexOf(path.extname(e.name).toLowerCase()) === -1) return;
    if (copyFile(child)) n++;
  });
  return n;
}

// Every file in dist, as paths relative to dist.
function listOut(dir, base) {
  let out = [];
  fs.readdirSync(dir, { withFileTypes: true }).forEach(function (e) {
    const rel = base ? base + '/' + e.name : e.name;
    if (e.isDirectory()) out = out.concat(listOut(path.join(dir, e.name), rel));
    else out.push(rel);
  });
  return out;
}

// Loads the Excel reader (SheetJS) and checks that it really works.
// It tries, in order:
//   a. vendor/xlsx.full.min.js, loaded the normal Node.js way;
//   b. the same file run as a browser script (some copies only set a
//      global "XLSX" and export nothing to Node.js);
//   c. the "xlsx" npm package, only if it happens to be installed.
// If none of them has XLSX.read, the build stops and says what the
// vendor file looks like, so it is easy to see if it was uploaded wrongly.
function isReader(x) {
  return !!x && typeof x.read === 'function' && !!x.utils && typeof x.utils.sheet_to_json === 'function';
}
function loadExcelReader() {
  const rel = 'vendor/xlsx.full.min.js';
  const file = path.join(ROOT, 'vendor', 'xlsx.full.min.js');
  const tried = [];

  if (!fs.existsSync(file)) {
    tried.push(rel + ' is missing');
  } else {
    // a. Normal Node.js require.
    try {
      const x = require(file);
      if (isReader(x)) return report(x, rel);
      if (x && isReader(x.default)) return report(x.default, rel);
      if (isReader(global.XLSX)) return report(global.XLSX, rel);
      tried.push(rel + ' loaded, but it has no XLSX.read (it exported: ' + describe(x) + ')');
    } catch (e) {
      tried.push(rel + ' could not be loaded: ' + firstLine(e));
    }
    // b. Run it as a browser script in a sandbox, then look for the global.
    try {
      const vm = require('vm');
      const box = { console: console, setTimeout: setTimeout, clearTimeout: clearTimeout, Uint8Array: Uint8Array, ArrayBuffer: ArrayBuffer, Buffer: Buffer };
      box.window = box; box.self = box; box.globalThis = box;
      vm.createContext(box);
      vm.runInContext(fs.readFileSync(file, 'utf8'), box, { filename: rel });
      if (isReader(box.XLSX)) return report(box.XLSX, rel + ' (as a browser script)');
      tried.push(rel + ' run as a browser script also has no XLSX.read');
    } catch (e) {
      tried.push(rel + ' could not be run as a browser script: ' + firstLine(e));
    }
  }

  // c. The npm package, only if the platform installed it. Not required.
  try {
    const x = require('xlsx');
    if (isReader(x)) return report(x, 'the "xlsx" npm package');
    tried.push('the "xlsx" npm package has no XLSX.read');
  } catch (e) {
    tried.push('the "xlsx" npm package is not installed (this is fine)');
  }

  let size = 'missing', start = '';
  if (fs.existsSync(file)) {
    const b = fs.readFileSync(file);
    size = Math.round(b.length / 1024) + ' KB';
    start = b.slice(0, 60).toString('utf8').replace(/\s+/g, ' ').trim();
  }
  stop('Could not load the Excel reader, so dataset.xlsx was not read.\n' +
       'What was tried:\n  - ' + tried.join('\n  - ') + '\n' +
       'In this project, ' + rel + ' is ' + size + (start ? ' and starts with: ' + start : '') + '\n' +
       'The right file is about 861 KB and starts with: /*! xlsx.js (C) 2013-present SheetJS\n' +
       'Fix: replace vendor/xlsx.full.min.js with the correct file.');
}
function report(x, from) {
  console.log('Excel reader: SheetJS ' + (x.version || '(version unknown)') + ', from ' + from + '.');
  return x;
}
function describe(x) {
  if (x === null || x === undefined) return String(x);
  const keys = typeof x === 'object' || typeof x === 'function' ? Object.keys(x) : [];
  if (!keys.length) return 'nothing';
  return keys.slice(0, 8).join(', ') + (keys.length > 8 ? ', ...' : '');
}
function firstLine(e) { return String((e && e.message) || e).split('\n')[0].slice(0, 200); }

function main() {
  console.log('Building the site...');

  // 1. Load the Excel reader that is already in the project.
  const XLSX = loadExcelReader();

  // 2. Find and read dataset.xlsx.
  const found = DATASET_PLACES.filter(function (p) { return fs.existsSync(path.join(ROOT, p)); });
  if (!found.length) stop('Could not find private/dataset.xlsx. It must be in the "private" folder of the project, named exactly dataset.xlsx.\nAlso check that .dockerignore does not list *.xlsx, dataset.xlsx or private/.');
  const dataset = found[0];
  if (found.length > 1) console.log('Note: found ' + found.join(' and ') + '. Using ' + dataset + '.');

  // Warn about other Excel files, for example "private/dataset (1).xlsx", which are NOT used.
  ['', 'private'].forEach(function (dir) {
    const full = path.join(ROOT, dir);
    if (!fs.existsSync(full)) return;
    fs.readdirSync(full).forEach(function (f) {
      const rel = dir ? dir + '/' + f : f;
      if (/\.xlsx$/i.test(f) && rel !== dataset && f !== 'dataset-template.xlsx') {
        console.log('Warning: "' + rel + '" is not used by the site. Only ' + dataset + ' is used.');
      }
    });
  });

  const buf = fs.readFileSync(path.join(ROOT, dataset));
  if (buf.slice(0, 40).toString('latin1').indexOf('git-lfs') !== -1) {
    stop(dataset + ' is stored with Git LFS, so the build only sees a pointer to it. Ask the project owner to turn off LFS for .xlsx files.');
  }
  if (buf.length < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b) {
    stop(dataset + ' is not a normal Excel workbook. It may be password protected, or saved in another format.\nIn Excel, use File > Save As > "Excel Workbook (*.xlsx)" with no password, and upload it again.');
  }

  let res;
  try {
    const wb = XLSX.read(buf, { type: 'buffer' });
    if (!wb || !wb.SheetNames || !wb.SheetNames.length) throw new Error('the workbook has no sheets');
    res = build(XLSX, wb, path.basename(dataset));
  } catch (e) {
    stop('Could not read ' + dataset + ': ' + (e.message || e) + '\nCheck that it is the right dataset, saved as an Excel workbook (.xlsx).');
  }
  if (res.programmes < 1) stop('The "Programme Index" sheet in ' + dataset + ' has no programmes in it.');

  // 3. Write dist/ from scratch, with only the public files.
  fs.rmSync(OUT, { recursive: true, force: true });
  fs.mkdirSync(OUT, { recursive: true });

  ['index.html', 'app.js', 'styles.css'].forEach(function (f) {
    if (!fs.existsSync(path.join(ROOT, f))) stop(f + ' is missing from the project. The site needs it.');
  });
  PUBLIC_FILES.forEach(function (f) { if (fs.existsSync(path.join(ROOT, f))) copyFile(f); });
  PUBLIC_FOLDERS.forEach(copyFolder);
  if (!fs.existsSync(path.join(OUT, 'vendor', 'xlsx.full.min.js'))) stop('vendor/xlsx.full.min.js is missing. The site needs it.');

  fs.writeFileSync(path.join(OUT, 'site-data.js'), res.text, 'utf8');

  // 4. Final safety check: nothing private may be in dist.
  const files = listOut(OUT, '');
  const bad = files.filter(function (f) { return NEVER_PUBLISH.test(f) || /(^|\/)private\//i.test(f); });
  if (bad.length) stop('These private files ended up in the public folder, so the build was stopped: ' + bad.join(', '));

  console.log('Read ' + dataset + ': ' + res.sheetCount + ' sheets, ' + res.programmes + ' programmes, ' +
    res.emails + ' email address' + (res.emails === 1 ? '' : 'es') + ' encoded.');
  console.log('Published ' + files.length + ' files: ' + files.join(', '));
  console.log('Done. The site data is dated ' + today() + '.');
}

main();
