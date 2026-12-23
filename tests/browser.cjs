// Purpose: open web/index.html in Edge (Pyodide); check CSV downloads and SQL panel results match native Python
// Version: v04
// Run from the simulator folder: node tests/browser.cjs   (needs: npm install, Edge, Python on PATH or PYTHON)
const {chromium} = require('playwright');
const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');
const {execFileSync} = require('node:child_process');

const root = path.join(__dirname, '..');
const webDir = path.join(root, 'web');
const files = {'/': 'index.html', '/rtr.py': 'rtr.py', '/reports.py': 'reports.py',
  '/reports.json': 'reports.json', '/page.py': 'page.py', '/cmsdata.py': 'cmsdata.py', '/cmssqlite.py': 'cmssqlite.py',
  '/data/CallData.sqlite': 'data/CallData.sqlite', '/data/Mapping.sqlite': 'data/Mapping.sqlite',
  '/data/Reporting.sqlite': 'data/Reporting.sqlite', '/data/Employee.sqlite': 'data/Employee.sqlite'};

// Serve only the page, its Python modules and the warehouse files, on loopback
const server = http.createServer((req, res) => {
  const file = files[req.url];
  if (!file) { res.writeHead(404); return res.end(); }
  const type = file.endsWith('.html') ? 'text/html' : file.endsWith('.sqlite') ? 'application/octet-stream' : 'text/plain';
  res.setHeader('Content-Type', type);
  res.end(fs.readFileSync(path.join(webDir, file)));
});

// Native result of the same SQL panel query (page.sqlRun returns JSON)
function nativeSql(sql) {
  const code = "import sys\nsys.path.insert(0, 'web')\nimport page\nsys.stdout.write(page.sqlRun(sys.argv[1]))";
  return JSON.parse(execFileSync(process.env.PYTHON || 'python', ['-B', '-c', code, sql], {cwd: root}).toString());
}

async function checkSqlPanel(page) {
  for (const index of [1, 2, 3]) {  // 3: agent day joined to the roster
    await page.selectOption('#sqlExample', String(index));
    const sql = await page.inputValue('#sqlText');
    await page.click('#sqlRun');
    await page.waitForFunction(() => /row\(s\)|error|Could not/i.test(document.querySelector('#sqlStatus').textContent), null, {timeout: 120000});
    const status = await page.textContent('#sqlStatus');
    if (!/row\(s\)/.test(status)) throw Error('SQL panel: ' + status);
    const shown = await page.$$eval('#sqlResult tr', rows => rows.map(r => Array.from(r.cells, c => c.textContent)));
    const native = nativeSql(sql);
    if (native.error) throw Error('native SQL error: ' + native.error);
    const expected = [native.columns].concat(native.rows.map(r => r.map(v => v === null ? 'NULL' : String(v))));
    if (JSON.stringify(shown) !== JSON.stringify(expected)) throw Error('SQL example ' + index + ' differs from native');
    console.log('SQL example', index, 'OK (' + native.rows.length + ' rows)');
  }
  await page.fill('#sqlText', 'DELETE FROM [CallData].[hsplit]');
  await page.click('#sqlRun');
  await page.waitForFunction(() => document.querySelector('#sqlStatus').textContent.startsWith('Query error: Only SELECT'));
  console.log('SQL write refused OK');
}

// Native export bytes for the same seed, time and date
function nativeCsv(kind, seed, clockText, isoDate) {
  const code = [
    'import sys',
    "sys.path.insert(0, 'web')",
    'import reports',
    'seed, clock, day = int(sys.argv[2]), sys.argv[3], sys.argv[4]',
    "text = reports.exportRtrCsv(reports.runSnapshot(seed, clock)) if sys.argv[1] == 'rtr' else " +
      'reports.exportIntervalCsv(reports.runIntervalSnapshot(seed, clock, day))',
    "sys.stdout.buffer.write(text.encode('cp1252'))",
  ].join('\n');
  return execFileSync(process.env.PYTHON || 'python', ['-B', '-c', code, kind, String(seed), clockText, isoDate],
    {cwd: root});
}

async function downloadBytes(page, buttonId) {
  const pending = page.waitForEvent('download');
  await page.click('#' + buttonId);
  const download = await pending;
  return {name: download.suggestedFilename(), bytes: fs.readFileSync(await download.path())};
}

async function compareDownloads(page, label, seed, clockText, isoDate) {
  for (const [kind, buttonId, fileName] of [['rtr', 'downloadRtr', 'RTR Export.csv'],
                                            ['interval', 'downloadInterval', 'RTR Interval Export.csv']]) {
    const got = await downloadBytes(page, buttonId);
    if (got.name !== fileName) throw Error(label + ': unexpected file name ' + got.name);
    if (!got.bytes.equals(nativeCsv(kind, seed, clockText, isoDate))) throw Error(label + ': ' + kind + ' CSV differs');
    console.log(label, kind, 'OK (' + got.bytes.length + ' bytes)');
  }
}

async function goTo(page, seed, clockText, isoDate) {
  await page.selectOption('#speed', '0');
  await page.fill('#seed', String(seed));
  await page.fill('#time', clockText);
  await page.fill('#date', isoDate);
  await page.click('#go');
  await page.waitForFunction(t => document.querySelector('#clock').textContent === t &&
    !document.querySelector('#controls').disabled, clockText, {timeout: 120000});
}

async function check() {
  const browser = await chromium.launch({channel: 'msedge'});
  try {
    const page = await browser.newPage();
    page.on('requestfailed', r => console.log('request failed:', r.url(), r.failure()));
    page.on('console', m => { if (m.type() === 'error') console.log('browser console:', m.text()); });
    await page.goto('http://127.0.0.1:' + server.address().port + '/');
    // Startup runs straight to the default 10:15:00 for seed 42
    await page.waitForFunction(() => document.querySelector('#clock').textContent === '10:15:00' ||
      document.querySelector('#status').textContent.startsWith('Could not'), null, {timeout: 120000});
    console.log(await page.textContent('#status'));
    if (await page.isDisabled('#go')) throw Error('Startup failed');
    if ((await page.$$('#report tbody tr')).length !== 10) throw Error('Expected 10 split rows');

    await compareDownloads(page, 'seed 42 10:15:00', 42, '10:15:00', '2026-06-01');
    await checkSqlPanel(page);

    await goTo(page, 7, '12:30:00', '2026-02-15');
    await compareDownloads(page, 'seed 7 12:30:00', 7, '12:30:00', '2026-02-15');

    // Live clock: run at 60x briefly, pause, then compare at whatever time it reached
    await page.selectOption('#speed', '60');
    await page.waitForTimeout(3500);
    await page.selectOption('#speed', '0');  // stops the pending tick
    await page.waitForTimeout(1200);
    const reached = await page.textContent('#clock');
    if (reached <= '12:30:00') throw Error('Clock did not advance (still ' + reached + ')');
    await compareDownloads(page, 'seed 7 live ' + reached, 7, reached, '2026-02-15');

    // Invalid input shows a message instead of failing
    await page.fill('#seed', '-3');
    await page.click('#go');
    await page.waitForFunction(() => document.querySelector('#status').textContent.startsWith('Seed must'));
    console.log('invalid seed message OK');
  } finally {
    await browser.close();
  }
}

server.listen(0, '127.0.0.1', () => {
  check().then(() => console.log('All browser checks passed.'))
    .catch(error => { console.error('FAILED:', error.message); process.exitCode = 1; })
    .finally(() => server.close());
});
