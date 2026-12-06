// Saves a PNG of every screen at phone size (360 x 800), in light and dark, into test-output/photos/.
// Runs against Chromium only and emulates the phone's colour-scheme setting, so it works on both
// the current release and 0.9.0 (for before/after review).
//
// Usage: node test/browser/photos.mjs

import { spawn } from 'node:child_process';
import { createServer } from 'node:net';
import { mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { isDeepStrictEqual } from 'node:util';
import { chromium } from 'playwright';

const root = fileURLToPath(new URL('../../', import.meta.url));
const outDir = fileURLToPath(new URL('../../test-output/photos/', import.meta.url));
const NOW = new Date('2026-11-10T12:00:00Z');
const SCENARIO = 'goals';
const PHONE = { viewport: { width: 360, height: 800 }, deviceScaleFactor: 2, isMobile: true, hasTouch: true };
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function soon(what, read, want, ms = 10000) {
  const holds = typeof want === 'function' ? want : (v) => isDeepStrictEqual(v, want);
  const t0 = Date.now();
  let last;
  for (;;) {
    try {
      last = await read();
      if (holds(last)) return last;
    } catch (e) {
      last = `error: ${e.message.split('\n')[0]}`;
    }
    if (Date.now() - t0 > ms) throw new Error(`${what}: not so after ${Date.now() - t0} ms; last seen ${JSON.stringify(last)}`);
    await new Promise((r) => setTimeout(r, 50));
  }
}

const freePort = () => new Promise((resolve, reject) => {
  const s = createServer();
  s.on('error', reject);
  s.listen(0, '127.0.0.1', () => { const { port } = s.address(); s.close(() => resolve(port)); });
});

async function startServer(port) {
  const proc = spawn(process.execPath, ['scripts/serve.mjs', String(port)], { cwd: root, stdio: ['ignore', 'pipe', 'inherit'] });
  await new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('the test server did not start within 10 s')), 10000);
    proc.stdout.on('data', (b) => { if (String(b).includes(`:${port}`)) { clearTimeout(timer); resolve(); } });
    proc.on('exit', (code) => { clearTimeout(timer); reject(new Error(`the test server stopped (exit code ${code})`)); });
  });
  return proc;
}

async function fixture(base, name) {
  const js = await (await fetch(`${base}__dev/fixture.js?name=${name}`)).text();
  const { name: fileName, b64 } = JSON.parse(js.replace(/^window\.__fixture = /, '').replace(/;\s*$/, ''));
  return { name: fileName, bytes: Buffer.from(b64, 'base64') };
}

mkdirSync(outDir, { recursive: true });
const port = await freePort();
const server = await startServer(port);
process.on('exit', () => server.kill());
const base = `http://127.0.0.1:${port}/`;
const book = await fixture(base, SCENARIO);
const browser = await chromium.launch();

try {
  for (const theme of ['light', 'dark']) {
    const context = await browser.newContext({ ...PHONE, locale: 'en-US', timezoneId: 'UTC', colorScheme: theme });
    const page = await context.newPage();
    page.setDefaultTimeout(10000);
    await page.clock.setFixedTime(NOW);
    const errors = [];
    page.on('pageerror', (e) => errors.push(e.message));

    const snap = async (name) => {
      const file = `${name}-${theme}.png`;
      await page.screenshot({ path: `${outDir}${file}`, fullPage: true });
      console.log(`saved ${file}`);
    };
    const text = (sel) => page.evaluate((s) => document.querySelector(s)?.textContent?.replace(/\s+/g, ' ').trim() ?? null, sel);
    const tab = (name) => page.click(`.tabs button[data-tab="${name}"]`);

    // 1. Empty start screen before import
    await page.goto(base);
    await soon('start screen', () => text('main h2'), 'Start with your workbook');
    await snap('start');

    // 2. Import synthetic workbook -> opens October 2026 inside Ledger
    await page.setInputFiles('main input[type=file]', { name: book.name, mimeType: XLSX_TYPE, buffer: book.bytes });
    await soon('month screen', () => text('#month-title'), 'October 2026');
    await snap('month');

    // 3. Dashboard
    await tab('dashboard');
    await soon('dashboard', () => page.isVisible('.tiles'), true);
    await snap('dashboard');

    // 4. Health checks
    await page.click('#attention');
    await soon('health checks', () => text('.sub-head h2'), 'Health checks');
    await snap('checks');
    await page.goBack();
    await soon('back to dashboard', () => page.isVisible('.tiles'), true);

    // 5. Ledger list
    await tab('ledger');
    await soon('ledger', () => page.isVisible('#next-fill'), true);
    await snap('ledger');

    // 6. Giving with Tithe by month open
    await tab('giving');
    await soon('giving', () => page.isVisible('#tithe-card'), true);
    await page.click('#tithe-months summary');
    await soon('tithe by month open', () => page.evaluate(() => !!document.getElementById('tithe-months')?.open), true);
    await snap('giving');

    // 7. Goals
    await tab('goals');
    await soon('goals', () => page.isVisible('#goals'), true);
    await snap('goals');

    // 8. Workbook page
    await page.click('#changes-chip');
    await soon('workbook page', () => text('.sub-head h2'), 'Workbook');
    await snap('workbook');

    if (errors.length) throw new Error(`${theme} page errors: ${errors.join('; ')}`);
    await context.close();
  }
} finally {
  await browser.close();
  server.kill();
}
