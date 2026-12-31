import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { extname, join } from 'node:path';
import { chromium } from 'playwright';

const root = new URL('..', import.meta.url).pathname;
const mime = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.css': 'text/css' };

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}

async function withPage(fn) {
  const server = createServer(async (req, res) => {
    const path = req.url.split('?')[0] === '/' ? '/index.html' : req.url.split('?')[0];
    try {
      const body = await readFile(join(root, path));
      res.writeHead(200, { 'content-type': mime[extname(path)] || 'application/octet-stream' });
      res.end(body);
    } catch {
      res.writeHead(404);
      res.end('missing');
    }
  });
  await new Promise(r => server.listen(0, '127.0.0.1', r));
  const { port } = server.address();
  const browser = await chromium.launch({ channel: 'chrome', headless: true });
  const page = await browser.newPage();
  page.setDefaultTimeout(8000);
  try {
    await fn(page, 'http://127.0.0.1:' + port);
  } finally {
    await browser.close();
    server.close();
  }
}

async function dismissHelp(page) {
  const help = page.locator('#helpDlg');
  if (await help.evaluate(el => el.open).catch(() => false)) {
    await page.locator('#btnHelpOk').click();
  }
  const cover = page.locator('#coverDlg');
  if (await cover.evaluate(el => el.open).catch(() => false)) {
    await page.locator('#btnCloseCover').click();
  }
}

async function demoLoginButton(page, label) {
  await page.goto(page.url().includes('demo') ? page.url() : page.url());
  await page.getByRole('button', { name: label }).click();
  await page.waitForSelector('body:not(.locked)');
  await dismissHelp(page);
}

async function demoLoginName(page, name, pin) {
  await page.locator('#authName').fill(name);
  await page.locator('#authGo').click();
  await page.locator('#authPin').fill(pin);
  if (await page.locator('#authPin2').count()) await page.locator('#authPin2').fill(pin);
  await page.locator('#authGo').click();
  await page.waitForSelector('body:not(.locked)');
  await dismissHelp(page);
}

async function openDetail(page) {
  await dismissHelp(page);
  const cover = page.locator('#coverDlg');
  if (await cover.evaluate(el => el.open).catch(() => false)) await page.locator('#btnCloseCover').click();
  const btn = page.locator('[data-view-btn="detail"]').first();
  await btn.click();
  await page.waitForSelector('#view-detail:not([hidden])');
}

function rows(page) {
  return page.locator('#dtBody tbody tr[data-kind]');
}

async function rowTexts(page) {
  return rows(page).evaluateAll(trs => trs.map(tr => ({
    kind: tr.dataset.kind,
    name: tr.dataset.name,
    group: tr.dataset.group,
    shift: tr.dataset.shift,
    text: tr.innerText.replace(/\s+/g, ' ').trim()
  })));
}

const results = [];
async function test(name, fn) {
  try {
    await fn();
    results.push({ name, ok: true });
    console.log('PASS', name);
  } catch (err) {
    results.push({ name, ok: false, err: String(err && err.message || err) });
    console.error('FAIL', name, err && err.message || err);
  }
}

await test('admin sees every overtime and leave row for the current month', async () => {
  await withPage(async (page, origin) => {
    await page.goto(origin + '/?demo=1');
    await page.waitForSelector('#authForm');
    await demoLoginButton(page, '管理員');
    await openDetail(page);
    const list = await rowTexts(page);
    assert(list.length >= 10, 'admin should see the seeded month records, got ' + list.length);
    assert(list.some(r => r.kind === 'leave' && r.name === '張家豪'), 'missing 張家豪 leave');
    assert(list.some(r => r.kind === 'ot' && r.name === '李冠宇' && r.text.includes('張家豪')), 'missing 李冠宇 cover of 張家豪');
    assert(list.some(r => r.group === 'Inform'), 'admin should see Inform');
    assert(list.some(r => r.shift === 'NA' || r.shift === 'NB'), 'admin should see night shift');
    const month = await page.locator('#dtMonthLabel').innerText();
    const now = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit' }).format(new Date());
    assert(month.includes(now.slice(0, 4)) && month.includes(String(+now.slice(5))), 'default month should be current Taipei month, got ' + month);
  });
});

await test('member sees only their own records', async () => {
  await withPage(async (page, origin) => {
    await page.goto(origin + '/?demo=1');
    await page.waitForSelector('#authForm');
    await demoLoginName(page, '張家豪', '1234');
    await openDetail(page);
    const list = await rowTexts(page);
    assert(list.length >= 1, '張家豪 should have leave rows');
    assert(list.every(r => r.name === '張家豪'), 'member saw another person: ' + JSON.stringify(list));
    assert(list.every(r => r.kind === 'leave'), '張家豪 seed has leave only');
    assert(await page.locator('[data-view-btn="overview"]').first().isHidden(), 'member should not see 總覽');
    assert(await page.locator('[data-view-btn="people"]').first().isHidden(), 'member should not see 人員');
  });
});

await test('leader sees own shift pair and not the other pair', async () => {
  await withPage(async (page, origin) => {
    await page.goto(origin + '/?demo=1');
    await page.waitForSelector('#authForm');
    await demoLoginButton(page, '組長　陳怡君（Recipe DA）');
    await openDetail(page);
    const list = await rowTexts(page);
    assert(list.length >= 1, 'leader should see day-shift records');
    assert(list.every(r => r.shift === 'DA' || r.shift === 'DB'), 'leader saw night record: ' + JSON.stringify(list.filter(r => r.shift === 'NA' || r.shift === 'NB')));
    assert(list.some(r => r.name === '張家豪'), 'leader should see 張家豪');
    assert(!list.some(r => r.shift === 'NA' || r.shift === 'NB'), 'leader must not see NA/NB');
  });
});

await test('type filter and person totals follow the visible rows', async () => {
  await withPage(async (page, origin) => {
    await page.goto(origin + '/?demo=1');
    await page.waitForSelector('#authForm');
    await demoLoginButton(page, '管理員');
    await openDetail(page);
    await page.locator('#dtKindSeg button[data-dkind="leave"]').click();
    const leaves = await rowTexts(page);
    assert(leaves.length >= 1, 'leave filter empty');
    assert(leaves.every(r => r.kind === 'leave'), 'leave filter leaked overtime');
    await page.locator('#dtKindSeg button[data-dkind="ot"]').click();
    const ots = await rowTexts(page);
    assert(ots.length >= 1, 'ot filter empty');
    assert(ots.every(r => r.kind === 'ot'), 'ot filter leaked leave');
    assert(ots.some(r => r.text.includes('12')), 'counted overtime should show 12 hours');
    await page.locator('#dtKindSeg button[data-dkind=""]').click();
    await page.locator('#dtPerson').selectOption({ label: '張家豪' }).catch(async () => {
      await page.locator('#dtPerson').fill('張家豪');
    });
    const mine = await rowTexts(page);
    assert(mine.length >= 1 && mine.every(r => r.name === '張家豪'), 'person filter failed');
    const totals = await page.locator('#dtTotals').innerText();
    assert(totals.includes('張家豪'), 'totals missing 張家豪');
    assert(/請假/.test(totals), 'totals should include leave days');
  });
});

await test('csv export contains the filtered rows', async () => {
  await withPage(async (page, origin) => {
    await page.goto(origin + '/?demo=1');
    await page.waitForSelector('#authForm');
    await demoLoginButton(page, '管理員');
    await openDetail(page);
    await page.locator('#dtKindSeg button[data-dkind="leave"]').click();
    const [download] = await Promise.all([
      page.waitForEvent('download'),
      page.locator('#btnDetailCsv').click()
    ]);
    const path = await download.path();
    const csv = await readFile(path, 'utf8');
    assert(csv.includes('張家豪'), 'csv missing 張家豪');
    assert(csv.includes('請假'), 'csv missing 請假');
    assert(!csv.split('\n').slice(1).some(line => line.includes('加班') && !line.includes('請假')), 'leave csv should not list overtime rows');
  });
});

const failed = results.filter(r => !r.ok);
console.log(results.filter(r => r.ok).length + '/' + results.length + ' passed');
if (failed.length) process.exit(1);
