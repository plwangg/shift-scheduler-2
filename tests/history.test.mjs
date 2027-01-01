import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { extname, join } from 'node:path';
import { chromium } from 'playwright';

const root = new URL('..', import.meta.url).pathname;

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}

async function withPage(fn) {
  const server = createServer(async (req, res) => {
    const path = req.url.split('?')[0] === '/' ? '/index.html' : req.url.split('?')[0];
    try {
      const body = await readFile(join(root, path));
      res.writeHead(200, { 'content-type': extname(path) === '.html' ? 'text/html; charset=utf-8' : 'application/octet-stream' });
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
  page.setDefaultTimeout(10000);
  try { await fn(page, 'http://127.0.0.1:' + port); }
  finally { await browser.close(); server.close(); }
}

async function confirmAdminPreview(page) {
  const preview = page.locator('#admPreview');
  await preview.waitFor({ state: 'visible' });
  await preview.getByRole('button', { name: '確認儲存' }).click();
  await preview.waitFor({ state: 'hidden' });
}

async function loginAdmin(page, origin) {
  await page.goto(origin + '/?demo=1');
  await page.waitForSelector('#authForm');
  await page.getByRole('button', { name: '管理員' }).click();
  await page.waitForSelector('body:not(.locked)');
  const help = page.locator('#helpDlg');
  if (await help.evaluate(el => el.open).catch(() => false)) await page.locator('#btnHelpOk').click();
}

async function snapshotPast(page) {
  await page.locator('[data-view-btn="schedule"]').first().click();
  const current = await page.evaluate(() => new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit' }).format(new Date()).replace('/', '-'));
  for (let i = 0; i < 3; i++) {
    const label = await page.locator('.m-label').first().innerText();
    if (label.includes(String(+current.slice(5))) && label.includes(current.slice(0, 4))) break;
    await page.locator('#btnPrevM').click();
  }
  await page.locator('[data-view-btn="overview"]').first().click();
  await page.waitForSelector('#view-overview:not([hidden])');
  const now = await page.locator('#ovNow').innerText();
  const heatToday = await page.locator('#ovHeat tbody tr').evaluateAll(rows => rows.map(r => r.querySelector('button')?.getAttribute('aria-label') || ''));
  await page.locator('#btnToday').click();
  await page.waitForSelector('#todayDlg[open]');
  const todayDlg = await page.locator('#tvBody').innerText();
  await page.locator('#btnCloseToday').click();
  await page.locator('[data-view-btn="schedule"]').first().click();
  await page.locator('#btnPrevM').click();
  await page.locator('[data-view-btn="people"]').first().click();
  await page.waitForSelector('#view-people:not([hidden])');
  const stats = await page.locator('#pplBody').innerText();
  await page.locator('[data-view-btn="detail"]').first().click();
  await page.waitForSelector('#view-detail:not([hidden])');
  const detail = await page.locator('#dtBody').innerText();
  return JSON.stringify({ now, heatToday, todayDlg, stats, detail });
}

async function applyAdmin(page, cmd, value) {
  const result = await page.evaluate(({ cmd, value }) => {
    const st = JSON.parse(localStorage.getItem('shift2.demo.state'));
    return { st, cmd, value };
  }, { cmd, value });
  // Drive the same local admin path the practice UI uses, through the dialog when possible.
  await page.locator('[data-view-btn="people"]').locator('visible=true').click();
  if (cmd === 'add') {
    await page.locator('#btnAdmin').click();
    await page.locator('#admAddFrom').fill(value.from);
    await page.locator('#admName').fill(value.name);
    await page.locator('#admGroup').selectOption(value.group);
    await page.locator('#admShift').selectOption(value.shift);
    await page.locator('#admAddForm button[type=submit]').click();
    await confirmAdminPreview(page);
    if (await page.locator('#adminDlg').evaluate(el => el.open)) await page.locator('#btnCloseAdmin').click();
  } else if (cmd === 'dnSwap') {
    await page.locator('#btnAdmin').click();
    await page.locator('#admSwapFrom').fill(value.from);
    await page.locator('#admSwapFrom').dispatchEvent('change');
    await page.locator('#admSwapAll').click();
    await confirmAdminPreview(page);
    if (await page.locator('#adminDlg').evaluate(el => el.open)) await page.locator('#btnCloseAdmin').click();
  } else {
    await page.evaluate(({ cmd, value }) => {
      const key = 'shift2.demo.state';
      const st = JSON.parse(localStorage.getItem(key));
      window.__pendingAdmin = { cmd, value, st };
    }, { cmd, value });
    if (cmd !== 'settings') await page.locator('#btnAdmin').click();
    if (cmd === 'remove') {
      const row = page.locator('.adm-row[data-id="' + value.id + '"]');
      await row.locator('[data-person]').click();
      await page.locator('#admRemoveFrom').fill(value.from);
      await page.locator('.adm-row.open').getByRole('button', { name: '移除' }).click();
      await confirmAdminPreview(page);
    } else if (cmd === 'move') {
      const row = page.locator('.adm-row[data-id="' + value.id + '"]');
      await row.locator('[data-person]').click();
      await page.locator('#admEditGroup').selectOption(value.group);
      await page.locator('#admEditShift').selectOption(value.shift);
      await page.locator('#admMoveFrom').fill(value.from);
      await page.locator('.adm-row.open').getByRole('button', { name: '套用' }).click();
      await confirmAdminPreview(page);
    } else if (cmd === 'settings') {
      if (await page.locator('#adminDlg').evaluate(el => el.open).catch(() => false)) await page.locator('#btnCloseAdmin').click();
      await page.locator('#btnMenu').click();
      await page.locator('#btnSettings').click();
      await page.locator('#setAnchor').fill(value.anchor);
      await page.locator('#setAnchorFrom').fill(value.from);
      await page.locator('#btnSaveSet').click();
      const ask = page.locator('#askDlg');
      if (await ask.evaluate(el => el.open).catch(() => false)) await page.locator('#askOk').click();
    }
    if (await page.locator('#adminDlg').evaluate(el => el.open).catch(() => false)) await page.locator('#btnCloseAdmin').click();
  }
  void result;
}

const results = [];
async function test(name, fn) {
  try { await fn(); results.push(true); console.log('PASS', name); }
  catch (err) { results.push(false); console.error('FAIL', name, err && err.message || err); }
}

await test('old data without history loads unchanged', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const before = await snapshotPast(page);
    const rosterBefore = await page.evaluate(() => {
      const raw = JSON.parse(localStorage.getItem('shift2.demo.state'));
      const roster = raw.roster, anchor = raw.anchor;
      delete raw.rosterHistory;
      localStorage.setItem('shift2.demo.state', JSON.stringify(raw));
      return JSON.stringify({ roster, anchor });
    });
    await page.reload();
    await page.waitForSelector('body:not(.locked), #authForm');
    if (await page.locator('body.locked').count()) {
      await page.getByRole('button', { name: '管理員' }).click();
      await page.waitForSelector('body:not(.locked)');
    }
    const rosterAfter = await page.evaluate(() => {
      const raw = JSON.parse(localStorage.getItem('shift2.demo.state'));
      return JSON.stringify({ roster: raw.roster, anchor: raw.anchor });
    });
    assert(rosterAfter === rosterBefore, 'migrated roster/anchor changed');
    const after = await snapshotPast(page);
    assert(after === before, 'migrated views changed');
  });
});

await test('roster changes leave today and past byte-identical', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const future = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      return new Date(Date.parse(t + 'T00:00:00Z') + 2 * 86400000).toISOString().slice(0, 10);
    });
    const before = await snapshotPast(page);
    await page.locator('[data-view-btn="schedule"]').first().click();
    await page.locator('#btnNextM').click();
    await page.locator('#btnNextM').click();
    const futureBefore = await page.locator('#calGrid').innerText();

    await applyAdmin(page, 'add', { name: '測試新人', group: 'Recipe', shift: 'DA', from: future });
    await applyAdmin(page, 'remove', { id: 'Recipe|DA|張家豪', from: future });
    await applyAdmin(page, 'move', { id: 'Recipe|DB|李冠宇', group: 'Inform', shift: 'NA', from: future });
    await applyAdmin(page, 'dnSwap', { from: future });
    await applyAdmin(page, 'settings', { anchor: '2026-12-18', from: future });

    const after = await snapshotPast(page);
    assert(after === before, 'today/past output changed');
    await page.locator('[data-view-btn="schedule"]').first().click();
    await page.locator('#btnNextM').click();
    await page.locator('#btnNextM').click();
    const futureAfter = await page.locator('#calGrid').innerText();
    assert(futureAfter !== futureBefore, 'future calendar did not change');
  });
});

await test('editing a scheduled move survives rerender and add can be edited in the list', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const future = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      return new Date(Date.parse(t + 'T00:00:00Z') + 3 * 86400000).toISOString().slice(0, 10);
    });
    await applyAdmin(page, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: future });
    await page.locator('[data-view-btn="people"]').first().click();
    await page.locator('#btnAdmin').click();
    await page.locator('#admEvents').getByRole('button', { name: '修改' }).click();
    await page.locator('#admSearch').fill('家');
    await page.locator('#admSearch').fill('');
    await page.locator('#admEventShift').selectOption('NA');
    await page.locator('#admEvents .adm-event.open').getByRole('button', { name: '套用' }).click();
    await confirmAdminPreview(page);
    const events = await page.evaluate(() => JSON.parse(localStorage.getItem('shift2.demo.state')).rosterEvents || []);
    assert(events.filter(e => e.type === 'move').length === 1, 'rerender created a second move');
    assert(events.find(e => e.type === 'move').payload.shift === 'NA', 'edited move did not stick');

    await page.locator('#admName').fill('排程新人');
    await page.locator('#admAddForm button[type=submit]').click();
    await confirmAdminPreview(page);
    assert(await page.locator('#admName').inputValue() === '', 'add did not clear the name field');
    const addRow = page.locator('#admEvents .adm-event', { hasText: '排程新人' });
    await addRow.getByRole('button', { name: '修改' }).click();
    await addRow.locator('select').nth(1).selectOption('NB');
    await addRow.getByRole('button', { name: '套用' }).click();
    await confirmAdminPreview(page);
    const after = await page.evaluate(() => JSON.parse(localStorage.getItem('shift2.demo.state')).rosterEvents || []);
    assert(after.find(e => e.type === 'add').payload.shift === 'NB', 'scheduled add was not edited');
  });
});

await test('manual swap date is not overwritten by the suggestion', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    const dates = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      const add = n => new Date(Date.parse(t + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10);
      return { tomorrow: add(1), later: add(10) };
    });
    await page.locator('#admSwapFrom').fill(dates.later);
    await page.locator('#admSwapFrom').dispatchEvent('change');
    await page.locator('#admSwapAll').click();
    await confirmAdminPreview(page);
    await page.locator('#admSwapFrom').fill(dates.tomorrow);
    await page.locator('#admSwapFrom').dispatchEvent('change');
    await page.locator('#admSwapAll').click();
    const preview = await page.locator('#admPreview').innerText();
    assert(preview.includes(dates.tomorrow), 'swap overwrote the chosen tomorrow date: ' + preview);
    assert(preview.includes('將清空'), 'all-group preview missing clear summary: ' + preview);
  });
});

await test('cancel preview keeps a back button and says cleared records stay gone', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const future = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      return new Date(Date.parse(t + 'T00:00:00Z') + 4 * 86400000).toISOString().slice(0, 10);
    });
    await applyAdmin(page, 'dnSwap', { from: future });
    await page.locator('[data-view-btn="people"]').first().click();
    await page.locator('#btnAdmin').click();
    await page.locator('#admEvents').getByRole('button', { name: '取消' }).click();
    const preview = page.locator('#admPreview');
    await preview.waitFor({ state: 'visible' });
    assert(await preview.getByRole('button', { name: '返回' }).isVisible(), 'cancel preview missing back');
    const text = await preview.innerText();
    assert(text.includes('不會恢復'), 'cancel preview did not say cleared records stay gone: ' + text);
    await preview.getByRole('button', { name: '返回' }).click();
  });
});

await test('editing a scheduled add keeps that event date', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const dates = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      const add = n => new Date(Date.parse(t + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10);
      return { eventDay: add(6), otherDay: add(2) };
    });
    await applyAdmin(page, 'add', { name: '日期新人', group: 'Recipe', shift: 'DA', from: dates.eventDay });
    await page.locator('[data-view-btn="people"]').first().click();
    await page.locator('#btnAdmin').click();
    const row = page.locator('#admEvents .adm-event', { hasText: '日期新人' });
    await row.getByRole('button', { name: '修改' }).click();
    await row.locator('select').nth(1).selectOption('DB');
    await row.getByRole('button', { name: '套用' }).click();
    await confirmAdminPreview(page);
    const ev = await page.evaluate(() => (JSON.parse(localStorage.getItem('shift2.demo.state')).rosterEvents || []).find(e => e.type === 'add' && e.payload.name === '日期新人'));
    assert(ev && ev.payload.shift === 'DB', 'shift was not updated');
    assert(ev.from === dates.eventDay, 'edit changed the event date to ' + (ev && ev.from));
  });
});

await test('move preview lists draw slots that will be cleared', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const future = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      return new Date(Date.parse(t + 'T00:00:00Z') + 5 * 86400000).toISOString().slice(0, 10);
    });
    await page.evaluate((iso) => {
      const st = JSON.parse(localStorage.getItem('shift2.demo.state'));
      const mk = iso.slice(0, 7), d = String(+iso.slice(8));
      st.months[mk] = st.months[mk] || {};
      st.months[mk].Recipe = st.months[mk].Recipe || {};
      st.months[mk].Recipe[d] = { leave: {}, ot: { DA: ['張家豪'] }, cover: {}, draw: { DA: { cap: 1, order: ['張家豪'], win: ['張家豪'] } } };
      localStorage.setItem('shift2.demo.state', JSON.stringify(st));
    }, future);
    await page.reload();
    await page.waitForSelector('body:not(.locked), #authForm');
    if (await page.locator('body.locked').count()) await page.getByRole('button', { name: '管理員' }).click();
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    const row = page.locator('.adm-row[data-id="Recipe|DA|張家豪"]');
    await row.locator('[data-person]').click();
    await page.locator('#admMoveFrom').fill(future);
    await page.locator('#admEditShift').selectOption('DB');
    await page.locator('.adm-row.open').getByRole('button', { name: '套用' }).click();
    const text = await page.locator('#admPreview').innerText();
    await page.locator('#admPreview details').evaluate(el => { el.open = true; });
    const opened = await page.locator('#admPreview').innerText();
    assert(opened.includes('抽籤') && opened.includes('張家豪'), 'preview did not list the draw slot: ' + opened);
    await page.locator('#admPreview').getByRole('button', { name: '返回' }).click();
  });
});

await test('moving an add event earlier does not preview a clear', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const dates = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      const add = n => new Date(Date.parse(t + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10);
      return { later: add(8), earlier: add(4) };
    });
    await applyAdmin(page, 'add', { name: '預覽新人', group: 'Recipe', shift: 'DA', from: dates.later });
    await page.evaluate((iso) => {
      const st = JSON.parse(localStorage.getItem('shift2.demo.state'));
      const mk = iso.slice(0, 7), d = String(+iso.slice(8));
      st.months[mk] = st.months[mk] || {};
      st.months[mk].Recipe = st.months[mk].Recipe || {};
      st.months[mk].Recipe[d] = { leave: { DA: ['預覽新人'] }, ot: {}, cover: {} };
      localStorage.setItem('shift2.demo.state', JSON.stringify(st));
    }, dates.earlier);
    await page.reload();
    await page.waitForSelector('body:not(.locked), #authForm');
    if (await page.locator('body.locked').count()) await page.getByRole('button', { name: '管理員' }).click();
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    const row = page.locator('#admEvents .adm-event', { hasText: '預覽新人' });
    await row.locator('.adm-event-from').fill(dates.earlier);
    await row.getByRole('button', { name: '改日期' }).click();
    const text = await page.locator('#admPreview').innerText();
    assert(!text.includes('將清空') && !text.includes('清空後須由本人'), 'add date preview showed a clear warning: ' + text);
    await page.locator('#admPreview').getByRole('button', { name: '返回' }).click();
  });
});

await test('admin dialog has one all-group swap and no shared effective date', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    assert(await page.locator('#admFrom').count() === 0, 'shared effective date is still present');
    assert(await page.locator('[data-swap]').count() === 0, 'per-group swap buttons are still present');
    const swap = page.locator('#admSwapAll');
    await swap.waitFor({ state: 'visible' });
    const text = await page.locator('#adminDlg').innerText();
    assert(text.includes('全體日夜切換'), 'missing all-group swap');
    assert(text.includes('尚無切換紀錄'), 'missing empty swap history: ' + text);
    assert(!/建議 20\d\d-/.test(text), 'suggested a swap date without history: ' + text);
  });
});

await test('move and remove dates sit next to their own buttons', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    const row = page.locator('.adm-row[data-id="Recipe|DA|張家豪"]');
    await row.locator('[data-person]').click();
    assert(await page.locator('#admMoveFrom').count() === 1, 'move date is missing');
    assert(await page.locator('#admRemoveFrom').count() === 1, 'remove date is missing');
    assert(await page.locator('#admEditFrom').count() === 0, 'move and remove still share one date');
    await page.locator('#admMoveFrom').fill(await page.locator('#admMoveFrom').inputValue());
    await page.locator('#admRemoveFrom').evaluate(el => { el.value = el.min; });
  });
});

await test('move preview shows a count before the detail list', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const future = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      return new Date(Date.parse(t + 'T00:00:00Z') + 5 * 86400000).toISOString().slice(0, 10);
    });
    await page.evaluate((iso) => {
      const st = JSON.parse(localStorage.getItem('shift2.demo.state'));
      const mk = iso.slice(0, 7), d = String(+iso.slice(8));
      st.months[mk] = st.months[mk] || {};
      st.months[mk].Recipe = st.months[mk].Recipe || {};
      st.months[mk].Recipe[d] = { leave: { DA: ['張家豪'] }, ot: {}, cover: {} };
      localStorage.setItem('shift2.demo.state', JSON.stringify(st));
    }, future);
    await page.reload();
    await page.waitForSelector('body:not(.locked), #authForm');
    if (await page.locator('body.locked').count()) await page.getByRole('button', { name: '管理員' }).click();
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    const row = page.locator('.adm-row[data-id="Recipe|DA|張家豪"]');
    await row.locator('[data-person]').click();
    await page.locator('#admEditShift').selectOption('DB');
    await page.locator('#admMoveFrom').fill(future);
    await page.locator('.adm-row.open').getByRole('button', { name: '套用' }).click();
    const preview = page.locator('#admPreview');
    await preview.waitFor({ state: 'visible' });
    const summary = preview.locator('details summary');
    assert(await summary.count() === 1, 'move preview did not summarize the clear count');
    assert(/將清空 \d+ 人、\d+ 筆/.test(await summary.innerText()), 'move preview summary text is wrong: ' + await preview.innerText());
    await preview.getByRole('button', { name: '返回' }).click();
  });
});

await test('swap edit button is gone and reopening restores the suggested date', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    const dates = await page.evaluate(() => {
      const t = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
      const add = n => new Date(Date.parse(t + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10);
      return { swap: add(6), manual: add(9) };
    });
    await applyAdmin(page, 'dnSwap', { from: dates.swap });
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#btnAdmin').click();
    const swapRow = page.locator('#admEvents .adm-event', { hasText: '全體日夜切換' });
    assert(await swapRow.getByRole('button', { name: '修改' }).count() === 0, 'swap still has an empty edit button');
    assert(await page.locator('#admSwapAll').evaluate(el => el.classList.contains('btn')), 'swap button is missing btn');
    await page.locator('#admSwapFrom').fill(dates.manual);
    await page.locator('#admSwapFrom').dispatchEvent('change');
    await page.locator('#btnCloseAdmin').click();
    await page.locator('#btnAdmin').click();
    const shown = await page.locator('#admSwapFrom').inputValue();
    assert(shown !== dates.manual, 'reopening kept the manual swap date: ' + shown);
    const hint = await page.locator('#admSwapHint').innerText();
    assert(hint.includes('建議') && shown === hint.slice(hint.indexOf('建議') + 3).trim(), 'reopened date is not the suggestion: ' + shown + ' / ' + hint);
  });
});

await test('admin can edit today records from the day sheet', async () => {
  await withPage(async (page, origin) => {
    await loginAdmin(page, origin);
    await page.locator('[data-view-btn="people"]').locator('visible=true').click();
    await page.locator('#pplBody button', { hasText: '代登記' }).first().click();
    const today = await page.evaluate(() => +new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Taipei', day: '2-digit' }).format(new Date()));
    await page.locator('.day[data-day="' + today + '"]').click();
    await page.waitForSelector('#dayDlg[open]');
    const enabled = await page.locator('#dayDlg button:not([disabled])').evaluateAll(btns => btns.map(b => b.textContent.trim()).filter(t => /請假|加班|取消|代班/.test(t)));
    assert(enabled.length > 0, 'admin still cannot edit today');
  });
});

const failed = results.filter(x => !x).length;
console.log((results.length - failed) + '/' + results.length + ' passed');
if (failed) process.exit(1);
