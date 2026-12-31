import { readFile } from 'node:fs/promises';
import vm from 'node:vm';

function assert(cond, msg) {
  if (!cond) throw new Error(msg);
}

function taipeiToday(now = Date.now()) {
  return new Date(now + 8 * 3600000).toISOString().slice(0, 10);
}
function addDays(iso, n) {
  return new Date(Date.parse(iso + 'T00:00:00Z') + n * 86400000).toISOString().slice(0, 10);
}

function memoryStore() {
  const data = new Map();
  return {
    getProperty: k => data.has(k) ? data.get(k) : null,
    setProperty: (k, v) => { data.set(k, String(v)); },
    deleteProperty: k => { data.delete(k); }
  };
}

function makeSheet(name) {
  const rows = [];
  return {
    name,
    hidden: false,
    getLastRow: () => rows.length,
    getMaxRows: () => Math.max(rows.length, 50),
    getMaxColumns: () => 12,
    insertRowsAfter() {},
    insertColumnsAfter() {},
    setFrozenRows() {},
    hideSheet() { this.hidden = true; },
    isSheetHidden() { return this.hidden; },
    getRange(r, c, nr = 1, nc = 1) {
      return {
        getValue: () => (rows[r - 1] && rows[r - 1][c - 1]) ?? '',
        getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => (rows[r - 1 + i] && rows[r - 1 + i][c - 1 + j]) ?? '')),
        setValue: v => { if (!rows[r - 1]) rows[r - 1] = []; rows[r - 1][c - 1] = v; },
        setValues: vals => {
          vals.forEach((line, i) => {
            if (!rows[r - 1 + i]) rows[r - 1 + i] = [];
            line.forEach((v, j) => { rows[r - 1 + i][c - 1 + j] = v; });
          });
        },
        setNumberFormat() { return this; },
        clearContent: () => { for (let i = 0; i < nr; i++) rows[r - 1 + i] = []; }
      };
    }
  };
}

async function loadBackend(nowMs) {
  const src = await readFile(new URL('../backend/Code.gs', import.meta.url), 'utf8');
  const sheets = {};
  const props = memoryStore();
  const clock = { now: nowMs };
  const context = {
    console,
    Date: class extends Date {
      constructor(...args) { super(...(args.length ? args : [clock.now])); }
      static now() { return clock.now; }
    },
    JSON, Math, Object, Array, String, Number, Boolean, RegExp, Error,
    SpreadsheetApp: {
      openById: () => ({
        getSheetByName: n => sheets[n] || null,
        insertSheet: n => (sheets[n] = makeSheet(n))
      }),
      flush() {}
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => props },
    Utilities: {
      formatDate: (d, tz, fmt) => {
        const t = new Date(d.getTime() + 8 * 3600000);
        const iso = t.toISOString();
        if (fmt === 'yyyy-MM-dd') return iso.slice(0, 10);
        return iso.slice(0, 10) + ' ' + iso.slice(11, 19);
      },
      getUuid: () => 'uuid-' + Math.random().toString(16).slice(2),
      computeDigest: () => [1, 2, 3],
      computeHmacSha256Signature: (a, b) => Array.from({ length: 32 }, (_, i) => (a.length + b.length + i) % 256),
      DigestAlgorithm: { SHA_256: 'SHA_256', MD5: 'MD5' },
      Charset: { UTF_8: 'UTF_8' }
    },
    ContentService: { createTextOutput: t => ({ setMimeType: () => t }), MimeType: { JSON: 'JSON' } },
    ScriptApp: { getProjectTriggers: () => [], newTrigger: () => ({ timeBased: () => ({ everyDays: () => ({ atHour: () => ({ inTimezone: () => ({ create() {} }) }) }) }) }) },
    Logger: { log() {} }
  };
  vm.createContext(context);
  vm.runInContext(src, context);
  context.clock = clock;
  return context;
}

function seedState(ctx, today) {
  const roster = {
    Recipe: { DA: ['張家豪', '陳怡君'], DB: ['李冠宇'], NA: ['蔡承恩'], NB: ['楊宗翰'] },
    Inform: { DA: ['王志明'], DB: ['周志偉'], NA: ['賴俊傑'], NB: ['何佩蓉'] },
    Review: { DA: ['甲'], DB: ['乙'], NA: ['丙'], NB: ['丁'] }
  };
  const st = {
    anchor: '2026-12-16',
    baselines: { Recipe: 3, Inform: 6, Review: 20 },
    roster,
    months: {
      [today.slice(0, 7)]: {
        Recipe: {
          [String(+today.slice(8))]: { leave: { DA: ['張家豪'] }, ot: { DB: ['李冠宇'] }, cover: { DB: { 李冠宇: '張家豪' } } }
        }
      }
    },
    leaders: { DA: '', DB: '', NA: '', NB: '' },
    auth: {},
    version: 1,
    invite: '',
    caps: { Recipe: { DA: 1, DB: 1, NA: 1, NB: 1 }, Inform: { DA: 2, DB: 2, NA: 2, NB: 2 }, Review: { DA: 4, DB: 4, NA: 4, NB: 4 } },
    lockDays: 7,
    penalty: { uncovered: 20, cancel: 20, late: 10, leave: 10, other: 0 },
    floor: 20,
    notes: [],
    log: [],
    since: today,
    drawnTo: addDays(today, 14)
  };
  const ss = ctx.SpreadsheetApp.openById();
  const sh = ss.insertSheet('自助排班');
  sh.getRange(2, 1, 1, 2).setValues([['state:0', JSON.stringify(st)]]);
  return st;
}

function session(ctx, id) {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.auth[id] = { salt: 's', hash: 'h', fails: 0, until: 0, sessions: [{ h: ctx.sha_('tok-' + id), exp: Date.now() + 1e12 }] };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  return 'tok-' + id;
}

const results = [];
async function test(name, fn) {
  try { await fn(); results.push(true); console.log('PASS', name); }
  catch (err) { results.push(false); console.error('FAIL', name, err && err.stack || err); }
}

await test('old data without history loads unchanged', async () => {
  const today = taipeiToday();
  const ctx = await loadBackend(Date.now());
  const seeded = seedState(ctx, today);
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(JSON.stringify(st.roster) === JSON.stringify(seeded.roster), 'roster changed');
  assert(st.anchor === seeded.anchor, 'anchor changed');
  assert(st.rosterHistory && st.rosterHistory.length === 1, 'history not migrated');
  assert(st.rosterHistory[0].from === '0001-01-01', 'history should start from the beginning');
});

await test('backend rejects effective dates today or earlier', async () => {
  const today = taipeiToday();
  const ctx = await loadBackend(Date.now());
  seedState(ctx, today);
  const token = session(ctx, 'admin');
  for (const from of [today, addDays(today, -1)]) {
    const r = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.admin', token, cmd: 'add', value: { name: '新人', group: 'Recipe', shift: 'DA', from } });
    assert(r.ok === false, 'should reject ' + from);
    assert(/明天或之後/.test(r.message), r.message);
  }
});

await test('backend rejects today and past record edits for every role', async () => {
  const today = taipeiToday();
  const ctx = await loadBackend(Date.now());
  seedState(ctx, today);
  const mk = today.slice(0, 7), d = +today.slice(8);
  for (const [id, roleShift] of [['admin', 'DA'], ['Recipe|DA|陳怡君', 'DA'], ['Recipe|DA|張家豪', 'DA']]) {
    if (id !== 'admin') {
      const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
      if (id.startsWith('Recipe|DA|陳怡君')) st.leaders.DA = id;
      ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
    }
    const token = session(ctx, id);
    const r = ctx.v2_(ctx.SpreadsheetApp.openById(), {
      action: 'v2.ops', token,
      ops: [{ mk, g: 'Recipe', s: roleShift, name: id === 'admin' ? '張家豪' : id.split('|')[2], d, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
    });
    const msg = (r.conflicts || []).join(' ') + (r.message || '');
    assert(/不可修改/.test(msg), id + ' edit was not rejected: ' + JSON.stringify(r));
  }
});

await test('Taipei midnight and month boundary keep today frozen', async () => {
  // 2026-12-31 15:59 UTC = 台北 23:59；16:00 UTC = 台北 2027-01-01 00:00
  const before = Date.UTC(2026, 11, 31, 15, 59, 0);
  const after = Date.UTC(2026, 11, 31, 16, 0, 0);
  const ctx = await loadBackend(before);
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  const reject = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.admin', token, cmd: 'add', value: { name: '跨日', group: 'Recipe', shift: 'DB', from: '2026-12-31' } });
  assert(reject.ok === false, 'Dec 31 should still be today before Taipei midnight');
  const ok = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.admin', token, cmd: 'add', value: { name: '跨日', group: 'Recipe', shift: 'DB', from: '2027-01-01' } });
  assert(ok.ok, ok.message);
  assert(!ok.data.roster.Recipe.DB.includes('跨日'), 'today roster changed before midnight');
  ctx.clock.now = after;
  const pulled = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert(pulled.data.roster.Recipe.DB.includes('跨日'), 'Jan 1 Taipei should apply the scheduled add');
  const pastEdit = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token,
    ops: [{ mk: '2026-12', g: 'Recipe', s: 'DA', name: '張家豪', d: 31, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
  });
  assert(/不可修改/.test((pastEdit.conflicts || []).join(' ')), 'Dec 31 became editable after month rollover');
});

function setLeaders(ctx, leaders) {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.leaders = { DA: '', DB: '', NA: '', NB: '', ...leaders };
  for (const id of Object.values(st.leaders)) {
    if (id) st.auth[id] = st.auth[id] || { salt: 's', hash: 'h', fails: 0, until: 0, sessions: [] };
  }
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
}

function ensureAuth(ctx, id) {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.auth[id] = st.auth[id] || { salt: 's', hash: 'h', fails: 0, until: 0, sessions: [] };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
}

function leadersOf(ctx) {
  return ctx.v2Load_(ctx.SpreadsheetApp.openById()).leaders;
}

await test('member moved to a leaderless shift does not become leader', async () => {
  const start = Date.UTC(2026, 11, 31, 4, 0, 0);
  const ctx = await loadBackend(start);
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君' });
  ensureAuth(ctx, 'Recipe|DA|張家豪');
  const token = session(ctx, 'admin');
  const moved = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.admin', token, cmd: 'move',
    value: { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-01', records: 'keep' }
  });
  assert(moved.ok, moved.message);
  assert(leadersOf(ctx).DA === 'Recipe|DA|陳怡君', 'leader changed before effective date');
  assert(leadersOf(ctx).DB === '', 'empty shift gained a leader before effective date');
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const leaders = leadersOf(ctx);
  assert(leaders.DB === '', 'member became leader: ' + leaders.DB);
  assert(leaders.DA === 'Recipe|DA|陳怡君', 'unrelated leader changed');
});

await test('leader keeps the role on the new shift and old shift is cleared', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君' });
  const token = session(ctx, 'admin');
  const moved = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.admin', token, cmd: 'move',
    value: { id: 'Recipe|DA|陳怡君', group: 'Recipe', shift: 'DB', from: '2027-01-01', records: 'keep' }
  });
  assert(moved.ok, moved.message);
  assert(leadersOf(ctx).DA === 'Recipe|DA|陳怡君', 'leader moved before effective date');
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const leaders = leadersOf(ctx);
  assert(leaders.DA === '', 'old shift leader was not cleared');
  assert(leaders.DB === 'Recipe|DB|陳怡君', 'leader did not follow the person: ' + leaders.DB);
});

await test('leader moved onto an occupied shift does not replace the existing leader', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君', DB: 'Recipe|DB|李冠宇' });
  const token = session(ctx, 'admin');
  const moved = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.admin', token, cmd: 'move',
    value: { id: 'Recipe|DA|陳怡君', group: 'Recipe', shift: 'DB', from: '2027-01-01', records: 'keep' }
  });
  assert(moved.ok, moved.message);
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  const pulled = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const leaders = leadersOf(ctx);
  assert(leaders.DB === 'Recipe|DB|李冠宇', 'existing leader was overwritten: ' + leaders.DB);
  assert(leaders.DA === '', 'old shift should be cleared');
  const note = JSON.stringify(pulled.admin || {}) + JSON.stringify(ctx.v2Load_(ctx.SpreadsheetApp.openById()).log || []) + JSON.stringify(ctx.v2Load_(ctx.SpreadsheetApp.openById()).leaderConflicts || []);
  assert(/組長/.test(note) && /衝突|已有/.test(note), 'conflict was not reported: ' + note);
});

await test('day-night swap keeps the same leaders on the swapped shifts', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君', NA: 'Recipe|NA|蔡承恩', DB: 'Recipe|DB|李冠宇', NB: 'Recipe|NB|楊宗翰' });
  const token = session(ctx, 'admin');
  const swapped = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.admin', token, cmd: 'dnSwap',
    value: { group: 'Recipe', from: '2027-01-01', records: 'keep' }
  });
  assert(swapped.ok, swapped.message);
  const before = leadersOf(ctx);
  assert(before.DA === 'Recipe|DA|陳怡君' && before.NA === 'Recipe|NA|蔡承恩', 'leaders changed before effective date');
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const leaders = leadersOf(ctx);
  assert(leaders.NA === 'Recipe|NA|陳怡君', 'DA leader lost or changed: ' + leaders.NA);
  assert(leaders.DA === 'Recipe|DA|蔡承恩', 'NA leader lost or changed: ' + leaders.DA);
  assert(leaders.NB === 'Recipe|NB|李冠宇', 'DB leader lost or changed: ' + leaders.NB);
  assert(leaders.DB === 'Recipe|DB|楊宗翰', 'NB leader lost or changed: ' + leaders.DB);
});

await test('v1 move without from still follows leader rules on the effective day', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君' });
  ensureAuth(ctx, 'Recipe|DA|張家豪');
  const token = session(ctx, 'admin');
  const moved = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.admin', token, cmd: 'move',
    value: { id: 'Recipe|DA|張家豪', group: 'Inform', shift: 'NA', records: 'keep' }
  });
  assert(moved.ok, moved.message);
  assert(leadersOf(ctx).NA === '', 'v1 path changed leaders before tomorrow');
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert(leadersOf(ctx).NA === '', 'v1 path made a member into a leader');
  assert(leadersOf(ctx).DA === 'Recipe|DA|陳怡君', 'v1 path cleared an unrelated leader');
});

await test('future roster change does not alter today roster field', async () => {
  const today = taipeiToday();
  const ctx = await loadBackend(Date.now());
  seedState(ctx, today);
  const token = session(ctx, 'admin');
  const before = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const from = addDays(today, 1);
  const r = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.admin', token, cmd: 'dnSwap', value: { group: 'Recipe', from, records: 'keep' } });
  assert(r.ok, r.message);
  assert(JSON.stringify(r.data.roster) === JSON.stringify(before.data.roster), 'today roster field changed');
  assert(r.data.anchor === before.data.anchor, 'today anchor changed');
  const future = ctx.rosterOn_(ctx.v2Load_(ctx.SpreadsheetApp.openById()), from);
  assert(future.Recipe.DA.includes('蔡承恩'), 'future swap missing');
});

const failed = results.filter(x => !x).length;
console.log((results.length - failed) + '/' + results.length + ' passed');
if (failed) process.exit(1);
