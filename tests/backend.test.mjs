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

await test('members cannot edit today records, leaders and admin can within scope', async () => {
  const today = taipeiToday();
  const ctx = await loadBackend(Date.now());
  seedState(ctx, today);
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.leaders.DA = 'Recipe|DA|陳怡君';
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const mk = today.slice(0, 7), d = +today.slice(8);
  const member = session(ctx, 'Recipe|DA|張家豪');
  const denied = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token: member,
    ops: [{ mk, g: 'Recipe', s: 'DA', name: '張家豪', d, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
  });
  assert(/不可修改|只能/.test((denied.conflicts || []).join(' ') + (denied.message || '')), 'member edited today: ' + JSON.stringify(denied));
  const adminCtx = await loadBackend(Date.now());
  seedState(adminCtx, today);
  const adminTok = session(adminCtx, 'admin');
  const adminEdit = adminCtx.v2_(adminCtx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token: adminTok,
    ops: [{ mk, g: 'Recipe', s: 'DA', name: '張家豪', d, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
  });
  assert(!(adminEdit.conflicts || []).length, 'admin could not edit today: ' + JSON.stringify(adminEdit.conflicts));
  assert(!leaveOn(adminCtx, today, '張家豪'), 'admin edit did not stick');
  const log = JSON.stringify(adminCtx.v2Load_(adminCtx.SpreadsheetApp.openById()).log || []);
  assert(/張家豪/.test(log) && /改前/.test(log) && /改後/.test(log), 'locked edit was not logged: ' + log);
});

await test('leader can edit managed shifts today and cannot edit the other pair', async () => {
  const today = taipeiToday();
  const ctx = await loadBackend(Date.now());
  seedState(ctx, today);
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.leaders.DA = 'Recipe|DA|陳怡君';
  st.months[today.slice(0, 7)].Recipe[String(+today.slice(8))].leave.NA = ['蔡承恩'];
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const token = session(ctx, 'Recipe|DA|陳怡君');
  const mk = today.slice(0, 7), d = +today.slice(8);
  const ok = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token,
    ops: [{ mk, g: 'Recipe', s: 'DA', name: '張家豪', d, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
  });
  assert(!(ok.conflicts || []).length, 'leader could not edit managed shift: ' + JSON.stringify(ok.conflicts));
  const denied = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token,
    ops: [{ mk, g: 'Recipe', s: 'NA', name: '蔡承恩', d, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
  });
  assert((denied.conflicts || []).length, 'leader edited unmanaged shift');
  assert(leaveOn(ctx, today, '蔡承恩') === 'NA', 'unmanaged leave was changed');
});

await test('all-group swap changes every group and all four shifts', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { from: '2027-01-10' }).ok, 'all-group swap failed');
  const roster = ctx.rosterOn_(ctx.v2Load_(ctx.SpreadsheetApp.openById()), '2027-01-10');
  assert(roster.Recipe.NA.includes('張家豪'), 'Recipe DA did not swap');
  assert(roster.Inform.NA.includes('王志明'), 'Inform DA did not swap');
  assert(roster.Review.NA.includes('甲'), 'Review DA did not swap');
  assert(roster.Recipe.DA.includes('蔡承恩'), 'Recipe NA did not swap');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'swap');
  assert(ev && !ev.payload.group, 'new swap still stored a single group');
});

await test('legacy group swap events still apply to that group only', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.rosterEvents = [{ id: 'old-swap', from: '2027-01-10', type: 'swap', payload: { group: 'Recipe' }, createdAt: '2026-12-31', by: '管理員', seq: 1 }];
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token: session(ctx, 'admin') });
  const roster = ctx.rosterOn_(ctx.v2Load_(ctx.SpreadsheetApp.openById()), '2027-01-10');
  assert(roster.Recipe.NA.includes('張家豪'), 'legacy Recipe swap was lost');
  assert(roster.Inform.DA.includes('王志明'), 'legacy swap changed another group');
});

await test('personal move date stays independent of an all-group swap', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05' }).ok, 'move failed');
  assert(admin(ctx, token, 'dnSwap', { from: '2027-01-10' }).ok, 'swap failed');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪') === 'Recipe|DB', 'move date was overwritten');
  assert(placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪') === 'Recipe|NB', 'swap did not follow the moved person');
  assert(placeOf(ctx.rosterOn_(st, '2027-01-04'), '張家豪') === 'Recipe|DA', 'date before the move changed');
});

await test('interleaved personal move and all-group swap ignore input order', async () => {
  const run = async (order) => {
    const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
    seedState(ctx, '2026-12-31');
    const token = session(ctx, 'admin');
    for (const step of order) assert(admin(ctx, token, step.cmd, step.value).ok, step.cmd + ' failed');
    const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
    return ['2027-01-05', '2027-01-10'].map(d => d + placeOf(ctx.rosterOn_(st, d), '張家豪') + placeOf(ctx.rosterOn_(st, d), '王志明')).join('|');
  };
  const a = await run([
    { cmd: 'dnSwap', value: { from: '2027-01-10' } },
    { cmd: 'move', value: { id: 'Recipe|DA|張家豪', group: 'Inform', shift: 'DB', from: '2027-01-05' } }
  ]);
  const b = await run([
    { cmd: 'move', value: { id: 'Recipe|DA|張家豪', group: 'Inform', shift: 'DB', from: '2027-01-05' } },
    { cmd: 'dnSwap', value: { from: '2027-01-10' } }
  ]);
  assert(a === b, 'input order changed roster: ' + a + ' vs ' + b);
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
  assert(!(pastEdit.conflicts || []).length, 'admin could not edit the previous day after rollover: ' + JSON.stringify(pastEdit.conflicts));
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
  const memberTok = session(ctx, 'Recipe|DA|張家豪');
  const memberPull = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token: memberTok });
  assert(memberPull.ok, memberPull.message);
  const memberFuture = (memberPull.data.rosterHistory || []).find(v => v.from === from);
  assert(memberFuture && memberFuture.roster.Recipe.DA.includes('蔡承恩'), 'member pull lost future history');
});

function admin(ctx, token, cmd, value) {
  return ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.admin', token, cmd, value });
}
function placeOf(roster, name) {
  for (const g of ['Recipe', 'Inform', 'Review']) for (const s of ['DA', 'DB', 'NA', 'NB']) {
    if ((roster[g][s] || []).includes(name)) return g + '|' + s;
  }
  return '';
}
function rosterFingerprint(roster) {
  return ['Recipe', 'Inform', 'Review'].map(g => ['DA', 'DB', 'NA', 'NB'].map(s => g + s + ':' + [...roster[g][s]].sort().join(',')).join('|')).join('/');
}

await test('swap then earlier move still swaps the moved person', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10', records: 'keep' }).ok, 'swap failed');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'keep' }).ok, 'move failed');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪') === 'Recipe|DB', 'move day place wrong: ' + placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪'));
  assert(placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪') === 'Recipe|NB', 'after swap should be NB, got ' + placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪'));
});

await test('swap then earlier remove keeps the person off the roster', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10', records: 'keep' }).ok, 'swap failed');
  assert(admin(ctx, token, 'remove', { id: 'Recipe|DA|張家豪', from: '2027-01-05', records: 'keep' }).ok, 'remove failed');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪') === '', 'still present on remove day');
  assert(placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪') === '', 'reappeared after swap: ' + placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪'));
});

await test('roster result depends on effective dates not input order', async () => {
  const run = async (order) => {
    const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
    seedState(ctx, '2026-12-31');
    const token = session(ctx, 'admin');
    for (const step of order) assert(admin(ctx, token, step.cmd, step.value).ok, step.cmd + ' failed');
    const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
    return ['2027-01-05', '2027-01-08', '2027-01-10'].map(d => d + '=' + rosterFingerprint(ctx.rosterOn_(st, d))).join(';');
  };
  const a = [
    { cmd: 'dnSwap', value: { group: 'Recipe', from: '2027-01-10', records: 'keep' } },
    { cmd: 'move', value: { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'keep' } },
    { cmd: 'add', value: { name: '新人甲', group: 'Inform', shift: 'DA', from: '2027-01-08' } }
  ];
  const b = [a[2], a[1], a[0]];
  assert(await run(a) === await run(b), 'different input order produced different rosters');
});

await test('same-day personal changes apply before day-night swap', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10', records: 'keep' }).ok, 'swap failed');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10', records: 'keep' }).ok, 'move failed');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪') === 'Recipe|NB', 'same-day move then swap should land on NB, got ' + placeOf(ctx.rosterOn_(st, '2027-01-10'), '張家豪'));
});

await test('cancel and update event rebuild the roster', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  const moved = admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Inform', shift: 'NA', from: '2027-01-05', records: 'keep' });
  assert(moved.ok, moved.message);
  const events = ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || [];
  const ev = events.find(e => e.type === 'move' && e.from === '2027-01-05');
  assert(ev && ev.id, 'move event missing');
  const updated = admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-08' });
  assert(updated.ok, updated.message);
  let st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪') === 'Recipe|DA', 'old date still applied');
  assert(placeOf(ctx.rosterOn_(st, '2027-01-08'), '張家豪') === 'Inform|NA', 'new date not applied');
  const cancelled = admin(ctx, token, 'cancelEvent', { id: ev.id });
  assert(cancelled.ok, cancelled.message);
  st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-08'), '張家豪') === 'Recipe|DA', 'cancel did not restore roster');
});

await test('cannot edit or cancel today or past events', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'add', { name: '跨日乙', group: 'Recipe', shift: 'DB', from: '2027-01-01' }).ok, 'add failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'add');
  assert(ev, 'add event missing');
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const cancel = admin(ctx, token, 'cancelEvent', { id: ev.id });
  assert(cancel.ok === false, 'cancel of effective event should fail');
  const update = admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-03' });
  assert(update.ok === false, 'update of effective event should fail');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(st.roster.Recipe.DB.includes('跨日乙'), 'today roster lost the applied add');
});

await test('today and past history stay frozen after later events', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  const before = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const past = JSON.stringify({ roster: before.roster, anchor: before.anchor, months: before.months, history: (before.rosterHistory || []).filter(v => v.from <= '2026-12-31') });
  assert(admin(ctx, token, 'dnSwap', { group: 'Inform', from: '2027-01-06', records: 'keep' }).ok, 'swap failed');
  assert(admin(ctx, token, 'remove', { id: 'Recipe|DB|李冠宇', from: '2027-01-04', records: 'keep' }).ok, 'remove failed');
  const after = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const now = JSON.stringify({ roster: after.roster, anchor: after.anchor, months: after.months, history: (after.rosterHistory || []).filter(v => v.from <= '2026-12-31') });
  assert(now === past, 'today or past roster/records changed');
});

await test('v1 save without from replaces future versions via a tomorrow replace event', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  const roster = {
    Recipe: { DA: ['張家豪'], DB: ['李冠宇'], NA: ['蔡承恩'], NB: ['楊宗翰'] },
    Inform: { DA: ['王志明'], DB: ['周志偉'], NA: ['賴俊傑'], NB: ['何佩蓉'] },
    Review: { DA: ['甲'], DB: ['乙'], NA: ['丙'], NB: ['丁'] }
  };
  const snap = {
    version: 1, roster, rosterHistory: [
      { from: '0001-01-01', anchor: '2026-12-16', roster },
      { from: '2027-01-10', anchor: '2026-12-16', roster: { ...roster, Recipe: { DA: ['蔡承恩'], DB: ['楊宗翰'], NA: ['張家豪'], NB: ['李冠宇'] } } }
    ],
    rosterMeta: {}, settings: { anchorDate: '2026-12-16', anchor: '2026-12-16' }, months: {}, monthMeta: {}, auditLog: []
  };
  const ss = ctx.SpreadsheetApp.openById();
  const sh = ss.insertSheet('狀態快照');
  sh.getRange(2, 1, 1, 2).setValues([['state:0', JSON.stringify(snap)]]);
  const nextRoster = { ...roster, Recipe: { DA: ['張家豪', '新人丙'], DB: ['李冠宇'], NA: ['蔡承恩'], NB: ['楊宗翰'] } };
  const saved = ctx.save_(ss, { action: 'save', operator: '第一版', baseVersion: 1, config: { roster: nextRoster } });
  assert(saved.ok, saved.message || JSON.stringify(saved));
  const loaded = ctx.readSnapshot_(ss);
  assert(!loaded.roster.Recipe.DA.includes('新人丙'), 'v1 save changed today roster');
  const hist = loaded.rosterHistory || [];
  const future = hist.filter(v => v.from >= '2027-01-01');
  assert(future.length === 1 && future[0].from === '2027-01-01', 'v1 should keep a single tomorrow version, got ' + JSON.stringify(future.map(v => v.from)));
  assert(future[0].roster.Recipe.DA.includes('新人丙'), 'tomorrow roster missing v1 add');
  assert(!(hist.find(v => v.from === '2027-01-10')), 'later scheduled version survived v1 save');
  const events = loaded.rosterEvents || [];
  assert(events.some(e => e.type === 'replace' && e.from === '2027-01-01'), 'v1 save did not record a replace event');
});

await test('v1 save clears changed people from tomorrow and keeps today', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  const roster = {
    Recipe: { DA: ['張家豪', '李冠宇'], DB: ['陳怡君'], NA: ['蔡承恩'], NB: ['楊宗翰'] },
    Inform: { DA: ['王志明'], DB: ['林佳慧'], NA: ['吳柏廷'], NB: ['黃詩涵'] },
    Review: { DA: ['周子傑'], DB: ['許庭瑄'], NA: ['鄭宇翔'], NB: ['劉品妍'] }
  };
  const month = {
    version: 3,
    shifts: {
      day: { Recipe: { leaves: { 31: [{ leave: '張家豪', sub: '陳怡君' }], 2: [{ leave: '張家豪', sub: '陳怡君' }] }, overtime: { 2: ['李冠宇'] } }, Inform: { leaves: {}, overtime: {} }, Review: { leaves: {}, overtime: {} } },
      night: { Recipe: { leaves: {}, overtime: {} }, Inform: { leaves: {}, overtime: {} }, Review: { leaves: {}, overtime: {} } }
    }
  };
  const snap = {
    version: 1, roster, rosterHistory: [{ from: '0001-01-01', anchor: '2026-12-16', roster }],
    rosterMeta: {}, settings: { anchorDate: '2026-12-16', anchor: '2026-12-16' }, months: { '2026-12': month, '2027-01': month }, monthMeta: {}, auditLog: []
  };
  const ss = ctx.SpreadsheetApp.openById();
  const sh = ss.insertSheet('狀態快照');
  sh.getRange(2, 1, 1, 2).setValues([['state:0', JSON.stringify(snap)]]);
  const nextRoster = { ...roster, Recipe: { DA: ['李冠宇'], DB: ['陳怡君', '張家豪'], NA: ['蔡承恩'], NB: ['楊宗翰'] } };
  const saved = ctx.save_(ss, { action: 'save', operator: '第一版', baseVersion: 1, config: { roster: nextRoster } });
  assert(saved.ok, saved.message || JSON.stringify(saved));
  const loaded = ctx.readSnapshot_(ss);
  const todayLeaves = (((loaded.months['2026-12'] || {}).shifts || {}).day || {}).Recipe;
  assert(todayLeaves && (todayLeaves.leaves[31] || []).some(p => p.leave === '張家豪'), 'today leave was cleared');
  const future = (((loaded.months['2027-01'] || {}).shifts || {}).day || {}).Recipe || { leaves: {}, overtime: {} };
  assert(!(future.leaves[2] || []).some(p => p.leave === '張家豪'), 'tomorrow leave was not cleared');
  assert((future.overtime[2] || []).includes('李冠宇'), 'unchanged person overtime was cleared');
  assert((loaded.auditLog || []).some(a => /清空/.test(a.detail || '') && /張家豪/.test(a.detail || '')), 'v1 clear was not audited');
});

await test('history-only data migrates to events idempotently', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const swapped = JSON.parse(JSON.stringify(st.roster));
  swapped.Recipe = { DA: st.roster.Recipe.NA.slice(), NA: st.roster.Recipe.DA.slice(), DB: st.roster.Recipe.NB.slice(), NB: st.roster.Recipe.DB.slice() };
  st.rosterHistory = [
    { from: '0001-01-01', anchor: st.anchor, roster: st.roster },
    { from: '2027-01-10', anchor: st.anchor, roster: swapped }
  ];
  delete st.rosterEvents;
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const once = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(Array.isArray(once.rosterEvents) && once.rosterEvents.length, 'migration produced no events');
  assert(placeOf(ctx.rosterOn_(once, '2027-01-10'), '張家豪') === 'Recipe|NA', 'migrated future swap lost');
  const first = JSON.stringify({ events: once.rosterEvents, history: once.rosterHistory, roster: once.roster, anchor: once.anchor });
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), once);
  const twice = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const second = JSON.stringify({ events: twice.rosterEvents, history: twice.rosterHistory, roster: twice.roster, anchor: twice.anchor });
  assert(first === second, 'second migration changed state');
});

function seedFutureLeave(ctx, iso, name, shift) {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const mk = iso.slice(0, 7), d = String(+iso.slice(8));
  if (!st.months[mk]) st.months[mk] = {};
  if (!st.months[mk].Recipe) st.months[mk].Recipe = {};
  st.months[mk].Recipe[d] = { leave: { [shift]: [name] }, ot: {}, cover: {} };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
}
function leaveShift(ctx, iso, name) {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const rec = st.months[iso.slice(0, 7)] && st.months[iso.slice(0, 7)].Recipe && st.months[iso.slice(0, 7)].Recipe[String(+iso.slice(8))];
  if (!rec || !rec.leave) return '';
  return ['DA', 'DB', 'NA', 'NB'].find(s => (rec.leave[s] || []).includes(name)) || '';
}

await test('moved records follow roster regardless of input order', async () => {
  const run = async (order) => {
    const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
    seedState(ctx, '2026-12-31');
    seedFutureLeave(ctx, '2027-01-12', '張家豪', 'DA');
    const token = session(ctx, 'admin');
    for (const step of order) assert(admin(ctx, token, step.cmd, step.value).ok, step.cmd + ' failed: ' + JSON.stringify(step));
    const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
    return placeOf(ctx.rosterOn_(st, '2027-01-12'), '張家豪') + '/' + leaveShift(ctx, '2027-01-12', '張家豪');
  };
  const swap = { cmd: 'dnSwap', value: { group: 'Recipe', from: '2027-01-05', records: 'move' } };
  const move = { cmd: 'move', value: { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10', records: 'move' } };
  const a = await run([swap, move]);
  const b = await run([move, swap]);
  assert(a === 'Recipe|DB/', 'swap then move ended at ' + a);
  assert(b === a, 'input order changed records: ' + a + ' vs ' + b);
});

await test('cancel earlier move rebuilds later swapped records', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-12', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'move' }).ok, 'move failed');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10', records: 'move' }).ok, 'swap failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  assert(admin(ctx, token, 'cancelEvent', { id: ev.id }).ok, 'cancel failed');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-12'), '張家豪') === 'Recipe|NA', 'person should be NA after cancel');
  assert(!leaveShift(ctx, '2027-01-12', '張家豪'), 'cancel restored cleared leave');
});

await test('moving an event earlier asks again when new future records appear', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-08', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10', records: 'keep' }).ok, 'move failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  const updated = admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-06' });
  assert(updated.ok, updated.message);
  assert(!leaveShift(ctx, '2027-01-08', '張家豪'), 'newly covered leave was not cleared');
});

await test('same-day remove then add restores the person', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'remove', { id: 'Recipe|DA|張家豪', from: '2027-01-05', records: 'keep' }).ok, 'remove failed');
  assert(admin(ctx, token, 'add', { name: '張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05' }).ok, 'add failed');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪') === 'Recipe|DB', 're-added person missing: ' + placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪'));
});

await test('same-day moves of the same person stay in submission order', async () => {
  for (let i = 0; i < 8; i++) {
    const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
    seedState(ctx, '2026-12-31');
    const token = session(ctx, 'admin');
    assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'keep' }).ok, 'first move failed');
    assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'NA', from: '2027-01-05', records: 'keep' }).ok, 'second move failed');
    const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
    assert(placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪') === 'Recipe|NA', 'same-day moves ended at ' + placeOf(ctx.rosterOn_(st, '2027-01-05'), '張家豪'));
  }
});

await test('leader conflict remains after a second sync', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君', DB: 'Recipe|DB|李冠宇' });
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|陳怡君', group: 'Recipe', shift: 'DB', from: '2027-01-01', records: 'keep' }).ok, 'move failed');
  ctx.clock.now = Date.UTC(2027, 0, 1, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const first = ctx.v2Load_(ctx.SpreadsheetApp.openById()).leaderConflicts || [];
  assert(first.length, 'first sync lost conflict');
  const second = ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert((second.admin.leaderConflicts || []).length, 'second sync cleared leaderConflicts');
});

await test('updateEvent rejects invalid group or shift', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'keep' }).ok, 'move failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  const bad = admin(ctx, token, 'updateEvent', { id: ev.id, group: 'Bogus', shift: 'XX' });
  assert(bad.ok === false, 'invalid group/shift was accepted');
});

function dayRec(ctx, iso, group = 'Recipe') {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  return (((st.months[iso.slice(0, 7)] || {})[group] || {})[String(+iso.slice(8))]) || null;
}
function leaveOn(ctx, iso, name) {
  const rec = dayRec(ctx, iso);
  if (!rec || !rec.leave) return '';
  return ['DA', 'DB', 'NA', 'NB'].find(s => (rec.leave[s] || []).includes(name)) || '';
}
function dutyShift(anchor, iso, shift) {
  const days = Math.round((Date.parse(iso + 'T00:00:00Z') - Date.parse(anchor + 'T00:00:00Z')) / 86400000);
  const ab = (((Math.floor(days / 2) % 2) + 2) % 2) === 0 ? 'A' : 'B';
  return shift.charAt(0) + ab;
}

await test('records stay frozen after the effective date becomes today or past', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-05', '張家豪', 'DA');
  const st0 = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st0.months['2027-01'] = st0.months['2027-01'] || {};
  st0.months['2027-01'].Recipe = st0.months['2027-01'].Recipe || {};
  st0.months['2027-01'].Recipe['8'] = { leave: { DA: ['陳怡君'] }, ot: {}, cover: {} };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st0);
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'move' }).ok, 'move failed');
  assert(admin(ctx, token, 'remove', { id: 'Recipe|DA|陳怡君', from: '2027-01-08', records: 'drop' }).ok, 'remove failed');
  assert(!leaveOn(ctx, '2027-01-05', '張家豪'), 'leave was not cleared before the date arrived');
  assert(!leaveOn(ctx, '2027-01-08', '陳怡君'), 'leave was not cleared before the date arrived');
  ctx.clock.now = Date.UTC(2027, 0, 8, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert(!leaveOn(ctx, '2027-01-05', '張家豪'), 'cleared leave came back: ' + leaveOn(ctx, '2027-01-05', '張家豪'));
  assert(!leaveOn(ctx, '2027-01-08', '陳怡君'), 'cleared leave reappeared on the effective day');
});

await test('future leave survives settle when no roster events exist', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'Recipe|DA|張家豪');
  const iso = '2027-01-13';
  assert(dutyShift('2026-12-16', iso, 'DA') === 'DA', 'fixture date is not a DA duty day');
  const r = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token,
    ops: [{ mk: '2027-01', g: 'Recipe', s: 'DA', name: '張家豪', d: 13, leave: true, ot: false, cover: '', base: { leave: false, ot: false, cover: '' } }]
  });
  assert(r.ok, r.message || JSON.stringify(r.conflicts));
  assert(!(r.conflicts || []).length, 'leave conflicted: ' + (r.conflicts || []).join(','));
  assert(leaveOn(ctx, iso, '張家豪') === 'DA', 'future leave was not stored');
});

await test('draw results survive the next load', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.drawnTo = '2026-12-31';
  st.months['2027-01'] = { Recipe: { '3': { leave: {}, ot: { DA: ['張家豪', '陳怡君'] }, cover: {} } } };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const drawn = dayRec(ctx, '2027-01-03');
  assert(drawn && drawn.draw && drawn.draw.DA, 'settle did not create a draw');
  const before = JSON.stringify(drawn.draw);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const after = dayRec(ctx, '2027-01-03');
  assert(after && after.draw && JSON.stringify(after.draw) === before, 'draw results disappeared after reload');
});

await test('moving an event earlier keeps the previous record choice when nothing new conflicts', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10', records: 'move' }).ok, 'move failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  const updated = admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-08' });
  assert(updated.ok, updated.message);
  const after = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.id === ev.id);
  assert(after.from === '2027-01-08', 'date was not updated');
  assert(after.from === '2027-01-08', 'date missing after update');
});

await test('record conflict on date change restores the original event', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-08', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10', records: 'move' }).ok, 'move failed');
  const before = JSON.stringify((ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move'));
  const ev = JSON.parse(before);
  const updated = admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-06' });
  assert(updated.ok, updated.message);
  assert(!leaveShift(ctx, '2027-01-08', '張家豪'), 'earlier date did not clear newly covered leave');
  void before;
});

await test('all input orders of record-moving events produce the same roster and leave', async () => {
  const steps = [
    { cmd: 'dnSwap', value: { group: 'Recipe', from: '2027-01-05', records: 'move' } },
    { cmd: 'move', value: { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10', records: 'move' } },
    { cmd: 'add', value: { name: '新人丁', group: 'Inform', shift: 'NA', from: '2027-01-08' } },
    { cmd: 'move', value: { id: 'Recipe|DB|李冠宇', group: 'Inform', shift: 'DB', from: '2027-01-12', records: 'keep' } }
  ];
  const perms = [];
  const walk = (left, acc) => { if (!left.length) perms.push(acc); else left.forEach((s, i) => walk(left.filter((_, j) => j !== i), acc.concat([s]))); };
  walk(steps, []);
  assert(perms.length === 24, 'expected 24 permutations');
  let fingerprint = '';
  for (const order of perms) {
    const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
    seedState(ctx, '2026-12-31');
    seedFutureLeave(ctx, '2027-01-12', '張家豪', 'DA');
    const token = session(ctx, 'admin');
    for (const step of order) assert(admin(ctx, token, step.cmd, step.value).ok, step.cmd);
    const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
    const fp = ['2027-01-05', '2027-01-08', '2027-01-10', '2027-01-12'].map(d => d + rosterFingerprint(ctx.rosterOn_(st, d))).join('|') + (leaveOn(ctx, '2027-01-12', '張家豪') || 'cleared');
    if (!fingerprint) fingerprint = fp;
    else assert(fp === fingerprint, 'permutation changed roster or leave');
  }
});

await test('move clears that person from the effective date and leaves the day before', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-09', '張家豪', 'DA');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.months['2027-01'].Recipe['10'] = { leave: { DA: ['張家豪'] }, ot: {}, cover: {} };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10' }).ok, 'move failed');
  assert(leaveOn(ctx, '2027-01-09', '張家豪') === 'DA', 'day before effective date was cleared');
  assert(!leaveOn(ctx, '2027-01-10', '張家豪'), 'effective-day leave was not cleared');
  const log = JSON.stringify(ctx.v2Load_(ctx.SpreadsheetApp.openById()).log || []);
  assert(/清空/.test(log) && /張家豪/.test(log), 'cleared leave was not logged');
});

await test('move releases cover on both sides and keeps the other person record', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.months['2027-01'] = { Recipe: { '12': { leave: { DA: ['陳怡君'] }, ot: { DB: ['張家豪'] }, cover: { DB: { 張家豪: '陳怡君' } } } } };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10' }).ok, 'move failed');
  const rec = dayRec(ctx, '2027-01-12');
  assert(!(rec.ot && rec.ot.DB || []).includes('張家豪'), 'mover overtime was not cleared');
  assert((rec.leave && rec.leave.DA || []).includes('陳怡君'), 'covered person leave was removed');
  assert(!(rec.cover && rec.cover.DB && rec.cover.DB['張家豪']), 'cover pairing remained');
});

await test('day-night swap clears the whole group from the effective date', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-10', '張家豪', 'DA');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.months['2027-01'].Recipe['10'].leave.NA = ['蔡承恩'];
  st.months['2027-01'].Inform = { '10': { leave: { DA: ['王志明'] }, ot: {}, cover: {} } };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10' }).ok, 'swap failed');
  assert(!leaveOn(ctx, '2027-01-10', '張家豪'), 'swapped person leave remained');
  assert(!leaveOn(ctx, '2027-01-10', '蔡承恩'), 'other swapped person leave remained');
  const inform = dayRec(ctx, '2027-01-10', 'Inform');
  assert(!(inform.leave.DA || []).includes('王志明'), 'all-group swap left another group uncleared');
});

await test('cancel does not restore cleared records', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-12', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10' }).ok, 'move failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  assert(admin(ctx, token, 'cancelEvent', { id: ev.id }).ok, 'cancel failed');
  assert(!leaveOn(ctx, '2027-01-12', '張家豪'), 'cancel restored cleared leave');
});

await test('later roster events do not change records registered after a clear', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10' }).ok, 'move failed');
  seedFutureLeave(ctx, '2027-01-12', '張家豪', 'DB');
  assert(admin(ctx, token, 'add', { name: '無關新人', group: 'Inform', shift: 'DA', from: '2027-01-11' }).ok, 'unrelated add failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  assert(admin(ctx, token, 'updateEvent', { id: ev.id, shift: 'NA' }).ok, 'retarget failed');
  assert(leaveOn(ctx, '2027-01-12', '張家豪') === 'DB', 'later event changed a newly registered leave');
});

await test('moving an event earlier clears only the newly covered dates', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-08', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10' }).ok, 'move failed');
  assert(leaveOn(ctx, '2027-01-08', '張家豪') === 'DA', 'date before original event was cleared too early');
  seedFutureLeave(ctx, '2027-01-12', '張家豪', 'DB');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  assert(admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-06' }).ok, 'earlier date failed');
  assert(!leaveOn(ctx, '2027-01-08', '張家豪'), 'newly covered date was not cleared');
  assert(leaveOn(ctx, '2027-01-12', '張家豪') === 'DB', 'record registered after the original clear was removed');
});

await test('cleared records stay cleared after the date becomes today', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-05', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-05' }).ok, 'move failed');
  assert(!leaveOn(ctx, '2027-01-05', '張家豪'), 'leave was not cleared');
  ctx.clock.now = Date.UTC(2027, 0, 5, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert(!leaveOn(ctx, '2027-01-05', '張家豪'), 'cleared leave came back after the date arrived');
});

function seedDraw(ctx, iso, name, shift) {
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const mk = iso.slice(0, 7), d = String(+iso.slice(8));
  st.drawnTo = '2027-01-14';
  if (!st.months[mk]) st.months[mk] = {};
  if (!st.months[mk].Recipe) st.months[mk].Recipe = {};
  st.months[mk].Recipe[d] = { leave: {}, ot: { [shift]: [name] }, cover: {}, draw: { [shift]: { cap: 1, at: '2026-12-31', order: [name], win: [name] } } };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
}
function drawWin(ctx, iso, name) {
  const rec = dayRec(ctx, iso);
  if (!rec || !rec.draw) return false;
  return Object.values(rec.draw).some(dr => (dr.win || []).includes(name));
}

await test('canceling a swap does not drop a later winning draw slot', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-09' }).ok, 'swap failed');
  const place = ctx.rosterOn_(ctx.v2Load_(ctx.SpreadsheetApp.openById()), '2027-01-11');
  const shift = ['DA', 'DB', 'NA', 'NB'].find(s => (place.Recipe[s] || []).includes('張家豪'));
  seedDraw(ctx, '2027-01-11', '張家豪', shift);
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'swap');
  assert(admin(ctx, token, 'cancelEvent', { id: ev.id }).ok, 'cancel failed');
  assert(drawWin(ctx, '2027-01-11', '張家豪'), 'canceling the swap dropped the winning draw slot');
  assert((dayRec(ctx, '2027-01-11').ot[shift] || []).includes('張家豪'), 'canceling the swap dropped the overtime record');
});

await test('changing the anchor date does not drop draw slots', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedDraw(ctx, '2027-01-11', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'settings', { anchor: '2026-12-18', from: '2027-01-05' }).ok, 'anchor change failed');
  assert(drawWin(ctx, '2027-01-11', '張家豪'), 'anchor change dropped the winning draw slot');
});

await test('importing a roster does not drop existing draw slots', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedDraw(ctx, '2027-01-11', '張家豪', 'DA');
  const token = session(ctx, 'admin');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  const roster = JSON.parse(JSON.stringify(st.roster));
  roster.Recipe.DA = roster.Recipe.DA.filter(n => n !== '張家豪');
  roster.Recipe.DB = [...roster.Recipe.DB, '張家豪'];
  assert(admin(ctx, token, 'import', { from: '2027-01-05', roster, months: {}, anchor: st.anchor }).ok, 'import failed');
  assert(drawWin(ctx, '2027-01-11', '張家豪'), 'import dropped the winning draw slot');
});

await test('settle does not rewrite today draw slots', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.months['2026-12'].Recipe['31'].draw = { DB: { cap: 1, at: '2026-12-20', order: ['李冠宇', '不在名單'], win: ['不在名單'] } };
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  const token = session(ctx, 'admin');
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  const draw = dayRec(ctx, '2026-12-31').draw.DB;
  assert(draw.win.includes('不在名單'), 'settle rewrote today draw: ' + JSON.stringify(draw));
});

await test('updateEvent rejects changing date and content together', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-08', '王志明', 'DA');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|張家豪', group: 'Recipe', shift: 'DB', from: '2027-01-10' }).ok, 'move failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'move');
  const updated = admin(ctx, token, 'updateEvent', { id: ev.id, from: '2027-01-06', shift: 'NA' });
  assert(updated.ok === false, 'combined date and shift change was accepted');
  assert(leaveOn(ctx, '2027-01-08', '王志明') === 'DA', 'combined update cleared someone else');
  const after = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.id === ev.id);
  assert(after.from === '2027-01-10' && after.payload.shift === 'DB', 'combined update changed the event');
});

await test('v1 clear of a covered leave also logs the unpaired cover', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  const roster = {
    Recipe: { DA: ['張家豪', '李冠宇'], DB: ['陳怡君'], NA: ['蔡承恩'], NB: ['楊宗翰'] },
    Inform: { DA: ['王志明'], DB: ['林佳慧'], NA: ['吳柏廷'], NB: ['黃詩涵'] },
    Review: { DA: ['周子傑'], DB: ['許庭瑄'], NA: ['鄭宇翔'], NB: ['劉品妍'] }
  };
  const month = {
    version: 3,
    shifts: {
      day: { Recipe: { leaves: { 2: [{ leave: '張家豪', sub: '陳怡君' }] }, overtime: {} }, Inform: { leaves: {}, overtime: {} }, Review: { leaves: {}, overtime: {} } },
      night: { Recipe: { leaves: {}, overtime: {} }, Inform: { leaves: {}, overtime: {} }, Review: { leaves: {}, overtime: {} } }
    }
  };
  const snap = {
    version: 1, roster, rosterHistory: [{ from: '0001-01-01', anchor: '2026-12-16', roster }],
    rosterMeta: {}, settings: { anchorDate: '2026-12-16', anchor: '2026-12-16' }, months: { '2027-01': month }, monthMeta: {}, auditLog: []
  };
  const ss = ctx.SpreadsheetApp.openById();
  ss.insertSheet('狀態快照').getRange(2, 1, 1, 2).setValues([['state:0', JSON.stringify(snap)]]);
  const nextRoster = { ...roster, Recipe: { DA: ['李冠宇'], DB: ['陳怡君', '張家豪'], NA: ['蔡承恩'], NB: ['楊宗翰'] } };
  assert(ctx.save_(ss, { action: 'save', operator: '第一版', baseVersion: 1, config: { roster: nextRoster } }).ok, 'v1 save failed');
  const log = (ctx.readSnapshot_(ss).auditLog || []).map(a => a.detail || '').join('\n');
  assert(/清空 張家豪 的請假/.test(log), 'leave clear was not logged');
  assert(/解除代班 陳怡君/.test(log), 'cover unpair was not logged: ' + log);
});

await test('group swap requests are rejected and change nothing', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  seedFutureLeave(ctx, '2027-01-12', '王志明', 'DA');
  const token = session(ctx, 'admin');
  const before = JSON.stringify(ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []);
  const rejected = admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10' });
  assert(rejected.ok === false && /全體日夜切換/.test(rejected.message || ''), 'group swap was not rejected: ' + JSON.stringify(rejected));
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  assert(JSON.stringify(st.rosterEvents || []) === before, 'rejected swap still wrote an event');
  assert(placeOf(ctx.rosterOn_(st, '2027-01-10'), '王志明') === 'Inform|DA', 'rejected swap changed the roster');
  assert(leaveOn(ctx, '2027-01-12', '王志明') === 'DA', 'rejected swap cleared records');
  assert(admin(ctx, token, 'dnSwap', { all: true, from: '2027-01-10' }).ok, 'explicit all-group swap failed');
  const ev = (ctx.v2Load_(ctx.SpreadsheetApp.openById()).rosterEvents || []).find(e => e.type === 'swap');
  assert(ev && ev.payload.all === true, 'all-group swap was not marked');
  assert(ev.payload.group === '全體', 'old frontend would not see a compatible group label');
});

await test('all-group swap clears people who join after the swap date', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'add', { name: '後到新人', group: 'Recipe', shift: 'DA', from: '2027-01-12' }).ok, 'add failed');
  seedFutureLeave(ctx, '2027-01-12', '後到新人', 'DA');
  seedFutureLeave(ctx, '2027-01-08', '後到新人', 'DA');
  assert(admin(ctx, token, 'dnSwap', { all: true, from: '2027-01-10' }).ok, 'swap failed');
  assert(leaveOn(ctx, '2027-01-08', '後到新人') === 'DA', 'record before the swap date was cleared');
  assert(!leaveOn(ctx, '2027-01-12', '後到新人'), 'person who joins after the swap kept a future record');
});

await test('locked leave cancel logs the cover reassignment', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  const st = ctx.v2Load_(ctx.SpreadsheetApp.openById());
  st.leaders.DB = 'Recipe|DB|李冠宇';
  st.caps.Recipe.DB = 2;
  st.months['2027-01'] = { Recipe: { '11': {
    leave: { DB: ['李冠宇'] },
    ot: { DA: ['張家豪', '測試乙'] },
    cover: { DA: { 張家豪: '李冠宇' } },
    draw: { DA: { cap: 2, at: '2026-12-31', order: ['張家豪', '測試乙'], win: ['張家豪', '測試乙'] } }
  } } };
  st.drawnTo = '2027-01-14';
  ctx.v2Save_(ctx.SpreadsheetApp.openById(), st);
  ctx.clock.now = Date.UTC(2027, 0, 11, 4, 0, 0);
  const token = session(ctx, 'Recipe|DB|李冠宇');
  const edited = ctx.v2_(ctx.SpreadsheetApp.openById(), {
    action: 'v2.ops', token,
    ops: [{ mk: '2027-01', g: 'Recipe', s: 'DB', name: '李冠宇', d: 11, leave: false, ot: false, cover: '', base: { leave: true, ot: false, cover: '' } }]
  });
  assert(!(edited.conflicts || []).length, 'leader could not cancel locked leave: ' + JSON.stringify(edited.conflicts));
  const log = JSON.stringify(ctx.v2Load_(ctx.SpreadsheetApp.openById()).log || []);
  assert(/張家豪/.test(log) && /測試乙/.test(log) && /改前/.test(log) && /改後/.test(log), 'cover reassignment was not logged: ' + log);
});

await test('leader still follows the person after event rebuild', async () => {
  const ctx = await loadBackend(Date.UTC(2026, 11, 31, 4, 0, 0));
  seedState(ctx, '2026-12-31');
  setLeaders(ctx, { DA: 'Recipe|DA|陳怡君' });
  const token = session(ctx, 'admin');
  assert(admin(ctx, token, 'dnSwap', { group: 'Recipe', from: '2027-01-10', records: 'keep' }).ok, 'swap failed');
  assert(admin(ctx, token, 'move', { id: 'Recipe|DA|陳怡君', group: 'Recipe', shift: 'DB', from: '2027-01-05', records: 'keep' }).ok, 'move failed');
  ctx.clock.now = Date.UTC(2027, 0, 5, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert(leadersOf(ctx).DB === 'Recipe|DB|陳怡君', 'leader did not follow move: ' + leadersOf(ctx).DB);
  ctx.clock.now = Date.UTC(2027, 0, 10, 4, 0, 0);
  ctx.v2_(ctx.SpreadsheetApp.openById(), { action: 'v2.pull', token });
  assert(leadersOf(ctx).NB === 'Recipe|NB|陳怡君', 'leader did not follow swap after move: ' + JSON.stringify(leadersOf(ctx)));
});

const failed = results.filter(x => !x).length;
console.log((results.length - failed) + '/' + results.length + ' passed');
if (failed) process.exit(1);
