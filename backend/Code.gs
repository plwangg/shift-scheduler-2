/**
 * 技術員四班二輪排班系統 — Google Apps Script 後端（Web App）
 * 綁定試算表：排班不求人（權限分級版資料庫）＝正式試算表的副本
 * Spreadsheet ID: 1-9Y1YT59Fo1DM-JJf1DqUPcwrKvRnnVBZZrABVcYzkQ
 *
 * 部署方式：
 *   1. 開啟試算表 → 擴充功能 → Apps Script → 貼上本檔內容 → 儲存。
 *   2. 執行一次 setup()（授權）→ 建立／確認五個分頁。
 *   3. 部署 → 新增部署作業 → 網頁應用程式：
 *        執行身分：我；誰可以存取：任何人（Anyone）
 *      複製「網頁應用程式網址」（…/exec）交給前端。
 *
 * 分頁：
 *   名單設定  組別 / 班別 / 姓名 / 更新時間 / 更新者
 *   排班異動  月份 / 班別時段 / 組別 / 日期 / 類型 / 姓名 / 配對人員 / 記錄時間 / 操作者 / 紀錄ID
 *   異動紀錄  改動時間 / 操作者 / 動作類型 / 月份 / 班別時段 / 組別 / 日期 / 詳細內容 / 紀錄ID
 *   系統設定  設定項目 / 設定值 / 說明 / 更新時間 / 更新者
 *   狀態快照  Key / JSON資料 / 版本號 / 更新時間 / 更新者   （隱藏，程式用的原子 JSON 儲存）
 *
 * API（所有回應皆為 JSON）：
 *   GET  ?action=ping[&passcode=xxx]
 *        → { ok, requiresPasscode, authorized, version, serverTime }
 *   GET  ?action=load[&month=YYYY-MM][&sinceVersion=N][&passcode=xxx]
 *        → { ok, version, unchanged, data: { roster, settings, months, auditLog },
 *             rosterMeta, monthMeta, config, serverTime }
 *        month 有給時只回傳該月與其前後一個月（跨月連續出勤／30 天檢核需要）。
 *   POST （Content-Type: text/plain;charset=utf-8，內容為 JSON 字串，避免 CORS preflight）
 *        { action: "save", passcode?, operator, baseVersion,
 *          config?: { roster, otCap, personMonthCap, anchor, dnSwap },
 *          baseConfig?: 同上（讀取時的設定，用於三方合併）,
 *          months?: { "YYYY-MM": monthData },
 *          baseMonths?: { "YYYY-MM": monthData }（讀取時的月份資料，用於三方合併）,
 *          auditAppend?: [auditEntry],
 *          includeMonths?: ["YYYY-MM"]（回應要帶回哪些月份） }
 *        → 成功 { ok, version, merged, conflicts, data, config }
 *        → 衝突 { ok:false, error:"VERSION_CONFLICT", serverVersion, conflicts, version, data, config }
 *        { action: "ping" } / { action: "load", month? } 也可用 POST。
 *
 * 抽籤／鎖定／出勤標註（v2）：
 *   - 部署後在編輯器執行一次 installTrigger()：每日 00 時自動開獎（dailyDraw）。
 *     觸發器漏跑時，任何一個請求也會先補開獎，結果以第一次寫入為準。
 *
 * 並行安全：
 *   - 每次寫入都先取得 LockService.getScriptLock().waitLock(15000)。
 *   - 樂觀鎖：baseVersion 等於伺服器版本 → 直接寫入。
 *   - baseVersion 較舊時做三方合併（以 base* 為共同祖先）：
 *       * 名單／設定：以「組別+班別」清單或單一設定欄位為單位；雙方都改且不同 → 衝突。
 *       * 月份：以「日/夜班 + 組別 + 日期 + 請假/加班」格子為單位；雙方都改且不同 → 衝突。
 *       * 異動紀錄：以紀錄ID 聯集，永不覆蓋。
 *     只要有任何衝突就整筆不寫入，回傳 VERSION_CONFLICT 與伺服器最新資料，前端重新載入。
 *   - 沒有 base* 時無法判斷，採保守策略：內容相同視為無衝突，否則回傳衝突。
 *
 * 資料保護：
 *   - 未帶 config 的存檔不會清空名單；某月份若原本有資料而送來的是空資料，預設拒絕
 *     （需明確帶 allowClearMonth: true 才允許清空）。
 *   - 系統設定分頁的「設定值」可由 PL Wang 直接在試算表手動修改（例如通行碼），
 *     讀取時以 系統設定 分頁為準。
 */

var SPREADSHEET_ID = '1-9Y1YT59Fo1DM-JJf1DqUPcwrKvRnnVBZZrABVcYzkQ';
var TZ = 'Asia/Taipei';
var LOCK_WAIT_MS = 15000;

var SHEET_ROSTER = '名單設定';
var SHEET_SCHEDULE = '排班異動';
var SHEET_AUDIT = '異動紀錄';
var SHEET_SETTINGS = '系統設定';
var SHEET_SNAPSHOT = '狀態快照';

var HEADERS = {};
HEADERS[SHEET_ROSTER] = ['組別', '班別', '姓名', '更新時間', '更新者'];
HEADERS[SHEET_SCHEDULE] = ['月份', '班別時段', '組別', '日期', '類型', '姓名', '配對人員', '記錄時間', '操作者', '紀錄ID'];
HEADERS[SHEET_AUDIT] = ['改動時間', '操作者', '動作類型', '月份', '班別時段', '組別', '日期', '詳細內容', '紀錄ID'];
HEADERS[SHEET_SETTINGS] = ['設定項目', '設定值', '說明', '更新時間', '更新者'];
HEADERS[SHEET_SNAPSHOT] = ['Key', 'JSON資料', '版本號', '更新時間', '更新者'];

var GROUPS = ['Recipe', 'Inform', 'Review'];
var SHIFTS = ['DA', 'DB', 'NA', 'NB'];
var DNS = ['day', 'night'];
var DN_LABEL = { day: '日班', night: '夜班' };

var CHUNK_SIZE = 40000;      // 單一儲存格上限 50,000 字元，留安全餘裕
var AUDIT_KEEP = 20000;      // 伺服器保留的異動紀錄上限
var AUDIT_RETURN = 5000;     // 回傳給前端的異動紀錄筆數（與前端 AUDIT_MAX 相同）
var MIRROR_MAX_MONTHS = 6;   // 排班異動分頁僅鏡像最近 6 個月，避免 200–300+ 人累積過多列數拖慢存檔
var SNAPSHOT_SCHEMA = 1;

var SETTING_DEFAULTS = [
  ['passcode', '', '群組通行碼（留空代表免密碼；設定後前端需輸入此碼才可讀取與修改）'],
  ['anchorDate', '2026-12-16', '四班二輪 A班基準日'],
  ['cap_Recipe', 2, 'Recipe 組每日加班人數上限'],
  ['cap_Inform', 4, 'Inform 組每日加班人數上限'],
  ['cap_Review', 8, 'Review 組每日加班人數上限'],
  ['monthlyOtCap', 7, '每人每月加班天數上限'],
  ['dnSwap', 'FALSE', '日夜班是否已輪替（TRUE／FALSE）'],
  ['schemaVersion', 1, '資料版本號（樂觀鎖防覆蓋用）']
];

/* ===================== 進入點 ===================== */

function doGet(e) {
  var p = (e && e.parameter) || {};
  return handle_(String(p.action || 'ping'), p, false);
}

function doPost(e) {
  var body = {};
  var p = (e && e.parameter) || {};
  try {
    var raw = e && e.postData && e.postData.contents;
    if (raw) body = JSON.parse(raw);
    if (!body || typeof body !== 'object' || Array.isArray(body)) return json_({ ok: false, error: 'BAD_REQUEST', message: 'POST 內容必須是 JSON 物件' });
  } catch (err) {
    return json_({ ok: false, error: 'BAD_JSON', message: '無法解析 JSON：' + err });
  }
  // URL 參數可作為補充（body 優先）
  for (var k in p) if (!(k in body)) body[k] = p[k];
  return handle_(String(body.action || 'save'), body, true);
}

function handle_(action, req, isPost) {
  try {
    var ss = getSpreadsheet_();
    if (action === 'ping') return json_(ping_(ss, req));
    if (action.indexOf('v2.') === 0) return json_(isPost ? v2_(ss, req) : fail_('USE_POST', '請使用 POST'));
    if (action !== 'ping' && PropertiesService.getScriptProperties().getProperty('LEGACY_API') !== 'on') {
      return json_({ ok: false, error: 'LEGACY_DISABLED', message: '舊版介面已停用，請改用新版網頁' });
    }
    if (action === 'load') return json_(load_(ss, req));
    if (action === 'save') {
      if (!isPost) return json_({ ok: false, error: 'USE_POST', message: '存檔請使用 POST' });
      return json_(save_(ss, req));
    }
    return json_({ ok: false, error: 'UNKNOWN_ACTION', message: '不支援的 action：' + action });
  } catch (err) {
    return json_({ ok: false, error: 'SERVER_ERROR', message: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ===================== 初始化（手動執行一次） ===================== */

function setup() {
  var ss = getSpreadsheet_();
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_MS);
  try {
    for (var name in HEADERS) {
      var sh = ss.getSheetByName(name) || ss.insertSheet(name);
      if (String(sh.getRange(1, 1).getValue()) !== HEADERS[name][0]) {
        sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
      }
      sh.setFrozenRows(1);
    }
    var st = ss.getSheetByName(SHEET_SETTINGS);
    var existing = readSettingsRows_(ss);
    var add = [];
    SETTING_DEFAULTS.forEach(function (row) {
      if (!(row[0] in existing.map)) add.push([row[0], row[1], row[2], nowStamp_(), '系統初始化']);
    });
    if (add.length) st.getRange(st.getLastRow() + 1, 1, add.length, 5).setValues(add);
    var snap = ss.getSheetByName(SHEET_SNAPSHOT);
    if (!snap.isSheetHidden()) snap.hideSheet();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return 'setup ok';
}

/* ===================== 動作 ===================== */

function ping_(ss, req) {
  var pass = readPasscode_(ss);
  var authorized = !pass || safeEqual_(String(req.passcode == null ? '' : req.passcode), pass);
  var res = { ok: true, api: 2, requiresPasscode: !!pass, authorized: authorized, serverTime: nowStamp_() };
  return res;
}

function load_(ss, req) {
  var lock = LockService.getScriptLock();
  var got = lock.tryLock(LOCK_WAIT_MS);
  if (!got) return { ok: false, error: 'LOCK_TIMEOUT', message: '伺服器忙碌中，請稍後再試' };
  try {
    var pass = readPasscode_(ss);
    if (pass && !safeEqual_(String(req.passcode == null ? '' : req.passcode), pass)) {
      return { ok: false, error: 'PASSCODE_REQUIRED', requiresPasscode: true };
    }
    var state = readSnapshot_(ss);
    if (state.rosterHistory && state.rosterHistory.length) {
      ensureHistory_(state);
      state.roster = sanitizeRoster_(state.roster);
    }
    var settings = effectiveSettings_(state, readSettingsRows_(ss).map);
    var version = state.version;
    var since = req.sinceVersion != null && req.sinceVersion !== '' ? Number(req.sinceVersion) : null;
    if (since != null && since === version) {
      return { ok: true, version: version, unchanged: true, serverTime: nowStamp_() };
    }
    var months = selectMonths_(state.months, req);
    return {
      ok: true,
      version: version,
      unchanged: false,
      data: {
        roster: state.roster,
        settings: settings,
        months: months,
        auditLog: selectAuditForReturn_(state.auditLog)
      },
      config: toConfig_(state.roster, settings),
      rosterMeta: state.rosterMeta,
      monthMeta: state.monthMeta,
      serverTime: nowStamp_()
    };
  } finally {
    if (got) lock.releaseLock();
  }
}

function save_(ss, req) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_WAIT_MS);
  } catch (err) {
    return { ok: false, error: 'LOCK_TIMEOUT', message: '目前有其他使用者正在存檔，請稍後再試' };
  }
  try {
    var pass = readPasscode_(ss);
    if (pass && !safeEqual_(String(req.passcode == null ? '' : req.passcode), pass)) {
      return { ok: false, error: 'PASSCODE_REQUIRED', requiresPasscode: true };
    }
    var operator = cleanName_(req.operator) || '（未登入）';
    var now = nowStamp_();
    var server = readSnapshot_(ss);
    var settingsRows = readSettingsRows_(ss);
    var serverSettings = effectiveSettings_(server, settingsRows.map);
    var serverVersion = server.version;

    var baseVersion = req.baseVersion;
    if (baseVersion == null || baseVersion === '' || isNaN(Number(baseVersion))) {
      return conflict_(server, serverSettings, req, [{ scope: 'version', detail: '缺少 baseVersion' }]);
    }
    baseVersion = Number(baseVersion);
    if (baseVersion > serverVersion) {
      return conflict_(server, serverSettings, req, [{ scope: 'version', detail: 'baseVersion 大於伺服器版本' }]);
    }
    var stale = baseVersion < serverVersion;

    var conflicts = [];
    var next = clone_(server);
    var nextSettings = clone_(serverSettings);
    var rosterChanged = false, settingsChanged = false;
    var changedMonths = [];

    /* ---- 名單與設定 ---- */
    var inCfg = req.config && typeof req.config === 'object' ? req.config : null;
    if (!inCfg && req.data && typeof req.data === 'object' && (req.data.roster || req.data.settings)) {
      inCfg = {};
      if (req.data.roster) inCfg.roster = req.data.roster;
      var s = req.data.settings || {};
      if (s.otCap) inCfg.otCap = s.otCap;
      if (s.caps) inCfg.otCap = inCfg.otCap || s.caps;
      if (s.personMonthCap != null) inCfg.personMonthCap = s.personMonthCap;
      if (s.monthlyOtCap != null) inCfg.personMonthCap = s.monthlyOtCap;
      if (s.anchor != null) inCfg.anchor = s.anchor;
      if (s.anchorDate != null) inCfg.anchor = s.anchorDate;
      if (s.dnSwap != null) inCfg.dnSwap = s.dnSwap;
    }
    if (inCfg) {
      var baseCfg = req.baseConfig && typeof req.baseConfig === 'object' ? req.baseConfig : null;
      if (inCfg.roster && typeof inCfg.roster === 'object') {
        var cRoster = sanitizeRoster_(inCfg.roster);
        var bRoster = baseCfg && baseCfg.roster ? sanitizeRoster_(baseCfg.roster) : null;
        for (var gi = 0; gi < GROUPS.length; gi++) for (var si = 0; si < SHIFTS.length; si++) {
          var g = GROUPS[gi], sh = SHIFTS[si];
          var cList = cRoster[g][sh], sList = server.roster[g][sh];
          if (sameList_(cList, sList)) continue;
          var apply = true;
          if (stale) {
            if (bRoster) {
              var bList = bRoster[g][sh];
              if (sameList_(cList, bList)) apply = false;           // 用戶端沒改，保留伺服器
              else if (!sameList_(sList, bList)) {                   // 雙方都改且不同
                conflicts.push({ scope: 'roster', group: g, shift: sh, detail: '名單 ' + g + ' ' + sh + ' 同時被其他人修改' });
                apply = false;
              }
            } else {
              conflicts.push({ scope: 'roster', group: g, shift: sh, detail: '名單 ' + g + ' ' + sh + ' 與伺服器不同，且缺少 baseConfig' });
              apply = false;
            }
          }
          if (apply) {
            next.roster[g][sh] = cList;
            next.rosterMeta[g + '|' + sh] = { time: now, by: operator };
            rosterChanged = true;
          }
        }
      }
      var cSet = pickSettings_(inCfg);
      var bSet = baseCfg ? pickSettings_(baseCfg) : null;
      var sSet = settingsFlat_(serverSettings);
      for (var key in cSet) {
        if (sameVal_(cSet[key], sSet[key])) continue;
        var applyS = true;
        if (stale) {
          if (bSet && key in bSet) {
            if (sameVal_(cSet[key], bSet[key])) applyS = false;
            else if (!sameVal_(sSet[key], bSet[key])) {
              conflicts.push({ scope: 'settings', key: key, detail: '設定 ' + key + ' 同時被其他人修改' });
              applyS = false;
            }
          } else {
            conflicts.push({ scope: 'settings', key: key, detail: '設定 ' + key + ' 與伺服器不同，且缺少 baseConfig' });
            applyS = false;
          }
        }
        if (applyS) { applySetting_(nextSettings, key, cSet[key]); settingsChanged = true; }
      }
    }

    /* ---- 月份班表 ---- */
    var inMonths = req.months && typeof req.months === 'object' ? req.months
      : (req.data && req.data.months && typeof req.data.months === 'object' ? req.data.months : null);
    if (inMonths) {
      var baseMonths = req.baseMonths && typeof req.baseMonths === 'object' ? req.baseMonths : null;
      for (var mk in inMonths) {
        if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(mk)) continue;
        var cM = sanitizeMonth_(inMonths[mk], mk);
        var sM = server.months[mk] ? sanitizeMonth_(server.months[mk], mk) : emptyMonth_();
        if (isEmptyMonth_(cM) && !isEmptyMonth_(sM) && req.allowClearMonth !== true) {
          conflicts.push({ scope: 'month', month: mk, detail: mk + ' 送來的是空白班表，為避免誤刪已拒絕（如確定要清空請帶 allowClearMonth）' });
          continue;
        }
        if (sameVal_(cM, sM)) continue;
        var result;
        if (!stale) {
          result = cM;
        } else {
          var bM = baseMonths && baseMonths[mk] ? sanitizeMonth_(baseMonths[mk], mk) : (baseMonths ? emptyMonth_() : null);
          result = mergeMonth_(mk, bM, sM, cM, conflicts);
        }
        if (result && !sameVal_(result, sM)) {
          var lockedMonth = rejectClosedMonth_(mk, sM, result, legacyEditor_(ss, operator));
          if (lockedMonth) { conflicts.push(lockedMonth); continue; }
          if (result) {
            var auditWas = (next.auditLog || []).length;
            auditClosedMonth_(next, mk, sM, result, operator, now);
            next._closedAudit = (next._closedAudit || 0) + ((next.auditLog || []).length - auditWas);
          }
          next.months[mk] = result;
          next.monthMeta[mk] = { time: now, by: operator };
          changedMonths.push(mk);
        }
      }
    }

    /* ---- 異動紀錄（聯集合併） ---- */
    var incoming = Array.isArray(req.auditAppend) ? req.auditAppend
      : (req.data && Array.isArray(req.data.auditLog) ? req.data.auditLog : []);
    var ids = {};
    next.auditLog.forEach(function (a) { ids[a.id] = true; });
    var auditAdded = next._closedAudit || 0;
    delete next._closedAudit;
    incoming.forEach(function (x) {
      var a = sanitizeAudit_(x);
      if (!a || ids[a.id]) return;
      ids[a.id] = true;
      next.auditLog.push(a);
      auditAdded++;
    });
    if (next.auditLog.length > AUDIT_KEEP) next.auditLog = next.auditLog.slice(-AUDIT_KEEP);

    if (rosterChanged || (settingsChanged && nextSettings.anchorDate !== serverSettings.anchorDate)) {
      var auditBefore = (next.auditLog || []).length;
      scheduleLegacyRoster_(next, server, nextSettings);
      if ((next.auditLog || []).length > auditBefore) auditAdded += next.auditLog.length - auditBefore;
      nextSettings.anchorDate = next.anchor || nextSettings.anchorDate;
      nextSettings.anchor = nextSettings.anchorDate;
    }

    if (conflicts.length) return conflict_(server, serverSettings, req, conflicts);

    var anyChange = rosterChanged || settingsChanged || changedMonths.length > 0 || auditAdded > 0;
    if (!anyChange) {
      return buildSaveResponse_(server, serverSettings, req, { merged: stale, noop: true });
    }

    next.settings = nextSettings;
    next.version = serverVersion + 1;
    next.updatedAt = now;
    next.updatedBy = operator;

    // 1) 先寫原子快照（主要資料來源）
    writeSnapshot_(ss, next);
    // 2) 同步人類可讀分頁
    if (rosterChanged || !server.initialized) mirrorRoster_(ss, next);
    if (settingsChanged || !server.initialized) mirrorSettings_(ss, nextSettings, settingsRows, now, operator, next.version);
    else updateSchemaVersionCell_(ss, settingsRows, next.version);
    if (changedMonths.length || rosterChanged || settingsChanged) { next.settings = nextSettings; mirrorSchedule_(ss, next); }
    if (auditAdded) mirrorAudit_(ss, next.auditLog, auditAdded, ids, server.auditLog);
    SpreadsheetApp.flush();

    return buildSaveResponse_(next, nextSettings, req, { merged: stale });
  } finally {
    lock.releaseLock();
  }
}

function buildSaveResponse_(state, settings, req, extra) {
  var isAll = req.returnAllMonths === true || (!req.includeMonths && !(req.month && /^\d{4}-\d{2}$/.test(String(req.month))));
  var res = {
    ok: true,
    version: state.version,
    allMonths: isAll,
    merged: !!(extra && extra.merged),
    noop: !!(extra && extra.noop),
    conflicts: [],
    data: {
      roster: state.roster,
      settings: settings,
      months: selectMonths_(state.months, { months: req.includeMonths, month: req.month, all: isAll }),
      auditLog: selectAuditForReturn_(state.auditLog)
    },
    config: toConfig_(state.roster, settings),
    rosterMeta: state.rosterMeta,
    monthMeta: state.monthMeta,
    serverTime: nowStamp_()
  };
  return res;
}

function conflict_(server, settings, req, conflicts) {
  var r = buildSaveResponse_(server, settings, { includeMonths: req.includeMonths, month: req.month, returnAllMonths: req.returnAllMonths !== false }, {});
  r.ok = false;
  r.error = 'VERSION_CONFLICT';
  r.serverVersion = server.version;
  r.conflicts = conflicts;
  r.message = '資料已被其他使用者更新，請重新載入後再修改：' + conflicts.map(function (c) { return c.detail; }).join('；');
  return r;
}

/* ===================== 合併 ===================== */

function mergeMonth_(mk, base, server, client, conflicts) {
  var out = emptyMonth_();
  var n = daysInMonth_(mk);
  for (var di = 0; di < DNS.length; di++) for (var gi = 0; gi < GROUPS.length; gi++) {
    var dn = DNS[di], g = GROUPS[gi];
    ['leaves', 'overtime'].forEach(function (kind) {
      for (var d = 1; d <= n; d++) {
        var cV = client.shifts[dn][g][kind][d] || [];
        var sV = server.shifts[dn][g][kind][d] || [];
        var pick = cV;
        if (!sameVal_(cV, sV) && base !== null) {
          var bV = base.shifts[dn][g][kind][d] || [];
          if (sameVal_(cV, bV)) pick = sV;                 // 用戶端沒改這格
          else if (!sameVal_(sV, bV)) {                    // 雙方都改且不同
            conflicts.push({ scope: 'cell', month: mk, shift: DN_LABEL[dn], group: g, date: d, kind: kind === 'leaves' ? '請假' : '加班',
              detail: mk + '-' + pad2_(d) + ' ' + DN_LABEL[dn] + ' ' + g + ' ' + (kind === 'leaves' ? '請假' : '加班') + ' 同時被其他人修改' });
            pick = sV;
          }
        } else if (!sameVal_(cV, sV) && base === null) {
          conflicts.push({ scope: 'cell', month: mk, shift: DN_LABEL[dn], group: g, date: d, kind: kind === 'leaves' ? '請假' : '加班',
            detail: mk + '-' + pad2_(d) + ' ' + DN_LABEL[dn] + ' ' + g + ' 與伺服器不同，且缺少 baseMonths' });
          pick = sV;
        }
        if (pick.length) out.shifts[dn][g][kind][d] = clone_(pick);
      }
    });
  }
  return out;
}

/* ===================== 快照讀寫 ===================== */

function emptyState_() {
  var st = {
    schema: SNAPSHOT_SCHEMA, version: 1, initialized: false,
    roster: {}, rosterMeta: {}, settings: {}, months: {}, monthMeta: {}, auditLog: [],
    updatedAt: '', updatedBy: ''
  };
  for (var gi = 0; gi < GROUPS.length; gi++) { st.roster[GROUPS[gi]] = {}; for (var si = 0; si < SHIFTS.length; si++) st.roster[GROUPS[gi]][SHIFTS[si]] = []; }
  return st;
}

function readSnapshot_(ss) {
  var sh = ss.getSheetByName(SHEET_SNAPSHOT);
  var st = emptyState_();
  if (!sh || sh.getLastRow() < 2) return st;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  var chunks = [];
  rows.forEach(function (r) {
    var m = /^state:(\d+)$/.exec(String(r[0]));
    if (m) chunks.push({ i: Number(m[1]), s: String(r[1]) });
  });
  if (!chunks.length) return st;
  chunks.sort(function (a, b) { return a.i - b.i; });
  var text = chunks.map(function (c) { return c.s; }).join('');
  var obj;
  try { obj = JSON.parse(text); } catch (e) { throw new Error('狀態快照 JSON 損毀：' + e); }
  st.initialized = true;
  st.version = Number(obj.version) || 0;
  st.roster = sanitizeRoster_(obj.roster);
  st.rosterHistory = Array.isArray(obj.rosterHistory) ? obj.rosterHistory : [];
  st.rosterEvents = Array.isArray(obj.rosterEvents) ? obj.rosterEvents : undefined;
  st.rosterMeta = obj.rosterMeta && typeof obj.rosterMeta === 'object' ? obj.rosterMeta : {};
  st.settings = obj.settings && typeof obj.settings === 'object' ? obj.settings : {};
  st.months = {};
  if (obj.months && typeof obj.months === 'object') for (var mk in obj.months) if (/^\d{4}-\d{2}$/.test(mk)) st.months[mk] = sanitizeMonth_(obj.months[mk], mk);
  st.monthMeta = obj.monthMeta && typeof obj.monthMeta === 'object' ? obj.monthMeta : {};
  st.auditLog = Array.isArray(obj.auditLog) ? obj.auditLog.map(sanitizeAudit_).filter(Boolean) : [];
  st.updatedAt = obj.updatedAt || '';
  st.updatedBy = obj.updatedBy || '';
  return st;
}

function writeSnapshot_(ss, state) {
  var sh = ss.getSheetByName(SHEET_SNAPSHOT) || ss.insertSheet(SHEET_SNAPSHOT);
  var payload = {
    schema: SNAPSHOT_SCHEMA, version: state.version,
    roster: state.roster, rosterHistory: state.rosterHistory || [], rosterEvents: state.rosterEvents || [], rosterMeta: state.rosterMeta, settings: state.settings,
    months: state.months, monthMeta: state.monthMeta, auditLog: state.auditLog,
    updatedAt: state.updatedAt, updatedBy: state.updatedBy
  };
  var text = JSON.stringify(payload);
  var rows = [];
  var parts = splitChunks_(text, CHUNK_SIZE);
  for (var i = 0; i < parts.length; i++) rows.push(['state:' + i, parts[i], state.version, state.updatedAt, state.updatedBy]);
  // 先寫新資料再清掉多餘舊列，避免中途失敗造成空白
  ensureSize_(sh, rows.length + 1, 5);
  sh.getRange(2, 1, rows.length, 5).setNumberFormat('@');
  sh.getRange(2, 1, rows.length, 5).setValues(rows);
  var last = sh.getLastRow();
  if (last > rows.length + 1) sh.getRange(rows.length + 2, 1, last - rows.length - 1, 5).clearContent();
  if (String(sh.getRange(1, 1).getValue()) !== 'Key') sh.getRange(1, 1, 1, 5).setValues([HEADERS[SHEET_SNAPSHOT]]);
}

// 以 UTF-16 長度切割，並避免把代理對（emoji 等）切成兩半
function splitChunks_(text, size) {
  var out = [];
  var i = 0;
  while (i < text.length) {
    var end = Math.min(text.length, i + size);
    if (end < text.length) {
      var c = text.charCodeAt(end - 1);
      if (c >= 0xD800 && c <= 0xDBFF) end--;
    }
    out.push(text.slice(i, end));
    i = end;
  }
  if (!out.length) out.push('');
  return out;
}

/* ===================== 人類可讀分頁同步 ===================== */

function mirrorRoster_(ss, state) {
  var sh = ss.getSheetByName(SHEET_ROSTER) || ss.insertSheet(SHEET_ROSTER);
  var rows = [];
  for (var gi = 0; gi < GROUPS.length; gi++) for (var si = 0; si < SHIFTS.length; si++) {
    var g = GROUPS[gi], s = SHIFTS[si];
    var meta = state.rosterMeta[g + '|' + s] || { time: state.updatedAt, by: state.updatedBy };
    state.roster[g][s].forEach(function (nm) { rows.push([g, s, nm, meta.time || '', meta.by || '']); });
  }
  replaceBody_(sh, HEADERS[SHEET_ROSTER], rows);
}

function selectAuditForReturn_(auditLog) {
  if (!auditLog || auditLog.length <= AUDIT_RETURN) return auditLog || [];
  var tail = auditLog.slice(-AUDIT_RETURN);
  var head = auditLog.slice(0, auditLog.length - AUDIT_RETURN);
  var tags = ['[P2_CAPS:', '[P2_FL:', '[P2_MGR:'];
  var pinned = [];
  for (var ti = 0; ti < tags.length; ti++) {
    var tag = tags[ti], inTail = false;
    for (var j = tail.length - 1; j >= 0; j--) {
      if (tail[j] && tail[j].detail && String(tail[j].detail).indexOf(tag) >= 0) { inTail = true; break; }
    }
    if (inTail) continue;
    for (var i = head.length - 1; i >= 0; i--) {
      if (head[i] && head[i].detail && String(head[i].detail).indexOf(tag) >= 0) { pinned.push(head[i]); break; }
    }
  }
  return pinned.length ? pinned.concat(tail) : tail;
}

function mirrorSchedule_(ss, state) {
  var sh = ss.getSheetByName(SHEET_SCHEDULE) || ss.insertSheet(SHEET_SCHEDULE);
  var allMonths = Object.keys(state.months).sort();
  var months = allMonths.length > MIRROR_MAX_MONTHS ? allMonths.slice(-MIRROR_MAX_MONTHS) : allMonths;
  var mirrorHash = '', mirrorProps = null;
  try {
    var sliceObj = { r: state.roster, s: state.settings, m: {} };
    months.forEach(function (mk) { sliceObj.m[mk] = state.months[mk]; });
    var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(sliceObj));
    mirrorHash = digest.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
    mirrorProps = PropertiesService.getScriptProperties();
    if (mirrorProps.getProperty('MIRROR_HASH') === mirrorHash && sh.getLastRow() > 1) return;
  } catch (e) {}
  var rows = [];
  months.forEach(function (mk) {
    var m = state.months[mk];
    var meta = state.monthMeta[mk] || { time: '', by: '' };
    var n = daysInMonth_(mk);
    for (var d = 1; d <= n; d++) for (var di = 0; di < DNS.length; di++) for (var gi = 0; gi < GROUPS.length; gi++) {
      var dn = DNS[di], g = GROUPS[gi];
      var date = mk + '-' + pad2_(d);
      var leaves = m.shifts[dn][g].leaves[d] || [];
      var leaveSet = {}, subSet = {};
      leaves.forEach(function (p) { leaveSet[norm_(p.leave)] = true; subSet[norm_(p.sub)] = true; });
      state.roster[g][dutyCodeFor_(dn, mk, d, state.settings)].forEach(function (nm) {
        if (leaveSet[norm_(nm)]) return;
        rows.push([mk, DN_LABEL[dn], g, date, '當班應出席', nm, '', '', '', mk + '|' + dn + '|' + g + '|' + d + '|duty|' + nm]);
      });
      leaves.forEach(function (p) {
        rows.push([mk, DN_LABEL[dn], g, date, '請假人員', p.leave, p.sub, meta.time, meta.by, mk + '|' + dn + '|' + g + '|' + d + '|leave|' + p.leave]);
        rows.push([mk, DN_LABEL[dn], g, date, '代班人員', p.sub, p.leave, meta.time, meta.by, mk + '|' + dn + '|' + g + '|' + d + '|cover|' + p.sub]);
      });
      (m.shifts[dn][g].overtime[d] || []).forEach(function (nm) {
        rows.push([mk, DN_LABEL[dn], g, date, '加班人員', nm, '', meta.time, meta.by, mk + '|' + dn + '|' + g + '|' + d + '|ot|' + nm]);
      });
    }
  });
  replaceBody_(sh, HEADERS[SHEET_SCHEDULE], rows);
  if (mirrorProps && mirrorHash) { try { mirrorProps.setProperty('MIRROR_HASH', mirrorHash); } catch (e) {} }
}

// 與前端相同：以 anchorDate 為 A 班第 1 天，4 天一循環 A/A/B/B；dnSwap 時日夜互換
function dutyCodeFor_(dn, monthKey, d, settings) {
  var isDay = dn === 'day';
  if (settings && settings.dnSwap === true) isDay = !isDay;
  var anchor = String((settings && (settings.anchorDate || settings.anchor)) || '2026-12-16');
  var a = parseDate_(anchor);
  if (a == null) a = Date.UTC(2026, 11, 16);
  var t = parseDate_(monthKey + '-' + pad2_(d));
  var diff = Math.round((t - a) / 86400000);
  var idx = ((diff % 4) + 4) % 4;
  return (isDay ? 'D' : 'N') + (idx < 2 ? 'A' : 'B');
}

function mirrorAudit_(ss, auditLog, added, ids, oldLog) {
  var sh = ss.getSheetByName(SHEET_AUDIT) || ss.insertSheet(SHEET_AUDIT);
  // 若分頁內容筆數與舊紀錄一致，直接附加；否則整頁重建
  var bodyRows = Math.max(0, sh.getLastRow() - 1);
  var toRow = function (a) { return [a.timestamp, a.operator, a.action, a.month, a.shift, a.group, a.date, a.detail, a.id]; };
  if (bodyRows === oldLog.length) {
    var newOnes = auditLog.slice(auditLog.length - added).map(toRow);
    // 僅附加「原本不在舊紀錄」的項目，順序維持時間序
    var oldIds = {};
    oldLog.forEach(function (a) { oldIds[a.id] = true; });
    newOnes = auditLog.filter(function (a) { return !oldIds[a.id]; }).map(toRow);
    if (newOnes.length) {
      ensureSize_(sh, sh.getLastRow() + newOnes.length, 9);
      sh.getRange(sh.getLastRow() + 1, 1, newOnes.length, 9).setNumberFormat('@');
      sh.getRange(sh.getLastRow() + 1, 1, newOnes.length, 9).setValues(newOnes);
    }
    if (auditLog.length < oldLog.length + newOnes.length) replaceBody_(sh, HEADERS[SHEET_AUDIT], auditLog.map(toRow));
  } else {
    replaceBody_(sh, HEADERS[SHEET_AUDIT], auditLog.map(toRow));
  }
}

function mirrorSettings_(ss, settings, settingsRows, now, operator, version) {
  var sh = ss.getSheetByName(SHEET_SETTINGS) || ss.insertSheet(SHEET_SETTINGS);
  var values = {
    anchorDate: settings.anchorDate,
    cap_Recipe: settings.otCap.Recipe,
    cap_Inform: settings.otCap.Inform,
    cap_Review: settings.otCap.Review,
    monthlyOtCap: settings.monthlyOtCap,
    dnSwap: settings.dnSwap ? 'TRUE' : 'FALSE',
    schemaVersion: version
  };
  for (var key in values) {
    var rowIdx = settingsRows.rowOf[key];
    if (rowIdx) {
      var cur = sh.getRange(rowIdx, 2).getValue();
      if (String(cur) !== String(values[key])) {
        sh.getRange(rowIdx, 2).setValue(values[key]);
        sh.getRange(rowIdx, 4, 1, 2).setValues([[now, operator]]);
      }
    } else {
      var desc = '';
      SETTING_DEFAULTS.forEach(function (r) { if (r[0] === key) desc = r[2]; });
      sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([[key, values[key], desc, now, operator]]);
      settingsRows.rowOf[key] = sh.getLastRow();
    }
  }
}

function updateSchemaVersionCell_(ss, settingsRows, version) {
  var sh = ss.getSheetByName(SHEET_SETTINGS);
  var rowIdx = settingsRows.rowOf['schemaVersion'];
  if (sh && rowIdx) sh.getRange(rowIdx, 2).setValue(version);
}

function replaceBody_(sh, headers, rows) {
  if (String(sh.getRange(1, 1).getValue()) !== headers[0]) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  var width = headers.length;
  var oldLast = sh.getLastRow();
  if (rows.length) {
    ensureSize_(sh, rows.length + 1, width);
    var safe = rows;
    sh.getRange(2, 1, rows.length, width).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, width).setValues(safe);
  }
  if (oldLast > rows.length + 1) sh.getRange(rows.length + 2, 1, oldLast - rows.length - 1, width).clearContent();
}

// 防止姓名以 = + - @ 開頭被當成公式
function safeCell_(v) {
  return v;
}

function ensureSize_(sh, rows, cols) {
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
}

/* ===================== 系統設定 ===================== */

function readSettingsRows_(ss) {
  var sh = ss.getSheetByName(SHEET_SETTINGS);
  var map = {}, rowOf = {};
  if (!sh || sh.getLastRow() < 2) return { map: map, rowOf: rowOf };
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  rows.forEach(function (r, i) {
    var k = String(r[0]).trim();
    if (!k) return;
    var v = r[1];
    if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
    map[k] = v;
    rowOf[k] = i + 2;
  });
  return { map: map, rowOf: rowOf };
}

function readPasscode_(ss) {
  var v = readSettingsRows_(ss).map['passcode'];
  return v == null ? '' : String(v).trim();
}

function effectiveSettings_(state, map) {
  var s = state.settings || {};
  var num = function (v, dflt) { var n = Number(v); return v !== '' && v != null && isFinite(n) && n >= 0 ? n : dflt; };
  var ot = s.otCap || {};
  var anchor = map.anchorDate != null && String(map.anchorDate).trim() !== '' ? String(map.anchorDate).trim() : (s.anchorDate || '2026-12-16');
  var dnSwap;
  if (map.dnSwap != null && String(map.dnSwap).trim() !== '') dnSwap = /^(true|1|yes|是)$/i.test(String(map.dnSwap).trim());
  else dnSwap = s.dnSwap === true;
  return {
    anchorDate: anchor,
    anchor: anchor,
    otCap: {
      Recipe: num(map.cap_Recipe, num(ot.Recipe, 2)),
      Inform: num(map.cap_Inform, num(ot.Inform, 4)),
      Review: num(map.cap_Review, num(ot.Review, 8))
    },
    monthlyOtCap: num(map.monthlyOtCap, num(s.monthlyOtCap, 7)),
    personMonthCap: num(map.monthlyOtCap, num(s.monthlyOtCap, 7)),
    dnSwap: dnSwap
  };
}

function pickSettings_(cfg) {
  var out = {};
  var num = function (v) { var n = Number(v); return isFinite(n) && n >= 0 ? n : null; };
  var caps = cfg.otCap || cfg.caps;
  if (caps && typeof caps === 'object') GROUPS.forEach(function (g) {
    var n = num(caps[g]); if (n != null) { out['cap_' + g] = n; }
  });
  var pm = cfg.personMonthCap != null ? cfg.personMonthCap : cfg.monthlyOtCap;
  if (pm != null && num(pm) != null) out.monthlyOtCap = num(pm);
  var an = cfg.anchor != null ? cfg.anchor : cfg.anchorDate;
  if (an != null && /^\d{4}-\d{2}-\d{2}$/.test(String(an))) out.anchorDate = String(an);
  if (typeof cfg.dnSwap === 'boolean') out.dnSwap = cfg.dnSwap;
  // 轉成與 settings 相同的鍵值比對格式
  var flat = {};
  if ('cap_Recipe' in out || 'cap_Inform' in out || 'cap_Review' in out) {
    flat.otCap = {};
    GROUPS.forEach(function (g) { if ('cap_' + g in out) flat.otCap[g] = out['cap_' + g]; });
  }
  if ('monthlyOtCap' in out) flat.monthlyOtCap = out.monthlyOtCap;
  if ('anchorDate' in out) flat.anchorDate = out.anchorDate;
  if ('dnSwap' in out) flat.dnSwap = out.dnSwap;
  return flattenSettings_(flat);
}

function flattenSettings_(f) {
  var o = {};
  if (f.otCap) GROUPS.forEach(function (g) { if (f.otCap[g] != null) o['cap_' + g] = f.otCap[g]; });
  if (f.monthlyOtCap != null) o.monthlyOtCap = f.monthlyOtCap;
  if (f.anchorDate != null) o.anchorDate = f.anchorDate;
  if (f.dnSwap != null) o.dnSwap = f.dnSwap;
  return o;
}

function applySetting_(settings, key, v) {
  if (key.indexOf('cap_') === 0) { settings.otCap[key.slice(4)] = v; return; }
  if (key === 'monthlyOtCap') { settings.monthlyOtCap = v; settings.personMonthCap = v; return; }
  if (key === 'anchorDate') { settings.anchorDate = v; settings.anchor = v; return; }
  if (key === 'dnSwap') { settings.dnSwap = v === true; }
}

function settingsFlat_(settings) {
  return flattenSettings_(settings);
}

// 設定比較時以扁平鍵進行；將 nextSettings 的巢狀結構轉為扁平
function toConfig_(roster, settings) {
  return {
    version: 3,
    roster: roster,
    otCap: { Recipe: settings.otCap.Recipe, Inform: settings.otCap.Inform, Review: settings.otCap.Review },
    personMonthCap: settings.monthlyOtCap,
    anchor: settings.anchorDate,
    dnSwap: settings.dnSwap === true
  };
}

/* ===================== 清理與工具 ===================== */

function sanitizeRoster_(raw) {
  var r = {};
  for (var gi = 0; gi < GROUPS.length; gi++) {
    var g = GROUPS[gi]; r[g] = {};
    for (var si = 0; si < SHIFTS.length; si++) {
      var s = SHIFTS[si]; r[g][s] = [];
      var arr = raw && raw[g] && Array.isArray(raw[g][s]) ? raw[g][s] : [];
      arr.forEach(function (x) {
        var nm = cleanName_(x);
        if (nm && !r[g][s].some(function (y) { return norm_(y) === norm_(nm); })) r[g][s].push(nm);
      });
    }
  }
  return r;
}

function emptyMonth_() {
  var m = { version: 3, shifts: {} };
  DNS.forEach(function (dn) { m.shifts[dn] = {}; GROUPS.forEach(function (g) { m.shifts[dn][g] = { leaves: {}, overtime: {} }; }); });
  return m;
}

function daysInMonth_(mk) {
  var y = Number(mk.slice(0, 4)), m = Number(mk.slice(5, 7));
  return new Date(Date.UTC(y, m, 0)).getUTCDate();
}

function sanitizeMonth_(raw, mk) {
  var m = emptyMonth_();
  if (!raw || typeof raw !== 'object' || !raw.shifts || typeof raw.shifts !== 'object') return m;
  var n = daysInMonth_(mk);
  DNS.forEach(function (dn) { GROUPS.forEach(function (g) {
    var src = raw.shifts[dn] && raw.shifts[dn][g];
    if (!src || typeof src !== 'object') return;
    if (src.leaves && typeof src.leaves === 'object') for (var dStr in src.leaves) {
      var d = Number(dStr);
      if (!Number.isInteger(d) || d < 1 || d > n || !Array.isArray(src.leaves[dStr])) continue;
      var arr = [];
      src.leaves[dStr].forEach(function (p) {
        if (!p || typeof p !== 'object') return;
        var lv = cleanName_(p.leave), sub = cleanName_(p.sub);
        if (!lv || (sub && norm_(lv) === norm_(sub))) return;
        if (arr.some(function (x) { return norm_(x.leave) === norm_(lv); })) return;
        arr.push({ leave: lv, sub: sub || '' });
      });
      if (arr.length) m.shifts[dn][g].leaves[d] = arr;
    }
    if (src.overtime && typeof src.overtime === 'object') for (var dStr2 in src.overtime) {
      var d2 = Number(dStr2);
      if (!Number.isInteger(d2) || d2 < 1 || d2 > n || !Array.isArray(src.overtime[dStr2])) continue;
      var arr2 = [];
      src.overtime[dStr2].forEach(function (x) {
        var nm = cleanName_(x);
        if (nm && !arr2.some(function (y) { return norm_(y) === norm_(nm); })) arr2.push(nm);
      });
      if (arr2.length) m.shifts[dn][g].overtime[d2] = arr2;
    }
  }); });
  return m;
}

function isEmptyMonth_(m) {
  for (var di = 0; di < DNS.length; di++) for (var gi = 0; gi < GROUPS.length; gi++) {
    var c = m.shifts[DNS[di]][GROUPS[gi]];
    if (Object.keys(c.leaves).length || Object.keys(c.overtime).length) return false;
  }
  return true;
}

function sanitizeAudit_(x) {
  if (!x || typeof x !== 'object') return null;
  var id = String(x.id || '').slice(0, 60);
  if (!id) return null;
  var str = function (v, n) { return String(v == null ? '' : v).slice(0, n || 300); };
  return {
    id: id, timestamp: str(x.timestamp, 25), operator: cleanName_(x.operator) || '（未登入）',
    action: str(x.action, 30), month: str(x.month, 10), shift: str(x.shift, 10), group: str(x.group, 20),
    date: str(x.date, 12), detail: str(x.detail, 500)
  };
}

function cleanName_(x) {
  return String(x == null ? '' : x).replace(/[\u0000-\u001f\u007f]/g, '').replace(/\s+/g, ' ').trim().slice(0, 40);
}
function norm_(s) { return String(s || '').trim().toLowerCase(); }

function sameList_(a, b) {
  if (a.length !== b.length) return false;
  for (var i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

function stable_(v) {
  if (Array.isArray(v)) return '[' + v.map(stable_).join(',') + ']';
  if (v && typeof v === 'object') return '{' + Object.keys(v).sort().map(function (k) { return JSON.stringify(k) + ':' + stable_(v[k]); }).join(',') + '}';
  return JSON.stringify(v);
}
function sameVal_(a, b) { return stable_(a) === stable_(b); }

function clone_(v) { return JSON.parse(JSON.stringify(v)); }

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

function parseDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return null;
  return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function nowStamp_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function safeEqual_(a, b) {
  a = String(a); b = String(b);
  var diff = a.length ^ b.length;
  var len = Math.max(a.length, b.length);
  for (var i = 0; i < len; i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function selectMonths_(months, req) {
  if (req && req.all === true) return clone_(months);
  var keys = Object.keys(months);
  var want = null;
  if (Array.isArray(req.months)) want = req.months.map(String);
  else if (typeof req.months === 'string' && req.months) want = req.months.split(',').map(function (s) { return s.trim(); });
  else if (req.month && /^\d{4}-\d{2}$/.test(String(req.month))) {
    var mk = String(req.month);
    want = [shiftMonth_(mk, -1), mk, shiftMonth_(mk, 1)];
  }
  var out = {};
  keys.sort().forEach(function (k) { if (!want || want.indexOf(k) >= 0) out[k] = months[k]; });
  return out;
}

function shiftMonth_(mk, delta) {
  var y = Number(mk.slice(0, 4)), m = Number(mk.slice(5, 7)) - 1 + delta;
  var d = new Date(Date.UTC(y, m, 1));
  return d.getUTCFullYear() + '-' + pad2_(d.getUTCMonth() + 1);
}


/* =====================================================================
 * v2：自助排班（權限分級＋PIN）
 * - 資料只寫在新分頁「自助排班」；原有五個分頁完全不寫入（僅首次讀取名單與班表作為初始資料）。
 * - 每個請求都在伺服器端驗證登入與角色，只回傳該角色看得到的資料。
 * - 舊版 load／save 預設停用（否則任何人拿到網址即可讀到全部資料）。
 *   如需暫時恢復：專案設定 → 指令碼屬性 LEGACY_API = on
 * ===================================================================== */

var SHEET_V2 = '自助排班';
var ADMIN_NAMES = ['王溥嵐', 'PL Wang'];
var OPP = { DA: 'DB', DB: 'DA', NA: 'NB', NB: 'NA' };
var EXTRA = '@extra';
var SESSION_MS = 12 * 3600 * 1000;
var MAX_FAILS = 5;
var LOCK_MS_PIN = 15 * 60 * 1000;
var DRAW_AHEAD = 14; // 每天開「14 天後」那一天的籤
var CAP_DEFAULTS = { Recipe: 1, Inform: 2, Review: 4 }; // 每組每班每日加班上限
var PENALTY_DEFAULTS = { uncovered: 20, cancel: 20, late: 10, leave: 10, other: 0 }; // 每次扣的權重（%）
var NOTE_TYPES = ['late', 'leave', 'cancel', 'other'];
var LOG_KEEP = 500;

/** 在 Apps Script 編輯器執行一次：產生管理員啟用碼（忘記管理員密碼時再執行一次即可重設）。 */
function issueAdminCode() {
  var code = Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();
  getSpreadsheet_(); // 唯讀確認目標試算表可開啟（ID 錯誤或無權限時在此失敗）
  PropertiesService.getScriptProperties().setProperty('ADMIN_SETUP_CODE', code);
  Logger.log('管理員啟用碼（使用一次即失效）：' + code);
  return code;
}

function v2_(ss, req) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(LOCK_WAIT_MS); } catch (err) { return fail_('LOCK_TIMEOUT', '伺服器忙碌中，請稍後再試'); }
  try {
    var st = v2Load_(ss);
    settle_(st);
    if (st.dirty) v2Save_(ss, st); // 開獎結果先落地，後面的請求失敗也不會重抽
    var cmd = String(req.action).slice(3);
    var out;
    if (cmd === 'status') out = v2Status_(st, req);
    else if (cmd === 'setup') out = v2Setup_(st, req);
    else if (cmd === 'login') out = v2Login_(st, req);
    else {
      var user = v2Session_(st, req.token);
      if (!user) return fail_('AUTH', '請重新登入');
      if (cmd === 'pull') out = v2Data_(st, user);
      else if (cmd === 'ops') out = v2Ops_(st, user, req.ops);
      else if (cmd === 'note') out = user.role === 'member' ? fail_('FORBIDDEN', '僅組長與管理員可標註') : v2Note_(st, user, req);
      else if (cmd === 'pin') out = v2Pin_(st, user, req);
      else if (cmd === 'logout') { v2DropSession_(st, user.id, req.token); out = { ok: true }; }
      else if (cmd === 'admin') out = user.role === 'admin' ? v2Admin_(st, user, req) : fail_('FORBIDDEN', '僅管理員可操作');
      else out = fail_('UNKNOWN_ACTION', '不支援的 action');
    }
    if (st.dirty) v2Save_(ss, st);
    return out;
  } finally {
    lock.releaseLock();
  }
}

function fail_(code, message, extra) {
  var r = { ok: false, error: code, message: message };
  for (var k in extra || {}) r[k] = extra[k];
  return r;
}

/* ---------- 儲存 ---------- */

function v2Load_(ss) {
  var sh = ss.getSheetByName(SHEET_V2);
  if (sh && sh.getLastRow() >= 2) {
    var text = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }).join('');
    var st = JSON.parse(text); // 損毀時直接丟錯，絕不以空白資料覆蓋
    ensureHistory_(st);
    return st;
  }
  var seeded = v2Seed_(ss);
  ensureHistory_(seeded);
  return seeded;
}

function v2Save_(ss, st) {
  delete st.dirty;
  delete st.recordBase;
  var sh = ss.getSheetByName(SHEET_V2);
  if (!sh) { sh = ss.insertSheet(SHEET_V2); sh.hideSheet(); }
  var parts = splitChunks_(JSON.stringify(st), CHUNK_SIZE);
  var rows = parts.map(function (p, i) { return ['state:' + i, p]; });
  ensureSize_(sh, rows.length + 1, 2);
  sh.getRange(1, 1, 1, 2).setValues([['Key', 'JSON資料']]);
  sh.getRange(2, 1, rows.length, 2).setNumberFormat('@');
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  var last = sh.getLastRow();
  if (last > rows.length + 1) sh.getRange(rows.length + 2, 1, last - rows.length - 1, 2).clearContent();
}

// 首次啟用：唯讀帶入舊系統的名單、基準日與請假／代班／加班紀錄。
function v2Seed_(ss) {
  var old = readSnapshot_(ss);
  var settings = effectiveSettings_(old, readSettingsRows_(ss).map);
  var st = {
    anchor: parseDate_(settings.anchorDate || settings.anchor) !== null ? String(settings.anchorDate || settings.anchor) : '2026-12-16',
    baselines: { Recipe: 3, Inform: 6, Review: 20 },
    roster: {}, months: {}, leaders: { DA: '', DB: '', NA: '', NB: '' }, auth: {}, version: 1, dirty: true,
    // 預設需要啟用碼，避免外人用同事姓名搶先設定 PIN；管理員可在「管理」修改或清空
    invite: Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase()
  };
  GROUPS.forEach(function (g) { st.roster[g] = {}; SHIFTS.forEach(function (s) { st.roster[g][s] = old.roster[g][s].slice(); }); });
  Object.keys(old.months).forEach(function (mk) {
    DNS.forEach(function (dn) {
      GROUPS.forEach(function (g) {
        var cell = old.months[mk].shifts[dn][g];
        var find = function (name) {
          var list = dn === 'day' ? ['DA', 'DB'] : ['NA', 'NB'];
          return list.filter(function (s) { return st.roster[g][s].indexOf(name) >= 0; })[0];
        };
        var put = function (d, kind, name) {
          var s = find(name);
          if (!s) return null;
          var a = arr_(rec_(st, mk, g, d)[kind], s);
          if (a.indexOf(name) < 0) a.push(name);
          return s;
        };
        Object.keys(cell.overtime).forEach(function (d) { cell.overtime[d].forEach(function (n) { put(d, 'ot', n); }); });
        Object.keys(cell.leaves).forEach(function (d) {
          cell.leaves[d].forEach(function (p) {
            var ls = put(d, 'leave', p.leave), ss2 = find(p.sub);
            if (ls && ss2 === OPP[ls]) { put(d, 'ot', p.sub); covers_(rec_(st, mk, g, d), ss2)[p.sub] = p.leave; }
          });
        });
      });
    });
  });
  return st;
}

/* ---------- 資料工具 ---------- */

function own_(o, k) { return Object.prototype.hasOwnProperty.call(o, k) ? o[k] : undefined; }
function rec_(st, mk, g, d) {
  var m = st.months[mk] || (st.months[mk] = {}), gm = m[g] || (m[g] = {});
  var r = gm[String(d)] || (gm[String(d)] = {});
  if (!r.leave) r.leave = {};
  if (!r.ot) r.ot = {};
  if (!r.cover) r.cover = {};
  return r;
}
function arr_(map, s) { return map[s] || (map[s] = []); }
function covers_(rec, s) { return rec.cover[s] || (rec.cover[s] = {}); }
function dutyOf_(st, mk, d, shift) {
  var iso = mk + '-' + pad2_(d);
  var days = Math.round((parseDate_(iso) - parseDate_(anchorOn_(st, iso))) / 86400000);
  var ab = (((Math.floor(days / 2) % 2) + 2) % 2) === 0 ? 'A' : 'B';
  return shift.charAt(0) + ab;
}

/* ---------- 生效日名單 rosterHistory / rosterEvents ----------
 * 事件：{ id, from, type: add|remove|move|swap|anchor|replace, payload, createdAt, by }
 * 今天與過去的歷史版本凍結；未來版本由今天的基準名單加上 from > 今天的事件重算。
 * 同一天套用順序：replace → remove → add → move → swap → anchor，再依 seq、createdAt、id。
 * st.roster / st.anchor 永遠等於「今天（台北）」那一版，給第一版前端讀。
 */
var HISTORY_BEGIN = '0001-01-01';
var DN_SWAP = { DA: 'NA', NA: 'DA', DB: 'NB', NB: 'DB' };
var EVENT_RANK = { replace: 0, remove: 1, add: 2, move: 3, swap: 4, anchor: 5 };

function cloneRoster_(roster) { return sanitizeRoster_(roster); }

function ensureHistory_(st) {
  if (!Array.isArray(st.rosterHistory) || !st.rosterHistory.length) {
    st.rosterHistory = [{ from: HISTORY_BEGIN, anchor: parseDate_(st.anchor) !== null ? String(st.anchor) : '2026-12-16', roster: cloneRoster_(st.roster) }];
    st.dirty = true;
  } else {
    st.rosterHistory = sanitizeHistory_(st.rosterHistory);
  }
  migrateEvents_(st);
  rebuildFutureHistory_(st);
  syncTodayRoster_(st);
}

function sanitizeHistory_(raw) {
  var out = [];
  (Array.isArray(raw) ? raw : []).forEach(function (v) {
    if (!v || parseDate_(v.from) === null) return;
    out.push({
      from: String(v.from),
      anchor: parseDate_(v.anchor) !== null ? String(v.anchor) : '2026-12-16',
      roster: cloneRoster_(v.roster)
    });
  });
  out.sort(function (a, b) { return a.from < b.from ? -1 : a.from > b.from ? 1 : 0; });
  var dedup = [];
  out.forEach(function (v) {
    if (dedup.length && dedup[dedup.length - 1].from === v.from) dedup[dedup.length - 1] = v;
    else dedup.push(v);
  });
  if (!dedup.length) dedup.push({ from: HISTORY_BEGIN, anchor: '2026-12-16', roster: sanitizeRoster_({}) });
  return dedup;
}

function versionOn_(st, iso) {
  var hist = st.rosterHistory || [];
  var v = hist[0] || { from: HISTORY_BEGIN, anchor: st.anchor || '2026-12-16', roster: st.roster };
  for (var i = 1; i < hist.length; i++) {
    if (hist[i].from <= iso) v = hist[i];
    else break;
  }
  return v;
}
function rosterOn_(st, iso) { return versionOn_(st, iso).roster; }
function anchorOn_(st, iso) { return versionOn_(st, iso).anchor; }

function findPlace_(roster, name) {
  var hit = null;
  GROUPS.forEach(function (g) {
    SHIFTS.forEach(function (s) {
      if ((roster[g][s] || []).some(function (n) { return norm_(n) === norm_(name); })) hit = { group: g, shift: s, name: name };
    });
  });
  return hit;
}

function syncTodayRoster_(st) {
  if (!st.rosterHistory || !st.rosterHistory.length) return;
  var today = today_(), v = versionOn_(st, today);
  var nextRoster = cloneRoster_(v.roster), nextAnchor = v.anchor;
  if (st.auth) {
    Object.keys(st.auth).forEach(function (id) {
      if (id === 'admin') return;
      var p = parseId_(id);
      if (nextRoster[p.group] && nextRoster[p.group][p.shift] && nextRoster[p.group][p.shift].indexOf(p.name) >= 0) return;
      var place = findPlace_(nextRoster, p.name);
      if (!place) return;
      var nid = accountId_(place.group, place.shift, place.name);
      if (nid !== id && !st.auth[nid]) { st.auth[nid] = st.auth[id]; delete st.auth[id]; st.dirty = true; }
    });
  }
  if (st.leaders) syncLeaders_(st, nextRoster, today);
  if (!sameVal_(st.roster, nextRoster) || st.anchor !== nextAnchor) {
    st.roster = nextRoster;
    st.anchor = nextAnchor;
    st.dirty = true;
  }
}

// 組長跟著人走：先留下仍在原班的組長，再把已移動的原組長放到新班。一般組員不會因此變成組長。
function syncLeaders_(st, roster, today) {
  var kept = { DA: '', DB: '', NA: '', NB: '' }, movers = [];
  SHIFTS.forEach(function (s) {
    var id = st.leaders[s];
    if (!id) return;
    var p = parseId_(id);
    if (p.shift === s && roster[p.group] && (roster[p.group][s] || []).indexOf(p.name) >= 0) kept[s] = id;
    else movers.push({ name: p.name, from: s });
  });
  var conflicts = [];
  movers.forEach(function (m) {
    var place = findPlace_(roster, m.name);
    if (!place) return;
    var nid = accountId_(place.group, place.shift, place.name);
    if (kept[place.shift] && kept[place.shift] !== nid) {
      conflicts.push({ shift: place.shift, kept: kept[place.shift], moved: nid, name: m.name });
      return;
    }
    kept[place.shift] = nid;
  });
  if (!sameVal_(st.leaders, kept)) { st.leaders = kept; st.dirty = true; }
  (st.leaderConflicts || []).forEach(function (c) {
    if (!conflictActive_(st, c, roster)) return;
    if (!conflicts.some(function (x) { return x.shift === c.shift && x.moved === c.moved && x.kept === c.kept; })) conflicts.push(c);
  });
  var prev = JSON.stringify(st.leaderConflicts || []);
  if (JSON.stringify(conflicts) !== prev) { st.leaderConflicts = conflicts; st.dirty = true; }
  conflicts.forEach(function (c) {
    var text = '組長衝突：' + c.name + ' 調至 ' + c.shift + '，該班已有組長，未覆蓋';
    if (!(st.log || []).some(function (row) { return row.text === text && row.date === today; })) {
      st.log = st.log || [];
      st.log.push({ at: nowStamp_(), by: '系統', date: today, group: '', shift: c.shift, text: text });
      st.log = st.log.slice(-LOG_KEEP);
      st.dirty = true;
    }
  });
}

function futureFrom_(v) {
  var from = String((v && v.from) || '');
  if (!from) from = addDays_(today_(), 1); // 第一版未帶生效日：自明天起，今天與過去不變
  if (parseDate_(from) === null) return { err: fail_('BAD_REQUEST', '生效日格式錯誤') };
  if (from <= today_()) return { err: fail_('BAD_REQUEST', '生效日必須是明天或之後（台北時間）') };
  return { from: from };
}

function sanitizeEvents_(raw) {
  var out = [];
  (Array.isArray(raw) ? raw : []).forEach(function (e) {
    if (!e || parseDate_(e.from) === null || !(String(e.type) in EVENT_RANK)) return;
    out.push({
      id: String(e.id || Utilities.getUuid()),
      from: String(e.from),
      type: String(e.type),
      payload: e.payload && typeof e.payload === 'object' ? e.payload : {},
      createdAt: String(e.createdAt || ''),
      by: String(e.by || ''),
      seq: Number(e.seq) || 0
    });
  });
  return out;
}
function eventCmp_(a, b) {
  if (a.from !== b.from) return a.from < b.from ? -1 : 1;
  if (EVENT_RANK[a.type] !== EVENT_RANK[b.type]) return EVENT_RANK[a.type] - EVENT_RANK[b.type];
  if ((a.seq || 0) !== (b.seq || 0)) return (a.seq || 0) - (b.seq || 0);
  if (a.createdAt !== b.createdAt) return a.createdAt < b.createdAt ? -1 : 1;
  return a.id < b.id ? -1 : a.id > b.id ? 1 : 0;
}
function makeEvent_(st, from, type, payload, by) {
  if (st) st.rosterEventSeq = (Number(st.rosterEventSeq) || 0) + 1;
  return { id: Utilities.getUuid(), from: from, type: type, payload: payload || {}, createdAt: nowStamp_(), by: by || '', seq: st ? st.rosterEventSeq : 0 };
}
function conflictActive_(st, c, roster) {
  if (!c || !c.name || !c.shift) return false;
  var place = findPlace_(roster, c.name);
  if (!place || place.shift !== c.shift) return false;
  if (!c.kept || st.leaders[c.shift] !== c.kept) return false;
  var kept = parseId_(c.kept);
  return !!(roster[kept.group] && (roster[kept.group][c.shift] || []).indexOf(kept.name) >= 0);
}
function peopleMap_(roster) {
  var map = {};
  GROUPS.forEach(function (g) {
    SHIFTS.forEach(function (s) {
      (roster[g][s] || []).forEach(function (n) { map[norm_(n)] = { name: n, group: g, shift: s }; });
    });
  });
  return map;
}
function removeName_(roster, name) {
  var key = norm_(name);
  GROUPS.forEach(function (g) {
    SHIFTS.forEach(function (s) {
      roster[g][s] = (roster[g][s] || []).filter(function (n) { return norm_(n) !== key; });
    });
  });
}
function applySwap_(roster, g) {
  var groups = (!g || g === '全體') ? GROUPS : [g];
  groups.forEach(function (grp) {
    if (GROUPS.indexOf(grp) < 0) return;
    var next = { DA: [], DB: [], NA: [], NB: [] };
    SHIFTS.forEach(function (s) {
      (roster[grp][s] || []).forEach(function (n) { next[DN_SWAP[s]].push(n); });
    });
    roster[grp] = next;
  });
}
function applyEvent_(bag, ev) {
  var p = ev.payload || {};
  if (ev.type === 'replace') {
    bag.roster = cloneRoster_(p.roster);
    if (parseDate_(p.anchor) !== null) bag.anchor = String(p.anchor);
  } else if (ev.type === 'add' && p.name && GROUPS.indexOf(p.group) >= 0 && SHIFTS.indexOf(p.shift) >= 0) {
    if (bag.roster[p.group][p.shift].indexOf(p.name) < 0) bag.roster[p.group][p.shift].push(p.name);
  } else if (ev.type === 'remove') {
    removeName_(bag.roster, p.name);
  } else if (ev.type === 'move' && p.name && GROUPS.indexOf(p.group) >= 0 && SHIFTS.indexOf(p.shift) >= 0) {
    removeName_(bag.roster, p.name);
    if (bag.roster[p.group][p.shift].indexOf(p.name) < 0) bag.roster[p.group][p.shift].push(p.name);
  } else if (ev.type === 'swap') {
    applySwap_(bag.roster, p.group || '');
  } else if (ev.type === 'anchor' && parseDate_(p.anchor) !== null) {
    bag.anchor = String(p.anchor);
  }
}
function groupSwapped_(prev, next, g) {
  var a = {}, b = {}, changed = false;
  SHIFTS.forEach(function (s) {
    (prev[g][s] || []).forEach(function (n) { a[norm_(n)] = s; });
    (next[g][s] || []).forEach(function (n) { b[norm_(n)] = s; });
  });
  var keys = Object.keys(a);
  if (keys.length !== Object.keys(b).length) return false;
  for (var i = 0; i < keys.length; i++) {
    if (!b[keys[i]]) return false;
    if (b[keys[i]] !== a[keys[i]]) {
      if (b[keys[i]] !== DN_SWAP[a[keys[i]]]) return false;
      changed = true;
    }
  }
  return changed;
}
function diffEvents_(prevRoster, prevAnchor, nextRoster, nextAnchor, from, by) {
  var events = [], work = cloneRoster_(prevRoster);
  GROUPS.forEach(function (g) {
    if (!groupSwapped_(work, nextRoster, g)) return;
    applySwap_(work, g);
    events.push(makeEvent_(null, from, 'swap', { group: g }, by));
  });
  var a = peopleMap_(work), b = peopleMap_(nextRoster);
  Object.keys(a).forEach(function (k) {
    if (!b[k]) events.push(makeEvent_(null, from, 'remove', { name: a[k].name }, by));
    else if (a[k].group !== b[k].group || a[k].shift !== b[k].shift) {
      events.push(makeEvent_(null, from, 'move', { name: a[k].name, group: b[k].group, shift: b[k].shift, fromGroup: a[k].group, fromShift: a[k].shift }, by));
    }
  });
  Object.keys(b).forEach(function (k) {
    if (!a[k]) events.push(makeEvent_(null, from, 'add', { name: b[k].name, group: b[k].group, shift: b[k].shift }, by));
  });
  if (String(prevAnchor) !== String(nextAnchor)) events.push(makeEvent_(null, from, 'anchor', { anchor: String(nextAnchor) }, by));
  return events;
}
function migrateEvents_(st) {
  if (Array.isArray(st.rosterEvents)) {
    st.rosterEvents = sanitizeEvents_(st.rosterEvents);
    return;
  }
  var today = today_(), hist = sanitizeHistory_(st.rosterHistory), cur = hist[0], events = [];
  for (var i = 1; i < hist.length; i++) if (hist[i].from <= today) cur = hist[i];
  hist.forEach(function (v) {
    if (v.from <= today) return;
    events = events.concat(diffEvents_(cur.roster, cur.anchor, v.roster, v.anchor, v.from, '遷移'));
    cur = v;
  });
  events.forEach(function (e) { st.rosterEventSeq = (Number(st.rosterEventSeq) || 0) + 1; e.seq = st.rosterEventSeq; });
  st.rosterEvents = events;
  st.dirty = true;
}
function rebuildFutureHistory_(st) {
  var today = today_();
  var kept = sanitizeHistory_(st.rosterHistory).filter(function (v) { return v.from <= today; });
  if (!kept.length) kept = [{ from: HISTORY_BEGIN, anchor: parseDate_(st.anchor) !== null ? String(st.anchor) : '2026-12-16', roster: cloneRoster_(st.roster) }];
  var bag = { roster: cloneRoster_(kept[kept.length - 1].roster), anchor: kept[kept.length - 1].anchor };
  var future = sanitizeEvents_(st.rosterEvents).filter(function (e) { return e.from > today; }).sort(eventCmp_);
  for (var i = 0; i < future.length; ) {
    var from = future[i].from;
    while (i < future.length && future[i].from === from) { applyEvent_(bag, future[i]); i++; }
    kept.push({ from: from, anchor: bag.anchor, roster: cloneRoster_(bag.roster) });
  }
  st.rosterHistory = sanitizeHistory_(kept);
  st.rosterEvents = sanitizeEvents_(st.rosterEvents);
}
function findEvent_(st, id) {
  var hit = null;
  (st.rosterEvents || []).forEach(function (e) { if (e.id === id) hit = e; });
  return hit;
}
function commitEvents_(st) {
  rebuildFutureHistory_(st);
  syncTodayRoster_(st);
}
function groupNames_(roster, group) {
  var names = [];
  SHIFTS.forEach(function (s) { names = names.concat((roster[group] && roster[group][s]) || []); });
  return names;
}
function swapNames_(st, from, payload) {
  if (payload && payload.group && payload.group !== '全體' && !payload.all) return groupNames_(rosterOn_(st, from), payload.group);
  return swapAffectedNames_(st, from, '');
}
function swapAffectedNames_(st, from, until) {
  var want = {};
  function add(n) { if (n) want[norm_(n)] = n; }
  function addRoster(iso) {
    var roster = rosterOn_(st, iso);
    GROUPS.forEach(function (g) { groupNames_(roster, g).forEach(add); });
  }
  addRoster(from);
  (st.rosterHistory || []).forEach(function (v) { if (v.from >= from && (!until || v.from < until)) addRoster(v.from); });
  eachDayFrom_(st, from, function (mk, g, d, iso, rec) {
    if (until && iso >= until) return;
    addRoster(iso);
    SHIFTS.forEach(function (s) {
      ((rec.leave && rec.leave[s]) || []).forEach(add);
      ((rec.ot && rec.ot[s]) || []).forEach(add);
      if (rec.cover && rec.cover[s]) Object.keys(rec.cover[s]).forEach(function (otName) { add(otName); add(rec.cover[s][otName]); });
      var dr = rec.draw && rec.draw[s];
      if (dr) ['order', 'win', 'first'].forEach(function (k) { (dr[k] || []).forEach(add); });
    });
  });
  return Object.keys(want).map(function (k) { return want[k]; });
}
function clearPeopleRecords_(st, from, names, until, by) {
  var want = {};
  (names || []).forEach(function (n) { if (n) want[norm_(n)] = n; });
  eachDayFrom_(st, from, function (mk, g, d, iso, rec) {
    if (iso <= today_()) return;
    if (until && iso >= until) return;
    SHIFTS.forEach(function (s) {
      ['leave', 'ot'].forEach(function (kind) {
        if (!rec[kind] || !rec[kind][s]) return;
        rec[kind][s] = rec[kind][s].filter(function (n) {
          if (!want[norm_(n)]) return true;
          st.log = st.log || [];
          st.log.push({ at: nowStamp_(), by: by || '系統', date: iso, group: g, shift: s, text: '清空 ' + n + ' 的' + (kind === 'ot' ? '加班' : '請假') });
          st.log = st.log.slice(-LOG_KEEP);
          return false;
        });
      });
      if (rec.draw && rec.draw[s]) {
        ['order', 'win', 'first'].forEach(function (k) {
          if (!rec.draw[s][k]) return;
          rec.draw[s][k] = rec.draw[s][k].filter(function (n) {
            if (!want[norm_(n)]) return true;
            st.log = st.log || [];
            st.log.push({ at: nowStamp_(), by: by || '系統', date: iso, group: g, shift: s, text: '清空 ' + n + ' 的抽籤' });
            st.log = st.log.slice(-LOG_KEEP);
            return false;
          });
        });
      }
      if (rec.cover && rec.cover[s]) {
        Object.keys(rec.cover[s]).forEach(function (otName) {
          var target = rec.cover[s][otName];
          if (!want[norm_(otName)] && !want[norm_(target)]) return;
          st.log = st.log || [];
          st.log.push({ at: nowStamp_(), by: by || '系統', date: iso, group: g, shift: s, text: '解除代班 ' + otName });
          st.log = st.log.slice(-LOG_KEEP);
          delete rec.cover[s][otName];
        });
      }
    });
  });
  st.dirty = true;
}
function changedPeople_(before, after) {
  var a = peopleMap_(before), b = peopleMap_(after), names = [];
  Object.keys(a).forEach(function (k) {
    if (!b[k] || a[k].group !== b[k].group || a[k].shift !== b[k].shift) names.push(a[k].name);
  });
  return names;
}

function closedDay_(iso) { return iso <= today_(); }

function auditClosedMonth_(st, mk, before, after, operator, now) {
  var today = today_();
  DNS.forEach(function (dn) {
    GROUPS.forEach(function (g) {
      for (var d = 1; d <= daysInMonth_(mk); d++) {
        var iso = mk + '-' + pad2_(d);
        if (iso > today) continue;
        var bL = before.shifts[dn][g].leaves[d] || [], aL = after.shifts[dn][g].leaves[d] || [];
        var bO = before.shifts[dn][g].overtime[d] || [], aO = after.shifts[dn][g].overtime[d] || [];
        if (sameVal_(bL, aL) && sameVal_(bO, aO)) continue;
        st.auditLog = st.auditLog || [];
        st.auditLog.push({
          id: Utilities.getUuid(), timestamp: now, operator: operator, action: '鎖定後修改', month: mk,
          shift: DN_LABEL[dn], group: g, date: iso,
          detail: '改前 請假 ' + JSON.stringify(bL) + ' 加班 ' + JSON.stringify(bO) + '；改後 請假 ' + JSON.stringify(aL) + ' 加班 ' + JSON.stringify(aO)
        });
      }
    });
  });
}
function legacyEditor_(ss, operator) {
  if (isAdminName_(operator)) return { role: 'admin', shift: '' };
  var sh = ss.getSheetByName(SHEET_V2);
  if (!sh || sh.getLastRow() < 2) return { role: 'member', shift: '' };
  var st = v2Load_(ss);
  var found = null;
  SHIFTS.forEach(function (s) {
    var id = st.leaders && st.leaders[s];
    if (id && norm_(parseId_(id).name) === norm_(operator)) found = { role: 'leader', shift: s };
  });
  return found || { role: 'member', shift: '' };
}
function rejectClosedMonth_(mk, before, after, editor) {
  var n = daysInMonth_(mk), today = today_();
  for (var di = 0; di < DNS.length; di++) for (var gi = 0; gi < GROUPS.length; gi++) {
    var dn = DNS[di], g = GROUPS[gi];
    for (var d = 1; d <= n; d++) {
      var iso = mk + '-' + pad2_(d);
      if (iso > today) continue;
      var bL = (before.shifts[dn][g].leaves[d] || []), aL = (after.shifts[dn][g].leaves[d] || []);
      var bO = (before.shifts[dn][g].overtime[d] || []), aO = (after.shifts[dn][g].overtime[d] || []);
      if (sameVal_(bL, aL) && sameVal_(bO, aO)) continue;
      var allowed = editor && (editor.role === 'admin' || (editor.role === 'leader' && ((editor.shift.charAt(0) === 'D') === (dn === 'day'))));
      if (!allowed) return { scope: 'cell', month: mk, date: d, detail: iso + ' 今天與過去的請假、加班、代班紀錄不可修改' };
    }
  }
  return null;
}

// 舊版 load/save：今日 roster/anchor 仍可讀；名單或基準日變更自明天生效，今天與過去留在歷史裡。
function scheduleLegacyRoster_(next, server, nextSettings) {
  var today = today_(), tomorrow = addDays_(today, 1);
  var oldRoster = sanitizeRoster_(server.roster);
  var oldAnchor = String((server.settings && (server.settings.anchorDate || server.settings.anchor)) || server.anchor || '2026-12-16');
  var newRoster = sanitizeRoster_(next.roster);
  var newAnchor = String(nextSettings.anchorDate || nextSettings.anchor || oldAnchor);
  next.rosterHistory = Array.isArray(server.rosterHistory) && server.rosterHistory.length
    ? sanitizeHistory_(server.rosterHistory)
    : [{ from: HISTORY_BEGIN, anchor: oldAnchor, roster: oldRoster }];
  next.rosterEvents = Array.isArray(server.rosterEvents) ? server.rosterEvents : undefined;
  next.roster = cloneRoster_(oldRoster);
  next.anchor = oldAnchor;
  migrateEvents_(next);
  next.rosterEvents = (next.rosterEvents || []).filter(function (e) { return e.from < tomorrow; });
  next.rosterEvents.push(makeEvent_(next, tomorrow, 'replace', { roster: newRoster, anchor: newAnchor }, '第一版'));
  rebuildFutureHistory_(next);
  clearLegacyPeopleRecords_(next, tomorrow, changedPeople_(rosterOn_(next, today), newRoster), '第一版');
  var cur = next.rosterHistory[0];
  for (var i = 1; i < next.rosterHistory.length; i++) {
    if (next.rosterHistory[i].from <= today) cur = next.rosterHistory[i];
  }
  next.roster = cloneRoster_(cur.roster);
  next.anchor = cur.anchor;
}

/* ---------- 帳號 ---------- */

function accountId_(g, s, name) { return g + '|' + s + '|' + name; }
function parseId_(id) { var p = id.split('|'); return { group: p[0], shift: p[1], name: p.slice(2).join('|') }; }
function isAdminName_(name) { return ADMIN_NAMES.some(function (n) { return norm_(n) === norm_(name); }); }

function findAccounts_(st, name) {
  if (isAdminName_(name)) return ['admin'];
  var out = [];
  GROUPS.forEach(function (g) {
    SHIFTS.forEach(function (s) {
      st.roster[g][s].forEach(function (n) { if (norm_(n) === norm_(name)) out.push(accountId_(g, s, n)); });
    });
  });
  return out;
}
function exists_(st, id) {
  if (id === 'admin') return true;
  var p = parseId_(String(id));
  return GROUPS.indexOf(p.group) >= 0 && SHIFTS.indexOf(p.shift) >= 0 && st.roster[p.group][p.shift].indexOf(p.name) >= 0;
}
function userOf_(st, id) {
  if (id === 'admin') return { id: id, role: 'admin', name: ADMIN_NAMES[0] };
  var p = parseId_(id);
  p.id = id;
  p.role = st.leaders[p.shift] === id ? 'leader' : 'member';
  return p;
}

function v2Status_(st, req) {
  var ids = findAccounts_(st, cleanName_(req.name));
  if (!ids.length) return fail_('NOT_FOUND', '名單中找不到這個姓名，請向管理員確認');
  var id = req.id && ids.indexOf(req.id) >= 0 ? req.id : (ids.length === 1 ? ids[0] : '');
  if (!id) return { ok: true, choices: ids };
  var reset = id === 'admin' && !!PropertiesService.getScriptProperties().getProperty('ADMIN_SETUP_CODE'); // 已發新啟用碼 → 重設密碼
  var hasPin = !reset && !!own_(st.auth, id) && !!st.auth[id].hash;
  return { ok: true, id: id, hasPin: hasPin, needsCode: !hasPin && (id === 'admin' || !!st.invite) };
}

function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function sha_(s) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function pepper_() {
  var p = PropertiesService.getScriptProperties(), v = p.getProperty('PIN_PEPPER');
  if (!v) { v = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('PIN_PEPPER', v); }
  return v;
}
function pinHash_(key, salt) { return hex_(Utilities.computeHmacSha256Signature(salt + '|' + key, pepper_())); }
function validKey_(k) { return /^[0-9a-f]{64}$/.test(String(k)); } // 前端送來的是 PBKDF2 衍生值，不是 PIN 本身

function setPin_(st, id, key) {
  var salt = Utilities.getUuid();
  st.auth[id] = { salt: salt, hash: pinHash_(key, salt), fails: 0, until: 0, sessions: [] };
  st.dirty = true;
}
function checkPin_(st, id, key) {
  var a = own_(st.auth, id), now = Date.now();
  if (!a || !a.hash) return fail_('NEEDS_SETUP', '尚未設定 PIN');
  if (a.until > now) return fail_('LOCKED', '錯誤次數過多，請 ' + Math.ceil((a.until - now) / 60000) + ' 分鐘後再試');
  st.dirty = true;
  if (!validKey_(key) || !safeEqual_(pinHash_(key, a.salt), a.hash)) {
    a.fails = (a.fails || 0) + 1;
    if (a.fails >= MAX_FAILS) {
      var wait = LOCK_MS_PIN * Math.pow(2, Math.min(a.locks || 0, 7));
      a.fails = 0; a.locks = (a.locks || 0) + 1; a.until = now + wait;
      return fail_('LOCKED', '錯誤 ' + MAX_FAILS + ' 次，鎖定 ' + wait / 60000 + ' 分鐘');
    }
    return fail_('BAD_PIN', (id === 'admin' ? '密碼' : 'PIN ') + '錯誤，還可嘗試 ' + (MAX_FAILS - a.fails) + ' 次');
  }
  a.fails = 0; a.until = 0; a.locks = 0;
  return null;
}
function newSession_(st, id) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var a = st.auth[id], now = Date.now();
  a.sessions = (a.sessions || []).filter(function (x) { return x.exp > now; }).slice(-4);
  a.sessions.push({ h: sha_(token), exp: now + SESSION_MS });
  st.dirty = true;
  var out = v2Data_(st, userOf_(st, id));
  out.token = token;
  return out;
}
function v2Session_(st, token) {
  if (!token) return null;
  var h = sha_(String(token)), now = Date.now();
  for (var id in st.auth) {
    if ((st.auth[id].sessions || []).some(function (x) { return x.h === h && x.exp > now; })) return exists_(st, id) ? userOf_(st, id) : null;
  }
  return null;
}
function v2DropSession_(st, id, token) {
  var h = sha_(String(token));
  st.auth[id].sessions = st.auth[id].sessions.filter(function (x) { return x.h !== h; });
  st.dirty = true;
}

function v2Setup_(st, req) {
  var id = String(req.id || '');
  if (!exists_(st, id)) return fail_('NOT_FOUND', '找不到帳號');
  if (!validKey_(req.key)) return fail_('BAD_REQUEST', '格式錯誤');
  if (id === 'admin') {
    var props = PropertiesService.getScriptProperties(), code = props.getProperty('ADMIN_SETUP_CODE');
    if (!code || !safeEqual_(String(req.code || '').trim().toUpperCase(), code)) return fail_('BAD_CODE', '管理員啟用碼錯誤（請在 Apps Script 執行 issueAdminCode 取得）');
    props.deleteProperty('ADMIN_SETUP_CODE');
  } else {
    if (own_(st.auth, id) && st.auth[id].hash) return fail_('HAS_PIN', '此帳號已設定 PIN；忘記請找管理員重設');
    if (st.invite && !safeEqual_(String(req.code || '').trim().toUpperCase(), st.invite.toUpperCase())) return fail_('BAD_CODE', '啟用碼錯誤');
  }
  setPin_(st, id, req.key);
  return newSession_(st, id);
}
function v2Login_(st, req) {
  var id = String(req.id || '');
  if (!exists_(st, id)) return fail_('NOT_FOUND', '找不到帳號');
  return checkPin_(st, id, req.key) || newSession_(st, id);
}
function v2Pin_(st, user, req) {
  var bad = checkPin_(st, user.id, req.oldKey);
  if (bad) return bad;
  if (!validKey_(req.key)) return fail_('BAD_REQUEST', '格式錯誤');
  setPin_(st, user.id, req.key);
  return newSession_(st, user.id);
}

/* ---------- 依角色裁切資料 ---------- */

// 管理員、組長：全部班表。組員：本組的本班＋對班（代班規則需要），抽籤權重只看得到自己的。
function v2Data_(st, user) {
  var member = user.role === 'member', admin = user.role === 'admin';
  var groups = member ? [user.group] : GROUPS;
  var shifts = member ? [user.shift, OPP[user.shift]] : SHIFTS;
  var roster = {}, months = {};
  GROUPS.forEach(function (g) {
    roster[g] = {};
    SHIFTS.forEach(function (s) { roster[g][s] = groups.indexOf(g) >= 0 && shifts.indexOf(s) >= 0 ? st.roster[g][s].slice() : []; });
  });
  Object.keys(st.months).forEach(function (mk) {
    groups.forEach(function (g) {
      var days = st.months[mk][g] || {};
      Object.keys(days).forEach(function (d) {
        var out = { leave: {}, ot: {}, cover: {}, draw: {} };
        shifts.forEach(function (s) {
          ['leave', 'ot', 'cover'].forEach(function (k) { if (days[d][k] && days[d][k][s]) out[k][s] = days[d][k][s]; });
          var dr = days[d].draw && days[d].draw[s];
          if (!dr) return;
          var o = { cap: dr.cap, at: dr.at, order: dr.order, win: dr.win };
          if (dr.skip) {
            if (!member) o.skip = dr.skip;
            else if (s === user.shift && own_(dr.skip, user.name) !== undefined) { o.skip = {}; o.skip[user.name] = dr.skip[user.name]; }
          }
          if (dr.seed) {
            o.lottery = true;
            if (!member) { o.seed = dr.seed; o.w = dr.w; }
            else if (s === user.shift && own_(dr.w, user.name) !== undefined) { o.w = {}; o.w[user.name] = dr.w[user.name]; }
          }
          out.draw[s] = o;
        });
        ((months[mk] || (months[mk] = {}))[g] || (months[mk][g] = {}))[d] = out;
      });
    });
  });
  var today = today_();
  var visible = function (id) { return admin || id === user.id || (user.role === 'leader' && shifts2_(user).indexOf(parseId_(id).shift) >= 0); };
  var history = (st.rosterHistory || []).map(function (v) {
    var hr = {};
    GROUPS.forEach(function (g) {
      hr[g] = {};
      SHIFTS.forEach(function (s) { hr[g][s] = groups.indexOf(g) >= 0 && shifts.indexOf(s) >= 0 ? v.roster[g][s].slice() : []; });
    });
    if (member) {
      GROUPS.forEach(function (g) {
        SHIFTS.forEach(function (s) {
          if ((v.roster[g][s] || []).some(function (n) { return norm_(n) === norm_(user.name); })) {
            hr[g] = {};
            SHIFTS.forEach(function (sx) { hr[g][sx] = v.roster[g][sx].slice(); });
          }
        });
      });
    }
    return { from: v.from, anchor: v.anchor, roster: hr };
  });
  var data = {
    anchor: st.anchor, baselines: st.baselines, roster: roster, rosterHistory: history, months: months,
    rules: { caps: st.caps, lockDays: st.lockDays, penalty: st.penalty, floor: st.floor, drawnTo: st.drawnTo },
    notes: st.notes.filter(function (n) { return visible(n.id); }),
    log: member ? [] : st.log.slice(-200)
  };
  if (!admin) {
    var prev = monthAdd_(today.slice(0, 7), -1);
    data.mine = {
      prevMonth: prev, weight: weight_(st, user.id, today),
      prev: anomalies_(st, user.id, prev), current: anomalies_(st, user.id, today.slice(0, 7))
    };
  }
  var r = { ok: true, user: user, version: st.version, data: data };
  if (admin) {
    r.admin = { leaders: st.leaders, invite: st.invite, pins: Object.keys(st.auth).filter(function (id) { return st.auth[id].hash; }), leaderConflicts: st.leaderConflicts || [], rosterEvents: st.rosterEvents || [] };
  }
  return r;
}
function shifts2_(user) { return [user.shift, OPP[user.shift]]; }

/* ---------- 日期、鎖定、開獎、權重 ---------- */

function today_() { return new Date(Date.now() + 8 * 3600000).toISOString().slice(0, 10); } // 台北時間（無日光節約）
function addDays_(iso, n) { return new Date(parseDate_(iso) + n * 86400000).toISOString().slice(0, 10); }
function monthAdd_(mk, n) { return new Date(Date.UTC(+mk.slice(0, 4), +mk.slice(5) - 1 + n, 1)).toISOString().slice(0, 7); }
function locked_(st, iso) { return (parseDate_(iso) - parseDate_(today_())) / 86400000 <= st.lockDays; }

function upgrade_(st) {
  if (!st.caps) {
    st.caps = {};
    GROUPS.forEach(function (g) { st.caps[g] = {}; SHIFTS.forEach(function (s) { st.caps[g][s] = CAP_DEFAULTS[g]; }); });
    st.lockDays = 7; st.penalty = clone_(PENALTY_DEFAULTS); st.floor = 20; st.notes = []; st.log = [];
    st.since = today_(); st.drawnTo = addDays_(st.since, DRAW_AHEAD - 1);
    st.dirty = true;
    // 啟用當下已在 14 天內的加班全部保留（不抽籤）
    eachRec_(st, st.since, st.drawnTo, function (mk, g, d) { SHIFTS.forEach(function (s) { ensureDraw_(st, mk, g, d, s); }); });
  }
}

function eachRec_(st, from, to, fn) {
  Object.keys(st.months).forEach(function (mk) {
    GROUPS.forEach(function (g) {
      Object.keys(st.months[mk][g] || {}).forEach(function (d) {
        var iso = mk + '-' + pad2_(+d);
        if (iso >= from && iso <= to) fn(mk, g, +d, iso);
      });
    });
  });
}

// 依名單過濾後的加班登記（只算對班休假日的）
function otList_(st, mk, g, d, s) {
  var r = st.months[mk] && st.months[mk][g] && st.months[mk][g][String(d)];
  if (!r || !r.ot || dutyOf_(st, mk, d, s) !== OPP[s]) return [];
  var roster = rosterOn_(st, mk + '-' + pad2_(d));
  return (r.ot[s] || []).filter(function (n, i, a) { return roster[g][s].indexOf(n) >= 0 && a.indexOf(n) === i; });
}
// 正取（或尚未開獎的登記）；候補不算
function confirmed_(rec, s, name) {
  var dr = rec.draw && rec.draw[s];
  return !!(rec.ot && rec.ot[s] && rec.ot[s].indexOf(name) >= 0) && (!dr || dr.win.indexOf(name) >= 0);
}

// 已開獎日期的籤單：沒有就以現有登記建立（全部保留）
function ensureDraw_(st, mk, g, d, s) {
  var regs = otList_(st, mk, g, d, s);
  if (!regs.length) return;
  var rec = rec_(st, mk, g, d), draw = rec.draw || (rec.draw = {});
  if (!draw[s]) draw[s] = { cap: Math.max(st.caps[g][s], regs.length), at: nowStamp_(), order: regs.slice(), win: regs.slice() };
}

// 已寫入的加班登記。遞補只看紀錄本身，不因名單或班表變動而拿掉名額。
function registeredOt_(st, mk, g, d, s) {
  var r = st.months[mk] && st.months[mk][g] && st.months[mk][g][String(d)];
  if (!r || !r.ot) return [];
  return (r.ot[s] || []).filter(function (n, i, a) { return a.indexOf(n) === i; });
}

// 移除取消者、新登記排到最後、有空位就依序遞補
function fill_(st, mk, g, d, s) {
  var rec = st.months[mk][g][String(d)], dr = rec.draw && rec.draw[s];
  if (!dr) return;
  var regs = registeredOt_(st, mk, g, d, s), before = JSON.stringify(dr);
  var has = function (list) { return function (n) { return list.indexOf(n) >= 0; }; };
  var added = regs.filter(function (n) { return dr.order.indexOf(n) < 0; });
  dr.order = dr.order.filter(has(regs)).concat(added);
  dr.win = dr.win.filter(has(regs));
  if (!regs.length && !dr.seed) { delete rec.draw[s]; return; }
  dr.cap = Math.max(dr.cap, st.caps[g][s]); // 調高上限會遞補；調低不會拔掉已中籤的人
  var promoted = false;
  if (mk + '-' + pad2_(d) < today_()) dr.win = dr.win.concat(added); // 事後補登＝已實際出勤（登記時已檢核）
  else promoted = pick_(st, mk, g, d, s, dr);
  if (promoted && (dr.seed || dr.skip)) assignCovers_(st, mk, g, d, s);
  if (JSON.stringify(dr) !== before) { st.dirty = true; st.version++; }
}

// 正取但沒有有效代班對象的人，自動補給尚未找到代班的請假者
function assignCovers_(st, mk, g, d, s) {
  var rec = rec_(st, mk, g, d), dr = rec.draw && rec.draw[s];
  var cov = covers_(rec, s), opp = OPP[s];
  var leaves = (rec.leave[opp] || []).filter(function (n) { return rosterOn_(st, mk + '-' + pad2_(d))[g][opp].indexOf(n) >= 0; });
  var win = dr ? dr.win.filter(function (n) { return (rec.ot[s] || []).indexOf(n) >= 0; }) : otList_(st, mk, g, d, s);
  var claimed = {};
  win.forEach(function (n) { var t = own_(cov, n); if (leaves.indexOf(t) >= 0 && !own_(claimed, t)) claimed[t] = n; });
  var open = leaves.filter(function (l) { return !own_(claimed, l); });
  win.forEach(function (n) {
    var t = own_(cov, n);
    if (open.length && !(t && own_(claimed, t) === n)) {
      cov[n] = open.shift();
      mark_(rec, 'autoc', s, n, true);
    }
  });
}
function mark_(rec, key, s, name, on) {
  var m = rec[key] || (rec[key] = {}), x = m[s] || (m[s] = {});
  if (on) x[name] = 1; else delete x[name];
}
function marked_(rec, key, s, name) { return !!(rec[key] && rec[key][s] && own_(rec[key][s], name)); }

function random_(seed, key) { return (parseInt(sha_(seed + '|' + key).slice(0, 13), 16) + 1) / (Math.pow(16, 13) + 1); }

// 開某一天的籤：超過上限才抽，加權不放回（key = -ln(u) / 權重，由小到大）
function draw_(st, iso) {
  var mk = iso.slice(0, 7), d = +iso.slice(8), drawDay = addDays_(iso, -DRAW_AHEAD);
  GROUPS.forEach(function (g) {
    SHIFTS.forEach(function (s) {
      var regs = otList_(st, mk, g, d, s);
      if (!regs.length) return;
      var rec = rec_(st, mk, g, d), draw = rec.draw || (rec.draw = {}), cap = st.caps[g][s];
      var dr = draw[s] = { cap: cap, at: nowStamp_(), order: regs.slice(), win: [] };
      if (regs.length <= cap) { pick_(st, mk, g, d, s, dr); if (dr.skip) assignCovers_(st, mk, g, d, s); return; }
      var w = {}, key = {}, seed = Utilities.getUuid();
      regs.forEach(function (n) {
        w[n] = weight_(st, accountId_(g, s, n), drawDay);
        key[n] = -Math.log(random_(seed, iso + '|' + accountId_(g, s, n))) / w[n];
      });
      dr.order.sort(function (a, b) { return key[a] - key[b]; });
      dr.seed = seed; dr.w = w; dr.first = dr.order.slice();
      pick_(st, mk, g, d, s, dr);
      assignCovers_(st, mk, g, d, s);
    });
  });
}

// 補開所有到期的籤，並讓空出的名額由候補遞補
function settle_(st) {
  upgrade_(st);
  ensureHistory_(st);
  var today = today_(), target = addDays_(today, DRAW_AHEAD);
  while (st.drawnTo < target) {
    st.drawnTo = addDays_(st.drawnTo, 1);
    if (st.drawnTo >= today) draw_(st, st.drawnTo);
    st.dirty = true; st.version++;
  }
  eachRec_(st, addDays_(today, 1), st.drawnTo, function (mk, g, d) { SHIFTS.forEach(function (s) { fill_(st, mk, g, d, s); }); });
}

/** 時間觸發器呼叫：每日開獎。 */
function dailyDraw() {
  var ss = getSpreadsheet_(), lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var st = v2Load_(ss);
    settle_(st);
    if (st.dirty) v2Save_(ss, st);
  } finally { lock.releaseLock(); }
}
/** 部署後在編輯器執行一次（可重複執行，不會重複建立）。 */
function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyDraw') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyDraw').timeBased().everyDays(1).atHour(0).inTimezone(TZ).create();
  dailyDraw();
}

// 某人某月的出勤異常：系統判定（未找代班、臨時取消）＋組長／管理員標註
function anomalies_(st, id, month) {
  if (id === 'admin') return [];
  var p = parseId_(id), today = today_(), out = [], seen = {};
  var add = function (date, type, note) {
    if (seen[date + type]) return;
    seen[date + type] = true;
    out.push({ date: date, type: type, note: note || '' });
  };
  st.notes.forEach(function (n) { if (n.id === id && n.date.slice(0, 7) === month) add(n.date, n.type, n.text); });
  var days = st.months[month] && st.months[month][p.group] || {};
  Object.keys(days).forEach(function (d) {
    var date = month + '-' + pad2_(+d), rec = days[d], opp = OPP[p.shift];
    var place = findPlace_(rosterOn_(st, date), p.name);
    if (!place || place.group !== p.group) return;
    if (date < st.since || date >= today || dutyOf_(st, month, +d, place.shift) !== place.shift) return;
    if (!(rec.leave && (rec.leave[place.shift] || []).indexOf(p.name) >= 0)) return;
    if (marked_(rec, 'late', p.shift, p.name) || marked_(rec, 'lost', p.shift, p.name)) return;
    var oppThen = OPP[place.shift];
    var cov = rec.cover && rec.cover[oppThen] || {};
    // 有人代、代班者抽籤落選、或已有正取者尚未指定對象，都不算請假者的異常
    var excused = otList_(st, month, p.group, +d, oppThen).some(function (n) {
      return own_(cov, n) === p.name || (confirmed_(rec, oppThen, n) && !own_(cov, n));
    });
    if (!excused) add(date, 'uncovered');
  });
  return out.sort(function (a, b) { return a.date < b.date ? -1 : 1; });
}
// 權重 = max(下限, 100% − Σ 次數 × 扣分)，依開獎日的「上個月」
function weight_(st, id, drawDay) {
  var cut = anomalies_(st, id, monthAdd_(drawDay.slice(0, 7), -1)).reduce(function (sum, a) { return sum + (st.penalty[a.type] || 0); }, 0);
  return Math.max(st.floor, 100 - cut) / 100;
}

/* ---------- 出勤標註 ---------- */

function v2Note_(st, user, req) {
  var v = req.value || {};
  if (req.cmd === 'del') {
    var i = st.notes.map(function (n) { return n.nid; }).indexOf(v.nid);
    if (i < 0) return fail_('NOT_FOUND', '找不到這筆標註');
    var n = st.notes[i];
    if (user.role !== 'admin' && n.by !== user.name) return fail_('FORBIDDEN', '只能刪除自己標註的紀錄');
    st.notes.splice(i, 1);
  } else {
    var id = String(v.id || ''), date = String(v.date || ''), text = String(v.text || '').trim().slice(0, 100);
    if (id === 'admin' || !exists_(st, id)) return fail_('NOT_FOUND', '找不到這位組員');
    if (user.role !== 'admin' && (id === user.id || shifts2_(user).indexOf(parseId_(id).shift) < 0)) return fail_('FORBIDDEN', '只能標註本班與對班的組員（不含自己）');
    if (parseDate_(date) === null || date > today_()) return fail_('BAD_REQUEST', '只能事後標註（今天或之前）');
    if (NOTE_TYPES.indexOf(v.type) < 0) return fail_('BAD_REQUEST', '類型錯誤');
    if (v.type === 'other' && !text) return fail_('BAD_REQUEST', '其他原因請填寫說明');
    if (st.notes.some(function (x) { return x.id === id && x.date === date && x.type === v.type; })) return fail_('BAD_REQUEST', '這一天已有相同類型的標註');
    st.notes.push({ nid: Utilities.getUuid(), id: id, date: date, type: v.type, text: text, by: user.name, at: nowStamp_() });
    // 保留一年即可
    var old = addDays_(today_(), -370);
    st.notes = st.notes.filter(function (x) { return x.date >= old; });
  }
  st.version++; st.dirty = true;
  return v2Data_(st, user);
}

/* ---------- 請假／加班／代班（逐筆合併，不整包覆蓋） ---------- */

function v2Ops_(st, user, ops) {
  if (!Array.isArray(ops) || ops.length > 200) return fail_('BAD_REQUEST', 'ops 格式錯誤');
  var notices = [], conflicts = [];
  ops.forEach(function (op) {
    var msg = v2Apply_(st, user, op || {}, notices);
    if (msg) conflicts.push(msg);
  });
  settle_(st); // 取消後立刻遞補
  var out = v2Data_(st, user);
  out.notices = notices;
  out.conflicts = conflicts;
  return out;
}

function v2Apply_(st, user, op, notices) {
  var g = op.g, s = op.s, name = String(op.name), mk = String(op.mk), d = Number(op.d);
  if (GROUPS.indexOf(g) < 0 || SHIFTS.indexOf(s) < 0 || !/^20\d\d-(0[1-9]|1[0-2])$/.test(mk) || !(d >= 1 && d <= daysInMonth_(mk) && d === Math.floor(d))) return '資料格式錯誤';
  var self = user.role !== 'admin' && user.group === g && user.shift === s && user.name === name;
  if (!self && user.role !== 'admin' && !(user.role === 'leader' && shifts2_(user).indexOf(s) >= 0)) return user.role === 'leader' ? '只能幫本班與對班組員排班' : '只能修改自己的紀錄';
  var iso0 = mk + '-' + pad2_(d);
  if (closedDay_(iso0) && user.role === 'member') return (+mk.slice(5)) + '/' + d + ' 今天與過去的請假、加班、代班紀錄不可修改';
  if (closedDay_(iso0) && user.role === 'leader' && shifts2_(user).indexOf(s) < 0) return '只能幫本班與對班組員排班';
  if ((rosterOn_(st, iso0)[g][s] || []).indexOf(name) < 0) return name + ' 已不在名單中';
  var tag = (+mk.slice(5)) + '/' + d + ' ';
  var base = op.base || {}, want = { leave: !!op.leave, ot: !!op.ot, cover: String(op.cover || '') };
  var opp = OPP[s], duty = dutyOf_(st, mk, d, s), r = rec_(st, mk, g, d);
  var keep = clone_(r), ver = st.version, keepNotes = st.notes.slice();
  var beforeDay = JSON.stringify({ leave: r.leave || {}, ot: r.ot || {}, cover: r.cover || {}, draw: r.draw || {} });
  var iso = mk + '-' + pad2_(d), isLocked = locked_(st, iso), drawn = iso <= st.drawnTo;
  if (drawn) {
    SHIFTS.forEach(function (x) { ensureDraw_(st, mk, g, d, x); });
    var draws = r.draw || (r.draw = {});
    if (!draws[s]) draws[s] = { cap: st.caps[g][s], at: nowStamp_(), order: [], win: [] };
  }
  var abort = function (msg) { st.months[mk][g][String(d)] = keep; st.version = ver; st.notes = keepNotes; return tag + msg; };
  var have = { leave: arr_(r.leave, s).indexOf(name) >= 0, ot: arr_(r.ot, s).indexOf(name) >= 0, cover: own_(covers_(r, s), name) || '' };
  var beforeText = (have.leave ? '請假' : '未請假') + '、' + (have.ot ? '加班' : '未加班') + '、代班 ' + (have.cover || '無');
  var changed = function (k) { return want[k] !== (k === 'cover' ? String(base[k] || '') : !!base[k]) && want[k] !== have[k]; };
  var clash = ['leave', 'ot', 'cover'].some(function (k) { return changed(k) && have[k] !== (k === 'cover' ? String(base[k] || '') : !!base[k]); });
  if (clash) return tag + '這筆紀錄已在其他裝置修改，已保留雲端版本';
  if (isLocked && user.role === 'member' && (changed('leave') || changed('ot') || changed('cover'))) {
    // 鎖定後組員只能撤回自己的候補
    if (!(changed('ot') && !want.ot && !changed('leave') && have.ot && !confirmed_(r, s, name))) return abort('班表已鎖定（前 ' + st.lockDays + ' 天內），請洽組長調整');
  }
  var did = [];
  var target = have.ot ? own_(covers_(r, s), name) : '';
  if (changed('leave')) {
    did.push(want.leave ? '請假' : '取消請假');
    mark_(r, 'late', s, name, want.leave && isLocked && !self);
    if (want.leave) {
      if (duty !== s) return abort('不是當班日，無法請假');
      r.leave[s].push(name);
      if (isLocked) assignCovers_(st, mk, g, d, opp);
    } else {
      var cm = covers_(r, opp);
      var coverer = Object.keys(cm).filter(function (o) { return cm[o] === name && arr_(r.ot, opp).indexOf(o) >= 0; })[0];
      r.leave[s].splice(r.leave[s].indexOf(name), 1);
      var left = r.leave[s].filter(function (n) { return rosterOn_(st, iso)[g][s].indexOf(n) >= 0; });
      if (!left.length) r.cover[opp] = {};
      else if (coverer) {
        var taken = left.filter(function (l) { return arr_(r.ot, opp).some(function (o) { return o !== coverer && cm[o] === l; }); });
        if (taken.length < left.length) delete cm[coverer]; else cm[coverer] = EXTRA;
      }
      if (isLocked && left.length) assignCovers_(st, mk, g, d, opp); // 鎖定後組員無法自行改選
    }
    st.version++; st.dirty = true;
  }
  var cov = covers_(r, s);
  // 對班目前的請假者中，尚未被其他加班者代班的人
  var open = function () {
    return arr_(r.leave, opp).filter(function (l) {
      return rosterOn_(st, iso)[g][opp].indexOf(l) >= 0 && !r.ot[s].some(function (o) { return o !== name && cov[o] === l && confirmed_(r, s, o); });
    });
  };
  // 開獎後正取者自行撤掉指定的代班（取消加班或改成不代任何人）→ 臨時取消代班
  var dropCover = function () {
    if (!drawn || !target || target === EXTRA || !confirmed_(keep, s, name)) return;
    mark_(r, 'lost', opp, target, true); // 不算請假者沒找代班
    if (iso >= today_() && self && !marked_(keep, 'autoc', s, name)) {
      var id = accountId_(g, s, name);
      if (!st.notes.some(function (n) { return n.id === id && n.date === iso && n.type === 'cancel'; })) {
        st.notes.push({ nid: Utilities.getUuid(), id: id, date: iso, type: 'cancel', text: '開獎後取消代班（代 ' + target + '）', by: '系統', at: nowStamp_(), auto: true });
      }
    }
  };
  if (changed('ot') && !want.ot) {
    if (drawn && target && target !== EXTRA) mark_(r, 'lost', opp, target, true); // 候補撤回也一併免責
    dropCover();
    did.push('取消加班');
    r.ot[s].splice(r.ot[s].indexOf(name), 1);
    delete cov[name];
    st.version++; st.dirty = true;
  } else if (changed('ot')) {
    if (duty !== opp) return abort('是本班當班日，無法登記加班');
    var rule = otRule_(st, mk, g, s, name, d);
    if (rule) return abort((self ? '' : name + '：') + rule);
    if (user.role === 'leader' && isLocked) { // 鎖定後組長仍受上限限制
      var dr = r.draw && r.draw[s], cap = dr ? Math.max(dr.cap, st.caps[g][s]) : st.caps[g][s];
      if ((dr ? dr.win.length : otList_(st, mk, g, d, s).length) >= cap) return abort('已達加班上限 ' + cap + ' 人，鎖定後不可超過');
    }
    did.push('登記加班');
    var free = open(), pick = want.cover;
    if (free.indexOf(pick) < 0) {
      if (free.length >= 2) return abort('代班對象已變動，加班尚未登記，請重新選擇代替誰');
      var next = free.length ? free[0] : (arr_(r.leave, opp).length ? EXTRA : '');
      if (next !== pick) notices.push(tag + (free.length ? '你代替 ' + free[0] + ' 加班' : next ? '請假者皆已有代班，記為補人力' : '純加班'));
      pick = next;
    }
    r.ot[s].push(name);
    if (pick) cov[name] = pick; else delete cov[name];
    mark_(r, 'autoc', s, name, false);
    // 取消後又登記回來 → 撤銷系統記的臨時取消
    if (pick && pick !== EXTRA) st.notes = st.notes.filter(function (n) { return !(n.auto && n.date === iso && n.id === accountId_(g, s, name)); });
    st.version++; st.dirty = true;
  } else if (changed('cover') && r.ot[s].indexOf(name) >= 0) {
    if (want.cover && want.cover !== EXTRA && open().indexOf(want.cover) < 0) return abort('這位請假者已有人代班或已銷假，請重新選擇');
    if (!want.cover || want.cover === EXTRA) dropCover();
    else if (drawn && target && target !== EXTRA && want.cover !== target) mark_(r, 'lost', opp, target, true); // 改代別人：原請假者免責
    if (want.cover) cov[name] = want.cover; else delete cov[name];
    mark_(r, 'autoc', s, name, false);
    did.push('變更代班對象');
    st.version++; st.dirty = true;
  }
  if (drawn) fill_(st, mk, g, d, s);
  if (did.length && (closedDay_(iso) || (isLocked && !self))) {
    var afterHave = { leave: arr_(r.leave, s).indexOf(name) >= 0, ot: arr_(r.ot, s).indexOf(name) >= 0, cover: own_(covers_(r, s), name) || '' };
    var afterText = (afterHave.leave ? '請假' : '未請假') + '、' + (afterHave.ot ? '加班' : '未加班') + '、代班 ' + (afterHave.cover || '無');
    var afterDay = JSON.stringify({ leave: r.leave || {}, ot: r.ot || {}, cover: r.cover || {}, draw: r.draw || {} });
    st.log = st.log || [];
    st.log.push({ at: nowStamp_(), by: user.name, date: iso, group: g, shift: s, text: name + ' ' + did.join('、') + '；改前 ' + beforeText + '；改後 ' + afterText + (beforeDay === afterDay ? '' : '；連帶改前 ' + beforeDay + '；連帶改後 ' + afterDay) });
    st.log = st.log.slice(-LOG_KEEP);
  }
  if (changed('ot') && want.ot && !confirmed_(r, s, name)) notices.push(tag + '名額已滿，列為候補');
  else if (changed('ot') && want.ot && !drawn && otList_(st, mk, g, d, s).length > st.caps[g][s]) notices.push(tag + '超過上限，待抽籤');
  return '';
}

/* ---------- 工時與出勤上限（勞基法＋公司規定；前端同一套算法） ---------- */

var LAW = { dutyH: 10, otH: 12, streak: 6, rest14: 4, weekH: 54, monthH: 54, quarterH: 138, rollH: 110 };

// work(n)：第 n 天（自 1970-01-01）0 未出勤／1 當班（請假照算）／2 非當班出勤。回傳「day 加上非當班出勤」違反的第一條。
function lawRule_(work, day) {
  var memo = {};
  var at = function (x) { return x === day ? 2 : x in memo ? memo[x] : (memo[x] = work(x)); };
  var count = function (a, b, kind) { var n = 0; for (var x = a; x <= b; x++) if (at(x) === kind) n++; return n; };
  var md = function (x) { var t = new Date(x * 864e5); return (t.getUTCMonth() + 1) + '/' + t.getUTCDate(); };
  var span = function (a, b) { return md(a) + '～' + md(b); };
  var a = day, b = day, x, h;
  while (day - a < 60 && at(a - 1)) a--;
  while (b - day < 60 && at(b + 1)) b++;
  if (b - a + 1 > LAW.streak) return '每 7 天至少休 1 天（不得連續上班 ' + (LAW.streak + 1) + ' 天）：' + span(a, b) + ' 會連上 ' + (b - a + 1) + ' 天（請假的當班日也算）';
  for (x = day - 13; x <= day; x++) { // 二週變形：每 2 週（滾動 14 天）至少休 4 天
    h = count(x, x + 13, 0);
    if (h < LAW.rest14) return '每 2 週至少休 ' + LAW.rest14 + ' 天：' + span(x, x + 13) + ' 這 14 天只休 ' + h + ' 天（請假的當班日也算出勤）';
  }
  x = day - (day + 3) % 7; // 週一
  h = count(x, x + 6, 1) * LAW.dutyH + count(x, x + 6, 2) * LAW.otH;
  if (h > LAW.weekH) return '週總工時上限 ' + LAW.weekH + ' 小時（公司規定）：' + span(x, x + 6) + ' 會達 ' + h + ' 小時';
  var now = new Date(day * 864e5), y = now.getUTCFullYear(), m = now.getUTCMonth();
  var over = function (from, len, limit, label) {
    var first = Date.UTC(y, from, 1) / 864e5, last = Date.UTC(y, from + len, 1) / 864e5 - 1;
    var ot = count(first, last, 2), hours = ot * LAW.otH; // 當班日不算加班
    return hours > limit ? label + '加班上限 ' + limit + ' 小時：' + (new Date(first * 864e5).getUTCMonth() + 1) + (len > 1 ? '～' + (new Date(last * 864e5).getUTCMonth() + 1) : '') +
      ' 月會達 ' + hours + ' 小時（非當班出勤 ' + ot + ' 天×' + LAW.otH + '，當班日不算加班）' : '';
  };
  var msg = over(m, 1, LAW.monthH, '每月') || over(m - 2, 3, LAW.quarterH, '連續 3 個月') || over(m - 1, 3, LAW.quarterH, '連續 3 個月') || over(m, 3, LAW.quarterH, '連續 3 個月');
  if (msg) return msg;
  for (x = day - 29; x <= day; x++) {
    h = count(x, x + 29, 2) * LAW.otH;
    if (h > LAW.rollH) return '連續 30 天加班上限 ' + LAW.rollH + ' 小時（公司規定）：' + span(x, x + 29) + ' 會達 ' + h + ' 小時';
  }
  return '';
}

// firm（開獎／遞補）只算已中籤；登記時另計尚未開獎但未超額的登記。候補、待抽籤不算。
function workOf_(st, g, s, name, firm) {
  return function (x) {
    var iso = new Date(x * 864e5).toISOString().slice(0, 10), mk = iso.slice(0, 7), d = +iso.slice(8);
    if (dutyOf_(st, mk, d, s) === s) return 1;
    var r = st.months[mk] && st.months[mk][g] && st.months[mk][g][String(d)];
    if (!r || !confirmed_(r, s, name)) return 0;
    if (iso > st.drawnTo && (firm || otList_(st, mk, g, d, s).length > st.caps[g][s])) return 0;
    return 2;
  };
}

// 依籤序遞補到名額滿；不合規者跳過（記下原因），換下一位。
function pick_(st, mk, g, d, s, dr) {
  var added = false;
  dr.order.forEach(function (n) {
    if (dr.win.length >= dr.cap || dr.win.indexOf(n) >= 0) return;
    var why = otRule_(st, mk, g, s, n, d, true);
    if (why) (dr.skip || (dr.skip = {}))[n] = why;
    else { dr.win.push(n); added = true; if (dr.skip) delete dr.skip[n]; }
  });
  return added;
}

// 每月加班上限 7 天；第 6 天須含 1 天週末、第 7 天須含 2 天週末；再套用工時與出勤上限。
function otRule_(st, mk, g, s, name, adding, firm) {
  var days = st.months[mk] && st.months[mk][g] || {}, work = workOf_(st, g, s, name, firm);
  var list = Object.keys(days).filter(function (d) { return Number(d) !== adding && work(parseDate_(mk + '-' + pad2_(+d)) / 864e5) === 2; }).map(Number);
  list.push(adding);
  var wknd = list.filter(function (d) { var w = new Date(parseDate_(mk + '-' + pad2_(d))).getUTCDay(); return w === 0 || w === 6; }).length;
  if (list.length > 7) return '超過每月加班 7 天上限';
  if (list.length === 6 && wknd < 1) return '第 6 天加班須包含至少 1 天週末';
  if (list.length === 7 && wknd < 2) return '第 7 天加班須包含至少 2 天週末';
  return lawRule_(work, parseDate_(mk + '-' + pad2_(adding)) / 864e5);
}

/* ---------- 生效日之後的請假／加班紀錄 ---------- */

function eachDayFrom_(st, from, fn) {
  Object.keys(st.months || {}).forEach(function (mk) {
    GROUPS.forEach(function (g) {
      Object.keys((st.months[mk] && st.months[mk][g]) || {}).forEach(function (d) {
        var iso = mk + '-' + pad2_(+d);
        if (iso >= from) fn(mk, g, +d, iso, st.months[mk][g][d]);
      });
    });
  });
}

function clearLegacyPeopleRecords_(st, from, names, by) {
  var want = {};
  (names || []).forEach(function (n) { if (n) want[norm_(n)] = n; });
  Object.keys(st.months || {}).forEach(function (mk) {
    var month = st.months[mk];
    if (!month || !month.shifts) return;
    DNS.forEach(function (dn) {
      GROUPS.forEach(function (g) {
        var cell = month.shifts[dn] && month.shifts[dn][g];
        if (!cell) return;
        Object.keys(cell.leaves || {}).forEach(function (d) {
          var iso = mk + '-' + pad2_(+d);
          if (iso < from || iso <= today_()) return;
          cell.leaves[d] = (cell.leaves[d] || []).filter(function (p) {
            if (want[norm_(p.leave)]) {
              st.auditLog = st.auditLog || [];
              st.auditLog.push({ id: Utilities.getUuid(), timestamp: nowStamp_(), operator: by || '第一版', action: '清空', month: mk, shift: DN_LABEL[dn], group: g, date: iso, detail: '清空 ' + p.leave + ' 的請假' });
              if (p.sub) st.auditLog.push({ id: Utilities.getUuid(), timestamp: nowStamp_(), operator: by || '第一版', action: '清空', month: mk, shift: DN_LABEL[dn], group: g, date: iso, detail: '解除代班 ' + p.sub });
              return false;
            }
            if (p.sub && want[norm_(p.sub)]) {
              st.auditLog = st.auditLog || [];
              st.auditLog.push({ id: Utilities.getUuid(), timestamp: nowStamp_(), operator: by || '第一版', action: '清空', month: mk, shift: DN_LABEL[dn], group: g, date: iso, detail: '解除代班 ' + p.sub });
              p.sub = '';
            }
            return true;
          });
          if (!cell.leaves[d].length) delete cell.leaves[d];
        });
        Object.keys(cell.overtime || {}).forEach(function (d) {
          var iso = mk + '-' + pad2_(+d);
          if (iso < from || iso <= today_()) return;
          cell.overtime[d] = (cell.overtime[d] || []).filter(function (n) {
            if (!want[norm_(n)]) return true;
            st.auditLog = st.auditLog || [];
            st.auditLog.push({ id: Utilities.getUuid(), timestamp: nowStamp_(), operator: by || '第一版', action: '清空', month: mk, shift: DN_LABEL[dn], group: g, date: iso, detail: '清空 ' + n + ' 的加班' });
            return false;
          });
          if (!cell.overtime[d].length) delete cell.overtime[d];
        });
      });
    });
  });
}

function mergeFutureMonths_(kept, incoming, from) {
  var out = clone_(kept || {});
  Object.keys(incoming || {}).forEach(function (mk) {
    if (!/^\d{4}-\d{2}$/.test(mk) || !incoming[mk] || typeof incoming[mk] !== 'object') return;
    GROUPS.forEach(function (g) {
      Object.keys(incoming[mk][g] || {}).forEach(function (d) {
        var iso = mk + '-' + pad2_(+d);
        if (iso < from) return;
        if (!out[mk]) out[mk] = {};
        if (!out[mk][g]) out[mk][g] = {};
        out[mk][g][d] = incoming[mk][g][d];
      });
    });
  });
  return out;
}

/* ---------- 管理員 ---------- */

function v2Admin_(st, user, req) {
  ensureHistory_(st);
  var c = String(req.cmd), v = req.value || {}, by = user && user.name || '管理員';
  if (c === 'leader') {
    if (SHIFTS.indexOf(v.shift) < 0) return fail_('BAD_REQUEST', '班別錯誤');
    if (v.id && !(exists_(st, v.id) && parseId_(v.id).shift === v.shift)) return fail_('BAD_REQUEST', '組長必須是該班別的組員');
    st.leaders[v.shift] = v.id || '';
  } else if (c === 'resetPin') {
    if (v.id === 'admin') return fail_('BAD_REQUEST', '管理員密碼請用 issueAdminCode 重設');
    delete st.auth[v.id];
  } else if (c === 'add') {
    var addFrom = futureFrom_(v); if (addFrom.err) return addFrom.err;
    var nm = cleanName_(v.name);
    if (!nm || nm.indexOf('|') >= 0 || isAdminName_(nm) || nm === EXTRA || nm in {}) return fail_('BAD_REQUEST', '姓名無法使用');
    if (GROUPS.indexOf(v.group) < 0 || SHIFTS.indexOf(v.shift) < 0) return fail_('BAD_REQUEST', '組別或班別錯誤');
    if (findPlace_(rosterOn_(st, addFrom.from), nm)) return fail_('BAD_REQUEST', '名單已有此人');
    st.rosterEvents.push(makeEvent_(st, addFrom.from, 'add', { name: nm, group: v.group, shift: v.shift }, by));
    commitEvents_(st);
  } else if (c === 'remove') {
    var rmFrom = futureFrom_(v); if (rmFrom.err) return rmFrom.err;
    if (v.id === 'admin' || !v.id) return fail_('NOT_FOUND', '找不到這位組員');
    var p = parseId_(v.id);
    if (!findPlace_(rosterOn_(st, rmFrom.from), p.name) && !exists_(st, v.id)) return fail_('NOT_FOUND', '找不到這位組員');
    var rmEv = makeEvent_(st, rmFrom.from, 'remove', { name: p.name }, by);
    st.rosterEvents.push(rmEv);
    commitEvents_(st);
    clearPeopleRecords_(st, rmFrom.from, [p.name], '', by);
  } else if (c === 'move') {
    var mvFrom = futureFrom_(v); if (mvFrom.err) return mvFrom.err;
    if (v.id === 'admin' || !v.id) return fail_('NOT_FOUND', '找不到這位組員');
    if (GROUPS.indexOf(v.group) < 0 || SHIFTS.indexOf(v.shift) < 0) return fail_('BAD_REQUEST', '組別或班別錯誤');
    var mp = parseId_(v.id);
    var here = findPlace_(rosterOn_(st, mvFrom.from), mp.name);
    if (!here) return fail_('NOT_FOUND', '找不到這位組員');
    if (here.group === v.group && here.shift === v.shift) return fail_('BAD_REQUEST', '組別與班別沒有變更');
    if ((rosterOn_(st, mvFrom.from)[v.group][v.shift] || []).indexOf(mp.name) >= 0) return fail_('BAD_REQUEST', '目標班別已有同名人員');
    var mvEv = makeEvent_(st, mvFrom.from, 'move', { name: mp.name, group: v.group, shift: v.shift, fromGroup: here.group, fromShift: here.shift }, by);
    st.rosterEvents.push(mvEv);
    commitEvents_(st);
    clearPeopleRecords_(st, mvFrom.from, [mp.name], '', by);
  } else if (c === 'dnSwap') {
    if (v.group) return fail_('BAD_REQUEST', '請重新整理頁面後改用全體日夜切換');
    if (v.all !== true) return fail_('BAD_REQUEST', '請重新整理頁面後改用全體日夜切換');
    var swFrom = futureFrom_(v); if (swFrom.err) return swFrom.err;
    var swEv = makeEvent_(st, swFrom.from, 'swap', { all: true, group: '全體' }, by);
    st.rosterEvents.push(swEv);
    commitEvents_(st);
    clearPeopleRecords_(st, swFrom.from, swapAffectedNames_(st, swFrom.from, ''), '', by);
  } else if (c === 'updateEvent' || c === 'cancelEvent') {
    var ev = findEvent_(st, v.id);
    if (!ev) return fail_('NOT_FOUND', '找不到這筆異動');
    if (ev.from <= today_()) return fail_('BAD_REQUEST', '只能修改或取消尚未生效的異動');
    if (c === 'cancelEvent') {
      st.rosterEvents = st.rosterEvents.filter(function (e) { return e.id !== ev.id; });
      commitEvents_(st);
    } else {
      var nextFrom = futureFrom_({ from: v.from || ev.from }); if (nextFrom.err) return nextFrom.err;
      if (v.group && GROUPS.indexOf(v.group) < 0) return fail_('BAD_REQUEST', '組別或班別錯誤');
      if (v.shift && SHIFTS.indexOf(v.shift) < 0) return fail_('BAD_REQUEST', '組別或班別錯誤');
      var contentChanged = (v.group && v.group !== ev.payload.group) || (v.shift && v.shift !== ev.payload.shift) || (v.name && cleanName_(v.name) !== ev.payload.name) || (v.anchor && String(v.anchor) !== String(ev.payload.anchor));
      if (nextFrom.from !== ev.from && contentChanged) return fail_('BAD_REQUEST', '一次只能改日期或只能改內容');
      var earlier = nextFrom.from < ev.from;
      var oldFrom = ev.from;
      var swapPayload = ev.payload;
      st.rosterEvents = st.rosterEvents.filter(function (e) { return e.id !== ev.id; });
      if (v.group) ev.payload.group = v.group;
      if (v.shift) ev.payload.shift = v.shift;
      if (v.name) ev.payload.name = cleanName_(v.name);
      if (v.anchor) ev.payload.anchor = String(v.anchor);
      ev.from = nextFrom.from;
      st.rosterEvents.push(ev);
      commitEvents_(st);
      var clearNames = ev.type === 'swap' ? swapNames_(st, nextFrom.from, swapPayload)
        : (ev.type === 'move' || ev.type === 'remove') ? [ev.payload.name] : [];
      if (earlier && clearNames.length) clearPeopleRecords_(st, nextFrom.from, clearNames, oldFrom, by);
    }
  } else if (c === 'settings') {
    if (parseDate_(v.anchor) !== null && String(v.anchor) !== String(st.anchor)) {
      var anFrom = futureFrom_(v); if (anFrom.err) return anFrom.err;
      st.rosterEvents.push(makeEvent_(st, anFrom.from, 'anchor', { anchor: String(v.anchor) }, by));
      commitEvents_(st);
    }
    GROUPS.forEach(function (g) { var n = Math.floor(Number(v.baselines && v.baselines[g])); if (n >= 1 && n <= 999) st.baselines[g] = n; });
    var int = function (x, lo, hi, keep) { var n = Number(x); return x !== '' && x !== null && x !== undefined && n === Math.floor(n) && n >= lo && n <= hi ? n : keep; };
    GROUPS.forEach(function (g) { SHIFTS.forEach(function (s) { st.caps[g][s] = int(v.caps && v.caps[g] && v.caps[g][s], 0, 99, st.caps[g][s]); }); });
    st.lockDays = int(v.lockDays, 0, 60, st.lockDays);
    Object.keys(PENALTY_DEFAULTS).forEach(function (k) { st.penalty[k] = int(v.penalty && v.penalty[k], 0, 100, st.penalty[k]); });
    st.floor = int(v.floor, 1, 100, st.floor);
  } else if (c === 'invite') {
    st.invite = String(v.code || '').trim().slice(0, 20);
  } else if (c === 'import') {
    if (!v.roster || !v.months || typeof v.months !== 'object') return fail_('BAD_REQUEST', '備份格式錯誤');
    var imFrom = futureFrom_(v); if (imFrom.err) return imFrom.err;
    var keptMonths = st.months;
    st.months = mergeFutureMonths_(keptMonths, v.months, imFrom.from);
    st.rosterEvents = (st.rosterEvents || []).filter(function (e) { return e.from < imFrom.from; });
    st.rosterEvents.push(makeEvent_(st, imFrom.from, 'replace', { roster: sanitizeRoster_(v.roster), anchor: parseDate_(v.anchor) !== null ? String(v.anchor) : anchorOn_(st, imFrom.from) }, by));
    commitEvents_(st);
    SHIFTS.forEach(function (s) { if (st.leaders[s] && !exists_(st, st.leaders[s])) st.leaders[s] = ''; });
  } else return fail_('UNKNOWN_ACTION', '不支援的指令');
  st.version++; st.dirty = true;
  settle_(st);
  return v2Data_(st, user);
}
