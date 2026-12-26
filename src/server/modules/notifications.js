/* ===== MODULE: NOTIFICATIONS & DAILY DIGEST TRIGGER ===== */


/* ============================================================================
 * HỆ THỐNG THÔNG BÁO & CẢNH BÁO TỰ ĐỘNG (NOTIFICATION ENGINE)
 * ============================================================================ */

var NOTIF_SETTINGS_PROP_KEY_ = "NOTIF_SETTINGS_V1";
var NOTIF_READ_PROP_PREFIX_ = "NOTIF_READ|";
var NOTIF_DISMISSED_PROP_PREFIX_ = "NOTIF_DISMISS|";
var NOTIF_DIGEST_HANDLER_ = "runDailyNotificationDigestTrigger";

var NOTIF_SYSTEM_RETENTION_DAYS_ = 30;

var NOTIF_DEFAULT_SETTINGS_ = {
  account_expiry: { enabled: true, warn_days: 30, urgent_days: 7, max_overdue_days: 90 },
  tax_monthly: { enabled: true, warn_days: 10, urgent_days: 3, max_overdue_days: 7 },
  tax_quarterly: { enabled: true, warn_days: 15, urgent_days: 5, max_overdue_days: 7 },
  tax_annual: { enabled: true, warn_days: 30, urgent_days: 7, max_overdue_days: 15 },
  contract_expiry: { enabled: true, warn_days: 30, urgent_days: 7, max_overdue_days: 90 },
  debt_overdue: { enabled: true, warn_days: 30, urgent_days: 60 },
  pending_payout: { enabled: true, urgent_days: 15 },
  task_event: { enabled: true, warn_days: 3, urgent_days: 1, max_overdue_days: 30, auto_hide_read_days: 14 },
  system: { retention_days: 30 },
  email_digest: { enabled: false, send_hour: 7, include_upcoming: false, admin_receive_all: true }
};

function notifUserId_(user) {
  if (!user) return "";
  return String(user.user_id || user.id || user.username || "").trim();
}

function notifNum_(v, defVal) {
  if (v === "" || v === null || v === undefined) return defVal;
  var n = Number(v);
  return isNaN(n) ? defVal : n;
}

function notifUtf8ByteLen_(s) {
  var str = String(s || "");
  var bytes = 0;
  for (var i = 0; i < str.length; i++) {
    var c = str.charCodeAt(i);
    if (c < 0x80) bytes += 1;
    else if (c < 0x800) bytes += 2;
    else if (c >= 0xd800 && c <= 0xdbff && i + 1 < str.length) {
      bytes += 4;
      i++;
    } else {
      bytes += 3;
    }
  }
  return bytes;
}

function notifDateTimeMs_(v) {
  if (!v) return 0;
  if (v instanceof Date) return isNaN(v.getTime()) ? 0 : v.getTime();
  var s = String(v).trim();
  if (!s) return 0;
  var mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T\s](\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (mIso) {
    return new Date(
      Number(mIso[1]),
      Number(mIso[2]) - 1,
      Number(mIso[3]),
      Number(mIso[4] || 0),
      Number(mIso[5] || 0),
      Number(mIso[6] || 0)
    ).getTime();
  }
  var mDmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (mDmy) {
    return new Date(
      Number(mDmy[3]),
      Number(mDmy[2]) - 1,
      Number(mDmy[1]),
      Number(mDmy[4] || 0),
      Number(mDmy[5] || 0),
      Number(mDmy[6] || 0)
    ).getTime();
  }
  var parsed = Date.parse(s);
  return isNaN(parsed) ? 0 : parsed;
}

function canViewDebtNotifs_(user) {
  if (!user) return false;
  if (String(user.role_code || "").trim().toUpperCase() === "ADMIN") return true;
  return hasPerm_(user, "cong_no", "view") || hasPerm_(user, "thu_no", "view");
}

function canViewCustomerNotifs_(user) {
  if (!user) return false;
  if (String(user.role_code || "").trim().toUpperCase() === "ADMIN") return true;
  return hasPerm_(user, "khach_hang", "view");
}

function notifCloneDefaults_() {
  return JSON.parse(JSON.stringify(NOTIF_DEFAULT_SETTINGS_));
}

function notifClampInt_(v, defVal, minVal, maxVal) {
  var n = parseInt(v, 10);
  if (isNaN(n)) n = defVal;
  if (minVal != null && n < minVal) n = minVal;
  if (maxVal != null && n > maxVal) n = maxVal;
  return n;
}

function getNotificationSettings_() {
  var out = notifCloneDefaults_();
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(NOTIF_SETTINGS_PROP_KEY_);
    if (!raw) return out;
    var saved = JSON.parse(raw);
    if (!saved || typeof saved !== "object") return out;
    Object.keys(out).forEach(function (k) {
      if (saved[k] && typeof saved[k] === "object") {
        Object.keys(out[k]).forEach(function (subK) {
          if (saved[k][subK] !== undefined && saved[k][subK] !== null) {
            if (typeof out[k][subK] === "boolean") out[k][subK] = !!saved[k][subK];
            else if (typeof out[k][subK] === "number") out[k][subK] = notifClampInt_(saved[k][subK], out[k][subK], 0, 365);
            else out[k][subK] = saved[k][subK];
          }
        });
      }
    });
    if (out.email_digest) {
      out.email_digest.send_hour = notifClampInt_(out.email_digest.send_hour, 7, 5, 22);
    }
  } catch (e) {}
  return out;
}

function notifStartOfDay_(d) {
  var dt = d instanceof Date ? new Date(d.getTime()) : new Date();
  dt.setHours(0, 0, 0, 0);
  return dt;
}

function notifParseDate_(v) {
  if (!v) return null;
  if (v instanceof Date) {
    return isNaN(v.getTime()) ? null : notifStartOfDay_(v);
  }
  var s = String(v).trim();
  if (!s || s === "—" || s === "-") return null;
  if (s.indexOf("T") >= 0) s = s.split("T")[0];
  else if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}\s+/.test(s)) s = s.split(/\s+/)[0];
  var mIso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (mIso) {
    var d1 = new Date(Number(mIso[1]), Number(mIso[2]) - 1, Number(mIso[3]));
    return isNaN(d1.getTime()) ? null : notifStartOfDay_(d1);
  }
  var mDmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (mDmy) {
    var d2 = new Date(Number(mDmy[3]), Number(mDmy[2]) - 1, Number(mDmy[1]));
    return isNaN(d2.getTime()) ? null : notifStartOfDay_(d2);
  }
  var fallback = parseDmy_(s);
  return fallback ? notifStartOfDay_(fallback) : null;
}

function notifIsoDate_(d) {
  if (!d || !(d instanceof Date) || isNaN(d.getTime())) return "";
  return Utilities.formatDate(d, TZ_, "yyyy-MM-dd");
}

function notifFmtDmy_(d) {
  if (!d) return "";
  var dt = d instanceof Date ? d : notifParseDate_(d);
  if (!dt) return "";
  return Utilities.formatDate(dt, TZ_, "dd/MM/yyyy");
}

function notifFmtDateTime_(v) {
  if (!v) return "";
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ_, "dd/MM/yyyy HH:mm");
  }
  var s = String(v).trim();
  var mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})[T\s](\d{2}):(\d{2})/);
  if (mIso) return mIso[3] + "/" + mIso[2] + "/" + mIso[1] + " " + mIso[4] + ":" + mIso[5];
  return s;
}

function notifDaysDiff_(targetDate, baseDate) {
  var t = notifStartOfDay_(targetDate).getTime();
  var b = notifStartOfDay_(baseDate).getTime();
  return Math.round((t - b) / 86400000);
}

function notifShiftDayStartMs_(baseDate, offsetDays) {
  var d = notifStartOfDay_(baseDate);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + (Number(offsetDays) || 0), 0, 0, 0, 0).getTime();
}

function notifResolveDeadlineMeta_(baseKey, dueDate, diff, warnDays, nowMs) {
  var now = nowMs || Date.now();
  var isOverdue = diff < 0;
  var stateKey = isOverdue ? (baseKey + "|OVERDUE") : baseKey;
  var rawSentMs = isOverdue
    ? notifShiftDayStartMs_(dueDate, 1)
    : notifShiftDayStartMs_(dueDate, -notifNum_(warnDays, 0));
  return {
    state_key: stateKey,
    notif_phase: isOverdue ? "OVERDUE" : "REMINDER",
    sent_at_ms: Math.min(now, rawSentMs)
  };
}

function notifFmtMoney_(n) {
  var v = Math.round(Number(n) || 0);
  return v.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".") + " đ";
}

function notifGetReadStore_(userId) {
  var key = NOTIF_READ_PROP_PREFIX_ + String(userId || "").trim();
  if (!userId) return { ids: {}, mark_all_at: 0 };
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(key);
    if (!raw) return { ids: {}, mark_all_at: 0 };
    var parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object") return { ids: {}, mark_all_at: 0 };
    return {
      ids: (parsed.ids && typeof parsed.ids === "object") ? parsed.ids : {},
      mark_all_at: Number(parsed.mark_all_at) || 0
    };
  } catch (e) {
    return { ids: {}, mark_all_at: 0 };
  }
}

function notifSaveReadStore_(userId, store) {
  var uid = String(userId || "").trim();
  if (!uid) return { ok: false, error: "Không xác định được tài khoản người dùng" };
  var key = NOTIF_READ_PROP_PREFIX_ + uid;
  var idsObj = (store && store.ids && typeof store.ids === "object") ? store.ids : {};
  var entries = Object.keys(idsObj).map(function (k) { return [k, Number(idsObj[k]) || 0]; });
  entries.sort(function (a, b) { return b[1] - a[1]; });
  if (entries.length > 400) entries = entries.slice(0, 400);

  var buildJson_ = function (list) {
    var trimmed = {};
    list.forEach(function (pair) { trimmed[pair[0]] = pair[1]; });
    return JSON.stringify({ ids: trimmed, mark_all_at: Number(store && store.mark_all_at) || 0 });
  };

  var json = buildJson_(entries);
  var MAX_BYTES = 8000;
  while (notifUtf8ByteLen_(json) > MAX_BYTES && entries.length > 0) {
    var dropCount = entries.length > 20 ? Math.max(1, Math.ceil(entries.length * 0.15)) : 1;
    entries = entries.slice(0, Math.max(0, entries.length - dropCount));
    json = buildJson_(entries);
  }

  try {
    PropertiesService.getScriptProperties().setProperty(key, json);
    return { ok: true, count: entries.length, bytes: notifUtf8ByteLen_(json) };
  } catch (e) {
    console.warn("notifSaveReadStore_:", e);
    return { ok: false, error: "Không lưu được trạng thái đã đọc: " + (e && e.message ? e.message : String(e)) };
  }
}

function notifGetDismissedStore_(userId) {
  var key = NOTIF_DISMISSED_PROP_PREFIX_ + String(userId || "").trim();
  if (!userId) return { ids: {} };
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(key);
    if (!raw) return { ids: {} };
    var parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object") return { ids: {} };
    return { ids: (parsed.ids && typeof parsed.ids === "object") ? parsed.ids : {} };
  } catch (e) {
    return { ids: {} };
  }
}

function notifSaveDismissedStore_(userId, store) {
  var uid = String(userId || "").trim();
  if (!uid) return { ok: false, error: "Không xác định được tài khoản người dùng" };
  var key = NOTIF_DISMISSED_PROP_PREFIX_ + uid;
  var idsObj = (store && store.ids && typeof store.ids === "object") ? store.ids : {};
  var entries = Object.keys(idsObj).map(function (k) { return [k, Number(idsObj[k]) || 0]; });
  entries.sort(function (a, b) { return b[1] - a[1]; });
  if (entries.length > 400) entries = entries.slice(0, 400);
  var buildJson_ = function (list) {
    var trimmed = {};
    list.forEach(function (pair) { trimmed[pair[0]] = pair[1]; });
    return JSON.stringify({ ids: trimmed });
  };
  var json = buildJson_(entries);
  var MAX_BYTES = 8000;
  while (notifUtf8ByteLen_(json) > MAX_BYTES && entries.length > 0) {
    var dropCount = entries.length > 20 ? Math.max(1, Math.ceil(entries.length * 0.15)) : 1;
    entries = entries.slice(0, Math.max(0, entries.length - dropCount));
    json = buildJson_(entries);
  }
  try {
    PropertiesService.getScriptProperties().setProperty(key, json);
    return { ok: true, count: entries.length };
  } catch (e) {
    return { ok: false, error: "Không lưu được trạng thái xóa thông báo: " + (e && e.message ? e.message : String(e)) };
  }
}

function getNotifStateMap_() {
  var out = {};
  var rows = getSheetObjects_("DB_THONG_BAO_STATE", true) || [];
  rows.forEach(function (r) {
    var sk = String(r.state_key || "").trim();
    if (!sk) return;
    var rawSnooze = String(r.snooze_until || "").trim();
    var parsedSnooze = rawSnooze ? notifParseDate_(rawSnooze) : null;
    var snoozeIso = parsedSnooze ? notifIsoDate_(parsedSnooze) : rawSnooze;
    out[sk] = {
      id: String(r.id || "").trim(),
      state_key: sk,
      category: String(r.category || "").trim(),
      status: String(r.status || "ACTIVE").trim().toUpperCase(),
      snooze_until: snoozeIso,
      note: String(r.note || "").trim(),
      updated_by_id: String(r.updated_by_id || "").trim(),
      updated_by_name: String(r.updated_by_name || "").trim(),
      updated_at: notifFmtDateTime_(r.updated_at),
      updated_at_ms: notifDateTimeMs_(r.updated_at)
    };
  });
  return out;
}

function resolveStateStatus_(stObj, todayIso) {
  if (!stObj) return { state: "ACTIVE", stateObj: null };
  var st = String(stObj.status || "ACTIVE").toUpperCase();
  if (st === "SNOOZED") {
    var rawUntil = String(stObj.snooze_until || "").trim();
    var parsedUntil = rawUntil ? notifParseDate_(rawUntil) : null;
    var untilIso = parsedUntil ? notifIsoDate_(parsedUntil) : rawUntil;
    if (untilIso && untilIso > todayIso) {
      return { state: "SNOOZED", stateObj: stObj };
    }
    return { state: "ACTIVE", stateObj: stObj };
  }
  return { state: "ACTIVE", stateObj: stObj };
}

function notifSeverityRank_(sev) {
  var s = String(sev || "").toUpperCase();
  if (s === "OVERDUE") return 0;
  if (s === "URGENT") return 1;
  if (s === "UPCOMING") return 2;
  return 3;
}

/**
 * Cổng chuẩn để module Công việc (hoặc các phân hệ khác) đẩy thông báo vào DB_THONG_BAO.
 * Hỗ trợ dedup_key để cập nhật tại chỗ thay vì sinh dòng trùng.
 */
function pushNotification_(payload) {
  payload = payload || {};
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { error: "Hệ thống đang bận" };
  try {
    var t = readTable_("DB_THONG_BAO");
    var now = new Date();
    var actor = getCurrentActor_(payload.actor || "system");
    var dedupKey = String(payload.dedup_key || "").trim();
    var idx = dedupKey ? findRowIdx_(t, "dedup_key", dedupKey) : -1;
    var actionStr = typeof payload.action === "string"
      ? payload.action
      : (payload.action ? JSON.stringify(payload.action) : "");
    var metaStr = typeof payload.meta === "string"
      ? payload.meta
      : (payload.meta ? JSON.stringify(payload.meta) : "");

    if (idx >= 0) {
      var row = t.values[idx].slice();
      if (payload.source_type != null) setCol_(t, row, "source_type", String(payload.source_type));
      if (payload.severity != null) setCol_(t, row, "severity", String(payload.severity).toUpperCase());
      if (payload.title != null) setCol_(t, row, "title", String(payload.title));
      if (payload.subtitle != null) setCol_(t, row, "subtitle", String(payload.subtitle));
      if (payload.target_scope != null) setCol_(t, row, "target_scope", String(payload.target_scope).toUpperCase());
      if (payload.target_value != null) setCol_(t, row, "target_value", String(payload.target_value));
      if (payload.entity_type != null) setCol_(t, row, "entity_type", String(payload.entity_type).toUpperCase());
      if (payload.entity_id != null) setCol_(t, row, "entity_id", String(payload.entity_id));
      if (payload.ma_kh != null) setCol_(t, row, "ma_kh", String(payload.ma_kh));
      if (payload.due_date != null) setCol_(t, row, "due_date", String(payload.due_date));
      if (actionStr) setCol_(t, row, "action_json", actionStr);
      if (metaStr) setCol_(t, row, "meta_json", metaStr);
      setCol_(t, row, "is_closed", !!payload.is_closed);
      setCol_(t, row, "da_xoa", false);
      setCol_(t, row, "sua_luc", now);
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
      bumpVer_("DB_THONG_BAO");
      return { ok: true, id: String(row[colOf_(t, "id")] || ""), updated: true };
    }

    var newId = nextId_(t, { key: "id", prefix: "TB" });
    var newRow = new Array(t.head.length).fill("");
    setCol_(t, newRow, "id", newId);
    setCol_(t, newRow, "source_type", String(payload.source_type || "TASK_DUE").toUpperCase());
    setCol_(t, newRow, "dedup_key", dedupKey || newId);
    var defSev = String(payload.due_date || "").trim() ? "UPCOMING" : "INFO";
    setCol_(t, newRow, "severity", String(payload.severity || defSev).toUpperCase());
    setCol_(t, newRow, "title", String(payload.title || "").trim());
    setCol_(t, newRow, "subtitle", String(payload.subtitle || "").trim());
    setCol_(t, newRow, "target_scope", String(payload.target_scope || "USER").toUpperCase());
    setCol_(t, newRow, "target_value", String(payload.target_value || "").trim());
    setCol_(t, newRow, "entity_type", String(payload.entity_type || "TASK").toUpperCase());
    setCol_(t, newRow, "entity_id", String(payload.entity_id || "").trim());
    setCol_(t, newRow, "ma_kh", String(payload.ma_kh || "").trim());
    setCol_(t, newRow, "due_date", String(payload.due_date || "").trim());
    setCol_(t, newRow, "action_json", actionStr);
    setCol_(t, newRow, "meta_json", metaStr);
    setCol_(t, newRow, "is_closed", !!payload.is_closed);
    setCol_(t, newRow, "tao_luc", now);
    setCol_(t, newRow, "tao_boi", actor);
    setCol_(t, newRow, "sua_luc", now);
    setCol_(t, newRow, "da_xoa", false);
    t.sh.appendRow(newRow);
    bumpVer_("DB_THONG_BAO");
    return { ok: true, id: newId, created: true };
  } finally {
    lock.releaseLock();
  }
}

/** Tự động đóng thông báo đẩy khi công việc / đối tượng liên quan hoàn tất hoặc bị xóa. */
function closeNotificationsByEntity_(entityType, entityId) {
  var eType = String(entityType || "").trim().toUpperCase();
  var eId = String(entityId || "").trim();
  if (!eType || !eId) return { ok: true, closed: 0 };
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { error: "Hệ thống đang bận" };
  try {
    var t = readTable_("DB_THONG_BAO");
    var cType = colOf_(t, "entity_type");
    var cId = colOf_(t, "entity_id");
    var cClosed = colOf_(t, "is_closed");
    var cSua = colOf_(t, "sua_luc");
    if (cType < 0 || cId < 0 || cClosed < 0) return { ok: true, closed: 0 };
    var now = new Date();
    var count = 0;
    for (var i = 0; i < t.values.length; i++) {
      var r = t.values[i];
      if (String(r[cType] || "").trim().toUpperCase() === eType && String(r[cId] || "").trim() === eId) {
        if (r[cClosed] !== true && String(r[cClosed]).toUpperCase() !== "TRUE") {
          r[cClosed] = true;
          if (cSua >= 0) r[cSua] = now;
          t.sh.getRange(i + 2, 1, 1, t.head.length).setValues([r]);
          count++;
        }
      }
    }
    if (count > 0) bumpVer_("DB_THONG_BAO");
    return { ok: true, closed: count };
  } finally {
    lock.releaseLock();
  }
}

/** Ghi hàng loạt thông báo vào DB_THONG_BAO trong 1 lượt khóa (tối ưu hiệu năng tạo việc hàng loạt). */
function pushNotificationsBatch_(payloadList) {
  if (!Array.isArray(payloadList) || !payloadList.length) return { ok: true, created: 0, updated: 0 };
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận" };
  try {
    var t = readTable_("DB_THONG_BAO");
    var now = new Date();
    var cId = colOf_(t, "id");
    var cDedup = colOf_(t, "dedup_key");
    var dedupIdxMap = {};
    var maxNum = 0;
    for (var i = 0; i < t.values.length; i++) {
      var dk = cDedup >= 0 ? String(t.values[i][cDedup] || "").trim() : "";
      if (dk) dedupIdxMap[dk] = i;
      var idVal = cId >= 0 ? String(t.values[i][cId] || "").trim() : "";
      var m = idVal.match(/^TB-(\d+)$/);
      if (m && +m[1] > maxNum) maxNum = +m[1];
    }

    var updatedIndices = {};
    var rowsToAppend = [];
    var updatedCount = 0;
    var createdCount = 0;

    payloadList.forEach(function (payload) {
      if (!payload || typeof payload !== "object") return;
      var actor = getCurrentActor_(payload.actor || "system");
      var dedupKey = String(payload.dedup_key || "").trim();
      var actionStr = typeof payload.action === "string"
        ? payload.action
        : (payload.action ? JSON.stringify(payload.action) : "");
      var metaStr = typeof payload.meta === "string"
        ? payload.meta
        : (payload.meta ? JSON.stringify(payload.meta) : "");

      if (dedupKey && dedupIdxMap[dedupKey] !== undefined) {
        var idx = dedupIdxMap[dedupKey];
        var row = t.values[idx];
        if (payload.source_type != null) setCol_(t, row, "source_type", String(payload.source_type));
        if (payload.severity != null) setCol_(t, row, "severity", String(payload.severity).toUpperCase());
        if (payload.title != null) setCol_(t, row, "title", String(payload.title));
        if (payload.subtitle != null) setCol_(t, row, "subtitle", String(payload.subtitle));
        if (payload.target_scope != null) setCol_(t, row, "target_scope", String(payload.target_scope).toUpperCase());
        if (payload.target_value != null) setCol_(t, row, "target_value", String(payload.target_value));
        if (payload.entity_type != null) setCol_(t, row, "entity_type", String(payload.entity_type).toUpperCase());
        if (payload.entity_id != null) setCol_(t, row, "entity_id", String(payload.entity_id));
        if (payload.ma_kh != null) setCol_(t, row, "ma_kh", String(payload.ma_kh));
        if (payload.due_date != null) setCol_(t, row, "due_date", String(payload.due_date));
        if (actionStr) setCol_(t, row, "action_json", actionStr);
        if (metaStr) setCol_(t, row, "meta_json", metaStr);
        setCol_(t, row, "is_closed", !!payload.is_closed);
        setCol_(t, row, "da_xoa", false);
        setCol_(t, row, "sua_luc", now);
        updatedIndices[idx] = true;
        updatedCount++;
        return;
      }

      maxNum++;
      var newId = "TB-" + ("000" + maxNum).slice(-4);
      var newRow = new Array(t.head.length).fill("");
      var defSev = String(payload.due_date || "").trim() ? "UPCOMING" : "INFO";
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "source_type", String(payload.source_type || "TASK_DUE").toUpperCase());
      setCol_(t, newRow, "dedup_key", dedupKey || newId);
      setCol_(t, newRow, "severity", String(payload.severity || defSev).toUpperCase());
      setCol_(t, newRow, "title", String(payload.title || "").trim());
      setCol_(t, newRow, "subtitle", String(payload.subtitle || "").trim());
      setCol_(t, newRow, "target_scope", String(payload.target_scope || "USER").toUpperCase());
      setCol_(t, newRow, "target_value", String(payload.target_value || "").trim());
      setCol_(t, newRow, "entity_type", String(payload.entity_type || "TASK").toUpperCase());
      setCol_(t, newRow, "entity_id", String(payload.entity_id || "").trim());
      setCol_(t, newRow, "ma_kh", String(payload.ma_kh || "").trim());
      setCol_(t, newRow, "due_date", String(payload.due_date || "").trim());
      setCol_(t, newRow, "action_json", actionStr);
      setCol_(t, newRow, "meta_json", metaStr);
      setCol_(t, newRow, "is_closed", !!payload.is_closed);
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "da_xoa", false);
      rowsToAppend.push(newRow);
      createdCount++;
    });

    var updKeys = Object.keys(updatedIndices);
    if (updKeys.length > 0 && t.values.length > 0) {
      if (updKeys.length > 5) {
        t.sh.getRange(2, 1, t.values.length, t.head.length).setValues(t.values);
      } else {
        updKeys.forEach(function (k) {
          var rowIdx = Number(k);
          t.sh.getRange(rowIdx + 2, 1, 1, t.head.length).setValues([t.values[rowIdx]]);
        });
      }
    }
    if (rowsToAppend.length > 0) {
      var startRow = Math.max(2, t.sh.getLastRow() + 1);
      t.sh.getRange(startRow, 1, rowsToAppend.length, t.head.length).setValues(rowsToAppend);
    }
    if (createdCount > 0 || updatedCount > 0) bumpVer_("DB_THONG_BAO");
    return { ok: true, created: createdCount, updated: updatedCount };
  } finally {
    lock.releaseLock();
  }
}

/** Đóng hàng loạt thông báo của nhiều entityId trong 1 lượt ghi tối ưu. */
function closeNotificationsByEntitiesBatch_(entityType, entityIds) {
  var eType = String(entityType || "").trim().toUpperCase();
  if (!eType || !Array.isArray(entityIds) || !entityIds.length) return { ok: true, closed: 0 };
  var idMap = {};
  entityIds.forEach(function (eid) {
    var s = String(eid || "").trim();
    if (s) idMap[s] = true;
  });
  if (!Object.keys(idMap).length) return { ok: true, closed: 0 };
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận" };
  try {
    var t = readTable_("DB_THONG_BAO");
    var cType = colOf_(t, "entity_type");
    var cId = colOf_(t, "entity_id");
    var cClosed = colOf_(t, "is_closed");
    var cSua = colOf_(t, "sua_luc");
    if (cType < 0 || cId < 0 || cClosed < 0 || !t.values.length) return { ok: true, closed: 0 };
    var now = new Date();
    var count = 0;
    for (var i = 0; i < t.values.length; i++) {
      var r = t.values[i];
      if (String(r[cType] || "").trim().toUpperCase() === eType && idMap[String(r[cId] || "").trim()]) {
        if (r[cClosed] !== true && String(r[cClosed]).toUpperCase() !== "TRUE") {
          r[cClosed] = true;
          if (cSua >= 0) r[cSua] = now;
          count++;
        }
      }
    }
    if (count > 0) {
      t.sh.getRange(2, 1, t.values.length, t.head.length).setValues(t.values);
      bumpVer_("DB_THONG_BAO");
    }
    return { ok: true, closed: count };
  } finally {
    lock.releaseLock();
  }
}

function buildNotifContext_(user, scopeReq, settings) {
  var isAdmin = String((user && user.role_code) || "").trim().toUpperCase() === "ADMIN";
  var effScope = (isAdmin && String(scopeReq || "ALL").trim().toUpperCase() !== "MINE") ? "ALL" : "MINE";
  var myMaNv = String((user && user.ma_nv) || "").trim();
  var myUserId = notifUserId_(user);
  var today = notifStartOfDay_(new Date());
  var todayIso = notifIsoDate_(today);

  var khList = getCustomerIndex_() || [];
  var khById = {};
  var khByMa = {};
  var khMap = {};
  var staffOptionsMap = {};

  khList.forEach(function (kh) {
    if (kh.id) {
      khById[String(kh.id)] = kh;
      khMap[String(kh.id)] = kh;
    }
    if (kh.ma_kh) {
      khByMa[String(kh.ma_kh)] = kh;
      khMap[String(kh.ma_kh)] = kh;
    }
  });

  var staffRows = getSheetObjects_("DB_NHAN_VIEN") || [];
  var staffByMa = {};
  var staffById = {};
  var staffLookup = {};
  staffRows.forEach(function (n) {
    if (n.da_xoa === true || String(n.da_xoa).toUpperCase() === "TRUE") return;
    var ma = String(n.ma_nv || "").trim();
    var id = String(n.id || "").trim();
    var ten = String(n.ho_ten || ma || id).trim();
    var obj = {
      id: id,
      ma_nv: ma || id,
      ho_ten: ten,
      email: String(n.email || "").trim(),
      trang_thai: String(n.trang_thai || "")
    };
    if (ma) {
      staffByMa[ma] = obj;
      staffOptionsMap[ma] = ten;
      staffLookup[ma] = obj;
      staffLookup[ma.toUpperCase()] = obj;
    }
    if (id) {
      staffById[id] = obj;
      staffLookup[id] = obj;
    }
    if (ten && typeof normalizeSearch_ === "function") {
      staffLookup[normalizeSearch_(ten)] = obj;
    }
  });

  function isKhInScope_(kh) {
    if (!kh) return false;
    if (effScope === "ALL") return true;
    if (!myMaNv) return false;
    var list = Array.isArray(kh.ma_nv_list) ? kh.ma_nv_list : [];
    for (var i = 0; i < list.length; i++) {
      if (String(list[i] || "").trim().toUpperCase() === myMaNv.toUpperCase()) return true;
    }
    return false;
  }

  return {
    user: user,
    isAdmin: isAdmin,
    scope: effScope,
    myMaNv: myMaNv,
    myUserId: myUserId,
    canViewDebt: canViewDebtNotifs_(user),
    canViewCustomer: canViewCustomerNotifs_(user),
    today: today,
    todayIso: todayIso,
    settings: settings || getNotificationSettings_(),
    khList: khList,
    khById: khById,
    khByMa: khByMa,
    khMap: khMap,
    staffByMa: staffByMa,
    staffById: staffById,
    staffLookup: staffLookup,
    staffOptions: Object.keys(staffOptionsMap).map(function (ma) {
      return { ma_nv: ma, ho_ten: staffOptionsMap[ma] };
    }).sort(function (a, b) { return a.ho_ten.localeCompare(b.ho_ten, "vi"); }),
    stateMap: getNotifStateMap_(),
    readStore: notifGetReadStore_(myUserId),
    dismissedStore: notifGetDismissedStore_(myUserId),
    nowMs: Date.now(),
    isKhInScope: isKhInScope_
  };
}

function collectAccountExpiryNotifs_(ctx) {
  var cfg = ctx.settings.account_expiry;
  if (!cfg || !cfg.enabled) return [];
  if (!ctx.canViewCustomer) return [];
  var warnDays = notifNum_(cfg.warn_days, 30);
  var urgentDays = notifNum_(cfg.urgent_days, 7);
  var maxOverdue = notifNum_(cfg.max_overdue_days, 90);
  var mapNhomTk = getDanhMucMap_("NHOM_TAI_KHOAN") || {};
  var rows = getSheetObjects_("DB_TAI_KHOAN_KH") || [];
  var out = [];

  rows.forEach(function (r) {
    if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
    var tkStatus = String(r.trang_thai || "DANG_DUNG").trim().toUpperCase();
    if (tkStatus === "NGUNG_DUNG") return;
    var expDate = notifParseDate_(r.ngay_het_han);
    if (!expDate) return;

    var kh = (r.kh_id && ctx.khById[String(r.kh_id)]) || (r.ma_kh && ctx.khByMa[String(r.ma_kh)]) || null;
    if (!kh || kh.bo_theo_doi) return;
    if (!ctx.isKhInScope(kh)) return;

    var diff = notifDaysDiff_(expDate, ctx.today);
    if (diff > warnDays || (maxOverdue > 0 && diff < -maxOverdue)) return;

    var sev = diff < 0 ? "OVERDUE" : (diff <= urgentDays ? "URGENT" : "UPCOMING");
    var nhomCode = String(r.nhom_dv || "").trim().toUpperCase();
    var nhomTen = lookupTen_(mapNhomTk, nhomCode) || (nhomCode === "CKS" ? "Chữ ký số (Token)" : (nhomCode || "Tài khoản dịch vụ"));
    var ncc = String(r.nha_cung_cap || "").trim();
    var tkName = String(r.ten_tai_khoan || r.tai_khoan || "").trim();
    var expIso = notifIsoDate_(expDate);
    var expDmy = notifFmtDmy_(expDate);
    var baseStateKey = "ACC_EXP|" + String(r.id || (kh.ma_kh + "_" + nhomCode)) + "|" + expIso;
    var accMeta = notifResolveDeadlineMeta_(baseStateKey, expDate, diff, warnDays, ctx.nowMs);

    var leadPrefix = nhomCode === "CKS" ? "Chữ ký số" : nhomTen;
    var title = leadPrefix + (ncc ? (" " + ncc) : "") + " - " + (kh.ten_kh || kh.ma_kh);
    var subParts = [];
    if (tkName) subParts.push("TK: " + tkName);
    subParts.push("Hết hạn " + expDmy);
    if (r.noi_luu_tru) subParts.push("Lưu: " + String(r.noi_luu_tru).trim());

    var tkFilterCode = (nhomCode === "CKS" || nhomCode === "THUE" || nhomCode === "HDDT" || nhomCode === "BHXH" || nhomCode === "NGAN_HANG") ? nhomCode : "ALL";
    out.push({
      id: accMeta.state_key,
      state_key: accMeta.state_key,
      notif_phase: accMeta.notif_phase,
      time_prefix: accMeta.notif_phase === "REMINDER" ? "Nhắc từ " : "",
      category: "ACCOUNT_EXPIRY",
      sub_category: nhomCode || "OTHER",
      category_label: nhomCode === "CKS" ? "Chữ ký số" : "Tài khoản & Phần mềm",
      severity: sev,
      days_left: diff,
      due_date: expIso,
      due_label: expDmy,
      sent_at_ms: accMeta.sent_at_ms,
      title: title,
      subtitle: subParts.join(" | "),
      ma_kh: kh.ma_kh,
      ten_kh: kh.ten_kh,
      mst: kh.mst || "",
      ma_nv_list: kh.ma_nv_list || [],
      ten_nv: kh.ten_nv || "",
      action: { type: "CUSTOMER_TAB", page: "khach-hang", ma_kh: kh.ma_kh, tab: "taikhoan", tk_filter: tkFilterCode }
    });
  });

  return out;
}

function buildTaxWindows_(today, settings) {
  var windows = [];
  var y = today.getFullYear();
  var m = today.getMonth(); // 0..11

  // 1. Kê khai Tháng (hạn ngày 20 tháng tiếp theo)
  if (settings.tax_monthly && settings.tax_monthly.enabled) {
    var mCfg = settings.tax_monthly;
    var monthOffsets = [-1, 0];
    monthOffsets.forEach(function (off) {
      var periodDate = new Date(y, m + off, 1);
      var pYear = periodDate.getFullYear();
      var pMonth = periodDate.getMonth() + 1; // 1..12
      var dueDate = new Date(pYear, pMonth, 20); // tháng sau ngày 20
      dueDate.setHours(0, 0, 0, 0);
      var diff = notifDaysDiff_(dueDate, today);
      var maxOdM = notifNum_(mCfg.max_overdue_days, 7);
      if (diff <= notifNum_(mCfg.warn_days, 10) && (maxOdM <= 0 || diff >= -maxOdM)) {
        var mm = ("0" + pMonth).slice(-2);
        windows.push({
          kind: "MONTHLY",
          period_code: "GTGT_M_" + pYear + "_" + mm,
          title: "Kê khai Thuế Tháng " + mm + "/" + pYear,
          due_date: dueDate,
          diff: diff,
          warn_days: notifNum_(mCfg.warn_days, 10),
          urgent_days: notifNum_(mCfg.urgent_days, 3)
        });
      }
    });
  }

  // 2. Kê khai Quý (hạn ngày cuối tháng đầu quý sau: Q1->30/04, Q2->31/07, Q3->31/10, Q4->31/01 năm sau)
  if (settings.tax_quarterly && settings.tax_quarterly.enabled) {
    var qCfg = settings.tax_quarterly;
    var curQ = Math.floor(m / 3) + 1; // 1..4
    var qCandidates = [
      curQ === 1 ? { yr: y - 1, q: 4 } : { yr: y, q: curQ - 1 },
      { yr: y, q: curQ }
    ];
    qCandidates.forEach(function (cand) {
      var dueDate;
      if (cand.q === 1) dueDate = new Date(cand.yr, 4, 0);      // 30/04
      else if (cand.q === 2) dueDate = new Date(cand.yr, 7, 0); // 31/07
      else if (cand.q === 3) dueDate = new Date(cand.yr, 10, 0);// 31/10
      else dueDate = new Date(cand.yr + 1, 1, 0);               // 31/01 năm sau
      dueDate.setHours(0, 0, 0, 0);
      var diff = notifDaysDiff_(dueDate, today);
      var maxOdQ = notifNum_(qCfg.max_overdue_days, 7);
      if (diff <= notifNum_(qCfg.warn_days, 15) && (maxOdQ <= 0 || diff >= -maxOdQ)) {
        windows.push({
          kind: "QUARTERLY",
          period_code: "GTGT_Q_" + cand.yr + "_Q" + cand.q,
          title: "Kê khai Thuế Quý " + cand.q + "/" + cand.yr,
          due_date: dueDate,
          diff: diff,
          warn_days: notifNum_(qCfg.warn_days, 15),
          urgent_days: notifNum_(qCfg.urgent_days, 5)
        });
      }
    });
  }

  // 3. Quyết toán Năm & BCTC (hạn 31/03 hàng năm cho năm tài chính trước)
  if (settings.tax_annual && settings.tax_annual.enabled) {
    var aCfg = settings.tax_annual;
    [y, y + 1].forEach(function (dueYear) {
      var fiscalYear = dueYear - 1;
      var dueDate = new Date(dueYear, 2, 31); // 31/03
      dueDate.setHours(0, 0, 0, 0);
      var diff = notifDaysDiff_(dueDate, today);
      var maxOdA = notifNum_(aCfg.max_overdue_days, 15);
      if (diff <= notifNum_(aCfg.warn_days, 30) && (maxOdA <= 0 || diff >= -maxOdA)) {
        windows.push({
          kind: "ANNUAL",
          fiscal_year: fiscalYear,
          period_code: "BCTC_Y_" + fiscalYear,
          title: "Quyết toán Năm & BCTC " + fiscalYear,
          due_date: dueDate,
          diff: diff,
          warn_days: notifNum_(aCfg.warn_days, 30),
          urgent_days: notifNum_(aCfg.urgent_days, 7)
        });
      }
    });
  }

  return windows;
}

function collectTaxDeadlineNotifs_(ctx) {
  if (!ctx.canViewCustomer) return [];
  var windows = buildTaxWindows_(ctx.today, ctx.settings);
  if (!windows.length) return [];

  var eligibleKh = ctx.khList.filter(function (kh) {
    if (!kh || kh.bo_theo_doi) return false;
    var st = String(kh.trang_thai || "").trim().toUpperCase();
    if (st !== "DANG_HOAT_DONG" && st !== "DANG_TRIEN_KHAI") return false;
    return ctx.isKhInScope(kh);
  });
  if (!eligibleKh.length) return [];

  var taskRows = [];
  try {
    taskRows = (getSheetObjects_("DB_CONG_VIEC") || []).filter(function (r) {
      if (isRowDeleted_(r)) return false;
      var st = String(r.trang_thai || "TODO").trim().toUpperCase();
      return st !== "CANCELLED";
    });
  } catch (eTask) {
    taskRows = [];
  }

  var out = [];
  windows.forEach(function (w) {
    var list = eligibleKh.filter(function (kh) {
      var kk = String(kh.ke_khai_gtgt || "").trim().toUpperCase();
      if (w.kind === "MONTHLY") return kk === "THANG";
      if (w.kind === "QUARTERLY") return kk === "QUY" || !kk;
      if (w.kind === "ANNUAL") {
        var est = notifParseDate_(kh.ngay_thanh_lap);
        if (est && est.getFullYear() > w.fiscal_year) return false;
        return true;
      }
      return false;
    });
    if (!list.length) return;

    var periodKy = "";
    var mMon = String(w.period_code || "").match(/^GTGT_M_(\d{4})_(\d{2})$/);
    var mQtr = String(w.period_code || "").match(/^GTGT_Q_(\d{4})_(Q[1-4])$/);
    var mYr = String(w.period_code || "").match(/^BCTC_Y_(\d{4})$/);
    if (mMon) periodKy = mMon[1] + "-" + mMon[2];
    else if (mQtr) periodKy = mQtr[1] + "-" + mQtr[2];
    else if (mYr) periodKy = mYr[1];

    // Đối chiếu tiến độ công việc trong DB_CONG_VIEC cho đúng kỳ thuế
    var createdKhSet = {};
    var doneKhSet = {};
    taskRows.forEach(function (tr) {
      var tPeriod = String(tr.tax_period_code || "").trim().toUpperCase();
      var tLoai = String(tr.loai_cv || "").trim().toUpperCase();
      var tKy = String(tr.ky || "").trim().toUpperCase();
      var matchPeriod = (tPeriod && tPeriod === String(w.period_code || "").toUpperCase()) ||
        (tLoai === "KE_KHAI_THUE" && periodKy && tKy === periodKy.toUpperCase());
      if (!matchPeriod) return;
      var khKey = String(tr.kh_id || tr.ma_kh || "").trim();
      var maKey = String(tr.ma_kh || "").trim().toUpperCase();
      if (!khKey && !maKey) return;
      if (khKey) createdKhSet[khKey] = true;
      if (maKey) createdKhSet[maKey] = true;
      if (String(tr.trang_thai || "").trim().toUpperCase() === "DONE") {
        if (khKey) doneKhSet[khKey] = true;
        if (maKey) doneKhSet[maKey] = true;
      }
    });

    var createdCount = 0;
    var doneCount = 0;
    list.forEach(function (kh) {
      var kId = String(kh.id || "").trim();
      var kMa = String(kh.ma_kh || "").trim().toUpperCase();
      if ((kId && createdKhSet[kId]) || (kMa && createdKhSet[kMa])) createdCount++;
      if ((kId && doneKhSet[kId]) || (kMa && doneKhSet[kMa])) doneCount++;
    });

    var totalCount = list.length;
    if (totalCount > 0 && doneCount >= totalCount) {
      // Toàn bộ KH trong kỳ đã hoàn thành đầu việc kê khai => tự ẩn cảnh báo
      return;
    }

    var nvSet = {};
    list.forEach(function (kh) {
      (kh.ma_nv_list || []).forEach(function (mn) { if (mn) nvSet[mn] = true; });
    });

    var dueIso = notifIsoDate_(w.due_date);
    var dueDmy = notifFmtDmy_(w.due_date);
    var sev = w.diff < 0 ? "OVERDUE" : (w.diff <= w.urgent_days ? "URGENT" : "UPCOMING");
    var baseGroupKey = "TAX_GROUP|" + w.period_code;
    var taxMeta = notifResolveDeadlineMeta_(baseGroupKey, w.due_date, w.diff, notifNum_(w.warn_days, 10), ctx.nowMs);
    var subText = createdCount > 0
      ? ("Tiến độ " + doneCount + "/" + totalCount + " KH hoàn thành - Hạn nộp " + dueDmy)
      : ("Áp dụng cho " + totalCount + " khách hàng đang theo dõi - Hạn nộp " + dueDmy);

    out.push({
      id: taxMeta.state_key,
      state_key: taxMeta.state_key,
      notif_phase: taxMeta.notif_phase,
      time_prefix: taxMeta.notif_phase === "REMINDER" ? "Nhắc từ " : "",
      period_code: w.period_code,
      tax_kind: w.kind,
      category: "TAX_DEADLINE",
      category_label: "Kê khai thuế",
      severity: sev,
      days_left: w.diff,
      due_date: dueIso,
      due_label: dueDmy,
      sent_at_ms: taxMeta.sent_at_ms,
      title: w.title,
      subtitle: subText,
      total_count: totalCount,
      created_count: createdCount,
      done_count: doneCount,
      ma_nv_list: Object.keys(nvSet),
      ten_nv: "",
      action: {
        type: "TAX_TASKS",
        page: "cong-viec",
        tax_kind: w.kind,
        period_code: w.period_code,
        ky: periodKy,
        due_date: dueIso,
        total_count: totalCount,
        created_count: createdCount,
        done_count: doneCount
      }
    });
  });

  return out;
}

function collectContractExpiryNotifs_(ctx) {
  var cfg = ctx.settings.contract_expiry;
  if (!cfg || !cfg.enabled) return [];
  if (!ctx.canViewCustomer) return [];
  var warnDays = notifNum_(cfg.warn_days, 30);
  var urgentDays = notifNum_(cfg.urgent_days, 7);
  var maxOverdue = notifNum_(cfg.max_overdue_days, 90);

  var rows = getSheetObjects_("DB_PHI_DV") || [];
  var infoBySvc = {};
  var parsedRows = [];

  rows.forEach(function (r, rowIdx) {
    if (isRowDeleted_(r)) return;
    var kh = (r.kh_id && ctx.khById[String(r.kh_id)]) || (r.ma_kh && ctx.khByMa[String(r.ma_kh)]) || null;
    if (!kh || kh.bo_theo_doi) return;
    var keyKh = String(kh.id || kh.ma_kh);
    var svcCode = String(r.ten_dich_vu || "").trim().toUpperCase();
    var svcKey = keyKh + "|" + svcCode;
    if (!infoBySvc[svcKey]) {
      infoBySvc[svcKey] = { maxDenMs: -Infinity, hasUnlimited: false, maxUnlimitedApd: -Infinity, maxUnlimitedRowIdx: -1 };
    }
    var info = infoBySvc[svcKey];
    var apd = notifParseDate_(r.ngay_ap_dung);
    var den = notifParseDate_(r.den_ngay);
    if (!den) {
      // Có dòng biểu phí cùng dịch vụ không giới hạn ngày kết thúc => gia hạn vô thời hạn
      if (apd) {
        info.hasUnlimited = true;
        var apdMs = apd.getTime();
        if (apdMs > info.maxUnlimitedApd) info.maxUnlimitedApd = apdMs;
        if (rowIdx > info.maxUnlimitedRowIdx) info.maxUnlimitedRowIdx = rowIdx;
      }
      return;
    }
    var denMs = den.getTime();
    if (denMs > info.maxDenMs) info.maxDenMs = denMs;
    parsedRows.push({ r: r, kh: kh, keyKh: keyKh, svcKey: svcKey, rowIdx: rowIdx, apd: apd, den: den });
  });

  var mapDv = getDanhMucMap_("LOAI_DV") || {};
  var out = [];
  parsedRows.forEach(function (item) {
    if (!ctx.isKhInScope(item.kh)) return;
    var info = infoBySvc[item.svcKey];
    var itemDenMs = item.den.getTime();
    var itemApdMs = item.apd ? item.apd.getTime() : null;
    // Bỏ qua nếu cùng dịch vụ đã có biểu phí khác với hạn dùng xa hơn hoặc gia hạn vô thời hạn (kể cả gia hạn sớm)
    if (info && info.maxDenMs > itemDenMs) return;
    if (info && info.hasUnlimited && (
      info.maxUnlimitedApd >= itemDenMs ||
      (itemApdMs !== null && info.maxUnlimitedApd > itemApdMs) ||
      (itemApdMs === null && info.maxUnlimitedRowIdx > item.rowIdx)
    )) return;

    var diff = notifDaysDiff_(item.den, ctx.today);
    if (diff > warnDays || (maxOverdue > 0 && diff < -maxOverdue)) return;

    var sev = diff < 0 ? "OVERDUE" : (diff <= urgentDays ? "URGENT" : "UPCOMING");
    var denIso = notifIsoDate_(item.den);
    var denDmy = notifFmtDmy_(item.den);
    var dvTen = lookupTen_(mapDv, item.r.ten_dich_vu) || String(item.r.ten_dich_vu || "Dịch vụ kế toán").trim();
    var baseCtrKey = "CONTRACT_EXP|" + String(item.r.id || item.keyKh) + "|" + denIso;
    var ctrMeta = notifResolveDeadlineMeta_(baseCtrKey, item.den, diff, warnDays, ctx.nowMs);
    out.push({
      id: ctrMeta.state_key,
      state_key: ctrMeta.state_key,
      notif_phase: ctrMeta.notif_phase,
      time_prefix: ctrMeta.notif_phase === "REMINDER" ? "Nhắc từ " : "",
      category: "CONTRACT_EXPIRY",
      category_label: "Hợp đồng & Biểu phí",
      severity: sev,
      days_left: diff,
      due_date: denIso,
      due_label: denDmy,
      sent_at_ms: ctrMeta.sent_at_ms,
      title: "Hết hạn biểu phí - " + (item.kh.ten_kh || item.kh.ma_kh),
      subtitle: dvTen + " - Kết thúc " + denDmy + (Number(item.r.so_tien) > 0 ? (" - " + notifFmtMoney_(item.r.so_tien)) : ""),
      ma_kh: item.kh.ma_kh,
      ten_kh: item.kh.ten_kh,
      mst: item.kh.mst || "",
      ma_nv_list: item.kh.ma_nv_list || [],
      ten_nv: item.kh.ten_nv || "",
      action: { type: "CUSTOMER_TAB", page: "khach-hang", ma_kh: item.kh.ma_kh, tab: "phi" }
    });
  });

  return out;
}

function collectOverdueDebtNotifs_(ctx) {
  var cfg = ctx.settings.debt_overdue;
  if (!cfg || !cfg.enabled) return [];
  if (ctx.scope === "ALL") return [];
  if (!ctx.canViewDebt) return [];

  var warnDays = Math.max(1, notifNum_(cfg.warn_days, 30));
  var urgentDays = Math.max(warnDays, notifNum_(cfg.urgent_days, 60));
  var filterByAssignedKh = false;

  var gdRows = getSheetObjects_("DB_GIAO_DICH") || [];
  var matched = matchPaymentsToInvoices_(gdRows);
  var paidByPs = (matched && matched.paidByPs) || {};
  var invByKh = {};

  gdRows.forEach(function (r) {
    if (isRowDeleted_(r)) return;
    var invId = String(r.id || "").trim();
    if (!invId) return;
    var lg = String(r.loai_gd || "").trim().toUpperCase();
    var amt = Number(r.so_tien) || 0;
    if (lg !== "PHAT_SINH" || amt <= 0) return;
    var kh = (r.kh_id && ctx.khById[String(r.kh_id)]) || (r.ma_kh && ctx.khByMa[String(r.ma_kh)]) || null;
    if (!kh || kh.bo_theo_doi) return;
    if ((Number(kh.cong_no) || 0) <= 0) return;
    if (filterByAssignedKh && !ctx.isKhInScope(kh)) return;

    var d = notifParseDate_(r.ngay);
    if (!d) return;
    var keyKh = String(kh.id || kh.ma_kh);
    if (!invByKh[keyKh]) invByKh[keyKh] = { kh: kh, invoices: [] };
    invByKh[keyKh].invoices.push({
      id: invId,
      so_hd: String(r.so_hd || invId || ""),
      ngay: d,
      so_tien: amt
    });
  });

  var canDebtPage = ctx.isAdmin || hasPerm_(ctx.user, "cong_no", "view");
  var out = [];
  Object.keys(invByKh).forEach(function (keyKh) {
    var entry = invByKh[keyKh];
    var kh = entry.kh;
    var totalDebt = Number(kh.cong_no) || 0;
    if (totalDebt <= 0) return;

    var overdueInvs = [];
    var oldestInv = null;
    entry.invoices.forEach(function (inv) {
      var paid = paidByPs[inv.id] || 0;
      if (inv.so_tien - paid <= 1) return;
      var ageDays = notifDaysDiff_(ctx.today, inv.ngay);
      if (ageDays >= warnDays) {
        overdueInvs.push(inv);
        if (!oldestInv || inv.ngay.getTime() < oldestInv.ngay.getTime()) oldestInv = inv;
      }
    });
    if (!overdueInvs.length || !oldestInv) return;

    var maxAge = notifDaysDiff_(ctx.today, oldestInv.ngay);
    var isDebtOverdue = maxAge >= urgentDays;
    var sev = isDebtOverdue ? "OVERDUE" : "URGENT";
    var baseDebtKey = "DEBT|" + keyKh + "|" + oldestInv.id;
    var stateKey = isDebtOverdue ? (baseDebtKey + "|OVERDUE") : baseDebtKey;
    var invDateIso = notifIsoDate_(oldestInv.ngay);

    var debtAnchorDays = isDebtOverdue ? urgentDays : warnDays;
    var debtSentMs = Math.min(ctx.nowMs || Date.now(), notifShiftDayStartMs_(oldestInv.ngay, debtAnchorDays));
    out.push({
      id: stateKey,
      state_key: stateKey,
      notif_phase: isDebtOverdue ? "OVERDUE" : "EVENT",
      time_prefix: "",
      category: "DEBT_OVERDUE",
      category_label: "Công nợ quá hạn",
      severity: sev,
      days_left: -maxAge,
      due_date: invDateIso,
      due_label: "Quá " + maxAge + " ngày",
      sent_at_ms: debtSentMs,
      title: "Công nợ quá hạn - " + (kh.ten_kh || kh.ma_kh),
      subtitle: "Còn nợ " + notifFmtMoney_(totalDebt) + " (" + overdueInvs.length + " hóa đơn chưa thu từ " + notifFmtDmy_(oldestInv.ngay) + ")",
      ma_kh: kh.ma_kh,
      ten_kh: kh.ten_kh,
      mst: kh.mst || "",
      ma_nv_list: kh.ma_nv_list || [],
      ten_nv: kh.ten_nv || "",
      action: canDebtPage
        ? { type: "DEBT_CUSTOMER", page: "cong-no", ma_kh: kh.ma_kh }
        : { type: "PAGE", page: "ds-bieu-phi", ma_kh: kh.ma_kh }
    });
  });

  return out;
}

function collectPendingPayoutNotifs_(ctx) {
  var cfg = ctx.settings.pending_payout;
  if (!cfg || !cfg.enabled) return [];
  var urgentDays = notifNum_(cfg.urgent_days, 15);
  var out = [];

  // Chi phí chờ chi (DB_CHI_PHI) — chỉ Admin hoặc người có quyền xem & sửa Chi phí
  if (ctx.isAdmin || (hasPerm_(ctx.user, "chi_phi", "view") && hasPerm_(ctx.user, "chi_phi", "edit"))) {
    var cpRows = getSheetObjects_("DB_CHI_PHI") || [];
    var myNameNorm = (ctx.user && ctx.user.ho_ten && typeof normalizeSearch_ === "function")
      ? normalizeSearch_(ctx.user.ho_ten)
      : "";
    var myUserLow = String((ctx.user && ctx.user.username) || "").trim().toLowerCase();
    var myEmailLow = String((ctx.user && ctx.user.email) || "").trim().toLowerCase();
    var myMaNvLow = String(ctx.myMaNv || "").trim().toLowerCase();
    cpRows.forEach(function (r) {
      if (isRowDeleted_(r)) return;
      var st = String(r.trang_thai || "").trim().toUpperCase();
      if (st !== "CHO_CHI") return;

      var nguoiChiRaw = String(r.nguoi_chi || "").trim();
      var taoBoiRaw = String(r.tao_boi || "").trim();
      var stObj = nguoiChiRaw
        ? (ctx.staffLookup[nguoiChiRaw] ||
          ctx.staffLookup[nguoiChiRaw.toUpperCase()] ||
          (typeof normalizeSearch_ === "function" ? ctx.staffLookup[normalizeSearch_(nguoiChiRaw)] : null) ||
          null)
        : null;
      var nvList = (stObj && stObj.ma_nv) ? [stObj.ma_nv] : [];

      if (ctx.isAdmin && ctx.scope === "MINE") {
        var isMine = false;
        if (stObj && ((ctx.myMaNv && stObj.ma_nv && stObj.ma_nv.toUpperCase() === ctx.myMaNv.toUpperCase()) || (ctx.myUserId && stObj.id && stObj.id === ctx.myUserId))) {
          isMine = true;
        }
        if (!isMine && myNameNorm && nguoiChiRaw && typeof normalizeSearch_ === "function" && normalizeSearch_(nguoiChiRaw) === myNameNorm) {
          isMine = true;
        }
        if (!isMine && taoBoiRaw) {
          var taoBoiLow = taoBoiRaw.toLowerCase();
          var mParen = taoBoiRaw.match(/\(([^)]+)\)\s*$/);
          var parenVal = mParen ? mParen[1].trim().toLowerCase() : "";
          var namePart = mParen ? taoBoiRaw.slice(0, mParen.index).trim() : taoBoiRaw;
          if (myUserLow && (parenVal === myUserLow || taoBoiLow === myUserLow)) isMine = true;
          else if (myEmailLow && (parenVal === myEmailLow || taoBoiLow === myEmailLow)) isMine = true;
          else if (myMaNvLow && (parenVal === myMaNvLow || taoBoiLow === myMaNvLow)) isMine = true;
          else if (myNameNorm && namePart && typeof normalizeSearch_ === "function" && normalizeSearch_(namePart) === myNameNorm) isMine = true;
        }
        if (!isMine) return;
      }

      var amt = Number(r.so_tien) || 0;
      var kyYm = r.ky ? parseMonthKey_(r.ky, "") : "";
      var d = notifParseDate_(r.ngay_chi) || (kyYm ? notifParseDate_(kyYm + "-01") : null);
      var age = d ? notifDaysDiff_(ctx.today, d) : 0;
      var sev = age >= urgentDays ? "URGENT" : "UPCOMING";
      var cpId = String(r.id || "");
      var stateKey = "PAYOUT|CP|" + cpId;
      var cpSentMs = notifDateTimeMs_(r.tao_luc) || (d ? d.getTime() : (ctx.nowMs || Date.now()));
      out.push({
        id: stateKey,
        state_key: stateKey,
        notif_phase: "EVENT",
        time_prefix: "",
        category: "PENDING_PAYOUT",
        sub_category: "EXPENSE",
        category_label: "Chi phí chờ chi",
        severity: sev,
        days_left: age > 0 ? -age : 0,
        due_date: d ? notifIsoDate_(d) : ctx.todayIso,
        due_label: d ? ("Kỳ " + notifFmtDmy_(d)) : "Chờ chi",
        sent_at_ms: Math.min(ctx.nowMs || Date.now(), cpSentMs),
        title: "Khoản chi chờ thanh toán - " + String(r.loai_chi_phi || r.nhom_chi_phi || "Chi phí"),
        subtitle: "Số tiền " + notifFmtMoney_(amt) + (r.ghi_chu ? (" - " + String(r.ghi_chu).trim()) : ""),
        ma_kh: "",
        ten_kh: "",
        ma_nv_list: nvList,
        ten_nv: (stObj && stObj.ho_ten) || nguoiChiRaw,
        action: { type: "PAGE", page: "chi-phi", status: "CHO_CHI" }
      });
    });
  }

  return out;
}

function collectEventNotifs_(ctx) {
  var cfg = ctx.settings.task_event;
  if (!cfg || !cfg.enabled) return [];
  var warnDays = notifNum_(cfg.warn_days, 3);
  var urgentDays = notifNum_(cfg.urgent_days, 1);
  var maxOverdue = notifNum_(cfg.max_overdue_days, 30);
  var autoHideReadDays = notifNum_(cfg.auto_hide_read_days, 14);
  var sysRetentionDays = notifNum_(ctx.settings && ctx.settings.system && ctx.settings.system.retention_days, NOTIF_SYSTEM_RETENTION_DAYS_);
  var readIds = (ctx.readStore && ctx.readStore.ids) || {};
  var nowMs = ctx.nowMs || Date.now();
  var nowSec = Math.floor(nowMs / 1000);
  var rows = getSheetObjects_("DB_THONG_BAO") || [];
  var out = [];

  rows.forEach(function (r) {
    if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
    if (r.is_closed === true || String(r.is_closed).toUpperCase() === "TRUE") return;
    var createdMs = notifDateTimeMs_(r.tao_luc) || notifDateTimeMs_(r.sua_luc);

    var tScope = String(r.target_scope || "USER").trim().toUpperCase();
    var tVal = String(r.target_value || "").trim();
    var matchesMe = false;
    if (tScope === "ALL") matchesMe = true;
    else if (tScope === "USER" && ctx.myUserId && tVal === ctx.myUserId) matchesMe = true;
    else if (tScope === "STAFF_MA" && ctx.myMaNv && tVal.toUpperCase() === ctx.myMaNv.toUpperCase()) matchesMe = true;
    else if (tScope === "ROLE" && String(ctx.user.role_code || "").toUpperCase() === tVal.toUpperCase()) matchesMe = true;

    if (!matchesMe && ctx.scope !== "ALL") return;

    var due = notifParseDate_(r.due_date);
    var diff = due ? notifDaysDiff_(due, ctx.today) : 0;
    if (due && diff > warnDays) return;
    if (due && maxOverdue > 0 && diff < -maxOverdue) return;

    var isOverdueEvent = !!(due && diff < 0);
    if (!isOverdueEvent && sysRetentionDays > 0 && createdMs > 0 && (nowMs - createdMs) >= sysRetentionDays * 86400000) return;

    var baseEventKey = "EVENT|" + String(r.dedup_key || r.id || "");
    var stateKey = isOverdueEvent ? (baseEventKey + "|OVERDUE") : baseEventKey;
    var readAtSec = Number(readIds[stateKey]) || 0;
    if (autoHideReadDays > 0 && readAtSec > 0 && (nowSec - readAtSec) >= autoHideReadDays * 86400) return;

    var sev = String(r.severity || "").trim().toUpperCase();
    if (due) {
      sev = diff < 0 ? "OVERDUE" : (diff <= urgentDays ? "URGENT" : "UPCOMING");
    } else if (!sev) {
      sev = "INFO";
    }

    var actionObj = null;
    try {
      if (r.action_json) actionObj = JSON.parse(String(r.action_json));
    } catch (eA) {}
    var kh = r.ma_kh ? ctx.khByMa[String(r.ma_kh)] : null;
    var nvList = [];
    if (tScope === "STAFF_MA" && tVal) nvList = [tVal];
    else if (tScope === "USER" && ctx.staffById[tVal] && ctx.staffById[tVal].ma_nv) nvList = [ctx.staffById[tVal].ma_nv];
    else if (kh && Array.isArray(kh.ma_nv_list)) nvList = kh.ma_nv_list;

    var evSentMs = isOverdueEvent
      ? notifShiftDayStartMs_(due, 1)
      : (createdMs || (due ? notifShiftDayStartMs_(due, -warnDays) : nowMs));
    out.push({
      id: stateKey,
      state_key: stateKey,
      notif_phase: isOverdueEvent ? "OVERDUE" : "EVENT",
      time_prefix: "",
      category: "TASK_EVENT",
      source_type: String(r.source_type || "TASK_DUE"),
      entity_type: String(r.entity_type || "TASK"),
      entity_id: String(r.entity_id || ""),
      category_label: "Công việc",
      severity: sev,
      days_left: due ? diff : 0,
      due_date: due ? notifIsoDate_(due) : "",
      due_label: due ? notifFmtDmy_(due) : "Thông báo mới",
      sent_at_ms: Math.min(ctx.nowMs || Date.now(), evSentMs),
      title: String(r.title || "Công việc cần xử lý"),
      subtitle: String(r.subtitle || ""),
      ma_kh: String(r.ma_kh || ""),
      ten_kh: kh ? kh.ten_kh : "",
      ma_nv_list: nvList,
      ten_nv: nvList.map(function (mn) { return (ctx.staffByMa[mn] && ctx.staffByMa[mn].ho_ten) || mn; }).join(", "),
      action: actionObj || { type: "ENTITY", entity_type: String(r.entity_type || "TASK"), entity_id: String(r.entity_id || "") }
    });
  });

  return out;
}

function buildNotificationsForUser_(user, opts) {
  opts = opts || {};
  ensureDatabaseSchema_();
  var settings = opts.settings || getNotificationSettings_();
  var ctx = buildNotifContext_(user, opts.scope, settings);

  var rawItems = []
    .concat(collectAccountExpiryNotifs_(ctx))
    .concat(collectTaxDeadlineNotifs_(ctx))
    .concat(collectContractExpiryNotifs_(ctx))
    .concat(collectOverdueDebtNotifs_(ctx))
    .concat(collectPendingPayoutNotifs_(ctx))
    .concat(collectEventNotifs_(ctx));

  var readIds = (ctx.readStore && ctx.readStore.ids) || {};
  var sysRetentionDays = notifNum_(settings && settings.system && settings.system.retention_days, NOTIF_SYSTEM_RETENTION_DAYS_);
  if (ctx.scope === "ALL" && sysRetentionDays > 0) {
    var maxAgeMs = sysRetentionDays * 86400000;
    var nowMsAll = ctx.nowMs || Date.now();
    rawItems = rawItems.filter(function (it) {
      if (!it) return false;
      if (it.category === "ACCOUNT_EXPIRY" || it.category === "CONTRACT_EXPIRY" || it.category === "TAX_DEADLINE") {
        // Giữ cảnh báo quá hạn tối đa 30 ngày sau ngày hết hạn/hạn nộp (không cắt theo ngày bắt đầu cảnh báo)
        return !(typeof it.days_left === "number" && it.days_left < -sysRetentionDays);
      }
      var sentMs = Number(it.sent_at_ms) || 0;
      return !(sentMs > 0 && (nowMsAll - sentMs) >= maxAgeMs);
    });
  }
  var dismissedIds = (ctx.scope === "MINE" && ctx.dismissedStore && ctx.dismissedStore.ids) ? ctx.dismissedStore.ids : {};
  if (ctx.scope === "MINE") {
    rawItems = rawItems.filter(function (it) { return !dismissedIds[it.id]; });
  }
  var summary = {
    total_active: 0,
    unread_count: 0,
    unread_urgent_count: 0,
    overdue_count: 0,
    urgent_count: 0,
    upcoming_count: 0,
    info_count: 0,
    snoozed_count: 0,
    resolved_count: 0,
    by_category: {
      ACCOUNT_EXPIRY: 0,
      TAX_DEADLINE: 0,
      CONTRACT_EXPIRY: 0,
      DEBT_OVERDUE: 0,
      PENDING_PAYOUT: 0,
      TASK_EVENT: 0
    }
  };

  var items = rawItems.map(function (it) {
    var stRes = resolveStateStatus_(ctx.stateMap[it.state_key], ctx.todayIso);
    it.status = stRes.state; // ACTIVE | SNOOZED
    it.snooze_until = (stRes.stateObj && stRes.stateObj.snooze_until) || "";
    it.resolved_by = (stRes.stateObj && stRes.stateObj.updated_by_name) || "";
    it.resolved_at = (stRes.stateObj && stRes.stateObj.updated_at) || "";
    it.resolved_note = (stRes.stateObj && stRes.stateObj.note) || "";
    it.is_read = !!readIds[it.id];

    if (it.status === "ACTIVE") {
      summary.total_active++;
      if (!it.is_read) {
        summary.unread_count++;
        if (it.severity === "OVERDUE" || it.severity === "URGENT") summary.unread_urgent_count++;
      }
      if (it.severity === "OVERDUE") summary.overdue_count++;
      else if (it.severity === "URGENT") summary.urgent_count++;
      else if (it.severity === "INFO") summary.info_count++;
      else summary.upcoming_count++;
      if (summary.by_category[it.category] != null) summary.by_category[it.category]++;
    } else if (it.status === "SNOOZED") {
      summary.snoozed_count++;
    }
    return it;
  });

  items.sort(function (a, b) {
    var stOrder = { ACTIVE: 0, SNOOZED: 1 };
    var sa = stOrder[a.status] != null ? stOrder[a.status] : 9;
    var sb = stOrder[b.status] != null ? stOrder[b.status] : 9;
    if (sa !== sb) return sa - sb;
    var ra = notifSeverityRank_(a.severity);
    var rb = notifSeverityRank_(b.severity);
    if (ra !== rb) return ra - rb;
    if (a.severity === "OVERDUE" || a.severity === "INFO") {
      var ta = Number(a.sent_at_ms) || 0;
      var tb = Number(b.sent_at_ms) || 0;
      if (ta !== tb) return tb - ta;
    }
    var da = Number(a.days_left) || 0;
    var db = Number(b.days_left) || 0;
    if (da !== db) return da - db;
    var ta2 = Number(a.sent_at_ms) || 0;
    var tb2 = Number(b.sent_at_ms) || 0;
    if (ta2 !== tb2) return tb2 - ta2;
    return String(a.title || "").localeCompare(String(b.title || ""), "vi");
  });

  return {
    ok: true,
    scope: ctx.scope,
    is_admin: ctx.isAdmin,
    can_view_debt: ctx.canViewDebt,
    can_view_customer: ctx.canViewCustomer,
    summary: summary,
    items: items,
    staff_options: ctx.isAdmin ? ctx.staffOptions : [],
    server_time: notifFmtDateTime_(new Date())
  };
}

function apiGetNotifications(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var scope = String(params.scope || "ALL").trim().toUpperCase();
  return buildNotificationsForUser_(auth.user, { scope: scope });
}

function apiMarkNotificationsRead(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var userId = notifUserId_(auth.user);
  if (!userId) return { error: "Không xác định được tài khoản người dùng" };

  var store = notifGetReadStore_(userId);
  var nowSec = Math.floor(Date.now() / 1000);
  var rawIds = Array.isArray(params.ids) ? params.ids : (params.id ? [params.id] : []);
  var seenClean = {};
  var cleanIds = [];
  rawIds.forEach(function (id) {
    var s = String(id || "").trim();
    if (s && !seenClean[s]) {
      seenClean[s] = true;
      cleanIds.push(s);
    }
  });
  var markedCount = 0;

  if (params.mark_all) {
    if (cleanIds.length) {
      cleanIds.forEach(function (k) {
        store.ids[k] = nowSec;
        markedCount++;
      });
    } else {
      var cur = buildNotificationsForUser_(auth.user, { scope: params.scope || "ALL" });
      (cur.items || []).forEach(function (it) {
        if (it.status === "ACTIVE") {
          store.ids[it.id] = nowSec;
          markedCount++;
        }
      });
    }
    store.mark_all_at = nowSec;
  } else if (params.unread === true) {
    cleanIds.forEach(function (k) {
      if (store.ids[k]) { delete store.ids[k]; markedCount++; }
    });
  } else {
    cleanIds.forEach(function (k) {
      store.ids[k] = nowSec;
      markedCount++;
    });
  }

  var saveRes = notifSaveReadStore_(userId, store);
  if (!saveRes || !saveRes.ok) {
    return { error: (saveRes && saveRes.error) || "Không lưu được trạng thái đã đọc" };
  }
  return { ok: true, marked: params.mark_all ? (markedCount || "ALL") : markedCount, unread: !!params.unread };
}

function apiDismissNotification(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var userId = notifUserId_(auth.user);
  if (!userId) return { error: "Không xác định được tài khoản người dùng" };

  var rawIds = Array.isArray(params.ids) ? params.ids : (params.id ? [params.id] : []);
  var cleanIds = [];
  var seen = {};
  rawIds.forEach(function (id) {
    var s = String(id || "").trim();
    if (s && !seen[s]) { seen[s] = true; cleanIds.push(s); }
  });
  if (!cleanIds.length) return { error: "Thiếu mã thông báo cần xóa" };

  var store = notifGetDismissedStore_(userId);
  var nowSec = Math.floor(Date.now() / 1000);
  cleanIds.forEach(function (k) { store.ids[k] = nowSec; });
  var saveRes = notifSaveDismissedStore_(userId, store);
  if (!saveRes || !saveRes.ok) {
    return { error: (saveRes && saveRes.error) || "Không lưu được trạng thái xóa thông báo" };
  }
  return { ok: true, dismissed: cleanIds.length };
}

function apiUpdateNotificationState(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;

  var keys = Array.isArray(params.state_keys) ? params.state_keys : (params.state_key ? [params.state_key] : []);
  keys = keys.map(function (k) { return String(k || "").trim(); }).filter(Boolean);
  if (!keys.length) return { error: "Thiếu mã đối tượng thông báo (state_key)" };

  var action = String(params.action || "RESOLVE").trim().toUpperCase();
  if (action !== "RESOLVE" && action !== "UNRESOLVE" && action !== "SNOOZE") {
    return { error: "Thao tác không hợp lệ" };
  }

  var category = String(params.category || "").trim().toUpperCase();
  var note = String(params.note || "").trim().slice(0, 240);
  var snoozeUntil = "";
  if (action === "SNOOZE") {
    var snoozeDays = notifClampInt_(params.snooze_days, 3, 1, 60);
    var targetD = notifStartOfDay_(new Date());
    targetD.setDate(targetD.getDate() + snoozeDays);
    snoozeUntil = notifIsoDate_(targetD);
  }
  var nextStatus = action === "RESOLVE" ? "RESOLVED" : (action === "SNOOZE" ? "SNOOZED" : "ACTIVE");

  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_THONG_BAO_STATE");
    var cKey = colOf_(t, "state_key");
    var idxMap = {};
    for (var i = 0; i < t.values.length; i++) {
      var existingKey = String(t.values[i][cKey] || "").trim();
      if (existingKey) idxMap[existingKey] = i;
    }

    var now = new Date();
    var nowCellText = "'" + Utilities.formatDate(now, TZ_, "yyyy-MM-dd HH:mm:ss");
    var snoozeCellText = snoozeUntil ? ("'" + snoozeUntil) : "";
    var actorId = notifUserId_(auth.user);
    var actorName = String(auth.user.ho_ten || auth.user.username || "").trim();
    var rowsToAppend = [];
    var curMaxNum = 0;
    var cId = colOf_(t, "id");
    t.values.forEach(function (rv) {
      var m = String(rv[cId] || "").match(/^TBS(\d+)$/i);
      if (m && +m[1] > curMaxNum) curMaxNum = +m[1];
    });

    keys.forEach(function (sk) {
      var rowIdx = idxMap[sk];
      if (rowIdx != null && rowIdx >= 0) {
        var row = t.values[rowIdx].slice();
        if (category) setCol_(t, row, "category", category);
        setCol_(t, row, "status", nextStatus);
        setCol_(t, row, "snooze_until", snoozeCellText);
        setCol_(t, row, "note", note);
        setCol_(t, row, "updated_by_id", actorId);
        setCol_(t, row, "updated_by_name", actorName);
        setCol_(t, row, "updated_at", nowCellText);
        t.sh.getRange(rowIdx + 2, 1, 1, t.head.length).setValues([row]);
      } else {
        curMaxNum++;
        var newRow = new Array(t.head.length).fill("");
        setCol_(t, newRow, "id", "TBS" + curMaxNum);
        setCol_(t, newRow, "state_key", sk);
        setCol_(t, newRow, "category", category);
        setCol_(t, newRow, "status", nextStatus);
        setCol_(t, newRow, "snooze_until", snoozeCellText);
        setCol_(t, newRow, "note", note);
        setCol_(t, newRow, "updated_by_id", actorId);
        setCol_(t, newRow, "updated_by_name", actorName);
        setCol_(t, newRow, "updated_at", nowCellText);
        rowsToAppend.push(newRow);
      }
    });

    if (rowsToAppend.length) {
      t.sh.getRange(t.sh.getLastRow() + 1, 1, rowsToAppend.length, t.head.length).setValues(rowsToAppend);
    }
    bumpVer_("DB_THONG_BAO_STATE");

    return {
      ok: true,
      status: nextStatus,
      snooze_until: snoozeUntil,
      updated_by_name: actorName,
      updated_at: notifFmtDateTime_(now),
      count: keys.length
    };
  } finally {
    lock.releaseLock();
  }
}

function getDigestTriggerInfo_() {
  try {
    var triggers = ScriptApp.getProjectTriggers();
    var found = triggers.filter(function (tr) {
      return tr.getHandlerFunction && tr.getHandlerFunction() === NOTIF_DIGEST_HANDLER_;
    });
    return { installed: found.length > 0, count: found.length, auth_ok: true };
  } catch (e) {
    return { installed: false, count: 0, auth_ok: false, error: String(e) };
  }
}

function syncDailyDigestTrigger_(enabled, sendHour) {
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (tr) {
    if (tr.getHandlerFunction && tr.getHandlerFunction() === NOTIF_DIGEST_HANDLER_) {
      ScriptApp.deleteTrigger(tr);
    }
  });
  if (enabled) {
    var hr = notifClampInt_(sendHour, 7, 5, 22);
    ScriptApp.newTrigger(NOTIF_DIGEST_HANDLER_)
      .timeBased()
      .everyDays(1)
      .atHour(hr)
      .create();
  }
  return { ok: true, enabled: !!enabled, send_hour: notifClampInt_(sendHour, 7, 5, 22) };
}

function apiGetNotificationSettings(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (String(auth.user.role_code || "").toUpperCase() !== "ADMIN") {
    return { error: "Chỉ Quản trị viên (Admin) mới được xem cấu hình thông báo" };
  }
  return {
    ok: true,
    settings: getNotificationSettings_(),
    trigger: getDigestTriggerInfo_()
  };
}

function apiSaveNotificationSettings(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (String(auth.user.role_code || "").toUpperCase() !== "ADMIN") {
    return { error: "Chỉ Quản trị viên (Admin) mới được cập nhật cấu hình thông báo" };
  }

  var incoming = params.settings || {};
  var current = getNotificationSettings_();
  var next = notifCloneDefaults_();

  Object.keys(next).forEach(function (k) {
    var src = (incoming[k] && typeof incoming[k] === "object") ? incoming[k] : current[k];
    var cur = (current[k] && typeof current[k] === "object") ? current[k] : {};
    if (!src) return;
    Object.keys(next[k]).forEach(function (subK) {
      var val = (src[subK] !== undefined && src[subK] !== null) ? src[subK] : cur[subK];
      if (val !== undefined && val !== null) {
        if (typeof next[k][subK] === "boolean") next[k][subK] = !!val;
        else if (typeof next[k][subK] === "number") next[k][subK] = notifClampInt_(val, next[k][subK], 0, 365);
        else next[k][subK] = val;
      }
    });
  });
  next.email_digest.send_hour = notifClampInt_(next.email_digest.send_hour, 7, 5, 22);

  PropertiesService.getScriptProperties().setProperty(NOTIF_SETTINGS_PROP_KEY_, JSON.stringify(next));
  bumpVer_("DB_THONG_BAO_STATE");

  var triggerWarning = "";
  var triggerInfo = { installed: false };
  try {
    if (next.email_digest.enabled || getDigestTriggerInfo_().installed) {
      syncDailyDigestTrigger_(next.email_digest.enabled, next.email_digest.send_hour);
    }
    triggerInfo = getDigestTriggerInfo_();
  } catch (eTrig) {
    triggerWarning = "Đã lưu cấu hình, nhưng chưa thể tự động cài Trigger trên GAS (" + String(eTrig) + "). Chủ sở hữu Script vui lòng chạy 1 lần hàm authorizeNotificationServices() trong Apps Script Editor.";
  }

  writeAuditLog_("he_thong", "UPDATE_NOTIF_SETTINGS", "NOTIF_SETTINGS_V1", "Cập nhật cấu hình ngưỡng thông báo & Email đầu ngày", null, next);

  return {
    ok: true,
    settings: next,
    trigger: triggerInfo,
    warning: triggerWarning
  };
}

function buildDigestEmailHtml_(recipientName, items, isAdminAll) {
  var esc = function (s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  };
  var todayStr = notifFmtDmy_(new Date());
  var overdue = items.filter(function (x) { return x.severity === "OVERDUE"; }).length;
  var urgent = items.filter(function (x) { return x.severity === "URGENT"; }).length;

  var rowsHtml = items.slice(0, 30).map(function (it) {
    var badgeBg = it.severity === "OVERDUE" ? "#fee2e2" : (it.severity === "URGENT" ? "#fef3c7" : "#f4f4f5");
    var badgeFg = it.severity === "OVERDUE" ? "#991b1b" : (it.severity === "URGENT" ? "#92400e" : "#27272a");
    var sevTxt = it.severity === "OVERDUE"
      ? "Quá hạn"
      : (it.severity === "URGENT" ? "Khẩn cấp" : (it.severity === "INFO" ? "Thông tin" : "Sắp tới hạn"));
    return '<tr>' +
      '<td style="padding:10px 12px;border-bottom:1px solid #e4e4e7;vertical-align:top">' +
        '<span style="display:inline-block;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:600;background:' + badgeBg + ';color:' + badgeFg + '">' + sevTxt + '</span>' +
        '<div style="font-size:11px;color:#71717a;margin-top:4px">' + esc(it.category_label || "") + '</div>' +
      '</td>' +
      '<td style="padding:10px 12px;border-bottom:1px solid #e4e4e7;vertical-align:top">' +
        '<div style="font-size:13.5px;font-weight:600;color:#111827">' + esc(it.title || "") + '</div>' +
        '<div style="font-size:12.5px;color:#52525b;margin-top:2px">' + esc(it.subtitle || "") + '</div>' +
        (it.ten_nv ? '<div style="font-size:11.5px;color:#71717a;margin-top:3px">Phụ trách: ' + esc(it.ten_nv) + '</div>' : '') +
      '</td>' +
      '<td style="padding:10px 12px;border-bottom:1px solid #e4e4e7;vertical-align:top;white-space:nowrap;text-align:right;font-size:12.5px;font-weight:600;color:#18181b">' +
        esc(it.due_label || "") +
      '</td>' +
    '</tr>';
  }).join("");

  return '<div style="font-family:Inter,Arial,sans-serif;background:#f4f4f5;padding:24px 12px;color:#111827">' +
    '<div style="max-width:680px;margin:0 auto;background:#ffffff;border:1px solid #e4e4e7;border-radius:10px;overflow:hidden">' +
      '<div style="padding:18px 22px;background:#18181b;color:#fafafa">' +
        '<div style="font-size:12px;opacity:0.78">Accounting Center - Nhắc việc đầu ngày (' + esc(todayStr) + ')</div>' +
        '<div style="font-size:18px;font-weight:700;margin-top:4px">' +
          (isAdminAll ? 'Tổng hợp cảnh báo toàn công ty' : ('Xin chào ' + esc(recipientName))) +
        '</div>' +
      '</div>' +
      '<div style="padding:16px 22px;border-bottom:1px solid #e4e4e7;background:#fafafa;font-size:13px;color:#3f3f46">' +
        'Hiện có <strong>' + items.length + ' mục cần xử lý</strong> ' +
        '(Quá hạn: <strong style="color:#dc2626">' + overdue + '</strong>, Khẩn cấp: <strong style="color:#b45309">' + urgent + '</strong>).' +
      '</div>' +
      '<table style="width:100%;border-collapse:collapse">' + rowsHtml + '</table>' +
      (items.length > 30 ? '<div style="padding:12px 22px;font-size:12px;color:#71717a">...và còn ' + (items.length - 30) + ' mục khác trên ứng dụng Accounting Center.</div>' : '') +
      '<div style="padding:14px 22px;background:#fafafa;font-size:12px;color:#71717a;border-top:1px solid #e4e4e7">' +
        'Email tự động từ Accounting Center. Mở ứng dụng web để xem checklist chi tiết và đánh dấu hoàn thành.' +
      '</div>' +
    '</div>' +
  '</div>';
}

function apiSendTestNotificationDigest(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (String(auth.user.role_code || "").toUpperCase() !== "ADMIN") {
    return { error: "Chỉ Quản trị viên (Admin) mới được gửi email thử nghiệm" };
  }
  var toEmail = String(params.email || auth.user.email || "").trim();
  if (!toEmail || toEmail.indexOf("@") < 1) {
    return { error: "Tài khoản của bạn chưa có địa chỉ Email hợp lệ. Vui lòng cập nhật Email tại Hồ sơ cá nhân hoặc nhập Email nhận thử." };
  }
  var settings = getNotificationSettings_();
  var res = buildNotificationsForUser_(auth.user, { scope: "ALL", settings: settings });
  var list = (res.items || []).filter(function (it) { return it.status === "ACTIVE"; });
  if (!list.length) {
    list = [{
      severity: "UPCOMING",
      category_label: "Kiểm tra hệ thống",
      title: "Email thử nghiệm từ Accounting Center",
      subtitle: "Hiện tại không có cảnh báo tồn đọng nào cần xử lý.",
      due_label: notifFmtDmy_(new Date()),
      ten_nv: auth.user.ho_ten || ""
    }];
  }
  var htmlBody = buildDigestEmailHtml_(auth.user.ho_ten || "Quản trị viên", list, true);
  MailApp.sendEmail({
    to: toEmail,
    subject: "[Accounting Center] Thử nghiệm thông báo đầu ngày (" + notifFmtDmy_(new Date()) + ")",
    htmlBody: htmlBody
  });
  return { ok: true, sent_to: toEmail, item_count: list.length };
}

/** Dọn tự động các thông báo hệ thống trong DB_THONG_BAO đã quá hạn lưu trữ (mặc định 30 ngày). */
function purgeExpiredSystemNotifs_(retentionDays) {
  var days = notifNum_(retentionDays, NOTIF_SYSTEM_RETENTION_DAYS_);
  if (days <= 0) return 0;
  var cutoffMs = Date.now() - days * 86400000;
  var sh = getSheet_("DB_THONG_BAO");
  if (!sh) return 0;
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h || "").trim(); });
  var colTao = headers.indexOf("tao_luc");
  var colXoa = headers.indexOf("da_xoa");
  if (colTao < 0 || colXoa < 0) return 0;
  var vals = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var purged = 0;
  for (var i = 0; i < vals.length; i++) {
    var isDel = vals[i][colXoa] === true || String(vals[i][colXoa]).toUpperCase() === "TRUE";
    if (isDel) continue;
    var ms = notifDateTimeMs_(vals[i][colTao]);
    if (ms > 0 && ms <= cutoffMs) {
      sh.getRange(i + 2, colXoa + 1).setValue(true);
      purged++;
    }
  }
  return purged;
}

/** Chạy tự động mỗi sáng qua Time-driven Trigger của Google Apps Script. */
function runDailyNotificationDigestTrigger() {
  var settings = getNotificationSettings_();
  try {
    purgeExpiredSystemNotifs_(settings && settings.system && settings.system.retention_days);
  } catch (ePurge) {}
  if (!settings.email_digest || !settings.email_digest.enabled) return { ok: true, skipped: "disabled" };

  var includeUpcoming = !!settings.email_digest.include_upcoming;
  var adminAll = settings.email_digest.admin_receive_all !== false;
  var staffRows = getSheetObjects_("DB_NHAN_VIEN") || [];
  var sent = 0;

  staffRows.forEach(function (n) {
    var email = String(n.email || "").trim();
    if (!email || email.indexOf("@") < 1) return;
    if (n.is_active === false || String(n.is_active).toUpperCase() === "FALSE") return;
    var stNv = String(n.trang_thai || "").trim().toUpperCase();
    if (stNv === "DA_NGHI" || stNv === "NGHI_VIEC") return;

    var roleCode = String(n.role_code || "SALE").trim().toUpperCase();
    var mockUser = {
      user_id: String(n.id || ""),
      id: String(n.id || ""),
      username: String(n.username || ""),
      ma_nv: String(n.ma_nv || ""),
      ho_ten: String(n.ho_ten || ""),
      email: email,
      role_code: roleCode,
      permissions: buildEffectivePermissions_(roleCode, n.permissions_json)
    };
    var useScope = (roleCode === "ADMIN" && adminAll) ? "ALL" : "MINE";
    var data = buildNotificationsForUser_(mockUser, { scope: useScope, settings: settings });
    var filtered = (data.items || []).filter(function (it) {
      if (it.status !== "ACTIVE") return false;
      if (includeUpcoming) return true;
      return it.severity === "OVERDUE" || it.severity === "URGENT";
    });
    if (!filtered.length) return;

    var htmlBody = buildDigestEmailHtml_(mockUser.ho_ten || mockUser.ma_nv, filtered, useScope === "ALL");
    try {
      MailApp.sendEmail({
        to: email,
        subject: "[Accounting Center] " + filtered.length + " mục cần xử lý ngày " + notifFmtDmy_(new Date()),
        htmlBody: htmlBody
      });
      sent++;
    } catch (eSend) {
      console.error("Daily digest send error for " + email + ":", eSend);
    }
  });

  return { ok: true, sent: sent };
}

/**
 * Chủ sở hữu Script chạy 1 lần trong Apps Script Editor để cấp quyền OAuth cho MailApp & ScriptApp Trigger.
 */
function authorizeNotificationServices() {
  var remaining = MailApp.getRemainingDailyQuota();
  var triggers = ScriptApp.getProjectTriggers();
  return { ok: true, mail_quota_remaining: remaining, trigger_count: triggers.length };
}

