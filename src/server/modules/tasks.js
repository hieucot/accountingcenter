/* ===== MODULE: TASKS & TASK TEMPLATES (QUẢN LÝ CÔNG VIỆC - PHA 1) ===== */

var TASK_VALID_STATUSES_ = ["TODO", "IN_PROGRESS", "WAITING", "DONE", "CANCELLED"];
var TASK_VALID_PRIOS_ = ["LOW", "MEDIUM", "HIGH", "URGENT"];
var TASK_VALID_TYPES_ = ["KE_KHAI_THUE", "GIA_HAN", "HO_SO_PHAP_LY", "CONG_NO", "NOI_BO", "PHAT_SINH"];
var TASK_VALID_CYCLES_ = ["THANG", "QUY", "NAM", "KHONG_DINH_KY"];
var TASK_VALID_DUE_RULES_ = ["NGAY_20_THANG_SAU", "CUOI_THANG_QUY_SAU", "NGAY_31_03_NAM_SAU", "SAU_X_NGAY"];

function taskNormStatus_(v, defVal) {
  var s = String(v || "").trim().toUpperCase();
  return TASK_VALID_STATUSES_.indexOf(s) >= 0 ? s : (defVal || "TODO");
}

function taskNormPrio_(v, defVal) {
  var s = String(v || "").trim().toUpperCase();
  return TASK_VALID_PRIOS_.indexOf(s) >= 0 ? s : (defVal || "MEDIUM");
}

function taskNormType_(v, defVal) {
  var s = String(v || "").trim().toUpperCase();
  return TASK_VALID_TYPES_.indexOf(s) >= 0 ? s : (defVal || "PHAT_SINH");
}

function taskCanManage_(user) {
  if (!user) return false;
  if (String(user.role_code || "").trim().toUpperCase() === "ADMIN") return true;
  return hasPerm_(user, "cong_viec", "manage");
}

function taskTodayIso_() {
  return Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
}

function taskNowStr_() {
  return Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd HH:mm");
}

function taskFmtIso_(v) {
  if (!v) return "";
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ_, "yyyy-MM-dd");
  }
  var s = String(v).trim();
  if (!s) return "";
  var mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (mIso) return mIso[1] + "-" + ("0" + mIso[2]).slice(-2) + "-" + ("0" + mIso[3]).slice(-2);
  var mDmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (mDmy) return mDmy[3] + "-" + ("0" + mDmy[2]).slice(-2) + "-" + ("0" + mDmy[1]).slice(-2);
  var parsed = parseToIsoDate_(s);
  if (parsed && /^\d{4}-\d{2}-\d{2}$/.test(parsed)) return parsed;
  var dt = new Date(s);
  if (!isNaN(dt.getTime())) return Utilities.formatDate(dt, TZ_, "yyyy-MM-dd");
  return "";
}

function taskParseJsonArray_(raw) {
  if (!raw) return [];
  if (Array.isArray(raw)) return raw;
  try {
    var parsed = JSON.parse(String(raw));
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

function taskSanitizeChecklist_(list) {
  var arr = taskParseJsonArray_(list);
  var out = [];
  arr.forEach(function (item, idx) {
    if (!item) return;
    var text = typeof item === "string" ? item.trim() : String(item.text || "").trim();
    if (!text) return;
    out.push({
      id: (typeof item === "object" && item.id) ? String(item.id) : ("c_" + (idx + 1) + "_" + Math.random().toString(36).slice(2, 6)),
      text: text.slice(0, 300),
      done: !!(typeof item === "object" && item.done)
    });
  });
  return out;
}

function taskSanitizeDocs_(list) {
  var arr = taskParseJsonArray_(list);
  var out = [];
  arr.forEach(function (item) {
    if (!item || typeof item !== "object") return;
    var name = String(item.name || "").trim();
    if (!name) return;
    out.push({
      id: String(item.id || ""),
      name: name.slice(0, 260),
      size: String(item.size || ""),
      url: String(item.url || ""),
      uploaded_at: String(item.uploaded_at || "")
    });
  });
  return out;
}

function taskFormatKyLabel_(ky) {
  var s = String(ky || "").trim();
  if (!s) return "";
  var mDay = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (mDay) return "Ngày " + mDay[3] + "/" + mDay[2] + "/" + mDay[1];
  var mMon = s.match(/^(\d{4})-(\d{2})$/);
  if (mMon) return "Tháng " + Number(mMon[2]) + "/" + mMon[1];
  var mQ = s.match(/^(\d{4})-?Q([1-4])$/i);
  if (mQ) return "Quý " + mQ[2] + "/" + mQ[1];
  var mY = s.match(/^(\d{4})$/);
  if (mY) return "Năm " + mY[1];
  return s;
}

function taskExpandTitle_(pattern, ky, khObj) {
  var tpl = String(pattern || "").trim();
  if (!tpl) return "";
  var kyLabel = taskFormatKyLabel_(ky);

  // Luôn gỡ token khách hàng khỏi tiêu đề tự sinh (khách hàng đã hiển thị riêng ở dòng phụ/cột)
  var res = tpl
    .replace(/\s*[-–—]\s*(?:\{TEN_KH\}|\{MA_KH\})/gi, "")
    .replace(/\(\s*(?:\{TEN_KH\}|\{MA_KH\})\s*\)/gi, "")
    .replace(/\{TEN_KH\}|\{MA_KH\}/gi, "")
    .trim();
  var hasKyToken = /\{KY\}/i.test(res);

  // Chuẩn hóa gọn phần ngoặc quanh {KY} nếu kỳ rỗng hoặc tránh lặp "Quý Quý 4/2026"
  if (hasKyToken) {
    if (!kyLabel) {
      res = res.replace(/\(\s*\{KY\}\s*\)/gi, "").replace(/\{KY\}/gi, "");
    } else if (/\(\s*\{KY\}\s*\)/i.test(res)) {
      res = res.replace(/\(\s*\{KY\}\s*\)/gi, "(" + kyLabel + ")");
    } else {
      res = res.replace(/(?:Tháng|Quý|Năm)\s+\{KY\}/gi, "(" + kyLabel + ")")
        .replace(/\{KY\}/gi, "(" + kyLabel + ")");
    }
  } else if (kyLabel) {
    res = res + " (" + kyLabel + ")";
  }

  return res
    .replace(/\(\s*\)/g, "")
    .replace(/\s+[-–—]\s*$/g, "")
    .replace(/^\s*[-–—]\s+/g, "")
    .replace(/\s+[-–—]\s+[-–—]\s+/g, " - ")
    .replace(/\s{2,}/g, " ")
    .trim();
}

function taskDiffIsoDays_(isoLater, isoEarlier) {
  var a = taskFmtIso_(isoLater);
  var b = taskFmtIso_(isoEarlier);
  if (!a || !b) return 0;
  var ma = a.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var mb = b.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!ma || !mb) return 0;
  var da = new Date(Number(ma[1]), Number(ma[2]) - 1, Number(ma[3])).getTime();
  var db = new Date(Number(mb[1]), Number(mb[2]) - 1, Number(mb[3])).getTime();
  return Math.round((da - db) / 86400000);
}

function taskDeriveTaxPeriodCode_(loaiCv, chuKy, ky) {
  if (String(loaiCv || "").toUpperCase() !== "KE_KHAI_THUE") return "";
  var k = String(ky || "").trim().toUpperCase();
  if (!k) return "";
  var mMon = k.match(/^(\d{4})-(\d{2})$/);
  if (mMon) return "GTGT_M_" + mMon[1] + "_" + mMon[2];
  var mQ = k.match(/^(\d{4})-?(Q[1-4])$/);
  if (mQ) return "GTGT_Q_" + mQ[1] + "_" + mQ[2];
  var mY = k.match(/^(\d{4})$/);
  if (mY && String(chuKy || "").toUpperCase() === "NAM") return "BCTC_Y_" + mY[1];
  return "";
}

function taskComputeDueDateFromRule_(rule, ky, soNgayHan, refDate) {
  var base = (refDate instanceof Date && !isNaN(refDate.getTime())) ? new Date(refDate.getTime()) : new Date();
  var r = String(rule || "").trim().toUpperCase();
  var k = String(ky || "").trim().toUpperCase();
  var fmtIso = function (d) {
    return d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
  };

  if (r === "NGAY_20_THANG_SAU") {
    var mMon = k.match(/^(\d{4})-(\d{1,2})$/);
    if (mMon) {
      var yr = Number(mMon[1]);
      var mo = Number(mMon[2]); // 1..12; Date(yr, mo, 20) is 20th of next month
      return fmtIso(new Date(yr, mo, 20));
    }
    return fmtIso(new Date(base.getFullYear(), base.getMonth() + 1, 20));
  }
  if (r === "CUOI_THANG_QUY_SAU") {
    var mQ = k.match(/^(\d{4})-?Q([1-4])$/);
    var qYr = mQ ? Number(mQ[1]) : base.getFullYear();
    var qNum = mQ ? Number(mQ[2]) : (Math.floor(base.getMonth() / 3) + 1);
    if (qNum === 1) return fmtIso(new Date(qYr, 4, 0));      // 30/04
    if (qNum === 2) return fmtIso(new Date(qYr, 7, 0));      // 31/07
    if (qNum === 3) return fmtIso(new Date(qYr, 10, 0));     // 31/10
    return fmtIso(new Date(qYr + 1, 1, 0));                  // 31/01 năm sau
  }
  if (r === "NGAY_31_03_NAM_SAU") {
    var mY = k.match(/^(\d{4})/);
    var fYr = mY ? Number(mY[1]) : (base.getFullYear() - 1);
    return fmtIso(new Date(fYr + 1, 2, 31));
  }
  // Nếu kỳ là ngày phát sinh (YYYY-MM-DD), tính hạn dựa trên ngày phát sinh đó
  var mDay = k.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  var anchor = mDay ? new Date(Number(mDay[1]), Number(mDay[2]) - 1, Number(mDay[3])) : base;
  var days = Math.max(0, parseInt(soNgayHan, 10) || (mDay ? 0 : 7));
  var dt = new Date(anchor.getFullYear(), anchor.getMonth(), anchor.getDate() + days);
  return fmtIso(dt);
}

function taskBuildDedupKey_(mauId, khIdOrMa, ky, taxPeriodCode) {
  var khKey = String(khIdOrMa || "").trim().toUpperCase();
  var tpc = String(taxPeriodCode || "").trim().toUpperCase();
  var mid = String(mauId || "").trim().toUpperCase();
  var kStr = String(ky || "").trim().toUpperCase();
  if (tpc && khKey) return "TAX|" + tpc + "|" + khKey;
  if (mid && khKey && kStr) return "TPL|" + mid + "|" + khKey + "|" + kStr;
  return "";
}

function taskLoadLookupMaps_() {
  var khList = getCustomerIndex_() || [];
  var khById = {};
  var khByMa = {};
  khList.forEach(function (kh) {
    if (kh.id) khById[String(kh.id)] = kh;
    if (kh.ma_kh) khByMa[String(kh.ma_kh).toUpperCase()] = kh;
  });

  var staffRows = getSheetObjects_("DB_NHAN_VIEN") || [];
  var staffByMa = {};
  var staffById = {};
  var staffOptions = [];
  staffRows.forEach(function (n) {
    if (isRowDeleted_(n)) return;
    var stRaw = String(n.trang_thai || "").trim().toUpperCase();
    var isActive = stRaw !== "NGHI_VIEC" && stRaw !== "DA_NGHI";
    var ma = String(n.ma_nv || "").trim();
    var id = String(n.id || "").trim();
    var ten = String(n.ho_ten || ma || id).trim();
    if (!ma && !id) return;
    var parts = ten.split(/\s+/).filter(Boolean);
    var init = parts.length >= 2
      ? (parts[parts.length - 2].charAt(0) + parts[parts.length - 1].charAt(0)).toUpperCase()
      : ten.slice(0, 2).toUpperCase();
    var obj = {
      id: id,
      ma_nv: ma || id,
      ho_ten: ten,
      init: init || "NV",
      role_code: String(n.role_code || "").trim().toUpperCase(),
      chuc_danh: String(n.chuc_danh || "").trim(),
      avatar_url: String(n.avatar_url || "").trim(),
      active: isActive
    };
    if (ma) staffByMa[ma.toUpperCase()] = obj;
    if (id) staffById[id] = obj;
    if (isActive) staffOptions.push(obj);
  });
  staffOptions.sort(function (a, b) { return a.ho_ten.localeCompare(b.ho_ten, "vi"); });

  var groupRows = getSheetObjects_("DB_NHOM_KH") || [];
  var groupsMini = [];
  groupRows.forEach(function (g) {
    if (isRowDeleted_(g)) return;
    groupsMini.push({
      id: String(g.id || "").trim(),
      ma_nhom: String(g.ma_nhom || "").trim(),
      ten_nhom: String(g.ten_nhom || g.ma_nhom || "").trim()
    });
  });

  return {
    khList: khList,
    khById: khById,
    khByMa: khByMa,
    staffByMa: staffByMa,
    staffById: staffById,
    staffOptions: staffOptions,
    groupsMini: groupsMini
  };
}

function taskIsOwnedByUser_(raw, user) {
  if (!raw || !user) return false;
  var myMa = String(user.ma_nv || "").trim().toUpperCase();
  var myId = String(user.user_id || user.id || "").trim();
  var rMa = String(raw.ma_nv || "").trim().toUpperCase();
  var rId = String(raw.nv_id || "").trim();
  if (myMa && rMa && myMa === rMa) return true;
  if (myId && rId && myId === rId) return true;
  if (!rMa && !rId) {
    var actor = String(raw.tao_boi || "").trim().toLowerCase();
    var uname = String(user.username || "").trim().toLowerCase();
    if (uname && actor.indexOf("(" + uname + ")") >= 0) return true;
  }
  return false;
}

function taskIsCreatedByUser_(raw, user) {
  if (!raw || !user) return false;
  var myId = String(user.user_id || user.id || "").trim();
  var rCreatorId = String(raw.tao_boi_id || "").trim();
  if (myId && rCreatorId) return myId === rCreatorId;
  var actor = String(raw.tao_boi || "").trim().toLowerCase();
  var uname = String(user.username || "").trim().toLowerCase();
  if (uname && actor && actor.indexOf("(" + uname + ")") >= 0) return true;
  return false;
}

function taskCanEditCore_(raw, user, canManage) {
  if (canManage) return true;
  if (!raw || !user) return false;
  if (String(raw.batch_id || "").trim() !== "") return false;
  return taskIsCreatedByUser_(raw, user);
}

function taskResolveOriginType_(raw, maps) {
  if (!raw) return "SELF";
  if (String(raw.batch_id || "").trim() !== "") return "ASSIGNED";
  var creatorId = String(raw.tao_boi_id || "").trim();
  var creatorStr = String(raw.tao_boi || "").trim();
  if (!creatorId && !creatorStr) return "SELF";
  var nv = (raw.nv_id && maps.staffById[String(raw.nv_id)]) ||
    (raw.ma_nv && maps.staffByMa[String(raw.ma_nv).toUpperCase()]) || null;
  if (nv && nv.id && creatorId) {
    return String(nv.id) === creatorId ? "SELF" : "ASSIGNED";
  }
  if (nv && nv.ho_ten && creatorStr) {
    return creatorStr.toLowerCase().indexOf(String(nv.ho_ten).toLowerCase()) >= 0 ? "SELF" : "ASSIGNED";
  }
  if (!raw.ma_nv && !raw.nv_id) return "SELF";
  return "ASSIGNED";
}

function taskEnrichItem_(raw, maps, batchStatsMap, user, canManage) {
  var kh = (raw.kh_id && maps.khById[String(raw.kh_id)]) ||
    (raw.ma_kh && maps.khByMa[String(raw.ma_kh).toUpperCase()]) || null;
  var nv = (raw.nv_id && maps.staffById[String(raw.nv_id)]) ||
    (raw.ma_nv && maps.staffByMa[String(raw.ma_nv).toUpperCase()]) || null;
  var chk = taskSanitizeChecklist_(raw.checklist_json);
  var chkDone = chk.filter(function (c) { return c.done; }).length;
  var docsIn = taskSanitizeDocs_(raw.docs_in_json);
  var docsDone = taskSanitizeDocs_(raw.docs_done_json);
  var st = taskNormStatus_(raw.trang_thai, "TODO");
  var bid = String(raw.batch_id || "").trim();
  var bStats = (bid && batchStatsMap && batchStatsMap[bid]) ? batchStatsMap[bid] : null;
  var hanIso = taskFmtIso_(raw.han_hoan_thanh);
  var doneAtStr = String(raw.ngay_hoan_thanh || "").trim();
  var doneIso = taskFmtIso_(doneAtStr);
  var lateDays = (st === "DONE" && hanIso && doneIso) ? Math.max(0, taskDiffIsoDays_(doneIso, hanIso)) : 0;
  var canEditCore = user ? taskCanEditCore_(raw, user, !!canManage) : true;
  var isSelfCreated = !!(user && taskIsCreatedByUser_(raw, user) && !bid);
  return {
    id: String(raw.id || "").trim(),
    tieu_de: String(raw.tieu_de || "").trim(),
    mo_ta: String(raw.mo_ta || "").trim(),
    loai_cv: taskNormType_(raw.loai_cv, "PHAT_SINH"),
    mau_id: String(raw.mau_id || "").trim(),
    batch_id: bid,
    batch_type: String(raw.batch_type || "").trim().toUpperCase(),
    kh_id: kh ? String(kh.id || "") : String(raw.kh_id || "").trim(),
    ma_kh: kh ? String(kh.ma_kh || "") : String(raw.ma_kh || "").trim(),
    ten_kh: kh ? String(kh.ten_kh || "") : "",
    mst: kh ? String(kh.mst || "") : "",
    ma_nv: nv ? String(nv.ma_nv || "") : String(raw.ma_nv || "").trim(),
    nv_id: nv ? String(nv.id || "") : String(raw.nv_id || "").trim(),
    ten_nv: nv ? String(nv.ho_ten || "") : "",
    nv_init: nv ? String(nv.init || "") : "",
    ky: String(raw.ky || "").trim(),
    ky_label: taskFormatKyLabel_(raw.ky),
    tax_period_code: String(raw.tax_period_code || "").trim(),
    trang_thai: st,
    uu_tien: taskNormPrio_(raw.uu_tien, "MEDIUM"),
    ngay_bat_dau: taskFmtIso_(raw.ngay_bat_dau),
    han_hoan_thanh: hanIso,
    ngay_hoan_thanh: doneAtStr,
    ngay_hoan_thanh_iso: doneIso,
    late_days: lateDays,
    is_completed_late: lateDays > 0,
    checklist: chk,
    checklist_done: chkDone,
    checklist_total: chk.length,
    docs_in: docsIn,
    docs_done: docsDone,
    ghi_chu: String(raw.ghi_chu || "").trim(),
    dedup_key: String(raw.dedup_key || "").trim(),
    batch_stats: bStats,
    tao_luc: raw.tao_luc instanceof Date ? Utilities.formatDate(raw.tao_luc, TZ_, "dd/MM/yyyy HH:mm") : String(raw.tao_luc || ""),
    tao_luc_iso: taskFmtIso_(raw.tao_luc),
    tao_boi: String(raw.tao_boi || "").trim(),
    tao_boi_id: String(raw.tao_boi_id || "").trim(),
    origin_type: taskResolveOriginType_(raw, maps),
    is_self_created: isSelfCreated,
    can_edit_core: canEditCore,
    is_assigned_locked: !canEditCore
  };
}

function taskSyncSingleNotif_(taskObj, khObj, nvObj, actor) {
  try {
    if (!taskObj || !taskObj.id) return;
    var st = taskNormStatus_(taskObj.trang_thai, "TODO");
    if (st === "DONE" || st === "CANCELLED") {
      closeNotificationsByEntity_("TASK", taskObj.id);
      return;
    }
    var targetScope = "ROLE";
    var targetValue = "ADMIN";
    if (nvObj && nvObj.id) {
      targetScope = "USER";
      targetValue = nvObj.id;
    } else if (taskObj.ma_nv) {
      targetScope = "STAFF_MA";
      targetValue = taskObj.ma_nv;
    }
    var subParts = [];
    if (khObj && khObj.ten_kh) subParts.push(khObj.ten_kh);
    if (nvObj && nvObj.ho_ten) subParts.push("Phụ trách: " + nvObj.ho_ten);
    if (taskObj.han_hoan_thanh) subParts.push("Hạn " + formatDmyStr_(taskObj.han_hoan_thanh));
    pushNotification_({
      source_type: "TASK_DUE",
      dedup_key: "TASK|" + taskObj.id,
      severity: taskObj.uu_tien === "URGENT" ? "URGENT" : (taskObj.han_hoan_thanh ? "UPCOMING" : "INFO"),
      title: taskObj.tieu_de + (khObj && khObj.ten_kh && taskObj.tieu_de.indexOf(khObj.ten_kh) < 0 ? (" - " + khObj.ten_kh) : ""),
      subtitle: subParts.join(" - "),
      target_scope: targetScope,
      target_value: targetValue,
      entity_type: "TASK",
      entity_id: taskObj.id,
      ma_kh: taskObj.ma_kh || "",
      due_date: taskObj.han_hoan_thanh || "",
      action: { type: "ENTITY", entity_type: "TASK", entity_id: taskObj.id, page: "cong-viec" },
      is_closed: false,
      actor: actor
    });
  } catch (eNotif) {
    console.warn("taskSyncSingleNotif_ warn:", eNotif);
  }
}

/* ===== PUBLIC APIs: TASKS ===== */

function apiGetTasks(params) {
  var auth = requirePermission_(params, "cong_viec", "view");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  params = params || {};

  var user = auth.user;
  var canManage = taskCanManage_(user);
  var reqScope = String(params.scope || (canManage ? "ALL" : "MINE")).trim().toUpperCase();
  var effScope = (canManage && reqScope === "ALL") ? "ALL" : "MINE";
  var maps = taskLoadLookupMaps_();

  var rawTasks = (getSheetObjects_("DB_CONG_VIEC") || []).filter(function (r) {
    return !isRowDeleted_(r) && String(r.id || "").trim() !== "";
  });

  // Tính batch_stats toàn cục trước khi lọc phạm vi
  var batchStatsMap = {};
  rawTasks.forEach(function (r) {
    var bid = String(r.batch_id || "").trim();
    if (!bid) return;
    var st = taskNormStatus_(r.trang_thai, "TODO");
    if (st === "CANCELLED") return;
    if (!batchStatsMap[bid]) batchStatsMap[bid] = { total: 0, done: 0, members: [] };
    batchStatsMap[bid].total++;
    if (st === "DONE") batchStatsMap[bid].done++;
    var nv = (r.nv_id && maps.staffById[String(r.nv_id)]) || (r.ma_nv && maps.staffByMa[String(r.ma_nv).toUpperCase()]) || null;
    batchStatsMap[bid].members.push({
      id: String(r.id || ""),
      ma_nv: nv ? nv.ma_nv : String(r.ma_nv || ""),
      ten_nv: nv ? nv.ho_ten : String(r.ma_nv || "Chưa gán"),
      trang_thai: st
    });
  });

  var scopedRaw = rawTasks.filter(function (r) {
    if (effScope === "ALL") return true;
    return taskIsOwnedByUser_(r, user);
  });

  var items = scopedRaw.map(function (r) {
    return taskEnrichItem_(r, maps, batchStatsMap, user, canManage);
  });

  // Sắp xếp mặc định: chưa xong lên trước, theo hạn gần nhất
  items.sort(function (a, b) {
    var aDone = (a.trang_thai === "DONE" || a.trang_thai === "CANCELLED") ? 1 : 0;
    var bDone = (b.trang_thai === "DONE" || b.trang_thai === "CANCELLED") ? 1 : 0;
    if (aDone !== bDone) return aDone - bDone;
    var dA = a.han_hoan_thanh || "9999-12-31";
    var dB = b.han_hoan_thanh || "9999-12-31";
    if (dA !== dB) return dA.localeCompare(dB);
    return b.id.localeCompare(a.id);
  });

  var todayIso = taskTodayIso_();
  var summary = { total: 0, overdue: 0, active: 0, waiting: 0, done: 0, cancelled: 0 };
  items.forEach(function (it) {
    if (it.trang_thai === "CANCELLED") {
      summary.cancelled++;
      return;
    }
    summary.total++;
    if (it.trang_thai === "DONE") {
      summary.done++;
    } else {
      if (it.han_hoan_thanh && it.han_hoan_thanh < todayIso) summary.overdue++;
      if (it.trang_thai === "WAITING") summary.waiting++;
      else summary.active++;
    }
  });

  var templates = (getSheetObjects_("DB_MAU_CONG_VIEC") || []).filter(function (m) {
    return !isRowDeleted_(m) && String(m.id || "").trim() !== "";
  }).map(function (m) {
    return {
      id: String(m.id || "").trim(),
      ten_mau: String(m.ten_mau || "").trim(),
      tieu_de_mau: String(m.tieu_de_mau || "").trim(),
      loai_cv: taskNormType_(m.loai_cv, "KE_KHAI_THUE"),
      chu_ky: String(m.chu_ky || "KHONG_DINH_KY").trim().toUpperCase(),
      ap_dung_cho: String(m.ap_dung_cho || "KHACH_HANG").trim().toUpperCase(),
      uu_tien_mac_dinh: taskNormPrio_(m.uu_tien_mac_dinh, "MEDIUM"),
      quy_tac_han: String(m.quy_tac_han || "SAU_X_NGAY").trim().toUpperCase(),
      so_ngay_han: parseInt(m.so_ngay_han, 10) || 7,
      mo_ta_mau: String(m.mo_ta_mau || "").trim(),
      hoat_dong: !(m.hoat_dong === false || String(m.hoat_dong).toUpperCase() === "FALSE")
    };
  });

  var customersMini = maps.khList.filter(function (kh) {
    return kh && !kh.bo_theo_doi;
  }).map(function (kh) {
    return {
      id: String(kh.id || ""),
      ma_kh: String(kh.ma_kh || ""),
      ten_kh: String(kh.ten_kh || ""),
      mst: String(kh.mst || ""),
      ke_khai_gtgt: String(kh.ke_khai_gtgt || "").trim().toUpperCase(),
      nhom_id: String(kh.nhom_id || ""),
      trang_thai: String(kh.trang_thai || ""),
      assigned_nv: (Array.isArray(kh.ma_nv_list) && kh.ma_nv_list.length) ? String(kh.ma_nv_list[0]) : ""
    };
  }).sort(function (a, b) { return a.ten_kh.localeCompare(b.ten_kh, "vi"); });

  return {
    ok: true,
    scope: effScope,
    can_manage: canManage,
    today_iso: todayIso,
    summary: summary,
    items: items,
    templates: templates,
    staff_options: maps.staffOptions,
    customers_mini: customersMini,
    groups_mini: maps.groupsMini
  };
}

function apiSaveTask(payload) {
  payload = payload || {};
  var isEdit = !!String(payload.id || "").trim();
  var auth = requirePermission_(payload, "cong_viec", isEdit ? "edit" : "create");
  if (auth.error) return auth;
  ensureDatabaseSchema_();

  var tieuDe = String(payload.tieu_de || "").trim();
  if (!tieuDe) return { error: "Vui lòng nhập tiêu đề công việc." };

  var user = auth.user;
  var canManage = taskCanManage_(user);
  var maps = taskLoadLookupMaps_();

  var khObj = null;
  if (payload.kh_id && maps.khById[String(payload.kh_id)]) khObj = maps.khById[String(payload.kh_id)];
  else if (payload.ma_kh && maps.khByMa[String(payload.ma_kh).toUpperCase()]) khObj = maps.khByMa[String(payload.ma_kh).toUpperCase()];

  var nvObj = null;
  var reqNv = String(payload.ma_nv || "").trim();
  var reqNvId = String(payload.nv_id || "").trim();
  if (!canManage && !isEdit && !reqNv && !reqNvId) {
    reqNv = String(user.ma_nv || "").trim();
    reqNvId = String(user.user_id || user.id || "").trim();
  }
  if (reqNvId && maps.staffById[reqNvId]) nvObj = maps.staffById[reqNvId];
  else if (reqNv && maps.staffByMa[reqNv.toUpperCase()]) nvObj = maps.staffByMa[reqNv.toUpperCase()];

  var loaiCv = taskNormType_(payload.loai_cv, "PHAT_SINH");
  var ky = String(payload.ky || "").trim();
  var taxPeriodCode = String(payload.tax_period_code || "").trim() || taskDeriveTaxPeriodCode_(loaiCv, "", ky);
  var mauId = String(payload.mau_id || "").trim();
  var trangThai = taskNormStatus_(payload.trang_thai, "TODO");
  var uuTien = taskNormPrio_(payload.uu_tien, "MEDIUM");
  var ngayBatDau = taskFmtIso_(payload.ngay_bat_dau) || taskTodayIso_();
  var hanHoanThanh = taskFmtIso_(payload.han_hoan_thanh);
  var checklist = taskSanitizeChecklist_(payload.checklist !== undefined ? payload.checklist : payload.checklist_json);
  var docsIn = payload.docs_in !== undefined ? taskSanitizeDocs_(payload.docs_in) : null;
  var docsDone = payload.docs_done !== undefined ? taskSanitizeDocs_(payload.docs_done) : null;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var t = readTable_("DB_CONG_VIEC");
    var now = new Date();
    var actor = getCurrentActor_("");
    var khIdVal = khObj ? String(khObj.id || "") : String(payload.kh_id || "").trim();
    var maKhVal = khObj ? String(khObj.ma_kh || "") : String(payload.ma_kh || "").trim();
    var maNvVal = nvObj ? String(nvObj.ma_nv || "") : reqNv;
    var nvIdVal = nvObj ? String(nvObj.id || "") : reqNvId;
    var dedupKey = taskBuildDedupKey_(mauId, khIdVal || maKhVal, ky, taxPeriodCode);

    if (isEdit) {
      var editId = String(payload.id).trim();
      var idx = findRowIdx_(t, "id", editId);
      if (idx < 0) return { error: "Không tìm thấy công việc " + editId };
      var row = t.values[idx].slice();
      var rawObj = {};
      t.head.forEach(function (h, ci) { rawObj[h] = row[ci]; });
      if (!canManage && !taskIsOwnedByUser_(rawObj, user)) {
        return { error: "Bạn chỉ được chỉnh sửa công việc do mình phụ trách hoặc khởi tạo.", forbidden: true };
      }
      var oldStatus = taskNormStatus_(rawObj.trang_thai, "TODO");
      var canEditCore = taskCanEditCore_(rawObj, user, canManage);
      if (!canEditCore) {
        var coreChanged =
          (tieuDe !== String(rawObj.tieu_de || "").trim()) ||
          (String(payload.mo_ta !== undefined ? payload.mo_ta : (rawObj.mo_ta || "")).trim() !== String(rawObj.mo_ta || "").trim()) ||
          (loaiCv !== taskNormType_(rawObj.loai_cv, "PHAT_SINH")) ||
          (mauId !== String(rawObj.mau_id || "").trim()) ||
          (khIdVal !== String(rawObj.kh_id || "").trim()) ||
          (maKhVal !== String(rawObj.ma_kh || "").trim()) ||
          (ky !== String(rawObj.ky || "").trim()) ||
          (uuTien !== taskNormPrio_(rawObj.uu_tien, "MEDIUM")) ||
          (hanHoanThanh !== taskFmtIso_(rawObj.han_hoan_thanh));
        if (coreChanged) {
          return { error: "Công việc do quản lý giao chỉ cho phép cập nhật trạng thái, checklist và ghi chú kết quả.", forbidden: true };
        }
      } else {
        setCol_(t, row, "tieu_de", tieuDe);
        setCol_(t, row, "mo_ta", String(payload.mo_ta || "").trim());
        setCol_(t, row, "loai_cv", loaiCv);
        setCol_(t, row, "mau_id", mauId);
        setCol_(t, row, "kh_id", khIdVal);
        setCol_(t, row, "ma_kh", maKhVal);
        setCol_(t, row, "ky", ky);
        setCol_(t, row, "tax_period_code", taxPeriodCode);
        if (canManage || !rawObj.ma_nv) {
          setCol_(t, row, "ma_nv", maNvVal);
          setCol_(t, row, "nv_id", nvIdVal);
        }
        setCol_(t, row, "uu_tien", uuTien);
        setCol_(t, row, "ngay_bat_dau", ngayBatDau);
        setCol_(t, row, "han_hoan_thanh", hanHoanThanh);
        if (dedupKey) setCol_(t, row, "dedup_key", dedupKey);
      }
      setCol_(t, row, "trang_thai", trangThai);
      if (trangThai === "DONE" && oldStatus !== "DONE") {
        setCol_(t, row, "ngay_hoan_thanh", taskNowStr_());
      } else if (trangThai !== "DONE") {
        setCol_(t, row, "ngay_hoan_thanh", "");
      }
      if (payload.checklist !== undefined || payload.checklist_json !== undefined) {
        setCol_(t, row, "checklist_json", JSON.stringify(checklist));
      }
      if (docsIn !== null) setCol_(t, row, "docs_in_json", JSON.stringify(docsIn));
      if (docsDone !== null) setCol_(t, row, "docs_done_json", JSON.stringify(docsDone));
      if (payload.ghi_chu !== undefined) setCol_(t, row, "ghi_chu", String(payload.ghi_chu || "").trim());
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", actor);
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
      bumpVer_("DB_CONG_VIEC");

      var savedObj = {};
      t.head.forEach(function (h, ci) { savedObj[h] = row[ci]; });
      taskSyncSingleNotif_(savedObj, khObj, nvObj, actor);
      writeAuditLog_("cong_viec", "update", editId, "Cập nhật công việc: " + tieuDe, { trang_thai: oldStatus }, { trang_thai: trangThai });
      return { ok: true, id: editId, item: taskEnrichItem_(savedObj, maps, null, user, canManage) };
    }

    var newId = nextId_(t, { key: "id", prefix: "CV" });
    var newRow = new Array(t.head.length).fill("");
    setCol_(t, newRow, "id", newId);
    setCol_(t, newRow, "tieu_de", tieuDe);
    setCol_(t, newRow, "mo_ta", String(payload.mo_ta || "").trim());
    setCol_(t, newRow, "loai_cv", loaiCv);
    setCol_(t, newRow, "mau_id", mauId);
    setCol_(t, newRow, "batch_id", "");
    setCol_(t, newRow, "batch_type", "");
    setCol_(t, newRow, "kh_id", khIdVal);
    setCol_(t, newRow, "ma_kh", maKhVal);
    setCol_(t, newRow, "ky", ky);
    setCol_(t, newRow, "tax_period_code", taxPeriodCode);
    setCol_(t, newRow, "ma_nv", maNvVal);
    setCol_(t, newRow, "nv_id", nvIdVal);
    setCol_(t, newRow, "trang_thai", trangThai);
    setCol_(t, newRow, "uu_tien", uuTien);
    setCol_(t, newRow, "ngay_bat_dau", ngayBatDau);
    setCol_(t, newRow, "han_hoan_thanh", hanHoanThanh);
    setCol_(t, newRow, "ngay_hoan_thanh", trangThai === "DONE" ? taskNowStr_() : "");
    setCol_(t, newRow, "checklist_json", JSON.stringify(checklist));
    setCol_(t, newRow, "docs_in_json", JSON.stringify(docsIn || []));
    setCol_(t, newRow, "docs_done_json", JSON.stringify(docsDone || []));
    setCol_(t, newRow, "ghi_chu", String(payload.ghi_chu || "").trim());
    setCol_(t, newRow, "dedup_key", dedupKey);
    setCol_(t, newRow, "tao_luc", now);
    setCol_(t, newRow, "tao_boi", actor);
    setCol_(t, newRow, "tao_boi_id", String(user.user_id || user.id || "").trim());
    setCol_(t, newRow, "sua_luc", now);
    setCol_(t, newRow, "sua_boi", actor);
    setCol_(t, newRow, "da_xoa", false);

    var nextRowNum = Math.max(2, t.sh.getLastRow() + 1);
    t.sh.getRange(nextRowNum, 1, 1, t.head.length).setValues([newRow]);
    bumpVer_("DB_CONG_VIEC");

    var createdObj = {};
    t.head.forEach(function (h, ci) { createdObj[h] = newRow[ci]; });
    taskSyncSingleNotif_(createdObj, khObj, nvObj, actor);
    writeAuditLog_("cong_viec", "create", newId, "Tạo công việc mới: " + tieuDe, null, { ma_kh: maKhVal, ma_nv: maNvVal, han_hoan_thanh: hanHoanThanh });
    return { ok: true, id: newId, item: taskEnrichItem_(createdObj, maps, null, user, canManage) };
  } finally {
    lock.releaseLock();
  }
}

function apiUpdateTaskQuick(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, "cong_viec", "edit");
  if (auth.error) return auth;
  ensureDatabaseSchema_();

  var id = String(payload.id || "").trim();
  if (!id) return { error: "Thiếu mã công việc." };

  var user = auth.user;
  var canManage = taskCanManage_(user);
  var maps = taskLoadLookupMaps_();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var t = readTable_("DB_CONG_VIEC");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy công việc " + id };
    var row = t.values[idx].slice();
    var rawObj = {};
    t.head.forEach(function (h, ci) { rawObj[h] = row[ci]; });
    if (isRowDeleted_(rawObj)) return { error: "Công việc đã bị xóa." };
    if (!canManage && !taskIsOwnedByUser_(rawObj, user)) {
      return { error: "Bạn không có quyền cập nhật công việc này.", forbidden: true };
    }

    var now = new Date();
    var actor = getCurrentActor_("");
    var oldStatus = taskNormStatus_(rawObj.trang_thai, "TODO");
    var statusChanged = false;
    var notifNeedSync = false;

    if (payload.trang_thai !== undefined) {
      var nextSt = taskNormStatus_(payload.trang_thai, oldStatus);
      setCol_(t, row, "trang_thai", nextSt);
      if (nextSt === "DONE" && oldStatus !== "DONE") setCol_(t, row, "ngay_hoan_thanh", taskNowStr_());
      else if (nextSt !== "DONE") setCol_(t, row, "ngay_hoan_thanh", "");
      if (nextSt !== oldStatus) {
        statusChanged = true;
        notifNeedSync = true;
      }
    }
    var canEditCoreQ = taskCanEditCore_(rawObj, user, canManage);
    if (!canEditCoreQ && (payload.han_hoan_thanh !== undefined || payload.uu_tien !== undefined)) {
      return { error: "Không thể tự thay đổi hạn hoàn thành hoặc mức ưu tiên của công việc được giao.", forbidden: true };
    }
    if (payload.uu_tien !== undefined) {
      setCol_(t, row, "uu_tien", taskNormPrio_(payload.uu_tien, rawObj.uu_tien || "MEDIUM"));
    }
    if (payload.han_hoan_thanh !== undefined) {
      setCol_(t, row, "han_hoan_thanh", taskFmtIso_(payload.han_hoan_thanh));
      notifNeedSync = true;
    }
    if (payload.ghi_chu !== undefined) {
      setCol_(t, row, "ghi_chu", String(payload.ghi_chu || "").trim());
    }
    if (payload.checklist !== undefined) {
      setCol_(t, row, "checklist_json", JSON.stringify(taskSanitizeChecklist_(payload.checklist)));
    }
    if (payload.docs_in !== undefined) {
      setCol_(t, row, "docs_in_json", JSON.stringify(taskSanitizeDocs_(payload.docs_in)));
    }
    if (payload.docs_done !== undefined) {
      setCol_(t, row, "docs_done_json", JSON.stringify(taskSanitizeDocs_(payload.docs_done)));
    }
    if (payload.ma_nv !== undefined && canManage) {
      var nvKey = String(payload.ma_nv || "").trim();
      var nvObjNew = nvKey ? (maps.staffByMa[nvKey.toUpperCase()] || maps.staffById[nvKey] || null) : null;
      setCol_(t, row, "ma_nv", nvObjNew ? nvObjNew.ma_nv : nvKey);
      setCol_(t, row, "nv_id", nvObjNew ? nvObjNew.id : "");
      notifNeedSync = true;
    }

    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", actor);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_CONG_VIEC");

    var updatedObj = {};
    t.head.forEach(function (h, ci) { updatedObj[h] = row[ci]; });
    if (notifNeedSync) {
      var khObj = (updatedObj.kh_id && maps.khById[String(updatedObj.kh_id)]) || (updatedObj.ma_kh && maps.khByMa[String(updatedObj.ma_kh).toUpperCase()]) || null;
      var nvObj = (updatedObj.nv_id && maps.staffById[String(updatedObj.nv_id)]) || (updatedObj.ma_nv && maps.staffByMa[String(updatedObj.ma_nv).toUpperCase()]) || null;
      taskSyncSingleNotif_(updatedObj, khObj, nvObj, actor);
    }
    if (statusChanged) {
      writeAuditLog_("cong_viec", "status", id, "Đổi trạng thái " + id + ": " + oldStatus + " -> " + updatedObj.trang_thai, { trang_thai: oldStatus }, { trang_thai: updatedObj.trang_thai });
    }
    return { ok: true, id: id, item: taskEnrichItem_(updatedObj, maps, null, user, canManage) };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteTask(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, "cong_viec", "delete");
  if (auth.error) return auth;
  ensureDatabaseSchema_();

  var id = String(payload.id || "").trim();
  if (!id) return { error: "Thiếu mã công việc cần xóa." };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận." };
  try {
    var t = readTable_("DB_CONG_VIEC");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy công việc " + id };
    var row = t.values[idx].slice();
    var rawObjDel = {};
    t.head.forEach(function (h, ci) { rawObjDel[h] = row[ci]; });
    var canManageDel = taskCanManage_(auth.user);
    if (!canManageDel && !taskCanEditCore_(rawObjDel, auth.user, false)) {
      return { error: "Không thể xóa công việc do quản lý giao.", forbidden: true };
    }
    var cTitle = colOf_(t, "tieu_de");
    var title = cTitle >= 0 ? String(row[cTitle] || "") : id;
    setCol_(t, row, "da_xoa", true);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", getCurrentActor_(""));
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_CONG_VIEC");
    closeNotificationsByEntity_("TASK", id);
    writeAuditLog_("cong_viec", "delete", id, "Xóa công việc: " + title, null, null);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

function apiBulkUpdateTasks(payload) {
  payload = payload || {};
  var action = String(payload.action || "").trim().toUpperCase();
  var needPerm = action === "DELETE" ? "delete" : "edit";
  var auth = requirePermission_(payload, "cong_viec", needPerm);
  if (auth.error) return auth;
  ensureDatabaseSchema_();

  var ids = Array.isArray(payload.ids) ? payload.ids.map(function (x) { return String(x || "").trim(); }).filter(Boolean) : [];
  if (!ids.length) return { error: "Chưa chọn công việc nào." };

  var user = auth.user;
  var canManage = taskCanManage_(user);
  if (action === "STAFF" && !canManage) {
    return { error: "Chỉ quản lý mới được phân công lại nhân viên hàng loạt.", forbidden: true };
  }
  var maps = taskLoadLookupMaps_();
  var idSet = {};
  ids.forEach(function (id) { idSet[id] = true; });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận." };
  try {
    var t = readTable_("DB_CONG_VIEC");
    var cId = colOf_(t, "id");
    var now = new Date();
    var actor = getCurrentActor_("");
    var updatedCount = 0;
    var closeIds = [];
    var pushPayloads = [];

    var nextStatus = action === "STATUS" ? taskNormStatus_(payload.trang_thai, "") : "";
    if (action === "STATUS" && !nextStatus) return { error: "Trạng thái không hợp lệ." };
    var nextNvObj = null;
    var nextNvMa = "";
    if (action === "STAFF") {
      nextNvMa = String(payload.ma_nv || "").trim();
      if (nextNvMa) nextNvObj = maps.staffByMa[nextNvMa.toUpperCase()] || maps.staffById[nextNvMa] || null;
    }

    for (var i = 0; i < t.values.length; i++) {
      var row = t.values[i];
      var rid = cId >= 0 ? String(row[cId] || "").trim() : "";
      if (!rid || !idSet[rid]) continue;
      var rawObj = {};
      t.head.forEach(function (h, ci) { rawObj[h] = row[ci]; });
      if (isRowDeleted_(rawObj)) continue;
      if (!canManage && !taskIsOwnedByUser_(rawObj, user)) continue;

      if (action === "DELETE") {
        if (!canManage && !taskCanEditCore_(rawObj, user, false)) continue;
        setCol_(t, row, "da_xoa", true);
        closeIds.push(rid);
      } else if (action === "STATUS") {
        setCol_(t, row, "trang_thai", nextStatus);
        if (nextStatus === "DONE") setCol_(t, row, "ngay_hoan_thanh", taskNowStr_());
        else setCol_(t, row, "ngay_hoan_thanh", "");
        if (nextStatus === "DONE" || nextStatus === "CANCELLED") closeIds.push(rid);
      } else if (action === "STAFF") {
        var finalMa = nextNvObj ? nextNvObj.ma_nv : nextNvMa;
        var finalId = nextNvObj ? nextNvObj.id : "";
        setCol_(t, row, "ma_nv", finalMa);
        setCol_(t, row, "nv_id", finalId);
        var stCur = taskNormStatus_(rawObj.trang_thai, "TODO");
        if (stCur !== "DONE" && stCur !== "CANCELLED" && (finalId || finalMa)) {
          var khObj = (rawObj.kh_id && maps.khById[String(rawObj.kh_id)]) || (rawObj.ma_kh && maps.khByMa[String(rawObj.ma_kh).toUpperCase()]) || null;
          pushPayloads.push({
            source_type: "TASK_DUE",
            dedup_key: "TASK|" + rid,
            title: String(rawObj.tieu_de || "Công việc"),
            subtitle: (khObj ? khObj.ten_kh + " - " : "") + "Phụ trách: " + (nextNvObj ? nextNvObj.ho_ten : finalMa),
            target_scope: finalId ? "USER" : "STAFF_MA",
            target_value: finalId || finalMa,
            entity_type: "TASK",
            entity_id: rid,
            ma_kh: String(rawObj.ma_kh || ""),
            due_date: taskFmtIso_(rawObj.han_hoan_thanh),
            action: { type: "ENTITY", entity_type: "TASK", entity_id: rid, page: "cong-viec" },
            is_closed: false,
            actor: actor
          });
        }
      }
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", actor);
      updatedCount++;
    }

    if (updatedCount > 0 && t.values.length > 0) {
      t.sh.getRange(2, 1, t.values.length, t.head.length).setValues(t.values);
      bumpVer_("DB_CONG_VIEC");
    }
    if (closeIds.length) closeNotificationsByEntitiesBatch_("TASK", closeIds);
    if (pushPayloads.length) pushNotificationsBatch_(pushPayloads);
    writeAuditLog_("cong_viec", "bulk_" + action.toLowerCase(), ids.slice(0, 10).join(","), "Thao tác hàng loạt (" + action + ") cho " + updatedCount + " công việc", null, { count: updatedCount });
    return { ok: true, count: updatedCount };
  } finally {
    lock.releaseLock();
  }
}

/* ===== BATCH CREATION: BY CUSTOMERS & BY STAFF ===== */

function apiPreviewBatchTasksByCustomers(params) {
  var auth = requirePermission_(params, "cong_viec", "manage");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  params = params || {};

  var mode = String(params.mode || "TAX_MONTHLY").trim().toUpperCase();
  var mauId = String(params.mau_id || "").trim();
  var ky = String(params.ky || "").trim();
  var nhomId = String(params.nhom_id || "").trim();
  var filterMaNv = String(params.filter_ma_nv || "").trim().toUpperCase();
  var overrideNv = String(params.override_ma_nv || "").trim();

  var tpl = null;
  if (mauId) {
    var allTpls = getSheetObjects_("DB_MAU_CONG_VIEC") || [];
    for (var ti = 0; ti < allTpls.length; ti++) {
      if (!isRowDeleted_(allTpls[ti]) && String(allTpls[ti].id || "").trim() === mauId) {
        tpl = allTpls[ti];
        break;
      }
    }
  }

  var loaiCv = taskNormType_(params.loai_cv || (tpl && tpl.loai_cv), "KE_KHAI_THUE");
  var chuKy = String(params.chu_ky || (tpl && tpl.chu_ky) || "").trim().toUpperCase();
  var titlePattern = String(params.tieu_de_mau || (tpl && tpl.tieu_de_mau) || "Công việc ({KY})").trim();
  var taxPeriodCode = String(params.tax_period_code || "").trim() || taskDeriveTaxPeriodCode_(loaiCv, chuKy, ky);
  var suggestedDue = taskFmtIso_(params.han_hoan_thanh) || (tpl
    ? taskComputeDueDateFromRule_(tpl.quy_tac_han, ky, tpl.so_ngay_han, new Date())
    : taskComputeDueDateFromRule_("SAU_X_NGAY", ky, 7, new Date()));

  var maps = taskLoadLookupMaps_();
  var activeCustomers = maps.khList.filter(function (kh) {
    if (!kh || kh.bo_theo_doi) return false;
    var st = String(kh.trang_thai || "").trim().toUpperCase();
    if (st && st !== "DANG_HOAT_DONG" && st !== "DANG_TRIEN_KHAI") return false;
    var kk = String(kh.ke_khai_gtgt || "").trim().toUpperCase();
    if (mode === "TAX_MONTHLY") return kk === "THANG";
    if (mode === "TAX_QUARTERLY") return kk === "QUY" || !kk;
    if (mode === "TAX_ANNUAL") return true;
    if (mode === "GROUP") return nhomId && String(kh.nhom_id || "").trim() === nhomId;
    if (mode === "STAFF") {
      if (!filterMaNv) return true;
      var arr = Array.isArray(kh.ma_nv_list) ? kh.ma_nv_list : [];
      return arr.some(function (m) { return String(m || "").trim().toUpperCase() === filterMaNv; });
    }
    return true;
  });

  // Kiểm tra chống trùng kỳ / mẫu trong DB_CONG_VIEC
  var existingTasks = (getSheetObjects_("DB_CONG_VIEC") || []).filter(function (r) {
    if (isRowDeleted_(r)) return false;
    return taskNormStatus_(r.trang_thai, "TODO") !== "CANCELLED";
  });
  var existingDedup = {};
  var existingPeriodKh = {};
  existingTasks.forEach(function (r) {
    var dk = String(r.dedup_key || "").trim().toUpperCase();
    if (dk) existingDedup[dk] = true;
    var rKhId = String(r.kh_id || "").trim().toUpperCase();
    var rMaKh = String(r.ma_kh || "").trim().toUpperCase();
    var rTpc = String(r.tax_period_code || "").trim().toUpperCase();
    var rMau = String(r.mau_id || "").trim().toUpperCase();
    var rKy = String(r.ky || "").trim().toUpperCase();
    if (rTpc) {
      if (rKhId) existingPeriodKh[rTpc + "|" + rKhId] = true;
      if (rMaKh) existingPeriodKh[rTpc + "|" + rMaKh] = true;
    }
    if (rMau && rKy) {
      if (rKhId) existingPeriodKh["M|" + rMau + "|" + rKy + "|" + rKhId] = true;
      if (rMaKh) existingPeriodKh["M|" + rMau + "|" + rKy + "|" + rMaKh] = true;
    }
  });

  var rows = activeCustomers.map(function (kh) {
    var kId = String(kh.id || "").trim();
    var kMa = String(kh.ma_kh || "").trim();
    var dk = taskBuildDedupKey_(mauId, kId || kMa, ky, taxPeriodCode).toUpperCase();
    var isDup = false;
    if (dk && existingDedup[dk]) isDup = true;
    if (!isDup && taxPeriodCode) {
      var upTpc = taxPeriodCode.toUpperCase();
      if ((kId && existingPeriodKh[upTpc + "|" + kId.toUpperCase()]) || (kMa && existingPeriodKh[upTpc + "|" + kMa.toUpperCase()])) {
        isDup = true;
      }
    }
    if (!isDup && mauId && ky) {
      var mKey = "M|" + mauId.toUpperCase() + "|" + ky.toUpperCase() + "|";
      if ((kId && existingPeriodKh[mKey + kId.toUpperCase()]) || (kMa && existingPeriodKh[mKey + kMa.toUpperCase()])) {
        isDup = true;
      }
    }
    var assignedMa = (Array.isArray(kh.ma_nv_list) && kh.ma_nv_list.length) ? String(kh.ma_nv_list[0]).trim() : "";
    var effNv = overrideNv || assignedMa;
    return {
      kh_id: kId,
      ma_kh: kMa,
      ten_kh: String(kh.ten_kh || kMa),
      mst: String(kh.mst || ""),
      tieu_de: taskExpandTitle_(titlePattern, ky, kh),
      ma_nv: effNv,
      assigned_nv: assignedMa,
      missing_staff: !effNv,
      is_duplicate: isDup,
      dedup_key: dk,
      selected: !isDup
    };
  });
  rows.sort(function (a, b) {
    if (a.is_duplicate !== b.is_duplicate) return a.is_duplicate ? 1 : -1;
    return a.ten_kh.localeCompare(b.ten_kh, "vi");
  });

  return {
    ok: true,
    suggested_due_date: suggestedDue,
    tax_period_code: taxPeriodCode,
    total: rows.length,
    duplicate_count: rows.filter(function (r) { return r.is_duplicate; }).length,
    rows: rows
  };
}

function apiCreateBatchTasksByCustomers(payload) {
  var auth = requirePermission_(payload, "cong_viec", "manage");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  payload = payload || {};
  var user = auth.user;

  var rawItems = Array.isArray(payload.rows) ? payload.rows : [];
  if (!rawItems.length) return { error: "Chưa chọn khách hàng nào để tạo công việc." };

  var maps = taskLoadLookupMaps_();
  var loaiCv = taskNormType_(payload.loai_cv, "KE_KHAI_THUE");
  var mauId = String(payload.mau_id || "").trim();
  var ky = String(payload.ky || "").trim();
  var taxPeriodCode = String(payload.tax_period_code || "").trim() || taskDeriveTaxPeriodCode_(loaiCv, payload.chu_ky || "", ky);
  var uuTien = taskNormPrio_(payload.uu_tien, "HIGH");
  var hanHoanThanh = taskFmtIso_(payload.han_hoan_thanh);
  var moTa = String(payload.mo_ta || "").trim();
  var ngayBatDau = taskFmtIso_(payload.ngay_bat_dau) || taskTodayIso_();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var t = readTable_("DB_CONG_VIEC");
    var cId = colOf_(t, "id");
    var cDedup = colOf_(t, "dedup_key");
    var cDel = colOf_(t, "da_xoa");
    var cSt = colOf_(t, "trang_thai");
    var maxNum = 0;
    var existingDedup = {};

    for (var i = 0; i < t.values.length; i++) {
      var r = t.values[i];
      var idVal = cId >= 0 ? String(r[cId] || "").trim() : "";
      var m = idVal.match(/^CV-(\d+)$/);
      if (m && +m[1] > maxNum) maxNum = +m[1];
      var deleted = cDel >= 0 && (r[cDel] === true || String(r[cDel]).toUpperCase() === "TRUE");
      var st = cSt >= 0 ? String(r[cSt] || "").trim().toUpperCase() : "TODO";
      if (!deleted && st !== "CANCELLED" && cDedup >= 0) {
        var dk = String(r[cDedup] || "").trim().toUpperCase();
        if (dk) existingDedup[dk] = true;
      }
    }

    var now = new Date();
    var actor = getCurrentActor_("");
    var batchId = "BATCH_KH_" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    var rowsToAppend = [];
    var notifPayloads = [];
    var staffTaskCounts = {};
    var skippedDup = 0;

    rawItems.forEach(function (item) {
      if (!item) return;
      var khObj = (item.kh_id && maps.khById[String(item.kh_id)]) || (item.ma_kh && maps.khByMa[String(item.ma_kh).toUpperCase()]) || null;
      var khIdVal = khObj ? String(khObj.id || "") : String(item.kh_id || "").trim();
      var maKhVal = khObj ? String(khObj.ma_kh || "") : String(item.ma_kh || "").trim();
      var title = String(item.tieu_de || "").trim();
      if (!title) return;

      var dk = taskBuildDedupKey_(mauId, khIdVal || maKhVal, ky, taxPeriodCode).toUpperCase();
      if (dk && existingDedup[dk]) {
        skippedDup++;
        return;
      }
      if (dk) existingDedup[dk] = true;

      var reqNv = String(item.ma_nv || "").trim();
      var nvObj = reqNv ? (maps.staffByMa[reqNv.toUpperCase()] || maps.staffById[reqNv] || null) : null;
      var maNvVal = nvObj ? nvObj.ma_nv : reqNv;
      var nvIdVal = nvObj ? nvObj.id : "";

      maxNum++;
      var newId = "CV-" + ("000" + maxNum).slice(-4);
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "tieu_de", title);
      setCol_(t, newRow, "mo_ta", moTa);
      setCol_(t, newRow, "loai_cv", loaiCv);
      setCol_(t, newRow, "mau_id", mauId);
      setCol_(t, newRow, "batch_id", batchId);
      setCol_(t, newRow, "batch_type", "MULTI_KH");
      setCol_(t, newRow, "kh_id", khIdVal);
      setCol_(t, newRow, "ma_kh", maKhVal);
      setCol_(t, newRow, "ky", ky);
      setCol_(t, newRow, "tax_period_code", taxPeriodCode);
      setCol_(t, newRow, "ma_nv", maNvVal);
      setCol_(t, newRow, "nv_id", nvIdVal);
      setCol_(t, newRow, "trang_thai", "TODO");
      setCol_(t, newRow, "uu_tien", uuTien);
      setCol_(t, newRow, "ngay_bat_dau", ngayBatDau);
      setCol_(t, newRow, "han_hoan_thanh", hanHoanThanh);
      setCol_(t, newRow, "ngay_hoan_thanh", "");
      setCol_(t, newRow, "checklist_json", "[]");
      setCol_(t, newRow, "docs_in_json", "[]");
      setCol_(t, newRow, "docs_done_json", "[]");
      setCol_(t, newRow, "ghi_chu", "");
      setCol_(t, newRow, "dedup_key", dk);
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "tao_boi_id", String(user.user_id || user.id || "").trim());
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", actor);
      setCol_(t, newRow, "da_xoa", false);
      rowsToAppend.push(newRow);

      var targetScope = nvIdVal ? "USER" : (maNvVal ? "STAFF_MA" : "ROLE");
      var targetValue = nvIdVal || maNvVal || "ADMIN";
      var staffKey = targetScope + "|" + targetValue;
      if (!staffTaskCounts[staffKey]) {
        staffTaskCounts[staffKey] = { scope: targetScope, value: targetValue, count: 0, sampleTitle: title };
      }
      staffTaskCounts[staffKey].count++;

      // Nếu công việc có hạn hoàn thành, lưu bản ghi thông báo theo hạn (chỉ nổi vào chuông khi vào cửa sổ warn_days)
      if (hanHoanThanh) {
        notifPayloads.push({
          source_type: "TASK_DUE",
          dedup_key: "TASK|" + newId,
          severity: uuTien === "URGENT" ? "URGENT" : "UPCOMING",
          title: title,
          subtitle: (khObj ? khObj.ten_kh + " - " : "") + "Hạn " + formatDmyStr_(hanHoanThanh),
          target_scope: targetScope,
          target_value: targetValue,
          entity_type: "TASK",
          entity_id: newId,
          ma_kh: maKhVal,
          due_date: hanHoanThanh,
          action: { type: "ENTITY", entity_type: "TASK", entity_id: newId, page: "cong-viec" },
          is_closed: false,
          actor: actor
        });
      }
    });

    if (!rowsToAppend.length) {
      return { error: skippedDup > 0 ? "Toàn bộ khách hàng đã có công việc cho kỳ/mẫu này." : "Không có dòng hợp lệ nào để tạo." };
    }

    // Gom 1 thông báo tổng hợp cho mỗi nhân viên nhận >= 2 việc cùng đợt để tránh spam chuông
    Object.keys(staffTaskCounts).forEach(function (sk) {
      var stInfo = staffTaskCounts[sk];
      if (stInfo.scope === "ROLE" || stInfo.count < 2) return;
      notifPayloads.push({
        source_type: "TASK_BATCH",
        dedup_key: "TASK_BATCH|" + batchId + "|" + stInfo.value,
        severity: "INFO",
        title: "Bạn vừa được giao " + stInfo.count + " công việc mới" + (ky ? (" (" + taskFormatKyLabel_(ky) + ")") : ""),
        subtitle: "Đợt tạo hàng loạt theo khách hàng" + (hanHoanThanh ? (" - Hạn " + formatDmyStr_(hanHoanThanh)) : ""),
        target_scope: stInfo.scope,
        target_value: stInfo.value,
        entity_type: "TASK_BATCH",
        entity_id: batchId,
        ma_kh: "",
        due_date: "",
        action: { type: "PAGE", page: "cong-viec" },
        is_closed: false,
        actor: actor
      });
    });

    var startRow = Math.max(2, t.sh.getLastRow() + 1);
    t.sh.getRange(startRow, 1, rowsToAppend.length, t.head.length).setValues(rowsToAppend);
    bumpVer_("DB_CONG_VIEC");

    if (notifPayloads.length) {
      pushNotificationsBatch_(notifPayloads);
    }
    writeAuditLog_("cong_viec", "batch_kh", batchId, "Tạo hàng loạt " + rowsToAppend.length + " công việc theo khách hàng (bỏ qua " + skippedDup + " trùng)", null, { count: rowsToAppend.length, ky: ky });
    return { ok: true, batch_id: batchId, created: rowsToAppend.length, skipped: skippedDup };
  } finally {
    lock.releaseLock();
  }
}

function apiCreateBatchTasksByStaff(payload) {
  var auth = requirePermission_(payload, "cong_viec", "manage");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  payload = payload || {};
  var user = auth.user;

  var tieuDe = String(payload.tieu_de || "").trim();
  if (!tieuDe) return { error: "Vui lòng nhập tiêu đề công việc." };
  var staffCodes = Array.isArray(payload.ma_nv_list) ? payload.ma_nv_list.map(function (x) { return String(x || "").trim(); }).filter(Boolean) : [];
  if (!staffCodes.length) return { error: "Vui lòng chọn ít nhất 1 nhân viên nhận việc." };

  var maps = taskLoadLookupMaps_();
  var khObj = (payload.kh_id && maps.khById[String(payload.kh_id)]) || (payload.ma_kh && maps.khByMa[String(payload.ma_kh).toUpperCase()]) || null;
  var khIdVal = khObj ? String(khObj.id || "") : "";
  var maKhVal = khObj ? String(khObj.ma_kh || "") : "";
  var loaiCv = taskNormType_(payload.loai_cv, "NOI_BO");
  var mauId = String(payload.mau_id || "").trim();
  var ky = String(payload.ky || "").trim();
  var uuTien = taskNormPrio_(payload.uu_tien, "MEDIUM");
  var hanHoanThanh = taskFmtIso_(payload.han_hoan_thanh);
  var moTa = String(payload.mo_ta || "").trim();
  var ngayBatDau = taskFmtIso_(payload.ngay_bat_dau) || taskTodayIso_();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var t = readTable_("DB_CONG_VIEC");
    var cId = colOf_(t, "id");
    var maxNum = 0;
    for (var i = 0; i < t.values.length; i++) {
      var idVal = cId >= 0 ? String(t.values[i][cId] || "").trim() : "";
      var m = idVal.match(/^CV-(\d+)$/);
      if (m && +m[1] > maxNum) maxNum = +m[1];
    }

    var now = new Date();
    var actor = getCurrentActor_("");
    var batchId = "BATCH_NV_" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    var rowsToAppend = [];
    var notifPayloads = [];
    var seenStaff = {};

    staffCodes.forEach(function (code) {
      var up = code.toUpperCase();
      if (seenStaff[up]) return;
      seenStaff[up] = true;
      var nvObj = maps.staffByMa[up] || maps.staffById[code] || null;
      var maNvVal = nvObj ? nvObj.ma_nv : code;
      var nvIdVal = nvObj ? nvObj.id : "";

      maxNum++;
      var newId = "CV-" + ("000" + maxNum).slice(-4);
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "tieu_de", tieuDe);
      setCol_(t, newRow, "mo_ta", moTa);
      setCol_(t, newRow, "loai_cv", loaiCv);
      setCol_(t, newRow, "mau_id", mauId);
      setCol_(t, newRow, "batch_id", batchId);
      setCol_(t, newRow, "batch_type", "MULTI_NV");
      setCol_(t, newRow, "kh_id", khIdVal);
      setCol_(t, newRow, "ma_kh", maKhVal);
      setCol_(t, newRow, "ky", ky);
      setCol_(t, newRow, "tax_period_code", "");
      setCol_(t, newRow, "ma_nv", maNvVal);
      setCol_(t, newRow, "nv_id", nvIdVal);
      setCol_(t, newRow, "trang_thai", "TODO");
      setCol_(t, newRow, "uu_tien", uuTien);
      setCol_(t, newRow, "ngay_bat_dau", ngayBatDau);
      setCol_(t, newRow, "han_hoan_thanh", hanHoanThanh);
      setCol_(t, newRow, "ngay_hoan_thanh", "");
      setCol_(t, newRow, "checklist_json", "[]");
      setCol_(t, newRow, "docs_in_json", "[]");
      setCol_(t, newRow, "docs_done_json", "[]");
      setCol_(t, newRow, "ghi_chu", "");
      setCol_(t, newRow, "dedup_key", "");
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "tao_boi_id", String(user.user_id || user.id || "").trim());
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", actor);
      setCol_(t, newRow, "da_xoa", false);
      rowsToAppend.push(newRow);

      notifPayloads.push({
        source_type: "TASK_DUE",
        dedup_key: "TASK|" + newId,
        severity: uuTien === "URGENT" ? "URGENT" : (hanHoanThanh ? "UPCOMING" : "INFO"),
        title: tieuDe,
        subtitle: (khObj ? khObj.ten_kh + " - " : "") + (hanHoanThanh ? ("Hạn " + formatDmyStr_(hanHoanThanh)) : "Công việc mới được giao"),
        target_scope: nvIdVal ? "USER" : "STAFF_MA",
        target_value: nvIdVal || maNvVal,
        entity_type: "TASK",
        entity_id: newId,
        ma_kh: maKhVal,
        due_date: hanHoanThanh,
        action: { type: "ENTITY", entity_type: "TASK", entity_id: newId, page: "cong-viec" },
        is_closed: false,
        actor: actor
      });
    });

    if (!rowsToAppend.length) return { error: "Không có nhân viên hợp lệ nào để tạo việc." };
    var startRow = Math.max(2, t.sh.getLastRow() + 1);
    t.sh.getRange(startRow, 1, rowsToAppend.length, t.head.length).setValues(rowsToAppend);
    bumpVer_("DB_CONG_VIEC");

    if (notifPayloads.length) pushNotificationsBatch_(notifPayloads);
    writeAuditLog_("cong_viec", "batch_nv", batchId, "Giao việc hàng loạt cho " + rowsToAppend.length + " nhân viên: " + tieuDe, null, { count: rowsToAppend.length });
    return { ok: true, batch_id: batchId, created: rowsToAppend.length };
  } finally {
    lock.releaseLock();
  }
}

/* ===== PUBLIC APIs: TASK TEMPLATES ===== */

function apiGetTaskTemplates(params) {
  var auth = requirePermission_(params, "cong_viec", "view");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var list = (getSheetObjects_("DB_MAU_CONG_VIEC") || []).filter(function (m) {
    return !isRowDeleted_(m) && String(m.id || "").trim() !== "";
  }).map(function (m) {
    return {
      id: String(m.id || "").trim(),
      ten_mau: String(m.ten_mau || "").trim(),
      tieu_de_mau: String(m.tieu_de_mau || "").trim(),
      loai_cv: taskNormType_(m.loai_cv, "KE_KHAI_THUE"),
      chu_ky: String(m.chu_ky || "KHONG_DINH_KY").trim().toUpperCase(),
      ap_dung_cho: String(m.ap_dung_cho || "KHACH_HANG").trim().toUpperCase(),
      uu_tien_mac_dinh: taskNormPrio_(m.uu_tien_mac_dinh, "MEDIUM"),
      quy_tac_han: String(m.quy_tac_han || "SAU_X_NGAY").trim().toUpperCase(),
      so_ngay_han: parseInt(m.so_ngay_han, 10) || 7,
      mo_ta_mau: String(m.mo_ta_mau || "").trim(),
      hoat_dong: !(m.hoat_dong === false || String(m.hoat_dong).toUpperCase() === "FALSE")
    };
  });
  return { ok: true, items: list };
}

function apiSaveTaskTemplate(payload) {
  var auth = requirePermission_(payload, "cong_viec", "manage");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  payload = payload || {};

  var tenMau = String(payload.ten_mau || "").trim();
  var tieuDeMau = String(payload.tieu_de_mau || "").trim();
  if (!tenMau || !tieuDeMau) return { error: "Vui lòng nhập đầy đủ Tên mẫu và Mẫu tiêu đề." };

  var loaiCv = taskNormType_(payload.loai_cv, "KE_KHAI_THUE");
  var chuKy = String(payload.chu_ky || "KHONG_DINH_KY").trim().toUpperCase();
  if (TASK_VALID_CYCLES_.indexOf(chuKy) < 0) chuKy = "KHONG_DINH_KY";
  var apDung = String(payload.ap_dung_cho || "KHACH_HANG").trim().toUpperCase();
  var uuTien = taskNormPrio_(payload.uu_tien_mac_dinh, "HIGH");
  var quyTac = String(payload.quy_tac_han || "SAU_X_NGAY").trim().toUpperCase();
  if (TASK_VALID_DUE_RULES_.indexOf(quyTac) < 0) quyTac = "SAU_X_NGAY";
  var soNgay = Math.max(0, parseInt(payload.so_ngay_han, 10) || 0);
  var moTa = String(payload.mo_ta_mau || "").trim();
  var hoatDong = payload.hoat_dong !== false;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận." };
  try {
    var t = readTable_("DB_MAU_CONG_VIEC");
    var now = new Date();
    var actor = getCurrentActor_("");
    var editId = String(payload.id || "").trim();

    if (editId) {
      var idx = findRowIdx_(t, "id", editId);
      if (idx < 0) return { error: "Không tìm thấy mẫu " + editId };
      var row = t.values[idx].slice();
      setCol_(t, row, "ten_mau", tenMau);
      setCol_(t, row, "tieu_de_mau", tieuDeMau);
      setCol_(t, row, "loai_cv", loaiCv);
      setCol_(t, row, "chu_ky", chuKy);
      setCol_(t, row, "ap_dung_cho", apDung);
      setCol_(t, row, "uu_tien_mac_dinh", uuTien);
      setCol_(t, row, "quy_tac_han", quyTac);
      setCol_(t, row, "so_ngay_han", soNgay);
      setCol_(t, row, "mo_ta_mau", moTa);
      setCol_(t, row, "hoat_dong", hoatDong);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", actor);
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
      bumpVer_("DB_MAU_CONG_VIEC");
      writeAuditLog_("cong_viec", "update_template", editId, "Cập nhật mẫu công việc: " + tenMau, null, null);
      return { ok: true, id: editId };
    }

    var newId = nextId_(t, { key: "id", prefix: "MCV" });
    var newRow = new Array(t.head.length).fill("");
    setCol_(t, newRow, "id", newId);
    setCol_(t, newRow, "ten_mau", tenMau);
    setCol_(t, newRow, "tieu_de_mau", tieuDeMau);
    setCol_(t, newRow, "loai_cv", loaiCv);
    setCol_(t, newRow, "chu_ky", chuKy);
    setCol_(t, newRow, "ap_dung_cho", apDung);
    setCol_(t, newRow, "uu_tien_mac_dinh", uuTien);
    setCol_(t, newRow, "quy_tac_han", quyTac);
    setCol_(t, newRow, "so_ngay_han", soNgay);
    setCol_(t, newRow, "mo_ta_mau", moTa);
    setCol_(t, newRow, "hoat_dong", hoatDong);
    setCol_(t, newRow, "tao_luc", now);
    setCol_(t, newRow, "tao_boi", actor);
    setCol_(t, newRow, "sua_luc", now);
    setCol_(t, newRow, "sua_boi", actor);
    setCol_(t, newRow, "da_xoa", false);
    var nextRowNum = Math.max(2, t.sh.getLastRow() + 1);
    t.sh.getRange(nextRowNum, 1, 1, t.head.length).setValues([newRow]);
    bumpVer_("DB_MAU_CONG_VIEC");
    writeAuditLog_("cong_viec", "create_template", newId, "Tạo mẫu công việc: " + tenMau, null, null);
    return { ok: true, id: newId };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteTaskTemplate(payload) {
  var auth = requirePermission_(payload, "cong_viec", "manage");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  payload = payload || {};
  var id = String(payload.id || "").trim();
  if (!id) return { error: "Thiếu mã mẫu công việc." };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận." };
  try {
    var t = readTable_("DB_MAU_CONG_VIEC");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy mẫu " + id };
    var row = t.values[idx].slice();
    setCol_(t, row, "da_xoa", true);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", getCurrentActor_(""));
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_MAU_CONG_VIEC");
    writeAuditLog_("cong_viec", "delete_template", id, "Xóa mẫu công việc " + id, null, null);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}
