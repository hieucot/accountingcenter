/* ===== CORE: SHARED FORMAT, DATE, MONEY & PAGINATION HELPERS ===== */


function removeAccentsStr_(str) {
  return String(str || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function fmt_(d) {
  return d ? Utilities.formatDate(d, TZ_, "dd/MM/yyyy") : "";
}

function parseDmy_(x) {
  if (x instanceof Date) {
    if (isNaN(x.getTime())) return null;
    return new Date(x.getFullYear(), x.getMonth(), x.getDate());
  }
  var s = String(x || "").trim();
  if (!s) return null;
  // dd/MM/yyyy
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  // yyyy-MM-dd
  var m2 = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m2) return new Date(+m2[1], +m2[2] - 1, +m2[3]);
  var d = new Date(s);
  if (!isNaN(d.getTime())) return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  return null;
}

function formatDmyStr_(v) {
  if (v === null || v === undefined || v === "") return "";
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return "";
    return Utilities.formatDate(v, Session.getScriptTimeZone() || "Asia/Ho_Chi_Minh", "dd/MM/yyyy");
  }
  var s = String(v).trim();
  if (!s) return "";
  var mDmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (mDmy) {
    return ("0" + mDmy[1]).slice(-2) + "/" + ("0" + mDmy[2]).slice(-2) + "/" + mDmy[3];
  }
  var mIso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (mIso) {
    return ("0" + mIso[3]).slice(-2) + "/" + ("0" + mIso[2]).slice(-2) + "/" + mIso[1];
  }
  var d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, Session.getScriptTimeZone() || "Asia/Ho_Chi_Minh", "dd/MM/yyyy");
  }
  return s;
}

function isBoTheoDoi_(v) {
  return v === false || String(v).toUpperCase() === "FALSE";
}

function isRowDeleted_(r) {
  if (!r) return true;
  if (r._hidden === true) return true;
  var dx = r.da_xoa;
  return dx === true || dx === 1 || String(dx || "").trim().toUpperCase() === "TRUE";
}

function pick_(obj, keys) {
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (obj[k] != null && String(obj[k]).trim() !== "") return obj[k];
  }
  return "";
}

/** Paginate + search in memory */
function paginate_(items, params) {
  params = params || {};
  var q = String(params.q || "").trim().toLowerCase();
  var page = Math.max(1, parseInt(params.page, 10) || 1);
  var pageSize = Math.min(500, Math.max(5, parseInt(params.pageSize, 10) || 20));
  var searchFields = params.searchFields || null;

  var filtered = items;
  if (q) {
    filtered = items.filter(function (it) {
      var fields = searchFields || Object.keys(it);
      for (var i = 0; i < fields.length; i++) {
        var val = it[fields[i]];
        if (val != null && String(val).toLowerCase().indexOf(q) !== -1) return true;
      }
      return false;
    });
  }

  var total = filtered.length;
  var totalPages = Math.max(1, Math.ceil(total / pageSize));
  if (page > totalPages) page = totalPages;
  var start = (page - 1) * pageSize;
  var slice = filtered.slice(start, start + pageSize);

  return {
    items: slice,
    total: total,
    page: page,
    pageSize: pageSize,
    totalPages: totalPages
  };
}

/** Chi tiết nhân viên: thông tin, khách hàng đảm nhận (DB_PHAN_CONG) và hoa hồng (DB_GIAO_DICH) */
function normalizeSearch_(s) {
  return String(s || "").toLowerCase().replace(/\s+/g, " ").trim();
}

function parseMonthKey_(val, fallbackIso) {
  var s = String(val || "").trim();
  if (/^\d{4}-\d{2}$/.test(s)) return s;
  var m = s.match(/^(\d{1,2})[\/\-](\d{4})$/);
  if (m) return m[2] + "-" + ("0" + m[1]).slice(-2);
  if (fallbackIso && fallbackIso.length >= 7) return fallbackIso.slice(0, 7);
  var iso = parseToIsoDate_(s);
  return iso && iso.length >= 7 ? iso.slice(0, 7) : "";
}

function parseToIsoDate_(v) {
  if (!v) return "";
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ_, "yyyy-MM-dd");
  }
  var s = String(v).trim();
  // Khớp dd/MM/yyyy hoặc d/M/yyyy
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) {
    var day = ("0" + m[1]).slice(-2);
    var mon = ("0" + m[2]).slice(-2);
    var yr = m[3];
    return yr + "-" + mon + "-" + day;
  }
  // Khớp yyyy-MM-dd hoặc yyyy/MM/dd
  var m2 = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
  if (m2) {
    var y2 = m2[1];
    var mon2 = ("0" + m2[2]).slice(-2);
    var d2 = ("0" + m2[3]).slice(-2);
    return y2 + "-" + mon2 + "-" + d2;
  }
  return s.slice(0, 10);
}

/**
 * Tải ảnh từ URL ngoài và chuyển sang Data URI (base64) để html2canvas xuất ảnh/PDF không bị lỗi CORS.
 */
function apiFetchImageAsDataUri(url) {
  url = String(url || "").trim();
  if (!url || url.indexOf("http") !== 0) return { ok: false, error: "URL không hợp lệ" };
  try {
    var resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    var code = resp.getResponseCode();
    if (code < 200 || code >= 300) return { ok: false, error: "HTTP " + code };
    var blob = resp.getBlob();
    var contentType = blob.getContentType() || "image/png";
    if (contentType.indexOf("image/") !== 0) contentType = "image/png";
    return {
      ok: true,
      dataUri: "data:" + contentType + ";base64," + Utilities.base64Encode(blob.getBytes())
    };
  } catch (e) {
    return { ok: false, error: e.message || String(e) };
  }
}

function parseMoneyVal_(v) {
  if (typeof v === "number") return v;
  var s = String(v || "").replace(/[^\d.-]/g, "");
  return Number(s) || 0;
}

function parseNullableMoney_(v) {
  if (v === "" || v == null) return null;
  if (typeof v === "number") return isNaN(v) ? null : v;
  var s = String(v).trim().replace(/\.(?=\d{3}(?:\D|$))/g, "").replace(/[^\d.-]/g, "");
  if (!s) return null;
  var n = Number(s);
  return isNaN(n) ? null : n;
}

function normKieuPhi_(v) {
  var s = String(v || "").trim().toUpperCase();
  if (s === "PHAT_SINH" || s === "THEO_BAC" || s === "CO_DINH") return s;
  return "CO_DINH";
}

function kieuPhiLabel_(v) {
  var kp = normKieuPhi_(v);
  if (kp === "PHAT_SINH") return "Theo phát sinh / Vụ việc";
  if (kp === "THEO_BAC") return "Theo bậc chứng từ / HĐ";
  return "Cố định định kỳ";
}

function computePhiStatus_(ngayApDung, denNgay, todayMs) {
  var apd = parseDmy_(ngayApDung);
  var den = parseDmy_(denNgay);
  if (den && den.getTime() < todayMs) return "DA_KET_THUC";
  if (apd && apd.getTime() > todayMs) return "CHUA_HIEU_LUC";
  return "DANG_AP_DUNG";
}

function isBetterActivePhi_(cand, cur) {
  if (!cur) return true;
  var cHas = (cand.so_tien != null && Number(cand.so_tien) > 0) ? 1 : 0;
  var pHas = (cur.so_tien != null && Number(cur.so_tien) > 0) ? 1 : 0;
  if (cHas !== pHas) return cHas > pHas;
  if (cand._apd !== cur._apd) return cand._apd > cur._apd;
  var cFix = normKieuPhi_(cand.kieu_phi) === "CO_DINH" ? 1 : 0;
  var pFix = normKieuPhi_(cur.kieu_phi) === "CO_DINH" ? 1 : 0;
  return cFix > pFix;
}

function pickActivePhi_(phiList, todayMs) {
  var best = null;
  for (var i = 0; i < phiList.length; i++) {
    var r = phiList[i];
    var apd = parseDmy_(r.ngay_ap_dung);
    if (!apd || apd.getTime() > todayMs) continue;
    var den = parseDmy_(r.den_ngay);
    if (den && den.getTime() < todayMs) continue;
    var cand = Object.assign({}, r, { _apd: apd.getTime() });
    if (isBetterActivePhi_(cand, best)) best = cand;
  }
  if (best) delete best._apd;
  return best;
}

function isSafeHttpUrl_(url) {
  var s = String(url || "").trim();
  if (!s) return true;
  return /^https?:\/\//i.test(s);
}

function formatAuditTimeStr_(v) {
  if (!v) return "";
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ_, "dd/MM/yyyy HH:mm");
  }
  return String(v);
}
