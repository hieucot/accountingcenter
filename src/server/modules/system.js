/* ===== MODULE: SYSTEM AUDIT LOGS, ARCHIVE & DIAGNOSTICS ===== */


/** Debug nhanh: tên sheet + số dòng (chạy thử trong editor). */
function apiDebugSheets() {
  var ss = getSs_();
  var names = ["DB_KHACH_HANG", "DB_LICH_SU_HOAT_DONG", "DB_PHAN_CONG", "DB_PHI_DV", "DB_NHAN_VIEN", "DB_DANH_MUC"];
  var out = { spreadsheet: ss.getName(), sheets: {} };
  names.forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) { out.sheets[n] = { exists: false }; return; }
    out.sheets[n] = { exists: true, rows: sh.getLastRow(), cols: sh.getLastColumn() };
  });
  try {
    out.sample = (getSheetObjects_("DB_KHACH_HANG", true) || []).slice(0, 2);
  } catch (e) {
    out.sampleError = String(e);
  }
  try {
    out.customersApi = apiGetCustomers({ page: 1, pageSize: 5, include_unfollowed: true });
  } catch (e2) {
    out.customersError = String(e2);
  }
  return out;
}

/**
 * Tự kiểm tra module Khách hàng — Run trong editor.
 * Trả về { ok, checks: [{name, pass, detail}] }
 */
function apiSelfTest() {
  _BYPASS_AUTH_FOR_SELF_TEST_ = true;
  var checks = [];
  function add(name, pass, detail) {
    checks.push({ name: name, pass: !!pass, detail: detail || "" });
  }

  var t0 = Date.now();
  try {
    var ss = getSs_();
    add("spreadsheet", !!ss, ss ? ss.getName() : "null");

    var need = ["DB_KHACH_HANG", "DB_DANH_MUC", "DB_LICH_SU_HOAT_DONG", "DB_PHAN_CONG", "DB_PHI_DV", "DB_NHAN_VIEN"];
    need.forEach(function (n) {
      var sh = ss.getSheetByName(n);
      add("sheet:" + n, !!sh, sh ? ("rows=" + sh.getLastRow()) : "MISSING");
    });

    _MEMO_ = {};
    var raw = getSheetObjects_("DB_KHACH_HANG", true) || [];
    add("read_KH_raw", raw.length > 0, "rows=" + raw.length);
    if (raw.length) {
      var keys = Object.keys(raw[0]).filter(function (k) { return k !== "_hidden"; });
      add("header_ma_kh", keys.indexOf("ma_kh") >= 0, keys.join(", "));
      add("header_ten_kh", keys.indexOf("ten_kh") >= 0, "");
    }

    var idx = getCustomerIndex_() || [];
    add("customer_index", idx.length > 0, "count=" + idx.length);

    var res1 = apiGetCustomers({ page: 1, pageSize: 10, include_unfollowed: true, with_filters: true });
    add("apiGetCustomers", !res1.error && (res1.items || []).length >= 0, res1.error || ("items=" + (res1.items || []).length + " ms=" + res1._ms));
    add("apiGetCustomers_stats", res1.stats && res1.stats.total >= 0, JSON.stringify(res1.stats || {}));

    if (idx.length) {
      var ma = idx[0].ma_kh;
      var det = apiGetCustomerDetail({ ma_kh: ma });
      add("apiGetCustomerDetail", !!(det && det.khach && det.khach.ma_kh), ma);
    } else {
      add("apiGetCustomerDetail", false, "skip — no customers");
    }

    var opts = apiGetOptions ? apiGetOptions() : null;
    add("apiGetOptions", !!(opts && (opts.LOAI_HINH || opts.TRANG_THAI_KH || opts.NV)), opts ? "ok" : "null");

    // Cache round-trip
    _MEMO_ = {};
    var t1 = Date.now();
    var res2 = apiGetCustomers({ page: 1, pageSize: 10, include_unfollowed: true, with_filters: false });
    add("list_cached_or_fast", !res2.error, "ms=" + res2._ms + " (2nd call)");

  } catch (err) {
    add("exception", false, String(err && err.message ? err.message : err));
  } finally {
    _BYPASS_AUTH_FOR_SELF_TEST_ = false;
  }

  var failed = checks.filter(function (c) { return !c.pass; });
  return {
    ok: failed.length === 0,
    failed: failed.length,
    total: checks.length,
    ms: Date.now() - t0,
    checks: checks
  };
}

function apiGetAuditLogs(params) {
  params = params || {};
  var auth = requirePermission_(params, "he_thong", "view_audit");
  if (auth.error) return auth;

  var rows = (getSheetObjects_("DB_AUDIT_LOG", true) || []).map(function (r) {
    var dt = r.thoi_gian;
    var iso = parseToIsoDate_(dt);
    return {
      id: String(r.id || ""),
      thoi_gian: String(dt || ""),
      iso_date: iso,
      user_id: String(r.user_id || ""),
      username: String(r.username || ""),
      ho_ten: String(r.ho_ten || ""),
      module: String(r.module || ""),
      action: String(r.action || ""),
      record_id: String(r.record_id || ""),
      summary: String(r.summary || ""),
      before_json: String(r.before_json || ""),
      after_json: String(r.after_json || "")
    };
  });

  rows.reverse(); // Mới nhất lên đầu
  if (params.module && params.module !== "ALL") {
    rows = rows.filter(function (x) { return x.module === params.module; });
  }
  if (params.action && params.action !== "ALL") {
    rows = rows.filter(function (x) { return x.action === params.action; });
  }
  params.searchFields = ["id", "username", "ho_ten", "module", "action", "record_id", "summary"];
  return paginate_(rows, params);
}

function apiGetArchiveSummary(params) {
  var auth = requirePermission_(params, "he_thong", "archive_data");
  if (auth.error) return auth;

  var allGd = getSheetObjects_("DB_GIAO_DICH", true) || [];
  var matchRes = matchPaymentsToInvoices_(allGd);
  var byYear = {};

  allGd.forEach(function (r) {
    var iso = parseToIsoDate_(r.ngay);
    var yr = iso ? iso.slice(0, 4) : "UNKNOWN";
    if (!byYear[yr]) {
      byYear[yr] = { year: yr, total_rows: 0, invoices: 0, settled_invoices: 0, unsettled_invoices: 0, payments: 0, deleted_rows: 0 };
    }
    var st = byYear[yr];
    st.total_rows++;
    if (r._hidden || r.da_xoa) {
      st.deleted_rows++;
      return;
    }
    var lg = String(r.loai_gd || "").trim().toUpperCase();
    if (lg === "PHAT_SINH") {
      st.invoices++;
      var rem = matchRes.remByPs[String(r.id || "").trim()];
      if (rem !== undefined && rem <= 0) st.settled_invoices++;
      else st.unsettled_invoices++;
    } else {
      st.payments++;
    }
  });

  var list = Object.keys(byYear).sort().reverse().map(function (y) { return byYear[y]; });
  return { ok: true, years: list, total_gd_rows: allGd.length };
}

function apiArchiveYearData(params) {
  params = params || {};
  var auth = requirePermission_(params, "he_thong", "archive_data");
  if (auth.error) return auth;

  var year = String(params.year || "").trim();
  if (!/^\d{4}$/.test(year)) return { error: "Năm lưu trữ không hợp lệ (VD: 2024)" };
  var curYear = String(new Date().getFullYear());
  if (year >= curYear) return { error: "Chỉ cho phép lưu trữ dữ liệu các năm trước năm hiện tại (" + curYear + ")" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var allGd = getSheetObjects_("DB_GIAO_DICH", true) || [];
    var matchRes = matchPaymentsToInvoices_(allGd);
    var archiveIds = {};

    // Chọn hóa đơn năm `year` đã tất toán (con_lai <= 0) + các phiếu thu gắn với hóa đơn đó + các dòng đã xóa mềm của năm `year`
    allGd.forEach(function (r) {
      var iso = parseToIsoDate_(r.ngay);
      var rYear = iso ? iso.slice(0, 4) : "";
      var id = String(r.id || "").trim();
      if (!id) return;
      if ((r._hidden || r.da_xoa) && rYear === year) {
        archiveIds[id] = true;
        return;
      }
      if (String(r.loai_gd || "").trim().toUpperCase() === "PHAT_SINH" && rYear === year) {
        var rem = matchRes.remByPs[id];
        if (rem !== undefined && rem <= 0) {
          archiveIds[id] = true;
          var pays = matchRes.paymentsByPs[id] || [];
          pays.forEach(function (p) {
            if (p.id) archiveIds[String(p.id).trim()] = true;
          });
        }
      }
    });

    var t = readTable_("DB_GIAO_DICH");
    var cId = colOf_(t, "id");
    if (cId < 0) return { error: "Thiếu cột id trong DB_GIAO_DICH" };

    var rowIndicesToMove = [];
    var rowsToCopy = [];
    for (var i = 0; i < t.values.length; i++) {
      var rowId = String(t.values[i][cId] || "").trim();
      if (rowId && archiveIds[rowId]) {
        rowIndicesToMove.push(i);
        rowsToCopy.push(t.values[i]);
      }
    }

    if (!rowsToCopy.length) {
      return { ok: true, moved: 0, message: "Không có giao dịch đã tất toán nào trong năm " + year + " cần lưu trữ." };
    }

    var ss = getSs_();
    var archName = "DB_GIAO_DICH_ARCHIVE_" + year;
    var shArch = ss.getSheetByName(archName);
    if (!shArch) {
      shArch = ss.insertSheet(archName);
      shArch.getRange(1, 1, 1, t.head.length).setValues([t.head]);
      var ah = shArch.getRange(1, 1, 1, t.head.length);
      ah.setFontWeight("bold");
      ah.setBackground("#f1f5f9");
      shArch.setFrozenRows(1);
    }

    var startRow = shArch.getLastRow() + 1;
    shArch.getRange(startRow, 1, rowsToCopy.length, t.head.length).setValues(rowsToCopy);

    // Xóa từ dưới lên để không lệch index dòng
    for (var d = rowIndicesToMove.length - 1; d >= 0; d--) {
      t.sh.deleteRow(rowIndicesToMove[d] + 2);
    }

    bumpVer_("DB_GIAO_DICH");
    writeAuditLog_("he_thong", "ARCHIVE", archName, "Lưu trữ " + rowsToCopy.length + " dòng giao dịch đã tất toán năm " + year, null, { year: year, moved: rowsToCopy.length, sheet: archName });

    return {
      ok: true,
      moved: rowsToCopy.length,
      archive_sheet: archName,
      message: "Đã chuyển " + rowsToCopy.length + " dòng dữ liệu đã tất toán năm " + year + " sang tab " + archName
    };
  } finally {
    lock.releaseLock();
  }
}

/** Test nội bộ Auth, RBAC & Chunked Cache — chạy trực tiếp trong GAS Editor */
function testAuthAndRbac_() {
  var salt = generateSalt_();
  var h1 = hashPassword_("secret123", salt);
  var h2 = hashPassword_("secret123", salt);
  var h3 = hashPassword_("wrong", salt);
  var salePerms = buildEffectivePermissions_("SALE", "");
  var adminUser = { role_code: "ADMIN", permissions: ROLE_PRESETS_.ADMIN.permissions };
  var saleUser = { role_code: "SALE", permissions: salePerms };
  return {
    hash_deterministic: h1 === h2 && h1 !== h3,
    admin_can_delete: hasPerm_(adminUser, "bieu_phi", "delete"),
    sale_can_create_bp: hasPerm_(saleUser, "bieu_phi", "create"),
    sale_cannot_delete_bp: !hasPerm_(saleUser, "bieu_phi", "delete"),
    sale_cannot_rbac: !hasPerm_(saleUser, "nhan_vien", "manage_rbac")
  };
}
