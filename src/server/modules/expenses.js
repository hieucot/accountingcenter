/* ===== MODULE: EXPENSES & DRIVE PROOF CENTER ===== */


/* ===== MODULE QUẢN LÝ CHI PHÍ (DB_CHI_PHI) ===== */

function normalizeExpenseGroup_(r) {
  var g = String(r.nhom_chi_phi || "").trim().toUpperCase();
  if (g === "LUONG" || g === "BHXH" || g === "THUE" || g === "VAN_HANH") return g;
  var l = Number(r.chi_luong) || 0;
  var b = Number(r.chi_bhxh) || 0;
  var t = Number(r.chi_thue) || 0;
  if (l > 0 && b === 0 && t === 0) return "LUONG";
  if (b > 0 && l === 0 && t === 0) return "BHXH";
  if (t > 0 && l === 0 && b === 0) return "THUE";
  return "VAN_HANH";
}

function buildBankAccountLookup_() {
  var map = { TIEN_MAT: "Quỹ tiền mặt" };
  (getSheetObjects_("DB_TAI_KHOAN") || []).forEach(function (a) {
    var bank = String(a.bank_short_name || a.bank_code || a.bank_name || "").trim();
    var so = String(a.so_tk || "").trim();
    var chu = String(a.chu_tk || "").trim();
    var label = [bank, so, chu].filter(Boolean).join(" - ");
    var maTk = String(a.ma_tk || "").trim();
    var id = String(a.id || "").trim();
    var resolved = label || maTk || id;
    if (maTk) map[maTk] = resolved;
    if (id) map[id] = resolved;
  });
  return map;
}

function normalizeExpenseKy_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ_, "yyyy-MM");
  }
  var s = String(val || "").trim();
  if (s.charAt(0) === "'") s = s.substring(1).trim();
  if (!s) return "";
  var mIso = s.match(/^(\d{4})-(\d{1,2})(?:-\d{1,2}(?:[T\s].*)?)?$/);
  if (mIso) return mIso[1] + "-" + ("0" + mIso[2]).slice(-2);
  var mDmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (mDmy) return mDmy[3] + "-" + ("0" + mDmy[2]).slice(-2);
  var mVn = s.match(/^(\d{1,2})[\/\-](\d{4})$/);
  if (mVn) return mVn[2] + "-" + ("0" + mVn[1]).slice(-2);
  var d = new Date(s);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, TZ_, "yyyy-MM");
  }
  return s;
}

function resolveExpenseDate_(r) {
  var kyNorm = normalizeExpenseKy_(r && r.ky);
  var rawNgay = r ? r.ngay_chi : "";
  var d = null;
  var iso = "";
  if (rawNgay instanceof Date && !isNaN(rawNgay.getTime())) {
    iso = Utilities.formatDate(rawNgay, TZ_, "yyyy-MM-dd");
    d = new Date(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10)));
  } else if (rawNgay) {
    var parsed = parseDmy_(rawNgay);
    if (parsed && !isNaN(parsed.getTime())) {
      d = parsed;
      iso = d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2) + "-" + ("0" + d.getDate()).slice(-2);
    }
  }
  if (d && iso) {
    return {
      date: d,
      iso: iso,
      ym: iso.slice(0, 7),
      year: iso.slice(0, 4),
      hasNgayChi: true,
      ky: kyNorm
    };
  }
  var fallbackDate = null;
  if (/^\d{4}-\d{2}$/.test(kyNorm)) {
    fallbackDate = new Date(Number(kyNorm.slice(0, 4)), Number(kyNorm.slice(5, 7)) - 1, 1);
  }
  return {
    date: fallbackDate,
    iso: "",
    ym: /^\d{4}-\d{2}$/.test(kyNorm) ? kyNorm : "",
    year: /^\d{4}-\d{2}$/.test(kyNorm) ? kyNorm.slice(0, 4) : "",
    hasNgayChi: false,
    ky: kyNorm
  };
}

function extractDriveFileIdFromUrl_(url) {
  var s = String(url || "").trim();
  if (!s) return "";
  var m1 = s.match(/\/d\/([a-zA-Z0-9_-]{15,})/);
  if (m1) return m1[1];
  var m2 = s.match(/[?&]id=([a-zA-Z0-9_-]{15,})/);
  if (m2) return m2[1];
  return "";
}

function parseExpenseProofs_(raw) {
  if (!raw) return [];
  var arr = [];
  if (Array.isArray(raw)) {
    arr = raw;
  } else {
    var s = String(raw || "").trim();
    if (!s) return [];
    if (s.charAt(0) === "[") {
      try {
        var parsed = JSON.parse(s);
        if (Array.isArray(parsed)) arr = parsed;
      } catch (e) {}
    } else if (/^https?:\/\//i.test(s)) {
      arr = [{
        id: extractDriveFileIdFromUrl_(s),
        name: "Chứng từ đính kèm",
        url: s,
        mimeType: "",
        size: 0,
        source: "link"
      }];
    }
  }
  var out = [];
  var seen = {};
  arr.forEach(function (it) {
    if (!it) return;
    var url = String(it.url || "").trim();
    var id = String(it.id || extractDriveFileIdFromUrl_(url) || "").trim();
    if (!url && !id) return;
    var dedupKey = id || url;
    if (seen[dedupKey]) return;
    seen[dedupKey] = true;
    out.push({
      id: id,
      name: String(it.name || "Chứng từ").trim(),
      url: url || ("https://drive.google.com/file/d/" + id + "/view"),
      mimeType: String(it.mimeType || "").trim(),
      size: Number(it.size) || 0,
      folder_ym: String(it.folder_ym || "").trim(),
      uploaded_at: String(it.uploaded_at || "").trim(),
      source: String(it.source || (id ? "drive" : "link")).trim()
    });
  });
  return out;
}

function serializeExpenseProofs_(raw) {
  var list = parseExpenseProofs_(raw);
  return list.length ? JSON.stringify(list) : "";
}

function getOrCreateSubfolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function getExpenseProofRootFolder_() {
  var parentFolderId = "1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq";
  var parentFolder;
  try {
    parentFolder = DriveApp.getFolderById(parentFolderId);
  } catch (eParent) {
    parentFolder = DriveApp.getRootFolder();
  }
  return getOrCreateSubfolder_(parentFolder, "AccountingCenter_ChungTuChiPhi");
}

function getExpenseProofFolder_(ymStr) {
  var ym = normalizeExpenseKy_(ymStr);
  if (!/^\d{4}-\d{2}$/.test(ym)) {
    ym = Utilities.formatDate(new Date(), TZ_, "yyyy-MM");
  }
  var year = ym.slice(0, 4);
  var month = ym.slice(5, 7);
  var root = getExpenseProofRootFolder_();
  var yearFolder = getOrCreateSubfolder_(root, year);
  var monthFolder = getOrCreateSubfolder_(yearFolder, month);
  return { root: root, yearFolder: yearFolder, monthFolder: monthFolder, ym: ym };
}

function isFileInsideFolder_(file, targetRootId) {
  if (!file || !targetRootId) return false;
  var visited = {};
  var queue = [];
  try {
    var pIt = file.getParents();
    while (pIt.hasNext()) queue.push({ folder: pIt.next(), depth: 1 });
  } catch (e) {
    return false;
  }
  while (queue.length) {
    var cur = queue.shift();
    var fid = cur.folder.getId();
    if (fid === targetRootId) return true;
    if (visited[fid] || cur.depth >= 6) continue;
    visited[fid] = true;
    try {
      var up = cur.folder.getParents();
      while (up.hasNext()) queue.push({ folder: up.next(), depth: cur.depth + 1 });
    } catch (e2) {}
  }
  return false;
}

function trashExpenseProofFilesByIds_(ids) {
  if (!Array.isArray(ids) || !ids.length) return 0;
  var trashedCount = 0;
  var root = null;
  try {
    root = getExpenseProofRootFolder_();
  } catch (eRoot) {
    return 0;
  }
  var rootId = root.getId();
  ids.forEach(function (fid) {
    var id = String(fid || "").trim();
    if (!id) return;
    try {
      var f = DriveApp.getFileById(id);
      if (isFileInsideFolder_(f, rootId) && !f.isTrashed()) {
        f.setTrashed(true);
        trashedCount++;
      }
    } catch (eFile) {}
  });
  return trashedCount;
}

function apiGetExpenses(params) {
  params = params || {};
  var auth = requirePermission_(params, "chi_phi", "view");
  if (auth.error) return auth;

  var nam = String(params.nam || "").trim();
  var thang = String(params.thang || "").trim();
  var kyFilter = normalizeExpenseKy_(params.ky || "");
  var nhomFilter = String(params.nhom_chi_phi || "").trim().toUpperCase();
  var statusFilter = String(params.trang_thai || "").trim().toUpperCase();
  var q = String(params.q || "").trim().toLowerCase();

  var expCacheKey = "";
  if (!q) {
    expCacheKey = "exp_v1|" +
      cacheVer_("DB_CHI_PHI") + "|" +
      cacheVer_("DB_TAI_KHOAN") + "|" +
      cacheVer_("DB_HOA_HONG") + "|" +
      cacheVer_("DB_DANH_MUC") + "|" +
      kyFilter + "|" + nam + "|" + thang + "|" + nhomFilter + "|" + statusFilter;
    try {
      var cachedExp = cacheGetChunked_(expCacheKey, 16);
      if (cachedExp) return cachedExp;
    } catch (eExpRead) {}
  }

  ensureDatabaseSchema_();
  var tkLookup = buildBankAccountLookup_();
  var rows = getSheetObjects_("DB_CHI_PHI") || [];
  var items = [];
  var summary = {
    paid_total: 0,
    paid_count: 0,
    pending_total: 0,
    pending_count: 0,
    total_all: 0,
    count: 0,
    by_group: { LUONG: 0, BHXH: 0, THUE: 0, VAN_HANH: 0 },
    commission_paid_ref: 0
  };

  rows.forEach(function (r) {
    if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
    var eff = resolveExpenseDate_(r);
    var ky = eff.ky;
    var effYm = eff.ym;

    if (kyFilter && effYm !== kyFilter) return;
    if (nam && effYm.slice(0, 4) !== nam) return;
    if (thang && effYm.slice(5, 7) !== ("0" + thang).slice(-2)) return;

    var nhom = normalizeExpenseGroup_(r);
    if (nhomFilter && nhom !== nhomFilter) return;

    var trangThai = String(r.trang_thai || "").trim().toUpperCase() === "CHO_CHI" ? "CHO_CHI" : "DA_CHI";
    if (statusFilter && trangThai !== statusFilter) return;

    var ngayChi = eff.iso;
    var soTien = Number(r.so_tien) || ((Number(r.chi_luong) || 0) + (Number(r.chi_bhxh) || 0) + (Number(r.chi_thue) || 0) + (Number(r.chi_khac) || 0)) || 0;
    var dinhKy = r.dinh_ky === true || String(r.dinh_ky).toUpperCase() === "TRUE";
    var maTk = String(r.ma_tk_chi || "").trim();
    var tenTk = tkLookup[maTk] || String(r.ten_tk_chi || "").trim() || "";
    var chungTu = parseExpenseProofs_(r.chung_tu);

    var item = {
      id: String(r.id || "").trim(),
      ky: ky,
      ngay_chi: ngayChi,
      effective_ym: effYm,
      nhom_chi_phi: nhom,
      loai_chi_phi: String(r.loai_chi_phi || "").trim(),
      so_tien: soTien,
      ma_tk_chi: maTk,
      ten_tk_chi: tenTk,
      nguoi_chi: String(r.nguoi_chi || "").trim(),
      trang_thai: trangThai,
      dinh_ky: dinhKy,
      ghi_chu: String(r.ghi_chu || "").trim(),
      chung_tu: chungTu
    };

    if (q) {
      var proofNames = chungTu.map(function (p) { return p.name || ""; }).join(" ");
      var hay = [item.id, item.ky, item.ngay_chi, item.nhom_chi_phi, item.loai_chi_phi, item.ten_tk_chi, item.nguoi_chi, item.ghi_chu, proofNames].join(" ").toLowerCase();
      if (hay.indexOf(q) < 0) return;
    }

    if (trangThai === "DA_CHI") {
      summary.paid_total += soTien;
      summary.paid_count += 1;
      summary.by_group[nhom] = (summary.by_group[nhom] || 0) + soTien;
    } else {
      summary.pending_total += soTien;
      summary.pending_count += 1;
    }
    summary.total_all += soTien;
    summary.count += 1;
    items.push(item);
  });

  // Tham chiếu Hoa hồng đã chi trả theo ngày thực chi
  (getSheetObjects_("DB_HOA_HONG") || []).forEach(function (hh) {
    if (hh.da_xoa === true || String(hh.da_xoa).toUpperCase() === "TRUE") return;
    if (String(hh.trang_thai || "").trim().toUpperCase() !== "DA_CHI_TRA") return;
    var hhPayIso = parseToIsoDate_(pick_(hh, ["ngay_chi_tra", "ngay"]));
    var hhKy = (hhPayIso && hhPayIso.length >= 7)
      ? hhPayIso.slice(0, 7)
      : parseMonthKey_(pick_(hh, ["ky", "thang"]), "");
    if (kyFilter && hhKy !== kyFilter) return;
    if (nam && hhKy.slice(0, 4) !== nam) return;
    if (thang && hhKy.slice(5, 7) !== ("0" + thang).slice(-2)) return;
    summary.commission_paid_ref += Number(hh.tien_hoa_hong) || 0;
  });

  items.sort(function (a, b) {
    if (a.trang_thai !== b.trang_thai) return a.trang_thai === "CHO_CHI" ? -1 : 1;
    var da = a.ngay_chi || (a.ky ? a.ky + "-01" : "");
    var db = b.ngay_chi || (b.ky ? b.ky + "-01" : "");
    if (da !== db) return da < db ? 1 : -1;
    if (a.ky !== b.ky) return a.ky < b.ky ? 1 : -1;
    return a.id < b.id ? 1 : -1;
  });

  var outExp = { ok: true, items: items, summary: summary, categories: getExpenseCategoriesList_() };
  if (expCacheKey) {
    try { cachePutChunked_(expCacheKey, outExp, 180, 16); } catch (eExpWrite) {}
  }
  return outExp;
}

function getExpenseCategoriesList_() {
  var rows = getSheetObjects_("DB_DANH_MUC") || [];
  var out = [];
  rows.forEach(function (r) {
    var nhomRaw = String(r.nhom || "").trim().toUpperCase();
    if (nhomRaw.indexOf("DM_CP_") !== 0) return;
    var g = nhomRaw.slice(6);
    if (["LUONG", "BHXH", "THUE", "VAN_HANH"].indexOf(g) < 0) return;
    var ma = String(r.ma || "").trim();
    var ten = String(r.ten || "").trim();
    if (!ma || !ten) return;
    out.push({ nhom_chi_phi: g, ma: ma, ten: ten });
  });
  return out;
}

function apiGetExpenseCategories(params) {
  params = params || {};
  var auth = requirePermission_(params, "chi_phi", "view");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  return { ok: true, items: getExpenseCategoriesList_() };
}

function apiSaveExpenseCategory(params) {
  params = params || {};
  var auth = requirePermission_(params, [["chi_phi", "create"], ["chi_phi", "edit"]]);
  if (auth.error) return auth;

  var nhom = String(params.nhom_chi_phi || "VAN_HANH").trim().toUpperCase();
  if (["LUONG", "BHXH", "THUE", "VAN_HANH"].indexOf(nhom) < 0) nhom = "VAN_HANH";
  var ten = String(params.ten || "").trim();
  if (!ten) return { error: "Vui lòng nhập tên danh mục chi phí" };

  var ma = String(params.ma || "").trim().toUpperCase().replace(/[^A-Z0-9_]+/g, "_");
  if (!ma) {
    var slug = ten.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[đĐ]/g, "D")
      .toUpperCase().replace(/[^A-Z0-9]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 24);
    ma = slug || ("CP_" + String(Date.now()).slice(-6));
  }
  var oldMa = String(params.old_ma || "").trim();
  var oldNhom = String(params.old_nhom || nhom).trim().toUpperCase();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_DANH_MUC");
    var cNhom = colOf_(t, "nhom"), cMa = colOf_(t, "ma"), cTen = colOf_(t, "ten");
    if (cNhom < 0 || cMa < 0 || cTen < 0) return { error: "DB_DANH_MUC thiếu cột nhom/ma/ten" };

    var targetNhomKey = "DM_CP_" + nhom;
    var oldNhomKey = "DM_CP_" + oldNhom;
    var foundIdx = -1;

    if (oldMa) {
      for (var i = 0; i < t.values.length; i++) {
        if (String(t.values[i][cNhom]).trim() === oldNhomKey && String(t.values[i][cMa]).trim() === oldMa) {
          foundIdx = i;
          break;
        }
      }
    }

    // Kiểm tra trùng tên trong cùng nhóm
    for (var j = 0; j < t.values.length; j++) {
      if (j === foundIdx) continue;
      if (String(t.values[j][cNhom]).trim() === targetNhomKey &&
          String(t.values[j][cTen]).trim().toLowerCase() === ten.toLowerCase()) {
        return { error: "Danh mục \"" + ten + "\" đã tồn tại trong nhóm này" };
      }
    }

    if (foundIdx >= 0) {
      var row = t.values[foundIdx].slice();
      row[cNhom] = targetNhomKey;
      row[cMa] = ma;
      row[cTen] = ten;
      t.sh.getRange(foundIdx + 2, 1, 1, t.head.length).setValues([row]);
      bumpVer_("DB_DANH_MUC");
      writeAuditLog_("chi_phi", "UPDATE_CAT", ma, "Cập nhật danh mục chi phí: " + ten, null, { nhom: nhom, ma: ma, ten: ten });
    } else {
      // Đảm bảo mã không trùng trong nhóm
      var dupCount = 0;
      var baseMa = ma;
      while (t.values.some(function (r) { return String(r[cNhom]).trim() === targetNhomKey && String(r[cMa]).trim() === ma; })) {
        dupCount++;
        ma = baseMa + "_" + dupCount;
      }
      var newRow = new Array(t.head.length).fill("");
      newRow[cNhom] = targetNhomKey;
      newRow[cMa] = ma;
      newRow[cTen] = ten;
      t.sh.appendRow(newRow);
      bumpVer_("DB_DANH_MUC");
      writeAuditLog_("chi_phi", "CREATE_CAT", ma, "Thêm danh mục chi phí: " + ten, null, { nhom: nhom, ma: ma, ten: ten });
    }
    _MEMO_ = {};
    return { ok: true, items: getExpenseCategoriesList_() };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteExpenseCategory(params) {
  params = params || {};
  var auth = requirePermission_(params, [["chi_phi", "delete"], ["chi_phi", "edit"]]);
  if (auth.error) return auth;

  var nhom = String(params.nhom_chi_phi || "").trim().toUpperCase();
  var ma = String(params.ma || "").trim();
  if (!nhom || !ma) return { error: "Thiếu thông tin danh mục cần xóa" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_DANH_MUC");
    var cNhom = colOf_(t, "nhom"), cMa = colOf_(t, "ma"), cTen = colOf_(t, "ten");
    var nhomKey = "DM_CP_" + nhom;
    var foundIdx = -1;
    for (var i = 0; i < t.values.length; i++) {
      if (String(t.values[i][cNhom]).trim() === nhomKey && String(t.values[i][cMa]).trim() === ma) {
        foundIdx = i;
        break;
      }
    }
    if (foundIdx < 0) return { error: "Không tìm thấy danh mục cần xóa" };
    var deletedName = String(t.values[foundIdx][cTen] || ma);
    t.sh.deleteRow(foundIdx + 2);
    bumpVer_("DB_DANH_MUC");
    _MEMO_ = {};
    writeAuditLog_("chi_phi", "DELETE_CAT", ma, "Xóa danh mục chi phí: " + deletedName, null, null);
    return { ok: true, items: getExpenseCategoriesList_() };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveExpense(params) {
  params = params || {};
  var id = String(params.id || "").trim();
  var isEdit = !!id;
  var auth = requirePermission_(params, "chi_phi", isEdit ? "edit" : "create");
  if (auth.error) return auth;

  var ky = normalizeExpenseKy_(params.ky || "");
  if (!/^\d{4}-\d{2}$/.test(ky)) {
    return { error: "Kỳ chi phí phải theo định dạng YYYY-MM (vd: 2026-12)" };
  }

  var nhom = String(params.nhom_chi_phi || "VAN_HANH").trim().toUpperCase();
  if (["LUONG", "BHXH", "THUE", "VAN_HANH"].indexOf(nhom) < 0) nhom = "VAN_HANH";

  var soTien = Math.max(0, Number(params.so_tien) || 0);
  if (soTien <= 0) {
    return { error: "Số tiền chi phí phải lớn hơn 0" };
  }

  var loaiChiPhi = String(params.loai_chi_phi || "").trim();
  if (!loaiChiPhi) return { error: "Vui lòng nhập tên khoản chi" };

  var trangThai = String(params.trang_thai || "DA_CHI").trim().toUpperCase() === "CHO_CHI" ? "CHO_CHI" : "DA_CHI";
  var ngayChi = params.ngay_chi ? parseIso_(params.ngay_chi) : (trangThai === "DA_CHI" ? new Date() : "");
  if (trangThai === "DA_CHI" && (!ngayChi || isNaN(ngayChi.getTime()))) {
    return { error: "Vui lòng nhập ngày chi hợp lệ cho khoản đã chi" };
  }
  var maTkChi = String(params.ma_tk_chi || "").trim();
  var nguoiChi = String(params.nguoi_chi || "").trim();
  var dinhKy = params.dinh_ky === true || String(params.dinh_ky).toUpperCase() === "TRUE";
  var ghiChu = String(params.ghi_chu || "").trim();
  var chungTuStr = serializeExpenseProofs_(params.chung_tu);
  var removedProofIds = Array.isArray(params.removed_proof_ids) ? params.removed_proof_ids : [];

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_CHI_PHI");
    var actor = getCurrentActor_("");
    var now = new Date();
    var cKy = colOf_(t, "ky");
    var cProof = colOf_(t, "chung_tu");

    if (isEdit) {
      var idx = findRowIdx_(t, "id", id);
      if (idx < 0) return { error: "Không tìm thấy bản ghi chi phí: " + id };
      var row = t.values[idx].slice();
      var before = {
        ky: normalizeExpenseKy_(row[cKy]),
        nhom_chi_phi: row[colOf_(t, "nhom_chi_phi")],
        loai_chi_phi: row[colOf_(t, "loai_chi_phi")],
        so_tien: row[colOf_(t, "so_tien")],
        trang_thai: row[colOf_(t, "trang_thai")]
      };
      setCol_(t, row, "ky", ky);
      setCol_(t, row, "ngay_chi", ngayChi || "");
      setCol_(t, row, "nhom_chi_phi", nhom);
      setCol_(t, row, "loai_chi_phi", loaiChiPhi);
      setCol_(t, row, "so_tien", soTien);
      setCol_(t, row, "ma_tk_chi", maTkChi);
      setCol_(t, row, "nguoi_chi", nguoiChi);
      setCol_(t, row, "trang_thai", trangThai);
      setCol_(t, row, "dinh_ky", dinhKy);
      setCol_(t, row, "ghi_chu", ghiChu);
      setCol_(t, row, "chung_tu", chungTuStr);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", actor);
      var rowNum = idx + 2;
      if (cKy >= 0) try { t.sh.getRange(rowNum, cKy + 1).setNumberFormat("@"); } catch (eFmt1) {}
      if (cProof >= 0) try { t.sh.getRange(rowNum, cProof + 1).setNumberFormat("@"); } catch (eFmt2) {}
      t.sh.getRange(rowNum, 1, 1, t.head.length).setValues([row]);
      if (removedProofIds.length) trashExpenseProofFilesByIds_(removedProofIds);
      bumpVer_("DB_CHI_PHI");
      writeAuditLog_("chi_phi", "UPDATE", id, "Cập nhật khoản chi " + loaiChiPhi + " (" + ky + ")", before, { ky: ky, nhom_chi_phi: nhom, so_tien: soTien, trang_thai: trangThai });
      return { ok: true, id: id };
    } else {
      var newId = nextId_(t, { key: "id", prefix: "CP" });
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "ky", ky);
      setCol_(t, newRow, "ngay_chi", ngayChi || "");
      setCol_(t, newRow, "nhom_chi_phi", nhom);
      setCol_(t, newRow, "loai_chi_phi", loaiChiPhi);
      setCol_(t, newRow, "so_tien", soTien);
      setCol_(t, newRow, "ma_tk_chi", maTkChi);
      setCol_(t, newRow, "nguoi_chi", nguoiChi);
      setCol_(t, newRow, "trang_thai", trangThai);
      setCol_(t, newRow, "dinh_ky", dinhKy);
      setCol_(t, newRow, "ghi_chu", ghiChu);
      setCol_(t, newRow, "chung_tu", chungTuStr);
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", actor);
      setCol_(t, newRow, "da_xoa", false);
      var newRowNum = t.sh.getLastRow() + 1;
      if (cKy >= 0) try { t.sh.getRange(newRowNum, cKy + 1).setNumberFormat("@"); } catch (eFmt3) {}
      if (cProof >= 0) try { t.sh.getRange(newRowNum, cProof + 1).setNumberFormat("@"); } catch (eFmt4) {}
      t.sh.getRange(newRowNum, 1, 1, t.head.length).setValues([newRow]);
      bumpVer_("DB_CHI_PHI");
      writeAuditLog_("chi_phi", "CREATE", newId, "Thêm khoản chi " + loaiChiPhi + " (" + ky + ")", null, { ky: ky, nhom_chi_phi: nhom, so_tien: soTien, trang_thai: trangThai });
      return { ok: true, id: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

function apiMarkExpensePaid(params) {
  params = params || {};
  var auth = requirePermission_(params, "chi_phi", "edit");
  if (auth.error) return auth;
  var id = String(params.id || "").trim();
  if (!id) return { error: "Thiếu mã khoản chi" };
  var nextStatus = String(params.trang_thai || "DA_CHI").trim().toUpperCase() === "CHO_CHI" ? "CHO_CHI" : "DA_CHI";

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_CHI_PHI");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy bản ghi chi phí: " + id };
    var row = t.values[idx].slice();
    var actor = getCurrentActor_("");
    var now = new Date();
    setCol_(t, row, "trang_thai", nextStatus);
    if (nextStatus === "DA_CHI") {
      var curDate = row[colOf_(t, "ngay_chi")];
      if (!curDate) setCol_(t, row, "ngay_chi", params.ngay_chi ? parseIso_(params.ngay_chi) : now);
    }
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", actor);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_CHI_PHI");
    writeAuditLog_("chi_phi", "STATUS", id, "Đổi trạng thái khoản chi " + id + " -> " + nextStatus, null, { trang_thai: nextStatus });
    return { ok: true, id: id, trang_thai: nextStatus };
  } finally {
    lock.releaseLock();
  }
}

function apiCloneRecurringExpenses(params) {
  params = params || {};
  var auth = requirePermission_(params, "chi_phi", "create");
  if (auth.error) return auth;

  var now = new Date();
  var targetKy = String(params.target_ky || "").trim();
  if (!/^\d{4}-\d{2}$/.test(targetKy)) {
    targetKy = now.getFullYear() + "-" + ("0" + (now.getMonth() + 1)).slice(-2);
  }
  var sourceKy = String(params.source_ky || "").trim();
  if (!/^\d{4}-\d{2}$/.test(sourceKy)) {
    var parts = targetKy.split("-");
    var dPrev = new Date(Number(parts[0]), Number(parts[1]) - 2, 1);
    sourceKy = dPrev.getFullYear() + "-" + ("0" + (dPrev.getMonth() + 1)).slice(-2);
  }
  if (sourceKy === targetKy) {
    return { error: "Kỳ nguồn và kỳ đích phải khác nhau" };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_CHI_PHI");
    var allObjs = getSheetObjects_("DB_CHI_PHI") || [];
    var existingKeys = {};
    var templates = [];

    allObjs.forEach(function (r) {
      if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
      var ky = normalizeExpenseKy_(r.ky);
      var nhom = normalizeExpenseGroup_(r);
      var lcp = String(r.loai_chi_phi || "").trim();
      var sig = nhom + "|" + lcp.toLowerCase();
      if (ky === targetKy) {
        existingKeys[sig] = true;
      } else if (ky === sourceKy) {
        var isRec = r.dinh_ky === true || String(r.dinh_ky).toUpperCase() === "TRUE";
        if (isRec) templates.push({ r: r, nhom: nhom, lcp: lcp, sig: sig });
      }
    });

    if (!templates.length) {
      return { ok: true, created: 0, skipped: 0, source_ky: sourceKy, target_ky: targetKy, message: "Không tìm thấy khoản chi cố định nào ở kỳ " + sourceKy };
    }

    var actor = getCurrentActor_("");
    var created = 0, skipped = 0;
    var rowsToAppend = [];

    // Tính base số ID hiện tại để sinh tuần tự khi append nhiều dòng
    var maxId = 0;
    var cId = colOf_(t, "id");
    t.values.forEach(function (rv) {
      var m = String(rv[cId] || "").match(/^CP-(\d+)$/);
      if (m && +m[1] > maxId) maxId = +m[1];
    });

    templates.forEach(function (tpl) {
      if (existingKeys[tpl.sig]) {
        skipped++;
        return;
      }
      existingKeys[tpl.sig] = true;
      maxId++;
      var newId = "CP-" + ("000" + maxId).slice(-4);
      var r = tpl.r;
      var amt = Number(r.so_tien) || ((Number(r.chi_luong) || 0) + (Number(r.chi_bhxh) || 0) + (Number(r.chi_thue) || 0) + (Number(r.chi_khac) || 0));
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "ky", targetKy);
      setCol_(t, newRow, "ngay_chi", "");
      setCol_(t, newRow, "nhom_chi_phi", tpl.nhom);
      setCol_(t, newRow, "loai_chi_phi", tpl.lcp);
      setCol_(t, newRow, "so_tien", amt);
      setCol_(t, newRow, "ma_tk_chi", String(r.ma_tk_chi || "").trim());
      setCol_(t, newRow, "nguoi_chi", String(r.nguoi_chi || "").trim());
      setCol_(t, newRow, "trang_thai", "CHO_CHI");
      setCol_(t, newRow, "dinh_ky", true);
      setCol_(t, newRow, "ghi_chu", String(r.ghi_chu || "").trim());
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", actor);
      setCol_(t, newRow, "da_xoa", false);
      rowsToAppend.push(newRow);
      created++;
    });

    if (rowsToAppend.length) {
      var startRow = t.sh.getLastRow() + 1;
      var cKyClone = colOf_(t, "ky");
      if (cKyClone >= 0) {
        try { t.sh.getRange(startRow, cKyClone + 1, rowsToAppend.length, 1).setNumberFormat("@"); } catch (eFmtClone) {}
      }
      t.sh.getRange(startRow, 1, rowsToAppend.length, t.head.length).setValues(rowsToAppend);
      bumpVer_("DB_CHI_PHI");
      writeAuditLog_("chi_phi", "CLONE_RECURRING", targetKy, "Nhân bản " + created + " khoản chi cố định từ " + sourceKy + " sang " + targetKy, null, { created: created, skipped: skipped });
    }

    return { ok: true, created: created, skipped: skipped, source_ky: sourceKy, target_ky: targetKy };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteExpense(params) {
  params = params || {};
  var auth = requirePermission_(params, "chi_phi", "delete");
  if (auth.error) return auth;
  var id = String(params.id || "").trim();
  if (!id) return { error: "Thiếu mã chi phí cần xóa" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_CHI_PHI");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy bản ghi chi phí: " + id };
    var row = t.values[idx].slice();
    var actor = getCurrentActor_("");
    setCol_(t, row, "da_xoa", true);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", actor);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_CHI_PHI");
    writeAuditLog_("chi_phi", "DELETE", id, "Xóa chi phí " + id + " (kỳ " + normalizeExpenseKy_(row[colOf_(t, "ky")]) + ")", null, null);
    return { ok: true, id: id };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Upload chứng từ chi phí lên thư mục riêng trên Google Drive:
 * AccountingCenter_ChungTuChiPhi / YYYY / MM
 */
function apiUploadExpenseProof(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, [["chi_phi", "create"], ["chi_phi", "edit"]]);
  if (auth.error) return auth;

  var base64Data = String(payload.base64 || "");
  if (!base64Data) return { error: "Không có dữ liệu tệp chứng từ" };
  var origName = String(payload.fileName || ("ChungTu_" + Utilities.formatDate(new Date(), TZ_, "yyyyMMdd_HHmmss") + ".png")).trim();
  var mimeType = String(payload.mimeType || "application/octet-stream").trim();

  var ym = "";
  if (payload.ngay_chi) {
    var dNgay = parseIso_(payload.ngay_chi);
    if (dNgay && !isNaN(dNgay.getTime())) {
      ym = Utilities.formatDate(dNgay, TZ_, "yyyy-MM");
    }
  }
  if (!ym) ym = normalizeExpenseKy_(payload.ky || "");

  try {
    var folderInfo = getExpenseProofFolder_(ym);
    var rawBase64 = base64Data.indexOf(",") >= 0 ? base64Data.split(",")[1] : base64Data;
    var decoded = Utilities.base64Decode(rawBase64);
    var safePrefix = payload.expense_id ? (String(payload.expense_id).trim() + "_") : "";
    var finalName = safePrefix && origName.indexOf(safePrefix) !== 0 ? (safePrefix + origName) : origName;
    var blob = Utilities.newBlob(decoded, mimeType, finalName);
    var file = folderInfo.monthFolder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (eShare) {}

    return {
      ok: true,
      file: {
        id: file.getId(),
        name: file.getName(),
        url: file.getUrl(),
        mimeType: file.getMimeType() || mimeType,
        size: file.getSize() || Number(payload.size) || 0,
        folder_ym: folderInfo.ym,
        uploaded_at: Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd HH:mm:ss"),
        source: "drive"
      },
      folder: {
        id: folderInfo.monthFolder.getId(),
        ym: folderInfo.ym,
        url: folderInfo.monthFolder.getUrl(),
        root_url: folderInfo.root.getUrl()
      }
    };
  } catch (err) {
    return { error: "Lỗi upload chứng từ chi phí lên Google Drive: " + err.message };
  }
}

/**
 * Lấy thông tin thư mục chứng từ chi phí (AccountingCenter_ChungTuChiPhi) và danh sách tệp theo YYYY/MM
 */
function apiGetExpenseProofCenter(params) {
  params = params || {};
  var auth = requirePermission_(params, "chi_phi", "view");
  if (auth.error) return auth;

  var filterYear = String(params.year || "").trim();
  var filterMonth = String(params.month || "").trim();
  if (filterMonth && filterMonth.length === 1) filterMonth = "0" + filterMonth;

  try {
    var root = getExpenseProofRootFolder_();
    var subFolders = [];
    var proofToExpense = {};

    (getSheetObjects_("DB_CHI_PHI") || []).forEach(function (r) {
      if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
      var eff = resolveExpenseDate_(r);
      var proofs = parseExpenseProofs_(r.chung_tu);
      proofs.forEach(function (p) {
        if (!p.id) return;
        proofToExpense[p.id] = {
          expense_id: String(r.id || "").trim(),
          loai_chi_phi: String(r.loai_chi_phi || "").trim(),
          ky: eff.ky,
          ngay_chi: eff.iso,
          so_tien: Number(r.so_tien) || 0,
          trang_thai: String(r.trang_thai || "DA_CHI").trim().toUpperCase()
        };
      });
    });

    var items = [];
    var yIt = root.getFolders();
    while (yIt.hasNext()) {
      var yf = yIt.next();
      var yName = yf.getName();
      if (!/^\d{4}$/.test(yName)) continue;
      var mIt = yf.getFolders();
      while (mIt.hasNext()) {
        var mf = mIt.next();
        var mName = mf.getName();
        if (!/^\d{2}$/.test(mName)) continue;
        var ym = yName + "-" + mName;
        subFolders.push({
          year: yName,
          month: mName,
          ym: ym,
          id: mf.getId(),
          url: mf.getUrl()
        });
        if (filterYear && yName !== filterYear) continue;
        if (filterMonth && mName !== filterMonth) continue;

        var fIt = mf.getFiles();
        while (fIt.hasNext()) {
          if (items.length >= 250) break;
          var file = fIt.next();
          if (file.isTrashed()) continue;
          var fid = file.getId();
          var linked = proofToExpense[fid] || null;
          items.push({
            id: fid,
            name: file.getName(),
            url: file.getUrl(),
            mimeType: file.getMimeType() || "",
            size: file.getSize() || 0,
            ym: ym,
            folder_url: mf.getUrl(),
            updated_at: Utilities.formatDate(file.getLastUpdated(), TZ_, "yyyy-MM-dd HH:mm"),
            expense: linked
          });
        }
      }
    }

    subFolders.sort(function (a, b) { return a.ym < b.ym ? 1 : -1; });
    items.sort(function (a, b) { return a.updated_at < b.updated_at ? 1 : -1; });

    return {
      ok: true,
      root_folder: {
        id: root.getId(),
        name: root.getName(),
        url: root.getUrl()
      },
      sub_folders: subFolders,
      items: items
    };
  } catch (err) {
    return { error: "Không đọc được thư mục chứng từ Drive: " + err.message };
  }
}

/**
 * Xóa chứng từ chi phí: chuyển file trên Google Drive vào Thùng rác và gỡ liên kết khỏi DB_CHI_PHI (nếu có)
 */
function apiDeleteExpenseProofFile(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, [["chi_phi", "edit"], ["chi_phi", "delete"]]);
  if (auth.error) return auth;

  var fileId = String(payload.file_id || payload.id || "").trim();
  var expenseId = String(payload.expense_id || "").trim();
  var targetUrl = String(payload.url || "").trim();
  if (!fileId && !targetUrl) return { error: "Thiếu thông tin chứng từ cần xóa" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var trashed = false;
    if (fileId) {
      trashed = trashExpenseProofFilesByIds_([fileId]) > 0;
    }

    var updatedProofs = null;
    if (expenseId) {
      ensureDatabaseSchema_();
      var t = readTable_("DB_CHI_PHI");
      var idx = findRowIdx_(t, "id", expenseId);
      if (idx >= 0) {
        var row = t.values[idx].slice();
        var curProofs = parseExpenseProofs_(row[colOf_(t, "chung_tu")]);
        updatedProofs = curProofs.filter(function (p) {
          if (fileId && p.id === fileId) return false;
          if (targetUrl && p.url === targetUrl) return false;
          return true;
        });
        setCol_(t, row, "chung_tu", serializeExpenseProofs_(updatedProofs));
        setCol_(t, row, "sua_luc", new Date());
        setCol_(t, row, "sua_boi", getCurrentActor_(""));
        var rowNum = idx + 2;
        var cProof = colOf_(t, "chung_tu");
        if (cProof >= 0) try { t.sh.getRange(rowNum, cProof + 1).setNumberFormat("@"); } catch (eFmt) {}
        t.sh.getRange(rowNum, 1, 1, t.head.length).setValues([row]);
        bumpVer_("DB_CHI_PHI");
      }
    }

    writeAuditLog_("chi_phi", "DELETE_PROOF", expenseId || fileId, "Xóa chứng từ chi phí (trash Drive=" + trashed + ")", null, { file_id: fileId, expense_id: expenseId });
    return { ok: true, trashed: trashed, items: updatedProofs };
  } finally {
    lock.releaseLock();
  }
}
