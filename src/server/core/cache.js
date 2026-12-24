/* ===== CORE: CHUNKED CACHE, SHEET READERS & CUSTOMER INDEX ===== */


var _MEMO_ = {};
var _VER_MEMO_ = {};
var _SCRIPT_CACHE_ = null;
var _KH_INDEX_SHEETS_ = [
  "DB_KHACH_HANG",
  "DB_LICH_SU_HOAT_DONG",
  "DB_PHAN_CONG",
  "DB_PHI_DV",
  "DB_GIAO_DICH",
  "DB_NHAN_VIEN",
  "DB_DANH_MUC"
];

function getScriptCache_() {
  if (!_SCRIPT_CACHE_) _SCRIPT_CACHE_ = CacheService.getScriptCache();
  return _SCRIPT_CACHE_;
}

/** Đọc tab một lần cho mỗi lần gọi máy chủ; các hàm dùng chung không đọc lại Sheet. */
/** Số phiên bản duy nhất: mốc thời gian + ngẫu nhiên, tránh trùng khi ghi liên tiếp. */
function newVer_() {
  return String(new Date().getTime()) + "_" + Math.random().toString(36).slice(2);
}

/** Phiên bản theo từng tab. Ghi DB_PHI_DV hoặc DB_GIAO_DICH không làm mất cache DB_KHACH_HANG. */
function cacheVer_(name) {
  var k = String(name || "_");
  if (_VER_MEMO_[k]) return _VER_MEMO_[k];
  var cache = getScriptCache_();
  var key = "ver|" + k;
  var v = cache.get(key);
  if (!v) {
    v = newVer_();
    cache.put(key, v, 21600);
  }
  _VER_MEMO_[k] = v;
  return v;
}

/** Tăng phiên bản theo bảng cụ thể và xóa memo trong request hiện tại để không đọc dữ liệu cũ. */
function bumpVer_(name) {
  var cache = getScriptCache_();
  var v = newVer_();
  if (name) {
    var k = String(name);
    try { SpreadsheetApp.flush(); } catch (eFlush) {}
    cache.put("ver|" + k, v, 21600);
    _VER_MEMO_[k] = v;
    if (_MEMO_) {
      delete _MEMO_[k + "|vis"];
      delete _MEMO_[k + "|all"];
      delete _MEMO_["raw|" + k];
      if (k === "DB_DANH_MUC") {
        Object.keys(_MEMO_).forEach(function (mk) {
          if (mk.indexOf("dm|") === 0) delete _MEMO_[mk];
        });
      }
      if (_KH_INDEX_SHEETS_.indexOf(k) >= 0) delete _MEMO_._khIndex;
    }
  } else {
    try { SpreadsheetApp.flush(); } catch (eFlush) {}
    cache.put("ver|_", v, 21600);
    _VER_MEMO_ = {};
    _MEMO_ = {};
  }
}

/** Khóa index khách: chỉ đổi khi một trong các tab cấu thành đổi, đọc batch 1 lần qua getAll. */
function indexVer_() {
  var missingKeys = [];
  var missingNames = [];
  for (var i = 0; i < _KH_INDEX_SHEETS_.length; i++) {
    var s = _KH_INDEX_SHEETS_[i];
    if (!_VER_MEMO_[s]) {
      missingNames.push(s);
      missingKeys.push("ver|" + s);
    }
  }
  if (missingKeys.length) {
    var cache = getScriptCache_();
    var fetched = cache.getAll(missingKeys) || {};
    var toPut = {};
    var hasPut = false;
    for (var j = 0; j < missingNames.length; j++) {
      var sName = missingNames[j];
      var cKey = "ver|" + sName;
      var val = fetched[cKey];
      if (!val) {
        val = newVer_();
        toPut[cKey] = val;
        hasPut = true;
      }
      _VER_MEMO_[sName] = val;
    }
    if (hasPut) cache.putAll(toPut, 21600);
  }
  return _KH_INDEX_SHEETS_.map(function (s) { return _VER_MEMO_[s]; }).join(".");
}

function cacheGetChunked_(key, maxChunks) {
  var cache = getScriptCache_();
  var n = parseInt(cache.get(key + "|n") || "0", 10);
  if (!(n > 0) || (maxChunks && n > maxChunks)) return null;
  var chunkKeys = [];
  for (var i = 0; i < n; i++) chunkKeys.push(key + "|" + i);
  var fetched = cache.getAll(chunkKeys) || {};
  var parts = [];
  for (var j = 0; j < n; j++) {
    var p = fetched[key + "|" + j];
    if (p == null) return null;
    parts.push(p);
  }
  return JSON.parse(parts.join(""));
}

function cachePutChunked_(key, json, ttlSec, maxChunks) {
  var CH = 90000;
  var chunks = Math.max(1, Math.ceil(json.length / CH));
  if (maxChunks && chunks > maxChunks) return false;
  var payload = {};
  for (var k = 0; k < chunks; k++) {
    payload[key + "|" + k] = json.substr(k * CH, CH);
  }
  payload[key + "|n"] = String(chunks);
  getScriptCache_().putAll(payload, ttlSec);
  return true;
}

/** Đệm một tab đã đọc (chia nhỏ & đọc/ghi batch qua getAll/putAll). */
function cachedRaw_(name) {
  var memoKey = "raw|" + String(name);
  if (_MEMO_ && _MEMO_[memoKey]) return _MEMO_[memoKey];
  var key = "raw|" + name + "|" + cacheVer_(name);
  var cached = null;
  try {
    cached = cacheGetChunked_(key, 40);
  } catch (eRead) {
    cached = null;
  }
  if (cached) {
    if (!_MEMO_) _MEMO_ = {};
    _MEMO_[memoKey] = cached;
    return cached;
  }
  var rows = getSheetObjectsRaw_(name);
  try {
    cachePutChunked_(key, JSON.stringify(rows), 1800, 40);
  } catch (eWrite) {}
  if (!_MEMO_) _MEMO_ = {};
  _MEMO_[memoKey] = rows;
  return rows;
}

function getSheetObjects_(name, includeHidden) {
  try {
    var key = String(name) + (includeHidden ? "|all" : "|vis");
    if (!_MEMO_) _MEMO_ = {};
    if (_MEMO_[key]) return _MEMO_[key];
    var all = cachedRaw_(name) || [];
    var rows = includeHidden ? all : all.filter(function (o) {
      return !(o._hidden === true);
    });
    _MEMO_[key] = rows;
    return rows;
  } catch (err) {
    console.error("getSheetObjects_ " + name, err);
    return [];
  }
}

function normKey_(h) {
  return String(h == null ? "" : h)
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "_")
    .replace(/[^\w]/g, "");
}

function getSheetObjectsRaw_(name) {
  try {
    var sh = getSheet_(name);
    if (!sh) return [];
    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return [];
    var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
    var headers = [];
    for (var h = 0; h < values[0].length; h++) {
      headers.push(normKey_(values[0][h]));
    }
    var rows = [];
    for (var i = 1; i < values.length; i++) {
      var row = values[i];
      var obj = {};
      var any = false;
      for (var c = 0; c < headers.length; c++) {
        if (!headers[c]) continue;
        var v = row[c];
        if (v instanceof Date) {
          try {
            v = Utilities.formatDate(v, Session.getScriptTimeZone(), "dd/MM/yyyy");
          } catch (e1) {
            v = "";
          }
        } else if (typeof v === "string" && v.charAt(0) === "'") {
          v = v.substring(1);
        }
        if (v !== "" && v != null) any = true;
        obj[headers[c]] = v;
      }
      if (!any) continue;
      var dx = obj.da_xoa;
      obj._hidden = (dx === true || dx === "TRUE" || dx === 1 || String(dx || "").toUpperCase() === "TRUE");
      rows.push(obj);
    }
    return rows;
  } catch (err) {
    console.error("getSheetObjectsRaw_ " + name, err);
    return [];
  }
}


/** Index KH đã join trạng thái + NV — cache 5 phút theo ver */
/** Cột theo_doi: trống hoặc TRUE = theo dõi; FALSE = bỏ theo dõi. */

function getDanhMucMap_(nhom) {
  try {
    if (!_MEMO_) _MEMO_ = {};
    var mkey = "dm|" + nhom;
    if (_MEMO_[mkey]) return _MEMO_[mkey];
    var map = getDanhMucMapRaw_(nhom);
    _MEMO_[mkey] = map;
    return map;
  } catch (err) {
    console.error("getDanhMucMap_", nhom, err);
    return {};
  }
}

function getDanhMucMapRaw_(nhom) {
  var rows = getSheetObjects_("DB_DANH_MUC") || [];
  var map = {};
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (String(r.nhom) !== String(nhom)) continue;
    var ma = String(r.ma || "").trim();
    if (!ma) continue;
    map[ma] = String(r.ten || ma);
  }
  if (nhom === "NHOM_TAI_KHOAN" && Object.keys(map).length === 0) {
    return {
      "THUE": "Thuế điện tử",
      "HDDT": "Hóa đơn điện tử",
      "BHXH": "Bảo hiểm xã hội",
      "CKS": "Chữ ký số (Token)",
      "NGAN_HANG": "Ngân hàng công ty"
    };
  }
  if (nhom === "HANG_MUC" && Object.keys(map).length === 0) {
    return {
      "GPKD": "GPKD",
      "HOA_HONG": "Hoa hồng",
      "KE_TOAN": "Kế toán",
      "THU_KHAC": "Thu khác"
    };
  }
  return map;
}

function getDanhMucMapsBulk_(nhoms) {
  var out = {};
  var missing = [];
  if (!_MEMO_) _MEMO_ = {};
  for (var i = 0; i < nhoms.length; i++) {
    var nm = String(nhoms[i]);
    if (_MEMO_["dm|" + nm]) {
      out[nm] = _MEMO_["dm|" + nm];
    } else {
      out[nm] = {};
      missing.push(nm);
    }
  }
  if (missing.length > 0) {
    var needSet = {};
    for (var m = 0; m < missing.length; m++) needSet[missing[m]] = true;
    var rows = getSheetObjects_("DB_DANH_MUC") || [];
    for (var r = 0; r < rows.length; r++) {
      var row = rows[r];
      var g = String(row.nhom || "");
      if (!needSet[g]) continue;
      var ma = String(row.ma || "").trim();
      if (!ma) continue;
      out[g][ma] = String(row.ten || ma);
    }
    for (var k = 0; k < missing.length; k++) {
      var gn = missing[k];
      if (gn === "NHOM_TAI_KHOAN" && Object.keys(out[gn]).length === 0) {
        out[gn] = {
          "THUE": "Thuế điện tử",
          "HDDT": "Hóa đơn điện tử",
          "BHXH": "Bảo hiểm xã hội",
          "CKS": "Chữ ký số (Token)",
          "NGAN_HANG": "Ngân hàng công ty"
        };
      } else if (gn === "HANG_MUC" && Object.keys(out[gn]).length === 0) {
        out[gn] = {
          "GPKD": "GPKD",
          "HOA_HONG": "Hoa hồng",
          "KE_TOAN": "Kế toán",
          "THU_KHAC": "Thu khác"
        };
      }
      _MEMO_["dm|" + gn] = out[gn];
    }
  }
  return out;
}

function getCustomerIndex_() {
  try {
    if (!_MEMO_) _MEMO_ = {};
    if (_MEMO_._khIndex) return _MEMO_._khIndex;

    // Thử cache liên-request (batch getAll)
    try {
      var ckey0 = "khidx2|" + indexVer_();
      var cached = cacheGetChunked_(ckey0, 30);
      if (cached && cached.length >= 0) {
        _MEMO_._khIndex = cached;
        return cached;
      }
    } catch (eC0) {}

    var mapHinh = getDanhMucMap_("LOAI_HINH") || {};
    var mapDv = getDanhMucMap_("LOAI_DV") || {};
    var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH") || {};
    var mapLoaiPhi = getDanhMucMap_("LOAI_PHI") || {};

    var today = new Date();
    today.setHours(0, 0, 0, 0);
    var todayMs = today.getTime();

    // Mapping ma_kh <-> id từ DB_KHACH_HANG để join chuẩn xác kể cả sau khi đổi ma_kh
    var items = getSheetObjects_("DB_KHACH_HANG", true) || [];
    var khIdToMa = {};
    var khMaToId = {};
    for (var k0 = 0; k0 < items.length; k0++) {
      var rkId = String(pick_(items[k0], ["id"]) || "").trim();
      var rkMa = String(pick_(items[k0], ["ma_kh", "makh", "ma"]) || "").trim();
      if (rkId && rkMa) {
        khIdToMa[rkId] = rkMa;
        khMaToId[rkMa] = rkId;
      }
    }

    var bestActive = {}, bestAny = {};
    try {
      var lichRows = getSheetObjects_("DB_LICH_SU_HOAT_DONG") || [];
      for (var i = 0; i < lichRows.length; i++) {
        var L = lichRows[i];
        var loai = String(pick_(L, ["loai", "loai_lich"]) || "").trim().toUpperCase();
        if (loai && loai !== "TRANG_THAI") continue;
        var ttCode = String(pick_(L, ["trang_thai", "trangthai"]) || "").trim();
        if (!ttCode) continue;
        var kid = String(pick_(L, ["kh_id", "khid"]) || "").trim();
        var mk = String(pick_(L, ["ma_kh", "makh", "ma"]) || "").trim();
        if (!mk && kid && khIdToMa[kid]) mk = khIdToMa[kid];
        if (!kid && mk && khMaToId[mk]) kid = khMaToId[mk];
        var tu = parseDmy_(pick_(L, ["tu_ngay", "tungay", "tu"]));
        if ((!mk && !kid) || !tu) continue;
        var tuMs = tu.getTime();
        if (tuMs > todayMs) continue;
        var den = parseDmy_(pick_(L, ["den_ngay", "denngay", "den"]));
        var payload = {
          tu: tuMs,
          trang_thai: ttCode,
          trang_thai_ten: lookupTen_(mapTrangThai, ttCode) || ttCode
        };
        var keysL = [kid, mk].filter(Boolean);
        keysL.forEach(function (kKey) {
          if (!bestAny[kKey] || tuMs > bestAny[kKey].tu) bestAny[kKey] = payload;
          if (!den || den.getTime() >= todayMs) {
            if (!bestActive[kKey] || tuMs > bestActive[kKey].tu) bestActive[kKey] = payload;
          }
        });
      }
    } catch (eL) {}

    var statusMap = {};
    for (var mkS in bestAny) {
      if (!bestAny.hasOwnProperty(mkS)) continue;
      var pick = bestActive[mkS] || bestAny[mkS];
      statusMap[mkS] = { trang_thai: pick.trang_thai, trang_thai_ten: pick.trang_thai_ten };
    }

    var nvMap = {};
    var staffMap = {};
    try {
      (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
        nvMap[String(pick_(n, ["ma_nv", "manv"]))] = pick_(n, ["ho_ten", "hoten", "ten"]);
      });
      (getSheetObjects_("DB_PHAN_CONG") || []).forEach(function (pc) {
        var tuPc = parseDmy_(pick_(pc, ["tu_ngay", "tungay"]));
        if (tuPc && tuPc.getTime() > todayMs) return;
        var denPc = parseDmy_(pick_(pc, ["den_ngay", "denngay"]));
        if (denPc && denPc.getTime() < todayMs) return;
        var kid2 = String(pick_(pc, ["kh_id", "khid"]) || "").trim();
        var mk2 = String(pick_(pc, ["ma_kh", "makh"]) || "").trim();
        if (!mk2 && kid2 && khIdToMa[kid2]) mk2 = khIdToMa[kid2];
        if (!kid2 && mk2 && khMaToId[mk2]) kid2 = khMaToId[mk2];
        if (!mk2 && !kid2) return;
        var maNv = String(pick_(pc, ["ma_nv", "manv"]) || "");
        var pcItem = { ma_nv: maNv, ten_nv: nvMap[maNv] || maNv };
        [kid2, mk2].filter(Boolean).forEach(function (kKey) {
          if (!staffMap[kKey]) staffMap[kKey] = [];
          staffMap[kKey].push(pcItem);
        });
      });
    } catch (eS) {}

    var feeMap = {};
    try {
      (getSheetObjects_("DB_PHI_DV") || []).forEach(function (pf) {
        var kid3 = String(pick_(pf, ["kh_id", "khid"]) || "").trim();
        var mk = String(pick_(pf, ["ma_kh", "makh"]) || "").trim();
        if (!mk && kid3 && khIdToMa[kid3]) mk = khIdToMa[kid3];
        if (!kid3 && mk && khMaToId[mk]) kid3 = khMaToId[mk];
        if (!mk && !kid3) return;
        var apd = parseDmy_(pick_(pf, ["ngay_ap_dung", "ngayapdung"]));
        if (!apd || apd.getTime() > todayMs) return;
        var den = parseDmy_(pick_(pf, ["den_ngay", "denngay"]));
        if (den && den.getTime() < todayMs) return;
        var rawSt = pf.so_tien !== undefined ? pf.so_tien : pf.sotien;
        var stien = parseNullableMoney_(rawSt);
        var lp = String(pick_(pf, ["loai_phi", "loaiphi"]) || "");
        var tdv = String(pick_(pf, ["ten_dich_vu"]) || "");
        var kp = normKieuPhi_(pick_(pf, ["kieu_phi", "kieuphi"]));
        var xhdPhi = (pf.xuat_hoa_don === true || pf.xuat_hoa_don === "TRUE" || pf.xuat_hoa_don === 1 ||
          String(pf.xuat_hoa_don || "").toUpperCase() === "TRUE");
        var feeObj = {
          so_tien: stien,
          kieu_phi: kp,
          loai_phi: lp,
          loai_phi_ten: lookupTen_(mapLoaiPhi, lp) || lp,
          ten_dich_vu: tdv,
          ten_dich_vu_ten: lookupTen_(mapDv, tdv) || tdv,
          xuat_hoa_don: xhdPhi,
          den_ngay: String(pick_(pf, ["den_ngay", "denngay"]) || ""),
          _apd: apd.getTime()
        };
        [kid3, mk].filter(Boolean).forEach(function (kKey) {
          var cur = feeMap[kKey];
          if (isBetterActivePhi_(feeObj, cur)) {
            feeMap[kKey] = feeObj;
          }
        });
      });
    } catch (eF) {}

    var groupMap = {};
    try {
      var groupsRaw = getSheetObjects_("DB_NHOM_KH") || [];
      groupsRaw.forEach(function (g) {
        var gid = String(g.id || "").trim();
        if (gid) groupMap[gid] = g;
      });
    } catch (eG) {}

    var debtMap = {};
    try {
      (getSheetObjects_("DB_GIAO_DICH") || []).forEach(function (gd) {
        if (isRowDeleted_(gd)) return;
        var amt = Number(gd.so_tien) || 0;
        var isNo = String(gd.loai_gd) === "PHAT_SINH";
        var delta = isNo ? amt : -amt;
        var kid4 = String(pick_(gd, ["kh_id", "khid"]) || "").trim();
        var mk4 = String(pick_(gd, ["ma_kh", "makh"]) || "").trim();
        if (!mk4 && kid4 && khIdToMa[kid4]) mk4 = khIdToMa[kid4];
        if (!kid4 && mk4 && khMaToId[mk4]) kid4 = khMaToId[mk4];
        var dKey = kid4 || mk4;
        if (dKey) debtMap[dKey] = (debtMap[dKey] || 0) + delta;
      });
    } catch (eDebt) {}

    var out = [];
    for (var j = 0; j < items.length; j++) {
      var it = items[j];
      var ma = String(pick_(it, ["ma_kh", "makh", "ma"]) || "").trim();
      var idVal = String(pick_(it, ["id"]) || "").trim();
      if (!ma) continue;
      var st = (idVal && statusMap[idVal]) || statusMap[ma] || { trang_thai: "", trang_thai_ten: "" };
      var staffs = (idVal && staffMap[idVal]) || staffMap[ma] || [];
      var fee = (idVal && feeMap[idVal]) || feeMap[ma] || null;
      var loaiHinh = String(pick_(it, ["loai_hinh", "loaihinh"]) || "");
      var rawLoaiDv = String(pick_(it, ["loai_dv", "loaidv"]) || "");
      var loaiDv = (fee && fee.ten_dich_vu) ? String(fee.ten_dich_vu) : rawLoaiDv;
      var loaiDvTen = (fee && (fee.ten_dich_vu_ten || fee.ten_dich_vu))
        ? String(fee.ten_dich_vu_ten || fee.ten_dich_vu)
        : lookupTen_(mapDv, loaiDv);
      var xuatHdRaw = (it.xuat_hoa_don === true || it.xuat_hoa_don === "TRUE" || it.xuat_hoa_don === 1 ||
        String(it.xuat_hoa_don || "").toUpperCase() === "TRUE");
      var xuatHdEff = fee ? !!fee.xuat_hoa_don : xuatHdRaw;
      var nhomId = String(pick_(it, ["nhom_id", "nhomid"]) || "").trim();
      var grObj = groupMap[nhomId] || null;
      var congNo = (idVal && debtMap[idVal] != null) ? debtMap[idVal] : (debtMap[ma] || 0);
      out.push({
        id: idVal,
        ma_kh: ma,
        ten_kh: String(pick_(it, ["ten_kh", "tenkh", "ten"]) || ""),
        mst: String(pick_(it, ["mst", "ma_so_thue"]) || ""),
        dia_chi: String(pick_(it, ["dia_chi", "diachi", "dia_chi_cty", "address"]) || ""),
        ke_khai_gtgt: String(pick_(it, ["ke_khai_gtgt"]) || ""),
        ngay_thanh_lap: formatDmyStr_(pick_(it, ["ngay_thanh_lap"])),
        nguoi_lien_he: String(pick_(it, ["nguoi_lien_he"]) || ""),
        chuc_danh_nlh: String(pick_(it, ["chuc_danh_nlh"]) || ""),
        sdt_nlh: String(pick_(it, ["sdt_nlh"]) || "").replace(/^'/, ""),
        email_nlh: String(pick_(it, ["email_nlh"]) || ""),
        loai_hinh: loaiHinh,
        loai_hinh_ten: lookupTen_(mapHinh, loaiHinh),
        loai_dv: loaiDv,
        loai_dv_ten: loaiDvTen,
        ma_kh_cha: String(pick_(it, ["ma_kh_cha", "makhcha"]) || ""),
        nhom_id: nhomId,
        ma_nhom: grObj ? String(grObj.ma_nhom || "") : "",
        ten_nhom: grObj ? String(grObj.ten_nhom || "") : "",
        xuat_hoa_don: xuatHdEff,
        ghi_chu: String(pick_(it, ["ghi_chu", "ghichu"]) || ""),
        theo_doi: it.theo_doi,
        bo_theo_doi: isBoTheoDoi_(it.theo_doi),
        trang_thai: st.trang_thai,
        trang_thai_ten: st.trang_thai_ten,
        ma_nv_list: staffs.map(function (s) { return s.ma_nv; }),
        ten_nv: staffs.map(function (s) { return s.ten_nv; }).join(", "),
        phi_hien_hanh: fee ? {
          so_tien: fee.so_tien,
          loai_phi: fee.loai_phi,
          loai_phi_ten: fee.loai_phi_ten,
          ten_dich_vu: fee.ten_dich_vu,
          ten_dich_vu_ten: fee.ten_dich_vu_ten,
          xuat_hoa_don: fee.xuat_hoa_don
        } : null,
        cong_no: Number(congNo) || 0
      });
    }
    _MEMO_._khIndex = out;
    // Cache ngắn 90s theo version — batch putAll giảm số lần gọi CacheService
    try {
      var ckey = "khidx2|" + indexVer_();
      cachePutChunked_(ckey, JSON.stringify(out), 90, 30);
    } catch (eCache) {}
    return out;
  } catch (err) {
    console.error("getCustomerIndex_", err);
    return [];
  }
}

function lookupTen_(map, ma) {

  if (ma == null || ma === "") return "";
  var key = String(ma).trim();
  if (map[key]) return map[key];
  return key;
}

function getSheetVersSig_(sheetNames) {
  var missingKeys = [];
  var missingNames = [];
  for (var i = 0; i < sheetNames.length; i++) {
    var s = sheetNames[i];
    if (!_VER_MEMO_[s]) {
      missingNames.push(s);
      missingKeys.push("ver|" + s);
    }
  }
  if (missingKeys.length) {
    var cache = getScriptCache_();
    var got = cache.getAll(missingKeys);
    var toPut = {};
    var needPut = false;
    for (var j = 0; j < missingNames.length; j++) {
      var name = missingNames[j];
      var k = "ver|" + name;
      var v = got[k];
      if (!v) {
        v = newVer_();
        toPut[k] = v;
        needPut = true;
      }
      _VER_MEMO_[name] = v;
    }
    if (needPut) cache.putAll(toPut, 21600);
  }
  var parts = [];
  for (var m = 0; m < sheetNames.length; m++) {
    parts.push(_VER_MEMO_[sheetNames[m]]);
  }
  var raw = parts.join("|");
  var hash = 0;
  for (var c = 0; c < raw.length; c++) {
    hash = ((hash << 5) - hash + raw.charCodeAt(c)) | 0;
  }
  return String(hash >>> 0);
}
