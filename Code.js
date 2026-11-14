/*****************************************************
 * ACCOUNTING CENTER — Google Apps Script Web App
 *****************************************************/

var SPREADSHEET_ID = "1c1vsa12i7doVj6dpihAUITcDePYttDXhJrUkVJy19MY";
var TZ_ = "Asia/Ho_Chi_Minh";

function doGet(e) {
  try {
    ensureDatabaseSchema_();
  } catch (err) {
    console.error("doGet schema init err:", err);
  }
  var t = HtmlService.createTemplateFromFile("Index");
  return t.evaluate()
    .setTitle("ACCOUNTING CENTER")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSs_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss;
  } catch (err) {}
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * Đảm bảo bảng DB_TAI_KHOAN_KH và danh mục NHOM_TAI_KHOAN tồn tại trên Google Spreadsheet.
 */
function ensureDatabaseSchema_() {
  try {
    var ss = getSs_();
    var dirtyDm = false;

    // 1. Kiểm tra & tạo/cập nhật tab DB_TAI_KHOAN_KH nếu chưa có hoặc thiếu cột
    var shTk = ss.getSheetByName("DB_TAI_KHOAN_KH");
    var desiredHeaders = [
      "id", "ma_kh", "nhom_dv", "nha_cung_cap", "ten_tai_khoan", "tai_khoan", "mat_khau",
      "ma_pin", "link_dang_nhap", "co_quan_quan_ly", "email", "ma_don_vi_cu", "ma_don_vi_moi",
      "trang_thai", "ngay_het_han", "noi_luu_tru", "ghi_chu", "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"
    ];
    if (!shTk) {
      shTk = ss.insertSheet("DB_TAI_KHOAN_KH");
      shTk.getRange(1, 1, 1, desiredHeaders.length).setValues([desiredHeaders]);
      var headRange = shTk.getRange(1, 1, 1, desiredHeaders.length);
      headRange.setFontWeight("bold");
      headRange.setBackground("#f1f5f9");
      headRange.setFontColor("#0f172a");
      shTk.setFrozenRows(1);
      bumpVer_("DB_TAI_KHOAN_KH");
    } else {
      var lastCol = shTk.getLastColumn();
      if (lastCol >= 1) {
        var currentHead = shTk.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
        var missingCols = [];
        desiredHeaders.forEach(function (dh) {
          if (currentHead.indexOf(dh) === -1) missingCols.push(dh);
        });
        if (missingCols.length > 0) {
          var startCol = lastCol + 1;
          shTk.getRange(1, startCol, 1, missingCols.length).setValues([missingCols]);
          var newHeadRange = shTk.getRange(1, startCol, 1, missingCols.length);
          newHeadRange.setFontWeight("bold");
          newHeadRange.setBackground("#f1f5f9");
          newHeadRange.setFontColor("#0f172a");
          bumpVer_("DB_TAI_KHOAN_KH");
        }
      }
    }

    // 2. Kiểm tra & tạo tab DB_NHA_CUNG_CAP nếu chưa có
    var shNcc = ss.getSheetByName("DB_NHA_CUNG_CAP");
    var nccHeaders = [
      "id", "nhom_dv", "ten", "short_name", "logo_url", "link_url", "ghi_chu",
      "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"
    ];
    if (!shNcc) {
      shNcc = ss.insertSheet("DB_NHA_CUNG_CAP");
      shNcc.getRange(1, 1, 1, nccHeaders.length).setValues([nccHeaders]);
      var nccHead = shNcc.getRange(1, 1, 1, nccHeaders.length);
      nccHead.setFontWeight("bold");
      nccHead.setBackground("#f1f5f9");
      nccHead.setFontColor("#0f172a");
      shNcc.setFrozenRows(1);

      var seedsNcc = [
        ["NCC1", "THUE", "Tổng cục Thuế (eTax)", "eTax", "https://thuedientu.gdt.gov.vn/favicon.ico", "https://thuedientu.gdt.gov.vn", "Cổng thuế điện tử chính thức", new Date(), "", new Date(), "", false],
        ["NCC2", "THUE", "eTax Mobile", "eTax Mobile", "", "https://thuedientu.gdt.gov.vn", "Ứng dụng thuế trên di động", new Date(), "", new Date(), "", false],
        ["NCC3", "THUE", "iCaNhan (Thuế TNCN)", "iCaNhan", "", "https://canhan.gdt.gov.vn", "Cổng kê khai thuế cá nhân", new Date(), "", new Date(), "", false],
        ["NCC4", "HDDT", "MISA meInvoice", "MISA", "https://www.misa.vn/wp-content/themes/misa/assets/images/favicon.ico", "https://meinvoice.vn", "Hóa đơn điện tử MISA", new Date(), "", new Date(), "", false],
        ["NCC5", "HDDT", "VNPT Invoice", "VNPT", "https://vnpt.com.vn/favicon.ico", "https://vinvoice.vnpt.vn", "Hóa đơn điện tử VNPT", new Date(), "", new Date(), "", false],
        ["NCC6", "HDDT", "BKAV eHoadon", "BKAV", "https://www.bkav.com.vn/favicon.ico", "https://ehoadon.vn", "Hóa đơn điện tử BKAV", new Date(), "", new Date(), "", false],
        ["NCC7", "HDDT", "Viettel S-Invoice", "Viettel", "https://viettel.vn/favicon.ico", "https://sinvoice.viettel.vn", "Hóa đơn điện tử Viettel", new Date(), "", new Date(), "", false],
        ["NCC8", "HDDT", "Fast e-Invoice", "Fast", "https://fast.com.vn/favicon.ico", "https://invoice.fast.com.vn", "Hóa đơn điện tử Fast", new Date(), "", new Date(), "", false],
        ["NCC9", "HDDT", "EasyInvoice (Softdreams)", "EasyInvoice", "https://easyinvoice.vn/favicon.ico", "https://easyinvoice.vn", "Hóa đơn điện tử Softdreams", new Date(), "", new Date(), "", false],
        ["NCC10", "HDDT", "Thái Sơn E-Invoice", "Thái Sơn", "", "https://einvoice.vn", "Hóa đơn điện tử Thái Sơn", new Date(), "", new Date(), "", false],
        ["NCC11", "BHXH", "Cổng DVC BHXH Việt Nam", "BHXH VN", "https://baohiemxahoi.gov.vn/favicon.ico", "https://gddt.baohiemxahoi.gov.vn", "Cổng GDĐT BHXH quốc gia", new Date(), "", new Date(), "", false],
        ["NCC12", "BHXH", "VNPT 509 (VNPT BHXH)", "VNPT IVAN", "https://vnpt.com.vn/favicon.ico", "https://ivan.vnpt.vn", "IVAN VNPT", new Date(), "", new Date(), "", false],
        ["NCC13", "BHXH", "EFY-eBHXH", "EFY", "https://efy.com.vn/favicon.ico", "https://baohiemxahoi.efy.com.vn", "Phần mềm kê khai BHXH EFY", new Date(), "", new Date(), "", false],
        ["NCC14", "BHXH", "BKAV IVAN", "BKAV IVAN", "https://www.bkav.com.vn/favicon.ico", "https://van.bkav.com", "IVAN BKAV", new Date(), "", new Date(), "", false],
        ["NCC15", "BHXH", "Viettel vBHXH", "Viettel vBHXH", "https://viettel.vn/favicon.ico", "https://viettel.vn", "Phần mềm BHXH Viettel", new Date(), "", new Date(), "", false],
        ["NCC16", "CKS", "Viettel-CA", "Viettel-CA", "https://viettel.vn/favicon.ico", "https://viettel-ca.vn", "Chứng thư số Viettel", new Date(), "", new Date(), "", false],
        ["NCC17", "CKS", "VNPT-CA", "VNPT-CA", "https://vnpt.com.vn/favicon.ico", "https://vnpt-ca.vn", "Chứng thư số VNPT", new Date(), "", new Date(), "", false],
        ["NCC18", "CKS", "BKAV-CA", "BKAV-CA", "https://www.bkav.com.vn/favicon.ico", "https://bkavca.vn", "Chứng thư số BKAV", new Date(), "", new Date(), "", false],
        ["NCC19", "CKS", "FPT-CA", "FPT-CA", "https://fpt.vn/favicon.ico", "https://fpt-ca.com.vn", "Chứng thư số FPT", new Date(), "", new Date(), "", false],
        ["NCC20", "CKS", "Fast-CA", "Fast-CA", "https://fast.com.vn/favicon.ico", "https://fastca.vn", "Chứng thư số Fast/NewTel", new Date(), "", new Date(), "", false],
        ["NCC21", "CKS", "EasyCA", "EasyCA", "https://easyinvoice.vn/favicon.ico", "https://easyca.vn", "Chứng thư số Softdreams", new Date(), "", new Date(), "", false],
        ["NCC22", "CKS", "MISA eSign", "MISA eSign", "https://www.misa.vn/wp-content/themes/misa/assets/images/favicon.ico", "https://esign.misa.vn", "Chữ ký số MISA", new Date(), "", new Date(), "", false],
        ["NCC23", "CKS", "VNPT SmartCA", "SmartCA", "https://vnpt.com.vn/favicon.ico", "https://smartca.vnpt.vn", "Chữ ký số từ xa VNPT", new Date(), "", new Date(), "", false]
      ];
      shNcc.getRange(2, 1, seedsNcc.length, nccHeaders.length).setValues(seedsNcc);
      bumpVer_("DB_NHA_CUNG_CAP");
    }

    // 3. Gieo danh mục NHOM_TAI_KHOAN trong DB_DANH_MUC nếu chưa có
    var shDm = ss.getSheetByName("DB_DANH_MUC");
    if (shDm) {
      var lastR = shDm.getLastRow();
      var lastC = shDm.getLastColumn();
      if (lastR >= 1 && lastC >= 1) {
        var dmData = shDm.getRange(1, 1, lastR, lastC).getValues();
        var headDm = dmData[0] || [];
        var colNhom = -1, colMa = -1, colTen = -1;
        for (var c = 0; c < headDm.length; c++) {
          var h = String(headDm[c]).trim().toLowerCase();
          if (h === "nhom") colNhom = c;
          if (h === "ma") colMa = c;
          if (h === "ten") colTen = c;
        }
        if (colNhom >= 0 && colMa >= 0 && colTen >= 0) {
          var existingCodes = {};
          for (var r = 1; r < dmData.length; r++) {
            if (String(dmData[r][colNhom]).trim() === "NHOM_TAI_KHOAN") {
              existingCodes[String(dmData[r][colMa]).trim()] = true;
            }
          }
          var seeds = [
            { ma: "THUE", ten: "Thuế điện tử" },
            { ma: "HDDT", ten: "Hóa đơn điện tử" },
            { ma: "BHXH", ten: "Bảo hiểm xã hội" },
            { ma: "CKS", ten: "Chữ ký số (Token)" },
            { ma: "NGAN_HANG", ten: "Ngân hàng công ty" }
          ];
          var rowsToAdd = [];
          seeds.forEach(function (s) {
            if (!existingCodes[s.ma]) {
              var newRow = new Array(headDm.length).fill("");
              newRow[colNhom] = "NHOM_TAI_KHOAN";
              newRow[colMa] = s.ma;
              newRow[colTen] = s.ten;
              rowsToAdd.push(newRow);
            }
          });
          if (rowsToAdd.length > 0) {
            shDm.getRange(lastR + 1, 1, rowsToAdd.length, headDm.length).setValues(rowsToAdd);
            dirtyDm = true;
          }
        }
      }
    }
    if (dirtyDm) {
      bumpVer_("DB_DANH_MUC");
    }
    return { ok: true, createdSheet: !shTk };
  } catch (err) {
    console.error("ensureDatabaseSchema_ error:", err);
    return { error: String(err) };
  }
}

var _MEMO_ = {};

/** Đọc tab một lần cho mỗi lần gọi máy chủ; các hàm dùng chung không đọc lại Sheet. */
/** Số phiên bản duy nhất: mốc thời gian + ngẫu nhiên, tránh trùng khi ghi liên tiếp. */
function newVer_() {
  return String(new Date().getTime()) + "_" + Math.random().toString(36).slice(2);
}

/** Phiên bản theo từng tab. Ghi DB_PHI_DV hoặc DB_GIAO_DICH không làm mất cache DB_KHACH_HANG. */
function cacheVer_(name) {
  var cache = CacheService.getScriptCache();
  var key = "ver|" + String(name || "_");
  var v = cache.get(key);
  if (!v) { v = newVer_(); cache.put(key, v, 21600); }
  return v;
}

/** Tăng phiên bản theo bảng cụ thể. Nếu không truyền name thì tăng phiên bản chung. */
function bumpVer_(name) {
  var cache = CacheService.getScriptCache();
  if (name) {
    cache.put("ver|" + String(name), newVer_(), 21600);
  } else {
    cache.put("ver|_", newVer_(), 21600);
  }
}

/** Khóa index khách: chỉ đổi khi một trong các tab cấu thành đổi, không phải mọi tab. */
function indexVer_() {
  return [
    cacheVer_("DB_KHACH_HANG"),
    cacheVer_("DB_LICH_SU_HOAT_DONG"),
    cacheVer_("DB_PHAN_CONG"),
    cacheVer_("DB_PHI_DV"),
    cacheVer_("DB_NHAN_VIEN"),
    cacheVer_("DB_DANH_MUC")
  ].join(".");
}

/** Đệm một tab đã đọc (chia nhỏ vì giới hạn 100 KB mỗi khóa của CacheService). */
function cachedRaw_(name) {
  var cache = CacheService.getScriptCache();
  var key = "raw|" + name + "|" + cacheVer_(name);
  var n = parseInt(cache.get(key + "|n") || "0", 10);
  if (n > 0) {
    var parts = [];
    for (var i = 0; i < n; i++) {
      var p = cache.get(key + "|" + i);
      if (p == null) { parts = null; break; }
      parts.push(p);
    }
    if (parts) return JSON.parse(parts.join(""));
  }
  var rows = getSheetObjectsRaw_(name);
  var json = JSON.stringify(rows);
  var CH = 90000;
  var chunks = Math.max(1, Math.ceil(json.length / CH));
  if (chunks <= 40) {
    for (var k = 0; k < chunks; k++) cache.put(key + "|" + k, json.substr(k * CH, CH), 600);
    cache.put(key + "|n", String(chunks), 600);
  }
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
    var sh = getSs_().getSheetByName(name);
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
  return map;
}

function isBoTheoDoi_(v) {
  return v === false || String(v).toUpperCase() === "FALSE";
}

function pick_(obj, keys) {
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (obj[k] != null && String(obj[k]).trim() !== "") return obj[k];
  }
  return "";
}

function getCustomerIndex_() {
  try {
    if (!_MEMO_) _MEMO_ = {};
    if (_MEMO_._khIndex) return _MEMO_._khIndex;

    // Thử cache liên-request
    try {
      var cache0 = CacheService.getScriptCache();
      var ckey0 = "khidx2|" + indexVer_();
      var n0 = parseInt(cache0.get(ckey0 + "|n") || "0", 10);
      if (n0 > 0 && n0 <= 30) {
        var parts0 = [];
        var ok0 = true;
        for (var i0 = 0; i0 < n0; i0++) {
          var p0 = cache0.get(ckey0 + "|" + i0);
          if (p0 == null) { ok0 = false; break; }
          parts0.push(p0);
        }
        if (ok0) {
          var cached = JSON.parse(parts0.join(""));
          if (cached && cached.length >= 0) {
            _MEMO_._khIndex = cached;
            return cached;
          }
        }
      }
    } catch (eC0) {}

    var mapHinh = getDanhMucMap_("LOAI_HINH") || {};
    var mapDv = getDanhMucMap_("LOAI_DV") || {};
    var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH") || {};
    var mapLoaiPhi = getDanhMucMap_("LOAI_PHI") || {};

    var today = new Date();
    today.setHours(0, 0, 0, 0);
    var todayMs = today.getTime();

    var bestActive = {}, bestAny = {};
    try {
      var lichRows = getSheetObjects_("DB_LICH_SU_HOAT_DONG") || [];
      for (var i = 0; i < lichRows.length; i++) {
        var L = lichRows[i];
        var loai = String(pick_(L, ["loai", "loai_lich"]) || "").trim().toUpperCase();
        if (loai && loai !== "TRANG_THAI") continue;
        var ttCode = String(pick_(L, ["trang_thai", "trangthai"]) || "").trim();
        if (!ttCode) continue;
        var mk = String(pick_(L, ["ma_kh", "makh", "ma"]) || "").trim();
        var tu = parseDmy_(pick_(L, ["tu_ngay", "tungay", "tu"]));
        if (!mk || !tu) continue;
        var tuMs = tu.getTime();
        if (tuMs > todayMs) continue;
        var den = parseDmy_(pick_(L, ["den_ngay", "denngay", "den"]));
        var payload = {
          tu: tuMs,
          trang_thai: ttCode,
          trang_thai_ten: lookupTen_(mapTrangThai, ttCode) || ttCode
        };
        if (!bestAny[mk] || tuMs > bestAny[mk].tu) bestAny[mk] = payload;
        if (!den || den.getTime() >= todayMs) {
          if (!bestActive[mk] || tuMs > bestActive[mk].tu) bestActive[mk] = payload;
        }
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
        var mk2 = String(pick_(pc, ["ma_kh", "makh"]) || "");
        if (!mk2) return;
        if (!staffMap[mk2]) staffMap[mk2] = [];
        var maNv = String(pick_(pc, ["ma_nv", "manv"]) || "");
        staffMap[mk2].push({ ma_nv: maNv, ten_nv: nvMap[maNv] || maNv });
      });
    } catch (eS) {}

    var feeMap = {};
    try {
      (getSheetObjects_("DB_PHI_DV") || []).forEach(function (pf) {
        var mk = String(pick_(pf, ["ma_kh", "makh"]) || "");
        if (!mk) return;
        var apd = parseDmy_(pick_(pf, ["ngay_ap_dung", "ngayapdung"]));
        if (!apd || apd.getTime() > todayMs) return;
        var cur = feeMap[mk];
        if (!cur || apd.getTime() > cur._apd) {
          var stien = pf.so_tien != null ? pf.so_tien : pf.sotien;
          if (typeof stien !== "number") stien = Number(String(stien || "").replace(/[^\d.-]/g, "")) || 0;
          var lp = String(pick_(pf, ["loai_phi", "loaiphi"]) || "");
          feeMap[mk] = {
            so_tien: stien,
            loai_phi: lp,
            loai_phi_ten: lookupTen_(mapLoaiPhi, lp) || lp,
            _apd: apd.getTime()
          };
        }
      });
    } catch (eF) {}

    var items = getSheetObjects_("DB_KHACH_HANG", true) || [];
    var out = [];
    for (var j = 0; j < items.length; j++) {
      var it = items[j];
      var ma = String(pick_(it, ["ma_kh", "makh", "ma"]) || "").trim();
      if (!ma) continue;
      var st = statusMap[ma] || { trang_thai: "", trang_thai_ten: "" };
      var staffs = staffMap[ma] || [];
      var fee = feeMap[ma] || null;
      var loaiHinh = String(pick_(it, ["loai_hinh", "loaihinh"]) || "");
      var loaiDv = String(pick_(it, ["loai_dv", "loaidv"]) || "");
      out.push({
        ma_kh: ma,
        ten_kh: String(pick_(it, ["ten_kh", "tenkh", "ten"]) || ""),
        mst: String(pick_(it, ["mst", "ma_so_thue"]) || ""),
        loai_hinh: loaiHinh,
        loai_hinh_ten: lookupTen_(mapHinh, loaiHinh),
        loai_dv: loaiDv,
        loai_dv_ten: lookupTen_(mapDv, loaiDv),
        ma_kh_cha: String(pick_(it, ["ma_kh_cha", "makhcha"]) || ""),
        xuat_hoa_don: (it.xuat_hoa_don === true || it.xuat_hoa_don === "TRUE" || it.xuat_hoa_don === 1 ||
          String(it.xuat_hoa_don || "").toUpperCase() === "TRUE"),
        ghi_chu: String(pick_(it, ["ghi_chu", "ghichu"]) || ""),
        theo_doi: it.theo_doi,
        bo_theo_doi: isBoTheoDoi_(it.theo_doi),
        trang_thai: st.trang_thai,
        trang_thai_ten: st.trang_thai_ten,
        ma_nv_list: staffs.map(function (s) { return s.ma_nv; }),
        ten_nv: staffs.map(function (s) { return s.ten_nv; }).join(", "),
        phi_hien_hanh: fee ? { so_tien: fee.so_tien, loai_phi: fee.loai_phi, loai_phi_ten: fee.loai_phi_ten } : null
      });
    }
    _MEMO_._khIndex = out;
    // Cache ngắn 90s theo version — giảm đọc 5 sheet mỗi request
    try {
      var cache = CacheService.getScriptCache();
      var ckey = "khidx2|" + indexVer_();
      var json = JSON.stringify(out);
      var CH = 90000;
      var chunks = Math.ceil(json.length / CH) || 1;
      if (chunks <= 30) {
        for (var ck = 0; ck < chunks; ck++) {
          cache.put(ckey + "|" + ck, json.substr(ck * CH, CH), 90);
        }
        cache.put(ckey + "|n", String(chunks), 90);
      }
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

/* ===== API ===== */

function apiPing() {
  try { ensureDatabaseSchema_(); } catch (e) {}
  return { ok: true, mode: "live" };
}

function apiInitDatabaseSchema() {
  return ensureDatabaseSchema_();
}

function apiGetDashboard() {
  var gd = getSheetObjects_("DB_GIAO_DICH");
  var cp = getSheetObjects_("DB_CHI_PHI");
  var now = new Date();
  var yr = now.getFullYear();
  var mo = now.getMonth();
  var monthly = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
  var psThang = 0, thuThang = 0, curYtd = 0, prevYtd = 0, billed = 0, paid = 0;
  var debtByKh = {};
  var recentRows = [];
  var khName = {};
  getSheetObjects_("DB_KHACH_HANG").forEach(function (k) { khName[String(k.ma_kh)] = k.ten_kh; });

  gd.forEach(function (r) {
    var d = parseDmy_(r.ngay);
    var amt = Number(r.so_tien) || 0;
    var isNo = String(r.loai_gd) === "PHAT_SINH";
    if (!d) return;
    var ma = String(r.ma_kh || "");
    if (isNo) {
      billed += amt;
      debtByKh[ma] = (debtByKh[ma] || 0) + amt;
      recentRows.push({ d: d, r: r });
      if (d.getFullYear() === yr) monthly[d.getMonth()] += amt;
      if (d.getFullYear() === yr && d.getMonth() === mo) psThang += amt;
      if (d.getFullYear() === yr && d.getMonth() <= mo) curYtd += amt;
      if (d.getFullYear() === yr - 1 && d.getMonth() <= mo) prevYtd += amt;
    } else {
      paid += amt;
      debtByKh[ma] = (debtByKh[ma] || 0) - amt;
      if (d.getFullYear() === yr && d.getMonth() === mo) thuThang += amt;
    }
  });

  var receivables = 0, unpaid = 0;
  Object.keys(debtByKh).forEach(function (k) {
    if (debtByKh[k] > 0) { receivables += debtByKh[k]; unpaid++; }
  });

  var kyHienTai = yr + "-" + ("0" + (mo + 1)).slice(-2);
  var expense = 0;
  cp.forEach(function (r) {
    if (String(r.ky) === kyHienTai) {
      expense += (Number(r.chi_luong) || 0) + (Number(r.chi_bhxh) || 0) + (Number(r.chi_thue) || 0);
    }
  });

  var yoy = prevYtd > 0 ? Math.round((curYtd - prevYtd) / prevYtd * 1000) / 10 : 0;

  recentRows.sort(function (a, b) { return b.d - a.d; });
  var recent = recentRows.slice(0, 5).map(function (x) {
    return {
      date: fmt_(x.d),
      so: String(x.r.so_hd || ""),
      ten: khName[String(x.r.ma_kh)] || String(x.r.noi_dung || x.r.ma_kh || ""),
      amount: Number(x.r.so_tien) || 0
    };
  });

  return {
    revenue: psThang,
    expense: expense,
    profit: psThang - expense,
    receivables: receivables,
    revenueYoY: yoy,
    unpaidCount: unpaid,
    monthly: monthly,
    recent: recent
  };
}

function apiGetCustomers(params) {
  params = params || {};
  var t0 = Date.now();
  try {
    // Chỉ xóa memo request — cache version vẫn dùng được nếu chưa bumpVer_
    _MEMO_ = {};

    var ss = getSs_();
    var sh = ss.getSheetByName("DB_KHACH_HANG");
    if (!sh) {
      return {
        error: "Không tìm thấy sheet DB_KHACH_HANG trong file: " + ss.getName(),
        items: [], total: 0, page: 1, totalPages: 1,
        stats: { total: 0, theo_doi: 0, no_xau: 0, thue_khoa: 0 },
        filters: { loai_hinh: [], trang_thai: [], nhan_vien: [] },
        _ms: Date.now() - t0
      };
    }

    var items = getCustomerIndex_() || [];

    if (!items.length) {
      var raw = getSheetObjects_("DB_KHACH_HANG", true) || [];
      var sampleKeys = raw.length ? Object.keys(raw[0]).filter(function (k) { return k !== "_hidden"; }) : [];
      return {
        error: "Đọc được sheet nhưng 0 khách. Headers: " + sampleKeys.join(", ") +
          " | rawRows=" + raw.length + " | lastRow=" + sh.getLastRow(),
        items: [], total: 0, page: 1, totalPages: 1,
        stats: { total: 0, theo_doi: 0, no_xau: 0, thue_khoa: 0 },
        filters: { loai_hinh: [], trang_thai: [], nhan_vien: [] },
        debug: { headers: sampleKeys, rawRows: raw.length },
        _ms: Date.now() - t0
      };
    }

    var stats = { total: items.length, theo_doi: 0, dang_hoat_dong: 0, no_xau: 0, thue_khoa: 0 };
    for (var s = 0; s < items.length; s++) {
      if (!items[s].bo_theo_doi) stats.theo_doi++;
      var tt = String(items[s].trang_thai || "");
      if (tt === "DANG_HOAT_DONG") stats.dang_hoat_dong++;
      else if (tt === "NO_XAU") stats.no_xau++;
      else if (tt === "THUE_KHOA") stats.thue_khoa++;
    }

    var pool = params.include_unfollowed
      ? items
      : items.filter(function (x) { return !x.bo_theo_doi; });

    var fLoaiHinh = String(params.loai_hinh || "").trim();
    var fTrangThai = String(params.trang_thai || "").trim();
    var fMaNv = String(params.ma_nv || "").trim();
    var filtered = pool;
    if (fLoaiHinh || fTrangThai || fMaNv) {
      filtered = pool.filter(function (it) {
        if (fLoaiHinh && String(it.loai_hinh) !== fLoaiHinh) return false;
        if (fTrangThai) {
          if (fTrangThai === "__NONE__") {
            if (it.trang_thai) return false;
          } else if (String(it.trang_thai) !== fTrangThai) return false;
        }
        if (fMaNv) {
          var list = it.ma_nv_list || [];
          if (list.indexOf(fMaNv) === -1) return false;
        }
        return true;
      });
    }

    params.searchFields = [
      "ma_kh", "ten_kh", "mst", "loai_hinh", "loai_hinh_ten",
      "loai_dv", "loai_dv_ten", "ghi_chu", "trang_thai", "trang_thai_ten", "ten_nv"
    ];
    var page = paginate_(filtered, params);
    page.stats = stats;

    // Filters chỉ khi client yêu cầu (lần đầu)
    if (params.with_filters !== false) {
      var mapHinh = getDanhMucMap_("LOAI_HINH") || {};
      var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH") || {};
      page.filters = {
        loai_hinh: Object.keys(mapHinh).map(function (k) { return { ma: k, ten: mapHinh[k] }; }),
        trang_thai: Object.keys(mapTrangThai).map(function (k) { return { ma: k, ten: mapTrangThai[k] }; }),
        nhan_vien: (getSheetObjects_("DB_NHAN_VIEN") || [])
          .filter(function (n) {
            var st = String(n.trang_thai || "").toUpperCase();
            return !st || st === "DANG_LAM";
          })
          .map(function (n) {
            return { ma: String(n.ma_nv || ""), ten: String(n.ho_ten || n.ma_nv || "") };
          })
      };
    } else {
      page.filters = null;
    }
    page._ms = Date.now() - t0;
    return page;
  } catch (err) {
    return {
      error: "apiGetCustomers: " + (err && err.message ? err.message : String(err)),
      items: [], total: 0, page: 1, totalPages: 1,
      stats: { total: 0, theo_doi: 0, no_xau: 0, thue_khoa: 0 },
      filters: { loai_hinh: [], trang_thai: [], nhan_vien: [] },
      _ms: Date.now() - t0
    };
  }
}

function apiGetFilterOptions() {
  var mapHinh = getDanhMucMap_("LOAI_HINH");
  var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH");
  var mapDv = getDanhMucMap_("LOAI_DV");
  return {
    loai_hinh: Object.keys(mapHinh).map(function (k) { return { ma: k, ten: mapHinh[k] }; }),
    trang_thai: Object.keys(mapTrangThai).map(function (k) { return { ma: k, ten: mapTrangThai[k] }; }),
    loai_dv: Object.keys(mapDv).map(function (k) { return { ma: k, ten: mapDv[k] }; }),
    nhan_vien: getSheetObjects_("DB_NHAN_VIEN")
      .filter(function (n) { return String(n.trang_thai) === "DANG_LAM" || !n.trang_thai; })
      .map(function (n) { return { ma: String(n.ma_nv), ten: String(n.ho_ten || n.ma_nv) }; })
  };
}

function apiGetStaff(params) {
  params = params || {};
  var items = getSheetObjects_("DB_NHAN_VIEN");
  params.searchFields = ["ma_nv", "ho_ten", "email", "sdt", "chuc_danh", "trang_thai"];
  return paginate_(items, params);
}

function apiGetInvoices(params) {
  params = params || {};
  var mapKh = {};
  getSheetObjects_("DB_KHACH_HANG").forEach(function (k) { mapKh[String(k.ma_kh)] = k; });
  var mapHangMuc = getDanhMucMap_("HANG_MUC");
  var items = getSheetObjects_("DB_GIAO_DICH").filter(function (r) {
    return String(r.loai_gd) === "PHAT_SINH";
  }).map(function (r) {
    var kh = mapKh[String(r.ma_kh)] || {};
    return {
      id: String(r.id || ""),
      ngay: String(r.ngay || ""),
      loai_gd: String(r.loai_gd || ""),
      so: String(r.so_hd || ""),
      ky_hieu: String(r.ky_hieu || ""),
      ma_kh: String(r.ma_kh || ""),
      ten_kh: String(kh.ten_kh || ""),
      mst: String(kh.mst || ""),
      noi_dung: String(r.noi_dung || ""),
      hang_muc: String(r.hang_muc || ""),
      hang_muc_ten: lookupTen_(mapHangMuc, r.hang_muc),
      tong: Number(r.so_tien) || 0
    };
  });
  items = items.reverse();
  params.searchFields = ["ngay", "so", "ky_hieu", "ma_kh", "ten_kh", "mst", "noi_dung", "hang_muc_ten"];
  return paginate_(items, params);
}

function apiGetPhanCong(params) {
  params = params || {};
  var items = getSheetObjects_("DB_PHAN_CONG");
  var mapKh = {};
  var mapNv = {};
  getSheetObjects_("DB_KHACH_HANG").forEach(function (k) { mapKh[String(k.ma_kh)] = k.ten_kh; });
  getSheetObjects_("DB_NHAN_VIEN").forEach(function (n) { mapNv[String(n.ma_nv)] = n.ho_ten; });
  for (var i = 0; i < items.length; i++) {
    items[i].ten_kh = mapKh[String(items[i].ma_kh)] || "";
    items[i].ten_nv = mapNv[String(items[i].ma_nv)] || "";
  }
  params.searchFields = ["id", "ma_kh", "ten_kh", "ma_nv", "ten_nv", "vai_tro"];
  return paginate_(items, params);
}

function apiGetTaiKhoan(params) {
  params = params || {};
  var items = getSheetObjects_("DB_TAI_KHOAN");
  var mapNh = getDanhMucMap_("NGAN_HANG");
  var mapThuoc = getDanhMucMap_("THUOC");
  for (var i = 0; i < items.length; i++) {
    items[i].ngan_hang_ten = lookupTen_(mapNh, items[i].ngan_hang);
    items[i].thuoc_ten = lookupTen_(mapThuoc, items[i].thuoc);
  }
  params.searchFields = ["ma_tk", "chu_tk", "so_tk", "ngan_hang", "ngan_hang_ten", "thuoc", "thuoc_ten"];
  return paginate_(items, params);
}

function apiGetDebt(params) {
  params = params || {};
  var maKH = String(params.ma_kh || "").trim();
  var kh = getSheetObjects_("DB_KHACH_HANG").filter(function (k) {
    return String(k.ma_kh) === maKH;
  })[0];
  var gd = getSheetObjects_("DB_GIAO_DICH").filter(function (r) {
    return String(r.ma_kh) === maKH;
  });
  gd.sort(function (a, b) { return (parseDmy_(a.ngay) || 0) - (parseDmy_(b.ngay) || 0); });
  var run = 0, no = 0, co = 0;
  var rows = gd.map(function (r) {
    var amt = Number(r.so_tien) || 0;
    var isNo = String(r.loai_gd) === "PHAT_SINH";
    if (isNo) { no += amt; run += amt; } else { co += amt; run -= amt; }
    return {
      ngay: String(r.ngay || ""),
      chung_tu: String(r.ky_hieu || "") + String(r.so_hd || ""),
      dien_giai: String(r.noi_dung || ""),
      no: isNo ? amt : null,
      co: isNo ? null : amt,
      so_du: run
    };
  });
  return {
    ma_kh: maKH,
    ten_kh: kh ? String(kh.ten_kh || "") : "",
    dau_ky: 0,
    phat_sinh_no: no,
    phat_sinh_co: co,
    cuoi_ky: run,
    rows: rows
  };
}

function apiSaveInvoice(p) {
  p = p || {};
  var maKH = String(p.maKH || "").trim();
  var soHD = String(p.soHD || "").trim();
  var kyHieu = String(p.kyHieu || "").trim();
  var tien = Number(p.tongTien) || 0;
  if (!maKH) return { error: "Chưa chọn khách hàng" };
  if (!soHD) return { error: "Chưa nhập số hóa đơn" };
  if (tien <= 0) return { error: "Số tiền phải lớn hơn 0" };
  var ngay = p.ngay ? new Date(p.ngay + "T00:00:00") : new Date();
  if (isNaN(ngay)) return { error: "Ngày không hợp lệ" };

  var khach = getSheetObjects_("DB_KHACH_HANG").filter(function (k) {
    return String(k.ma_kh) === maKH;
  })[0];
  if (!khach) return { error: "Mã khách hàng không tồn tại: " + maKH };

  var sh = getSs_().getSheetByName("DB_GIAO_DICH");
  if (!sh) return { error: "Thiếu tab DB_GIAO_DICH" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var trung = getSheetObjects_("DB_GIAO_DICH").some(function (r) {
      return String(r.loai_gd) === "PHAT_SINH" && String(r.so_hd) === soHD && String(r.ky_hieu) === kyHieu;
    });
    if (trung) return { error: "Số hóa đơn " + kyHieu + soHD + " đã tồn tại" };

    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var id = "GD-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    // Đúng thứ tự cột DB_GIAO_DICH: id, ngay, loai_gd, ma_kh, ky_hieu, so_hd, noi_dung, so_tien,
    // hang_muc, ma_tk_nhan, link_unc, nguoi_dam_nhan, ty_le_hh, ghi_chu, nguoi_nhap, ngay_nhap,
    // tao_luc, tao_boi, sua_luc, sua_boi, da_xoa
    sh.appendRow([
      id, ngay, "PHAT_SINH", maKH, kyHieu, soHD,
      "Biểu phí số " + kyHieu + soHD, tien,
      "KE_TOAN", "", "", "", "", "",
      email, now,
      now, email, now, email, false
    ]);
    bumpVer_("DB_GIAO_DICH"); // chỉ làm mới cache DB_GIAO_DICH sau khi ghi, không làm mất cache DB_KHACH_HANG
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: "Đã ghi biểu phí " + kyHieu + soHD + " vào DB_GIAO_DICH" };
}

function apiGetCustomerDetail(params) {
  params = params || {};
  var maKH = String(params.ma_kh || "").trim();
  if (!maKH) return { error: "Thiếu ma_kh" };

  var customers = getSheetObjects_("DB_KHACH_HANG", true);
  var kh = null;
  for (var i = 0; i < customers.length; i++) {
    if (String(customers[i].ma_kh) === maKH) { kh = customers[i]; break; }
  }
  if (!kh) return { error: "Không tìm thấy khách hàng " + maKH };

  var mapHinh = getDanhMucMap_("LOAI_HINH");
  var mapDv = getDanhMucMap_("LOAI_DV");
  var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH");
  var mapLoaiLich = getDanhMucMap_("LOAI_LICH");
  var mapLoaiPhi = getDanhMucMap_("LOAI_PHI");
  var mapVaiTro = getDanhMucMap_("VAI_TRO");
  var mapHangMuc = getDanhMucMap_("HANG_MUC");
  var mapLoaiGd = getDanhMucMap_("LOAI_GD");

  kh.bo_theo_doi = isBoTheoDoi_(kh.theo_doi);
  kh.loai_hinh_ten = lookupTen_(mapHinh, kh.loai_hinh);
  kh.loai_dv_ten = lookupTen_(mapDv, kh.loai_dv);
  kh.xuat_hoa_don = (kh.xuat_hoa_don === true || kh.xuat_hoa_don === "TRUE" || kh.xuat_hoa_don === 1);

  // Parent company
  var tenCha = "";
  if (kh.ma_kh_cha) {
    for (var j = 0; j < customers.length; j++) {
      if (String(customers[j].ma_kh) === String(kh.ma_kh_cha)) {
        tenCha = customers[j].ten_kh || "";
        break;
      }
    }
  }
  kh.ten_kh_cha = tenCha;

  // Branches (children)
  var chiNhanh = [];
  for (var k = 0; k < customers.length; k++) {
    if (String(customers[k].ma_kh_cha) === maKH) {
      chiNhanh.push({
        ma_kh: customers[k].ma_kh,
        ten_kh: customers[k].ten_kh,
        mst: customers[k].mst || ""
      });
    }
  }

  // Lịch hoạt động
  var lich = getSheetObjects_("DB_LICH_SU_HOAT_DONG").filter(function (r) {
    return String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      loai: String(r.loai || ""),
      loai_ten: lookupTen_(mapLoaiLich, r.loai) || String(r.loai || ""),
      trang_thai: String(r.trang_thai || ""),
      trang_thai_ten: lookupTen_(mapTrangThai, r.trang_thai) || String(r.trang_thai || ""),
      tu_ngay: String(r.tu_ngay || ""),
      den_ngay: String(r.den_ngay || ""),
      ghi_chu: String(r.ghi_chu || "")
    };
  });
  lich.sort(function (a, b) { return (parseDmy_(b.tu_ngay) || 0) - (parseDmy_(a.tu_ngay) || 0); });

  var today3 = new Date();
  today3.setHours(0, 0, 0, 0);
  var trangThaiHienTai = "", trangThaiHienTaiTen = "";
  var bestAct = null, bestAny2 = null;
  lich.forEach(function (x) {
    var loai = String(x.loai || "").toUpperCase();
    if (loai && loai !== "TRANG_THAI") return;
    if (!x.trang_thai) return;
    var tu = parseDmy_(x.tu_ngay);
    if (!tu || tu > today3) return;
    var denX = parseDmy_(x.den_ngay);
    var pack = { tu: tu, code: x.trang_thai, ten: x.trang_thai_ten || x.trang_thai };
    if (!bestAny2 || tu > bestAny2.tu) bestAny2 = pack;
    if (!denX || denX >= today3) {
      if (!bestAct || tu > bestAct.tu) bestAct = pack;
    }
  });
  var chosen = bestAct || bestAny2;
  if (chosen) {
    trangThaiHienTai = chosen.code;
    trangThaiHienTaiTen = chosen.ten;
  }
  kh.trang_thai = trangThaiHienTai;
  kh.trang_thai_ten = trangThaiHienTaiTen;

  // Phí DV
  function parseMoney_(v) {
    if (typeof v === "number") return v;
    var s = String(v || "").replace(/[^\d.-]/g, "");
    return Number(s) || 0;
  }
  var phi = getSheetObjects_("DB_PHI_DV").filter(function (r) {
    return String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      ngay_chot: String(r.ngay_chot || ""),
      ngay_ap_dung: String(r.ngay_ap_dung || ""),
      loai_phi: String(r.loai_phi || ""),
      loai_phi_ten: lookupTen_(mapLoaiPhi, r.loai_phi) || String(r.loai_phi || ""),
      so_tien: parseMoney_(r.so_tien),
      ghi_chu: String(r.ghi_chu || "")
    };
  });
  phi.sort(function (a, b) { return (parseDmy_(b.ngay_ap_dung) || 0) - (parseDmy_(a.ngay_ap_dung) || 0); });
  var today4 = new Date();
  today4.setHours(0, 0, 0, 0);
  var phiHienHanh = null;
  for (var pf = 0; pf < phi.length; pf++) {
    var apd = parseDmy_(phi[pf].ngay_ap_dung);
    if (apd && apd <= today4) { phiHienHanh = phi[pf]; break; }
  }

  // Phân công
  var mapNv = {};
  getSheetObjects_("DB_NHAN_VIEN").forEach(function (n) {
    mapNv[String(n.ma_nv)] = n.ho_ten;
  });
  var phanCong = getSheetObjects_("DB_PHAN_CONG").filter(function (r) {
    return String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      ma_nv: String(r.ma_nv || ""),
      ten_nv: mapNv[String(r.ma_nv)] || "",
      vai_tro: String(r.vai_tro || ""),
      vai_tro_ten: lookupTen_(mapVaiTro, r.vai_tro) || String(r.vai_tro || ""),
      tu_ngay: String(r.tu_ngay || ""),
      den_ngay: String(r.den_ngay || "")
    };
  });

  // Tài khoản & Dịch vụ số của khách
  var mapNhomTk = getDanhMucMap_("NHOM_TAI_KHOAN");
  var taiKhoan = (getSheetObjects_("DB_TAI_KHOAN_KH") || []).filter(function (r) {
    return String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      ma_kh: String(r.ma_kh || ""),
      nhom_dv: String(r.nhom_dv || ""),
      nhom_dv_ten: lookupTen_(mapNhomTk, r.nhom_dv) || String(r.nhom_dv || ""),
      nha_cung_cap: String(r.nha_cung_cap || ""),
      ten_tai_khoan: String(r.ten_tai_khoan || ""),
      tai_khoan: String(r.tai_khoan || "").replace(/^'/, ""),
      mat_khau: String(r.mat_khau || ""),
      ma_pin: String(r.ma_pin || ""),
      link_dang_nhap: String(r.link_dang_nhap || ""),
      co_quan_quan_ly: String(r.co_quan_quan_ly || ""),
      email: String(r.email || ""),
      ma_don_vi_cu: String(r.ma_don_vi_cu || ""),
      ma_don_vi_moi: String(r.ma_don_vi_moi || ""),
      trang_thai: String(r.trang_thai || "DANG_DUNG"),
      ngay_het_han: String(r.ngay_het_han || ""),
      noi_luu_tru: String(r.noi_luu_tru || ""),
      ghi_chu: String(r.ghi_chu || "")
    };
  });

  var giaoDich = []; // tải riêng qua apiGetCustomerTransactions

  return {
    khach: kh,
    chi_nhanh: chiNhanh,
    lich: lich,
    phi: phi,
    phi_hien_hanh: phiHienHanh,
    phan_cong: phanCong,
    tai_khoan: taiKhoan,
    giao_dich: giaoDich
  };
}

/** Danh sách tài khoản số của một khách, tải riêng khi cần. */
function apiGetCustomerAccounts(params) {
  params = params || {};
  var maKH = String(params.ma_kh || "").trim();
  var mapNhomTk = getDanhMucMap_("NHOM_TAI_KHOAN");
  var rows = (getSheetObjects_("DB_TAI_KHOAN_KH") || []).filter(function (r) {
    return String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      ma_kh: String(r.ma_kh || ""),
      nhom_dv: String(r.nhom_dv || ""),
      nhom_dv_ten: lookupTen_(mapNhomTk, r.nhom_dv) || String(r.nhom_dv || ""),
      nha_cung_cap: String(r.nha_cung_cap || ""),
      ten_tai_khoan: String(r.ten_tai_khoan || ""),
      tai_khoan: String(r.tai_khoan || "").replace(/^'/, ""),
      mat_khau: String(r.mat_khau || ""),
      ma_pin: String(r.ma_pin || ""),
      link_dang_nhap: String(r.link_dang_nhap || ""),
      co_quan_quan_ly: String(r.co_quan_quan_ly || ""),
      email: String(r.email || ""),
      ma_don_vi_cu: String(r.ma_don_vi_cu || ""),
      ma_don_vi_moi: String(r.ma_don_vi_moi || ""),
      trang_thai: String(r.trang_thai || "DANG_DUNG"),
      ngay_het_han: String(r.ngay_het_han || ""),
      noi_luu_tru: String(r.noi_luu_tru || ""),
      ghi_chu: String(r.ghi_chu || "")
    };
  });
  return { items: rows };
}

/** Bật/tắt trạng thái sử dụng của tài khoản (DANG_DUNG / NGUNG_DUNG). */
function apiToggleAccountStatus(params) {
  params = params || {};
  var id = String(params.id || "").trim();
  var newStatus = String(params.trang_thai || "").trim();
  if (!id) return { error: "Thiếu ID tài khoản" };
  if (!newStatus) newStatus = "NGUNG_DUNG";
  return apiSaveRecord({
    table: "DB_TAI_KHOAN_KH",
    key: id,
    data: { trang_thai: newStatus }
  });
}


/* ===== GHI DỮ LIỆU: thêm, sửa, ẩn (giai đoạn 2) ===== */


/** Mô tả từng bảng: khóa, tiền tố mã tự sinh, các trường và cách kiểm tra. */
var TABLES_ = {
  DB_KHACH_HANG: {
    key: "ma_kh", prefix: "",
    fields: {
      ma_kh:        { t: "text", req: true, createOnly: true },
      ten_kh:       { t: "text", req: true },
      mst:          { t: "text" },
      ma_kh_cha:    { t: "fk", fk: "DB_KHACH_HANG" },
      loai_hinh:    { t: "dm", nhom: "LOAI_HINH", req: true },
      loai_dv:      { t: "dm", nhom: "LOAI_DV" },
      xuat_hoa_don: { t: "bool" },
      ghi_chu:      { t: "text" }
    }
  },
  DB_PHI_DV: {
    key: "id", prefix: "PF",
    fields: {
      ma_kh:        { t: "fk", fk: "DB_KHACH_HANG", req: true },
      ngay_chot:    { t: "date", req: true },
      ngay_ap_dung: { t: "date", req: true },
      loai_phi:     { t: "dm", nhom: "LOAI_PHI", req: true },
      so_tien:      { t: "num", req: true, min: 1 },
      ghi_chu:      { t: "text" }
    }
  },
  DB_LICH_SU_HOAT_DONG: {
    key: "id", prefix: "LH",
    fields: {
      ma_kh:      { t: "fk", fk: "DB_KHACH_HANG", req: true },
      loai:       { t: "dm", nhom: "LOAI_LICH", req: true },
      trang_thai: { t: "dm", nhom: "TRANG_THAI_KH", req: true },
      tu_ngay:    { t: "date", req: true },
      den_ngay:   { t: "date" },
      ghi_chu:    { t: "text" }
    }
  },
  DB_PHAN_CONG: {
    key: "id", prefix: "PC",
    fields: {
      ma_kh:   { t: "fk", fk: "DB_KHACH_HANG", req: true },
      ma_nv:   { t: "fk", fk: "DB_NHAN_VIEN", req: true },
      vai_tro: { t: "dm", nhom: "VAI_TRO", req: true },
      tu_ngay: { t: "date", req: true },
      den_ngay:{ t: "date" }
    }
  },

  DB_NHAN_VIEN: {
    key: "ma_nv", prefix: "",
    fields: {
      ma_nv: { t: "text", req: true, createOnly: true },
      ho_ten: { t: "text", req: true },
      email: { t: "text" },
      sdt: { t: "text" },
      chuc_danh: { t: "text" },
      trang_thai: { t: "text" }
    }
  },
  DB_TAI_KHOAN: {
    key: "ma_tk", prefix: "",
    fields: {
      ma_tk: { t: "text", req: true, createOnly: true },
      chu_tk: { t: "text" },
      so_tk: { t: "text" },
      ngan_hang: { t: "text" },
      thuoc: { t: "text" },
      ghi_chu: { t: "text" }
    }
  },
  DB_GIAO_DICH: {
    key: "id", prefix: "GD",
    fields: {
      ma_kh: { t: "fk", fk: "DB_KHACH_HANG" },
      loai_gd: { t: "text" },
      so_tien: { t: "num" },
      noi_dung: { t: "text" }
    }
  },
  DB_NHA_CUNG_CAP: {
    key: "id", prefix: "NCC",
    fields: {
      nhom_dv:    { t: "dm", nhom: "NHOM_TAI_KHOAN", req: true },
      ten:        { t: "text", req: true },
      short_name: { t: "text" },
      logo_url:   { t: "text" },
      link_url:   { t: "text" },
      ghi_chu:    { t: "text" }
    }
  },
  DB_TAI_KHOAN_KH: {
    key: "id", prefix: "TK",
    fields: {
      ma_kh:          { t: "fk", fk: "DB_KHACH_HANG", req: true },
      nhom_dv:        { t: "dm", nhom: "NHOM_TAI_KHOAN", req: true },
      nha_cung_cap:   { t: "text" },
      ten_tai_khoan:  { t: "text" },
      tai_khoan:      { t: "text" },
      mat_khau:       { t: "text" },
      ma_pin:         { t: "text" },
      link_dang_nhap: { t: "text" },
      co_quan_quan_ly:{ t: "text" },
      email:          { t: "text" },
      ma_don_vi_cu:   { t: "text" },
      ma_don_vi_moi:  { t: "text" },
      trang_thai:     { t: "text" },
      ngay_het_han:   { t: "date" },
      noi_luu_tru:    { t: "text" },
      ghi_chu:        { t: "text" }
    }
  },
};

function readTable_(name) {
  var sh = getSs_().getSheetByName(name);
  if (!sh) throw new Error("Không tìm thấy tab " + name);
  var all = sh.getDataRange().getValues();
  var head = all.shift().map(function (h) { return String(h).trim(); });
  return { sh: sh, head: head, values: all };
}

function colOf_(t, name) { return t.head.indexOf(name); }

function findRowIdx_(t, keyName, keyVal) {
  var c = colOf_(t, keyName);
  if (c < 0) return -1;
  var want = String(keyVal).trim();
  for (var i = 0; i < t.values.length; i++) {
    if (String(t.values[i][c]).trim() === want) return i;
  }
  return -1;
}

function setCol_(t, row, name, val) {
  var c = colOf_(t, name);
  if (c >= 0) row[c] = val;
}

function parseIso_(v) {
  var s = String(v || "").trim();
  if (!s) return null;
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  return parseDmy_(s);
}

function normVal_(f, v) {
  if (f.t === "bool") return v === true || v === "true" || v === "on";
  if (f.t === "num") return (v === "" || v == null) ? null : Number(v);
  if (f.t === "date") return parseIso_(v);
  return v == null ? "" : String(v).trim();
}

function nextId_(t, def) {
  var max = 0;
  var re = new RegExp("^" + def.prefix + "-(\\d+)$");
  var c = colOf_(t, def.key);
  t.values.forEach(function (r) {
    var m = String(r[c]).match(re);
    if (m && +m[1] > max) max = +m[1];
  });
  return def.prefix + "-" + ("000" + (max + 1)).slice(-4);
}

function overlap_(aTu, aDen, bTu, bDen) {
  return (aDen == null || bTu <= aDen) && (bDen == null || aTu <= bDen);
}

/** Trả về thông báo lỗi, hoặc "" nếu dữ liệu hợp lệ. */
function validateRec_(tname, def, data, isNew, key, t) {
  var names = Object.keys(def.fields);
  for (var i = 0; i < names.length; i++) {
    var n = names[i];
    var f = def.fields[n];
    var v = data[n];
    var empty = (v === null || v === "" || (f.t === "num" && isNaN(v)));
    if (f.req && empty) return "Thiếu thông tin: " + n;
    if (empty) continue;
    if (f.t === "dm" && !getDanhMucMap_(f.nhom)[v]) return "Giá trị không hợp lệ (" + n + "): " + v;
    if (f.t === "fk") {
      var found = getSheetObjects_(f.fk).some(function (r) {
        return String(r[TABLES_[f.fk].key]) === String(v);
      });
      if (!found) return "Không tìm thấy " + f.fk + ": " + v;
    }
    if (f.t === "num" && f.min !== undefined && v < f.min) return n + " phải lớn hơn hoặc bằng " + f.min;
  }
  if (tname === "DB_KHACH_HANG" && isNew && findRowIdx_(t, "ma_kh", data.ma_kh) >= 0) {
    return "Mã khách hàng đã tồn tại: " + data.ma_kh;
  }
  if (data.tu_ngay && data.den_ngay && data.den_ngay < data.tu_ngay) {
    return "Đến ngày phải sau hoặc bằng từ ngày";
  }
  if (tname === "DB_LICH_SU_HOAT_DONG" && data.loai === "TRANG_THAI") {
    var others = getSheetObjects_("DB_LICH_SU_HOAT_DONG").filter(function (r) {
      return String(r.ma_kh) === String(data.ma_kh) && String(r.loai) === "TRANG_THAI" &&
        String(r.id) !== String(key);
    });
    for (var j = 0; j < others.length; j++) {
      var o = others[j];
      if (overlap_(data.tu_ngay, data.den_ngay, parseDmy_(o.tu_ngay), parseDmy_(o.den_ngay))) {
        return "Giai đoạn bị chồng lên giai đoạn " + o.tu_ngay + (o.den_ngay ? " – " + o.den_ngay : " (đang kéo dài)");
      }
    }
  }
  if (tname === "DB_PHAN_CONG" && data.vai_tro === "CHINH" && !data.den_ngay) {
    var dup = getSheetObjects_("DB_PHAN_CONG").some(function (r) {
      return String(r.ma_kh) === String(data.ma_kh) && String(r.vai_tro) === "CHINH" &&
        !r.den_ngay && String(r.id) !== String(key);
    });
    if (dup) return "Khách này đã có phụ trách chính đang hiệu lực. Hãy kết thúc phân công cũ trước.";
  }
  return "";
}

/** Thêm hoặc sửa một bản ghi. p = {table, key ("" khi thêm), data}. */
function apiSaveRecord(p) {
  p = p || {};
  var def = TABLES_[p.table];
  if (!def) return { error: "Bảng không hợp lệ" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var isNew = !p.key;
    var src = p.data || {};
    var data = {};
    Object.keys(def.fields).forEach(function (n) { data[n] = normVal_(def.fields[n], src[n]); });

    var t = readTable_(p.table);
    var rowIdx = -1;
    if (isNew) {
      if (def.prefix) data[def.key] = nextId_(t, def);
    } else {
      rowIdx = findRowIdx_(t, def.key, p.key);
      if (rowIdx < 0) return { error: "Không tìm thấy bản ghi " + p.key };
      data[def.key] = String(p.key);
    }

    var keyVal = String(data[def.key] == null ? "" : data[def.key]);
    var err = validateRec_(p.table, def, data, isNew, keyVal, t);
    if (err) return { error: err };

    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var row = isNew ? new Array(t.head.length).fill("") : t.values[rowIdx].slice();
    Object.keys(def.fields).forEach(function (n) {
      var f = def.fields[n];
      if (f.createOnly && !isNew) return;
      var val = data[n];
      setCol_(t, row, n, val === null ? "" : val);
    });
    if (isNew) {
      setCol_(t, row, def.key, keyVal);
      setCol_(t, row, "tao_luc", now);
      setCol_(t, row, "tao_boi", email);
      setCol_(t, row, "da_xoa", false);
      setCol_(t, row, "theo_doi", true);
    }
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    var rowNum = isNew ? t.sh.getLastRow() + 1 : rowIdx + 2;

    // Đảm bảo số tài khoản và các mã chuỗi số bắt đầu bằng 0 không bị Google Sheets ép thành số
    var textColsToPreserve = ["tai_khoan", "mst", "ma_don_vi_cu", "ma_don_vi_moi", "ma_pin", "so_tk"];
    textColsToPreserve.forEach(function (colName) {
      var cIdx = colOf_(t, colName);
      if (cIdx >= 0) {
        var cellVal = String(row[cIdx] == null ? "" : row[cIdx]).trim();
        if (cellVal.length > 0) {
          try { t.sh.getRange(rowNum, cIdx + 1).setNumberFormat("@"); } catch (eFmt) {}
          if (cellVal.charAt(0) === "0") {
            row[cIdx] = "'" + cellVal;
          }
        }
      }
    });

    t.sh.getRange(rowNum, 1, 1, t.head.length).setValues([row]);
    bumpVer_(p.table);
    return { ok: true, key: keyVal };
  } finally {
    lock.releaseLock();
  }
}

/** Ẩn hoặc hiện lại một bản ghi (không xóa). */
function apiSetHidden(p) {
  p = p || {};
  var def = TABLES_[p.table];
  if (!def) return { error: "Bảng không hợp lệ" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_(p.table);
    var idx = findRowIdx_(t, def.key, p.key);
    if (idx < 0) return { error: "Không tìm thấy bản ghi " + p.key };
    var row = t.values[idx].slice();
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    setCol_(t, row, "da_xoa", !!p.hidden);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_(p.table);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Danh sách lựa chọn cho các biểu mẫu (một lần gọi). */
function apiGetOptions() {
  function arr_(map) {
    return Object.keys(map).map(function (k) { return { ma: k, ten: map[k] }; });
  }
  return {
    LOAI_HINH: arr_(getDanhMucMap_("LOAI_HINH")),
    LOAI_DV: arr_(getDanhMucMap_("LOAI_DV")),
    LOAI_LICH: arr_(getDanhMucMap_("LOAI_LICH")),
    TRANG_THAI_KH: arr_(getDanhMucMap_("TRANG_THAI_KH")),
    LOAI_PHI: arr_(getDanhMucMap_("LOAI_PHI")),
    VAI_TRO: arr_(getDanhMucMap_("VAI_TRO")),
    NHOM_TAI_KHOAN: arr_(getDanhMucMap_("NHOM_TAI_KHOAN")),
    NHA_CUNG_CAP: getSheetObjects_("DB_NHA_CUNG_CAP") || [],
    KH: getSheetObjects_("DB_KHACH_HANG").map(function (k) {
      return { ma: String(k.ma_kh), ten: String(k.ten_kh || "") };
    }),
    NV: getSheetObjects_("DB_NHAN_VIEN").filter(function (n) {
      return String(n.trang_thai) === "DANG_LAM" || !n.trang_thai;
    }).map(function (n) { return { ma: String(n.ma_nv), ten: String(n.ho_ten || n.ma_nv) }; })
  };
}

/** Giao dịch của một khách, tải riêng khi mở tab Giao dịch. */
function apiGetCustomerTransactions(params) {
  params = params || {};
  var maKH = String(params.ma_kh || "").trim();
  var mapLoaiGd = getDanhMucMap_("LOAI_GD");
  var mapHangMuc = getDanhMucMap_("HANG_MUC");
  var rows = getSheetObjects_("DB_GIAO_DICH").filter(function (r) {
    return String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      ngay: String(r.ngay || ""),
      loai_gd: String(r.loai_gd || ""),
      loai_gd_ten: lookupTen_(mapLoaiGd, r.loai_gd),
      so_hd: String((r.ky_hieu || "") + (r.so_hd || "")),
      noi_dung: String(r.noi_dung || ""),
      hang_muc_ten: lookupTen_(mapHangMuc, r.hang_muc),
      so_tien: Number(r.so_tien) || 0
    };
  });
  rows.reverse();
  return { items: rows };
}

/** Theo dõi / bỏ theo dõi khách hàng (cột theo_doi). */
function apiSetFollow(p) {
  p = p || {};
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_KHACH_HANG");
    if (colOf_(t, "theo_doi") < 0) return { error: "Thiếu cột theo_doi trong DB_KHACH_HANG" };
    var idx = findRowIdx_(t, "ma_kh", p.ma_kh);
    if (idx < 0) return { error: "Không tìm thấy khách " + p.ma_kh };
    var row = t.values[idx].slice();
    setCol_(t, row, "theo_doi", !!p.follow);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", Session.getActiveUser().getEmail() || "");
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_KHACH_HANG");
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Xóa bản ghi: Xóa cứng vĩnh viễn trên DB đối với DB_TAI_KHOAN_KH và DB_NHA_CUNG_CAP theo yêu cầu. */
function apiDeleteRecord(p) {
  p = p || {};
  if (p.table === "DB_TAI_KHOAN_KH" || p.table === "DB_NHA_CUNG_CAP" || p.hard) {
    var def = TABLES_[p.table];
    if (!def) return { error: "Bảng không hợp lệ" };
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
    try {
      var t = readTable_(p.table);
      var idx = findRowIdx_(t, def.key, p.key);
      if (idx < 0) return { error: "Không tìm thấy bản ghi " + p.key };
      t.sh.deleteRow(idx + 2);
      bumpVer_(p.table);
      return { ok: true, deleted: true };
    } finally {
      lock.releaseLock();
    }
  }
  return apiSetHidden({ table: p.table, key: p.key, hidden: true });
}

/** Lấy danh sách nhà cung cấp từ DB_NHA_CUNG_CAP */
function apiGetProviders(params) {
  params = params || {};
  var nhom = String(params.nhom_dv || "").trim();
  var rows = getSheetObjects_("DB_NHA_CUNG_CAP") || [];
  if (nhom && nhom !== "ALL") {
    rows = rows.filter(function (r) { return String(r.nhom_dv) === nhom; });
  }
  return { items: rows };
}

/** Lấy thông tin người dùng đang đăng nhập và quyền Quản lý */
function apiGetCurrentUser() {
  var email = "";
  try {
    email = Session.getActiveUser().getEmail() || "";
  } catch (e) {
    email = "";
  }
  var staff = getSheetObjects_("DB_NHAN_VIEN") || [];
  var matched = null;
  if (email) {
    for (var i = 0; i < staff.length; i++) {
      if (staff[i].email && String(staff[i].email).trim().toLowerCase() === email.toLowerCase()) {
        matched = staff[i];
        break;
      }
    }
  }
  var chucDanh = matched ? String(matched.chuc_danh || "").toLowerCase() : "";
  // Quản lý: Chức danh chứa quản, giám, trưởng, admin, lead, hoặc khi email trống (môi trường dev/owner GAS)
  var isManager = !email || chucDanh.indexOf("quản") >= 0 || chucDanh.indexOf("giám") >= 0 ||
                  chucDanh.indexOf("trưởng") >= 0 || chucDanh.indexOf("admin") >= 0 ||
                  chucDanh.indexOf("lead") >= 0;
  return {
    email: email,
    ho_ten: matched ? (matched.ho_ten || email) : (email || "Quản trị viên"),
    chuc_danh: matched ? (matched.chuc_danh || "Quản lý") : "Quản trị viên",
    is_manager: isManager
  };
}


/**
 * Cập nhật hàng loạt khách hàng.
 * p = {
 *   ma_list: ["KH1", ...],
 *   action: "follow"|"unfollow"|"loai_hinh"|"trang_thai"|"phan_cong",
 *   value: ... (loai_hinh ma | trang_thai ma | {ma_nv, vai_tro})
 * }
 */
function apiBulkUpdateCustomers(p) {
  p = p || {};
  var list = p.ma_list || [];
  if (!list.length) return { error: "Chưa chọn khách hàng" };
  var action = String(p.action || "");
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, thử lại" };
  try {
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var ok = 0, fail = 0;
    var results = [];
    var tz = Session.getScriptTimeZone();
    var todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");

    if (action === "follow" || action === "unfollow") {
      var t = readTable_("DB_KHACH_HANG");
      if (colOf_(t, "theo_doi") < 0) return { error: "Thiếu cột theo_doi" };
      var follow = action === "follow";
      for (var i = 0; i < list.length; i++) {
        var idx = findRowIdx_(t, "ma_kh", list[i]);
        if (idx < 0) {
          fail++;
          results.push({ ma_kh: list[i], ok: false, msg: "Không tìm thấy khách" });
          continue;
        }
        var row = t.values[idx].slice();
        setCol_(t, row, "theo_doi", follow);
        setCol_(t, row, "sua_luc", now);
        setCol_(t, row, "sua_boi", email);
        t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
        ok++;
        results.push({ ma_kh: list[i], ok: true, msg: follow ? "Đã theo dõi" : "Đã bỏ theo dõi" });
      }
      bumpVer_("DB_KHACH_HANG");
    } else if (action === "loai_hinh") {
      var val = String(p.value || "").trim();
      if (!val || !getDanhMucMap_("LOAI_HINH")[val]) return { error: "Loại hình không hợp lệ" };
      var t2 = readTable_("DB_KHACH_HANG");
      for (var j = 0; j < list.length; j++) {
        var idx2 = findRowIdx_(t2, "ma_kh", list[j]);
        if (idx2 < 0) {
          fail++;
          results.push({ ma_kh: list[j], ok: false, msg: "Không tìm thấy khách" });
          continue;
        }
        var row2 = t2.values[idx2].slice();
        setCol_(t2, row2, "loai_hinh", val);
        setCol_(t2, row2, "sua_luc", now);
        setCol_(t2, row2, "sua_boi", email);
        t2.sh.getRange(idx2 + 2, 1, 1, t2.head.length).setValues([row2]);
        ok++;
        results.push({ ma_kh: list[j], ok: true, msg: "Đã đổi loại hình" });
      }
      bumpVer_("DB_KHACH_HANG");
    } else if (action === "trang_thai") {
      var tt = String(p.value || "").trim();
      if (!tt || !getDanhMucMap_("TRANG_THAI_KH")[tt]) return { error: "Trạng thái không hợp lệ" };
      var tL = readTable_("DB_LICH_SU_HOAT_DONG");
      var tK = readTable_("DB_KHACH_HANG");
      var khCol = colOf_(tK, "ma_kh");
      var khSet = {};
      tK.values.forEach(function (r0) { khSet[String(r0[khCol]).trim()] = true; });
      var validList = [];
      list.forEach(function (m0) {
        if (khSet[String(m0).trim()]) validList.push(m0);
        else {
          fail++;
          results.push({ ma_kh: m0, ok: false, msg: "Không tồn tại trong DB_KHACH_HANG" });
        }
      });
      list = validList;
      var cMa = colOf_(tL, "ma_kh");
      var cLoai = colOf_(tL, "loai");
      var cDen = colOf_(tL, "den_ngay");
      var cId = colOf_(tL, "id");
      // Đóng giai đoạn TRANG_THAI đang mở của từng KH
      for (var r = 0; r < tL.values.length; r++) {
        var rr = tL.values[r];
        if (list.indexOf(String(rr[cMa])) < 0) continue;
        if (String(rr[cLoai]) !== "TRANG_THAI") continue;
        if (String(rr[cDen] || "").trim()) continue;
        var rowL = rr.slice();
        setCol_(tL, rowL, "den_ngay", now);
        setCol_(tL, rowL, "sua_luc", now);
        setCol_(tL, rowL, "sua_boi", email);
        tL.sh.getRange(r + 2, 1, 1, tL.head.length).setValues([rowL]);
      }
      // Tạo giai đoạn mới
      for (var k = 0; k < list.length; k++) {
        var newId = nextId_(tL, TABLES_.DB_LICH_SU_HOAT_DONG);
        var newRow = new Array(tL.head.length).fill("");
        setCol_(tL, newRow, "id", newId);
        setCol_(tL, newRow, "ma_kh", list[k]);
        setCol_(tL, newRow, "loai", "TRANG_THAI");
        setCol_(tL, newRow, "trang_thai", tt);
        setCol_(tL, newRow, "tu_ngay", now);
        setCol_(tL, newRow, "den_ngay", "");
        setCol_(tL, newRow, "ghi_chu", "Cập nhật hàng loạt");
        setCol_(tL, newRow, "tao_luc", now);
        setCol_(tL, newRow, "tao_boi", email);
        setCol_(tL, newRow, "da_xoa", false);
        tL.sh.appendRow(newRow);
        tL.values.push(newRow);
        ok++;
        results.push({ ma_kh: list[k], ok: true, msg: "Đã tạo giai đoạn trạng thái mới" });
      }
      bumpVer_("DB_LICH_SU_HOAT_DONG");
    } else if (action === "phan_cong") {
      var nv = (p.value && p.value.ma_nv) ? String(p.value.ma_nv) : "";
      var role = (p.value && p.value.vai_tro) ? String(p.value.vai_tro) : "CHINH";
      if (!nv) return { error: "Thiếu mã nhân viên" };
      if (!getDanhMucMap_("VAI_TRO")[role]) return { error: "Vai trò không hợp lệ" };
      var tN = readTable_("DB_NHAN_VIEN");
      var nvCol = colOf_(tN, "ma_nv");
      var nvOk = tN.values.some(function (r1) { return String(r1[nvCol]).trim() === nv; });
      if (!nvOk) return { error: "Không tìm thấy nhân viên: " + nv };
      var tK2 = readTable_("DB_KHACH_HANG");
      var khCol2 = colOf_(tK2, "ma_kh");
      var khSet2 = {};
      tK2.values.forEach(function (r2) { khSet2[String(r2[khCol2]).trim()] = true; });
      var list2 = [];
      list.forEach(function (m1) {
        if (khSet2[String(m1).trim()]) list2.push(m1);
        else {
          fail++;
          results.push({ ma_kh: m1, ok: false, msg: "Không tồn tại trong DB_KHACH_HANG" });
        }
      });
      list = list2;
      var tP = readTable_("DB_PHAN_CONG");
      var pMa = colOf_(tP, "ma_kh");
      var pRole = colOf_(tP, "vai_tro");
      var pDen = colOf_(tP, "den_ngay");
      if (role === "CHINH") {
        for (var pr = 0; pr < tP.values.length; pr++) {
          var prow = tP.values[pr];
          if (list.indexOf(String(prow[pMa])) < 0) continue;
          if (String(prow[pRole]) !== "CHINH") continue;
          if (String(prow[pDen] || "").trim()) continue;
          var pcopy = prow.slice();
          setCol_(tP, pcopy, "den_ngay", now);
          setCol_(tP, pcopy, "sua_luc", now);
          setCol_(tP, pcopy, "sua_boi", email);
          tP.sh.getRange(pr + 2, 1, 1, tP.head.length).setValues([pcopy]);
        }
      }
      for (var m = 0; m < list.length; m++) {
        var pid = nextId_(tP, TABLES_.DB_PHAN_CONG);
        var nrow = new Array(tP.head.length).fill("");
        setCol_(tP, nrow, "id", pid);
        setCol_(tP, nrow, "ma_kh", list[m]);
        setCol_(tP, nrow, "ma_nv", nv);
        setCol_(tP, nrow, "vai_tro", role);
        setCol_(tP, nrow, "tu_ngay", now);
        setCol_(tP, nrow, "den_ngay", "");
        setCol_(tP, nrow, "tao_luc", now);
        setCol_(tP, nrow, "tao_boi", email);
        setCol_(tP, nrow, "da_xoa", false);
        tP.sh.appendRow(nrow);
        tP.values.push(nrow);
        ok++;
        results.push({ ma_kh: list[m], ok: true, msg: "Đã phân công nhân viên" });
      }
      bumpVer_("DB_PHAN_CONG");
    } else {
      return { error: "Hành động không hỗ trợ: " + action };
    }

    return { ok: true, updated: ok, failed: fail, results: results };
  } finally {
    lock.releaseLock();
  }
}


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