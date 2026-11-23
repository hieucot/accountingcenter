/*****************************************************
 * ACCOUNTING CENTER — Google Apps Script Web App
 * Version: 2.1.0 (Fee Invoice & VietQR Integration)
 *****************************************************/

var SPREADSHEET_ID = "1c1vsa12i7doVj6dpihAUITcDePYttDXhJrUkVJy19MY";
var TZ_ = "Asia/Ho_Chi_Minh";

function doGet(e) {
  if (e && e.parameter && e.parameter.api) {
    try {
      var act = e.parameter.api;
      var ss = getSs_();
      var res = { ok: true, act: act };

      if (act === "inspectSheets") {
        res.sheets = ss.getSheets().map(function (s) {
          return { name: s.getName(), rows: s.getLastRow(), cols: s.getLastColumn() };
        });
      } else if (act === "sampleSheet") {
        var shName = e.parameter.name;
        var sh = ss.getSheetByName(shName);
        if (!sh) {
          res = { ok: false, error: "Sheet not found: " + shName };
        } else {
          var numRows = Math.min(sh.getLastRow(), 10);
          var numCols = Math.min(sh.getLastColumn(), 30);
          if (numRows > 0 && numCols > 0) {
            res.data = sh.getRange(1, 1, numRows, numCols).getValues();
          } else {
            res.data = [];
          }
        }
      } else if (act === "testInvoices") {
        res.data = apiGetInvoices(e.parameter);
      } else if (act === "runMigration") {
        res.result = migrateDsToDb_();
      }

      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err && err.stack ? err.stack : err) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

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
 * Đảm bảo các cột cần thiết tồn tại trong một sheet.
 */
function ensureSheetColumns_(ss, sheetName, requiredCols) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh) return false;
  var lastCol = sh.getLastColumn();
  if (lastCol < 1) return false;
  var head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return normKey_(h); });
  var missing = [];
  requiredCols.forEach(function (col) {
    if (head.indexOf(normKey_(col)) === -1) missing.push(col);
  });
  if (missing.length > 0) {
    var startCol = lastCol + 1;
    sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
    var hRange = sh.getRange(1, startCol, 1, missing.length);
    hRange.setFontWeight("bold");
    hRange.setBackground("#f1f5f9");
    hRange.setFontColor("#0f172a");
    bumpVer_(sheetName);
    return true;
  }
  return false;
}

/**
 * Đảm bảo bảng DB_TAI_KHOAN_KH, DB_NHA_CUNG_CAP, cột khóa nội bộ id / kh_id
 * và danh mục NHOM_TAI_KHOAN tồn tại trên Google Spreadsheet.
 */
function ensureDatabaseSchema_() {
  try {
    var ss = getSs_();
    var dirtyDm = false;

    // 0. Đảm bảo cấu trúc các bảng hỗ trợ đổi Mã KH an toàn & Nhóm công ty
    // Thêm cột id, kh_id_cha, nhom_id vào DB_KHACH_HANG
    ensureSheetColumns_(ss, "DB_KHACH_HANG", ["id", "kh_id_cha", "nhom_id"]);

    // Thêm cột kh_id, nhom_id vào các bảng con để trỏ ID bất biến
    ensureSheetColumns_(ss, "DB_PHI_DV", ["kh_id"]);
    ensureSheetColumns_(ss, "DB_LICH_SU_HOAT_DONG", ["kh_id"]);
    ensureSheetColumns_(ss, "DB_PHAN_CONG", ["kh_id"]);
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["kh_id", "nhom_id"]);
    ensureSheetColumns_(ss, "DB_TAI_KHOAN_KH", ["kh_id"]);

    // Kiểm tra & tạo tab DB_NHOM_KH nếu chưa có
    var shNhom = ss.getSheetByName("DB_NHOM_KH");
    var nhomHeaders = ["id", "ma_nhom", "ten_nhom", "nguoi_quan_ly", "sdt", "email", "ghi_chu", "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"];
    if (!shNhom) {
      shNhom = ss.insertSheet("DB_NHOM_KH");
      shNhom.getRange(1, 1, 1, nhomHeaders.length).setValues([nhomHeaders]);
      var nhomHead = shNhom.getRange(1, 1, 1, nhomHeaders.length);
      nhomHead.setFontWeight("bold");
      nhomHead.setBackground("#f1f5f9");
      nhomHead.setFontColor("#0f172a");
      shNhom.setFrozenRows(1);
      var seedNhom = [
        ["GR1", "NHOM01", "Nhóm Tập đoàn Minh Anh", "Nguyễn Văn Tuấn", "0901234567", "tuan@example.com", "Nhóm quản lý chuỗi công ty", new Date(), "", new Date(), "", false]
      ];
      shNhom.getRange(2, 1, seedNhom.length, nhomHeaders.length).setValues(seedNhom);
      bumpVer_("DB_NHOM_KH");
    } else {
      ensureSheetColumns_(ss, "DB_NHOM_KH", nhomHeaders);
    }

    // Đảm bảo các cột mở rộng cho DB_GIAO_DICH (thuế suất, chi tiết dịch vụ JSON, tài khoản nhận, hình thức TT)
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["thue_suat", "tien_thue", "tong_tien_chua_thue", "chi_tiet_dich_vu", "ma_tk_nhan", "hinh_thuc_tt", "trang_thai_tt"]);

    // Kiểm tra & tạo tab DB_THONG_TIN_DN (Thông tin Đơn vị Bán hàng / Bên mình)
    var shDn = ss.getSheetByName("DB_THONG_TIN_DN");
    var dnHeaders = ["id", "ten_cong_ty", "mst", "dia_chi", "sdt", "email", "website", "logo_url", "ky_hieu_mac_dinh", "ma_tk_mac_dinh", "ghi_chu", "sua_luc", "sua_boi"];
    if (!shDn) {
      shDn = ss.insertSheet("DB_THONG_TIN_DN");
      shDn.getRange(1, 1, 1, dnHeaders.length).setValues([dnHeaders]);
      var dnHead = shDn.getRange(1, 1, 1, dnHeaders.length);
      dnHead.setFontWeight("bold");
      dnHead.setBackground("#f1f5f9");
      dnHead.setFontColor("#0f172a");
      shDn.setFrozenRows(1);
      var seedDn = [
        ["DN1", "CÔNG TY TNHH MTV GIA VĨ", "3604028282", "Số 12, tổ 19, khu phố 2, Phường Trảng Dài, Thành phố Đồng Nai, Việt Nam", "0900000000", "ketoan@giavi.vn", "https://giavi.vn", "", "1C26TGV", "", "Thông tin công ty chính thức", new Date(), "system"]
      ];
      shDn.getRange(2, 1, seedDn.length, dnHeaders.length).setValues(seedDn);
      bumpVer_("DB_THONG_TIN_DN");
    } else {
      ensureSheetColumns_(ss, "DB_THONG_TIN_DN", dnHeaders);
    }

    // Tự động kiểm tra và đồng bộ id cho các khách chưa có id
    try {
      var shKHCheck = ss.getSheetByName("DB_KHACH_HANG");
      if (shKHCheck && shKHCheck.getLastRow() >= 2) {
        var khRawCheck = getSheetObjects_("DB_KHACH_HANG", true) || [];
        var needMigrate = khRawCheck.some(function (k) { return !k.id && k.ma_kh; });
        if (needMigrate) {
          migrateKhachHangIds();
        }
      }
    } catch (eMig) {
      console.warn("Auto-migrate check:", eMig);
    }

    // 1. Kiểm tra & tạo/cập nhật tab DB_TAI_KHOAN_KH nếu chưa có hoặc thiếu cột
    var shTk = ss.getSheetByName("DB_TAI_KHOAN_KH");
    var desiredHeaders = [
      "id", "kh_id", "ma_kh", "nhom_dv", "nha_cung_cap", "ten_tai_khoan", "tai_khoan", "mat_khau",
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
        var stien = pf.so_tien != null ? pf.so_tien : pf.sotien;
        if (typeof stien !== "number") stien = Number(String(stien || "").replace(/[^\d.-]/g, "")) || 0;
        var lp = String(pick_(pf, ["loai_phi", "loaiphi"]) || "");
        var feeObj = {
          so_tien: stien,
          loai_phi: lp,
          loai_phi_ten: lookupTen_(mapLoaiPhi, lp) || lp,
          _apd: apd.getTime()
        };
        [kid3, mk].filter(Boolean).forEach(function (kKey) {
          var cur = feeMap[kKey];
          if (!cur || apd.getTime() > cur._apd) {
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
      var loaiDv = String(pick_(it, ["loai_dv", "loaidv"]) || "");
      var nhomId = String(pick_(it, ["nhom_id", "nhomid"]) || "").trim();
      var grObj = groupMap[nhomId] || null;
      out.push({
        id: idVal,
        ma_kh: ma,
        ten_kh: String(pick_(it, ["ten_kh", "tenkh", "ten"]) || ""),
        mst: String(pick_(it, ["mst", "ma_so_thue"]) || ""),
        dia_chi: String(pick_(it, ["dia_chi", "diachi", "dia_chi_cty", "address"]) || ""),
        loai_hinh: loaiHinh,
        loai_hinh_ten: lookupTen_(mapHinh, loaiHinh),
        loai_dv: loaiDv,
        loai_dv_ten: lookupTen_(mapDv, loaiDv),
        ma_kh_cha: String(pick_(it, ["ma_kh_cha", "makhcha"]) || ""),
        nhom_id: nhomId,
        ma_nhom: grObj ? String(grObj.ma_nhom || "") : "",
        ten_nhom: grObj ? String(grObj.ten_nhom || "") : "",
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
      "ma_kh", "ten_kh", "mst", "dia_chi", "loai_hinh", "loai_hinh_ten",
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

function apiGetInvoices(params) {
  params = params || {};
  var mapKh = {};
  (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh)] = k;
    if (k.id) mapKh[String(k.id)] = k;
  });
  var mapHangMuc = getDanhMucMap_("HANG_MUC");

  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];

  // Tạo map thanh toán (loai_gd === 'THU') theo ky_hieu + '_' + so_hd để tính đã thu / còn lại
  var mapThu = {};
  allGd.forEach(function (r) {
    if (String(r.loai_gd) === "THU" && !r.da_xoa) {
      var kHieu = String(r.ky_hieu || "").trim();
      var sHd = String(r.so_hd || "").trim();
      var key = kHieu + "_" + sHd;
      var amt = Number(r.so_tien) || 0;
      if (key !== "_") {
        mapThu[key] = (mapThu[key] || 0) + amt;
      }
    }
  });

  var distinctKyHieuSet = {};
  var bpItems = [];

  allGd.forEach(function (r) {
    if (String(r.loai_gd) !== "PHAT_SINH" || r.da_xoa) return;
    var kh = mapKh[String(r.ma_kh)] || mapKh[String(r.kh_id)] || {};
    var khKey = String(r.ky_hieu || "").trim();
    if (khKey) distinctKyHieuSet[khKey] = true;

    var soHdStr = String(r.so_hd || "").trim();
    var keyThu = khKey + "_" + soHdStr;
    var tong = Number(r.so_tien) || 0;
    var daThu = mapThu[keyThu] || 0;
    var conLai = Math.max(0, tong - daThu);
    var trangThai = "CHUA_TT";
    if (daThu >= tong && tong > 0) trangThai = "DA_TT";
    else if (daThu > 0) trangThai = "TT_MOT_PHAN";

    // Format ngày dạng chuẩn yyyy-MM-dd để so sánh lọc và sắp xếp chính xác
    var dStr = parseToIsoDate_(r.ngay);

    bpItems.push({
      id: String(r.id || ""),
      ngay: dStr,
      loai_gd: String(r.loai_gd || ""),
      so: soHdStr,
      ky_hieu: khKey,
      ma_kh: String(r.ma_kh || ""),
      ten_kh: String(kh.ten_kh || r.ten_kh || ""),
      mst: String(kh.mst || r.mst || ""),
      noi_dung: String(r.noi_dung || ""),
      hang_muc: String(r.hang_muc || ""),
      hang_muc_ten: lookupTen_(mapHangMuc, r.hang_muc) || String(r.hang_muc || "Kế toán"),
      tong: tong,
      da_thu: daThu,
      con_lai: conLai,
      trang_thai: trangThai,
      link_unc: String(r.link_unc || ""),
      ghi_chu: String(r.ghi_chu || ""),
      kh_id: String(r.kh_id || ""),
      nhom_id: String(r.nhom_id || ""),
      chi_tiet_dich_vu: String(r.chi_tiet_dich_vu || ""),
      thue_suat: String(r.thue_suat || ""),
      tien_thue: Number(r.tien_thue) || 0,
      tong_tien_chua_thue: Number(r.tong_tien_chua_thue) || 0,
      dia_chi: String(kh.dia_chi || r.dia_chi || "")
    });
  });

  // Sắp xếp ngày giảm dần (mới nhất lên đầu)
  bpItems.sort(function (a, b) {
    if (b.ngay !== a.ngay) return b.ngay.localeCompare(a.ngay);
    return (Number(b.so) || 0) - (Number(a.so) || 0);
  });

  // Lọc theo khoảng ngày (Từ ngày - Đến ngày)
  var tuNgay = String(params.tu_ngay || "").trim();
  var denNgay = String(params.den_ngay || "").trim();
  if (tuNgay) {
    bpItems = bpItems.filter(function (it) { return it.ngay >= tuNgay; });
  }
  if (denNgay) {
    bpItems = bpItems.filter(function (it) { return it.ngay <= denNgay; });
  }

  // Lọc theo danh sách ký hiệu (chips)
  var filterKyHieu = params.ky_hieu;
  if (filterKyHieu) {
    var arrKyHieu = Array.isArray(filterKyHieu) ? filterKyHieu : String(filterKyHieu).split(",").map(function(s){ return s.trim(); }).filter(Boolean);
    if (arrKyHieu.length > 0) {
      bpItems = bpItems.filter(function (it) { return arrKyHieu.indexOf(it.ky_hieu) >= 0; });
    }
  }

  // Tính tổng tiền của TẤT CẢ các hóa đơn theo khoảng ngày & ký hiệu được lọc
  var totalAmount = bpItems.reduce(function (sum, it) { return sum + (it.tong || 0); }, 0);
  var totalPaid = bpItems.reduce(function (sum, it) { return sum + (it.da_thu || 0); }, 0);
  var totalDebt = bpItems.reduce(function (sum, it) { return sum + (it.con_lai || 0); }, 0);

  // Lọc theo từ khóa tìm kiếm (search q)
  var q = String(params.q || "").trim().toLowerCase();
  if (q) {
    bpItems = bpItems.filter(function (it) {
      return (it.so && it.so.toLowerCase().indexOf(q) >= 0) ||
        (it.ky_hieu && it.ky_hieu.toLowerCase().indexOf(q) >= 0) ||
        (it.ma_kh && it.ma_kh.toLowerCase().indexOf(q) >= 0) ||
        (it.ten_kh && it.ten_kh.toLowerCase().indexOf(q) >= 0) ||
        (it.mst && it.mst.toLowerCase().indexOf(q) >= 0) ||
        (it.noi_dung && it.noi_dung.toLowerCase().indexOf(q) >= 0) ||
        (it.hang_muc_ten && it.hang_muc_ten.toLowerCase().indexOf(q) >= 0);
    });
  }

  var total = bpItems.length;
  var page = Math.max(1, parseInt(params.page, 10) || 1);
  var pageSize = params.pageSize === "all" ? total : Math.max(1, parseInt(params.pageSize, 10) || 20);
  var totalPages = pageSize >= total ? 1 : Math.ceil(total / pageSize);
  if (page > totalPages && totalPages > 0) page = totalPages;

  var start = (page - 1) * pageSize;
  var paginatedItems = (params.pageSize === "all") ? bpItems : bpItems.slice(start, start + pageSize);

  return {
    items: paginatedItems,
    total: total,
    page: page,
    pageSize: pageSize,
    totalPages: totalPages,
    totalAmount: totalAmount,
    totalPaid: totalPaid,
    totalDebt: totalDebt,
    distinctKyHieu: Object.keys(distinctKyHieuSet).sort()
  };
}

function apiDeleteInvoice(p) {
  p = p || {};
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã biểu phí/hóa đơn" };
  var hard = p.hard !== false; // Mặc định xóa cứng khỏi DB theo yêu cầu người dùng

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_GIAO_DICH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy biểu phí " + id };

    if (hard) {
      t.sh.deleteRow(idx + 2);
    } else {
      var row = t.values[idx].slice();
      setCol_(t, row, "da_xoa", true);
      setCol_(t, row, "sua_luc", new Date());
      setCol_(t, row, "sua_boi", Session.getActiveUser().getEmail() || "");
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    }
    bumpVer_("DB_GIAO_DICH");
    return { ok: true, message: "Đã xóa biểu phí thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiUpdateInvoice(p) {
  p = p || {};
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã biểu phí" };
  var soHD = String(p.so_hd || p.so || "").trim();
  var kyHieu = String(p.ky_hieu || "").trim();
  var maKH = String(p.ma_kh || "").trim();
  var noiDung = String(p.noi_dung || "").trim();
  var hangMuc = String(p.hang_muc || "KE_TOAN").trim();
  var linkUnc = String(p.link_unc || "").trim();
  var ghiChu = String(p.ghi_chu || "").trim();
  var soTien = Number(p.so_tien || p.tong) || 0;
  if (soTien <= 0) return { error: "Số tiền phải lớn hơn 0" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_GIAO_DICH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy biểu phí " + id };

    var now = new Date();
    var email = Session.getActiveUser().getEmail() || "";
    var row = t.values[idx].slice();

    if (p.ngay) {
      var ngayVal = new Date(p.ngay + (p.ngay.indexOf("T") === -1 ? "T00:00:00" : ""));
      if (!isNaN(ngayVal.getTime())) setCol_(t, row, "ngay", ngayVal);
    }
    if (kyHieu) setCol_(t, row, "ky_hieu", kyHieu);
    if (soHD) setCol_(t, row, "so_hd", soHD);
    if (noiDung) setCol_(t, row, "noi_dung", noiDung);
    setCol_(t, row, "so_tien", soTien);
    if (hangMuc) setCol_(t, row, "hang_muc", hangMuc);
    if (linkUnc !== undefined) setCol_(t, row, "link_unc", linkUnc);
    if (ghiChu !== undefined) setCol_(t, row, "ghi_chu", ghiChu);
    if (p.items) setCol_(t, row, "chi_tiet_dich_vu", JSON.stringify(p.items));
    if (p.thue_suat !== undefined) setCol_(t, row, "thue_suat", p.thue_suat);
    if (p.tien_thue !== undefined) setCol_(t, row, "tien_thue", Number(p.tien_thue) || 0);
    if (p.tong_tien_chua_thue !== undefined) setCol_(t, row, "tong_tien_chua_thue", Number(p.tong_tien_chua_thue) || 0);

    if (maKH) {
      setCol_(t, row, "ma_kh", maKH);
      var khach = (getSheetObjects_("DB_KHACH_HANG") || []).filter(function(k) { return String(k.ma_kh) === maKH; })[0];
      if (khach) {
        if (khach.id) setCol_(t, row, "kh_id", khach.id);
        if (khach.nhom_id) setCol_(t, row, "nhom_id", khach.nhom_id);
      }
    }

    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_GIAO_DICH");
    return { ok: true, message: "Đã cập nhật biểu phí thành công" };
  } finally {
    lock.releaseLock();
  }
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
  // Lọc bỏ bản ghi INACTIVE nếu không yêu cầu tất cả
  if (!params.include_inactive) {
    items = items.filter(function (r) { return String(r.trang_thai || "ACTIVE") !== "INACTIVE"; });
  }
  // Enrich thuoc_ten label
  var thuocLabels = { CA_NHAN: "Cá nhân", CONG_TY: "Công ty", HKD: "Hộ kinh doanh" };
  for (var i = 0; i < items.length; i++) {
    items[i].thuoc_ten = thuocLabels[items[i].thuoc] || items[i].thuoc || "";
  }
  params.searchFields = ["id", "ma_tk", "chu_tk", "so_tk", "bank_code", "bank_short_name", "bank_name", "thuoc"];
  return paginate_(items, params);
}

/**
 * Lấy danh sách ngân hàng VN từ VietQR API, cache 6 giờ.
 * Trả về: { ok, banks: [{ code, shortName, name, logo, bin }] }
 */
function apiGetVietQrBanks() {
  var cacheKey = "VIETQR_BANKS_V2";
  var cache = CacheService.getScriptCache();
  var cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { /* fallthrough */ }
  }

  try {
    var resp = UrlFetchApp.fetch("https://api.vietqr.io/v2/banks", { muteHttpExceptions: true });
    var json = JSON.parse(resp.getContentText());
    if (json.code !== "00" || !json.data) throw new Error("VietQR API error");

    var banks = json.data.filter(function (b) { return b.transferSupported === 1; }).map(function (b) {
      return {
        code: String(b.code || ""),
        shortName: String(b.shortName || b.short_name || ""),
        name: String(b.name || ""),
        logo: String(b.logo || ""),
        bin: String(b.bin || "")
      };
    });
    banks.sort(function (a, b) { return a.shortName.localeCompare(b.shortName); });

    var result = { ok: true, banks: banks };
    // Cache 6 giờ (21600 giây)
    try { cache.put(cacheKey, JSON.stringify(result), 21600); } catch (e) { /* ignore cache error */ }
    return result;
  } catch (e) {
    return { ok: false, error: e.message, banks: [] };
  }
}

/**
 * Migration: Sinh id cho bản ghi cũ trong DB_TAI_KHOAN,
 * map ngan_hang cũ → bank_code chuẩn VietQR,
 * cập nhật DB_GIAO_DICH.ma_tk_nhan từ ma_tk cũ → id mới.
 */
function apiMigrateTaiKhoan() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("DB_TAI_KHOAN");
  if (!sh) return { ok: false, error: "Không tìm thấy DB_TAI_KHOAN" };

  // Fallback ngân hàng phổ biến phòng khi UrlFetchApp gặp sự cố mạng
  var defaultBanks = {
    "MB": { code: "MB", shortName: "MBBank", name: "Ngân hàng TMCP Quân đội", bin: "970422", logo: "https://api.vietqr.io/img/MB.png" },
    "VCB": { code: "VCB", shortName: "Vietcombank", name: "Ngân hàng TMCP Ngoại thương Việt Nam", bin: "970436", logo: "https://api.vietqr.io/img/VCB.png" },
    "VBA": { code: "VBA", shortName: "Agribank", name: "Ngân hàng Nông nghiệp và Phát triển Nông thôn Việt Nam", bin: "970405", logo: "https://api.vietqr.io/img/VBA.png" },
    "VPB": { code: "VPB", shortName: "VPBank", name: "Ngân hàng TMCP Việt Nam Thịnh Vượng", bin: "970432", logo: "https://api.vietqr.io/img/VPB.png" },
    "TCB": { code: "TCB", shortName: "Techcombank", name: "Ngân hàng TMCP Kỹ thương Việt Nam", bin: "970407", logo: "https://api.vietqr.io/img/TCB.png" },
    "ACB": { code: "ACB", shortName: "ACB", name: "Ngân hàng TMCP Á Châu", bin: "970416", logo: "https://api.vietqr.io/img/ACB.png" },
    "TPB": { code: "TPB", shortName: "TPBank", name: "Ngân hàng TMCP Tiên Phong", bin: "970423", logo: "https://api.vietqr.io/img/TPB.png" },
    "EIB": { code: "EIB", shortName: "Eximbank", name: "Ngân hàng TMCP Xuất Nhập Khẩu Việt Nam", bin: "970431", logo: "https://api.vietqr.io/img/EIB.png" },
    "VIB": { code: "VIB", shortName: "VIB", name: "Ngân hàng TMCP Quốc tế Việt Nam", bin: "970441", logo: "https://api.vietqr.io/img/VIB.png" },
    "SEAB": { code: "SEAB", shortName: "SeABank", name: "Ngân hàng TMCP Đông Nam Á", bin: "970440", logo: "https://api.vietqr.io/img/SEAB.png" },
    "BIDV": { code: "BIDV", shortName: "BIDV", name: "Ngân hàng TMCP Đầu tư và Phát triển Việt Nam", bin: "970418", logo: "https://api.vietqr.io/img/BIDV.png" },
    "ICB": { code: "ICB", shortName: "VietinBank", name: "Ngân hàng TMCP Công thương Việt Nam", bin: "970415", logo: "https://api.vietqr.io/img/ICB.png" }
  };

  // Lấy danh sách ngân hàng VietQR để map
  var banksByCode = {};
  Object.keys(defaultBanks).forEach(function (k) {
    banksByCode[k] = defaultBanks[k];
    banksByCode[defaultBanks[k].shortName.toUpperCase()] = defaultBanks[k];
  });

  try {
    var vqrResult = apiGetVietQrBanks();
    if (vqrResult && vqrResult.ok && vqrResult.banks && vqrResult.banks.length > 0) {
      vqrResult.banks.forEach(function (b) {
        banksByCode[b.code.toUpperCase()] = b;
        banksByCode[b.shortName.toUpperCase()] = b;
      });
    }
  } catch (err) {
    // Dùng defaultBanks
  }

  // Map tên cũ trong DB → code VietQR
  var aliasMap = {
    "MBBANK": "MB", "VIETCOMBANK": "VCB", "AGRIBANK": "VBA",
    "VPBANK": "VPB", "TECHCOMBANK": "TCB", "ACB": "ACB",
    "TPBANK": "TPB", "EXIMBANK": "EIB", "VIB": "VIB",
    "SEABANK": "SEAB", "BIDV": "BIDV", "VIETINBANK": "ICB",
    "SACOMBANK": "STB", "HDBANK": "HDB", "OCEANBANK": "OCB",
    "SCBANK": "SCB", "ABBANK": "ABB", "BACABANK": "BAB",
    "BAOVIETBANK": "BVB", "CBBANK": "CBB", "DONGABANK": "DOB",
    "GPBANK": "GPB", "KIENLONGBANK": "KLB", "NAMABANK": "NAB",
    "NCBBANK": "NVB", "PGBANK": "PGB", "PVCOMBANK": "PVC",
    "SHBANK": "SHB", "VIETABANK": "VAB", "VIETBANK": "VBB",
    "VPBANK2": "VPB", "MSBANK": "MSB", "CAKE": "CAKE",
    "UBANK": "UBANK", "TNEX": "TNEX"
  };

  var lastCol = Math.max(sh.getLastColumn(), 1);
  var lastRow = Math.max(sh.getLastRow(), 1);
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var colIdx = {};
  headers.forEach(function (h, i) { colIdx[String(h).trim().toLowerCase()] = i; });

  // Đảm bảo các cột mới tồn tại
  var newCols = ["id", "ma_tk", "chu_tk", "so_tk", "bank_code", "bank_name", "bank_short_name",
                 "bank_bin", "bank_logo", "thuoc", "trang_thai", "ghi_chu",
                 "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"];
  newCols.forEach(function (col) {
    if (colIdx[col] === undefined) {
      var newIdx = headers.length;
      headers.push(col);
      colIdx[col] = newIdx;
    }
  });

  // Đọc toàn bộ dữ liệu kèm các cột mở rộng
  var allData = [];
  if (lastRow > 1) {
    var rawData = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
    allData = rawData.map(function (row) {
      var newRow = new Array(headers.length).fill("");
      for (var c = 0; c < row.length; c++) newRow[c] = row[c];
      return newRow;
    });
  }

  // Tìm max id hiện tại
  var maxNum = 0;
  for (var i = 0; i < allData.length; i++) {
    var existId = String(allData[i][colIdx["id"]] || "").trim();
    var m = existId.match(/^TK(\d+)$/);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  }

  var oldToNewId = {}; // ma_tk cũ → id mới
  var migrated = 0;
  var now = new Date();

  for (var i = 0; i < allData.length; i++) {
    var existId = String(allData[i][colIdx["id"]] || "").trim();
    var maTk = String(allData[i][colIdx["ma_tk"]] || "").trim();
    var oldNganHang = String(colIdx["ngan_hang"] !== undefined ? allData[i][colIdx["ngan_hang"]] : "").trim().toUpperCase();

    // Sinh id nếu chưa có
    if (!existId) {
      maxNum++;
      existId = "TK" + String(maxNum).padStart(6, "0");
      allData[i][colIdx["id"]] = existId;
    }

    if (maTk) oldToNewId[maTk] = existId;

    // Map ngân hàng cũ → bank_code VietQR
    var existBankCode = String(allData[i][colIdx["bank_code"]] || "").trim();
    if (!existBankCode && oldNganHang) {
      var vqrCode = aliasMap[oldNganHang] || oldNganHang;
      var bankInfo = banksByCode[vqrCode.toUpperCase()] || banksByCode[oldNganHang] || null;
      if (bankInfo) {
        allData[i][colIdx["bank_code"]] = bankInfo.code;
        allData[i][colIdx["bank_name"]] = bankInfo.name;
        allData[i][colIdx["bank_short_name"]] = bankInfo.shortName;
        allData[i][colIdx["bank_bin"]] = bankInfo.bin;
        allData[i][colIdx["bank_logo"]] = bankInfo.logo;
        migrated++;
      }
    }

    // Set trang_thai mặc định
    var existStatus = String(allData[i][colIdx["trang_thai"]] || "").trim();
    if (!existStatus) {
      allData[i][colIdx["trang_thai"]] = "ACTIVE";
    }
  }

  // Ghi lại toàn bộ bảng DB_TAI_KHOAN theo mảng (1 lần gọi setValues)
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (allData.length > 0) {
    sh.getRange(2, 1, allData.length, headers.length).setValues(allData);
  }

  // Cập nhật DB_GIAO_DICH: ma_tk_nhan cũ → id mới
  var gdSh = ss.getSheetByName("DB_GIAO_DICH");
  var gdUpdated = 0;
  if (gdSh && Object.keys(oldToNewId).length > 0 && gdSh.getLastRow() > 1) {
    var gdData = gdSh.getDataRange().getValues();
    var gdHeaders = gdData[0];
    var gdMaTkCol = -1;
    for (var j = 0; j < gdHeaders.length; j++) {
      if (String(gdHeaders[j]).trim().toLowerCase() === "ma_tk_nhan") { gdMaTkCol = j; break; }
    }
    if (gdMaTkCol >= 0) {
      for (var i = 1; i < gdData.length; i++) {
        var oldVal = String(gdData[i][gdMaTkCol] || "").trim();
        if (oldVal && oldToNewId[oldVal] && oldVal !== oldToNewId[oldVal]) {
          gdData[i][gdMaTkCol] = oldToNewId[oldVal];
          gdUpdated++;
        }
      }
      if (gdUpdated > 0) {
        gdSh.getRange(1, 1, gdData.length, gdHeaders.length).setValues(gdData);
      }
    }
  }

  // Cập nhật DB_THONG_TIN_DN.ma_tk_mac_dinh
  var dnSh = ss.getSheetByName("DB_THONG_TIN_DN");
  var dnUpdated = 0;
  if (dnSh && dnSh.getLastRow() > 1) {
    var dnData = dnSh.getDataRange().getValues();
    var dnHeaders = dnData[0];
    var dnMaTkCol = -1;
    for (var j = 0; j < dnHeaders.length; j++) {
      if (String(dnHeaders[j]).trim().toLowerCase() === "ma_tk_mac_dinh") { dnMaTkCol = j; break; }
    }
    if (dnMaTkCol >= 0) {
      for (var i = 1; i < dnData.length; i++) {
        var oldVal = String(dnData[i][dnMaTkCol] || "").trim();
        if (oldVal && oldToNewId[oldVal]) {
          dnData[i][dnMaTkCol] = oldToNewId[oldVal];
          dnUpdated++;
        }
      }
      if (dnUpdated > 0) {
        dnSh.getRange(1, 1, dnData.length, dnHeaders.length).setValues(dnData);
      }
    }
  }

  bumpVer_("DB_TAI_KHOAN");
  if (gdUpdated > 0) bumpVer_("DB_GIAO_DICH");

  return {
    ok: true,
    tkMigrated: migrated,
    gdUpdated: gdUpdated,
    dnUpdated: dnUpdated,
    mapping: oldToNewId,
    message: "Migration hoàn tất! " + migrated + " tài khoản đã map thông tin VietQR, " + gdUpdated + " giao dịch đã cập nhật ma_tk_nhan."
  };
}

function apiGetGroups(params) {
  params = params || {};
  var groups = getSheetObjects_("DB_NHOM_KH") || [];
  var customers = getCustomerIndex_() || [];
  var totalMembers = 0, totalFee = 0;
  var out = groups.map(function (g) {
    var gid = String(g.id || "");
    var members = customers.filter(function (c) {
      return String(c.nhom_id || "") === gid;
    });
    var tongPhi = members.reduce(function (sum, c) {
      var p = c.phi_hien_hanh ? Number(c.phi_hien_hanh.so_tien || 0) : 0;
      return sum + p;
    }, 0);
    totalMembers += members.length;
    totalFee += tongPhi;
    return {
      id: gid,
      ma_nhom: String(g.ma_nhom || ""),
      ten_nhom: String(g.ten_nhom || ""),
      nguoi_quan_ly: String(g.nguoi_quan_ly || ""),
      sdt: String(g.sdt || ""),
      email: String(g.email || ""),
      ghi_chu: String(g.ghi_chu || ""),
      so_thanh_vien: members.length,
      tong_phi: tongPhi,
      members: members.map(function (m) {
        return {
          id: m.id,
          ma_kh: m.ma_kh,
          ten_kh: m.ten_kh,
          mst: m.mst,
          so_tien: m.phi_hien_hanh ? Number(m.phi_hien_hanh.so_tien || 0) : 0,
          loai_phi: m.phi_hien_hanh ? m.phi_hien_hanh.loai_phi : "THANG"
        };
      })
    };
  });
  return {
    items: out,
    stats: {
      total_groups: out.length,
      total_members: totalMembers,
      total_fee: totalFee
    }
  };
}

function apiSaveGroup(p) {
  p = p || {};
  var id = String(p.id || "").trim();
  var maNhom = String(p.ma_nhom || "").trim().toUpperCase();
  var tenNhom = String(p.ten_nhom || "").trim();
  if (!tenNhom) return { error: "Vui lòng nhập tên nhóm công ty" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var t = readTable_("DB_NHOM_KH");
    var def = TABLES_.DB_NHOM_KH;

    if (maNhom) {
      var cMa = colOf_(t, "ma_nhom");
      var cId = colOf_(t, "id");
      var dup = t.values.some(function (r) {
        if (id && String(r[cId]) === id) return false;
        return String(r[cMa]).trim().toUpperCase() === maNhom;
      });
      if (dup) return { error: "Mã nhóm '" + maNhom + "' đã tồn tại" };
    }

    var recordId = id;
    if (id) {
      var idx = findRowIdx_(t, "id", id);
      if (idx < 0) return { error: "Không tìm thấy nhóm " + id };
      var row = t.values[idx].slice();
      if (maNhom) setCol_(t, row, "ma_nhom", maNhom);
      setCol_(t, row, "ten_nhom", tenNhom);
      setCol_(t, row, "nguoi_quan_ly", String(p.nguoi_quan_ly || ""));
      setCol_(t, row, "sdt", String(p.sdt || ""));
      setCol_(t, row, "email", String(p.email || ""));
      setCol_(t, row, "ghi_chu", String(p.ghi_chu || ""));
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", email);
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    } else {
      recordId = nextId_(t, def);
      if (!maNhom) maNhom = recordId.replace("GR-", "NHOM");
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", recordId);
      setCol_(t, newRow, "ma_nhom", maNhom);
      setCol_(t, newRow, "ten_nhom", tenNhom);
      setCol_(t, newRow, "nguoi_quan_ly", String(p.nguoi_quan_ly || ""));
      setCol_(t, newRow, "sdt", String(p.sdt || ""));
      setCol_(t, newRow, "email", String(p.email || ""));
      setCol_(t, newRow, "ghi_chu", String(p.ghi_chu || ""));
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", email);
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", email);
      setCol_(t, newRow, "da_xoa", false);
      t.sh.appendRow(newRow);
    }
    bumpVer_("DB_NHOM_KH");

    var addMembers = Array.isArray(p.add_members) ? p.add_members : [];
    var removeMembers = Array.isArray(p.remove_members) ? p.remove_members : [];
    if (addMembers.length > 0 || removeMembers.length > 0) {
      var tKH = readTable_("DB_KHACH_HANG");
      var cNhomKH = colOf_(tKH, "nhom_id");
      var cMaKH = colOf_(tKH, "ma_kh");
      var cIdKH = colOf_(tKH, "id");
      var dirtyKH = false;

      if (cNhomKH >= 0) {
        for (var k = 0; k < tKH.values.length; k++) {
          var rk = tKH.values[k];
          var makh = String(rk[cMaKH] || "");
          var idkh = String(rk[cIdKH] || "");

          if (addMembers.indexOf(makh) >= 0 || addMembers.indexOf(idkh) >= 0) {
            var updatedRow = rk.slice();
            updatedRow[cNhomKH] = recordId;
            setCol_(tKH, updatedRow, "sua_luc", now);
            setCol_(tKH, updatedRow, "sua_boi", email);
            tKH.sh.getRange(k + 2, 1, 1, tKH.head.length).setValues([updatedRow]);
            dirtyKH = true;
          } else if (removeMembers.indexOf(makh) >= 0 || removeMembers.indexOf(idkh) >= 0) {
            var updatedRow2 = rk.slice();
            updatedRow2[cNhomKH] = "";
            setCol_(tKH, updatedRow2, "sua_luc", now);
            setCol_(tKH, updatedRow2, "sua_boi", email);
            tKH.sh.getRange(k + 2, 1, 1, tKH.head.length).setValues([updatedRow2]);
            dirtyKH = true;
          }
        }
      }
      if (dirtyKH) bumpVer_("DB_KHACH_HANG");
    }

    return { ok: true, id: recordId, message: (id ? "Đã cập nhật" : "Đã tạo") + " nhóm công ty thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteGroup(p) {
  p = p || {};
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã định danh nhóm" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var t = readTable_("DB_NHOM_KH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy nhóm " + id };

    var row = t.values[idx].slice();
    setCol_(t, row, "da_xoa", true);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHOM_KH");

    try {
      var tKH = readTable_("DB_KHACH_HANG");
      var cNhomKH = colOf_(tKH, "nhom_id");
      if (cNhomKH >= 0) {
        var dirtyKH = false;
        for (var k = 0; k < tKH.values.length; k++) {
          if (String(tKH.values[k][cNhomKH]) === id) {
            var updatedRow = tKH.values[k].slice();
            updatedRow[cNhomKH] = "";
            setCol_(tKH, updatedRow, "sua_luc", now);
            setCol_(tKH, updatedRow, "sua_boi", email);
            tKH.sh.getRange(k + 2, 1, 1, tKH.head.length).setValues([updatedRow]);
            dirtyKH = true;
          }
        }
        if (dirtyKH) bumpVer_("DB_KHACH_HANG");
      }
    } catch (eKH) {
      console.warn("apiDeleteGroup clear kh nhom_id:", eKH);
    }

    return { ok: true, message: "Đã xóa nhóm công ty thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiAssignCustomerGroup(p) {
  p = p || {};
  var maKH = String(p.ma_kh || "").trim();
  var nhomId = String(p.nhom_id || "").trim();
  if (!maKH) return { error: "Thiếu mã khách hàng" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var tKH = readTable_("DB_KHACH_HANG");
    var cNhomKH = colOf_(tKH, "nhom_id");
    if (cNhomKH < 0) return { error: "Thiếu cột nhom_id trong DB_KHACH_HANG" };

    var idx = findRowIdx_(tKH, "ma_kh", maKH);
    if (idx < 0) idx = findRowIdx_(tKH, "id", maKH);
    if (idx < 0) return { error: "Không tìm thấy khách hàng " + maKH };

    var row = tKH.values[idx].slice();
    row[cNhomKH] = nhomId;
    setCol_(tKH, row, "sua_luc", now);
    setCol_(tKH, row, "sua_boi", email);
    tKH.sh.getRange(idx + 2, 1, 1, tKH.head.length).setValues([row]);
    bumpVer_("DB_KHACH_HANG");

    return { ok: true, message: "Đã cập nhật nhóm cho khách hàng " + maKH };
  } finally {
    lock.releaseLock();
  }
}

function apiGetDebt(params) {
  params = params || {};
  var maKH = String(params.ma_kh || "").trim();
  var nhomId = String(params.nhom_id || "").trim();

  if (nhomId) {
    var group = (getSheetObjects_("DB_NHOM_KH") || []).filter(function (g) {
      return String(g.id) === nhomId || String(g.ma_nhom) === nhomId;
    })[0];
    var allCustomers = getCustomerIndex_() || [];
    var members = allCustomers.filter(function (k) {
      return String(k.nhom_id) === (group ? String(group.id) : nhomId);
    });
    var memberIds = members.map(function (m) { return String(m.id); });
    var memberMas = members.map(function (m) { return String(m.ma_kh); });
    var custMap = {};
    members.forEach(function (m) {
      custMap[m.ma_kh] = m;
      if (m.id) custMap[m.id] = m;
    });

    var allGds = getSheetObjects_("DB_GIAO_DICH") || [];
    var gd = allGds.filter(function (r) {
      if (r.nhom_id && String(r.nhom_id) === (group ? String(group.id) : nhomId)) return true;
      if (r.kh_id && memberIds.indexOf(String(r.kh_id)) >= 0) return true;
      if (r.ma_kh && memberMas.indexOf(String(r.ma_kh)) >= 0) return true;
      return false;
    });

    gd.sort(function (a, b) { return (parseDmy_(a.ngay) || 0) - (parseDmy_(b.ngay) || 0); });

    var run = 0, no = 0, co = 0;
    var perCust = {};
    members.forEach(function (m) {
      perCust[m.ma_kh] = { ma_kh: m.ma_kh, ten_kh: m.ten_kh, dau_ky: 0, no: 0, co: 0, cuoi_ky: 0 };
    });

    var rows = gd.map(function (r) {
      var amt = Number(r.so_tien) || 0;
      var isNo = String(r.loai_gd) === "PHAT_SINH";
      if (isNo) { no += amt; run += amt; } else { co += amt; run -= amt; }

      var rMa = String(r.ma_kh || "");
      if (!perCust[rMa] && r.kh_id && custMap[r.kh_id]) {
        rMa = custMap[r.kh_id].ma_kh;
      }
      if (perCust[rMa]) {
        if (isNo) { perCust[rMa].no += amt; perCust[rMa].cuoi_ky += amt; }
        else { perCust[rMa].co += amt; perCust[rMa].cuoi_ky -= amt; }
      }

      var cInfo = custMap[r.ma_kh] || (r.kh_id && custMap[r.kh_id]) || null;
      return {
        ngay: String(r.ngay || ""),
        ma_kh: rMa,
        ten_kh: cInfo ? cInfo.ten_kh : "",
        chung_tu: String(r.ky_hieu || "") + String(r.so_hd || ""),
        dien_giai: String(r.noi_dung || ""),
        no: isNo ? amt : null,
        co: isNo ? null : amt,
        so_du: run
      };
    });

    var byCustomer = Object.keys(perCust).map(function (k) { return perCust[k]; });

    return {
      is_group: true,
      nhom_id: group ? group.id : nhomId,
      ma_nhom: group ? group.ma_nhom : "",
      ten_nhom: group ? group.ten_nhom : "Nhóm công ty",
      nguoi_quan_ly: group ? group.nguoi_quan_ly : "",
      sdt: group ? group.sdt : "",
      dau_ky: 0,
      phat_sinh_no: no,
      phat_sinh_co: co,
      cuoi_ky: run,
      by_customer: byCustomer,
      rows: rows
    };
  }

  var kh = getSheetObjects_("DB_KHACH_HANG", true).filter(function (k) {
    return String(k.ma_kh) === maKH || String(k.id) === maKH;
  })[0];
  var khId = kh ? String(kh.id || "") : "";
  var gd = getSheetObjects_("DB_GIAO_DICH").filter(function (r) {
    if (maKH && String(r.ma_kh) === maKH) return true;
    if (khId && String(r.kh_id) === khId) return true;
    return false;
  });
  gd.sort(function (a, b) { return (parseDmy_(a.ngay) || 0) - (parseDmy_(b.ngay) || 0); });
  var run = 0, no = 0, co = 0;
  var rows = gd.map(function (r) {
    var amt = Number(r.so_tien) || 0;
    var isNo = String(r.loai_gd) === "PHAT_SINH";
    if (isNo) { no += amt; run += amt; } else { co += amt; run -= amt; }
    return {
      ngay: String(r.ngay || ""),
      ma_kh: kh ? kh.ma_kh : maKH,
      ten_kh: kh ? kh.ten_kh : "",
      chung_tu: String(r.ky_hieu || "") + String(r.so_hd || ""),
      dien_giai: String(r.noi_dung || ""),
      no: isNo ? amt : null,
      co: isNo ? null : amt,
      so_du: run
    };
  });
  return {
    is_group: false,
    ma_kh: kh ? kh.ma_kh : maKH,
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
    var headGD = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    var newRowGD = new Array(headGD.length).fill("");
    var setGD = function (colName, val) {
      var cIdx = headGD.indexOf(normKey_(colName));
      if (cIdx >= 0) newRowGD[cIdx] = val;
    };
    setGD("id", id);
    setGD("ngay", ngay);
    setGD("loai_gd", "PHAT_SINH");
    setGD("ma_kh", maKH);
    if (khach.id) setGD("kh_id", khach.id);
    setGD("ky_hieu", kyHieu);
    setGD("so_hd", soHD);
    setGD("noi_dung", "Biểu phí số " + kyHieu + soHD);
    setGD("so_tien", tien);
    setGD("hang_muc", "KE_TOAN");
    setGD("nguoi_nhap", email);
    setGD("ngay_nhap", now);
    setGD("tao_luc", now);
    setGD("tao_boi", email);
    setGD("sua_luc", now);
    setGD("sua_boi", email);
    setGD("da_xoa", false);
    sh.appendRow(newRowGD);
    bumpVer_("DB_GIAO_DICH"); // chỉ làm mới cache DB_GIAO_DICH sau khi ghi, không làm mất cache DB_KHACH_HANG
  } finally {
    lock.releaseLock();
  }
  return { ok: true, message: "Đã ghi biểu phí " + kyHieu + soHD + " vào DB_GIAO_DICH" };
}

/** Lấy thông tin công ty bán hàng từ DB_THONG_TIN_DN */
function apiGetCompanyProfile() {
  ensureDatabaseSchema_();
  var list = getSheetObjects_("DB_THONG_TIN_DN") || [];
  if (list.length > 0) return { ok: true, data: list[0] };
  return {
    ok: true,
    data: {
      id: "DN1",
      ten_cong_ty: "CÔNG TY TNHH MTV GIA VĨ",
      mst: "3604028282",
      dia_chi: "Số 12, tổ 19, khu phố 2, Phường Trảng Dài, Thành phố Đồng Nai, Việt Nam",
      sdt: "0900000000",
      email: "ketoan@giavi.vn",
      website: "https://giavi.vn",
      logo_url: "",
      ky_hieu_mac_dinh: "1C26TGV",
      ma_tk_mac_dinh: "",
      ghi_chu: ""
    }
  };
}

/** Lưu/Cập nhật thông tin công ty bán hàng */
function apiSaveCompanyProfile(p) {
  p = p || {};
  var data = p.data || p;
  ensureDatabaseSchema_();
  var ss = getSs_();
  var sh = ss.getSheetByName("DB_THONG_TIN_DN");
  if (!sh) return { error: "Không tìm thấy bảng DB_THONG_TIN_DN" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var lastRow = sh.getLastRow();
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    var rowData = new Array(head.length).fill("");
    var setCell = function (key, val) {
      var idx = head.indexOf(normKey_(key));
      if (idx >= 0) rowData[idx] = val != null ? val : "";
    };

    setCell("id", data.id || "DN1");
    setCell("ten_cong_ty", data.ten_cong_ty || "");
    setCell("mst", data.mst ? ("'" + String(data.mst).replace(/^'/, "")) : "");
    setCell("dia_chi", data.dia_chi || "");
    setCell("sdt", data.sdt ? ("'" + String(data.sdt).replace(/^'/, "")) : "");
    setCell("email", data.email || "");
    setCell("website", data.website || "");
    setCell("logo_url", data.logo_url || "");
    setCell("ky_hieu_mac_dinh", data.ky_hieu_mac_dinh || "1C26TGV");
    setCell("ma_tk_mac_dinh", data.ma_tk_mac_dinh || "");
    setCell("ghi_chu", data.ghi_chu || "");
    setCell("sua_luc", now);
    setCell("sua_boi", email);

    if (lastRow >= 2) {
      sh.getRange(2, 1, 1, head.length).setValues([rowData]);
    } else {
      sh.appendRow(rowData);
    }
    bumpVer_("DB_THONG_TIN_DN");
    return { ok: true, message: "Đã cập nhật thông tin công ty thành công", data: data };
  } finally {
    lock.releaseLock();
  }
}

/** Tự động sinh số biểu phí kế tiếp theo ký hiệu và năm hiện tại */
function apiGetNextInvoiceNumber(p) {
  p = p || {};
  var year2 = new Date().getFullYear().toString().slice(-2);
  var defaultKyHieu = "AC" + year2;
  var kyHieu = String(p.kyHieu || defaultKyHieu).trim().toUpperCase();
  var currentYear = new Date().getFullYear();
  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var maxNum = 0;
  allGd.forEach(function (r) {
    if (r.da_xoa) return;
    // Reset theo năm: chỉ xét các giao dịch cùng năm hiện tại
    var recYear = r.ngay ? new Date(r.ngay).getFullYear() : 0;
    if (recYear && recYear !== currentYear) return;
    var rKyHieu = String(r.ky_hieu || "").trim().toUpperCase();
    if (rKyHieu === kyHieu || !rKyHieu) {
      var s = String(r.so_hd || "").trim();
      var m = s.match(/(\d+)/);
      if (m) {
        var num = parseInt(m[1], 10);
        if (num > maxNum) maxNum = num;
      }
    }
  });
  var nextNum = maxNum + 1;
  var nextStr = ("000000" + nextNum).slice(-6);
  return { ok: true, nextNumber: nextStr, kyHieu: kyHieu, nam: currentYear };
}

/** Lưu biểu phí chi tiết kiểu MISA tích hợp VietQR và thuế */
function apiSaveDetailedInvoice(p) {
  p = p || {};
  var maKH = String(p.ma_kh || "").trim();
  var soHD = String(p.so_hd || "").trim();
  var year2b = new Date().getFullYear().toString().slice(-2);
  var kyHieu = String(p.ky_hieu || ("AC" + year2b)).trim();
  var tongTien = Number(p.so_tien) || 0;
  var items = Array.isArray(p.items) ? p.items : [];

  if (!maKH) return { error: "Vui lòng chọn khách hàng" };
  if (!soHD) return { error: "Vui lòng nhập số biểu phí" };
  if (tongTien <= 0) return { error: "Tổng tiền biểu phí phải lớn hơn 0" };

  var ngay = p.ngay ? new Date(p.ngay + (p.ngay.indexOf("T") === -1 ? "T00:00:00" : "")) : new Date();
  if (isNaN(ngay.getTime())) ngay = new Date();

  var ss = getSs_();
  var sh = ss.getSheetByName("DB_GIAO_DICH");
  if (!sh) return { error: "Không tìm thấy bảng DB_GIAO_DICH" };

  var khach = (getSheetObjects_("DB_KHACH_HANG") || []).filter(function (k) {
    return String(k.ma_kh) === maKH || String(k.id) === String(p.kh_id);
  })[0];
  if (!khach) return { error: "Khách hàng không tồn tại" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    // 1. Kiểm tra trùng số biểu phí
    var trung = (getSheetObjects_("DB_GIAO_DICH") || []).some(function (r) {
      return !r.da_xoa && String(r.loai_gd) === "PHAT_SINH" &&
             String(r.so_hd).trim().toUpperCase() === soHD.toUpperCase() &&
             String(r.ky_hieu).trim().toUpperCase() === kyHieu.toUpperCase();
    });
    if (trung) return { error: "Số biểu phí " + kyHieu + " " + soHD + " đã tồn tại!" };

    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var idPhátSinh = "GD-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");

    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    var newRow = new Array(head.length).fill("");
    var setCol = function (rowArr, colName, val) {
      var idx = head.indexOf(normKey_(colName));
      if (idx >= 0) rowArr[idx] = val != null ? val : "";
    };

    setCol(newRow, "id", idPhátSinh);
    setCol(newRow, "ngay", ngay);
    setCol(newRow, "loai_gd", "PHAT_SINH");
    setCol(newRow, "ma_kh", maKH);
    if (khach.id) setCol(newRow, "kh_id", khach.id);
    if (khach.nhom_id) setCol(newRow, "nhom_id", khach.nhom_id);
    setCol(newRow, "ky_hieu", kyHieu);
    setCol(newRow, "so_hd", soHD);
    setCol(newRow, "noi_dung", p.noi_dung || ("Biểu phí dịch vụ số " + kyHieu + " " + soHD));
    setCol(newRow, "so_tien", tongTien);
    setCol(newRow, "hang_muc", "KE_TOAN");
    setCol(newRow, "thue_suat", p.thue_suat || "");
    setCol(newRow, "tien_thue", Number(p.tien_thue) || 0);
    setCol(newRow, "tong_tien_chua_thue", Number(p.tong_tien_chua_thue) || (tongTien - (Number(p.tien_thue) || 0)));
    setCol(newRow, "chi_tiet_dich_vu", JSON.stringify(items));
    setCol(newRow, "ma_tk_nhan", p.ma_tk_nhan || "");
    setCol(newRow, "hinh_thuc_tt", p.hinh_thuc_tt || "TM/CK");
    setCol(newRow, "trang_thai_tt", p.da_thanh_toan ? "DA_THU_DU" : "CHUA_THU");
    setCol(newRow, "nguoi_nhap", email);
    setCol(newRow, "ngay_nhap", now);
    setCol(newRow, "tao_luc", now);
    setCol(newRow, "tao_boi", email);
    setCol(newRow, "sua_luc", now);
    setCol(newRow, "sua_boi", email);
    setCol(newRow, "da_xoa", false);

    sh.appendRow(newRow);

    // 2. Nếu tích chọn "Đã thanh toán" -> tự động tạo thêm 1 dòng phiếu thu (loai_gd === 'THU')
    if (p.da_thanh_toan) {
      Utilities.sleep(100);
      var idThu = "GD-" + Utilities.formatDate(new Date(), TZ_, "yyyyMMddHHmmss") + "T";
      var newRowThu = new Array(head.length).fill("");
      setCol(newRowThu, "id", idThu);
      setCol(newRowThu, "ngay", ngay);
      setCol(newRowThu, "loai_gd", "THU");
      setCol(newRowThu, "ma_kh", maKH);
      if (khach.id) setCol(newRowThu, "kh_id", khach.id);
      if (khach.nhom_id) setCol(newRowThu, "nhom_id", khach.nhom_id);
      setCol(newRowThu, "ky_hieu", kyHieu);
      setCol(newRowThu, "so_hd", soHD);
      setCol(newRowThu, "noi_dung", "Thu tiền biểu phí " + kyHieu + " " + soHD + " (Thanh toán ngay khi lập)");
      setCol(newRowThu, "so_tien", tongTien);
      setCol(newRowThu, "hang_muc", "KE_TOAN");
      setCol(newRowThu, "ma_tk_nhan", p.ma_tk_nhan || "");
      setCol(newRowThu, "hinh_thuc_tt", p.hinh_thuc_tt || "TM/CK");
      setCol(newRowThu, "nguoi_nhap", email);
      setCol(newRowThu, "ngay_nhap", now);
      setCol(newRowThu, "tao_luc", now);
      setCol(newRowThu, "tao_boi", email);
      setCol(newRowThu, "sua_luc", now);
      setCol(newRowThu, "sua_boi", email);
      setCol(newRowThu, "da_xoa", false);

      sh.appendRow(newRowThu);
    }

    bumpVer_("DB_GIAO_DICH");
    return { ok: true, id: idPhátSinh, so_hd: soHD, ky_hieu: kyHieu, message: "Đã tạo biểu phí " + kyHieu + " " + soHD + " thành công!" };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveGroupInvoice(p) {
  p = p || {};
  var nhomId = String(p.nhom_id || "").trim();
  var kyHieu = String(p.kyHieu || "BP-").trim();
  var soHD = String(p.soHD || "").trim();
  var items = Array.isArray(p.items) ? p.items : [];
  if (!nhomId) return { error: "Chưa chọn nhóm công ty" };
  if (!soHD) return { error: "Chưa nhập số hóa đơn/biểu phí" };
  if (items.length === 0) return { error: "Không có khách hàng nào được chọn" };

  var ngay = p.ngay ? new Date(p.ngay + "T00:00:00") : new Date();
  if (isNaN(ngay)) return { error: "Ngày không hợp lệ" };

  var sh = getSs_().getSheetByName("DB_GIAO_DICH");
  if (!sh) return { error: "Thiếu tab DB_GIAO_DICH" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var trung = getSheetObjects_("DB_GIAO_DICH").some(function (r) {
      return String(r.loai_gd) === "PHAT_SINH" && String(r.so_hd) === soHD && String(r.ky_hieu) === kyHieu;
    });
    if (trung) return { error: "Số biểu phí " + kyHieu + soHD + " đã tồn tại" };

    var customers = getCustomerIndex_() || [];
    var custMap = {};
    customers.forEach(function (c) {
      custMap[c.ma_kh] = c;
      if (c.id) custMap[c.id] = c;
    });

    var group = (getSheetObjects_("DB_NHOM_KH") || []).filter(function (g) {
      return String(g.id) === nhomId;
    })[0];

    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var timeBase = Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    var headGD = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });

    var rowsToAppend = [];
    var tongTien = 0;

    for (var i = 0; i < items.length; i++) {
      var it = items[i];
      var amt = Number(it.so_tien) || 0;
      if (amt <= 0) continue;
      tongTien += amt;

      var cInfo = custMap[it.ma_kh] || {};
      var newRowGD = new Array(headGD.length).fill("");
      var setGD = function (colName, val) {
        var cIdx = headGD.indexOf(normKey_(colName));
        if (cIdx >= 0) newRowGD[cIdx] = val;
      };

      setGD("id", "GD-" + timeBase + "-" + (i + 1));
      setGD("ngay", ngay);
      setGD("loai_gd", "PHAT_SINH");
      setGD("nhom_id", nhomId);
      setGD("ma_kh", it.ma_kh);
      if (cInfo.id) setGD("kh_id", cInfo.id);
      setGD("ky_hieu", kyHieu);
      setGD("so_hd", soHD);
      setGD("noi_dung", it.noi_dung || ("Biểu phí " + kyHieu + soHD + " - " + (cInfo.ten_kh || it.ma_kh)));
      setGD("so_tien", amt);
      setGD("hang_muc", "KE_TOAN");
      setGD("nguoi_nhap", email);
      setGD("ngay_nhap", now);
      setGD("tao_luc", now);
      setGD("tao_boi", email);
      setGD("sua_luc", now);
      setGD("sua_boi", email);
      setGD("da_xoa", false);

      rowsToAppend.push(newRowGD);
    }

    if (rowsToAppend.length === 0) return { error: "Không có dòng phí nào hợp lệ (> 0đ)" };

    sh.getRange(sh.getLastRow() + 1, 1, rowsToAppend.length, headGD.length).setValues(rowsToAppend);
    bumpVer_("DB_GIAO_DICH");
  } finally {
    lock.releaseLock();
  }
  return {
    ok: true,
    count: rowsToAppend.length,
    tongTien: tongTien,
    message: "Đã tạo biểu phí nhóm thành công cho " + rowsToAppend.length + " khách hàng. Tổng tiền: " + tongTien.toLocaleString("vi-VN") + " đ"
  };
}

/**
 * Upload chứng từ thanh toán (UNC / Biên lai) lên Google Drive
 * Lưu vào thư mục AccountingCenter_ChungTu bên trong thư mục chỉ định: 1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq
 */
function apiUploadPaymentProof(payload) {
  payload = payload || {};
  var base64Data = String(payload.base64 || "");
  var fileName = String(payload.fileName || ("UNC_" + Utilities.formatDate(new Date(), TZ_, "yyyyMMdd_HHmmss") + ".png"));
  var mimeType = String(payload.mimeType || "image/png");
  if (!base64Data) return { error: "Không có dữ liệu tệp chứng từ" };

  try {
    var parentFolderId = "1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq";
    var folderName = "AccountingCenter_ChungTu";
    var parentFolder;
    try {
      parentFolder = DriveApp.getFolderById(parentFolderId);
    } catch (eParent) {
      console.warn("Không mở được parent folder, fallback sang Root:", eParent);
      parentFolder = DriveApp.getRootFolder();
    }

    var subFolders = parentFolder.getFoldersByName(folderName);
    var folder = subFolders.hasNext() ? subFolders.next() : parentFolder.createFolder(folderName);

    var rawBase64 = base64Data.indexOf(",") >= 0 ? base64Data.split(",")[1] : base64Data;
    var decoded = Utilities.base64Decode(rawBase64);
    var blob = Utilities.newBlob(decoded, mimeType, fileName);
    var file = folder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (eShare) {
      // Tiếp tục nếu chính sách tổ chức giới hạn chia sẻ link
    }

    return {
      ok: true,
      url: file.getUrl(),
      id: file.getId(),
      name: file.getName()
    };
  } catch (err) {
    return { error: "Lỗi upload chứng từ lên Google Drive: " + err.message };
  }
}

/**
 * Ghi nhận thu tiền tạm ứng / đặt cọc trước khi tạo biểu phí
 */
function apiSaveAdvancePayment(p) {
  p = p || {};
  var maKH = String(p.ma_kh || "").trim();
  var soTien = Number(p.so_tien) || 0;
  if (!maKH) return { error: "Vui lòng chọn khách hàng" };
  if (soTien <= 0) return { error: "Số tiền tạm ứng phải lớn hơn 0" };

  var ngayThu = p.ngay_thu ? new Date(p.ngay_thu + (p.ngay_thu.indexOf("T") === -1 ? "T00:00:00" : "")) : new Date();
  if (isNaN(ngayThu.getTime())) return { error: "Ngày thu tiền không hợp lệ" };

  var maTkNhan = String(p.ma_tk_nhan || "").trim();
  var linkUnc = String(p.link_unc || "").trim();
  var noiDung = String(p.noi_dung || "").trim() || "Thu tiền tạm ứng / đặt cọc phí dịch vụ";
  var ghiChu = String(p.ghi_chu || "").trim();

  var khach = (getSheetObjects_("DB_KHACH_HANG") || []).filter(function (k) {
    return String(k.ma_kh) === maKH || String(k.id) === maKH;
  })[0];

  var sh = getSs_().getSheetByName("DB_GIAO_DICH");
  if (!sh) return { error: "Thiếu tab DB_GIAO_DICH" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };

  try {
    var headGD = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var gdId = "GD-TU-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    var row = new Array(headGD.length).fill("");
    var setGD = function (colName, val) {
      var cIdx = headGD.indexOf(normKey_(colName));
      if (cIdx >= 0) row[cIdx] = val;
    };

    setGD("id", gdId);
    setGD("ngay", ngayThu);
    setGD("loai_gd", "THU");
    setGD("ma_kh", khach ? khach.ma_kh : maKH);
    if (khach && khach.id) setGD("kh_id", khach.id);
    if (khach && khach.nhom_id) setGD("nhom_id", khach.nhom_id);
    setGD("ky_hieu", "");
    setGD("so_hd", "TAM_UNG");
    setGD("noi_dung", noiDung);
    setGD("so_tien", soTien);
    setGD("hang_muc", "KE_TOAN");
    setGD("ma_tk_nhan", maTkNhan);
    setGD("link_unc", linkUnc);
    setGD("ghi_chu", (ghiChu ? ghiChu + " | " : "") + "Tạm ứng trước khi lập biểu phí");
    setGD("nguoi_nhap", email);
    setGD("ngay_nhap", now);
    setGD("tao_luc", now);
    setGD("tao_boi", email);
    setGD("sua_luc", now);
    setGD("sua_boi", email);
    setGD("da_xoa", false);

    sh.appendRow(row);
    bumpVer_("DB_GIAO_DICH");

    return {
      ok: true,
      id: gdId,
      message: "Đã ghi nhận thu tiền tạm ứng " + soTien.toLocaleString("vi-VN") + " đ thành công cho khách hàng " + (khach ? khach.ten_kh : maKH)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Ghi nhận thu tiền cho một hoặc nhiều hóa đơn biểu phí
 * Tạo các bản ghi loai_gd = 'THU' trong DB_GIAO_DICH
 */
function apiSavePaymentCollection(p) {
  p = p || {};
  var items = Array.isArray(p.items) ? p.items : [];
  if (!items.length) return { error: "Chưa chọn hóa đơn cần thu tiền" };

  var ngayThu = p.ngay_thu ? new Date(p.ngay_thu + (p.ngay_thu.indexOf("T") === -1 ? "T00:00:00" : "")) : new Date();
  if (isNaN(ngayThu.getTime())) return { error: "Ngày thu tiền không hợp lệ" };

  var maTkNhan = String(p.ma_tk_nhan || "").trim();
  var linkUnc = String(p.link_unc || "").trim();
  var noiDungChung = String(p.noi_dung || "").trim();
  var ghiChu = String(p.ghi_chu || "").trim();

  var sh = getSs_().getSheetByName("DB_GIAO_DICH");
  if (!sh) return { error: "Thiếu tab DB_GIAO_DICH" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };

  try {
    var headGD = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    var batchId = "PT-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    var rowsToAppend = [];
    var totalCollected = 0;

    for (var i = 0; i < items.length; i++) {
      var item = items[i];
      var soTien = Number(item.so_tien) || 0;
      if (soTien <= 0) continue;

      var gdId = "GD-THU-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss") + "-" + (i + 1);
      var row = new Array(headGD.length).fill("");
      var setGD = function (colName, val) {
        var cIdx = headGD.indexOf(normKey_(colName));
        if (cIdx >= 0) row[cIdx] = val;
      };

      var sHd = String(item.so_hd || "").trim();
      var kHieu = String(item.ky_hieu || "").trim();
      var itemDesc = String(item.noi_dung || "").trim();
      var suffix = sHd ? " (BP " + (kHieu ? kHieu + "-" : "") + sHd + ")" : "";
      var noiDung = itemDesc || (noiDungChung ? (noiDungChung + suffix) : ("Thu tiền biểu phí " + (kHieu ? kHieu + "-" : "") + sHd));

      setGD("id", gdId);
      setGD("ngay", ngayThu);
      setGD("loai_gd", "THU");
      setGD("ma_kh", item.ma_kh || "");
      if (item.kh_id) setGD("kh_id", item.kh_id);
      if (item.nhom_id) setGD("nhom_id", item.nhom_id);
      setGD("ky_hieu", kHieu);
      setGD("so_hd", sHd);
      setGD("noi_dung", noiDung);
      setGD("so_tien", soTien);
      setGD("hang_muc", item.hang_muc || "KE_TOAN");
      setGD("ma_tk_nhan", maTkNhan);
      setGD("link_unc", linkUnc);
      var noteText = (ghiChu ? ghiChu + " | " : "") + "Mã phiếu: " + batchId;
      setGD("ghi_chu", noteText);
      setGD("nguoi_nhap", email);
      setGD("ngay_nhap", now);
      setGD("tao_luc", now);
      setGD("tao_boi", email);
      setGD("sua_luc", now);
      setGD("sua_boi", email);
      setGD("da_xoa", false);

      rowsToAppend.push(row);
      totalCollected += soTien;
    }

    if (!rowsToAppend.length) {
      return { error: "Không có số tiền hợp lệ để ghi nhận thu tiền" };
    }

    sh.getRange(sh.getLastRow() + 1, 1, rowsToAppend.length, headGD.length).setValues(rowsToAppend);
    bumpVer_("DB_GIAO_DICH");

    return {
      ok: true,
      batchId: batchId,
      count: rowsToAppend.length,
      totalCollected: totalCollected,
      message: "Đã ghi nhận thu tiền thành công cho " + rowsToAppend.length + " hóa đơn. Tổng thu: " + totalCollected.toLocaleString("vi-VN") + " đ"
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lấy lịch sử các đợt thu tiền của một biểu phí / hóa đơn
 */
function apiGetInvoicePayments(params) {
  params = params || {};
  var kyHieu = String(params.ky_hieu || "").trim();
  var soHd = String(params.so_hd || "").trim();
  if (!soHd && !kyHieu) return { ok: true, items: [] };

  var allTk = getSheetObjects_("DB_TAI_KHOAN") || [];
  var mapTk = {};
  allTk.forEach(function (tk) {
    if (tk.id) mapTk[String(tk.id)] = tk;
    if (tk.ma_tk) mapTk[String(tk.ma_tk)] = tk;
  });

  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var payments = allGd.filter(function (r) {
    if (String(r.loai_gd) !== "THU" || r.da_xoa) return false;
    var matchKh = !kyHieu || String(r.ky_hieu || "").trim() === kyHieu;
    var matchSo = !soHd || String(r.so_hd || "").trim() === soHd;
    return matchKh && matchSo;
  }).map(function (r) {
    var tkInfo = mapTk[String(r.ma_tk_nhan)] || {};
    var nhTen = tkInfo.bank_short_name || tkInfo.bank_name || "";
    var tkDisplay = tkInfo.so_tk ? (nhTen ? nhTen + " - " : "") + tkInfo.so_tk + (tkInfo.chu_tk ? " (" + tkInfo.chu_tk + ")" : "") : (r.ma_tk_nhan || "—");

    return {
      id: String(r.id || ""),
      ngay: parseToIsoDate_(r.ngay),
      so_tien: Number(r.so_tien) || 0,
      ma_tk_nhan: String(r.ma_tk_nhan || ""),
      tk_display: tkDisplay,
      noi_dung: String(r.noi_dung || ""),
      link_unc: String(r.link_unc || ""),
      ghi_chu: String(r.ghi_chu || ""),
      tao_boi: String(r.tao_boi || r.nguoi_nhap || "")
    };
  });

  payments.sort(function (a, b) {
    return (b.ngay || "").localeCompare(a.ngay || "");
  });

  return { ok: true, items: payments };
}

/**
 * Cập nhật một đợt thu tiền đã ghi nhận
 */
function apiUpdatePayment(p) {
  p = p || {};
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã đợt thu tiền" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };

  try {
    var t = readTable_("DB_GIAO_DICH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy giao dịch " + id };

    var row = t.values[idx].slice();
    var now = new Date();
    var email = Session.getActiveUser().getEmail() || "";

    if (p.ngay) {
      var d = new Date(p.ngay + (p.ngay.indexOf("T") === -1 ? "T00:00:00" : ""));
      if (!isNaN(d.getTime())) setCol_(t, row, "ngay", d);
    }
    if (p.so_tien != null && !isNaN(Number(p.so_tien))) {
      var amt = Number(p.so_tien);
      if (amt <= 0) return { error: "Số tiền thu phải lớn hơn 0" };
      setCol_(t, row, "so_tien", amt);
    }
    if (p.ma_tk_nhan !== undefined) setCol_(t, row, "ma_tk_nhan", String(p.ma_tk_nhan).trim());
    if (p.link_unc !== undefined) setCol_(t, row, "link_unc", String(p.link_unc).trim());
    if (p.noi_dung !== undefined) setCol_(t, row, "noi_dung", String(p.noi_dung).trim());
    if (p.ghi_chu !== undefined) setCol_(t, row, "ghi_chu", String(p.ghi_chu).trim());

    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_GIAO_DICH");

    return { ok: true, message: "Đã cập nhật đợt thu tiền thành công" };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa một đợt thu tiền đã ghi nhận (hoàn lại số nợ cho biểu phí)
 */
function apiDeletePayment(p) {
  p = p || {};
  var id = String(p.id || "").trim();
  var hard = p.hard !== false;
  if (!id) return { error: "Thiếu mã đợt thu tiền" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };

  try {
    var t = readTable_("DB_GIAO_DICH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy giao dịch " + id };

    if (hard) {
      t.sh.deleteRow(idx + 2);
    } else {
      var row = t.values[idx].slice();
      setCol_(t, row, "da_xoa", true);
      setCol_(t, row, "sua_luc", new Date());
      setCol_(t, row, "sua_boi", Session.getActiveUser().getEmail() || "");
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    }

    bumpVer_("DB_GIAO_DICH");
    return { ok: true, message: "Đã xóa đợt thu tiền thành công (đã hoàn lại nợ cho biểu phí)" };
  } finally {
    lock.releaseLock();
  }
}

function apiGetCustomerDetail(params) {
  params = params || {};
  var maKH = String(params.ma_kh || "").trim();
  var idKH = String(params.id || "").trim();
  if (!maKH && !idKH) return { error: "Thiếu thông tin khách hàng (ma_kh hoặc id)" };

  var customers = getSheetObjects_("DB_KHACH_HANG", true);
  var kh = null;
  for (var i = 0; i < customers.length; i++) {
    if (idKH && String(customers[i].id) === idKH) { kh = customers[i]; break; }
    if (maKH && String(customers[i].ma_kh) === maKH) { kh = customers[i]; break; }
  }
  if (!kh) return { error: "Không tìm thấy khách hàng " + (idKH || maKH) };

  maKH = String(kh.ma_kh || "");
  idKH = String(kh.id || "");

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
  if (kh.kh_id_cha || kh.ma_kh_cha) {
    for (var j = 0; j < customers.length; j++) {
      if ((kh.kh_id_cha && String(customers[j].id) === String(kh.kh_id_cha)) ||
          (kh.ma_kh_cha && String(customers[j].ma_kh) === String(kh.ma_kh_cha))) {
        tenCha = customers[j].ten_kh || "";
        break;
      }
    }
  }
  kh.ten_kh_cha = tenCha;

  // Group info
  kh.ten_nhom = "";
  kh.ma_nhom = "";
  if (kh.nhom_id) {
    try {
      var allG = getSheetObjects_("DB_NHOM_KH") || [];
      for (var gi = 0; gi < allG.length; gi++) {
        if (String(allG[gi].id) === String(kh.nhom_id)) {
          kh.ten_nhom = allG[gi].ten_nhom || "";
          kh.ma_nhom = allG[gi].ma_nhom || "";
          break;
        }
      }
    } catch (eGr) {}
  }

  // Branches (children)
  var chiNhanh = [];
  for (var k = 0; k < customers.length; k++) {
    var isChild = (idKH && String(customers[k].kh_id_cha) === idKH) ||
                  (maKH && String(customers[k].ma_kh_cha) === maKH);
    if (isChild) {
      chiNhanh.push({
        id: String(customers[k].id || ""),
        ma_kh: customers[k].ma_kh,
        ten_kh: customers[k].ten_kh,
        mst: customers[k].mst || ""
      });
    }
  }

  // Lịch hoạt động
  var lich = getSheetObjects_("DB_LICH_SU_HOAT_DONG").filter(function (r) {
    return (idKH && String(r.kh_id) === idKH) || String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      kh_id: String(r.kh_id || ""),
      ma_kh: String(r.ma_kh || ""),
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
    return (idKH && String(r.kh_id) === idKH) || String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      kh_id: String(r.kh_id || ""),
      ma_kh: String(r.ma_kh || ""),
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
    return (idKH && String(r.kh_id) === idKH) || String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      kh_id: String(r.kh_id || ""),
      ma_kh: String(r.ma_kh || ""),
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
    return (idKH && String(r.kh_id) === idKH) || String(r.ma_kh) === maKH;
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      kh_id: String(r.kh_id || ""),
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
  var idKH = String(params.id || "").trim();
  var mapNhomTk = getDanhMucMap_("NHOM_TAI_KHOAN");
  var rows = (getSheetObjects_("DB_TAI_KHOAN_KH") || []).filter(function (r) {
    return (idKH && String(r.kh_id) === idKH) || (maKH && String(r.ma_kh) === maKH);
  }).map(function (r) {
    return {
      id: String(r.id || ""),
      kh_id: String(r.kh_id || ""),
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
  DB_NHOM_KH: {
    key: "id", prefix: "GR",
    fields: {
      id:            { t: "text", req: true, createOnly: true },
      ma_nhom:       { t: "text", req: true },
      ten_nhom:      { t: "text", req: true },
      nguoi_quan_ly: { t: "text" },
      sdt:           { t: "text" },
      email:         { t: "text" },
      ghi_chu:       { t: "text" }
    }
  },
  DB_KHACH_HANG: {
    key: "id", prefix: "KH",
    fields: {
      id:           { t: "text", req: true, createOnly: true },
      ma_kh:        { t: "text", req: true },
      ten_kh:       { t: "text", req: true },
      mst:          { t: "text" },
      ma_kh_cha:    { t: "text" },
      kh_id_cha:    { t: "text" },
      nhom_id:      { t: "text" },
      loai_hinh:    { t: "dm", nhom: "LOAI_HINH", req: true },
      loai_dv:      { t: "dm", nhom: "LOAI_DV" },
      xuat_hoa_don: { t: "bool" },
      ghi_chu:      { t: "text" }
    }
  },
  DB_PHI_DV: {
    key: "id", prefix: "PF",
    fields: {
      kh_id:        { t: "text" },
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
      kh_id:      { t: "text" },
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
      kh_id:   { t: "text" },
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
  DB_THONG_TIN_DN: {
    key: "id", prefix: "DN",
    fields: {
      ten_cong_ty:      { t: "text", req: true },
      mst:              { t: "text", req: true },
      dia_chi:          { t: "text" },
      sdt:              { t: "text" },
      email:            { t: "text" },
      website:          { t: "text" },
      logo_url:         { t: "text" },
      ky_hieu_mac_dinh: { t: "text" },
      ma_tk_mac_dinh:   { t: "text" },
      ghi_chu:          { t: "text" }
    }
  },
  DB_TAI_KHOAN: {
    key: "id", prefix: "TK",
    fields: {
      ma_tk:           { t: "text" },
      chu_tk:          { t: "text", req: true },
      so_tk:           { t: "text", req: true },
      bank_code:       { t: "text", req: true },
      bank_name:       { t: "text" },
      bank_short_name: { t: "text" },
      bank_bin:        { t: "text" },
      bank_logo:       { t: "text" },
      thuoc:           { t: "text", req: true },
      trang_thai:      { t: "text" },
      ghi_chu:         { t: "text" }
    }
  },
  DB_GIAO_DICH: {
    key: "id", prefix: "GD",
    fields: {
      kh_id: { t: "text" },
      nhom_id: { t: "text" },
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
      kh_id:          { t: "text" },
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
        if (f.fk === "DB_KHACH_HANG") {
          return String(r.id) === String(v) || String(r.ma_kh) === String(v);
        }
        return String(r[TABLES_[f.fk].key]) === String(v);
      });
      if (!found) return "Không tìm thấy " + f.fk + ": " + v;
    }
    if (f.t === "num" && f.min !== undefined && v < f.min) return n + " phải lớn hơn hoặc bằng " + f.min;
  }
  if (tname === "DB_KHACH_HANG") {
    var colMK = colOf_(t, "ma_kh");
    var colID = colOf_(t, "id");
    var wantMK = String(data.ma_kh || "").trim().toUpperCase();
    for (var rIdx = 0; rIdx < t.values.length; rIdx++) {
      var rowR = t.values[rIdx];
      var rowMK = String(rowR[colMK] || "").trim().toUpperCase();
      if (rowMK === wantMK) {
        var rowID = colID >= 0 ? String(rowR[colID] || "").trim() : "";
        if (isNew || (rowID && rowID !== String(key).trim())) {
          return "Mã khách hàng đã tồn tại: " + data.ma_kh;
        }
      }
    }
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
    var oldMaKh = "";
    var newMaKh = "";

    if (isNew) {
      if (def.prefix) data[def.key] = nextId_(t, def);
    } else {
      rowIdx = findRowIdx_(t, def.key, p.key);
      if (rowIdx < 0 && p.table === "DB_KHACH_HANG" && colOf_(t, "ma_kh") >= 0) {
        rowIdx = findRowIdx_(t, "ma_kh", p.key);
      }
      if (rowIdx < 0) return { error: "Không tìm thấy bản ghi " + p.key };

      if (p.table === "DB_KHACH_HANG") {
        var cIdCol = colOf_(t, "id");
        var existingId = cIdCol >= 0 ? String(t.values[rowIdx][cIdCol] || "").trim() : "";
        if (!existingId) {
          existingId = nextId_(t, def);
          setCol_(t, t.values[rowIdx], "id", existingId);
        }
        data[def.key] = existingId;

        var cMK = colOf_(t, "ma_kh");
        if (cMK >= 0) {
          oldMaKh = String(t.values[rowIdx][cMK] || "").trim().toUpperCase();
          newMaKh = String(data.ma_kh || "").trim().toUpperCase();
        }
      } else {
        data[def.key] = String(p.key);
      }
    }

    var keyVal = String(data[def.key] == null ? "" : data[def.key]);
    var err = validateRec_(p.table, def, data, isNew, keyVal, t);
    if (err) return { error: err };

    // Tự động liên kết kh_id cho bảng con nếu có ma_kh (hoặc ngược lại)
    if (p.table !== "DB_KHACH_HANG" && (data.ma_kh || data.kh_id)) {
      var khList = getSheetObjects_("DB_KHACH_HANG", true) || [];
      var khMatch = null;
      for (var km = 0; km < khList.length; km++) {
        if (data.kh_id && String(khList[km].id) === String(data.kh_id)) { khMatch = khList[km]; break; }
        if (data.ma_kh && String(khList[km].ma_kh) === String(data.ma_kh)) { khMatch = khList[km]; break; }
      }
      if (khMatch) {
        if (khMatch.id) data.kh_id = khMatch.id;
        if (khMatch.ma_kh) data.ma_kh = khMatch.ma_kh;
      }
    }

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

    // Nếu đổi mã khách hàng, cascade sang tất cả bảng con
    if (p.table === "DB_KHACH_HANG" && !isNew && oldMaKh && newMaKh && oldMaKh !== newMaKh) {
      cascadeUpdateCustomerCode_(keyVal, oldMaKh, newMaKh);
    }

    return {
      ok: true,
      key: keyVal,
      id: keyVal,
      ma_kh: p.table === "DB_KHACH_HANG" ? (data.ma_kh || "") : ""
    };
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
    if (idx < 0 && p.table === "DB_KHACH_HANG" && colOf_(t, "ma_kh") >= 0) {
      idx = findRowIdx_(t, "ma_kh", p.key);
    }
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
    NHOM_KH: (getSheetObjects_("DB_NHOM_KH") || []).map(function (g) {
      return {
        ma: String(g.id || ""),
        ten: String(g.ten_nhom || g.ma_nhom || "") + (g.ma_nhom ? " (" + g.ma_nhom + ")" : "")
      };
    }),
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
    var idx = -1;
    if (p.id) idx = findRowIdx_(t, "id", p.id);
    if (idx < 0 && p.ma_kh) idx = findRowIdx_(t, "ma_kh", p.ma_kh);
    if (idx < 0) return { error: "Không tìm thấy khách " + (p.id || p.ma_kh) };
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
      if (idx < 0 && p.table === "DB_KHACH_HANG" && colOf_(t, "ma_kh") >= 0) {
        idx = findRowIdx_(t, "ma_kh", p.key);
      }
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
      var khIdCol = colOf_(tK, "id");
      var khSet = {};
      var khIdMap = {};
      tK.values.forEach(function (r0) {
        var mK = String(r0[khCol]).trim();
        var iK = khIdCol >= 0 ? String(r0[khIdCol]).trim() : "";
        khSet[mK] = true;
        if (mK && iK) khIdMap[mK] = iK;
      });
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
        if (khIdMap[list[k]]) setCol_(tL, newRow, "kh_id", khIdMap[list[k]]);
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
      var khIdCol2 = colOf_(tK2, "id");
      var khSet2 = {};
      var khIdMap2 = {};
      tK2.values.forEach(function (r2) {
        var mK2 = String(r2[khCol2]).trim();
        var iK2 = khIdCol2 >= 0 ? String(r2[khIdCol2]).trim() : "";
        khSet2[mK2] = true;
        if (mK2 && iK2) khIdMap2[mK2] = iK2;
      });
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
        if (khIdMap2[list[m]]) setCol_(tP, nrow, "kh_id", khIdMap2[list[m]]);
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

/**
 * Đồng bộ mã khách hàng mới sang tất cả bảng con và liên kết công ty con.
 * Đảm bảo cả hai cột: kh_id (khóa bất biến) và ma_kh (mã hiển thị) đều nhất quán.
 */
function cascadeUpdateCustomerCode_(khId, oldMaKh, newMaKh) {
  if (!oldMaKh || !newMaKh || oldMaKh === newMaKh) return;
  var ss = getSs_();
  var tables = ["DB_PHI_DV", "DB_LICH_SU_HOAT_DONG", "DB_PHAN_CONG", "DB_GIAO_DICH", "DB_TAI_KHOAN_KH"];
  tables.forEach(function (tname) {
    try {
      var sh = ss.getSheetByName(tname);
      if (!sh || sh.getLastRow() < 2) return;
      var d = sh.getDataRange().getValues();
      var head = d[0].map(function (h) { return normKey_(h); });
      var cMaKh = head.indexOf("ma_kh");
      var cKhId = head.indexOf("kh_id");
      var dirty = false;
      for (var r = 1; r < d.length; r++) {
        var row = d[r];
        var curKid = cKhId >= 0 ? String(row[cKhId] || "").trim() : "";
        var curMkh = cMaKh >= 0 ? String(row[cMaKh] || "").trim().toUpperCase() : "";
        var match = (khId && curKid === khId) || (curMkh === oldMaKh);
        if (match) {
          if (cMaKh >= 0 && curMkh !== newMaKh) {
            sh.getRange(r + 1, cMaKh + 1).setValue(newMaKh);
            dirty = true;
          }
          if (cKhId >= 0 && !curKid && khId) {
            sh.getRange(r + 1, cKhId + 1).setValue(khId);
            dirty = true;
          }
        }
      }
      if (dirty) bumpVer_(tname);
    } catch (errT) {
      console.error("cascadeUpdateCustomerCode_ error on " + tname, errT);
    }
  });

  // Cascade cập nhật quan hệ cha-con (ma_kh_cha & kh_id_cha) trong DB_KHACH_HANG
  try {
    var shKH = ss.getSheetByName("DB_KHACH_HANG");
    if (shKH && shKH.getLastRow() >= 2) {
      var dKH = shKH.getDataRange().getValues();
      var headKH = dKH[0].map(function (h) { return normKey_(h); });
      var cCha = headKH.indexOf("ma_kh_cha");
      var cKidCha = headKH.indexOf("kh_id_cha");
      var dirtyKH = false;
      for (var rK = 1; rK < dKH.length; rK++) {
        var rowK = dKH[rK];
        var curKidCha = cKidCha >= 0 ? String(rowK[cKidCha] || "").trim() : "";
        var curCha = cCha >= 0 ? String(rowK[cCha] || "").trim().toUpperCase() : "";
        var matchCha = (khId && curKidCha === khId) || (curCha === oldMaKh);
        if (matchCha) {
          if (cCha >= 0 && curCha !== newMaKh) {
            shKH.getRange(rK + 1, cCha + 1).setValue(newMaKh);
            dirtyKH = true;
          }
          if (cKidCha >= 0 && !curKidCha && khId) {
            shKH.getRange(rK + 1, cKidCha + 1).setValue(khId);
            dirtyKH = true;
          }
        }
      }
      if (dirtyKH) bumpVer_("DB_KHACH_HANG");
    }
  } catch (errKH) {
    console.error("cascadeUpdateCustomerCode_ error on DB_KHACH_HANG cha", errKH);
  }
}

/**
 * Đổi mã khách hàng:
 * p = { kh_id: "KH-0001", ma_kh: "NEW_CODE" }
 * hoặc { old_ma_kh: "OLD_CODE", ma_kh: "NEW_CODE" }
 */
function apiChangeCustomerCode(p) {
  p = p || {};
  var khId = String(p.kh_id || p.id || "").trim();
  var oldMaKh = String(p.old_ma_kh || "").trim().toUpperCase();
  var newMaKh = String(p.ma_kh || p.new_ma_kh || "").trim().toUpperCase();

  if (!newMaKh) return { error: "Thiếu mã khách hàng mới" };
  if (!khId && !oldMaKh) return { error: "Thiếu thông tin khách hàng (kh_id hoặc old_ma_kh)" };
  if (!/^[A-Z0-9_\-]{1,25}$/.test(newMaKh)) {
    return { error: "Mã khách hàng chỉ gồm chữ hoa, số, dấu gạch ngang/dưới (tối đa 25 ký tự)" };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_KHACH_HANG");
    var cId = colOf_(t, "id");
    var cMaKh = colOf_(t, "ma_kh");
    if (cMaKh < 0) return { error: "Không tìm thấy cột ma_kh trong DB_KHACH_HANG" };

    // Tìm dòng khách hàng
    var rowIdx = -1;
    if (cId >= 0 && khId) {
      rowIdx = findRowIdx_(t, "id", khId);
    }
    if (rowIdx < 0 && oldMaKh) {
      rowIdx = findRowIdx_(t, "ma_kh", oldMaKh);
    }
    if (rowIdx < 0) return { error: "Không tìm thấy khách hàng cần đổi mã" };

    var row = t.values[rowIdx].slice();
    var actualId = cId >= 0 ? String(row[cId] || "").trim() : "";
    var actualOldMa = String(row[cMaKh] || "").trim().toUpperCase();

    if (actualOldMa === newMaKh) {
      return { ok: true, message: "Mã khách hàng không thay đổi", id: actualId, ma_kh: newMaKh };
    }

    // Kiểm tra trùng mã mới với khách khác
    for (var i = 0; i < t.values.length; i++) {
      if (i === rowIdx) continue;
      if (String(t.values[i][cMaKh] || "").trim().toUpperCase() === newMaKh) {
        return { error: "Mã khách hàng '" + newMaKh + "' đã tồn tại trên hệ thống" };
      }
    }

    // Nếu chưa có id thì sinh id
    if (cId >= 0 && !actualId) {
      actualId = nextId_(t, TABLES_.DB_KHACH_HANG);
      setCol_(t, row, "id", actualId);
    }

    var email = Session.getActiveUser().getEmail() || "";
    var now = new Date();
    setCol_(t, row, "ma_kh", newMaKh);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    t.sh.getRange(rowIdx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_KHACH_HANG");

    // Cascade đồng bộ sang tất cả bảng con
    cascadeUpdateCustomerCode_(actualId, actualOldMa, newMaKh);

    return {
      ok: true,
      id: actualId,
      old_ma_kh: actualOldMa,
      new_ma_kh: newMaKh,
      message: "Đã đổi mã khách hàng từ " + actualOldMa + " thành " + newMaKh
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tự động đồng bộ và sinh ID nội bộ cho toàn bộ khách hàng,
 * đồng thời điền kh_id vào tất cả các bảng con.
 */
function migrateKhachHangIds() {
  var ss = getSs_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return { error: "Hệ thống bận, vui lòng thử lại sau" };
  try {
    var shKH = ss.getSheetByName("DB_KHACH_HANG");
    if (!shKH) return { error: "Không tìm thấy sheet DB_KHACH_HANG" };
    var lastRow = shKH.getLastRow();
    var lastCol = shKH.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return { ok: true, mapped: 0 };

    var data = shKH.getRange(1, 1, lastRow, lastCol).getValues();
    var head = data[0].map(function (h) { return normKey_(h); });
    var colId = head.indexOf("id");
    var colMaKh = head.indexOf("ma_kh");
    var colKhIdCha = head.indexOf("kh_id_cha");
    var colMaKhCha = head.indexOf("ma_kh_cha");

    if (colMaKh < 0) return { error: "Thiếu cột ma_kh trong DB_KHACH_HANG" };

    // Nếu chưa có cột id trong DB_KHACH_HANG thì thêm
    if (colId < 0) {
      colId = lastCol;
      shKH.getRange(1, colId + 1).setValue("id");
      var rHead = shKH.getRange(1, colId + 1);
      rHead.setFontWeight("bold");
      rHead.setBackground("#f1f5f9");
      rHead.setFontColor("#0f172a");
      head.push("id");
      lastCol++;
    }

    // Nếu chưa có cột kh_id_cha thì thêm
    if (colKhIdCha < 0) {
      colKhIdCha = lastCol;
      shKH.getRange(1, colKhIdCha + 1).setValue("kh_id_cha");
      var rHeadCha = shKH.getRange(1, colKhIdCha + 1);
      rHeadCha.setFontWeight("bold");
      rHeadCha.setBackground("#f1f5f9");
      rHeadCha.setFontColor("#0f172a");
      head.push("kh_id_cha");
      lastCol++;
    }

    var maKhToId = {};
    var maxNum = 0;
    for (var i = 1; i < data.length; i++) {
      var curId = colId < data[i].length ? String(data[i][colId] || "").trim() : "";
      var m = curId.match(/^KH-(\d+)$/);
      if (m && +m[1] > maxNum) maxNum = +m[1];
      var mk = String(data[i][colMaKh] || "").trim();
      if (mk && curId) maKhToId[mk] = curId;
    }

    var dirtyKH = false;
    for (var j = 1; j < data.length; j++) {
      var mkJ = String(data[j][colMaKh] || "").trim();
      if (!mkJ) continue;
      var curIdJ = colId < data[j].length ? String(data[j][colId] || "").trim() : "";
      if (!curIdJ) {
        maxNum++;
        curIdJ = "KH-" + ("0000" + maxNum).slice(-4);
        shKH.getRange(j + 1, colId + 1).setValue(curIdJ);
        dirtyKH = true;
      }
      maKhToId[mkJ] = curIdJ;
    }

    // Điền kh_id_cha nếu có ma_kh_cha
    if (colMaKhCha >= 0 && colKhIdCha >= 0) {
      for (var k = 1; k < data.length; k++) {
        var cha = String(data[k][colMaKhCha] || "").trim();
        var curKidCha = colKhIdCha < data[k].length ? String(data[k][colKhIdCha] || "").trim() : "";
        if (cha && !curKidCha && maKhToId[cha]) {
          shKH.getRange(k + 1, colKhIdCha + 1).setValue(maKhToId[cha]);
          dirtyKH = true;
        }
      }
    }
    if (dirtyKH) bumpVer_("DB_KHACH_HANG");

    // Điền kh_id vào các bảng con
    var childTables = ["DB_PHI_DV", "DB_LICH_SU_HOAT_DONG", "DB_PHAN_CONG", "DB_GIAO_DICH", "DB_TAI_KHOAN_KH"];
    var childUpdates = {};
    childTables.forEach(function (tname) {
      try {
        var shChild = ss.getSheetByName(tname);
        if (!shChild || shChild.getLastRow() < 2) {
          childUpdates[tname] = 0;
          return;
        }
        var cLastCol = shChild.getLastColumn();
        var cData = shChild.getRange(1, 1, shChild.getLastRow(), cLastCol).getValues();
        var cHead = cData[0].map(function (x) { return normKey_(x); });
        var cColMaKh = cHead.indexOf("ma_kh");
        var cColKhId = cHead.indexOf("kh_id");

        if (cColKhId < 0) {
          cColKhId = cLastCol;
          shChild.getRange(1, cColKhId + 1).setValue("kh_id");
          var rH = shChild.getRange(1, cColKhId + 1);
          rH.setFontWeight("bold");
          rH.setBackground("#f1f5f9");
          rH.setFontColor("#0f172a");
          cHead.push("kh_id");
        }

        if (cColMaKh < 0) {
          childUpdates[tname] = 0;
          return;
        }

        var updateCount = 0;
        for (var cr = 1; cr < cData.length; cr++) {
          var rowMkh = String(cData[cr][cColMaKh] || "").trim();
          var rowKid = cColKhId < cData[cr].length ? String(cData[cr][cColKhId] || "").trim() : "";
          if (rowMkh && !rowKid && maKhToId[rowMkh]) {
            shChild.getRange(cr + 1, cColKhId + 1).setValue(maKhToId[rowMkh]);
            updateCount++;
          }
        }
        if (updateCount > 0) bumpVer_(tname);
        childUpdates[tname] = updateCount;
      } catch (eChild) {
        console.error("migrateKhachHangIds error on " + tname, eChild);
        childUpdates[tname] = -1;
      }
    });

    return {
      ok: true,
      customers_mapped: Object.keys(maKhToId).length,
      child_updates: childUpdates
    };
  } finally {
    lock.releaseLock();
  }
}