/*****************************************************
 * ACCOUNTING CENTER — Google Apps Script Web App
 * Version: 1.0.0
 *****************************************************/

var APP_VERSION = "1.0.0";
var APP_BUILD_DATE = "2026-12-23";
var SPREADSHEET_ID = "1c1vsa12i7doVj6dpihAUITcDePYttDXhJrUkVJy19MY";
var DEFAULT_WEBAPP_EXEC_URL_ = "https://script.google.com/macros/s/AKfycbzwqpNmcWTKT6MDMhwNaM1XqbM771JUoo_YKd6fgFbDC3oNjxxZZf_a_pjwoGKCG2aiNQ/exec";
var TZ_ = "Asia/Ho_Chi_Minh";

function doGet(e) {
  if (e && e.parameter && e.parameter.api) {
    try {
      ensureDatabaseSchema_();
      if (hasAnyConfiguredAccount_()) {
        var apiAuth = requirePermission_({ _session_token: e.parameter.token || "" }, "he_thong", "view_audit");
        if (apiAuth.error) {
          return ContentService.createTextOutput(JSON.stringify({ ok: false, error: apiAuth.error, auth_required: !!apiAuth.auth_required }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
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
  var authLinkAction = "";
  var authLinkToken = "";
  var googleAuthCode = "";
  if (e && e.parameter) {
    if (e.parameter.state && String(e.parameter.state).indexOf("gauth_") === 0) {
      googleAuthCode = handleGoogleOAuthCallback_(e);
    } else if (e.parameter.invite) {
      var invTok = String(e.parameter.invite || "").trim();
      if (/^[A-Za-z0-9_-]{12,128}$/.test(invTok)) {
        authLinkAction = "INVITE";
        authLinkToken = invTok;
      }
    } else if (e.parameter.reset) {
      var rstTok = String(e.parameter.reset || "").trim();
      if (/^[A-Za-z0-9_-]{12,128}$/.test(rstTok)) {
        authLinkAction = "RESET";
        authLinkToken = rstTok;
      }
    }
  }
  var companyLogoUrl = "";
  var companyName = "Accounting Center";
  try {
    var dnList = getSheetObjects_("DB_THONG_TIN_DN") || [];
    var dnDef = dnList.filter(function (x) {
      return x.mac_dinh === true || String(x.mac_dinh).toUpperCase() === "TRUE";
    })[0] || dnList[0];
    if (dnDef) {
      var rawLogo = String(dnDef.logo_url || "").trim();
      if (/^https?:\/\//i.test(rawLogo)) companyLogoUrl = rawLogo;
      var rawName = String(dnDef.ten_cong_ty || "").trim();
      if (rawName) companyName = rawName;
    }
  } catch (dnErr) {}
  var companyFaviconUrl = buildGasFaviconUrl_(companyLogoUrl);
  t.authLinkAction = authLinkAction;
  t.authLinkToken = authLinkToken;
  t.googleAuthCode = googleAuthCode;
  t.appVersion = APP_VERSION;
  t.appBuildDate = APP_BUILD_DATE;
  t.companyLogoUrl = companyLogoUrl;
  t.companyFaviconUrl = companyFaviconUrl;
  t.companyName = companyName;
  var htmlOut = t.evaluate()
    .setTitle("ACCOUNTING CENTER")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
  try {
    if (companyFaviconUrl) {
      htmlOut.setFaviconUrl(companyFaviconUrl);
    }
  } catch (favErr) {}
  return htmlOut;
}

/** Chuẩn hóa URL logo thành URL kết thúc bằng đuôi ảnh (.png/.ico) để Apps Script setFaviconUrl chấp nhận */
function buildGasFaviconUrl_(rawUrl) {
  var u = String(rawUrl || "").trim();
  if (!/^https?:\/\//i.test(u)) return "";
  var mId = u.match(/[?&]id=([a-zA-Z0-9_-]+)/) || u.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (mId && /(?:drive\.google\.com|googleusercontent\.com)/i.test(u)) {
    return "https://lh3.googleusercontent.com/d/" + mId[1] + "=s64#.png";
  }
  if (/\.(png|ico|gif|jpe?g|webp|svg)(?:[?#].*)?$/i.test(u)) {
    return u;
  }
  return u + (u.indexOf("#") >= 0 ? "" : "#.png");
}




function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

var _SS_MEMO_ = null;
var _SH_MEMO_ = {};

function getSs_() {
  if (_SS_MEMO_) return _SS_MEMO_;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      _SS_MEMO_ = ss;
      return ss;
    }
  } catch (err) {}
  _SS_MEMO_ = SpreadsheetApp.openById(SPREADSHEET_ID);
  return _SS_MEMO_;
}

function getSheet_(name) {
  if (!name) return null;
  if (_SH_MEMO_[name]) return _SH_MEMO_[name];
  var sh = getSs_().getSheetByName(name);
  if (sh) _SH_MEMO_[name] = sh;
  return sh;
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
    var cache = CacheService.getScriptCache();
    if (cache && cache.get("schema_ok_v19")) return;
    var ss = getSs_();
    var dirtyDm = false;

    // 0. Đảm bảo cấu trúc các bảng hỗ trợ đổi Mã KH an toàn & Nhóm công ty
    // Thêm cột id, kh_id_cha, nhom_id và thông tin chung mở rộng vào DB_KHACH_HANG
    ensureSheetColumns_(ss, "DB_KHACH_HANG", [
      "id", "kh_id_cha", "nhom_id", "dia_chi", "ke_khai_gtgt",
      "ngay_thanh_lap", "nguoi_lien_he", "chuc_danh_nlh", "sdt_nlh", "email_nlh", "logo_url"
    ]);

    // Thêm cột kh_id, nhom_id vào các bảng con để trỏ ID bất biến
    ensureSheetColumns_(ss, "DB_PHI_DV", ["kh_id", "ten_dich_vu", "mo_ta", "tai_lieu", "xuat_hoa_don", "loai_vat", "kieu_phi", "den_ngay"]);
    ensureSheetColumns_(ss, "DB_LICH_SU_HOAT_DONG", ["kh_id"]);
    ensureSheetColumns_(ss, "DB_PHAN_CONG", ["kh_id", "ghi_chu"]);
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["kh_id", "nhom_id"]);
    ensureSheetColumns_(ss, "DB_TAI_KHOAN_KH", ["kh_id", "thu_tu"]);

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

    // Đảm bảo các cột mở rộng cho DB_GIAO_DICH (thuế suất, chi tiết dịch vụ JSON, tài khoản nhận, hình thức TT, hoa hồng, liên kết phiếu, trạng thái gửi KH)
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["thue_suat", "tien_thue", "tong_tien_chua_thue", "chi_tiet_dich_vu", "ma_tk_nhan", "hinh_thuc_tt", "trang_thai_tt", "nv_hoa_hong", "ti_le_hoa_hong", "tien_hoa_hong", "noi_dung_ck", "ref_id", "da_gui_kh"]);

    // Đảm bảo cột id, ngày làm/nghỉ, tài khoản/phân quyền và hồ sơ cá nhân mở rộng cho DB_NHAN_VIEN
    ensureSheetColumns_(ss, "DB_NHAN_VIEN", [
      "id", "ngay_vao_lam", "ngay_nghi", "ghi_chu",
      "username", "password_hash", "password_salt", "role_code", "permissions_json", "is_active", "last_login",
      "auth_status", "invite_token_hash", "invite_purpose", "invite_expires_at", "accepted_at",
      "avatar_url", "gioi_tinh", "ngay_sinh", "so_cccd", "ngay_cap_cccd", "noi_cap_cccd", "dia_chi",
      "bank_code", "bank_short_name", "bank_bin", "bank_logo", "so_tk_nh", "chu_tk_nh"
    ]);

    // Đảm bảo tab DB_AUDIT_LOG tồn tại
    var shAudit = ss.getSheetByName("DB_AUDIT_LOG");
    var auditHeaders = ["id", "thoi_gian", "user_id", "username", "ho_ten", "module", "action", "record_id", "summary", "before_json", "after_json"];
    if (!shAudit) {
      shAudit = ss.insertSheet("DB_AUDIT_LOG");
      shAudit.getRange(1, 1, 1, auditHeaders.length).setValues([auditHeaders]);
      var auditHead = shAudit.getRange(1, 1, 1, auditHeaders.length);
      auditHead.setFontWeight("bold");
      auditHead.setBackground("#f1f5f9");
      auditHead.setFontColor("#0f172a");
      shAudit.setFrozenRows(1);
      bumpVer_("DB_AUDIT_LOG");
    } else {
      ensureSheetColumns_(ss, "DB_AUDIT_LOG", auditHeaders);
    }

    // Kiểm tra & tạo tab DB_THONG_TIN_DN (Thông tin Đơn vị Bán hàng / Bên mình)
    var shDn = ss.getSheetByName("DB_THONG_TIN_DN");
    var dnHeaders = ["id", "ten_cong_ty", "mst", "dia_chi", "sdt", "email", "website", "logo_url", "slogan", "ma_tk_mac_dinh", "mac_dinh", "ghi_chu", "sua_luc", "sua_boi"];
    if (!shDn) {
      shDn = ss.insertSheet("DB_THONG_TIN_DN");
      shDn.getRange(1, 1, 1, dnHeaders.length).setValues([dnHeaders]);
      var dnHead = shDn.getRange(1, 1, 1, dnHeaders.length);
      dnHead.setFontWeight("bold");
      dnHead.setBackground("#f1f5f9");
      dnHead.setFontColor("#0f172a");
      shDn.setFrozenRows(1);
      shDn.getRange("C:C").setNumberFormat("@");
      shDn.getRange("E:E").setNumberFormat("@");
      var seedDn = [
        ["DN1", "CÔNG TY TNHH MTV GIA VĨ", "3604028282", "Số 12, tổ 19, khu phố 2, Phường Trảng Dài, Thành phố Đồng Nai, Việt Nam", "0900000000", "ketoan@giavi.vn", "https://giavi.vn", "", "Accounting Center", "", true, "Thông tin công ty chính thức", new Date(), "system"]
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
          var dmSeeds = [
            { nhom: "NHOM_TAI_KHOAN", ma: "THUE", ten: "Thuế điện tử" },
            { nhom: "NHOM_TAI_KHOAN", ma: "HDDT", ten: "Hóa đơn điện tử" },
            { nhom: "NHOM_TAI_KHOAN", ma: "BHXH", ten: "Bảo hiểm xã hội" },
            { nhom: "NHOM_TAI_KHOAN", ma: "CKS", ten: "Chữ ký số (Token)" },
            { nhom: "NHOM_TAI_KHOAN", ma: "NGAN_HANG", ten: "Ngân hàng công ty" }
          ];
          var hasAnyCpCat = false;
          for (var rCp = 1; rCp < dmData.length; rCp++) {
            if (String(dmData[rCp][colNhom]).trim().indexOf("DM_CP_") === 0) {
              hasAnyCpCat = true;
              break;
            }
          }
          if (!hasAnyCpCat) {
            dmSeeds = dmSeeds.concat([
              { nhom: "DM_CP_LUONG", ma: "LUONG_NV", ten: "Lương nhân viên" },
              { nhom: "DM_CP_LUONG", ma: "PHU_CAP_THUONG", ten: "Phụ cấp & thưởng" },
              { nhom: "DM_CP_BHXH", ma: "BHXH_BHYT_BHTN", ten: "BHXH, BHYT, BHTN" },
              { nhom: "DM_CP_BHXH", ma: "KP_CONG_DOAN", ten: "Kinh phí công đoàn" },
              { nhom: "DM_CP_THUE", ma: "THUE_GTGT_TNDN", ten: "Thuế GTGT / TNDN / TNCN" },
              { nhom: "DM_CP_THUE", ma: "LE_PHI_MON_BAI", ten: "Lệ phí môn bài & phí khác" },
              { nhom: "DM_CP_VAN_HANH", ma: "THUE_VAN_PHONG", ten: "Thuê văn phòng" },
              { nhom: "DM_CP_VAN_HANH", ma: "DIEN_NUOC_NET", ten: "Điện, nước, Internet" },
              { nhom: "DM_CP_VAN_HANH", ma: "PHAN_MEM_HDDT", ten: "Phần mềm kế toán / HĐĐT" },
              { nhom: "DM_CP_VAN_HANH", ma: "VPP_CHUYEN_PHAT", ten: "Văn phòng phẩm & chuyển phát" },
              { nhom: "DM_CP_VAN_HANH", ma: "TIEP_KHACH_CTAC", ten: "Tiếp khách & công tác phí" }
            ]);
          }
          var rowsToAdd = [];
          dmSeeds.forEach(function (s) {
            if (s.nhom === "NHOM_TAI_KHOAN" && existingCodes[s.ma]) return;
            var newRow = new Array(headDm.length).fill("");
            newRow[colNhom] = s.nhom;
            newRow[colMa] = s.ma;
            newRow[colTen] = s.ten;
            rowsToAdd.push(newRow);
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

    // Đảm bảo tab DB_CHI_PHI tồn tại với schema gọn chuẩn (không dư cột)
    var shCp = ss.getSheetByName("DB_CHI_PHI");
    var cpHeaders = [
      "id", "ky", "ngay_chi", "nhom_chi_phi", "loai_chi_phi", "so_tien",
      "ma_tk_chi", "nguoi_chi", "trang_thai", "dinh_ky", "ghi_chu", "chung_tu",
      "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"
    ];
    if (!shCp) {
      shCp = ss.insertSheet("DB_CHI_PHI");
      shCp.getRange(1, 1, 1, cpHeaders.length).setValues([cpHeaders]);
      var cpHead = shCp.getRange(1, 1, 1, cpHeaders.length);
      cpHead.setFontWeight("bold");
      cpHead.setBackground("#f1f5f9");
      cpHead.setFontColor("#0f172a");
      shCp.setFrozenRows(1);
      try { shCp.getRange(1, 2, 100, 1).setNumberFormat("@"); } catch (eFmtInit) {}
      bumpVer_("DB_CHI_PHI");
    } else {
      ensureSheetColumns_(ss, "DB_CHI_PHI", cpHeaders);
      // Gộp dữ liệu cũ & xóa các cột thừa nếu còn tồn tại
      var legacyCpCols = ["chi_luong", "chi_bhxh", "chi_thue", "chi_khac", "tong_chi", "ten_tk_chi"];
      var cpLastR = shCp.getLastRow();
      var cpLastC = shCp.getLastColumn();
      if (cpLastC >= 1) {
        var cpHeadRow = shCp.getRange(1, 1, 1, cpLastC).getValues()[0].map(function (h) { return String(h).trim(); });
        var hasLegacyCols = legacyCpCols.some(function (lc) { return cpHeadRow.indexOf(lc) >= 0; });
        if (hasLegacyCols) {
          if (cpLastR >= 2) {
            var cpAll = shCp.getRange(2, 1, cpLastR - 1, cpLastC).getValues();
            var idxNhom = cpHeadRow.indexOf("nhom_chi_phi");
            var idxSoTien = cpHeadRow.indexOf("so_tien");
            var idxSt = cpHeadRow.indexOf("trang_thai");
            var idxL = cpHeadRow.indexOf("chi_luong");
            var idxB = cpHeadRow.indexOf("chi_bhxh");
            var idxT = cpHeadRow.indexOf("chi_thue");
            var idxK = cpHeadRow.indexOf("chi_khac");
            var idxTong = cpHeadRow.indexOf("tong_chi");
            var cpMigrated = false;
            for (var ri = 0; ri < cpAll.length; ri++) {
              var rv = cpAll[ri];
              var vL = idxL >= 0 ? (Number(rv[idxL]) || 0) : 0;
              var vB = idxB >= 0 ? (Number(rv[idxB]) || 0) : 0;
              var vT = idxT >= 0 ? (Number(rv[idxT]) || 0) : 0;
              var vK = idxK >= 0 ? (Number(rv[idxK]) || 0) : 0;
              var vTong = idxTong >= 0 ? (Number(rv[idxTong]) || 0) : 0;
              if (idxSoTien >= 0 && !(Number(rv[idxSoTien]) > 0)) {
                var sumOld = (vL + vB + vT + vK) || vTong;
                if (sumOld > 0) { rv[idxSoTien] = sumOld; cpMigrated = true; }
              }
              if (idxNhom >= 0 && !String(rv[idxNhom] || "").trim()) {
                rv[idxNhom] = normalizeExpenseGroup_({ chi_luong: vL, chi_bhxh: vB, chi_thue: vT, chi_khac: vK });
                cpMigrated = true;
              }
              if (idxSt >= 0 && !String(rv[idxSt] || "").trim()) {
                rv[idxSt] = "DA_CHI";
                cpMigrated = true;
              }
            }
            if (cpMigrated) {
              shCp.getRange(2, 1, cpAll.length, cpLastC).setValues(cpAll);
            }
          }
          // Xóa các cột thừa từ phải sang trái để không lệch chỉ số
          var delIndices = [];
          for (var ci = 0; ci < cpHeadRow.length; ci++) {
            if (legacyCpCols.indexOf(cpHeadRow[ci]) >= 0) delIndices.push(ci + 1);
          }
          delIndices.sort(function (a, b) { return b - a; }).forEach(function (col1) {
            shCp.deleteColumn(col1);
          });
          bumpVer_("DB_CHI_PHI");
        }

        // Chuẩn hóa cột ky sang plain-text YYYY-MM để tránh Sheets ép thành Date (01/MM/YYYY -> 01/YYYY)
        var cpLastR2 = shCp.getLastRow();
        var cpLastC2 = shCp.getLastColumn();
        if (cpLastC2 >= 1) {
          var hRow2 = shCp.getRange(1, 1, 1, cpLastC2).getValues()[0].map(function (h) { return String(h).trim(); });
          var cKyIdx = hRow2.indexOf("ky");
          if (cKyIdx >= 0) {
            try { shCp.getRange(1, cKyIdx + 1, Math.max(2, cpLastR2), 1).setNumberFormat("@"); } catch (eFmtKy) {}
            if (cpLastR2 >= 2) {
              var kyRange = shCp.getRange(2, cKyIdx + 1, cpLastR2 - 1, 1);
              var kyVals = kyRange.getValues();
              var kyChanged = false;
              for (var ki = 0; ki < kyVals.length; ki++) {
                var kv = kyVals[ki][0];
                if (kv === "" || kv == null) continue;
                var normKv = normalizeExpenseKy_(kv);
                if (normKv && (kv instanceof Date || String(kv).trim() !== normKv)) {
                  kyVals[ki][0] = normKv;
                  kyChanged = true;
                }
              }
              if (kyChanged) {
                kyRange.setNumberFormat("@").setValues(kyVals);
                bumpVer_("DB_CHI_PHI");
              }
            }
          }
        }
      }
    }

    // Đảm bảo tab DB_HOA_HONG tồn tại
    var shHh = ss.getSheetByName("DB_HOA_HONG");
    var hhHeaders = ["id", "gd_id", "ref_id", "ma_nv", "ten_nv", "ma_kh", "ten_kh", "ngay", "ky", "so_tien_thu", "ti_le_hoa_hong", "tien_hoa_hong", "trang_thai", "ngay_chi_tra", "ghi_chu", "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"];
    if (!shHh) {
      shHh = ss.insertSheet("DB_HOA_HONG");
      shHh.getRange(1, 1, 1, hhHeaders.length).setValues([hhHeaders]);
      var hhHead = shHh.getRange(1, 1, 1, hhHeaders.length);
      hhHead.setFontWeight("bold");
      hhHead.setBackground("#f1f5f9");
      hhHead.setFontColor("#0f172a");
      shHh.setFrozenRows(1);
      bumpVer_("DB_HOA_HONG");
    } else {
      ensureSheetColumns_(ss, "DB_HOA_HONG", hhHeaders);
    }

    // Đảm bảo tab DB_THONG_BAO (cổng sự kiện thông báo đẩy & chờ sẵn cho module Công việc)
    var shTb = ss.getSheetByName("DB_THONG_BAO");
    var tbHeaders = [
      "id", "source_type", "dedup_key", "severity", "title", "subtitle",
      "target_scope", "target_value", "entity_type", "entity_id", "ma_kh",
      "due_date", "action_json", "meta_json", "is_closed",
      "tao_luc", "tao_boi", "sua_luc", "da_xoa"
    ];
    if (!shTb) {
      shTb = ss.insertSheet("DB_THONG_BAO");
      shTb.getRange(1, 1, 1, tbHeaders.length).setValues([tbHeaders]);
      var tbHead = shTb.getRange(1, 1, 1, tbHeaders.length);
      tbHead.setFontWeight("bold");
      tbHead.setBackground("#f1f5f9");
      tbHead.setFontColor("#0f172a");
      shTb.setFrozenRows(1);
      bumpVer_("DB_THONG_BAO");
    } else {
      ensureSheetColumns_(ss, "DB_THONG_BAO", tbHeaders);
    }

    // Đảm bảo tab DB_THONG_BAO_STATE (đồng bộ Đã xử lý / Đã nộp kê khai / Tạm ẩn toàn hệ thống)
    var shTbSt = ss.getSheetByName("DB_THONG_BAO_STATE");
    var tbStateHeaders = [
      "id", "state_key", "category", "status", "snooze_until", "note",
      "updated_by_id", "updated_by_name", "updated_at"
    ];
    if (!shTbSt) {
      shTbSt = ss.insertSheet("DB_THONG_BAO_STATE");
      shTbSt.getRange(1, 1, 1, tbStateHeaders.length).setValues([tbStateHeaders]);
      var tbStHead = shTbSt.getRange(1, 1, 1, tbStateHeaders.length);
      tbStHead.setFontWeight("bold");
      tbStHead.setBackground("#f1f5f9");
      tbStHead.setFontColor("#0f172a");
      shTbSt.setFrozenRows(1);
      bumpVer_("DB_THONG_BAO_STATE");
    } else {
      ensureSheetColumns_(ss, "DB_THONG_BAO_STATE", tbStateHeaders);
    }

    // Tự động chuyển đổi id DB_NHAN_VIEN & dọn cột cũ DB_GIAO_DICH nếu còn tồn tại
    try {
      migrateStaffIdsAndGiaoDichColumns_(ss);
    } catch (eMig) {
      console.error("migrateStaffIdsAndGiaoDichColumns_ err:", eMig);
    }

    try { CacheService.getScriptCache().put("schema_ok_v19", "1", 21600); } catch (eC) {}
    return { ok: true, createdSheet: !shTk };
  } catch (err) {
    console.error("ensureDatabaseSchema_ error:", err);
    return { error: String(err) };
  }
}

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

/**
 * 1. Tự sinh id cố định (NV-0001...) cho mọi dòng chưa có id trong DB_NHAN_VIEN.
 * 2. Chuyển dữ liệu nguoi_dam_nhan -> nv_hoa_hong (đổi tên/mã NV thành DB_NHAN_VIEN.id).
 * 3. Chuyển dữ liệu ty_le_hh -> ti_le_hoa_hong.
 * 4. Xóa các cột cũ (nguoi_dam_nhan, ty_le_hh) khỏi DB_GIAO_DICH sau khi chuyển đổi.
 */
function migrateStaffIdsAndGiaoDichColumns_(ssArg) {
  var ss = ssArg || getSs_();
  var shNv = ss.getSheetByName("DB_NHAN_VIEN");
  var shGd = ss.getSheetByName("DB_GIAO_DICH");
  if (!shNv && !shGd) return { ok: true, skipped: true };

  var staffBackfilled = 0;
  var staffList = [];

  if (shNv && shNv.getLastRow() >= 1) {
    ensureSheetColumns_(ss, "DB_NHAN_VIEN", ["id"]);
    var lastColNv = shNv.getLastColumn();
    var lastRowNv = shNv.getLastRow();
    var headNv = shNv.getRange(1, 1, 1, lastColNv).getValues()[0].map(function (h) { return normKey_(h); });
    var cNvId = headNv.indexOf("id");
    var cNvMa = headNv.indexOf("ma_nv");
    var cNvTen = headNv.indexOf("ho_ten");

    if (lastRowNv >= 2 && cNvId >= 0) {
      var valsNv = shNv.getRange(2, 1, lastRowNv - 1, lastColNv).getValues();
      var maxNvNum = 0;
      valsNv.forEach(function (r) {
        var m = String(r[cNvId] || "").trim().match(/^NV-(\d+)$/i);
        if (m && +m[1] > maxNvNum) maxNvNum = +m[1];
      });

      var nvDirty = false;
      for (var i = 0; i < valsNv.length; i++) {
        var rowNv = valsNv[i];
        var maVal = cNvMa >= 0 ? String(rowNv[cNvMa] || "").trim() : "";
        var tenVal = cNvTen >= 0 ? String(rowNv[cNvTen] || "").trim() : "";
        if (!maVal && !tenVal) continue;

        var idVal = String(rowNv[cNvId] || "").trim();
        if (!idVal) {
          maxNvNum++;
          idVal = "NV-" + ("000" + maxNvNum).slice(-4);
          rowNv[cNvId] = idVal;
          nvDirty = true;
          staffBackfilled++;
        }
        staffList.push({ id: idVal, ma_nv: maVal, ho_ten: tenVal });
      }

      if (nvDirty) {
        var idColRange = valsNv.map(function (r) { return [r[cNvId]]; });
        shNv.getRange(2, cNvId + 1, valsNv.length, 1).setValues(idColRange);
        bumpVer_("DB_NHAN_VIEN");
      }
    }
  }

  // Xây dựng map tra cứu nhân viên -> id cố định
  var mapById = {};
  var mapByMa = {};
  var mapByTenExact = {};
  var mapByTenNoAcc = {};
  staffList.forEach(function (s) {
    if (s.id) mapById[s.id.toLowerCase()] = s.id;
    if (s.ma_nv) mapByMa[s.ma_nv.toLowerCase()] = s.id;
    if (s.ho_ten) {
      mapByTenExact[s.ho_ten.replace(/\s+/g, " ").trim().toLowerCase()] = s.id;
      mapByTenNoAcc[removeAccentsStr_(s.ho_ten)] = s.id;
    }
  });

  function resolveStaffIds(rawText) {
    var txt = String(rawText || "").trim();
    if (!txt) return { value: "", unmatched: [] };
    var parts = txt.split(/[,;]+/).map(function (p) { return p.trim(); }).filter(Boolean);
    var resolved = [];
    var unmatched = [];
    parts.forEach(function (part) {
      var low = part.replace(/\s+/g, " ").trim().toLowerCase();
      var noAcc = removeAccentsStr_(part);
      var foundId = mapById[low] || mapByMa[low] || mapByTenExact[low] || mapByTenNoAcc[noAcc] || "";

      // Thử tách mã trong ngoặc nếu có dạng "Tên (NV001: 100.000đ/5%)" hoặc "Tên (NV001)"
      if (!foundId) {
        var mParen = part.match(/\(([^):]+)(?::|\))/);
        if (mParen && mParen[1]) {
          var codeInParen = mParen[1].trim().toLowerCase();
          foundId = mapById[codeInParen] || mapByMa[codeInParen] || "";
        }
      }
      if (!foundId) {
        var nameOnly = part.replace(/\([^)]*\)/g, "").replace(/\s+/g, " ").trim();
        if (nameOnly) {
          foundId = mapByTenExact[nameOnly.toLowerCase()] || mapByTenNoAcc[removeAccentsStr_(nameOnly)] || "";
        }
      }

      if (foundId) {
        if (resolved.indexOf(foundId) < 0) resolved.push(foundId);
      } else {
        unmatched.push(part);
        if (resolved.indexOf(part) < 0) resolved.push(part);
      }
    });
    return { value: resolved.join(", "), unmatched: unmatched };
  }

  var rowsMigrated = 0;
  var deletedCols = [];
  var unmatchedNames = [];

  if (shGd && shGd.getLastRow() >= 1) {
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["nv_hoa_hong", "ti_le_hoa_hong", "tien_hoa_hong"]);
    var lastColGd = shGd.getLastColumn();
    var lastRowGd = shGd.getLastRow();
    var headGd = shGd.getRange(1, 1, 1, lastColGd).getValues()[0].map(function (h) { return normKey_(h); });

    var cOldNv = headGd.indexOf("nguoi_dam_nhan");
    var cOldPct = headGd.indexOf("ty_le_hh");
    var cNewNv = headGd.indexOf("nv_hoa_hong");
    var cNewPct = headGd.indexOf("ti_le_hoa_hong");

    if (lastRowGd >= 2 && (cOldNv >= 0 || cOldPct >= 0 || cNewNv >= 0)) {
      var valsGd = shGd.getRange(2, 1, lastRowGd - 1, lastColGd).getValues();
      var gdNvDirty = false;
      var gdPctDirty = false;

      for (var r = 0; r < valsGd.length; r++) {
        var rowGd = valsGd[r];
        var oldNvVal = cOldNv >= 0 ? String(rowGd[cOldNv] || "").trim() : "";
        var curNewNvVal = cNewNv >= 0 ? String(rowGd[cNewNv] || "").trim() : "";
        var srcNv = curNewNvVal || oldNvVal;

        if (cNewNv >= 0 && srcNv) {
          var resNv = resolveStaffIds(srcNv);
          if (resNv.unmatched.length) {
            resNv.unmatched.forEach(function (u) {
              if (unmatchedNames.indexOf(u) < 0) unmatchedNames.push(u);
            });
          }
          if (resNv.value !== curNewNvVal) {
            rowGd[cNewNv] = resNv.value;
            gdNvDirty = true;
            rowsMigrated++;
          }
        }

        if (cOldPct >= 0 && cNewPct >= 0) {
          var oldPctVal = rowGd[cOldPct];
          var curNewPctVal = rowGd[cNewPct];
          if ((curNewPctVal === "" || curNewPctVal === null || curNewPctVal === undefined) &&
              oldPctVal !== "" && oldPctVal !== null && oldPctVal !== undefined) {
            rowGd[cNewPct] = oldPctVal;
            gdPctDirty = true;
          }
        }
      }

      if (gdNvDirty && cNewNv >= 0) {
        shGd.getRange(2, cNewNv + 1, valsGd.length, 1).setValues(valsGd.map(function (r) { return [r[cNewNv]]; }));
      }
      if (gdPctDirty && cNewPct >= 0) {
        shGd.getRange(2, cNewPct + 1, valsGd.length, 1).setValues(valsGd.map(function (r) { return [r[cNewPct]]; }));
      }
    }

    // Xóa các cột cũ không còn dùng trong DB_GIAO_DICH (xóa từ phải sang trái để không lệch chỉ số)
    var colsToDelete = [];
    if (cOldNv >= 0) colsToDelete.push({ idx: cOldNv, name: "nguoi_dam_nhan" });
    if (cOldPct >= 0) colsToDelete.push({ idx: cOldPct, name: "ty_le_hh" });
    colsToDelete.sort(function (a, b) { return b.idx - a.idx; });
    colsToDelete.forEach(function (col) {
      shGd.deleteColumn(col.idx + 1);
      deletedCols.push(col.name);
    });

    if (gdNvDirty || gdPctDirty || deletedCols.length > 0) {
      bumpVer_("DB_GIAO_DICH");
    }
  }

  var remainingCols = shGd ? shGd.getRange(1, 1, 1, shGd.getLastColumn()).getValues()[0] : [];
  return {
    ok: true,
    staffBackfilled: staffBackfilled,
    rowsMigrated: rowsMigrated,
    unmatchedNames: unmatchedNames,
    deletedCols: deletedCols,
    remainingCols: remainingCols
  };
}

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
  return { ok: true, mode: "live", version: APP_VERSION, build_date: APP_BUILD_DATE };
}

function apiInitDatabaseSchema() {
  return ensureDatabaseSchema_();
}

var DASHBOARD_EXPENSE_GROUPS_ = [
  { code: "BHXH", label: "BHXH" },
  { code: "LUONG", label: "Lương" },
  { code: "THUE", label: "Thuế" },
  { code: "VAN_HANH", label: "Vận hành" }
];

var DASHBOARD_EXPENSE_GROUP_LABELS_ = {
  BHXH: "BHXH",
  LUONG: "Lương",
  THUE: "Thuế",
  VAN_HANH: "Vận hành"
};

var DASHBOARD_DEFAULT_HANG_MUC_ = {
  KE_TOAN: "Kế toán",
  GPKD: "GPKD",
  HOA_HONG: "Hoa hồng",
  THU_KHAC: "Thu khác"
};

function buildExpenseCategoryLookup_(dmCatList) {
  var list = Array.isArray(dmCatList) ? dmCatList : getExpenseCategoriesList_();
  var lookup = {
    categories: [],
    byCode: {},
    byGroupAndCode: {},
    byGroupAndName: {},
    byName: {}
  };
  list.forEach(function (c) {
    var code = String(c.ma || "").trim();
    var label = String(c.ten || code).trim() || code;
    var group = String(c.nhom_chi_phi || "VAN_HANH").trim().toUpperCase() || "VAN_HANH";
    if (!code) return;
    var obj = { code: code, label: label, group: group };
    lookup.categories.push(obj);
    var uCode = code.toUpperCase();
    var nName = normalizeSearch_(label);
    if (!lookup.byCode[uCode]) lookup.byCode[uCode] = obj;
    lookup.byGroupAndCode[group + "|" + uCode] = obj;
    if (nName) {
      lookup.byGroupAndName[group + "|" + nName] = obj;
      if (!lookup.byName[nName]) lookup.byName[nName] = obj;
    }
  });
  return lookup;
}

function resolveExpenseCatCode_(r, catLookup, normGroup) {
  var lookup = catLookup || buildExpenseCategoryLookup_();
  var group = normGroup || normalizeExpenseGroup_(r || {});
  var rawLoai = String((r && r.loai_chi_phi) || "").trim();
  if (rawLoai) {
    var uRaw = rawLoai.toUpperCase();
    var nRaw = normalizeSearch_(rawLoai);
    var hit = lookup.byGroupAndCode[group + "|" + uRaw]
      || lookup.byGroupAndName[group + "|" + nRaw];
    if (!hit) {
      var candByCode = lookup.byCode[uRaw];
      var candByName = lookup.byName[nRaw];
      if (candByCode && (!group || candByCode.group === group)) hit = candByCode;
      else if (candByName && (!group || candByName.group === group)) hit = candByName;
    }
    if (hit) return hit.code;

    var baseCode = /^[A-Za-z0-9_]+$/.test(rawLoai)
      ? uRaw
      : removeAccentsStr_(rawLoai).toUpperCase().replace(/[^A-Z0-9]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 32);
    if (!baseCode) baseCode = group + "_KHAC";
    var finalCode = baseCode;
    if (lookup.byCode[finalCode] && group && lookup.byCode[finalCode].group !== group) {
      finalCode = group + "__" + baseCode;
    }
    var suffix = 1;
    while (lookup.byCode[finalCode] && group && lookup.byCode[finalCode].group !== group) {
      suffix++;
      finalCode = group + "__" + baseCode + "_" + suffix;
    }
    if (!lookup.byGroupAndCode[group + "|" + finalCode]) {
      var customObj = { code: finalCode, label: rawLoai, group: group };
      lookup.categories.push(customObj);
      lookup.byCode[finalCode] = customObj;
      lookup.byGroupAndCode[group + "|" + finalCode] = customObj;
      if (nRaw) lookup.byGroupAndName[group + "|" + nRaw] = customObj;
    }
    return finalCode;
  }

  var fallbackCode = group + "_KHAC";
  if (!lookup.byGroupAndCode[group + "|" + fallbackCode]) {
    var grpLbl = DASHBOARD_EXPENSE_GROUP_LABELS_[group] || group;
    var fbObj = { code: fallbackCode, label: "Khác (" + grpLbl + ")", group: group };
    lookup.categories.push(fbObj);
    if (!lookup.byCode[fallbackCode]) lookup.byCode[fallbackCode] = fbObj;
    lookup.byGroupAndCode[group + "|" + fallbackCode] = fbObj;
  }
  return fallbackCode;
}

function buildMonthlyCollectedSeries_(thuRows, chiRows, fromD, toD) {
  if (chiRows instanceof Date) {
    toD = fromD;
    fromD = chiRows;
    chiRows = [];
  }
  var startY = fromD.getFullYear(), startM = fromD.getMonth();
  var endY = toD.getFullYear(), endM = toD.getMonth();
  if (startY > endY || (startY === endY && startM > endM)) {
    var tmpY = startY, tmpM = startM;
    startY = endY; startM = endM;
    endY = tmpY; endM = tmpM;
  }
  var multiYear = startY !== endY;
  var buckets = [];
  var bucketMap = {};
  var curY = startY, curM = startM;
  var guard = 0;
  while ((curY < endY || (curY === endY && curM <= endM)) && guard < 36) {
    guard++;
    var key = curY + "-" + ("0" + (curM + 1)).slice(-2);
    var lbl = multiYear ? ("T" + (curM + 1) + "/" + String(curY).slice(-2)) : ("T" + (curM + 1));
    var item = {
      key: key,
      label: lbl,
      fullLabel: "Tháng " + (curM + 1) + "/" + curY,
      amount: 0,
      expense: 0,
      profit: 0
    };
    buckets.push(item);
    bucketMap[key] = item;
    curM++;
    if (curM > 11) { curM = 0; curY++; }
  }
  (thuRows || []).forEach(function (item) {
    if (!item.d || item.d < fromD || item.d > toD) return;
    var k = item.d.getFullYear() + "-" + ("0" + (item.d.getMonth() + 1)).slice(-2);
    if (bucketMap[k]) bucketMap[k].amount += item.amt;
  });
  (chiRows || []).forEach(function (item) {
    if (!item.d || item.d < fromD || item.d > toD) return;
    var k = item.d.getFullYear() + "-" + ("0" + (item.d.getMonth() + 1)).slice(-2);
    if (bucketMap[k]) bucketMap[k].expense += item.amt;
  });
  buckets.forEach(function (b) {
    b.profit = b.amount - b.expense;
  });
  return buckets;
}

function buildMonthlyAnalyticsSeries_(thuRows, chiRows, fromD, toD, meta) {
  var expGroups = (meta && Array.isArray(meta.expenseGroups)) ? meta.expenseGroups : DASHBOARD_EXPENSE_GROUPS_.slice();
  var expCats = (meta && Array.isArray(meta.expenseCategories)) ? meta.expenseCategories : [];
  var revCats = (meta && Array.isArray(meta.revenueCategories)) ? meta.revenueCategories : Object.keys(DASHBOARD_DEFAULT_HANG_MUC_).map(function (c) {
    return { code: c, label: DASHBOARD_DEFAULT_HANG_MUC_[c] };
  });

  var startY = fromD.getFullYear(), startM = fromD.getMonth();
  var endY = toD.getFullYear(), endM = toD.getMonth();
  if (startY > endY || (startY === endY && startM > endM)) {
    var tmpY = startY, tmpM = startM;
    startY = endY; startM = endM;
    endY = tmpY; endM = tmpM;
  }
  var multiYear = startY !== endY;
  var buckets = [];
  var bucketMap = {};
  var curY = startY, curM = startM;
  var guard = 0;
  while ((curY < endY || (curY === endY && curM <= endM)) && guard < 36) {
    guard++;
    var key = curY + "-" + ("0" + (curM + 1)).slice(-2);
    var lbl = multiYear ? ("T" + (curM + 1) + "/" + String(curY).slice(-2)) : ("T" + (curM + 1));
    var chiByGroup = {};
    expGroups.forEach(function (g) { chiByGroup[g.code] = 0; });
    var chiByCat = {};
    expCats.forEach(function (c) { chiByCat[c.code] = 0; });
    var thuByCat = {};
    revCats.forEach(function (r) { thuByCat[r.code] = 0; });

    var item = {
      key: key,
      label: lbl,
      fullLabel: "Tháng " + (curM + 1) + "/" + curY,
      chiByGroup: chiByGroup,
      chiByCat: chiByCat,
      thuByCat: thuByCat,
      chi_bhxh: 0,
      chi_luong: 0,
      chi_thue: 0,
      chi_van_hanh: 0,
      chi_khac: 0,
      thu_gpkd: 0,
      thu_hoa_hong: 0,
      thu_ke_toan: 0,
      thu_khac: 0,
      tong_thu: 0,
      tong_chi: 0,
      chenh_lech: 0,
      amount: 0
    };
    buckets.push(item);
    bucketMap[key] = item;
    curM++;
    if (curM > 11) { curM = 0; curY++; }
  }
  (thuRows || []).forEach(function (item) {
    if (!item.d || item.d < fromD || item.d > toD) return;
    var k = item.d.getFullYear() + "-" + ("0" + (item.d.getMonth() + 1)).slice(-2);
    var b = bucketMap[k];
    if (!b) return;
    var hm = String(item.hang_muc || "KE_TOAN").trim().toUpperCase() || "KE_TOAN";
    if (!Object.prototype.hasOwnProperty.call(b.thuByCat, hm)) b.thuByCat[hm] = 0;
    b.thuByCat[hm] += item.amt;
    if (hm === "GPKD") b.thu_gpkd += item.amt;
    else if (hm === "HOA_HONG") b.thu_hoa_hong += item.amt;
    else if (hm === "KE_TOAN") b.thu_ke_toan += item.amt;
    else b.thu_khac += item.amt;
    b.tong_thu += item.amt;
    b.amount += item.amt;
  });
  (chiRows || []).forEach(function (item) {
    if (!item.d || item.d < fromD || item.d > toD) return;
    var k = item.d.getFullYear() + "-" + ("0" + (item.d.getMonth() + 1)).slice(-2);
    var b = bucketMap[k];
    if (!b) return;
    var g = String(item.nhom || "VAN_HANH").trim().toUpperCase() || "VAN_HANH";
    var catCode = String(item.ma_loai || (g + "_KHAC")).trim() || (g + "_KHAC");
    if (!Object.prototype.hasOwnProperty.call(b.chiByGroup, g)) b.chiByGroup[g] = 0;
    if (!Object.prototype.hasOwnProperty.call(b.chiByCat, catCode)) b.chiByCat[catCode] = 0;
    b.chiByGroup[g] += item.amt;
    b.chiByCat[catCode] += item.amt;
    if (g === "BHXH") b.chi_bhxh += item.amt;
    else if (g === "LUONG") b.chi_luong += item.amt;
    else if (g === "THUE") b.chi_thue += item.amt;
    else if (g === "VAN_HANH") b.chi_van_hanh += item.amt;
    else b.chi_khac += item.amt;
    b.tong_chi += item.amt;
  });
  buckets.forEach(function (b) {
    b.chenh_lech = b.tong_thu - b.tong_chi;
  });
  return buckets;
}

function apiGetDashboard(params) {
  params = params || {};
  var auth = requirePermission_(params, "dashboard", "view");
  if (auth.error) return auth;
  var gd = getSheetObjects_("DB_GIAO_DICH");
  var cp = getSheetObjects_("DB_CHI_PHI");
  var now = new Date();
  var yr = now.getFullYear();
  var mo = now.getMonth();
  var today = new Date(yr, mo, now.getDate());

  var parseBound = function (val, fallback) {
    var d = parseDmy_(val);
    return d || fallback;
  };
  var normRange = function (fromD, toD) {
    return fromD <= toD ? [fromD, toD] : [toD, fromD];
  };

  var kpiRange = normRange(
    parseBound(params.kpi_tu_ngay, new Date(yr, 0, 1)),
    parseBound(params.kpi_den_ngay, new Date(yr, 11, 31))
  );
  var kpiFrom = kpiRange[0], kpiTo = kpiRange[1];
  var prevKpiFrom = new Date(kpiFrom.getFullYear() - 1, kpiFrom.getMonth(), kpiFrom.getDate());
  var prevKpiTo = new Date(kpiTo.getFullYear() - 1, kpiTo.getMonth(), kpiTo.getDate());

  var chartRange = normRange(
    parseBound(params.chart_tu_ngay, new Date(yr, 0, 1)),
    parseBound(params.chart_den_ngay, new Date(yr, 11, 31))
  );
  var topRange = normRange(
    parseBound(params.top_tu_ngay, new Date(yr, 0, 1)),
    parseBound(params.top_den_ngay, today)
  );
  var analyticsRange = normRange(
    parseBound(params.analytics_tu_ngay, new Date(yr, 0, 1)),
    parseBound(params.analytics_den_ngay, new Date(yr, 11, 31))
  );

  var custById = {};
  var custByMa = {};
  (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
    var cId = String(k.id || "").trim();
    var cMa = String(k.ma_kh || "").trim();
    var obj = {
      id: cId,
      ma_kh: cMa,
      ten: String(k.ten_kh || ""),
      mst: String(k.mst || ""),
      logo_url: String(k.logo_url || "").trim(),
      _hidden: !!k._hidden
    };
    if (cId && (!custById[cId] || !obj._hidden)) custById[cId] = obj;
    if (cMa && (!custByMa[cMa] || !obj._hidden)) custByMa[cMa] = obj;
  });

  var revenue = 0, prevRevenue = 0;
  var debtByKh = {};
  var thuRows = [];
  var revByCatPeriod = {};
  var seenHangMucAll = {};
  var topByKh = {};

  gd.forEach(function (r) {
    if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
    var d = parseDmy_(r.ngay);
    if (!d) return;
    var amt = Number(r.so_tien) || 0;
    var lg = String(r.loai_gd || "").trim().toUpperCase();
    var isNo = lg === "PHAT_SINH";
    var isThu = lg.indexOf("THU") === 0 || lg === "TAM_UNG";
    var rawMa = String(r.ma_kh || "").trim();
    var rawKhId = String(r.kh_id || "").trim();
    var cust = (rawKhId && custById[rawKhId]) || (rawMa && custByMa[rawMa]) || null;
    var ma = (cust && cust.ma_kh) ? cust.ma_kh : rawMa;

    if (isNo) {
      if (d <= kpiTo) debtByKh[ma] = (debtByKh[ma] || 0) + amt;
    } else if (isThu) {
      if (d <= kpiTo) debtByKh[ma] = (debtByKh[ma] || 0) - amt;
      var hmCode = String(r.hang_muc || "KE_TOAN").trim().toUpperCase() || "KE_TOAN";
      seenHangMucAll[hmCode] = true;
      thuRows.push({ d: d, amt: amt, ma: ma, hang_muc: hmCode });
      if (d >= kpiFrom && d <= kpiTo) {
        revenue += amt;
        revByCatPeriod[hmCode] = (revByCatPeriod[hmCode] || 0) + amt;
      }
      if (d >= prevKpiFrom && d <= prevKpiTo) prevRevenue += amt;
      if (d >= topRange[0] && d <= topRange[1] && amt > 0) {
        var key = ma || "__UNKNOWN__";
        if (!topByKh[key]) {
          var info = cust || custByMa[ma] || {};
          topByKh[key] = {
            ma_kh: ma,
            ten: info.ten || String(r.noi_dung || ma || "Khách lẻ"),
            mst: info.mst || "",
            logo_url: info.logo_url || "",
            txCount: 0,
            amount: 0
          };
        }
        topByKh[key].txCount += 1;
        topByKh[key].amount += amt;
      }
    }
  });

  var receivables = 0, unpaid = 0;
  var debtorList = [];
  Object.keys(debtByKh).forEach(function (k) {
    if (debtByKh[k] > 0) {
      receivables += debtByKh[k];
      unpaid++;
      if (k) {
        var c = custByMa[k] || custById[k] || {};
        debtorList.push({
          ma_kh: c.ma_kh || k,
          ten: c.ten || k,
          mst: c.mst || "",
          logo_url: c.logo_url || "",
          debt: debtByKh[k]
        });
      }
    }
  });
  var topDebtors = debtorList
    .sort(function (a, b) { return b.debt - a.debt; })
    .slice(0, 5);

  var expense = 0, prevExpense = 0;
  var chiRows = [];
  var expByGrpPeriod = {};
  var seenExpGroups = {};
  var expCatLookup = buildExpenseCategoryLookup_(getExpenseCategoriesList_());

  cp.forEach(function (r) {
    if (r.da_xoa === true || String(r.da_xoa).toUpperCase() === "TRUE") return;
    var st = String(r.trang_thai || "").trim().toUpperCase();
    if (st === "CHO_CHI") return;
    var eff = resolveExpenseDate_(r);
    if (!eff.date) return;
    var amt = Number(r.so_tien) || 0;
    if (amt <= 0) {
      amt = (Number(r.chi_luong) || 0) + (Number(r.chi_bhxh) || 0) + (Number(r.chi_thue) || 0) + (Number(r.chi_khac) || 0);
    }
    var nhom = normalizeExpenseGroup_(r);
    var maLoai = resolveExpenseCatCode_(r, expCatLookup, nhom);
    seenExpGroups[nhom] = true;
    chiRows.push({ d: eff.date, amt: amt, nhom: nhom, ma_loai: maLoai });
    if (eff.date >= kpiFrom && eff.date <= kpiTo) {
      expense += amt;
      expByGrpPeriod[nhom] = (expByGrpPeriod[nhom] || 0) + amt;
    }
    if (eff.date >= prevKpiFrom && eff.date <= prevKpiTo) {
      prevExpense += amt;
    }
  });

  var profit = revenue - expense;
  var prevProfit = prevRevenue - prevExpense;
  var yoy = prevRevenue > 0 ? Math.round((revenue - prevRevenue) / prevRevenue * 1000) / 10 : null;
  var expenseYoY = prevExpense > 0 ? Math.round((expense - prevExpense) / prevExpense * 1000) / 10 : null;
  var profitYoY = prevProfit !== 0 ? Math.round((profit - prevProfit) / Math.abs(prevProfit) * 1000) / 10 : null;

  var topCustomers = Object.keys(topByKh).map(function (k) { return topByKh[k]; })
    .sort(function (a, b) { return b.amount - a.amount; })
    .slice(0, 5);

  // Build normalized HANG_MUC map (defaults + DB_DANH_MUC + actual codes in DB_GIAO_DICH)
  var rawHmMap = getDanhMucMap_("HANG_MUC") || {};
  var hmLabelMap = {};
  Object.keys(DASHBOARD_DEFAULT_HANG_MUC_).forEach(function (k) {
    hmLabelMap[k] = DASHBOARD_DEFAULT_HANG_MUC_[k];
  });
  Object.keys(rawHmMap).forEach(function (k) {
    var code = String(k || "").trim().toUpperCase();
    if (!code) return;
    hmLabelMap[code] = String(rawHmMap[k] || code).trim() || code;
  });
  Object.keys(seenHangMucAll).forEach(function (code) {
    if (!hmLabelMap[code]) hmLabelMap[code] = code;
  });

  // Build analyticsMeta
  var expenseGroups = DASHBOARD_EXPENSE_GROUPS_.map(function (g) {
    return { code: g.code, label: g.label };
  });
  var expGroupOrder = {};
  expenseGroups.forEach(function (g, idx) { expGroupOrder[g.code] = idx; });
  Object.keys(seenExpGroups).forEach(function (gCode) {
    if (expGroupOrder[gCode] === undefined) {
      expGroupOrder[gCode] = expenseGroups.length;
      expenseGroups.push({ code: gCode, label: DASHBOARD_EXPENSE_GROUP_LABELS_[gCode] || gCode });
    }
  });

  var expenseCategories = expCatLookup.categories.slice().sort(function (a, b) {
    var ga = expGroupOrder[a.group] !== undefined ? expGroupOrder[a.group] : 999;
    var gb = expGroupOrder[b.group] !== undefined ? expGroupOrder[b.group] : 999;
    return ga - gb;
  });

  var revenueCategories = Object.keys(hmLabelMap).map(function (code) {
    return { code: code, label: hmLabelMap[code] };
  });

  var analyticsMeta = {
    expenseGroups: expenseGroups,
    expenseCategories: expenseCategories,
    revenueCategories: revenueCategories
  };

  // Build breakdown for period kpiFrom..kpiTo
  var revenueByCategory = Object.keys(hmLabelMap).map(function (code) {
    var amt = revByCatPeriod[code] || 0;
    return {
      ma: code,
      ten: hmLabelMap[code],
      amount: amt,
      pct: revenue > 0 ? Math.round((amt / revenue) * 1000) / 10 : 0
    };
  }).sort(function (a, b) { return b.amount - a.amount; });

  var breakdownGroupCodes = ["LUONG", "BHXH", "THUE", "VAN_HANH"];
  Object.keys(expByGrpPeriod).forEach(function (gCode) {
    if (breakdownGroupCodes.indexOf(gCode) < 0) breakdownGroupCodes.push(gCode);
  });
  var expenseByGroup = breakdownGroupCodes.map(function (code) {
    var amt = expByGrpPeriod[code] || 0;
    return {
      ma: code,
      ten: DASHBOARD_EXPENSE_GROUP_LABELS_[code] || code,
      amount: amt,
      pct: expense > 0 ? Math.round((amt / expense) * 1000) / 10 : 0
    };
  }).sort(function (a, b) { return b.amount - a.amount; });

  return {
    revenue: revenue,
    prevRevenue: prevRevenue,
    expense: expense,
    prevExpense: prevExpense,
    profit: profit,
    prevProfit: prevProfit,
    receivables: receivables,
    revenueYoY: yoy,
    expenseYoY: expenseYoY,
    profitYoY: profitYoY,
    unpaidCount: unpaid,
    chartSeries: buildMonthlyCollectedSeries_(thuRows, chiRows, chartRange[0], chartRange[1]),
    breakdown: {
      revenueByCategory: revenueByCategory,
      expenseByGroup: expenseByGroup
    },
    analyticsMeta: analyticsMeta,
    analyticsSeries: buildMonthlyAnalyticsSeries_(thuRows, chiRows, analyticsRange[0], analyticsRange[1], analyticsMeta),
    topCustomers: topCustomers,
    topDebtors: topDebtors
  };
}

function apiGetCustomers(params) {
  params = params || {};
  var auth = requirePermission_(params, [["khach_hang", "view"], ["bieu_phi", "create"], ["bieu_phi", "edit"], ["thu_no", "create"], ["cong_no", "view"], ["nhan_vien", "view"]]);
  if (auth.error) return auth;
  var t0 = Date.now();
  try {
    // Chỉ xóa memo request — cache version vẫn dùng được nếu chưa bumpVer_
    _MEMO_ = {};

    var reqPageSize = Number(params.pageSize) || 0;
    var isPoolReq = params.include_unfollowed &&
      (reqPageSize >= 500 || String(params.pageSize || "").toLowerCase() === "all") &&
      (Number(params.page) || 1) === 1 &&
      !String(params.loai_hinh || "").trim() &&
      !String(params.trang_thai || "").trim() &&
      !String(params.ma_nv || "").trim() &&
      !String(params.q || "").trim();
    var custPoolCacheKey = "";
    if (isPoolReq) {
      custPoolCacheKey = "cust_pool_v1|" + (params.with_filters !== false ? "f1" : "f0") + "|" +
        cacheVer_("DB_KHACH_HANG") + "|" +
        cacheVer_("DB_NHOM_KH") + "|" +
        cacheVer_("DB_DANH_MUC") + "|" +
        cacheVer_("DB_LICH_SU_HOAT_DONG") + "|" +
        cacheVer_("DB_PHI_DV") + "|" +
        cacheVer_("DB_PHAN_CONG") + "|" +
        cacheVer_("DB_NHAN_VIEN") + "|" +
        cacheVer_("DB_GIAO_DICH");
      try {
        var cachedCust = cacheGetChunked_(custPoolCacheKey, 30);
        if (cachedCust) {
          cachedCust._ms = Date.now() - t0;
          return cachedCust;
        }
      } catch (eCustRead) {}
    }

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
        nhan_vien: buildStaffSelectOptions_()
      };
    } else {
      page.filters = null;
    }
    page._ms = Date.now() - t0;
    if (isPoolReq && custPoolCacheKey) {
      try { cachePutChunked_(custPoolCacheKey, page, 180, 30); } catch (eCustWrite) {}
    }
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

function apiGetFilterOptions(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var mapHinh = getDanhMucMap_("LOAI_HINH");
  var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH");
  var mapDv = getDanhMucMap_("LOAI_DV");
  return {
    loai_hinh: Object.keys(mapHinh).map(function (k) { return { ma: k, ten: mapHinh[k] }; }),
    trang_thai: Object.keys(mapTrangThai).map(function (k) { return { ma: k, ten: mapTrangThai[k] }; }),
    loai_dv: Object.keys(mapDv).map(function (k) { return { ma: k, ten: mapDv[k] }; }),
    nhan_vien: buildStaffSelectOptions_()
  };
}

function computeStaffStatus_(n, todayIso) {
  var today = todayIso || Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var lamIso = parseToIsoDate_(n.ngay_vao_lam);
  var nghiIso = parseToIsoDate_(n.ngay_nghi);
  if (nghiIso && nghiIso <= today) return "NGHI_VIEC";
  if (lamIso && lamIso > today) return "CHUA_VAO_LAM";
  if (lamIso || nghiIso) return "DANG_LAM";
  var rawSt = String(n.trang_thai || "DANG_LAM").trim().toUpperCase();
  return (rawSt === "NGHI_VIEC" || rawSt === "NGHỈ VIỆC") ? "NGHI_VIEC" : "DANG_LAM";
}

function buildStaffSelectOptions_() {
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var active = [];
  var resigned = [];
  (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
    var ma = String(n.ma_nv || "").trim();
    if (!ma) return;
    var st = computeStaffStatus_(n, todayIso);
    var isNghi = st === "NGHI_VIEC";
    var item = { ma: ma, ten: String(n.ho_ten || ma), trang_thai: st, nghi: isNghi };
    if (isNghi) resigned.push(item);
    else active.push(item);
  });
  return active.concat(resigned);
}

/** Xây map kiểm tra khách hàng có phân công mới đang hiệu lực cùng vai trò (phục vụ xử lý đúng ngày bàn giao). */
function buildHandoverNewMap_(allPc, todayIso) {
  var map = {};
  (allPc || []).forEach(function (pc) {
    var mk = String(pc.ma_kh || "").trim();
    if (!mk) return;
    var tu = parseToIsoDate_(pc.tu_ngay);
    var den = parseToIsoDate_(pc.den_ngay);
    if (tu && tu > todayIso) return;
    if (den && den <= todayIso) return;
    var vt = String(pc.vai_tro || "").trim().toUpperCase();
    var key = mk + "|" + vt;
    if (!map[key]) map[key] = [];
    map[key].push({ id: String(pc.id || ""), ma_nv: String(pc.ma_nv || "").trim(), tu: tu });
  });
  return map;
}

/** Kiểm tra 1 bản ghi DB_PHAN_CONG có đang hiệu lực tại todayIso hay không. */
function isAssignmentActive_(pc, todayIso, handoverMap) {
  var tu = parseToIsoDate_(pc.tu_ngay);
  var den = parseToIsoDate_(pc.den_ngay);
  if (tu && tu > todayIso) return false;
  if (!den) return true;
  if (den < todayIso) return false;
  // den === todayIso: nếu khách đã có phân công mới cùng vai trò của NV khác bắt đầu <= todayIso thì xem như đã bàn giao
  if (den === todayIso && handoverMap) {
    var mk = String(pc.ma_kh || "").trim();
    var vt = String(pc.vai_tro || "").trim().toUpperCase();
    var pcId = String(pc.id || "");
    var list = handoverMap[mk + "|" + vt] || [];
    var hasSuccessor = list.some(function (x) {
      return x.id !== pcId && (!x.tu || x.tu <= todayIso);
    });
    if (hasSuccessor) return false;
  }
  return true;
}

function apiGetStaff(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var canViewRbac = hasPerm_(auth.user, "nhan_vien", "manage_rbac");
  var canViewStaff = hasPerm_(auth.user, "nhan_vien", "view");
  ensureDatabaseSchema_();
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var raw = getSheetObjects_("DB_NHAN_VIEN") || [];
  var allPc = getSheetObjects_("DB_PHAN_CONG") || [];
  var handoverMap = buildHandoverNewMap_(allPc, todayIso);

  // Đếm số khách hàng đang đảm nhận theo từng nhân viên (khớp ma_nv hoặc id)
  var activeCountMap = {};
  allPc.forEach(function (pc) {
    var pcNv = String(pc.ma_nv || "").trim();
    if (!pcNv) return;
    if (isAssignmentActive_(pc, todayIso, handoverMap)) {
      activeCountMap[pcNv] = (activeCountMap[pcNv] || 0) + 1;
    }
  });

  var counts = { total: raw.length, dang_lam: 0, nghi_viec: 0 };
  var items = raw.map(function (n) {
    var st = computeStaffStatus_(n, todayIso);
    if (st === "NGHI_VIEC") counts.nghi_viec++;
    else if (st === "DANG_LAM") counts.dang_lam++;
    var nvId = String(n.id || "").trim();
    var maNv = String(n.ma_nv || "").trim();
    var khCount = (maNv && activeCountMap[maNv]) || (nvId && activeCountMap[nvId]) || 0;
    var isSelfRow = (nvId && String(auth.user.user_id || "").trim() === nvId) ||
                    (maNv && String(auth.user.ma_nv || "").trim() === maNv);
    var itemObj = {
      id: nvId,
      ma_nv: maNv,
      ho_ten: String(n.ho_ten || ""),
      avatar_url: String(n.avatar_url || "").trim(),
      email: (canViewStaff || isSelfRow) ? String(n.email || "") : "",
      sdt: (canViewStaff || isSelfRow) ? String(n.sdt || "") : "",
      chuc_danh: String(n.chuc_danh || ""),
      ngay_vao_lam: parseToIsoDate_(n.ngay_vao_lam),
      ngay_nghi: parseToIsoDate_(n.ngay_nghi),
      ghi_chu: canViewStaff ? String(n.ghi_chu || "") : "",
      trang_thai: st,
      tong_khach_hang: khCount
    };
    if (canViewStaff || isSelfRow) {
      itemObj.gioi_tinh = String(n.gioi_tinh || "");
      itemObj.ngay_sinh = parseToIsoDate_(n.ngay_sinh);
      itemObj.so_cccd = String(n.so_cccd || "");
      itemObj.ngay_cap_cccd = parseToIsoDate_(n.ngay_cap_cccd);
      itemObj.noi_cap_cccd = String(n.noi_cap_cccd || "");
      itemObj.dia_chi = String(n.dia_chi || "");
      itemObj.bank_code = String(n.bank_code || "");
      itemObj.bank_short_name = String(n.bank_short_name || "");
      itemObj.bank_bin = String(n.bank_bin || "");
      itemObj.bank_logo = String(n.bank_logo || "");
      itemObj.so_tk_nh = String(n.so_tk_nh || "");
      itemObj.chu_tk_nh = String(n.chu_tk_nh || "");
    }
    if (canViewRbac || canViewStaff) {
      itemObj.username = String(n.username || "");
      itemObj.role_code = String(n.role_code || "");
      itemObj.is_active = !(n.is_active === false || String(n.is_active).toUpperCase() === "FALSE");
      itemObj.has_password = !!String(n.password_hash || "").trim();
      itemObj.auth_status = computeStaffAuthStatus_(n);
      itemObj.invite_expires_at = String(n.invite_expires_at || "");
      itemObj.accepted_at = String(n.accepted_at || "");
      itemObj.last_login = n.last_login ? String(n.last_login) : "";
    }
    if (canViewRbac) {
      itemObj.permissions_json = String(n.permissions_json || "");
    }
    return itemObj;
  });
  var filterStatus = String(params.trang_thai || "ALL").trim();
  if (filterStatus && filterStatus !== "ALL") {
    items = items.filter(function (n) { return n.trang_thai === filterStatus; });
  }
  if (params.all) {
    return { items: items, total: items.length, page: 1, pageSize: items.length || 1, totalPages: 1, counts: counts };
  }
  params.searchFields = ["id", "ma_nv", "ho_ten", "email", "sdt", "chuc_danh", "trang_thai"];
  var paged = paginate_(items, params);
  paged.counts = counts;
  return paged;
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

function getCommissionRecords_(mapKh) {
  if (!mapKh) {
    mapKh = {};
    (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
      if (k.ma_kh) mapKh[String(k.ma_kh).trim()] = k;
      if (k.id) mapKh[String(k.id).trim()] = k;
    });
  }

  var records = [];
  var seenGdIds = {};

  // 1. Đọc từ DB_HOA_HONG (ưu tiên nếu có)
  (getSheetObjects_("DB_HOA_HONG") || []).forEach(function (r) {
    if (isRowDeleted_(r)) return;
    var rawNv = String(pick_(r, ["ma_nv", "nv_id", "nv_hoa_hong", "nhan_vien", "id_nv", "nguoi_nhan", "ten_nv"]) || "").trim();
    if (!rawNv) return;
    var tokens = rawNv.split(/[,;]+/).map(function (t) { return t.trim(); }).filter(Boolean);
    if (!tokens.length) return;

    var rawNgay = pick_(r, ["ngay", "ngay_thu", "ngay_hoa_hong", "ngay_phat_sinh", "ngay_tao"]);
    var ngayIso = parseToIsoDate_(rawNgay);
    var thang = parseMonthKey_(pick_(r, ["thang", "ky", "ky_tinh", "thang_tinh"]), ngayIso);
    if (!ngayIso && thang) ngayIso = thang + "-01";

    var maKh = String(pick_(r, ["ma_kh", "kh_id"]) || "").trim();
    var k = mapKh[maKh] || mapKh[String(r.kh_id || "").trim()] || {};
    var tenKh = String(pick_(r, ["ten_kh", "khach_hang"]) || k.ten_kh || maKh || "");

    var soTien = Number(pick_(r, ["so_tien_thu", "so_tien", "tien_thu", "doanh_thu", "tong_tien", "gia_tri"])) || 0;
    var tiLe = Number(pick_(r, ["ti_le_hoa_hong", "ti_le", "phan_tram", "ty_le", "ty_le_hh"])) || 0;
    var rawHh = pick_(r, ["tien_hoa_hong", "hoa_hong", "so_tien_hh", "tien_hh", "hoa_hong_nhan", "thanh_tien"]);
    var tongHh = rawHh !== "" ? (Number(rawHh) || 0) : (tiLe > 0 && soTien > 0 ? Math.round(soTien * tiLe / 100) : 0);
    var chia = tokens.length > 0 ? Math.round(tongHh / tokens.length) : tongHh;

    var gdRef = String(pick_(r, ["gd_id", "ref_id", "ma_gd", "id_giao_dich"]) || "").trim();
    if (gdRef) seenGdIds[gdRef] = true;

    var kyHieu = String(r.ky_hieu || "").trim();
    var soHdRaw = String(pick_(r, ["so_hd", "so_bp", "chung_tu", "so_hoa_don"]) || "").trim();
    var soHd = (kyHieu && soHdRaw && soHdRaw.indexOf(kyHieu) !== 0) ? (kyHieu + "-" + soHdRaw) : soHdRaw;

    records.push({
      id: String(r.id || ""),
      ngay: ngayIso,
      thang: thang,
      staffTokens: tokens,
      ma_kh: maKh,
      ten_kh: tenKh,
      mst: String(k.mst || pick_(r, ["mst", "ma_so_thue"]) || ""),
      so_hd: soHd,
      noi_dung: String(pick_(r, ["noi_dung", "dien_giai", "mo_ta", "dich_vu"]) || ""),
      so_tien: soTien,
      ti_le_hoa_hong: tiLe,
      tong_hoa_hong: tongHh,
      so_nv_chia: tokens.length,
      hoa_hong_nhan: chia,
      trang_thai: String(pick_(r, ["trang_thai", "tinh_trang"]) || ""),
      ngay_chi_tra: parseToIsoDate_(r.ngay_chi_tra),
      gd_id: gdRef,
      ghi_chu: String(pick_(r, ["ghi_chu", "note"]) || ""),
      nguon: "DB_HOA_HONG"
    });
  });

  // 2. Bổ sung từ DB_GIAO_DICH (tránh trùng nếu đã có gd_id/ref_id trong DB_HOA_HONG)
  (getSheetObjects_("DB_GIAO_DICH") || []).forEach(function (gd) {
    if (isRowDeleted_(gd)) return;
    var gdId = String(gd.id || "").trim();
    if (gdId && seenGdIds[gdId]) return;
    var rawNv = String(gd.nv_hoa_hong || "").trim();
    if (!rawNv) return;
    var tokens = rawNv.split(/[,;]+/).map(function (t) { return t.trim(); }).filter(Boolean);
    if (!tokens.length) return;

    var ngayIso = parseToIsoDate_(gd.ngay);
    var thang = ngayIso && ngayIso.length >= 7 ? ngayIso.slice(0, 7) : "";
    var soTien = Number(gd.so_tien) || 0;
    var tongHh = Number(gd.tien_hoa_hong) || 0;
    var tiLe = Number(gd.ti_le_hoa_hong) || 0;
    var chia = tokens.length > 0 ? Math.round(tongHh / tokens.length) : tongHh;
    var k = mapKh[String(gd.ma_kh || "").trim()] || mapKh[String(gd.kh_id || "").trim()] || {};

    records.push({
      id: gdId,
      ngay: ngayIso,
      thang: thang,
      staffTokens: tokens,
      ma_kh: String(gd.ma_kh || ""),
      ten_kh: String(k.ten_kh || gd.ma_kh || ""),
      mst: String(k.mst || gd.mst || ""),
      so_hd: (String(gd.ky_hieu || "") ? String(gd.ky_hieu) + "-" : "") + String(gd.so_hd || ""),
      noi_dung: String(gd.noi_dung || ""),
      so_tien: soTien,
      ti_le_hoa_hong: tiLe,
      tong_hoa_hong: tongHh,
      so_nv_chia: tokens.length,
      hoa_hong_nhan: chia,
      trang_thai: "",
      ghi_chu: String(gd.ghi_chu || ""),
      nguon: "DB_GIAO_DICH"
    });
  });

  return records;
}

function canViewAllCommissions_(user) {
  if (!user) return false;
  if (String(user.role_code || "").toUpperCase() === "ADMIN") return true;
  return hasPerm_(user, "nhan_vien", "manage_rbac");
}

function apiGetCommissionReport(params) {
  params = params || {};
  var auth = requirePermission_(params, [["dashboard", "view"], ["nhan_vien", "view"]]);
  if (auth.error) return auth;
  var canSeeAllComm = canViewAllCommissions_(auth.user);
  var selfId = String((auth.user && auth.user.user_id) || "").trim();
  var selfMa = String((auth.user && auth.user.ma_nv) || "").trim();
  var tuNgay = String(params.tu_ngay || "").trim();
  var denNgay = String(params.den_ngay || "").trim();
  var thangFilter = String(params.thang || "").trim();
  var nvFilterList = Array.isArray(params.ma_nv_list) ? params.ma_nv_list.map(function (x) { return String(x).trim(); }).filter(Boolean) : [];
  if (!canSeeAllComm) {
    nvFilterList = [selfMa, selfId].filter(Boolean);
  }
  var nvFilterSet = {};
  nvFilterList.forEach(function (x) { nvFilterSet[x] = true; });
  var hasNvFilter = !canSeeAllComm || nvFilterList.length > 0;

  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var staffRaw = getSheetObjects_("DB_NHAN_VIEN") || [];
  var staffList = [];
  var staffLookup = {};
  staffRaw.forEach(function (n) {
    if (n.da_xoa === true || String(n.da_xoa).toUpperCase() === "TRUE") return;
    var id = String(n.id || "").trim();
    var ma = String(n.ma_nv || "").trim();
    var hoTen = String(n.ho_ten || "").trim();
    var obj = {
      id: id,
      ma_nv: ma || id,
      ho_ten: hoTen || ma || id,
      chuc_danh: String(n.chuc_danh || ""),
      trang_thai: computeStaffStatus_(n, todayIso)
    };
    staffList.push(obj);
    if (id) staffLookup[id] = obj;
    if (ma) staffLookup[ma] = obj;
    if (hoTen) staffLookup[normalizeSearch_(hoTen)] = obj;
  });

  var allComm = getCommissionRecords_();
  var monthSet = {};
  var groupMap = {};
  var totals = { so_giao_dich: 0, tong_tien_thu: 0, tong_hoa_hong: 0 };
  var matchedStaffSet = {};

  allComm.forEach(function (c) {
    if (c.thang) monthSet[c.thang] = true;
    if (thangFilter && c.thang !== thangFilter) return;
    if (tuNgay && c.ngay && c.ngay < tuNgay) return;
    if (denNgay && c.ngay && c.ngay > denNgay) return;

    c.staffTokens.forEach(function (tok) {
      var st = staffLookup[tok] || staffLookup[normalizeSearch_(tok)] || { id: tok, ma_nv: tok, ho_ten: tok, chuc_danh: "" };
      if (hasNvFilter && !nvFilterSet[st.ma_nv] && !nvFilterSet[st.id]) return;

      var mKey = (c.thang || "Không rõ") + "|" + st.ma_nv;
      if (!groupMap[mKey]) {
        groupMap[mKey] = {
          thang: c.thang || "—",
          id: st.id,
          ma_nv: st.ma_nv,
          ho_ten: st.ho_ten,
          chuc_danh: st.chuc_danh,
          so_giao_dich: 0,
          tong_tien_thu: 0,
          tong_hoa_hong: 0,
          details: []
        };
      }
      groupMap[mKey].so_giao_dich += 1;
      groupMap[mKey].tong_tien_thu += c.so_tien;
      groupMap[mKey].tong_hoa_hong += c.hoa_hong_nhan;
      groupMap[mKey].details.push({
        id: c.id,
        ngay: c.ngay,
        ma_kh: c.ma_kh,
        ten_kh: c.ten_kh,
        mst: c.mst || "",
        so_hd: c.so_hd || "",
        noi_dung: c.noi_dung || "",
        so_tien: c.so_tien,
        ti_le_hoa_hong: c.ti_le_hoa_hong,
        tong_hoa_hong: c.tong_hoa_hong,
        so_nv_chia: c.so_nv_chia,
        hoa_hong_nhan: c.hoa_hong_nhan
      });

      totals.so_giao_dich += 1;
      totals.tong_tien_thu += c.so_tien;
      totals.tong_hoa_hong += c.hoa_hong_nhan;
      matchedStaffSet[st.ma_nv] = true;
    });
  });

  var items = Object.keys(groupMap).map(function (k) {
    var g = groupMap[k];
    g.details.sort(function (a, b) {
      if ((b.ngay || "") !== (a.ngay || "")) return (b.ngay || "").localeCompare(a.ngay || "");
      return (a.ten_kh || "").localeCompare(b.ten_kh || "");
    });
    return g;
  });
  items.sort(function (a, b) {
    if (b.thang !== a.thang) return b.thang.localeCompare(a.thang);
    if (b.tong_hoa_hong !== a.tong_hoa_hong) return b.tong_hoa_hong - a.tong_hoa_hong;
    return a.ho_ten.localeCompare(b.ho_ten);
  });

  totals.so_nhan_vien = Object.keys(matchedStaffSet).length;
  var availableMonths = Object.keys(monthSet).sort(function (a, b) { return b.localeCompare(a); });

  return {
    ok: true,
    items: items,
    totals: totals,
    staffList: canSeeAllComm ? staffList : staffList.filter(function (s) {
      return (selfId && s.id === selfId) || (selfMa && s.ma_nv === selfMa);
    }),
    restricted_to_self: !canSeeAllComm,
    availableMonths: availableMonths
  };
}

/** Lấy dữ liệu phân công đang đảm nhận gom theo từng nhân viên phục vụ xuất Excel nhiều sheet. */
function apiGetStaffExportData(params) {
  params = params || {};
  var auth = requirePermission_(params, "nhan_vien", "view");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");

  var mapKh = {};
  (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh).trim()] = k;
    if (k.id) mapKh[String(k.id).trim()] = k;
  });

  var mapVaiTro = getDanhMucMap_("VAI_TRO");
  var allPc = getSheetObjects_("DB_PHAN_CONG") || [];
  var handoverMap = buildHandoverNewMap_(allPc, todayIso);
  var includeEnded = !!params.include_ended;

  var byNv = {};
  allPc.forEach(function (pc) {
    var pcNv = String(pc.ma_nv || "").trim();
    if (!pcNv) return;
    var isActive = isAssignmentActive_(pc, todayIso, handoverMap);
    if (!includeEnded && !isActive) return;
    var k = mapKh[String(pc.ma_kh || "").trim()] || mapKh[String(pc.kh_id || "").trim()] || {};
    var item = {
      id: String(pc.id || ""),
      ma_kh: String(pc.ma_kh || ""),
      ten_kh: String(k.ten_kh || pc.ma_kh || ""),
      mst: String(k.mst || ""),
      vai_tro: String(pc.vai_tro || ""),
      vai_tro_ten: lookupTen_(mapVaiTro, pc.vai_tro),
      tu_ngay: parseToIsoDate_(pc.tu_ngay),
      den_ngay: parseToIsoDate_(pc.den_ngay),
      dang_dam_nhan: isActive,
      ghi_chu: String(pc.ghi_chu || "")
    };
    if (!byNv[pcNv]) byNv[pcNv] = [];
    byNv[pcNv].push(item);
  });

  Object.keys(byNv).forEach(function (k) {
    byNv[k].sort(function (a, b) {
      if (a.dang_dam_nhan !== b.dang_dam_nhan) return a.dang_dam_nhan ? -1 : 1;
      return String(a.ma_kh || "").localeCompare(String(b.ma_kh || ""));
    });
  });

  return { ok: true, assignments_by_nv: byNv };
}

function apiGetStaffDetail(params) {
  params = params || {};
  var auth = requirePermission_(params, "nhan_vien", "view");
  if (auth.error) return auth;
  var key = String(params.id || params.ma_nv || "").trim();
  if (!key) return { error: "Thiếu mã nhân viên" };
  ensureDatabaseSchema_();
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var staffList = getSheetObjects_("DB_NHAN_VIEN") || [];
  var found = staffList.filter(function (n) {
    return String(n.id || "").trim() === key || String(n.ma_nv || "").trim() === key;
  })[0];
  if (!found) return { error: "Không tìm thấy nhân viên: " + key };

  var nvId = String(found.id || "").trim();
  var maNv = String(found.ma_nv || "").trim();
  var staff = {
    id: nvId,
    ma_nv: maNv,
    ho_ten: String(found.ho_ten || ""),
    avatar_url: String(found.avatar_url || "").trim(),
    email: String(found.email || ""),
    sdt: String(found.sdt || ""),
    gioi_tinh: String(found.gioi_tinh || ""),
    ngay_sinh: parseToIsoDate_(found.ngay_sinh),
    so_cccd: String(found.so_cccd || ""),
    ngay_cap_cccd: parseToIsoDate_(found.ngay_cap_cccd),
    noi_cap_cccd: String(found.noi_cap_cccd || ""),
    dia_chi: String(found.dia_chi || ""),
    bank_code: String(found.bank_code || ""),
    bank_short_name: String(found.bank_short_name || ""),
    bank_bin: String(found.bank_bin || ""),
    bank_logo: String(found.bank_logo || ""),
    so_tk_nh: String(found.so_tk_nh || ""),
    chu_tk_nh: String(found.chu_tk_nh || ""),
    chuc_danh: String(found.chuc_danh || ""),
    ngay_vao_lam: parseToIsoDate_(found.ngay_vao_lam),
    ngay_nghi: parseToIsoDate_(found.ngay_nghi),
    ghi_chu: String(found.ghi_chu || ""),
    trang_thai: computeStaffStatus_(found, todayIso)
  };

  var khTuNgay = String(params.kh_tu_ngay || "").trim();
  var khDenNgay = String(params.kh_den_ngay || "").trim();
  var hhThang = String(params.hh_thang || "").trim();
  var hhTuNgay = String(params.hh_tu_ngay || "").trim();
  var hhDenNgay = String(params.hh_den_ngay || "").trim();

  var mapNv = {};
  staffList.forEach(function (n) {
    var nInfo = {
      id: String(n.id || "").trim(),
      ma_nv: String(n.ma_nv || "").trim(),
      ho_ten: String(n.ho_ten || n.ma_nv || "").trim()
    };
    if (nInfo.id) mapNv[nInfo.id] = nInfo;
    if (nInfo.ma_nv) mapNv[nInfo.ma_nv] = nInfo;
  });

  var mapKh = {};
  var rawKhAll = getSheetObjects_("DB_KHACH_HANG", true) || [];
  rawKhAll.forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh).trim()] = k;
    if (k.id) mapKh[String(k.id).trim()] = k;
  });

  // 1. Đọc DB_PHAN_CONG một lần: tổng hợp NV đảm nhận theo KH + danh sách của NV hiện tại
  var allPc = getSheetObjects_("DB_PHAN_CONG") || [];
  var handoverMap = buildHandoverNewMap_(allPc, todayIso);
  var pcByKh = {};
  var activeCountByNv = {};
  allPc.forEach(function (pc) {
    if (!isAssignmentActive_(pc, todayIso, handoverMap)) return;
    var pcNvKey = String(pc.ma_nv || "").trim();
    if (pcNvKey) activeCountByNv[pcNvKey] = (activeCountByNv[pcNvKey] || 0) + 1;
    var kObj = mapKh[String(pc.ma_kh || "").trim()] || mapKh[String(pc.kh_id || "").trim()];
    var kKey = (kObj && kObj.ma_kh) ? String(kObj.ma_kh).trim() : String(pc.ma_kh || "").trim();
    if (!kKey) return;
    if (!pcByKh[kKey]) pcByKh[kKey] = { nv_chinh: null, nv_phu: [] };
    var nvInfo = mapNv[pcNvKey] || { id: "", ma_nv: pcNvKey, ho_ten: pcNvKey };
    var entry = { id: nvInfo.id, ma_nv: nvInfo.ma_nv, ho_ten: nvInfo.ho_ten };
    var role = String(pc.vai_tro || "").trim().toUpperCase();
    if (role === "CHINH") {
      if (!pcByKh[kKey].nv_chinh) pcByKh[kKey].nv_chinh = entry;
    } else {
      var existsPhu = pcByKh[kKey].nv_phu.some(function (x) {
        return (entry.ma_nv && x.ma_nv === entry.ma_nv) || (entry.id && x.id === entry.id);
      });
      if (!existsPhu) pcByKh[kKey].nv_phu.push(entry);
    }
  });

  var activeStaffOptions = staffList.filter(function (n) {
    var st = computeStaffStatus_(n, todayIso);
    return st !== "NGHI_VIEC";
  }).map(function (n) {
    var sId = String(n.id || "").trim();
    var sMa = String(n.ma_nv || "").trim();
    var cnt = (sMa && activeCountByNv[sMa]) || (sId && activeCountByNv[sId]) || 0;
    return {
      id: sId,
      ma_nv: sMa,
      ho_ten: String(n.ho_ten || sMa || "").trim(),
      chuc_danh: String(n.chuc_danh || "").trim(),
      tong_khach_hang: cnt
    };
  });

  var allCustomersList = [];
  rawKhAll.forEach(function (k) {
    if (!k._hidden && !k.da_xoa && !isBoTheoDoi_(k.theo_doi)) {
      var mk = String(k.ma_kh || "").trim();
      var holder = pcByKh[mk] || { nv_chinh: null, nv_phu: [] };
      allCustomersList.push({
        ma_kh: mk,
        ten_kh: String(k.ten_kh || ""),
        mst: String(k.mst || ""),
        nv_chinh: holder.nv_chinh,
        nv_phu: holder.nv_phu
      });
    }
  });

  var mapVaiTro = getDanhMucMap_("VAI_TRO");
  var assignments = allPc.filter(function (pc) {
    var pcNv = String(pc.ma_nv || "").trim();
    return (pcNv && (pcNv === maNv || pcNv === nvId));
  }).map(function (pc) {
    var tu = parseToIsoDate_(pc.tu_ngay);
    var den = parseToIsoDate_(pc.den_ngay);
    var k = mapKh[String(pc.ma_kh || "").trim()] || mapKh[String(pc.kh_id || "").trim()] || {};
    var isActive = isAssignmentActive_(pc, todayIso, handoverMap);
    return {
      id: String(pc.id || ""),
      ma_kh: String(pc.ma_kh || ""),
      ten_kh: String(k.ten_kh || pc.ma_kh || ""),
      mst: String(k.mst || ""),
      vai_tro: String(pc.vai_tro || ""),
      vai_tro_ten: lookupTen_(mapVaiTro, pc.vai_tro),
      tu_ngay: tu,
      den_ngay: den,
      ghi_chu: String(pc.ghi_chu || ""),
      bo_theo_doi: isBoTheoDoi_(k.theo_doi),
      dang_dam_nhan: isActive
    };
  }).filter(function (a) {
    if (khTuNgay && a.den_ngay && a.den_ngay < khTuNgay) return false;
    if (khDenNgay && a.tu_ngay && a.tu_ngay > khDenNgay) return false;
    return true;
  });
  assignments.sort(function (a, b) {
    if (a.dang_dam_nhan !== b.dang_dam_nhan) return a.dang_dam_nhan ? -1 : 1;
    return (b.tu_ngay || "").localeCompare(a.tu_ngay || "");
  });

  // 2. Hoa hồng nhân viên từ DB_HOA_HONG + DB_GIAO_DICH
  // Chỉ Admin / người có quyền manage_rbac mới được xem hoa hồng của nhân viên khác;
  // Nhân viên thường chỉ xem được hoa hồng của chính mình.
  var canSeeAllComm = canViewAllCommissions_(auth.user);
  var isSelf = (nvId && String(auth.user.user_id || "").trim() === nvId) ||
               (maNv && String(auth.user.ma_nv || "").trim() === maNv);
  var commissionRestricted = !canSeeAllComm && !isSelf;

  var commissions = [];
  var totalCollected = 0;
  var totalCommission = 0;
  if (!commissionRestricted) {
    var allComm = getCommissionRecords_(mapKh);
    var nameNorm = normalizeSearch_(staff.ho_ten);
    var nvIdUpper = nvId.toUpperCase();
    var maNvUpper = maNv.toUpperCase();
    allComm.forEach(function (c) {
      var matched = c.staffTokens.some(function (t) {
        var tTrim = String(t || "").trim();
        if (!tTrim) return false;
        var tUpper = tTrim.toUpperCase();
        if ((nvIdUpper && tUpper === nvIdUpper) || (maNvUpper && tUpper === maNvUpper)) return true;
        var paren = tTrim.match(/\(([^)]+)\)/);
        if (paren && paren[1]) {
          var pUpper = paren[1].trim().toUpperCase();
          if ((nvIdUpper && pUpper === nvIdUpper) || (maNvUpper && pUpper === maNvUpper)) return true;
        }
        return nameNorm && normalizeSearch_(tTrim) === nameNorm;
      });
      if (!matched) return;

      var recMonth = c.thang || (c.ngay && c.ngay.length >= 7 ? c.ngay.slice(0, 7) : "");
      var recDate = c.ngay || (recMonth ? recMonth + "-01" : "");
      if (hhThang) {
        if (recMonth !== hhThang) return;
      } else {
        if (hhTuNgay && recDate && recDate < hhTuNgay) return;
        if (hhDenNgay && recDate && recDate > hhDenNgay) return;
      }

      totalCollected += c.so_tien;
      totalCommission += c.hoa_hong_nhan;
      commissions.push({
        id: c.id,
        ngay: c.ngay,
        thang: c.thang,
        ma_kh: c.ma_kh,
        ten_kh: c.ten_kh,
        so_hd: c.so_hd,
        noi_dung: c.noi_dung,
        so_tien: c.so_tien,
        ti_le_hoa_hong: c.ti_le_hoa_hong,
        tong_hoa_hong: c.tong_hoa_hong,
        so_nv_chia: c.so_nv_chia,
        hoa_hong_nhan: c.hoa_hong_nhan,
        trang_thai: c.trang_thai,
        ghi_chu: c.ghi_chu,
        nguon: c.nguon
      });
    });
    commissions.sort(function (a, b) {
      return (b.ngay || b.thang || "").localeCompare(a.ngay || a.thang || "");
    });
  }

  return {
    ok: true,
    staff: staff,
    customers: assignments,
    commissions: commissions,
    commission_restricted: commissionRestricted,
    all_customers: allCustomersList,
    active_staff_options: activeStaffOptions,
    vai_tro_options: Object.keys(mapVaiTro).map(function (k) {
      return { ma: k, ten: mapVaiTro[k] };
    }),
    summary: {
      total_customers: assignments.length,
      active_customers: assignments.filter(function (a) { return a.dang_dam_nhan; }).length,
      total_commissions: commissions.length,
      total_collected: totalCollected,
      total_commission_amount: totalCommission
    }
  };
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

function normSoHd_(s) {
  var v = String(s || "").trim();
  if (/^\d+$/.test(v)) return v.replace(/^0+/, "") || "0";
  return v.toUpperCase();
}

function normKyHieu_(s) {
  return String(s || "").trim().toUpperCase();
}

/**
 * Đối chiếu các đợt THU với biểu phí PHAT_SINH theo thứ tự ưu tiên:
 * 1) ref_id trùng id biểu phí
 * 2) ky_hieu + so_hd (chuẩn hóa hoa/thường & bỏ số 0 đầu)
 * 3) Tự động nhận diện theo khách hàng (1 phiếu mở / khớp số tiền / từ khóa nội dung / FIFO)
 */
function matchPaymentsToInvoices_(allGd) {
  var psList = [];
  var byId = {};
  var byKey = {};
  var bySoAndKh = {};
  var paidByPs = {};
  var remByPs = {};
  var paymentsByPs = {};

  (allGd || []).forEach(function (r) {
    if (isRowDeleted_(r) || String(r.loai_gd || "").trim().toUpperCase() !== "PHAT_SINH") return;
    var id = String(r.id || "").trim();
    if (!id) return;
    var kHieu = normKyHieu_(r.ky_hieu);
    var sHd = normSoHd_(r.so_hd);
    var tong = Number(r.so_tien) || 0;
    var iso = parseToIsoDate_(r.ngay);
    var psObj = {
      id: id,
      ngay: iso,
      ky_hieu: kHieu,
      so_hd: sHd,
      raw_so_hd: String(r.so_hd || "").trim(),
      ma_kh: String(r.ma_kh || "").trim(),
      kh_id: String(r.kh_id || "").trim(),
      tong: tong
    };
    psList.push(psObj);
    byId[id] = psObj;
    paidByPs[id] = 0;
    remByPs[id] = tong;
    paymentsByPs[id] = [];

    if (sHd) {
      var key = kHieu + "_" + sHd;
      if (!byKey[key]) byKey[key] = psObj;
      if (psObj.ma_kh) {
        var sk = psObj.ma_kh + "_" + sHd;
        if (!bySoAndKh[sk]) bySoAndKh[sk] = psObj;
      }
    }
  });

  var matchedThuIds = {};
  var assign = function (psId, thuRow) {
    var amt = Number(thuRow.so_tien) || 0;
    paidByPs[psId] = (paidByPs[psId] || 0) + amt;
    remByPs[psId] = Math.max(0, (remByPs[psId] || 0) - amt);
    paymentsByPs[psId].push(thuRow);
    var tid = String(thuRow.id || "").trim();
    if (tid) matchedThuIds[tid] = true;
  };

  var unmatched = [];
  (allGd || []).forEach(function (r) {
    if (isRowDeleted_(r)) return;
    var lg = String(r.loai_gd || "").trim().toUpperCase();
    if (lg.indexOf("THU") !== 0 && lg !== "TAM_UNG") return;
    var amt = Number(r.so_tien) || 0;
    if (amt <= 0) return;

    var refId = String(r.ref_id || "").trim();
    if (refId && byId[refId]) {
      assign(refId, r);
      return;
    }

    var rawSo = String(r.so_hd || "").trim();
    if (lg === "TAM_UNG" || rawSo.toUpperCase() === "TAM_UNG") return;

    var kHieu = normKyHieu_(r.ky_hieu);
    var sHd = normSoHd_(rawSo);
    if (sHd) {
      var key = kHieu + "_" + sHd;
      if (byKey[key]) {
        assign(byKey[key].id, r);
        return;
      }
      var rMaKh = String(r.ma_kh || "").trim();
      if (!kHieu && rMaKh && bySoAndKh[rMaKh + "_" + sHd]) {
        assign(bySoAndKh[rMaKh + "_" + sHd].id, r);
        return;
      }
    }

    unmatched.push(r);
  });

  if (unmatched.length && psList.length) {
    var psChrono = psList.slice().sort(function (a, b) {
      if (a.ngay !== b.ngay) return (a.ngay || "").localeCompare(b.ngay || "");
      return a.id.localeCompare(b.id);
    });
    unmatched.sort(function (a, b) {
      var da = parseToIsoDate_(a.ngay);
      var db = parseToIsoDate_(b.ngay);
      if (da !== db) return da.localeCompare(db);
      return String(a.id || "").localeCompare(String(b.id || ""));
    });

    unmatched.forEach(function (r) {
      var rMa = String(r.ma_kh || "").trim();
      var rKhId = String(r.kh_id || "").trim();
      if (!rMa && !rKhId) return;
      var openPs = psChrono.filter(function (ps) {
        if (remByPs[ps.id] <= 0) return false;
        return (rMa && ps.ma_kh === rMa) || (rKhId && ps.kh_id === rKhId);
      });
      if (!openPs.length) return;

      var chosen = null;
      if (openPs.length === 1) {
        chosen = openPs[0];
      } else {
        var amt = Number(r.so_tien) || 0;
        var exact = openPs.filter(function (ps) { return Math.abs(remByPs[ps.id] - amt) < 1; })[0];
        if (exact) {
          chosen = exact;
        } else {
          var desc = (String(r.noi_dung || "") + " " + String(r.noi_dung_ck || "")).toUpperCase();
          var kwMatch = openPs.filter(function (ps) {
            if (!ps.raw_so_hd || ps.raw_so_hd.length < 2) return false;
            var fullCode = ps.ky_hieu ? (ps.ky_hieu + "-" + ps.raw_so_hd).toUpperCase() : ps.raw_so_hd.toUpperCase();
            return desc.indexOf(fullCode) >= 0 || desc.indexOf(ps.raw_so_hd.toUpperCase()) >= 0;
          })[0];
          chosen = kwMatch || openPs[0]; // FIFO fallback
        }
      }
      if (chosen) assign(chosen.id, r);
    });
  }

  return {
    byId: byId,
    byKey: byKey,
    paidByPs: paidByPs,
    paymentsByPs: paymentsByPs,
    matchedThuIds: matchedThuIds
  };
}

function apiGetInvoiceById(params) {
  params = params || {};
  var auth = requirePermission_(params, [["bieu_phi", "view"], ["cong_no", "view"], ["thu_no", "view"], ["khach_hang", "view"]]);
  if (auth.error) return auth;
  var id = String(params.id || "").trim();
  if (!id) return { error: "Thiếu mã biểu phí" };

  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var r = allGd.filter(function (g) {
    return !g.da_xoa && String(g.id || "").trim() === id && String(g.loai_gd || "") === "PHAT_SINH";
  })[0];
  if (!r) return { error: "Không tìm thấy biểu phí " + id };

  var kh = null;
  var maKh = String(r.ma_kh || "").trim();
  var khId = String(r.kh_id || "").trim();
  (getSheetObjects_("DB_KHACH_HANG", true) || []).some(function (k) {
    if ((maKh && String(k.ma_kh) === maKh) || (khId && String(k.id) === khId)) {
      kh = k;
      return true;
    }
    return false;
  });

  var group = null;
  if (!kh && r.nhom_id) {
    group = (getSheetObjects_("DB_NHOM_KH") || []).filter(function (g) {
      return String(g.id) === String(r.nhom_id) || String(g.ma_nhom) === maKh;
    })[0] || null;
  }

  return {
    ok: true,
    item: {
      id: String(r.id || ""),
      ngay: parseToIsoDate_(r.ngay) || String(r.ngay || ""),
      ky_hieu: String(r.ky_hieu || "").trim(),
      so: String(r.so_hd || "").trim(),
      ma_kh: maKh,
      ten_kh: kh ? String(kh.ten_kh || "") : (group ? String(group.ten_nhom || "") : maKh),
      mst: kh ? String(kh.mst || "") : "",
      dia_chi: kh ? String(kh.dia_chi || "") : "",
      noi_dung: String(r.noi_dung || ""),
      noi_dung_ck: String(r.noi_dung_ck || ""),
      hang_muc: String(r.hang_muc || "KE_TOAN"),
      tong: Number(r.so_tien) || 0,
      thue_suat: String(r.thue_suat || ""),
      tien_thue: Number(r.tien_thue) || 0,
      tong_tien_chua_thue: Number(r.tong_tien_chua_thue) || 0,
      chi_tiet_dich_vu: r.chi_tiet_dich_vu || "[]",
      ma_tk_nhan: String(r.ma_tk_nhan || ""),
      hinh_thuc_tt: String(r.hinh_thuc_tt || "CK"),
      da_gui_kh: (r.da_gui_kh === true || r.da_gui_kh === 1 || String(r.da_gui_kh || "").toUpperCase() === "TRUE")
    }
  };
}

function apiGetInvoices(params) {
  params = params || {};
  var auth = requirePermission_(params, [["bieu_phi", "view"], ["thu_no", "view"]]);
  if (auth.error) return auth;
  var isPoolReq = params.pageSize === "all" &&
    !String(params.tu_ngay || "").trim() &&
    !String(params.den_ngay || "").trim() &&
    !params.ky_hieu &&
    (!String(params.trang_thai || params.trang_thai_tt || "").trim() || String(params.trang_thai || params.trang_thai_tt || "").trim().toUpperCase() === "ALL") &&
    (!String(params.da_gui_kh || params.gui_kh || "").trim() || String(params.da_gui_kh || params.gui_kh || "").trim().toUpperCase() === "ALL") &&
    !String(params.q || "").trim();
  var invPoolCacheKey = "";
  if (isPoolReq) {
    invPoolCacheKey = "inv_pool_v1|" +
      cacheVer_("DB_GIAO_DICH") + "|" +
      cacheVer_("DB_KHACH_HANG") + "|" +
      cacheVer_("DB_NHOM_KH") + "|" +
      cacheVer_("DB_DANH_MUC");
    try {
      var cachedInv = cacheGetChunked_(invPoolCacheKey, 30);
      if (cachedInv) return cachedInv;
    } catch (eInvRead) {}
  }
  var mapKh = {};
  (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh)] = k;
    if (k.id) mapKh[String(k.id)] = k;
  });
  var mapNhom = {};
  (getSheetObjects_("DB_NHOM_KH") || []).forEach(function (g) {
    if (g.id) mapNhom[String(g.id)] = g;
    if (g.ma_nhom) mapNhom[String(g.ma_nhom)] = g;
  });
  var mapHangMuc = getDanhMucMap_("HANG_MUC");

  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var matchRes = matchPaymentsToInvoices_(allGd);

  var distinctKyHieuSet = {};
  var bpItems = [];

  allGd.forEach(function (r) {
    if (String(r.loai_gd) !== "PHAT_SINH" || r.da_xoa) return;
    var kh = mapKh[String(r.ma_kh)] || mapKh[String(r.kh_id)] || {};
    var gr = (!kh.ten_kh && r.nhom_id) ? (mapNhom[String(r.nhom_id)] || mapNhom[String(r.ma_kh)] || {}) : {};
    var khKey = String(r.ky_hieu || "").trim();
    if (khKey) distinctKyHieuSet[khKey] = true;

    var soHdStr = String(r.so_hd || "").trim();
    var psId = String(r.id || "").trim();
    var tong = Number(r.so_tien) || 0;
    var daThu = matchRes.paidByPs[psId] || 0;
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
      ten_kh: String(kh.ten_kh || (gr.ten_nhom ? "[Nhóm] " + gr.ten_nhom : "") || r.ten_kh || ""),
      logo_url: String(kh.logo_url || "").trim(),
      bo_theo_doi: isBoTheoDoi_(kh.theo_doi),
      mst: String(kh.mst || r.mst || ""),
      noi_dung: String(r.noi_dung || ""),
      noi_dung_ck: String(r.noi_dung_ck || ""),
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
      ma_tk_nhan: String(r.ma_tk_nhan || ""),
      nv_hoa_hong: String(r.nv_hoa_hong || ""),
      ti_le_hoa_hong: Number(r.ti_le_hoa_hong) || 0,
      tien_hoa_hong: Number(r.tien_hoa_hong) || 0,
      thue_suat: (function (v) {
        if (v === "" || v === null || v === undefined) return "";
        var s = String(v).trim();
        if (s.toUpperCase() === "KCT") return "KCT";
        var raw = s.replace(/%/g, "").trim();
        var n = parseFloat(raw);
        if (!isNaN(n)) {
          if (n > 0 && n < 1) n = Math.round(n * 10000) / 100;
          return n + "%";
        }
        return s;
      })(r.thue_suat),
      tien_thue: Number(r.tien_thue) || 0,
      tong_tien_chua_thue: Number(r.tong_tien_chua_thue) || 0,
      dia_chi: String(kh.dia_chi || r.dia_chi || ""),
      da_gui_kh: (r.da_gui_kh !== "" && r.da_gui_kh !== null && r.da_gui_kh !== undefined)
        ? (r.da_gui_kh === true || r.da_gui_kh === 1 || String(r.da_gui_kh || "").toUpperCase() === "TRUE")
        : (trangThai === "DA_TT")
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

  // Lọc theo trạng thái thanh toán (CHUA_TT, TT_MOT_PHAN, DA_TT)
  var filterTrangThai = String(params.trang_thai || params.trang_thai_tt || "").trim().toUpperCase();
  if (filterTrangThai && filterTrangThai !== "ALL" && filterTrangThai !== "TAT_CA") {
    bpItems = bpItems.filter(function (it) {
      if (filterTrangThai === "CHUA_TT" || filterTrangThai === "CHUA_THU") {
        return it.trang_thai === "CHUA_TT" || it.con_lai === it.tong;
      }
      if (filterTrangThai === "TT_MOT_PHAN" || filterTrangThai === "THU_MOT_PHAN") {
        return it.trang_thai === "TT_MOT_PHAN" || (it.da_thu > 0 && it.con_lai > 0);
      }
      if (filterTrangThai === "DA_TT" || filterTrangThai === "DA_THU_DU") {
        return it.trang_thai === "DA_TT" || it.con_lai <= 0;
      }
      return String(it.trang_thai).toUpperCase() === filterTrangThai;
    });
  }

  // Lọc theo trạng thái gửi KH (DA_GUI, CHUA_GUI)
  var filterGuiKh = String(params.da_gui_kh || params.gui_kh || "").trim().toUpperCase();
  if (filterGuiKh && filterGuiKh !== "ALL" && filterGuiKh !== "TAT_CA") {
    bpItems = bpItems.filter(function (it) {
      if (filterGuiKh === "DA_GUI" || filterGuiKh === "TRUE") return !!it.da_gui_kh;
      if (filterGuiKh === "CHUA_GUI" || filterGuiKh === "FALSE") return !it.da_gui_kh;
      return true;
    });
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

  var invResult = {
    items: paginatedItems,
    total: total,
    page: page,
    pageSize: pageSize,
    totalPages: totalPages,
    totalAmount: totalAmount,
    totalPaid: totalPaid,
    totalDebt: totalDebt,
    distinctKyHieu: Object.keys(distinctKyHieuSet).sort(),
    hangMucList: Object.keys(mapHangMuc).map(function (k) { return { ma: k, ten: mapHangMuc[k] }; })
  };
  if (invPoolCacheKey) {
    try { cachePutChunked_(invPoolCacheKey, JSON.stringify(invResult), 180, 30); } catch (eInvWrite) {}
  }
  return invResult;
}

function apiDeleteInvoice(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "delete");
  if (auth.error) return auth;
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
    writeAuditLog_("bieu_phi", "DELETE", id, "Xóa biểu phí " + id, null, { hard: hard });
    return { ok: true, message: "Đã xóa biểu phí thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteInvoicesBatch(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "delete");
  if (auth.error) return auth;
  var ids = Array.isArray(p.ids) ? p.ids.map(function (x) { return String(x || "").trim(); }).filter(Boolean) : [];
  if (!ids.length) return { error: "Chưa chọn biểu phí nào để xóa" };
  var hard = p.hard !== false;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_GIAO_DICH");
    var idSet = {};
    ids.forEach(function (id) { idSet[id] = true; });
    var matchedIndices = [];
    var deletedIds = [];
    var idCol = colOf_(t, "id");
    for (var i = 0; i < t.values.length; i++) {
      var rowId = String(t.values[i][idCol] || "").trim();
      if (rowId && idSet[rowId]) {
        matchedIndices.push(i);
        deletedIds.push(rowId);
      }
    }
    if (!matchedIndices.length) return { error: "Không tìm thấy biểu phí phù hợp để xóa" };

    if (hard) {
      matchedIndices.sort(function (a, b) { return b - a; });
      matchedIndices.forEach(function (idx) {
        t.sh.deleteRow(idx + 2);
      });
    } else {
      var now = new Date();
      var email = getCurrentActor_();
      matchedIndices.forEach(function (idx) {
        var row = t.values[idx].slice();
        setCol_(t, row, "da_xoa", true);
        setCol_(t, row, "sua_luc", now);
        setCol_(t, row, "sua_boi", email);
        t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
      });
    }

    bumpVer_("DB_GIAO_DICH");
    writeAuditLog_("bieu_phi", "DELETE", deletedIds.join(","), "Xóa hàng loạt " + deletedIds.length + " biểu phí", null, { count: deletedIds.length, ids: deletedIds, hard: hard });
    return { ok: true, deletedCount: deletedIds.length, deletedIds: deletedIds, message: "Đã xóa " + deletedIds.length + " biểu phí thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiUpdateInvoice(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "edit");
  if (auth.error) return auth;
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
    if (p.noi_dung_ck !== undefined) setCol_(t, row, "noi_dung_ck", String(p.noi_dung_ck || "").trim());
    setCol_(t, row, "so_tien", soTien);
    if (hangMuc) setCol_(t, row, "hang_muc", hangMuc);
    if (p.ma_tk_nhan !== undefined) setCol_(t, row, "ma_tk_nhan", String(p.ma_tk_nhan).trim());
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
    writeAuditLog_("bieu_phi", "UPDATE", id, "Cập nhật biểu phí " + kyHieu + " " + soHD, null, { ky_hieu: kyHieu, so_hd: soHD, ma_kh: maKH, so_tien: soTien });
    var mapHangMuc = getDanhMucMap_("HANG_MUC");
    var itemObj = {
      id: id,
      ngay: p.ngay ? parseToIsoDate_(p.ngay) : Utilities.formatDate(now, TZ_, "yyyy-MM-dd"),
      loai_gd: "PHAT_SINH",
      so: soHD,
      ky_hieu: kyHieu,
      ma_kh: maKH,
      ten_kh: khach ? (khach.ten_kh || khach.ten || "") : "",
      mst: khach ? (khach.mst || "") : "",
      dia_chi: khach ? (khach.dia_chi || "") : "",
      noi_dung: noiDung,
      noi_dung_ck: p.noi_dung_ck !== undefined ? String(p.noi_dung_ck || "").trim() : "",
      hang_muc: hangMuc,
      hang_muc_ten: lookupTen_(mapHangMuc, hangMuc) || hangMuc,
      tong: soTien,
      ma_tk_nhan: p.ma_tk_nhan || "",
      link_unc: linkUnc,
      ghi_chu: ghiChu,
      chi_tiet_dich_vu: p.items ? JSON.stringify(p.items) : ""
    };
    return { ok: true, message: "Đã cập nhật biểu phí thành công", item: itemObj };
  } finally {
    lock.releaseLock();
  }
}

function apiToggleInvoiceSent(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "edit");
  if (auth.error) return auth;
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã biểu phí" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureSheetColumns_(getSs_(), "DB_GIAO_DICH", ["da_gui_kh"]);
    var t = readTable_("DB_GIAO_DICH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy biểu phí " + id };

    var row = t.values[idx].slice();
    var cGui = colOf_(t, "da_gui_kh");
    var prevRaw = cGui >= 0 ? row[cGui] : false;
    var prevVal = (prevRaw === true || prevRaw === 1 || String(prevRaw || "").toUpperCase() === "TRUE");
    var newVal = (p.da_gui_kh !== undefined) ? !!p.da_gui_kh : !prevVal;

    var now = new Date();
    var email = Session.getActiveUser().getEmail() || "";
    setCol_(t, row, "da_gui_kh", newVal);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_GIAO_DICH");

    var cKy = colOf_(t, "ky_hieu");
    var cSo = colOf_(t, "so_hd");
    var label = [cKy >= 0 ? String(row[cKy] || "").trim() : "", cSo >= 0 ? String(row[cSo] || "").trim() : ""].filter(Boolean).join(" ") || id;
    writeAuditLog_(
      "bieu_phi",
      "UPDATE",
      id,
      (newVal ? "Đánh dấu đã gửi KH biểu phí " : "Bỏ đánh dấu gửi KH biểu phí ") + label,
      { da_gui_kh: prevVal },
      { da_gui_kh: newVal }
    );

    return { ok: true, id: id, da_gui_kh: newVal };
  } finally {
    lock.releaseLock();
  }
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


function apiGetPhanCong(params) {
  params = params || {};
  var auth = requirePermission_(params, [["nhan_vien", "view"], ["khach_hang", "view"]]);
  if (auth.error) return auth;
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
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var items = getSheetObjects_("DB_TAI_KHOAN");
  var filterStatus = String(params.trang_thai || "").trim().toUpperCase();
  if (filterStatus) {
    items = items.filter(function (r) {
      return String(r.trang_thai || "ACTIVE").trim().toUpperCase() === filterStatus;
    });
  } else if (!params.include_inactive) {
    items = items.filter(function (r) { return String(r.trang_thai || "ACTIVE").trim().toUpperCase() !== "INACTIVE"; });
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
  var auth = requirePermission_(params, [["khach_hang", "view"], ["bieu_phi", "create"]]);
  if (auth.error) return auth;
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
  var auth = requirePermission_(p, "khach_hang", p.id ? "edit" : "create");
  if (auth.error) return auth;
  var id = String(p.id || "").trim();
  var maNhom = String(p.ma_nhom || "").trim().toUpperCase();
  var tenNhom = String(p.ten_nhom || "").trim();
  if (!tenNhom) return { error: "Vui lòng nhập tên nhóm công ty" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = getCurrentActor_();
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
      if (!maNhom) {
        var cMaGen = colOf_(t, "ma_nhom");
        var usedMa = {};
        var maxNum = 0;
        if (cMaGen >= 0) {
          t.values.forEach(function (r) {
            var v = String(r[cMaGen] || "").trim().toUpperCase();
            if (v) {
              usedMa[v] = true;
              var m = v.match(/^NHOM(\d+)$/);
              if (m) {
                var n = parseInt(m[1], 10);
                if (n > maxNum) maxNum = n;
              }
            }
          });
        }
        var nextNum = maxNum + 1;
        do {
          maNhom = "NHOM" + (nextNum < 10 ? "0" + nextNum : String(nextNum));
          nextNum++;
        } while (usedMa[maNhom]);
      }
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

    writeAuditLog_("khach_hang", id ? "UPDATE_GROUP" : "CREATE_GROUP", recordId, (id ? "Cập nhật" : "Tạo") + " nhóm KH " + tenNhom, null, { id: recordId, ten_nhom: tenNhom });
    return { ok: true, id: recordId, message: (id ? "Đã cập nhật" : "Đã tạo") + " nhóm công ty thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiDeleteGroup(p) {
  p = p || {};
  var auth = requirePermission_(p, "khach_hang", "delete");
  if (auth.error) return auth;
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã định danh nhóm" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = getCurrentActor_();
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
  var auth = requirePermission_(p, "khach_hang", "edit");
  if (auth.error) return auth;
  var maKH = String(p.ma_kh || "").trim();
  var nhomId = String(p.nhom_id || "").trim();
  if (!maKH) return { error: "Thiếu mã khách hàng" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = getCurrentActor_();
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
  var auth = requirePermission_(params, "cong_no", "view");
  if (auth.error) return auth;
  var maKH = String(params.ma_kh || "").trim();
  var nhomId = String(params.nhom_id || "").trim();
  var tuNgay = String(params.tu_ngay || "").trim();
  var denNgay = String(params.den_ngay || "").trim();

  var debtCacheKey = "debt_v1|" +
    cacheVer_("DB_GIAO_DICH") + "|" +
    cacheVer_("DB_KHACH_HANG") + "|" +
    cacheVer_("DB_NHOM_KH") + "|" +
    (nhomId ? ("g:" + nhomId) : (maKH ? ("k:" + maKH) : "all")) + "|" +
    tuNgay + "|" + denNgay;

  try {
    var cachedDebt = cacheGetChunked_(debtCacheKey, 20);
    if (cachedDebt) return cachedDebt;
  } catch (eDebtRead) {}

  var inPeriod = function (iso) {
    if (tuNgay && iso < tuNgay) return false;
    if (denNgay && iso > denNgay) return false;
    return true;
  };
  var isBeforePeriod = function (iso) {
    return !!(tuNgay && iso && iso < tuNgay);
  };
  var getIso = function (r) {
    if (r._iso !== undefined) return r._iso;
    r._iso = parseToIsoDate_(r.ngay) || "";
    return r._iso;
  };

  var result;

  if (nhomId) {
    var group = (getSheetObjects_("DB_NHOM_KH") || []).filter(function (g) {
      return String(g.id) === nhomId || String(g.ma_nhom) === nhomId;
    })[0];
    var targetGroupId = group ? String(group.id) : nhomId;
    var allCustomers = getCustomerIndex_() || [];
    var members = allCustomers.filter(function (k) {
      return String(k.nhom_id) === targetGroupId;
    });
    var memberIdSet = {};
    var memberMaSet = {};
    var custMap = {};
    members.forEach(function (m) {
      if (m.id) {
        var mid = String(m.id);
        memberIdSet[mid] = true;
        custMap[mid] = m;
      }
      if (m.ma_kh) {
        var mma = String(m.ma_kh);
        memberMaSet[mma] = true;
        custMap[mma] = m;
      }
    });

    var allGds = getSheetObjects_("DB_GIAO_DICH") || [];
    var gd = [];
    for (var gi = 0; gi < allGds.length; gi++) {
      var r = allGds[gi];
      if (r.da_xoa) continue;
      if ((r.nhom_id && String(r.nhom_id) === targetGroupId) ||
          (r.kh_id && memberIdSet[String(r.kh_id)]) ||
          (r.ma_kh && memberMaSet[String(r.ma_kh)])) {
        getIso(r);
        gd.push(r);
      }
    }

    gd.sort(function (a, b) {
      if (a._iso !== b._iso) return a._iso.localeCompare(b._iso);
      return (parseDmy_(a.ngay) || 0) - (parseDmy_(b.ngay) || 0);
    });

    var dauKy = 0, no = 0, co = 0;
    var perCust = {};
    members.forEach(function (m) {
      perCust[m.ma_kh] = { ma_kh: m.ma_kh, ten_kh: m.ten_kh, logo_url: String(m.logo_url || "").trim(), dau_ky: 0, no: 0, co: 0, cuoi_ky: 0 };
    });

    var periodGds = [];
    gd.forEach(function (r) {
      var amt = Number(r.so_tien) || 0;
      var isNo = String(r.loai_gd) === "PHAT_SINH";
      var rMa = String(r.ma_kh || "");
      if (!perCust[rMa] && r.kh_id && custMap[r.kh_id]) rMa = custMap[r.kh_id].ma_kh;

      if (isBeforePeriod(r._iso)) {
        dauKy += isNo ? amt : -amt;
        if (perCust[rMa]) {
          perCust[rMa].dau_ky += isNo ? amt : -amt;
          perCust[rMa].cuoi_ky += isNo ? amt : -amt;
        }
      } else if (inPeriod(r._iso)) {
        periodGds.push(r);
      }
    });

    var run = dauKy;
    var rows = periodGds.map(function (r) {
      var amt = Number(r.so_tien) || 0;
      var isNo = String(r.loai_gd) === "PHAT_SINH";
      if (isNo) { no += amt; run += amt; } else { co += amt; run -= amt; }

      var rMa = String(r.ma_kh || "");
      if (!perCust[rMa] && r.kh_id && custMap[r.kh_id]) rMa = custMap[r.kh_id].ma_kh;
      if (perCust[rMa]) {
        if (isNo) { perCust[rMa].no += amt; perCust[rMa].cuoi_ky += amt; }
        else { perCust[rMa].co += amt; perCust[rMa].cuoi_ky -= amt; }
      }

      var cInfo = custMap[r.ma_kh] || (r.kh_id && custMap[r.kh_id]) || null;
      return {
        id: String(r.id || ""),
        ngay: r._iso || String(r.ngay || ""),
        ma_kh: rMa,
        ten_kh: cInfo ? cInfo.ten_kh : "",
        chung_tu: (String(r.ky_hieu || "") ? String(r.ky_hieu) + "-" : "") + String(r.so_hd || ""),
        dien_giai: String(r.noi_dung || ""),
        loai_gd: String(r.loai_gd || ""),
        no: isNo ? amt : null,
        co: isNo ? null : amt,
        so_du: run
      };
    });

    var byCustomer = Object.keys(perCust).map(function (k) { return perCust[k]; });
    byCustomer.sort(function (a, b) { return (b.cuoi_ky || 0) - (a.cuoi_ky || 0); });

    result = {
      is_group: true,
      is_summary: false,
      nhom_id: group ? group.id : nhomId,
      ma_nhom: group ? group.ma_nhom : "",
      ten_nhom: group ? group.ten_nhom : "Nhóm công ty",
      nguoi_quan_ly: group ? group.nguoi_quan_ly : "",
      sdt: group ? group.sdt : "",
      dau_ky: dauKy,
      phat_sinh_no: no,
      phat_sinh_co: co,
      cuoi_ky: run,
      by_customer: byCustomer,
      rows: rows
    };
  } else if (maKH) {
    var custIdx = getCustomerIndex_() || [];
    var kh = null;
    for (var ci = 0; ci < custIdx.length; ci++) {
      if (String(custIdx[ci].ma_kh) === maKH || String(custIdx[ci].id) === maKH) {
        kh = custIdx[ci];
        break;
      }
    }
    if (!kh) {
      kh = getSheetObjects_("DB_KHACH_HANG", true).filter(function (k) {
        return String(k.ma_kh) === maKH || String(k.id) === maKH;
      })[0];
    }
    var khId = kh ? String(kh.id || "") : "";
    var allGdsKh = getSheetObjects_("DB_GIAO_DICH") || [];
    var gd = [];
    for (var ki = 0; ki < allGdsKh.length; ki++) {
      var rk = allGdsKh[ki];
      if (rk.da_xoa) continue;
      if ((maKH && String(rk.ma_kh) === maKH) || (khId && String(rk.kh_id) === khId)) {
        getIso(rk);
        gd.push(rk);
      }
    }
    gd.sort(function (a, b) {
      if (a._iso !== b._iso) return a._iso.localeCompare(b._iso);
      return (parseDmy_(a.ngay) || 0) - (parseDmy_(b.ngay) || 0);
    });

    var dauKy = 0, no = 0, co = 0;
    var periodGds = [];
    gd.forEach(function (r) {
      var amt = Number(r.so_tien) || 0;
      var isNo = String(r.loai_gd) === "PHAT_SINH";
      if (isBeforePeriod(r._iso)) {
        dauKy += isNo ? amt : -amt;
      } else if (inPeriod(r._iso)) {
        periodGds.push(r);
      }
    });

    var run = dauKy;
    var rows = periodGds.map(function (r) {
      var amt = Number(r.so_tien) || 0;
      var isNo = String(r.loai_gd) === "PHAT_SINH";
      if (isNo) { no += amt; run += amt; } else { co += amt; run -= amt; }
      return {
        id: String(r.id || ""),
        ngay: r._iso || String(r.ngay || ""),
        ma_kh: kh ? kh.ma_kh : maKH,
        ten_kh: kh ? kh.ten_kh : "",
        chung_tu: (String(r.ky_hieu || "") ? String(r.ky_hieu) + "-" : "") + String(r.so_hd || ""),
        dien_giai: String(r.noi_dung || ""),
        loai_gd: String(r.loai_gd || ""),
        no: isNo ? amt : null,
        co: isNo ? null : amt,
        so_du: run
      };
    });
    result = {
      is_group: false,
      is_summary: false,
      ma_kh: kh ? kh.ma_kh : maKH,
      ten_kh: kh ? String(kh.ten_kh || "") : "",
      dau_ky: dauKy,
      phat_sinh_no: no,
      phat_sinh_co: co,
      cuoi_ky: run,
      rows: rows
    };
  } else {
    // Chế độ Tổng hợp tất cả khách hàng
    var allCustomers = getCustomerIndex_() || [];
    var allGroups = getSheetObjects_("DB_NHOM_KH") || [];
    var groupNameMap = {};
    allGroups.forEach(function (g) {
      if (g.id) groupNameMap[String(g.id)] = g.ten_nhom || g.ma_nhom || "";
    });

    var custByKey = {};
    var summaryMap = {};
    allCustomers.forEach(function (c) {
      var mk = String(c.ma_kh || "").trim();
      if (!mk) return;
      custByKey[mk] = mk;
      if (c.id) custByKey[String(c.id)] = mk;
      summaryMap[mk] = {
        ma_kh: mk,
        ten_kh: String(c.ten_kh || ""),
        logo_url: String(c.logo_url || "").trim(),
        nhom_ten: groupNameMap[String(c.nhom_id || "")] || "",
        bo_theo_doi: !!c.bo_theo_doi,
        dau_ky: 0,
        no: 0,
        co: 0,
        cuoi_ky: 0,
        so_gd: 0
      };
    });

    var allGds = getSheetObjects_("DB_GIAO_DICH") || [];
    for (var ai = 0; ai < allGds.length; ai++) {
      var ra = allGds[ai];
      if (ra.da_xoa) continue;
      var iso = getIso(ra);
      var amt = Number(ra.so_tien) || 0;
      var isNo = String(ra.loai_gd) === "PHAT_SINH";
      var rawMa = String(ra.ma_kh || "").trim();
      var mk = custByKey[rawMa] || custByKey[String(ra.kh_id || "").trim()] || rawMa;
      if (!mk) continue;
      if (!summaryMap[mk]) {
        summaryMap[mk] = { ma_kh: mk, ten_kh: String(ra.ten_kh || mk), nhom_ten: "", dau_ky: 0, no: 0, co: 0, cuoi_ky: 0, so_gd: 0 };
      }
      var entry = summaryMap[mk];
      if (isBeforePeriod(iso)) {
        entry.dau_ky += isNo ? amt : -amt;
        entry.cuoi_ky += isNo ? amt : -amt;
      } else if (inPeriod(iso)) {
        entry.so_gd += 1;
        if (isNo) { entry.no += amt; entry.cuoi_ky += amt; }
        else { entry.co += amt; entry.cuoi_ky -= amt; }
      }
    }

    var customers = Object.keys(summaryMap).map(function (k) { return summaryMap[k]; });
    customers.sort(function (a, b) {
      if ((b.cuoi_ky || 0) !== (a.cuoi_ky || 0)) return (b.cuoi_ky || 0) - (a.cuoi_ky || 0);
      return (b.no || 0) - (a.no || 0);
    });

    var totalDauKy = 0, totalNo = 0, totalCo = 0, totalCuoiKy = 0;
    customers.forEach(function (c) {
      totalDauKy += c.dau_ky;
      totalNo += c.no;
      totalCo += c.co;
      totalCuoiKy += c.cuoi_ky;
    });

    result = {
      is_group: false,
      is_summary: true,
      dau_ky: totalDauKy,
      phat_sinh_no: totalNo,
      phat_sinh_co: totalCo,
      cuoi_ky: totalCuoiKy,
      customers: customers
    };
  }

  try {
    cachePutChunked_(debtCacheKey, JSON.stringify(result), 180, 20);
  } catch (eDebtWrite) {}

  return result;
}

function apiSaveInvoice(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "create");
  if (auth.error) return auth;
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

    var email = getCurrentActor_();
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
    setGD("hang_muc", String(p.hang_muc || "KE_TOAN").trim() || "KE_TOAN");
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

/** Lấy thông tin công ty bán hàng mặc định từ DB_THONG_TIN_DN */
function apiGetCompanyProfile(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var list = getSheetObjects_("DB_THONG_TIN_DN") || [];
  if (list.length > 0) {
    var def = list.filter(function (x) { return x.mac_dinh === true || String(x.mac_dinh).toUpperCase() === "TRUE"; })[0];
    return { ok: true, data: def || list[0] };
  }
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
      slogan: "Accounting Center",
      ma_tk_mac_dinh: "",
      mac_dinh: true,
      ghi_chu: ""
    }
  };
}

/** Danh sách tất cả thông tin doanh nghiệp trong DB_THONG_TIN_DN */
function apiGetCompanyProfiles(params) {
  params = params || {};
  var auth = requirePermission_(params, "thong_tin_dn", "view");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var items = getSheetObjects_("DB_THONG_TIN_DN") || [];
  params.searchFields = ["id", "ten_cong_ty", "mst", "dia_chi", "sdt", "email", "slogan"];
  return paginate_(items, params);
}

/** Upload logo doanh nghiệp lên Google Drive */
function apiUploadCompanyLogo(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, "thong_tin_dn", "edit");
  if (auth.error) return auth;
  var base64Data = String(payload.base64 || "");
  var fileName = String(payload.fileName || ("LOGO_" + Utilities.formatDate(new Date(), TZ_, "yyyyMMdd_HHmmss") + ".png"));
  var mimeType = String(payload.mimeType || "image/png");
  if (!base64Data) return { error: "Không có dữ liệu ảnh logo" };

  try {
    var parentFolderId = "1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq";
    var folderName = "AccountingCenter_Logo";
    var parentFolder;
    try {
      parentFolder = DriveApp.getFolderById(parentFolderId);
    } catch (eParent) {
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
    } catch (eShare) {}
    var fileId = file.getId();
    return {
      ok: true,
      url: "https://drive.google.com/thumbnail?id=" + fileId + "&sz=w400",
      viewUrl: file.getUrl()
    };
  } catch (e) {
    return { error: "Lỗi upload logo: " + e.message };
  }
}

/** Upload logo khách hàng lên Google Drive */
function apiUploadCustomerLogo(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, "khach_hang", "edit");
  if (auth.error) return auth;
  var base64Data = String(payload.base64 || "");
  var maKh = String(payload.ma_kh || "KH").replace(/[^A-Za-z0-9_-]/g, "");
  var fileName = String(payload.fileName || ("KH_LOGO_" + maKh + "_" + Utilities.formatDate(new Date(), TZ_, "yyyyMMdd_HHmmss") + ".png"));
  var mimeType = String(payload.mimeType || "image/png");
  if (!base64Data) return { error: "Không có dữ liệu ảnh logo" };

  try {
    var parentFolderId = "1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq";
    var folderName = "AccountingCenter_Logo";
    var parentFolder;
    try {
      parentFolder = DriveApp.getFolderById(parentFolderId);
    } catch (eParent) {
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
    } catch (eShare) {}
    var fileId = file.getId();
    return {
      ok: true,
      url: "https://drive.google.com/thumbnail?id=" + fileId + "&sz=w256",
      viewUrl: file.getUrl()
    };
  } catch (e) {
    return { error: "Lỗi upload logo khách hàng: " + e.message };
  }
}

/** Đặt 1 doanh nghiệp làm mặc định trong DB_THONG_TIN_DN */
function apiSetDefaultCompanyProfile(p) {
  p = p || {};
  var auth = requirePermission_(p, "thong_tin_dn", "edit");
  if (auth.error) return auth;
  var targetId = String(p.id || "").trim();
  if (!targetId) return { error: "Thiếu ID doanh nghiệp" };
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_THONG_TIN_DN");
    var cId = -1, cDef = -1;
    for (var h = 0; h < t.head.length; h++) {
      var nk = normKey_(t.head[h]);
      if (nk === "id") cId = h;
      if (nk === "mac_dinh") cDef = h;
    }
    if (cId < 0 || cDef < 0) return { error: "Thiếu cột id hoặc mac_dinh trong DB_THONG_TIN_DN" };
    if (!t.values.length) return { error: "Bảng DB_THONG_TIN_DN chưa có dữ liệu" };
    var found = false;
    for (var i = 0; i < t.values.length; i++) {
      var isTarget = String(t.values[i][cId] || "").trim().toUpperCase() === targetId.toUpperCase();
      if (isTarget) found = true;
      t.values[i][cDef] = isTarget;
    }
    if (!found) return { error: "Không tìm thấy doanh nghiệp " + targetId };
    t.sh.getRange(2, 1, t.values.length, t.head.length).setValues(t.values);
    bumpVer_("DB_THONG_TIN_DN");
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Lưu/Cập nhật thông tin công ty bán hàng */
function apiSaveCompanyProfile(p) {
  p = p || {};
  var auth = requirePermission_(p, "thong_tin_dn", "edit");
  if (auth.error) return auth;
  var data = p.data || p;
  ensureDatabaseSchema_();
  var ss = getSs_();
  var sh = ss.getSheetByName("DB_THONG_TIN_DN");
  if (!sh) return { error: "Không tìm thấy bảng DB_THONG_TIN_DN" };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = getCurrentActor_();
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
    writeAuditLog_("thong_tin_dn", "UPDATE", String(data.id || "DN1"), "Cập nhật thông tin doanh nghiệp", null, { ten_cong_ty: data.ten_cong_ty });
    return { ok: true, message: "Đã cập nhật thông tin công ty thành công", data: data };
  } finally {
    lock.releaseLock();
  }
}

/** Tự động sinh số biểu phí kế tiếp theo ký hiệu và năm hiện tại */
function apiGetNextInvoiceNumber(p) {
  p = p || {};
  var auth = requirePermission_(p, [["bieu_phi", "create"], ["bieu_phi", "view"]]);
  if (auth.error) return auth;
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
  var nextStr = String(nextNum);
  return { ok: true, nextNumber: nextStr, kyHieu: kyHieu, nam: currentYear };
}

/** Lưu biểu phí chi tiết kiểu MISA tích hợp VietQR và thuế */
function apiSaveDetailedInvoice(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "create");
  if (auth.error) return auth;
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

  var isGroup = false;
  var group = null;
  var khach = null;
  var nhomIdParam = String(p.nhom_id || "").trim();
  if (maKH.indexOf("NHOM:") === 0) {
    nhomIdParam = maKH.slice(5).trim();
  }
  if (nhomIdParam) {
    group = (getSheetObjects_("DB_NHOM_KH") || []).filter(function (g) {
      return String(g.id) === nhomIdParam || String(g.ma_nhom) === nhomIdParam;
    })[0];
    if (!group) return { error: "Nhóm khách hàng không tồn tại" };
    isGroup = true;
    maKH = String(group.ma_nhom || group.id);
  } else {
    khach = (getSheetObjects_("DB_KHACH_HANG") || []).filter(function (k) {
      return String(k.ma_kh) === maKH || String(k.id) === String(p.kh_id);
    })[0];
    if (!khach) return { error: "Khách hàng không tồn tại" };
  }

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

    var email = getCurrentActor_();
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
    if (isGroup && group) {
      setCol(newRow, "nhom_id", group.id);
    } else if (khach) {
      if (khach.id) setCol(newRow, "kh_id", khach.id);
      if (khach.nhom_id) setCol(newRow, "nhom_id", khach.nhom_id);
    }
    setCol(newRow, "ky_hieu", kyHieu);
    setCol(newRow, "so_hd", soHD);
    setCol(newRow, "noi_dung", p.noi_dung || ("Biểu phí dịch vụ số " + kyHieu + " " + soHD));
    setCol(newRow, "noi_dung_ck", String(p.noi_dung_ck || "").trim());
    setCol(newRow, "so_tien", tongTien);
    setCol(newRow, "hang_muc", p.hang_muc || "KE_TOAN");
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
    writeAuditLog_("bieu_phi", "CREATE", idPhátSinh, "Lập biểu phí " + kyHieu + " " + soHD + " (" + maKH + ")", null, { ma_kh: maKH, ky_hieu: kyHieu, so_hd: soHD, so_tien: tongTien });
    return { ok: true, id: idPhátSinh, so_hd: soHD, ky_hieu: kyHieu, message: "Đã tạo biểu phí " + kyHieu + " " + soHD + " thành công!" };
  } finally {
    lock.releaseLock();
  }
}

/** Tách và tạo hàng loạt biểu phí riêng cho từng thành viên được chọn trong nhóm khách hàng */
function apiSaveGroupSplitInvoices(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "create");
  if (auth.error) return auth;

  var nhomId = String(p.nhom_id || "").trim();
  var members = Array.isArray(p.members) ? p.members : [];
  if (!nhomId) return { error: "Chưa chọn nhóm khách hàng" };
  if (!members.length) return { error: "Vui lòng chọn ít nhất một khách hàng thành viên" };

  var year2 = new Date().getFullYear().toString().slice(-2);
  var kyHieu = String(p.ky_hieu || ("AC" + year2)).trim();
  var startNum = parseInt(String(p.start_so_hd || "1").replace(/[^\d]/g, ""), 10);
  if (isNaN(startNum) || startNum < 1) startNum = 1;

  var ngay = p.ngay ? new Date(p.ngay + (p.ngay.indexOf("T") === -1 ? "T00:00:00" : "")) : new Date();
  if (isNaN(ngay.getTime())) ngay = new Date();
  var ngayIso = Utilities.formatDate(ngay, TZ_, "yyyy-MM-dd");

  var ss = getSs_();
  var sh = ss.getSheetByName("DB_GIAO_DICH");
  if (!sh) return { error: "Không tìm thấy bảng DB_GIAO_DICH" };

  var group = (getSheetObjects_("DB_NHOM_KH") || []).filter(function (g) {
    return String(g.id) === nhomId || String(g.ma_nhom) === nhomId;
  })[0];
  if (!group) return { error: "Nhóm khách hàng không tồn tại" };

  var custMap = {};
  (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
    if (k.ma_kh) custMap[String(k.ma_kh).trim()] = k;
    if (k.id) custMap[String(k.id).trim()] = k;
  });

  var useSharedItems = !!p.use_shared_items;
  var sharedItems = Array.isArray(p.shared_items) ? p.shared_items : [];
  var thueSuatStr = String(p.thue_suat || "KCT").trim();
  var vatRate = 0;
  if (thueSuatStr && thueSuatStr !== "KCT") {
    var parsedVat = parseFloat(thueSuatStr.replace("%", ""));
    if (!isNaN(parsedVat) && parsedVat > 0) vatRate = parsedVat;
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var existingKeys = {};
    (getSheetObjects_("DB_GIAO_DICH") || []).forEach(function (r) {
      if (r.da_xoa || String(r.loai_gd) !== "PHAT_SINH") return;
      var k = String(r.ky_hieu || "").trim().toUpperCase() + "|" + String(r.so_hd || "").trim().replace(/^0+(?=\d)/, "").toUpperCase();
      existingKeys[k] = true;
    });

    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    var setCol = function (rowArr, colName, val) {
      var idx = head.indexOf(normKey_(colName));
      if (idx >= 0) rowArr[idx] = val != null ? val : "";
    };

    var email = getCurrentActor_();
    var now = new Date();
    var timeBase = Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
    var hangMuc = String(p.hang_muc || "KE_TOAN").trim() || "KE_TOAN";
    var maTkNhan = String(p.ma_tk_nhan || "").trim();
    var hinhThucTt = String(p.hinh_thuc_tt || "CK").trim();

    var rowsToAppend = [];
    var createdItems = [];
    var curNum = startNum;

    for (var i = 0; i < members.length; i++) {
      var m = members[i] || {};
      var maKh = String(m.ma_kh || "").trim();
      if (!maKh) continue;
      var khObj = custMap[maKh] || custMap[String(m.kh_id || "").trim()] || null;

      var lineItems = [];
      var subtotal = 0;
      if (useSharedItems && sharedItems.length > 0) {
        lineItems = sharedItems.map(function (it, idx) {
          var tt = Number(it.thanh_tien) || 0;
          subtotal += tt;
          return {
            stt: idx + 1,
            tinh_chat: it.tinh_chat || "Hàng hóa, dịch vụ",
            ten_dv: it.ten_dv || "",
            dvt: it.dvt || "",
            so_luong: Number(it.so_luong) || 0,
            don_gia: Number(it.don_gia) || 0,
            thanh_tien: tt
          };
        });
      } else {
        var amt = Number(m.so_tien) || 0;
        if (amt <= 0) continue;
        subtotal = amt;
        var tenDv = String(m.noi_dung || "").trim() || ("Phí dịch vụ " + (khObj ? khObj.ten_kh : maKh));
        lineItems = [{
          stt: 1,
          tinh_chat: "Hàng hóa, dịch vụ",
          ten_dv: tenDv,
          dvt: "Tháng",
          so_luong: 1,
          don_gia: amt,
          thanh_tien: amt
        }];
      }

      if (subtotal <= 0) continue;
      var tienThue = vatRate > 0 ? Math.round(subtotal * vatRate / 100) : 0;
      var tongTien = subtotal + tienThue;

      while (existingKeys[kyHieu.toUpperCase() + "|" + String(curNum).toUpperCase()]) {
        curNum++;
      }
      var soHD = String(curNum);
      existingKeys[kyHieu.toUpperCase() + "|" + soHD.toUpperCase()] = true;
      curNum++;

      var idPS = "GD-" + timeBase + "-" + (rowsToAppend.length + 1);
      var noiDung = String(m.noi_dung || "").trim() || ("Biểu phí dịch vụ số " + kyHieu + " " + soHD);
      var noiDungCk = String(p.noi_dung_ck || "").trim() || ("TT BIEU PHI " + soHD + " " + maKh);

      var newRow = new Array(head.length).fill("");
      setCol(newRow, "id", idPS);
      setCol(newRow, "ngay", ngay);
      setCol(newRow, "loai_gd", "PHAT_SINH");
      setCol(newRow, "ma_kh", maKh);
      if (khObj && khObj.id) setCol(newRow, "kh_id", khObj.id);
      setCol(newRow, "nhom_id", group.id);
      setCol(newRow, "ky_hieu", kyHieu);
      setCol(newRow, "so_hd", soHD);
      setCol(newRow, "noi_dung", noiDung);
      setCol(newRow, "noi_dung_ck", noiDungCk);
      setCol(newRow, "so_tien", tongTien);
      setCol(newRow, "hang_muc", hangMuc);
      setCol(newRow, "thue_suat", thueSuatStr);
      setCol(newRow, "tien_thue", tienThue);
      setCol(newRow, "tong_tien_chua_thue", subtotal);
      setCol(newRow, "chi_tiet_dich_vu", JSON.stringify(lineItems));
      setCol(newRow, "ma_tk_nhan", maTkNhan);
      setCol(newRow, "hinh_thuc_tt", hinhThucTt);
      setCol(newRow, "trang_thai_tt", "CHUA_THU");
      setCol(newRow, "nguoi_nhap", email);
      setCol(newRow, "ngay_nhap", now);
      setCol(newRow, "tao_luc", now);
      setCol(newRow, "tao_boi", email);
      setCol(newRow, "sua_luc", now);
      setCol(newRow, "sua_boi", email);
      setCol(newRow, "da_xoa", false);

      rowsToAppend.push(newRow);
      createdItems.push({
        id: idPS,
        ngay: ngayIso,
        ky_hieu: kyHieu,
        so_hd: soHD,
        ma_kh: maKh,
        ten_kh: (khObj && khObj.ten_kh) || m.ten_kh || maKh,
        mst: (khObj && khObj.mst) || m.mst || "",
        dia_chi: (khObj && khObj.dia_chi) || "",
        noi_dung: noiDung,
        noi_dung_ck: noiDungCk,
        hang_muc: hangMuc,
        so_tien: tongTien,
        thue_suat: thueSuatStr,
        tien_thue: tienThue,
        tong_tien_chua_thue: subtotal,
        items: lineItems,
        ma_tk_nhan: maTkNhan,
        hinh_thuc_tt: hinhThucTt
      });
    }

    if (!rowsToAppend.length) {
      return { error: "Không có biểu phí hợp lệ nào để tạo (kiểm tra lại số tiền > 0)" };
    }

    sh.getRange(sh.getLastRow() + 1, 1, rowsToAppend.length, head.length).setValues(rowsToAppend);
    bumpVer_("DB_GIAO_DICH");
    writeAuditLog_(
      "bieu_phi",
      "CREATE",
      group.id,
      "Tách tạo " + createdItems.length + " biểu phí từ nhóm " + (group.ten_nhom || group.id) + " (số " + createdItems[0].so_hd + " → " + createdItems[createdItems.length - 1].so_hd + ")",
      null,
      { nhom_id: group.id, count: createdItems.length, first_so_hd: createdItems[0].so_hd, last_so_hd: createdItems[createdItems.length - 1].so_hd }
    );

    return {
      ok: true,
      count: createdItems.length,
      first_so_hd: createdItems[0].so_hd,
      last_so_hd: createdItems[createdItems.length - 1].so_hd,
      created_items: createdItems,
      message: "Đã tạo " + createdItems.length + " biểu phí (" + createdItems[0].so_hd + " → " + createdItems[createdItems.length - 1].so_hd + ") thành công!"
    };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveGroupInvoice(p) {
  p = p || {};
  var auth = requirePermission_(p, "bieu_phi", "create");
  if (auth.error) return auth;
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

    var email = getCurrentActor_();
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
      setGD("hang_muc", String(p.hang_muc || "KE_TOAN").trim() || "KE_TOAN");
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
    writeAuditLog_("thu_no", "CREATE", batchId, "Thu tiền " + rowsToAppend.length + " biểu phí, tổng " + totalCollected, null, { batch_id: batchId, total: totalCollected });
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
  var auth = requirePermission_(payload, [["thu_no", "create"], ["thu_no", "edit"], ["bieu_phi", "create"]]);
  if (auth.error) return auth;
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
 * Upload tài liệu đính kèm cho Dịch vụ cung cấp (DB_PHI_DV) lên Google Drive
 */
function apiUploadServiceAttachment(payload) {
  payload = payload || {};
  var auth = requirePermission_(payload, "khach_hang", "edit");
  if (auth.error) return auth;
  var base64Data = String(payload.base64 || "");
  var fileName = String(payload.fileName || ("TaiLieu_" + Utilities.formatDate(new Date(), TZ_, "yyyyMMdd_HHmmss")));
  var mimeType = String(payload.mimeType || "application/octet-stream");
  if (!base64Data) return { error: "Không có dữ liệu tệp đính kèm" };

  try {
    var parentFolderId = "1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq";
    var folderName = "AccountingCenter_TaiLieuDV";
    var parentFolder;
    try {
      parentFolder = DriveApp.getFolderById(parentFolderId);
    } catch (eParent) {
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
    } catch (eShare) {}

    return {
      ok: true,
      url: file.getUrl(),
      id: file.getId(),
      name: file.getName()
    };
  } catch (err) {
    return { error: "Lỗi upload tài liệu lên Google Drive: " + err.message };
  }
}

/**
 * Ghi nhận thu tiền tạm ứng / đặt cọc trước khi tạo biểu phí
 */
function apiSaveAdvancePayment(p) {
  p = p || {};
  var auth = requirePermission_(p, "thu_no", "create");
  if (auth.error) return auth;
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
    var reqCols = ["ref_id", "nv_hoa_hong", "ti_le_hoa_hong", "tien_hoa_hong"];
    var missingCols = reqCols.filter(function (c) { return headGD.indexOf(normKey_(c)) < 0; });
    if (missingCols.length) {
      ensureSheetColumns_(getSs_(), "DB_GIAO_DICH", missingCols);
      headGD = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    }
    var email = getCurrentActor_();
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
    setGD("hang_muc", String(p.hang_muc || "KE_TOAN").trim() || "KE_TOAN");
    setGD("ma_tk_nhan", maTkNhan || (p.phuong_thuc === "TIEN_MAT" ? "TIỀN MẶT" : ""));
    setGD("hinh_thuc_tt", p.phuong_thuc || (maTkNhan === "TIEN_MAT" ? "TIEN_MAT" : "CHUYEN_KHOAN"));
    setGD("nv_hoa_hong", String(p.nv_hoa_hong || "").trim());
    setGD("ti_le_hoa_hong", Number(p.ti_le_hoa_hong) || 0);
    setGD("tien_hoa_hong", Number(p.tien_hoa_hong) || 0);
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
    writeAuditLog_("thu_no", "CREATE_ADVANCE", gdId, "Thu tạm ứng " + soTien + " (" + maKH + ")", null, { id: gdId, ma_kh: maKH, so_tien: soTien });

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
  var auth = requirePermission_(p, "thu_no", "create");
  if (auth.error) return auth;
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
    var reqCols = ["ref_id", "nv_hoa_hong", "ti_le_hoa_hong", "tien_hoa_hong"];
    var missingCols = reqCols.filter(function (c) { return headGD.indexOf(normKey_(c)) < 0; });
    if (missingCols.length) {
      ensureSheetColumns_(getSs_(), "DB_GIAO_DICH", missingCols);
      headGD = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return normKey_(h); });
    }
    var email = getCurrentActor_();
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
      var refId = String(item.ref_id || item.id || "").trim();
      if (refId) setGD("ref_id", refId);
      setGD("noi_dung", noiDung);
      setGD("so_tien", soTien);
      setGD("hang_muc", item.hang_muc || p.hang_muc || "KE_TOAN");
      setGD("ma_tk_nhan", maTkNhan || (p.phuong_thuc === "TIEN_MAT" ? "TIỀN MẶT" : ""));
      setGD("hinh_thuc_tt", p.phuong_thuc || (maTkNhan === "TIEN_MAT" ? "TIEN_MAT" : "CHUYEN_KHOAN"));
      setGD("nv_hoa_hong", String(item.nv_hoa_hong || p.nv_hoa_hong || "").trim());
      setGD("ti_le_hoa_hong", Number(item.ti_le_hoa_hong != null ? item.ti_le_hoa_hong : p.ti_le_hoa_hong) || 0);
      setGD("tien_hoa_hong", Number(item.tien_hoa_hong != null ? item.tien_hoa_hong : p.tien_hoa_hong) || 0);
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
    writeAuditLog_("thu_no", "CREATE", batchId, "Thu tiền " + rowsToAppend.length + " biểu phí, tổng " + totalCollected, null, { batch_id: batchId, total: totalCollected });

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
function apiExportInvoicePdf(params) {
  params = params || {};
  var auth = requirePermission_(params, [["bieu_phi", "view"], ["bieu_phi", "create"], ["bieu_phi", "edit"]]);
  if (auth.error) return auth;
  var html = String(params.html || "");
  var filename = String(params.filename || "BieuPhi.pdf");
  if (!html) return { error: "Thiếu nội dung hóa đơn để xuất PDF" };
  try {
    var qrUrl = String(params.qr_url || "").trim();
    if (qrUrl && qrUrl.indexOf("http") === 0) {
      try {
        var resp = UrlFetchApp.fetch(qrUrl, { muteHttpExceptions: true });
        if (resp.getResponseCode() === 200) {
          var b64Img = Utilities.base64Encode(resp.getContent());
          var cType = resp.getHeaders()["Content-Type"] || "image/png";
          html = html.split("__QR_SRC__").join("data:" + cType + ";base64," + b64Img);
        }
      } catch (imgErr) {
        console.warn("QR fetch for PDF:", imgErr);
      }
    }
    html = html.split("__QR_SRC__").join(qrUrl);
    var blob = Utilities.newBlob(html, MimeType.HTML, "invoice.html").getAs(MimeType.PDF);
    blob.setName(filename);
    return {
      ok: true,
      filename: filename,
      base64: Utilities.base64Encode(blob.getBytes())
    };
  } catch (err) {
    return { error: "Lỗi tạo PDF: " + (err && err.message ? err.message : String(err)) };
  }
}

function apiGetInvoicePayments(params) {
  params = params || {};
  var auth = requirePermission_(params, [["bieu_phi", "view"], ["thu_no", "view"]]);
  if (auth.error) return auth;
  var refId = String(params.ref_id || "").trim();
  var kyHieu = String(params.ky_hieu || "").trim();
  var soHd = String(params.so_hd || "").trim();
  if (!refId && !soHd && !kyHieu) return { ok: true, items: [] };

  var payHistCacheKey = "inv_pay_v1|" +
    cacheVer_("DB_GIAO_DICH") + "|" +
    cacheVer_("DB_TAI_KHOAN") + "|" +
    cacheVer_("DB_NHAN_VIEN") + "|" +
    refId + "|" + normKyHieu_(kyHieu) + "|" + normSoHd_(soHd);
  try {
    var cachedPayHist = cacheGetChunked_(payHistCacheKey, 8);
    if (cachedPayHist) return cachedPayHist;
  } catch (ePayHistRead) {}

  var allTk = getSheetObjects_("DB_TAI_KHOAN") || [];
  var mapTk = {};
  allTk.forEach(function (tk) {
    if (tk.id) mapTk[String(tk.id)] = tk;
    if (tk.ma_tk) mapTk[String(tk.ma_tk)] = tk;
  });

  var mapNv = {};
  (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
    var nid = String(n.id || "").trim();
    var nma = String(n.ma_nv || "").trim();
    var nhoten = String(n.ho_ten || nma || nid).trim();
    if (nid) mapNv[nid] = nhoten;
    if (nma) mapNv[nma] = nhoten;
  });

  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var matchRes = matchPaymentsToInvoices_(allGd);
  var matchedRows = [];
  if (refId && matchRes.paymentsByPs[refId]) {
    matchedRows = matchRes.paymentsByPs[refId];
  } else {
    var key = normKyHieu_(kyHieu) + "_" + normSoHd_(soHd);
    var psObj = matchRes.byKey[key];
    if (psObj && matchRes.paymentsByPs[psObj.id]) {
      matchedRows = matchRes.paymentsByPs[psObj.id];
    } else {
      matchedRows = allGd.filter(function (r) {
        if (r.da_xoa || String(r.loai_gd || "").trim().toUpperCase().indexOf("THU") !== 0) return false;
        var matchKh = !kyHieu || normKyHieu_(r.ky_hieu) === normKyHieu_(kyHieu);
        var matchSo = !soHd || normSoHd_(r.so_hd) === normSoHd_(soHd);
        return matchKh && matchSo;
      });
    }
  }

  var payments = matchedRows.map(function (r) {
    var tkInfo = mapTk[String(r.ma_tk_nhan)] || {};
    var nhTen = tkInfo.bank_short_name || tkInfo.bank_name || "";
    var tkDisplay = tkInfo.so_tk ? (nhTen ? nhTen + " - " : "") + tkInfo.so_tk + (tkInfo.chu_tk ? " (" + tkInfo.chu_tk + ")" : "") : (r.ma_tk_nhan || "—");

    var rawNvHh = String(r.nv_hoa_hong || "").trim();
    var nvHhDisplay = rawNvHh ? rawNvHh.split(/[,;]+/).map(function (tok) {
      var k = tok.trim();
      return mapNv[k] || k;
    }).filter(Boolean).join(", ") : "";

    return {
      id: String(r.id || ""),
      ngay: parseToIsoDate_(r.ngay),
      so_tien: Number(r.so_tien) || 0,
      ma_tk_nhan: String(r.ma_tk_nhan || ""),
      hinh_thuc_tt: String(r.hinh_thuc_tt || ""),
      tk_display: tkDisplay,
      tk_bank_short: String(nhTen || ""),
      tk_so_tk: String(tkInfo.so_tk || ""),
      tk_chu_tk: String(tkInfo.chu_tk || ""),
      noi_dung: String(r.noi_dung || ""),
      noi_dung_ck: String(r.noi_dung_ck || ""),
      link_unc: String(r.link_unc || ""),
      ghi_chu: String(r.ghi_chu || ""),
      tao_boi: String(r.tao_boi || r.nguoi_nhap || ""),
      nv_hoa_hong: rawNvHh,
      nv_hoa_hong_display: nvHhDisplay,
      ti_le_hoa_hong: Number(r.ti_le_hoa_hong) || 0,
      tien_hoa_hong: Number(r.tien_hoa_hong) || 0
    };
  });

  payments.sort(function (a, b) {
    return (b.ngay || "").localeCompare(a.ngay || "");
  });

  var targetPs = (refId && matchRes.byId[refId]) || matchRes.byKey[normKyHieu_(kyHieu) + "_" + normSoHd_(soHd)] || null;
  var unassignedAdvances = [];
  if (targetPs && (targetPs.ma_kh || targetPs.kh_id)) {
    var tMa = String(targetPs.ma_kh || "").trim().toUpperCase();
    var tKhId = String(targetPs.kh_id || "").trim().toUpperCase();
    allGd.forEach(function (r) {
      if (r.da_xoa) return;
      var amt = Number(r.so_tien) || 0;
      if (amt <= 0) return;
      var lg = String(r.loai_gd || "").trim().toUpperCase();
      if (lg.indexOf("THU") !== 0 && lg !== "TAM_UNG") return;
      if (String(r.ref_id || "").trim()) return;
      var rId = String(r.id || "").trim();
      if (rId && matchRes.matchedThuIds && matchRes.matchedThuIds[rId]) return;
      var rMa = String(r.ma_kh || "").trim().toUpperCase();
      var rKhId = String(r.kh_id || "").trim().toUpperCase();
      var sameKh = (tMa && rMa === tMa) || (tKhId && rKhId === tKhId);
      if (!sameKh) return;
      var tkInfo = mapTk[String(r.ma_tk_nhan)] || {};
      var nhTen = tkInfo.bank_short_name || tkInfo.bank_name || "";
      var tkDisplay = tkInfo.so_tk ? (nhTen ? nhTen + " - " : "") + tkInfo.so_tk + (tkInfo.chu_tk ? " (" + tkInfo.chu_tk + ")" : "") : (r.ma_tk_nhan || "—");
      unassignedAdvances.push({
        id: rId,
        ngay: parseToIsoDate_(r.ngay),
        so_tien: amt,
        tk_display: tkDisplay,
        noi_dung: String(r.noi_dung || ""),
        ghi_chu: String(r.ghi_chu || "")
      });
    });
    unassignedAdvances.sort(function (a, b) {
      return (b.ngay || "").localeCompare(a.ngay || "");
    });
  }

  var outPayHist = { ok: true, items: payments, unassigned_advances: unassignedAdvances };
  try {
    cachePutChunked_(payHistCacheKey, outPayHist, 180, 8);
  } catch (ePayHistWrite) {}
  return outPayHist;
}

function resolveHangMucLabel_(mapHangMuc, rawCode) {
  var raw = String(rawCode || "").trim();
  var code = (raw || "KE_TOAN").toUpperCase();
  if (mapHangMuc && mapHangMuc[raw]) return mapHangMuc[raw];
  if (mapHangMuc && mapHangMuc[code]) return mapHangMuc[code];
  var defaults = {
    "KE_TOAN": "Kế toán",
    "HOA_HONG": "Hoa hồng",
    "GPKD": "GPKD",
    "THU_KHAC": "Thu khác"
  };
  return defaults[code] || raw || "Kế toán";
}

function formatPaymentRow_(r, mapTk, mapNv, mapKh, mapHangMuc) {
  var rawTk = String(r.ma_tk_nhan || "").trim();
  var tkObj = mapTk[rawTk] || null;
  var tkDisplay = tkObj
    ? ((tkObj.bank_short_name || tkObj.bank_code || "NH") + " - " + (tkObj.so_tk || "") + (tkObj.chu_tk ? " (" + tkObj.chu_tk + ")" : ""))
    : (rawTk === "TIEN_MAT" || rawTk === "TIỀN MẶT" ? "Tiền mặt" : (rawTk || "—"));
  var rawNvHh = String(r.nv_hoa_hong || "").trim();
  var nvHhDisplay = rawNvHh ? rawNvHh.split(/[,;]+/).map(function (t) {
    var k = t.trim();
    return mapNv[k] || k;
  }).join(", ") : "";
  var khObj = (mapKh && (mapKh[String(r.ma_kh || "").trim()] || mapKh[String(r.kh_id || "").trim()])) || {};
  var loaiUp = String(r.loai_gd || "").trim().toUpperCase();
  var soHdTrim = String(r.so_hd || "").trim();
  var refTrim = String(r.ref_id || "").trim();
  var isAdv = (loaiUp === "TAM_UNG") || (soHdTrim.toUpperCase() === "TAM_UNG" && !refTrim);
  var rawHangMuc = String(r.hang_muc || "KE_TOAN").trim() || "KE_TOAN";
  var hangMucTen = resolveHangMucLabel_(mapHangMuc, rawHangMuc);

  return {
    id: String(r.id || ""),
    ngay: parseToIsoDate_(r.ngay),
    loai_gd: String(r.loai_gd || ""),
    is_advance: isAdv,
    ma_kh: String(r.ma_kh || ""),
    kh_id: String(r.kh_id || ""),
    nhom_id: String(r.nhom_id || ""),
    hang_muc: rawHangMuc,
    hang_muc_ten: hangMucTen,
    ten_kh: String(khObj.ten_kh || r.ten_kh || r.ma_kh || ""),
    mst: String(khObj.mst || r.mst || ""),
    ky_hieu: String(r.ky_hieu || ""),
    so_hd: soHdTrim,
    ref_id: refTrim,
    tk_chu_tk: tkObj ? String(tkObj.chu_tk || "") : "",
    tk_bank_short: tkObj ? String(tkObj.bank_short_name || tkObj.bank_code || "") : "",
    tk_so_tk: tkObj ? String(tkObj.so_tk || "") : "",
    so_tien: Number(r.so_tien) || 0,
    ma_tk_nhan: rawTk,
    tk_display: tkDisplay,
    hinh_thuc_tt: String(r.hinh_thuc_tt || ""),
    noi_dung: String(r.noi_dung || ""),
    link_unc: String(r.link_unc || ""),
    ghi_chu: String(r.ghi_chu || ""),
    nv_hoa_hong: rawNvHh,
    nv_hoa_hong_display: nvHhDisplay,
    ti_le_hoa_hong: Number(r.ti_le_hoa_hong) || 0,
    tien_hoa_hong: Number(r.tien_hoa_hong) || 0
  };
}

function apiGetPaymentById(params) {
  params = params || {};
  var auth = requirePermission_(params, "thu_no", "view");
  if (auth.error) return auth;
  var id = String(params.id || "").trim();
  if (!id) return { error: "Thiếu mã giao dịch" };
  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var found = allGd.filter(function (r) { return !r.da_xoa && String(r.id || "").trim() === id; })[0];
  if (!found) return { error: "Không tìm thấy đợt thu tiền " + id };

  var mapTk = {};
  (getSheetObjects_("DB_TAI_KHOAN") || []).forEach(function (tk) {
    if (tk.id) mapTk[String(tk.id)] = tk;
    if (tk.ma_tk) mapTk[String(tk.ma_tk)] = tk;
  });
  var mapNv = {};
  (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
    var nid = String(n.id || "").trim();
    var nma = String(n.ma_nv || "").trim();
    var nhoten = String(n.ho_ten || nma || nid).trim();
    if (nid) mapNv[nid] = nhoten;
    if (nma) mapNv[nma] = nhoten;
  });
  var mapKh = {};
  var rawKhAll = getSheetObjects_("DB_KHACH_HANG", true) || [];
  var allCustomersList = [];
  rawKhAll.forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh).trim()] = k;
    if (k.id) mapKh[String(k.id).trim()] = k;
    if (!k._hidden && !k.da_xoa) {
      allCustomersList.push({ ma_kh: String(k.ma_kh || ""), ten_kh: String(k.ten_kh || "") });
    }
  });

  var mapHangMuc = getDanhMucMap_("HANG_MUC");
  return { ok: true, item: formatPaymentRow_(found, mapTk, mapNv, mapKh, mapHangMuc) };
}

function apiGetAllPayments(params) {
  params = params || {};
  var auth = requirePermission_(params, "thu_no", "view");
  if (auth.error) return auth;
  var tuNgay = String(params.tu_ngay || "").trim();
  var denNgay = String(params.den_ngay || "").trim();
  var q = String(params.q || "").trim().toLowerCase();
  var loaiFilter = String(params.loai_gd || "ALL").trim().toUpperCase();
  var hangMucFilter = String(params.hang_muc || "ALL").trim().toUpperCase();
  var extraFilter = String(params.extra_filter || "ALL").trim().toUpperCase();
  var nvHhFilter = String(params.nv_hoa_hong || "").trim();
  var filterKyHieu = params.ky_hieu;
  var arrKyHieu = [];
  if (filterKyHieu) {
    arrKyHieu = Array.isArray(filterKyHieu)
      ? filterKyHieu.map(function (s) { return String(s || "").trim(); }).filter(Boolean)
      : String(filterKyHieu).split(",").map(function (s) { return s.trim(); }).filter(Boolean);
  }
  var isPayPoolReq = String(params.pageSize || "").toLowerCase() === "all" &&
    !tuNgay && !denNgay && !q &&
    loaiFilter === "ALL" && hangMucFilter === "ALL" &&
    extraFilter === "ALL" && !nvHhFilter && arrKyHieu.length === 0;
  var payPoolCacheKey = "";
  if (isPayPoolReq) {
    payPoolCacheKey = "pay_pool_v1|" +
      cacheVer_("DB_GIAO_DICH") + "|" +
      cacheVer_("DB_KHACH_HANG") + "|" +
      cacheVer_("DB_DANH_MUC") + "|" +
      cacheVer_("DB_TAI_KHOAN") + "|" +
      cacheVer_("DB_NHAN_VIEN");
    try {
      var cachedPay = cacheGetChunked_(payPoolCacheKey, 30);
      if (cachedPay) return cachedPay;
    } catch (ePayRead) {}
  }

  var mapTk = {};
  (getSheetObjects_("DB_TAI_KHOAN") || []).forEach(function (tk) {
    if (tk.id) mapTk[String(tk.id)] = tk;
    if (tk.ma_tk) mapTk[String(tk.ma_tk)] = tk;
  });
  var mapNv = {};
  (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
    var nid = String(n.id || "").trim();
    var nma = String(n.ma_nv || "").trim();
    var nhoten = String(n.ho_ten || nma || nid).trim();
    if (nid) mapNv[nid] = nhoten;
    if (nma) mapNv[nma] = nhoten;
  });
  var mapKh = {};
  var rawKhAll = getSheetObjects_("DB_KHACH_HANG", true) || [];
  var allCustomersList = [];
  rawKhAll.forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh).trim()] = k;
    if (k.id) mapKh[String(k.id).trim()] = k;
    if (!k._hidden && !k.da_xoa) {
      allCustomersList.push({ ma_kh: String(k.ma_kh || ""), ten_kh: String(k.ten_kh || "") });
    }
  });

  var mapHangMuc = getDanhMucMap_("HANG_MUC");
  var distinctKyHieuSet = {};
  var items = [];
  (getSheetObjects_("DB_GIAO_DICH") || []).forEach(function (r) {
    if (r.da_xoa) return;
    var loai = String(r.loai_gd || "").trim().toUpperCase();
    var khKeyRaw = String(r.ky_hieu || "").trim();
    if (khKeyRaw) distinctKyHieuSet[khKeyRaw] = true;
    if (loai !== "THU" && loai !== "TAM_UNG") return;

    var row = formatPaymentRow_(r, mapTk, mapNv, mapKh, mapHangMuc);
    if (tuNgay && (!row.ngay || row.ngay < tuNgay)) return;
    if (denNgay && (!row.ngay || row.ngay > denNgay)) return;
    if (loaiFilter === "TAM_UNG" && !row.is_advance) return;
    if (loaiFilter === "THU" && row.is_advance) return;
    if (hangMucFilter && hangMucFilter !== "ALL" && String(row.hang_muc || "").toUpperCase() !== hangMucFilter) return;
    if (arrKyHieu.length > 0 && arrKyHieu.indexOf(row.ky_hieu) < 0) return;
    if (extraFilter === "CO_HH" && !(row.nv_hoa_hong || row.tien_hoa_hong > 0 || row.ti_le_hoa_hong > 0)) return;
    if (extraFilter === "CHUA_GAN" && !( !row.ref_id && (!row.so_hd || row.so_hd.toUpperCase() === "TAM_UNG") )) return;
    if (nvHhFilter) {
      var nvTokens = String(row.nv_hoa_hong || "").split(",").map(function (s) { return s.trim(); }).filter(Boolean);
      var nvMatched = nvTokens.some(function (t) { return !!nvFilterMatch[t]; });
      if (!nvMatched) return;
    }
    if (q) {
      var hay = (row.ma_kh + " " + row.ten_kh + " " + row.mst + " " + row.so_hd + " " + row.ky_hieu + " " + row.hang_muc_ten + " " + row.noi_dung + " " + row.nv_hoa_hong_display + " " + row.tk_display).toLowerCase();
      if (hay.indexOf(q) < 0) return;
    }
    items.push(row);
  });

  items.sort(function (a, b) {
    if ((b.ngay || "") !== (a.ngay || "")) return (b.ngay || "").localeCompare(a.ngay || "");
    return String(b.id || "").localeCompare(String(a.id || ""));
  });

  var totalAmount = items.reduce(function (s, it) { return s + (it.so_tien || 0); }, 0);
  var totalCommission = items.reduce(function (s, it) { return s + (it.tien_hoa_hong || 0); }, 0);
  var total = items.length;
  var isAll = String(params.pageSize || "").toLowerCase() === "all";
  var page = Math.max(1, parseInt(params.page, 10) || 1);
  var pageSize = isAll ? Math.max(1, total) : Math.min(500, Math.max(10, parseInt(params.pageSize, 10) || 20));
  var totalPages = isAll ? 1 : Math.max(1, Math.ceil(total / pageSize));
  if (page > totalPages) page = totalPages;
  var start = (page - 1) * pageSize;

  var payResult = {
    ok: true,
    items: isAll ? items : items.slice(start, start + pageSize),
    total: total,
    page: page,
    pageSize: isAll ? "all" : pageSize,
    totalPages: totalPages,
    totalAmount: totalAmount,
    totalCommission: totalCommission,
    distinctKyHieu: Object.keys(distinctKyHieuSet).sort()
  };
  if (payPoolCacheKey) {
    try { cachePutChunked_(payPoolCacheKey, JSON.stringify(payResult), 180, 30); } catch (ePayWrite) {}
  }
  return payResult;
}

/**
 * Lấy danh sách biểu phí của một khách hàng để chọn/gán thêm khi chỉnh sửa đợt thu tiền
 * Tự động loại trừ đợt thu đang sửa khỏi số đã thu để hiển thị đúng công nợ còn lại
 */
function apiGetCustomerInvoicesForPayment(params) {
  params = params || {};
  var auth = requirePermission_(params, [["thu_no", "create"], ["thu_no", "edit"], ["bieu_phi", "view"]]);
  if (auth.error) return auth;
  var maKh = String(params.ma_kh || "").trim();
  var khId = String(params.kh_id || "").trim();
  var excludeId = String(params.exclude_payment_id || "").trim();

  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var excludeRow = excludeId ? allGd.filter(function (r) { return !r.da_xoa && String(r.id || "").trim() === excludeId; })[0] : null;
  if (excludeRow) {
    if (!maKh) maKh = String(excludeRow.ma_kh || "").trim();
    if (!khId) khId = String(excludeRow.kh_id || "").trim();
  }

  // Tính liên kết hiện tại (trước khi loại trừ) để xác định biểu phí đang gắn với đợt thu này
  var fullMatch = matchPaymentsToInvoices_(allGd);
  var linkedPsId = "";
  if (excludeRow) {
    var rRef = String(excludeRow.ref_id || "").trim();
    if (rRef && fullMatch.byId[rRef]) {
      linkedPsId = rRef;
    } else {
      var rawSo = String(excludeRow.so_hd || "").trim();
      if (rawSo && rawSo.toUpperCase() !== "TAM_UNG") {
        var key = normKyHieu_(excludeRow.ky_hieu) + "_" + normSoHd_(rawSo);
        if (fullMatch.byKey[key]) linkedPsId = fullMatch.byKey[key].id;
      }
    }
  }

  // Tính lại công nợ loại trừ chính đợt thu đang sửa
  var gdWithoutCurrent = excludeId
    ? allGd.filter(function (r) { return String(r.id || "").trim() !== excludeId; })
    : allGd;
  var matchRes = matchPaymentsToInvoices_(gdWithoutCurrent);
  var mapHangMuc = getDanhMucMap_("HANG_MUC");

  var maKhUp = maKh.toUpperCase();
  var khIdUp = khId.toUpperCase();
  var invoices = [];

  allGd.forEach(function (r) {
    if (r.da_xoa || String(r.loai_gd || "").trim().toUpperCase() !== "PHAT_SINH") return;
    var psId = String(r.id || "").trim();
    var rMa = String(r.ma_kh || "").trim().toUpperCase();
    var rKhId = String(r.kh_id || "").trim().toUpperCase();
    var sameCust = (maKhUp && rMa === maKhUp) || (khIdUp && rKhId === khIdUp);
    var isLinked = (linkedPsId && psId === linkedPsId);
    if (!sameCust && !isLinked) return;

    var tong = Number(r.so_tien) || 0;
    var daThu = matchRes.paidByPs[psId] || 0;
    var conLai = Math.max(0, tong - daThu);
    var trangThai = "CHUA_TT";
    if (daThu >= tong && tong > 0) trangThai = "DA_TT";
    else if (daThu > 0) trangThai = "TT_MOT_PHAN";

    invoices.push({
      id: psId,
      ngay: parseToIsoDate_(r.ngay),
      ky_hieu: String(r.ky_hieu || "").trim(),
      so: String(r.so_hd || "").trim(),
      ma_kh: String(r.ma_kh || "").trim(),
      kh_id: String(r.kh_id || "").trim(),
      nhom_id: String(r.nhom_id || "").trim(),
      hang_muc: String(r.hang_muc || "KE_TOAN").trim(),
      hang_muc_ten: lookupTen_(mapHangMuc, r.hang_muc) || String(r.hang_muc || "Kế toán"),
      noi_dung: String(r.noi_dung || ""),
      tong: tong,
      da_thu: daThu,
      con_lai: conLai,
      trang_thai: trangThai,
      is_linked: isLinked
    });
  });

  invoices.sort(function (a, b) {
    if (a.is_linked !== b.is_linked) return a.is_linked ? -1 : 1;
    var aPaid = a.con_lai <= 0 ? 1 : 0;
    var bPaid = b.con_lai <= 0 ? 1 : 0;
    if (aPaid !== bPaid) return aPaid - bPaid;
    if (b.ngay !== a.ngay) return (b.ngay || "").localeCompare(a.ngay || "");
    return (Number(b.so) || 0) - (Number(a.so) || 0);
  });

  return {
    ok: true,
    items: invoices,
    linked_invoice_id: linkedPsId
  };
}

/**
 * Gán các khoản thu tạm ứng (TAM_UNG) vào một biểu phí thông qua ref_id
 */
function apiAssignAdvanceToInvoice(p) {
  p = p || {};
  var auth = requirePermission_(p, "thu_no", "edit");
  if (auth.error) return auth;
  var refId = String(p.ref_id || "").trim();
  var advanceIds = Array.isArray(p.advance_ids) ? p.advance_ids.map(function (x) { return String(x || "").trim(); }).filter(Boolean) : [];
  if (!refId) return { error: "Thiếu mã biểu phí cần gán" };
  if (!advanceIds.length) return { error: "Vui lòng chọn ít nhất một khoản tạm ứng" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var ss = getSs_();
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["ref_id"]);
    var t = readTable_("DB_GIAO_DICH");
    var cId = colOf_(t, "id");
    var cRef = colOf_(t, "ref_id");
    if (cId < 0 || cRef < 0) return { error: "Không tìm thấy cột id hoặc ref_id trong DB_GIAO_DICH" };

    var email = getCurrentActor_();
    var now = new Date();
    var updated = 0;

    for (var i = 0; i < t.values.length; i++) {
      var rowId = String(t.values[i][cId] || "").trim();
      if (advanceIds.indexOf(rowId) >= 0) {
        var row = t.values[i].slice();
        row[cRef] = refId;
        setCol_(t, row, "sua_luc", now);
        setCol_(t, row, "sua_boi", email);
        t.sh.getRange(i + 2, 1, 1, t.head.length).setValues([row]);
        updated++;
      }
    }

    if (updated > 0) bumpVer_("DB_GIAO_DICH");
    return { ok: true, count: updated, message: "Đã gán " + updated + " khoản tạm ứng vào biểu phí!" };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cập nhật một đợt thu tiền đã ghi nhận
 */
function apiUpdatePayment(p) {
  p = p || {};
  var auth = requirePermission_(p, "thu_no", "edit");
  if (auth.error) return auth;
  var id = String(p.id || "").trim();
  if (!id) return { error: "Thiếu mã đợt thu tiền" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };

  try {
    var ss = getSs_();
    ensureSheetColumns_(ss, "DB_GIAO_DICH", ["ref_id"]);
    var t = readTable_("DB_GIAO_DICH");
    var idx = findRowIdx_(t, "id", id);
    if (idx < 0) return { error: "Không tìm thấy giao dịch " + id };

    var row = t.values[idx].slice();
    var now = new Date();
    var email = Session.getActiveUser().getEmail() || "";
    var hasAllocations = Array.isArray(p.allocations);
    var allocs = hasAllocations ? p.allocations : null;

    var ngayDate = null;
    if (p.ngay) {
      var d = new Date(p.ngay + (p.ngay.indexOf("T") === -1 ? "T00:00:00" : ""));
      if (!isNaN(d.getTime())) {
        ngayDate = d;
        setCol_(t, row, "ngay", d);
      }
    }

    var totalAmtInput = (p.so_tien != null && !isNaN(Number(p.so_tien))) ? Number(p.so_tien) : (Number(row[colOf_(t, "so_tien")]) || 0);
    if (totalAmtInput <= 0) return { error: "Số tiền thu phải lớn hơn 0" };

    var totalCommAmt = p.tien_hoa_hong !== undefined ? (Number(p.tien_hoa_hong) || 0) : (Number(row[colOf_(t, "tien_hoa_hong")]) || 0);
    var commPct = p.ti_le_hoa_hong !== undefined ? (Number(p.ti_le_hoa_hong) || 0) : (Number(row[colOf_(t, "ti_le_hoa_hong")]) || 0);
    var commStaff = p.nv_hoa_hong !== undefined ? String(p.nv_hoa_hong).trim() : String(row[colOf_(t, "nv_hoa_hong")] || "").trim();

    if (p.ma_tk_nhan !== undefined) setCol_(t, row, "ma_tk_nhan", String(p.ma_tk_nhan).trim());
    if (p.hinh_thuc_tt !== undefined) setCol_(t, row, "hinh_thuc_tt", String(p.hinh_thuc_tt).trim());
    if (p.hang_muc !== undefined && String(p.hang_muc).trim()) setCol_(t, row, "hang_muc", String(p.hang_muc).trim());
    if (p.nv_hoa_hong !== undefined) setCol_(t, row, "nv_hoa_hong", commStaff);
    if (p.ti_le_hoa_hong !== undefined) setCol_(t, row, "ti_le_hoa_hong", commPct);
    if (p.link_unc !== undefined) setCol_(t, row, "link_unc", String(p.link_unc).trim());
    if (p.ghi_chu !== undefined) setCol_(t, row, "ghi_chu", String(p.ghi_chu).trim());

    var firstRowAmt = totalAmtInput;
    var firstRowComm = totalCommAmt;
    var extraRowsToAppend = [];

    if (hasAllocations) {
      if (allocs.length === 0) {
        setCol_(t, row, "ref_id", "");
        setCol_(t, row, "ky_hieu", "");
        setCol_(t, row, "so_hd", "TAM_UNG");
        setCol_(t, row, "so_tien", totalAmtInput);
        if (p.tien_hoa_hong !== undefined) setCol_(t, row, "tien_hoa_hong", totalCommAmt);
        if (p.noi_dung !== undefined) setCol_(t, row, "noi_dung", String(p.noi_dung).trim());
      } else if (allocs.length === 1) {
        var a0 = allocs[0];
        var a0Amt = Number(a0.so_tien) > 0 ? Number(a0.so_tien) : totalAmtInput;
        firstRowAmt = a0Amt;
        setCol_(t, row, "loai_gd", "THU");
        setCol_(t, row, "ref_id", String(a0.ref_id || a0.id || "").trim());
        setCol_(t, row, "ky_hieu", String(a0.ky_hieu || "").trim());
        setCol_(t, row, "so_hd", String(a0.so_hd || a0.so || "").trim());
        if (a0.hang_muc) setCol_(t, row, "hang_muc", String(a0.hang_muc).trim());
        else if (p.hang_muc !== undefined && String(p.hang_muc).trim()) setCol_(t, row, "hang_muc", String(p.hang_muc).trim());
        setCol_(t, row, "so_tien", a0Amt);
        if (p.tien_hoa_hong !== undefined) setCol_(t, row, "tien_hoa_hong", totalCommAmt);
        if (p.noi_dung !== undefined) setCol_(t, row, "noi_dung", String(p.noi_dung).trim());
      } else {
        // Phân bổ nhiều biểu phí: cập nhật dòng hiện tại cho biểu phí đầu tiên, tạo thêm dòng THU cho các biểu phí còn lại
        var validAllocs = allocs.filter(function (a) { return Number(a.so_tien) > 0; });
        if (!validAllocs.length) return { error: "Vui lòng nhập số tiền phân bổ hợp lệ cho các biểu phí đã chọn" };
        var sumAlloc = validAllocs.reduce(function (s, a) { return s + Number(a.so_tien); }, 0);

        var first = validAllocs[0];
        firstRowAmt = Number(first.so_tien);
        firstRowComm = (totalCommAmt > 0 && sumAlloc > 0) ? Math.round(totalCommAmt * (firstRowAmt / sumAlloc)) : 0;

        setCol_(t, row, "loai_gd", "THU");
        setCol_(t, row, "ref_id", String(first.ref_id || first.id || "").trim());
        setCol_(t, row, "ky_hieu", String(first.ky_hieu || "").trim());
        setCol_(t, row, "so_hd", String(first.so_hd || first.so || "").trim());
        if (first.hang_muc) setCol_(t, row, "hang_muc", String(first.hang_muc).trim());
        else if (p.hang_muc !== undefined && String(p.hang_muc).trim()) setCol_(t, row, "hang_muc", String(p.hang_muc).trim());
        setCol_(t, row, "so_tien", firstRowAmt);
        setCol_(t, row, "tien_hoa_hong", firstRowComm);
        var baseDesc = p.noi_dung !== undefined ? String(p.noi_dung).trim() : String(row[colOf_(t, "noi_dung")] || "").trim();
        var firstCode = (first.ky_hieu ? first.ky_hieu + "-" : "") + (first.so_hd || first.so || "");
        setCol_(t, row, "noi_dung", first.noi_dung ? String(first.noi_dung).trim() : (baseDesc + (firstCode ? " (BP " + firstCode + ")" : "")));

        var remainingComm = Math.max(0, totalCommAmt - firstRowComm);
        var timeStamp = Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss");
        for (var ai = 1; ai < validAllocs.length; ai++) {
          var al = validAllocs[ai];
          var alAmt = Number(al.so_tien);
          var isLast = (ai === validAllocs.length - 1);
          var alComm = isLast ? remainingComm : ((totalCommAmt > 0 && sumAlloc > 0) ? Math.round(totalCommAmt * (alAmt / sumAlloc)) : 0);
          remainingComm = Math.max(0, remainingComm - alComm);

          var newRow = row.slice();
          var alCode = (al.ky_hieu ? al.ky_hieu + "-" : "") + (al.so_hd || al.so || "");
          setCol_(t, newRow, "id", "GD-THU-" + timeStamp + "-" + (ai + 1));
          setCol_(t, newRow, "loai_gd", "THU");
          setCol_(t, newRow, "ref_id", String(al.ref_id || al.id || "").trim());
          setCol_(t, newRow, "ky_hieu", String(al.ky_hieu || "").trim());
          setCol_(t, newRow, "so_hd", String(al.so_hd || al.so || "").trim());
          if (al.hang_muc) setCol_(t, newRow, "hang_muc", String(al.hang_muc).trim());
          else if (p.hang_muc !== undefined && String(p.hang_muc).trim()) setCol_(t, newRow, "hang_muc", String(p.hang_muc).trim());
          setCol_(t, newRow, "so_tien", alAmt);
          setCol_(t, newRow, "tien_hoa_hong", alComm);
          setCol_(t, newRow, "ti_le_hoa_hong", commPct);
          setCol_(t, newRow, "nv_hoa_hong", commStaff);
          setCol_(t, newRow, "noi_dung", al.noi_dung ? String(al.noi_dung).trim() : (baseDesc + (alCode ? " (BP " + alCode + ")" : "")));
          setCol_(t, newRow, "tao_luc", now);
          setCol_(t, newRow, "tao_boi", email);
          setCol_(t, newRow, "sua_luc", now);
          setCol_(t, newRow, "sua_boi", email);
          setCol_(t, newRow, "da_xoa", false);
          extraRowsToAppend.push(newRow);
        }
      }
    } else {
      if (p.so_tien != null && !isNaN(Number(p.so_tien))) {
        setCol_(t, row, "so_tien", totalAmtInput);
      }
      if (p.tien_hoa_hong !== undefined) setCol_(t, row, "tien_hoa_hong", totalCommAmt);
      if (p.noi_dung !== undefined) setCol_(t, row, "noi_dung", String(p.noi_dung).trim());
    }

    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    if (extraRowsToAppend.length > 0) {
      t.sh.getRange(t.sh.getLastRow() + 1, 1, extraRowsToAppend.length, t.head.length).setValues(extraRowsToAppend);
    }
    bumpVer_("DB_GIAO_DICH");
    writeAuditLog_("thu_no", "UPDATE", id, "Cập nhật đợt thu tiền " + id, null, { so_tien: totalAmtInput });

    // Đồng bộ sang DB_HOA_HONG nếu có dòng tham chiếu gd_id / ref_id === id
    try {
      var shHh = ss.getSheetByName("DB_HOA_HONG");
      if (shHh && shHh.getLastRow() >= 2) {
        var tHh = readTable_("DB_HOA_HONG");
        var cGdId = colOf_(tHh, "gd_id");
        var cRefId = colOf_(tHh, "ref_id");
        var dirtyHh = false;
        for (var hi = 0; hi < tHh.values.length; hi++) {
          var hRow = tHh.values[hi];
          var matchGd = (cGdId >= 0 && String(hRow[cGdId]).trim() === id) ||
                        (cRefId >= 0 && String(hRow[cRefId]).trim() === id);
          if (!matchGd) continue;
          var newHRow = hRow.slice();
          if (ngayDate) {
            setCol_(tHh, newHRow, "ngay", ngayDate);
            setCol_(tHh, newHRow, "thang", Utilities.formatDate(ngayDate, TZ_, "yyyy-MM"));
          }
          setCol_(tHh, newHRow, "so_tien", firstRowAmt);
          setCol_(tHh, newHRow, "tien_thu", firstRowAmt);
          if (p.nv_hoa_hong !== undefined) {
            setCol_(tHh, newHRow, "nv_hoa_hong", commStaff);
            setCol_(tHh, newHRow, "ma_nv", commStaff);
          }
          if (p.ti_le_hoa_hong !== undefined) {
            setCol_(tHh, newHRow, "ti_le_hoa_hong", commPct);
            setCol_(tHh, newHRow, "ti_le", commPct);
          }
          if (p.tien_hoa_hong !== undefined || extraRowsToAppend.length > 0) {
            setCol_(tHh, newHRow, "tien_hoa_hong", firstRowComm);
            setCol_(tHh, newHRow, "hoa_hong", firstRowComm);
          }
          if (p.noi_dung !== undefined) setCol_(tHh, newHRow, "noi_dung", String(p.noi_dung).trim());
          setCol_(tHh, newHRow, "sua_luc", now);
          setCol_(tHh, newHRow, "sua_boi", email);
          tHh.sh.getRange(hi + 2, 1, 1, tHh.head.length).setValues([newHRow]);
          dirtyHh = true;
        }
        if (dirtyHh) bumpVer_("DB_HOA_HONG");
      }
    } catch (eHh) {
      console.warn("Sync DB_HOA_HONG err:", eHh);
    }

    var msg = extraRowsToAppend.length > 0
      ? ("Đã cập nhật và tách phân bổ cho " + (extraRowsToAppend.length + 1) + " biểu phí thành công")
      : "Đã cập nhật đợt thu tiền thành công";
    return { ok: true, message: msg, extraCount: extraRowsToAppend.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Xóa một đợt thu tiền đã ghi nhận (hoàn lại số nợ cho biểu phí)
 */
function apiDeletePayment(p) {
  p = p || {};
  var auth = requirePermission_(p, "thu_no", "delete");
  if (auth.error) return auth;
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
    writeAuditLog_("thu_no", "DELETE", id, "Xóa đợt thu tiền " + id, null, { hard: hard });
    return { ok: true, message: "Đã xóa đợt thu tiền thành công (đã hoàn lại nợ cho biểu phí)" };
  } finally {
    lock.releaseLock();
  }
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

function apiGetCustomerDetail(params) {
  params = params || {};
  var auth = requirePermission_(params, "khach_hang", "view");
  if (auth.error) return auth;
  var maKH = String(params.ma_kh || "").trim();
  var idKH = String(params.id || "").trim();
  if (!maKH && !idKH) return { error: "Thiếu thông tin khách hàng (ma_kh hoặc id)" };

  var mode = String(params.mode || "all").toLowerCase();
  if (mode !== "core" && mode !== "extra") mode = "all";

  var verSheets = mode === "core"
    ? ["DB_KHACH_HANG", "DB_NHOM_KH", "DB_DANH_MUC", "DB_TAI_KHOAN_KH"]
    : (mode === "extra"
      ? ["DB_KHACH_HANG", "DB_DANH_MUC", "DB_LICH_SU_HOAT_DONG", "DB_PHI_DV", "DB_PHAN_CONG", "DB_NHAN_VIEN"]
      : ["DB_KHACH_HANG", "DB_NHOM_KH", "DB_DANH_MUC", "DB_TAI_KHOAN_KH", "DB_LICH_SU_HOAT_DONG", "DB_PHI_DV", "DB_PHAN_CONG", "DB_NHAN_VIEN"]);

  var verSig = getSheetVersSig_(verSheets);
  var cacheKey = "kh_dtl_v2|" + mode + "|" + (idKH || maKH) + "|" + verSig;
  try {
    var hit = getScriptCache_().get(cacheKey);
    if (hit) return JSON.parse(hit);
  } catch (eCacheRead) {}

  var customers = getSheetObjects_("DB_KHACH_HANG", true);
  var kh = null;
  if (idKH) {
    for (var i = 0; i < customers.length; i++) {
      if (String(customers[i].id || "").trim() === idKH) { kh = customers[i]; break; }
    }
  }
  if (!kh && maKH) {
    var maKHUpper = maKH.toUpperCase();
    for (var i2 = 0; i2 < customers.length; i2++) {
      if (String(customers[i2].ma_kh || "").trim().toUpperCase() === maKHUpper) { kh = customers[i2]; break; }
    }
  }
  if (!kh) return { error: "Không tìm thấy khách hàng " + (idKH || maKH) };

  maKH = String(kh.ma_kh || "");
  idKH = String(kh.id || "");

  var needCore = (mode === "core" || mode === "all");
  var needExtra = (mode === "extra" || mode === "all");

  var dmKeys = ["LOAI_DV"];
  if (needCore) dmKeys.push("LOAI_HINH", "NHOM_TAI_KHOAN");
  if (needExtra) dmKeys.push("TRANG_THAI_KH", "LOAI_LICH", "LOAI_PHI", "VAI_TRO");
  var dmAll = getDanhMucMapsBulk_(dmKeys);
  var mapHinh = dmAll.LOAI_HINH || {};
  var mapDv = dmAll.LOAI_DV || {};
  var mapNhomTk = dmAll.NHOM_TAI_KHOAN || {};
  var mapTrangThai = dmAll.TRANG_THAI_KH || {};
  var mapLoaiLich = dmAll.LOAI_LICH || {};
  var mapLoaiPhi = dmAll.LOAI_PHI || {};
  var mapVaiTro = dmAll.VAI_TRO || {};

  var khOut = null;
  var chiNhanh = [];
  var taiKhoan = [];

  if (needCore) {
    khOut = Object.assign({}, kh);
    khOut.bo_theo_doi = isBoTheoDoi_(khOut.theo_doi);
    khOut.loai_hinh_ten = lookupTen_(mapHinh, khOut.loai_hinh);
    khOut.loai_dv_ten = lookupTen_(mapDv, khOut.loai_dv);
    khOut.xuat_hoa_don = (khOut.xuat_hoa_don === true || khOut.xuat_hoa_don === "TRUE" || khOut.xuat_hoa_don === 1);
    khOut.dia_chi = String(pick_(khOut, ["dia_chi", "diachi", "dia_chi_cty", "address"]) || "");
    khOut.ke_khai_gtgt = String(pick_(khOut, ["ke_khai_gtgt"]) || "");
    khOut.ngay_thanh_lap = formatDmyStr_(pick_(khOut, ["ngay_thanh_lap"]));
    khOut.nguoi_lien_he = String(pick_(khOut, ["nguoi_lien_he"]) || "");
    khOut.chuc_danh_nlh = String(pick_(khOut, ["chuc_danh_nlh"]) || "");
    khOut.sdt_nlh = String(pick_(khOut, ["sdt_nlh"]) || "").replace(/^'/, "");
    khOut.email_nlh = String(pick_(khOut, ["email_nlh"]) || "");

    var tenCha = "";
    if (khOut.kh_id_cha || khOut.ma_kh_cha) {
      for (var j = 0; j < customers.length; j++) {
        if ((khOut.kh_id_cha && String(customers[j].id) === String(khOut.kh_id_cha)) ||
            (khOut.ma_kh_cha && String(customers[j].ma_kh) === String(khOut.ma_kh_cha))) {
          tenCha = customers[j].ten_kh || "";
          break;
        }
      }
    }
    khOut.ten_kh_cha = tenCha;

    khOut.ten_nhom = "";
    khOut.ma_nhom = "";
    if (khOut.nhom_id) {
      try {
        var allG = getSheetObjects_("DB_NHOM_KH") || [];
        for (var gi = 0; gi < allG.length; gi++) {
          if (String(allG[gi].id) === String(khOut.nhom_id)) {
            khOut.ten_nhom = allG[gi].ten_nhom || "";
            khOut.ma_nhom = allG[gi].ma_nhom || "";
            break;
          }
        }
      } catch (eGr) {}
    }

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

    taiKhoan = (getSheetObjects_("DB_TAI_KHOAN_KH") || []).filter(function (r) {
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
        ghi_chu: String(r.ghi_chu || ""),
        thu_tu: Number(r.thu_tu) || 0
      };
    }).sort(function (a, b) {
      var oa = a.thu_tu > 0 ? a.thu_tu : 999999;
      var ob = b.thu_tu > 0 ? b.thu_tu : 999999;
      return oa - ob;
    });
  }

  var lich = [];
  var phi = [];
  var phiHienHanh = null;
  var phanCong = [];
  var trangThaiHienTai = "";
  var trangThaiHienTaiTen = "";

  if (needExtra) {
    lich = getSheetObjects_("DB_LICH_SU_HOAT_DONG").filter(function (r) {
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
    if (khOut) {
      khOut.trang_thai = trangThaiHienTai;
      khOut.trang_thai_ten = trangThaiHienTaiTen;
    }

    var today4 = new Date();
    today4.setHours(0, 0, 0, 0);
    var today4Ms = today4.getTime();
    phi = getSheetObjects_("DB_PHI_DV").filter(function (r) {
      return (idKH && String(r.kh_id) === idKH) || String(r.ma_kh) === maKH;
    }).map(function (r) {
      var kp = normKieuPhi_(r.kieu_phi);
      var denStr = String(r.den_ngay || "");
      return {
        id: String(r.id || ""),
        kh_id: String(r.kh_id || ""),
        ma_kh: String(r.ma_kh || ""),
        ten_dich_vu: String(r.ten_dich_vu || ""),
        ten_dich_vu_ten: lookupTen_(mapDv, r.ten_dich_vu) || String(r.ten_dich_vu || ""),
        kieu_phi: kp,
        kieu_phi_ten: kieuPhiLabel_(kp),
        mo_ta: String(r.mo_ta || ""),
        tai_lieu: String(r.tai_lieu || ""),
        xuat_hoa_don: (r.xuat_hoa_don === true || r.xuat_hoa_don === "TRUE" || r.xuat_hoa_don === 1 ||
          String(r.xuat_hoa_don || "").toUpperCase() === "TRUE"),
        ngay_chot: String(r.ngay_chot || ""),
        ngay_ap_dung: String(r.ngay_ap_dung || ""),
        den_ngay: denStr,
        hieu_luc: computePhiStatus_(r.ngay_ap_dung, denStr, today4Ms),
        loai_phi: String(r.loai_phi || ""),
        loai_phi_ten: lookupTen_(mapLoaiPhi, r.loai_phi) || String(r.loai_phi || ""),
        so_tien: parseNullableMoney_(r.so_tien),
        loai_vat: String(r.loai_vat || "CHUA_VAT"),
        ghi_chu: String(r.ghi_chu || "")
      };
    });
    phi.sort(function (a, b) { return (parseDmy_(b.ngay_ap_dung) || 0) - (parseDmy_(a.ngay_ap_dung) || 0); });
    phiHienHanh = pickActivePhi_(phi, today4Ms);

    var todayNvIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
    var mapNv = {};
    (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
      var stNv = computeStaffStatus_(n, todayNvIso);
      var info = { ten: String(n.ho_ten || n.ma_nv || ""), trang_thai: stNv };
      if (n.ma_nv != null && String(n.ma_nv) !== "") mapNv[String(n.ma_nv)] = info;
      if (n.id != null && String(n.id) !== "" && !mapNv[String(n.id)]) mapNv[String(n.id)] = info;
    });
    phanCong = getSheetObjects_("DB_PHAN_CONG").filter(function (r) {
      return (idKH && String(r.kh_id) === idKH) || String(r.ma_kh) === maKH;
    }).map(function (r) {
      var nvInfo = mapNv[String(r.ma_nv)] || null;
      return {
        id: String(r.id || ""),
        kh_id: String(r.kh_id || ""),
        ma_kh: String(r.ma_kh || ""),
        ma_nv: String(r.ma_nv || ""),
        ten_nv: nvInfo ? nvInfo.ten : "",
        nv_trang_thai: nvInfo ? nvInfo.trang_thai : "",
        nv_nghi: !!(nvInfo && nvInfo.trang_thai === "NGHI_VIEC"),
        vai_tro: String(r.vai_tro || ""),
        vai_tro_ten: lookupTen_(mapVaiTro, r.vai_tro) || String(r.vai_tro || ""),
        tu_ngay: String(r.tu_ngay || ""),
        den_ngay: String(r.den_ngay || "")
      };
    });
  }

  var out = {
    _mode: mode,
    ma_kh: maKH,
    id_kh: idKH,
    khach: khOut,
    chi_nhanh: chiNhanh,
    lich: lich,
    phi: phi,
    phi_hien_hanh: phiHienHanh,
    phan_cong: phanCong,
    tai_khoan: taiKhoan,
    giao_dich: [],
    trang_thai: trangThaiHienTai,
    trang_thai_ten: trangThaiHienTaiTen
  };

  try {
    getScriptCache_().put(cacheKey, JSON.stringify(out), 600);
  } catch (eCacheWrite) {}

  return out;
}

/** Xuất đầy đủ thông tin khách hàng và các bảng liên quan trong 1 lần gọi. */
function apiExportCustomersFull(params) {
  params = params || {};
  var auth = requirePermission_(params, "khach_hang", "export");
  if (auth.error) return auth;
  var reqMas = Array.isArray(params.ma_khs) ? params.ma_khs : [];
  var filterByReq = reqMas.length > 0;
  var maSet = {};
  for (var i = 0; i < reqMas.length; i++) {
    maSet[String(reqMas[i] || "").trim()] = true;
  }

  var allCustomers = getSheetObjects_("DB_KHACH_HANG", true);
  var byId = {};
  var byMa = {};
  var targetById = {};
  var targetByMa = {};
  var targetCustomers = [];

  for (var c = 0; c < allCustomers.length; c++) {
    var cu = allCustomers[c];
    var cid = String(cu.id || "");
    var cma = String(cu.ma_kh || "");
    if (cid) byId[cid] = cu;
    if (cma) byMa[cma] = cu;
    if (!filterByReq || (cma && maSet[cma])) {
      targetCustomers.push(cu);
      if (cid) targetById[cid] = cu;
      if (cma) targetByMa[cma] = cu;
    }
  }

  var mapHinh = getDanhMucMap_("LOAI_HINH");
  var mapDv = getDanhMucMap_("LOAI_DV");
  var mapTrangThai = getDanhMucMap_("TRANG_THAI_KH");
  var mapLoaiLich = getDanhMucMap_("LOAI_LICH");
  var mapLoaiPhi = getDanhMucMap_("LOAI_PHI");
  var mapVaiTro = getDanhMucMap_("VAI_TRO");
  var mapNhomTk = getDanhMucMap_("NHOM_TAI_KHOAN");

  var mapNhomKh = {};
  (getSheetObjects_("DB_NHOM_KH") || []).forEach(function (g) {
    if (g.id) mapNhomKh[String(g.id)] = g.ten_nhom || g.ma_nhom || "";
  });

  var mapNv = {};
  (getSheetObjects_("DB_NHAN_VIEN") || []).forEach(function (n) {
    if (n.ma_nv) mapNv[String(n.ma_nv)] = n.ho_ten || "";
  });

  function resolveCustomer(r) {
    var rid = String(r.kh_id || "");
    var rma = String(r.ma_kh || "");
    if (rid && targetById[rid]) return targetById[rid];
    if (rma && targetByMa[rma]) return targetByMa[rma];
    return null;
  }

  var today = new Date();
  today.setHours(0, 0, 0, 0);

  // 1. Lịch sử hoạt động + trạng thái hiện tại
  var lichOut = [];
  var bestSt = {};
  (getSheetObjects_("DB_LICH_SU_HOAT_DONG") || []).forEach(function (r) {
    var cust = resolveCustomer(r);
    if (!cust) return;
    var kMa = String(cust.ma_kh || "");
    var loaiTen = lookupTen_(mapLoaiLich, r.loai) || String(r.loai || "");
    var ttTen = lookupTen_(mapTrangThai, r.trang_thai) || String(r.trang_thai || "");
    lichOut.push({
      ma_kh: kMa,
      ten_kh: String(cust.ten_kh || ""),
      loai_ten: loaiTen,
      trang_thai_ten: ttTen,
      tu_ngay: String(r.tu_ngay || ""),
      den_ngay: String(r.den_ngay || ""),
      ghi_chu: String(r.ghi_chu || "")
    });

    var loaiUp = String(r.loai || "").toUpperCase();
    if ((!loaiUp || loaiUp === "TRANG_THAI") && r.trang_thai) {
      var tu = parseDmy_(r.tu_ngay);
      if (tu && tu <= today) {
        var den = parseDmy_(r.den_ngay);
        var stObj = bestSt[kMa] || { act: null, any: null };
        var pack = { tu: tu, ten: ttTen };
        if (!stObj.any || tu > stObj.any.tu) stObj.any = pack;
        if (!den || den >= today) {
          if (!stObj.act || tu > stObj.act.tu) stObj.act = pack;
        }
        bestSt[kMa] = stObj;
      }
    }
  });

  // 2. Lịch sử phí + phí hiện hành
  var phiOut = [];
  var bestPhi = {};
  var todayMsEx = today.getTime();
  (getSheetObjects_("DB_PHI_DV") || []).forEach(function (r) {
    var cust = resolveCustomer(r);
    if (!cust) return;
    var kMa = String(cust.ma_kh || "");
    var dvTen = lookupTen_(mapDv, r.ten_dich_vu) || String(r.ten_dich_vu || "");
    var lpTen = lookupTen_(mapLoaiPhi, r.loai_phi) || String(r.loai_phi || "");
    var kp = normKieuPhi_(r.kieu_phi);
    var soTien = parseNullableMoney_(r.so_tien);
    var denStr = String(r.den_ngay || "");
    var hieuLuc = computePhiStatus_(r.ngay_ap_dung, denStr, todayMsEx);
    var xhd = (r.xuat_hoa_don === true || r.xuat_hoa_don === "TRUE" || r.xuat_hoa_don === 1 ||
      String(r.xuat_hoa_don || "").toUpperCase() === "TRUE");
    phiOut.push({
      ma_kh: kMa,
      ten_kh: String(cust.ten_kh || ""),
      ten_dich_vu_ten: dvTen,
      kieu_phi: kp,
      kieu_phi_ten: kieuPhiLabel_(kp),
      loai_phi_ten: lpTen,
      so_tien: soTien,
      loai_vat: String(r.loai_vat || "CHUA_VAT"),
      xuat_hoa_don: xhd,
      ngay_chot: String(r.ngay_chot || ""),
      ngay_ap_dung: String(r.ngay_ap_dung || ""),
      den_ngay: denStr,
      hieu_luc: hieuLuc,
      mo_ta: String(r.mo_ta || ""),
      ghi_chu: String(r.ghi_chu || "")
    });
    var apd = parseDmy_(r.ngay_ap_dung);
    var den = parseDmy_(denStr);
    if (apd && apd.getTime() <= todayMsEx && (!den || den.getTime() >= todayMsEx)) {
      var cand = { _apd: apd.getTime(), apd: apd, so_tien: soTien, kieu_phi: kp, loai_phi_ten: lpTen, dv_ten: dvTen, xuat_hoa_don: xhd };
      if (isBetterActivePhi_(cand, bestPhi[kMa])) {
        bestPhi[kMa] = cand;
      }
    }
  });

  // 3. Phân công + NV phụ trách hiện tại
  var pcOut = [];
  var nvByKh = {};
  (getSheetObjects_("DB_PHAN_CONG") || []).forEach(function (r) {
    var cust = resolveCustomer(r);
    if (!cust) return;
    var kMa = String(cust.ma_kh || "");
    var maNv = String(r.ma_nv || "");
    var tenNv = mapNv[maNv] || maNv;
    pcOut.push({
      ma_kh: kMa,
      ten_kh: String(cust.ten_kh || ""),
      ma_nv: maNv,
      ten_nv: tenNv,
      vai_tro_ten: lookupTen_(mapVaiTro, r.vai_tro) || String(r.vai_tro || ""),
      tu_ngay: String(r.tu_ngay || ""),
      den_ngay: String(r.den_ngay || "")
    });
    var den = parseDmy_(r.den_ngay);
    if (!den || den >= today) {
      if (!nvByKh[kMa]) nvByKh[kMa] = [];
      if (tenNv && nvByKh[kMa].indexOf(tenNv) === -1) nvByKh[kMa].push(tenNv);
    }
  });

  // 4. Tài khoản số
  var tkOut = [];
  (getSheetObjects_("DB_TAI_KHOAN_KH") || []).forEach(function (r) {
    var cust = resolveCustomer(r);
    if (!cust) return;
    tkOut.push({
      ma_kh: String(cust.ma_kh || ""),
      ten_kh: String(cust.ten_kh || ""),
      nhom_dv_ten: lookupTen_(mapNhomTk, r.nhom_dv) || String(r.nhom_dv || ""),
      nha_cung_cap: String(r.nha_cung_cap || ""),
      ten_tai_khoan: String(r.ten_tai_khoan || ""),
      tai_khoan: String(r.tai_khoan || "").replace(/^'/, ""),
      mat_khau: String(r.mat_khau || ""),
      ma_pin: String(r.ma_pin || ""),
      link_dang_nhap: String(r.link_dang_nhap || ""),
      co_quan_quan_ly: String(r.co_quan_quan_ly || ""),
      email: String(r.email || ""),
      trang_thai: String(r.trang_thai || "DANG_DUNG"),
      ngay_het_han: String(r.ngay_het_han || ""),
      noi_luu_tru: String(r.noi_luu_tru || ""),
      ghi_chu: String(r.ghi_chu || "")
    });
  });

  // 5. Danh sách khách hàng chi tiết
  var khOut = targetCustomers.map(function (kh) {
    var kMa = String(kh.ma_kh || "");
    var st = bestSt[kMa];
    var stChosen = st ? (st.act || st.any) : null;
    var bp = bestPhi[kMa];
    var cha = (kh.kh_id_cha && byId[String(kh.kh_id_cha)]) || (kh.ma_kh_cha && byMa[String(kh.ma_kh_cha)]) || null;
    var xhdRaw = (kh.xuat_hoa_don === true || kh.xuat_hoa_don === "TRUE" || kh.xuat_hoa_don === 1);
    return {
      ma_kh: kMa,
      ten_kh: String(kh.ten_kh || ""),
      mst: String(kh.mst || ""),
      trang_thai_ten: stChosen ? stChosen.ten : "",
      loai_hinh_ten: lookupTen_(mapHinh, kh.loai_hinh) || String(kh.loai_hinh || ""),
      loai_dv_ten: bp ? bp.dv_ten : (lookupTen_(mapDv, kh.loai_dv) || String(kh.loai_dv || "")),
      phi_hien_hanh: bp ? bp.so_tien : 0,
      chu_ky_phi: bp ? bp.loai_phi_ten : "",
      xuat_hoa_don: bp ? bp.xuat_hoa_don : xhdRaw,
      nv_phu_trach: (nvByKh[kMa] || []).join(", "),
      ten_nhom: kh.nhom_id ? (mapNhomKh[String(kh.nhom_id)] || "") : "",
      ten_kh_cha: cha ? String(cha.ten_kh || "") : "",
      dia_chi: String(pick_(kh, ["dia_chi", "diachi", "dia_chi_cty", "address"]) || ""),
      ke_khai_gtgt: String(pick_(kh, ["ke_khai_gtgt"]) || ""),
      ngay_thanh_lap: formatDmyStr_(pick_(kh, ["ngay_thanh_lap"])),
      nguoi_lien_he: String(pick_(kh, ["nguoi_lien_he"]) || ""),
      chuc_danh_nlh: String(pick_(kh, ["chuc_danh_nlh"]) || ""),
      sdt_nlh: String(pick_(kh, ["sdt_nlh"]) || "").replace(/^'/, ""),
      email_nlh: String(pick_(kh, ["email_nlh"]) || ""),
      theo_doi: !isBoTheoDoi_(kh.theo_doi),
      ghi_chu: String(kh.ghi_chu || "")
    };
  });

  return {
    khach: khOut,
    tai_khoan: tkOut,
    phi: phiOut,
    phan_cong: pcOut,
    lich: lichOut
  };
}

/** Danh sách tài khoản số của một khách, tải riêng khi cần. */
function apiGetCustomerAccounts(params) {
  params = params || {};
  var auth = requirePermission_(params, "khach_hang", "view");
  if (auth.error) return auth;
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
      ghi_chu: String(r.ghi_chu || ""),
      thu_tu: Number(r.thu_tu) || 0
    };
  }).sort(function (a, b) {
    var oa = a.thu_tu > 0 ? a.thu_tu : 999999;
    var ob = b.thu_tu > 0 ? b.thu_tu : 999999;
    return oa - ob;
  });
  return { items: rows };
}

/** Sắp xếp thứ tự hiển thị tài khoản số của khách hàng (chỉ Admin / Quản lý). */
function apiReorderCustomerAccounts(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var user = auth.user || {};
  var role = String(user.role_code || "").toUpperCase();
  var isMgr = role === "ADMIN" || role === "QUAN_LY" || role === "MANAGER" || hasPerm_(user, "nhan_vien", "manage_rbac");
  if (!isMgr) return { error: "Chỉ Quản trị viên / Quản lý mới có quyền sắp xếp vị trí tài khoản." };

  var ids = Array.isArray(params.ids) ? params.ids.map(function (x) { return String(x || "").trim(); }).filter(Boolean) : [];
  if (!ids.length) return { ok: true, updated: 0 };

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSs_();
    ensureSheetColumns_(ss, "DB_TAI_KHOAN_KH", ["thu_tu"]);
    var t = readTable_("DB_TAI_KHOAN_KH");
    var cId = colOf_(t, "id");
    var cOrder = colOf_(t, "thu_tu");
    if (cId < 0 || cOrder < 0) return { error: "Không tìm thấy cột id/thu_tu trên DB_TAI_KHOAN_KH" };

    var orderMap = {};
    ids.forEach(function (id, idx) { orderMap[id] = idx + 1; });

    var updated = 0;
    var colVals = [];
    for (var i = 0; i < t.values.length; i++) {
      var rowId = String(t.values[i][cId] || "").trim();
      if (orderMap[rowId] !== undefined) {
        colVals.push([orderMap[rowId]]);
        updated++;
      } else {
        colVals.push([t.values[i][cOrder]]);
      }
    }
    if (colVals.length > 0 && updated > 0) {
      t.sh.getRange(2, cOrder + 1, colVals.length, 1).setValues(colVals);
      bumpVer_("DB_TAI_KHOAN_KH");
    }
    return { ok: true, updated: updated };
  } finally {
    lock.releaseLock();
  }
}

/** Bật/tắt trạng thái sử dụng của tài khoản (DANG_DUNG / NGUNG_DUNG). */
function apiToggleAccountStatus(params) {
  params = params || {};
  var auth = requirePermission_(params, "khach_hang", "edit");
  if (auth.error) return auth;
  var id = String(params.id || "").trim();
  var newStatus = String(params.trang_thai || "").trim();
  if (!id) return { error: "Thiếu ID tài khoản" };
  if (!newStatus) newStatus = "NGUNG_DUNG";
  return apiSaveRecord({
    _session_token: params._session_token || "",
    table: "DB_TAI_KHOAN_KH",
    key: id,
    data: { trang_thai: newStatus }
  });
}

/** Thêm hàng loạt tài khoản dịch vụ số cho một khách hàng trong 1 lần ghi Sheet. */
function apiSaveCustomerAccountsBatch(p) {
  p = p || {};
  var auth = requirePermission_(p, "khach_hang", "create");
  if (auth.error) return auth;

  var rawItems = Array.isArray(p.items) ? p.items : [];
  if (!rawItems.length) return { error: "Chưa có tài khoản nào để lưu" };
  if (rawItems.length > 50) return { error: "Tối đa 50 tài khoản mỗi lần lưu" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var def = TABLES_.DB_TAI_KHOAN_KH;
    ensureSheetColumns_(getSs_(), "DB_TAI_KHOAN_KH", ["kh_id", "thu_tu"]);
    var t = readTable_("DB_TAI_KHOAN_KH");

    var khList = getSheetObjects_("DB_KHACH_HANG", true) || [];
    var reqKhId = String(p.kh_id || (rawItems[0] && rawItems[0].kh_id) || "").trim();
    var reqMaKh = String(p.ma_kh || (rawItems[0] && rawItems[0].ma_kh) || "").trim();
    var reqMaKhUpper = reqMaKh.toUpperCase();
    var khMatch = null;
    if (reqKhId) {
      for (var k1 = 0; k1 < khList.length; k1++) {
        if (String(khList[k1].id || "").trim() === reqKhId) { khMatch = khList[k1]; break; }
      }
    }
    if (!khMatch && reqMaKhUpper) {
      for (var k2 = 0; k2 < khList.length; k2++) {
        if (String(khList[k2].ma_kh || "").trim().toUpperCase() === reqMaKhUpper) { khMatch = khList[k2]; break; }
      }
    }
    if (!khMatch) return { error: "Không tìm thấy khách hàng: " + (reqKhId || reqMaKh) };

    var mapNhomTk = getDanhMucMap_("NHOM_TAI_KHOAN") || {};
    var normList = [];
    for (var i = 0; i < rawItems.length; i++) {
      var src = rawItems[i] || {};
      var data = {};
      Object.keys(def.fields).forEach(function (n) {
        data[n] = normVal_(def.fields[n], src[n]);
      });
      data.kh_id = String(khMatch.id || "");
      data.ma_kh = String(khMatch.ma_kh || "");
      data.nhom_dv = String(data.nhom_dv || "").trim().toUpperCase();
      data.trang_thai = data.trang_thai === "NGUNG_DUNG" ? "NGUNG_DUNG" : "DANG_DUNG";

      if (!data.nhom_dv || !mapNhomTk[data.nhom_dv]) {
        return { error: "Mục #" + (i + 1) + ": Nhóm dịch vụ không hợp lệ (" + (data.nhom_dv || "") + ")" };
      }
      if (!data.nha_cung_cap) {
        return { error: "Mục #" + (i + 1) + " (" + (mapNhomTk[data.nhom_dv] || data.nhom_dv) + "): Vui lòng chọn nhà cung cấp / ngân hàng" };
      }
      if (data.nhom_dv !== "CKS" && data.nhom_dv !== "BHXH" && !data.tai_khoan) {
        return { error: "Mục #" + (i + 1) + " (" + (mapNhomTk[data.nhom_dv] || data.nhom_dv) + "): Vui lòng nhập tài khoản / số tài khoản / MST" };
      }
      normList.push(data);
    }

    var re = new RegExp("^" + def.prefix + "-(\\d+)$");
    var cKey = colOf_(t, def.key);
    var maxId = 0;
    for (var r0 = 0; r0 < t.values.length; r0++) {
      var m = String(t.values[r0][cKey] || "").match(re);
      if (m && +m[1] > maxId) maxId = +m[1];
    }

    var email = getCurrentActor_();
    var now = new Date();
    var startRow = t.sh.getLastRow() + 1;
    var textColsToPreserve = ["tai_khoan", "ma_don_vi_cu", "ma_don_vi_moi", "ma_pin"];
    var textFmtCols = {};
    var rowsToWrite = [];
    var savedItems = [];

    for (var j = 0; j < normList.length; j++) {
      var item = normList[j];
      var newId = def.prefix + "-" + ("000" + (maxId + j + 1)).slice(-4);
      var row = new Array(t.head.length).fill("");
      Object.keys(def.fields).forEach(function (n) {
        var val = item[n];
        setCol_(t, row, n, val === null ? "" : val);
      });
      setCol_(t, row, def.key, newId);
      setCol_(t, row, "tao_luc", now);
      setCol_(t, row, "tao_boi", email);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", email);
      setCol_(t, row, "da_xoa", false);
      setCol_(t, row, "theo_doi", true);

      textColsToPreserve.forEach(function (colName) {
        var cIdx = colOf_(t, colName);
        if (cIdx >= 0) {
          var cellVal = String(row[cIdx] == null ? "" : row[cIdx]).trim();
          if (cellVal.length > 0 && cellVal.charAt(0) === "0") {
            textFmtCols[cIdx] = true;
            row[cIdx] = "'" + cellVal;
          }
        }
      });

      rowsToWrite.push(row);
      savedItems.push({
        id: newId,
        kh_id: item.kh_id,
        ma_kh: item.ma_kh,
        nhom_dv: item.nhom_dv,
        nhom_dv_ten: lookupTen_(mapNhomTk, item.nhom_dv) || item.nhom_dv,
        nha_cung_cap: String(item.nha_cung_cap || ""),
        ten_tai_khoan: String(item.ten_tai_khoan || ""),
        tai_khoan: String(item.tai_khoan || ""),
        mat_khau: String(item.mat_khau || ""),
        ma_pin: String(item.ma_pin || ""),
        link_dang_nhap: String(item.link_dang_nhap || ""),
        co_quan_quan_ly: String(item.co_quan_quan_ly || ""),
        email: String(item.email || ""),
        ma_don_vi_cu: String(item.ma_don_vi_cu || ""),
        ma_don_vi_moi: String(item.ma_don_vi_moi || ""),
        trang_thai: item.trang_thai,
        ngay_het_han: item.ngay_het_han ? formatDmyStr_(item.ngay_het_han) : "",
        noi_luu_tru: String(item.noi_luu_tru || ""),
        ghi_chu: String(item.ghi_chu || ""),
        thu_tu: Number(item.thu_tu) || 0
      });
    }

    Object.keys(textFmtCols).forEach(function (cIdxStr) {
      var ci = Number(cIdxStr);
      try { t.sh.getRange(startRow, ci + 1, rowsToWrite.length, 1).setNumberFormat("@"); } catch (eFmt) {}
    });

    t.sh.getRange(startRow, 1, rowsToWrite.length, t.head.length).setValues(rowsToWrite);
    bumpVer_("DB_TAI_KHOAN_KH");
    writeAuditLog_(
      "khach_hang",
      "CREATE_BATCH",
      String(khMatch.id || khMatch.ma_kh),
      "Thêm " + savedItems.length + " tài khoản dịch vụ số cho " + khMatch.ma_kh,
      null,
      { count: savedItems.length, ma_kh: khMatch.ma_kh, ids: savedItems.map(function (x) { return x.id; }) }
    );

    return {
      ok: true,
      count: savedItems.length,
      items: savedItems
    };
  } finally {
    lock.releaseLock();
  }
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
      id:             { t: "text", req: true, createOnly: true },
      ma_kh:          { t: "text", req: true },
      ten_kh:         { t: "text", req: true },
      mst:            { t: "text" },
      dia_chi:        { t: "text" },
      ke_khai_gtgt:   { t: "text" },
      ngay_thanh_lap: { t: "date" },
      nguoi_lien_he:  { t: "text" },
      chuc_danh_nlh:  { t: "text" },
      sdt_nlh:        { t: "text" },
      email_nlh:      { t: "text" },
      ma_kh_cha:      { t: "text" },
      kh_id_cha:      { t: "text" },
      nhom_id:        { t: "text" },
      loai_hinh:      { t: "dm", nhom: "LOAI_HINH", req: true },
      loai_dv:        { t: "dm", nhom: "LOAI_DV" },
      xuat_hoa_don:   { t: "bool" },
      logo_url:       { t: "text" },
      ghi_chu:        { t: "text" }
    }
  },
  DB_PHI_DV: {
    key: "id", prefix: "PF",
    fields: {
      kh_id:        { t: "text" },
      ma_kh:        { t: "fk", fk: "DB_KHACH_HANG", req: true },
      ten_dich_vu:  { t: "text" },
      kieu_phi:     { t: "text" },
      mo_ta:        { t: "text" },
      tai_lieu:     { t: "text" },
      xuat_hoa_don: { t: "bool" },
      ngay_chot:    { t: "date", req: true },
      ngay_ap_dung: { t: "date", req: true },
      den_ngay:     { t: "date" },
      loai_phi:     { t: "dm", nhom: "LOAI_PHI" },
      so_tien:      { t: "num", min: 0 },
      loai_vat:     { t: "text" },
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
      den_ngay:{ t: "date" },
      ghi_chu: { t: "text" }
    }
  },

  DB_NHAN_VIEN: {
    key: "id", prefix: "NV",
    fields: {
      id: { t: "text", createOnly: true },
      ma_nv: { t: "text", req: true },
      ho_ten: { t: "text", req: true },
      avatar_url: { t: "text" },
      email: { t: "text" },
      sdt: { t: "text" },
      gioi_tinh: { t: "text" },
      ngay_sinh: { t: "date" },
      so_cccd: { t: "text" },
      ngay_cap_cccd: { t: "date" },
      noi_cap_cccd: { t: "text" },
      dia_chi: { t: "text" },
      bank_code: { t: "text" },
      bank_short_name: { t: "text" },
      bank_bin: { t: "text" },
      bank_logo: { t: "text" },
      so_tk_nh: { t: "text" },
      chu_tk_nh: { t: "text" },
      chuc_danh: { t: "text" },
      ngay_vao_lam: { t: "date" },
      ngay_nghi: { t: "date" },
      trang_thai: { t: "text" },
      ghi_chu: { t: "text" }
    }
  },
  DB_THONG_TIN_DN: {
    key: "id", prefix: "DN",
    fields: {
      ten_cong_ty:      { t: "text", req: true },
      mst:              { t: "text" },
      dia_chi:          { t: "text" },
      sdt:              { t: "text" },
      email:            { t: "text" },
      website:          { t: "text" },
      logo_url:         { t: "text" },
      slogan:           { t: "text" },
      ma_tk_mac_dinh:   { t: "text" },
      mac_dinh:         { t: "bool" },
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
      ghi_chu:        { t: "text" },
      thu_tu:         { t: "num" }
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
function validateRec_(tname, def, data, isNew, key, t, editRowIdx) {
  var rowIdxEdit = (editRowIdx === undefined || editRowIdx === null) ? -1 : Number(editRowIdx);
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
      var found = false;
      var vStr = String(v);
      if (f.fk === tname && t && t.values) {
        var fkIdCol = colOf_(t, "id");
        var fkCodeCol = f.fk === "DB_KHACH_HANG" ? colOf_(t, "ma_kh") : (f.fk === "DB_NHAN_VIEN" ? colOf_(t, "ma_nv") : colOf_(t, TABLES_[f.fk].key));
        for (var fi = 0; fi < t.values.length; fi++) {
          var fkRow = t.values[fi];
          if ((fkIdCol >= 0 && String(fkRow[fkIdCol]) === vStr) || (fkCodeCol >= 0 && String(fkRow[fkCodeCol]) === vStr)) {
            found = true;
            break;
          }
        }
      } else {
        found = getSheetObjects_(f.fk).some(function (r) {
          if (f.fk === "DB_KHACH_HANG") {
            return String(r.id) === vStr || String(r.ma_kh) === vStr;
          }
          if (f.fk === "DB_NHAN_VIEN") {
            return String(r.id) === vStr || String(r.ma_nv) === vStr;
          }
          return String(r[TABLES_[f.fk].key]) === vStr;
        });
      }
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
        var isOtherRow = rowIdxEdit >= 0 ? (rIdx !== rowIdxEdit) : (rowID && rowID !== String(key).trim());
        if (isNew || isOtherRow) {
          return "Mã khách hàng đã tồn tại: " + data.ma_kh;
        }
      }
    }
  }
  if (tname === "DB_NHAN_VIEN") {
    var colMN = colOf_(t, "ma_nv");
    var colIDN = colOf_(t, "id");
    var colEmN = colOf_(t, "email");
    var wantMN = String(data.ma_nv || "").trim().toUpperCase();
    var wantEmN = normEmail_(data.email);
    for (var rIdxN = 0; rIdxN < t.values.length; rIdxN++) {
      var rowRN = t.values[rIdxN];
      var rowIDN = colIDN >= 0 ? String(rowRN[colIDN] || "").trim() : "";
      var isOtherRowN = rowIdxEdit >= 0 ? (rIdxN !== rowIdxEdit) : (rowIDN && rowIDN !== String(key).trim());
      var rowMN = String(rowRN[colMN] || "").trim().toUpperCase();
      if (rowMN === wantMN && (isNew || isOtherRowN)) {
        return "Mã nhân viên đã tồn tại: " + data.ma_nv;
      }
      if (wantEmN && colEmN >= 0) {
        var rowEmN = normEmail_(rowRN[colEmN]);
        if (rowEmN && rowEmN === wantEmN && (isNew || isOtherRowN)) {
          return "Email '" + wantEmN + "' đã được sử dụng cho nhân viên khác";
        }
      }
    }
  }
  if (data.tu_ngay && data.den_ngay && data.den_ngay < data.tu_ngay) {
    return "Đến ngày phải sau hoặc bằng từ ngày";
  }
  if (tname === "DB_PHI_DV") {
    if (data.ngay_ap_dung && data.den_ngay && data.den_ngay < data.ngay_ap_dung) {
      return "Ngày kết thúc phải sau hoặc bằng ngày áp dụng";
    }
    if (data.kieu_phi && ["CO_DINH", "PHAT_SINH", "THEO_BAC"].indexOf(String(data.kieu_phi).toUpperCase()) === -1) {
      return "Cách tính phí không hợp lệ: " + data.kieu_phi;
    }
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

function tableModule_(tname) {
  if (tname === "DB_NHAN_VIEN") return "nhan_vien";
  if (tname === "DB_TAI_KHOAN") return "tai_khoan";
  if (tname === "DB_THONG_TIN_DN") return "thong_tin_dn";
  if (tname === "DB_GIAO_DICH") return "bieu_phi";
  return "khach_hang";
}

/** Thêm hoặc sửa một bản ghi. p = {table, key ("" khi thêm), data}. */
function apiSaveRecord(p) {
  p = p || {};
  var def = TABLES_[p.table];
  if (!def) return { error: "Bảng không hợp lệ" };
  var authAct = p.table === "DB_THONG_TIN_DN" ? "edit" : (!p.key ? "create" : "edit");
  var auth = requirePermission_(p, tableModule_(p.table), authAct);
  if (auth.error) return auth;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var isNew = !p.key;
    var src = p.data || {};
    var data = {};
    Object.keys(def.fields).forEach(function (n) { data[n] = normVal_(def.fields[n], src[n]); });

    if (p.table === "DB_PHI_DV") {
      ensureSheetColumns_(getSs_(), "DB_PHI_DV", ["kieu_phi", "den_ngay"]);
    }
    if (p.table === "DB_NHAN_VIEN") {
      ensureSheetColumns_(getSs_(), "DB_NHAN_VIEN", ["gioi_tinh", "so_cccd", "ngay_cap_cccd", "noi_cap_cccd"]);
    }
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
      if (rowIdx < 0 && p.table === "DB_NHAN_VIEN" && colOf_(t, "ma_nv") >= 0) {
        rowIdx = findRowIdx_(t, "ma_nv", p.key);
      }
      if (rowIdx < 0) return { error: "Không tìm thấy bản ghi " + p.key };

      if (p.table === "DB_KHACH_HANG" || p.table === "DB_NHAN_VIEN") {
        var cIdCol = colOf_(t, "id");
        var existingId = cIdCol >= 0 ? String(t.values[rowIdx][cIdCol] || "").trim() : "";
        if (!existingId) {
          existingId = nextId_(t, def);
          setCol_(t, t.values[rowIdx], "id", existingId);
        }
        data[def.key] = existingId;

        if (p.table === "DB_KHACH_HANG") {
          var cMK = colOf_(t, "ma_kh");
          if (cMK >= 0) {
            oldMaKh = String(t.values[rowIdx][cMK] || "").trim().toUpperCase();
            if (!Object.prototype.hasOwnProperty.call(src, "ma_kh")) {
              data.ma_kh = String(t.values[rowIdx][cMK] || "").trim();
            }
            newMaKh = String(data.ma_kh || "").trim().toUpperCase();
          }
          Object.keys(def.fields).forEach(function (fn) {
            if (fn === def.key || Object.prototype.hasOwnProperty.call(src, fn)) return;
            var cFn = colOf_(t, fn);
            if (cFn >= 0) data[fn] = normVal_(def.fields[fn], t.values[rowIdx][cFn]);
          });
        }
      } else {
        data[def.key] = String(p.key);
      }
    }

    var keyVal = String(data[def.key] == null ? "" : data[def.key]);
    var err = validateRec_(p.table, def, data, isNew, keyVal, t, rowIdx);
    if (err) return { error: err };

    var syncKhIdCha = false;
    if (p.table === "DB_KHACH_HANG" && Object.prototype.hasOwnProperty.call(src, "ma_kh_cha") && !Object.prototype.hasOwnProperty.call(src, "kh_id_cha")) {
      var chaCode = String(data.ma_kh_cha || "").trim().toUpperCase();
      var resolvedChaId = "";
      if (chaCode) {
        var cMkCha = colOf_(t, "ma_kh");
        var cIdCha = colOf_(t, "id");
        if (cMkCha >= 0 && cIdCha >= 0) {
          for (var pc = 0; pc < t.values.length; pc++) {
            if (String(t.values[pc][cMkCha] || "").trim().toUpperCase() === chaCode) {
              resolvedChaId = String(t.values[pc][cIdCha] || "").trim();
              break;
            }
          }
        }
      }
      data.kh_id_cha = resolvedChaId;
      syncKhIdCha = true;
    }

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

    if (p.table === "DB_NHAN_VIEN" && Object.prototype.hasOwnProperty.call(src, "so_cccd")) {
      var cccdClean = String(data.so_cccd || "").replace(/\s+/g, "").trim();
      if (cccdClean && !/^\d{12}$/.test(cccdClean)) {
        return { error: "Số CCCD phải gồm đúng 12 chữ số." };
      }
      data.so_cccd = cccdClean;
    }

    var email = getCurrentActor_();
    var now = new Date();
    var row = isNew ? new Array(t.head.length).fill("") : t.values[rowIdx].slice();
    Object.keys(def.fields).forEach(function (n) {
      var f = def.fields[n];
      if (f.createOnly && !isNew) return;
      if ((p.table === "DB_NHAN_VIEN" || p.table === "DB_KHACH_HANG") && !isNew && !Object.prototype.hasOwnProperty.call(src, n)) {
        if (!(p.table === "DB_KHACH_HANG" && n === "kh_id_cha" && syncKhIdCha)) return;
      }
      var val = data[n];
      setCol_(t, row, n, val === null ? "" : val);
    });
    if (p.table === "DB_NHAN_VIEN") {
      var nvEmailNorm = String(row[colOf_(t, "email")] || "").trim().toLowerCase();
      if (nvEmailNorm) setCol_(t, row, "username", nvEmailNorm);
    }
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

    // Đảm bảo số tài khoản, số điện thoại, số CCCD và các mã chuỗi số bắt đầu bằng 0 không bị Google Sheets ép thành số
    var textColsToPreserve = ["tai_khoan", "mst", "sdt", "sdt_nlh", "so_cccd", "ma_don_vi_cu", "ma_don_vi_moi", "ma_pin", "so_tk", "so_tk_nh", "bank_bin"];
    var prevRow = !isNew && rowIdx >= 0 ? t.values[rowIdx] : null;
    textColsToPreserve.forEach(function (colName) {
      var cIdx = colOf_(t, colName);
      if (cIdx >= 0) {
        var cellVal = String(row[cIdx] == null ? "" : row[cIdx]).trim();
        if (cellVal.length > 0 && cellVal.charAt(0) === "0") {
          var prevVal = prevRow ? String(prevRow[cIdx] == null ? "" : prevRow[cIdx]).trim() : "";
          if (isNew || prevVal !== cellVal) {
            try { t.sh.getRange(rowNum, cIdx + 1).setNumberFormat("@"); } catch (eFmt) {}
          }
          row[cIdx] = "'" + cellVal;
        }
      }
    });

    t.sh.getRange(rowNum, 1, 1, t.head.length).setValues([row]);
    bumpVer_(p.table);

    // Nếu đổi mã khách hàng, cascade sang tất cả bảng con
    if (p.table === "DB_KHACH_HANG" && !isNew && oldMaKh && newMaKh && oldMaKh !== newMaKh) {
      cascadeUpdateCustomerCode_(keyVal, oldMaKh, newMaKh);
    }

    // Nếu Admin sửa thông tin của chính mình, đồng bộ lại cache phiên
    var selfUpdatedUser = null;
    if (p.table === "DB_NHAN_VIEN" && !isNew && auth.user && String(auth.user.user_id || "") === keyVal) {
      var selfEmailNow = String(row[colOf_(t, "email")] || "").trim();
      var updatedSelfObj = Object.assign({}, auth.user, {
        ho_ten: String(row[colOf_(t, "ho_ten")] || auth.user.ho_ten),
        ma_nv: String(row[colOf_(t, "ma_nv")] || auth.user.ma_nv),
        email: selfEmailNow,
        username: selfEmailNow ? selfEmailNow.toLowerCase() : String(auth.user.username || ""),
        chuc_danh: String(row[colOf_(t, "chuc_danh")] || auth.user.chuc_danh),
        avatar_url: String(row[colOf_(t, "avatar_url")] || "").trim()
      });
      persistSessionUser_(p._session_token || auth.user.token || "", updatedSelfObj);
      selfUpdatedUser = updatedSelfObj;
    }

    writeAuditLog_(tableModule_(p.table), isNew ? "CREATE" : "UPDATE", keyVal, (isNew ? "Thêm " : "Sửa ") + p.table + " " + keyVal, null, data);

    return {
      ok: true,
      key: keyVal,
      id: keyVal,
      ma_kh: p.table === "DB_KHACH_HANG" ? (data.ma_kh || "") : "",
      ma_kh_changed: (p.table === "DB_KHACH_HANG" && !isNew && !!oldMaKh && !!newMaKh && oldMaKh !== newMaKh),
      self_user: selfUpdatedUser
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
  var auth = requirePermission_(p, tableModule_(p.table), p.hidden ? "delete" : "edit");
  if (auth.error) return auth;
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
    var email = getCurrentActor_();
    var now = new Date();
    setCol_(t, row, "da_xoa", !!p.hidden);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_(p.table);
    writeAuditLog_(tableModule_(p.table), p.hidden ? "DELETE" : "RESTORE", String(p.key || ""), (p.hidden ? "Ẩn " : "Khôi phục ") + p.table + " " + p.key, null, null);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Danh sách lựa chọn cho các biểu mẫu (một lần gọi). */
function apiGetOptions(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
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
    HANG_MUC: arr_(getDanhMucMap_("HANG_MUC")),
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
    NV: buildStaffSelectOptions_()
  };
}

/** Giao dịch của một khách, hỗ trợ lọc từ ngày đến ngày, tính PS Nợ / PS Có / Số dư và sắp xếp ngày Z-A. */
function apiGetCustomerTransactions(params) {
  params = params || {};
  var auth = requirePermission_(params, [["khach_hang", "view"], ["cong_no", "view"]]);
  if (auth.error) return auth;
  var maKH = String(params.ma_kh || "").trim();
  var khId = String(params.kh_id || "").trim();
  var tuNgay = String(params.tu_ngay || "").trim();
  var denNgay = String(params.den_ngay || "").trim();

  var txCacheKey = "cust_tx_v2|" +
    cacheVer_("DB_GIAO_DICH") + "|" +
    cacheVer_("DB_DANH_MUC") + "|" +
    khId + "|" + maKH + "|" + tuNgay + "|" + denNgay;
  try {
    var cachedTx = cacheGetChunked_(txCacheKey, 8);
    if (cachedTx) return cachedTx;
  } catch (eTxRead) {}

  var dmTx = getDanhMucMapsBulk_(["LOAI_GD", "HANG_MUC"]);
  var mapLoaiGd = dmTx.LOAI_GD || {};
  var mapHangMuc = dmTx.HANG_MUC || {};

  var all = (getSheetObjects_("DB_GIAO_DICH") || []).filter(function (r) {
    if (r.da_xoa) return false;
    if (khId && String(r.kh_id || "").trim() === khId) return true;
    return maKH && String(r.ma_kh || "").trim() === maKH;
  });

  var paidByRef = {};
  all.forEach(function (r) {
    r._iso = parseToIsoDate_(r.ngay) || "";
    if (String(r.loai_gd) !== "PHAT_SINH" && r.ref_id) {
      var rk = String(r.ref_id).trim();
      paidByRef[rk] = (paidByRef[rk] || 0) + (Number(r.so_tien) || 0);
    }
  });
  all.sort(function (a, b) {
    if (a._iso !== b._iso) return a._iso.localeCompare(b._iso);
    return (parseDmy_(a.ngay) || 0) - (parseDmy_(b.ngay) || 0);
  });

  function fmtVat_(v) {
    if (v === "" || v === null || v === undefined) return "";
    var s = String(v).trim();
    if (s.toUpperCase() === "KCT") return "KCT";
    var n = parseFloat(s.replace(/%/g, "").trim());
    if (!isNaN(n)) {
      if (n > 0 && n < 1) n = Math.round(n * 10000) / 100;
      return n + "%";
    }
    return s;
  }

  var dauKy = 0, totalNo = 0, totalCo = 0, run = 0;
  var inPeriod = [];
  all.forEach(function (r) {
    var amt = Number(r.so_tien) || 0;
    var isNo = String(r.loai_gd) === "PHAT_SINH";
    if (tuNgay && r._iso && r._iso < tuNgay) {
      dauKy += isNo ? amt : -amt;
      run += isNo ? amt : -amt;
    } else if ((!tuNgay || !r._iso || r._iso >= tuNgay) && (!denNgay || !r._iso || r._iso <= denNgay)) {
      if (isNo) { totalNo += amt; run += amt; }
      else { totalCo += amt; run -= amt; }
      var rowId = String(r.id || "");
      var daThu = isNo ? (paidByRef[rowId] || 0) : 0;
      inPeriod.push({
        id: rowId,
        ngay: r._iso || String(r.ngay || ""),
        loai_gd: String(r.loai_gd || ""),
        loai_gd_ten: lookupTen_(mapLoaiGd, r.loai_gd),
        ky_hieu: String(r.ky_hieu || ""),
        so_hd_raw: String(r.so_hd || ""),
        so_hd: (String(r.ky_hieu || "") ? String(r.ky_hieu) + "-" : "") + String(r.so_hd || ""),
        noi_dung: String(r.noi_dung || ""),
        noi_dung_ck: String(r.noi_dung_ck || ""),
        hang_muc_ten: lookupTen_(mapHangMuc, r.hang_muc),
        so_tien: amt,
        ps_no: isNo ? amt : null,
        ps_co: isNo ? null : amt,
        so_du: run,
        link_unc: String(r.link_unc || ""),
        ref_id: String(r.ref_id || ""),
        trang_thai_tt: String(r.trang_thai_tt || ""),
        hinh_thuc_tt: String(r.hinh_thuc_tt || ""),
        ma_tk_nhan: String(r.ma_tk_nhan || ""),
        ghi_chu: String(r.ghi_chu || ""),
        thue_suat: fmtVat_(r.thue_suat),
        tien_thue: Number(r.tien_thue) || 0,
        tong_tien_chua_thue: Number(r.tong_tien_chua_thue) || 0,
        chi_tiet_dich_vu: String(r.chi_tiet_dich_vu || ""),
        da_thu: daThu
      });
    }
  });

  // Sắp xếp theo ngày Z-A (mới nhất lên đầu)
  inPeriod.reverse();
  var outTx = {
    items: inPeriod,
    dau_ky: dauKy,
    phat_sinh_no: totalNo,
    phat_sinh_co: totalCo,
    cuoi_ky: run
  };
  try { cachePutChunked_(txCacheKey, outTx, 180, 8); } catch (eTxWrite) {}
  return outTx;
}

/** Theo dõi / bỏ theo dõi khách hàng (cột theo_doi). */
function apiSetFollow(p) {
  p = p || {};
  var auth = requirePermission_(p, "khach_hang", "edit");
  if (auth.error) return auth;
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
  var def0 = TABLES_[p.table];
  if (!def0) return { error: "Bảng không hợp lệ" };
  var auth = requirePermission_(p, tableModule_(p.table), "delete");
  if (auth.error) return auth;
  if (p.table === "DB_TAI_KHOAN_KH" || p.table === "DB_NHA_CUNG_CAP" || p.hard) {
    var def = def0;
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
      writeAuditLog_(tableModule_(p.table), "DELETE_HARD", String(p.key || ""), "Xóa cứng " + p.table + " " + p.key, null, null);
      return { ok: true, deleted: true };
    } finally {
      lock.releaseLock();
    }
  }
  return apiSetHidden({ _session_token: p._session_token || "", table: p.table, key: p.key, hidden: true });
}

/** Lấy danh sách nhà cung cấp từ DB_NHA_CUNG_CAP */
function apiGetProviders(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var nhom = String(params.nhom_dv || "").trim();
  var rows = getSheetObjects_("DB_NHA_CUNG_CAP") || [];
  if (nhom && nhom !== "ALL") {
    rows = rows.filter(function (r) { return String(r.nhom_dv) === nhom; });
  }
  return { items: rows };
}

/** Lấy thông tin người dùng đang đăng nhập và quyền Quản lý */
function apiGetCurrentUser(params) {
  var sess = getSessionUser_(params);
  if (sess) {
    var roleUp = String(sess.role_code || "").toUpperCase();
    return {
      user_id: sess.user_id,
      username: sess.username,
      email: sess.email || "",
      ho_ten: sess.ho_ten,
      chuc_danh: sess.chuc_danh,
      role_code: sess.role_code,
      permissions: sess.permissions,
      is_manager: roleUp === "ADMIN" || roleUp === "QUAN_LY" || roleUp === "MANAGER" || hasPerm_(sess, "nhan_vien", "manage_rbac")
    };
  }
  return { email: "", ho_ten: "Chưa đăng nhập", chuc_danh: "", is_manager: false };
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
  var auth = requirePermission_(p, "khach_hang", "edit");
  if (auth.error) return auth;
  var list = p.ma_list || [];
  if (!list.length) return { error: "Chưa chọn khách hàng" };
  var action = String(p.action || "");
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { error: "Hệ thống đang bận, thử lại" };
  try {
    var email = getCurrentActor_();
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

/** Thêm phân công hàng loạt nhiều khách hàng cho một nhân viên.
 *  p = { ma_nv, ma_kh_list: [], vai_tro, tu_ngay, den_ngay }
 */
function apiBatchAddAssignments(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "edit");
  if (auth.error) return auth;

  var maNv = String(p.ma_nv || "").trim();
  var rawList = Array.isArray(p.ma_kh_list) ? p.ma_kh_list : [];
  var vaiTro = String(p.vai_tro || "CHINH").trim().toUpperCase();
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var tuNgay = normVal_("date", p.tu_ngay) || todayIso;
  var denNgay = normVal_("date", p.den_ngay) || "";
  var ghiChu = String(p.ghi_chu || "").trim();

  if (!maNv) return { error: "Thiếu mã nhân viên" };
  if (!rawList.length) return { error: "Vui lòng chọn ít nhất một khách hàng" };
  if (denNgay && denNgay < tuNgay) return { error: "Đến ngày phải sau hoặc bằng từ ngày" };

  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = (auth.user && auth.user.email) ? auth.user.email : "";
    var nowStr = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd HH:mm:ss");

    var seenReq = {};
    var maKhList = [];
    rawList.forEach(function (m) {
      var mk = String(m || "").trim();
      if (mk && !seenReq[mk]) { seenReq[mk] = true; maKhList.push(mk); }
    });
    if (!maKhList.length) return { error: "Danh sách khách hàng không hợp lệ" };

    var staffRows = getSheetObjects_("DB_NHAN_VIEN") || [];
    var staffObj = staffRows.filter(function (n) {
      return String(n.ma_nv || "").trim() === maNv || String(n.id || "").trim() === maNv;
    })[0];
    if (!staffObj) return { error: "Không tìm thấy nhân viên: " + maNv };
    var staffCode = String(staffObj.ma_nv || maNv).trim();
    var staffId = String(staffObj.id || "").trim();

    var mapKhId = {};
    var validKh = {};
    var unfollowedKh = {};
    (getSheetObjects_("DB_KHACH_HANG") || []).forEach(function (k) {
      var mk = String(k.ma_kh || "").trim();
      if (mk) {
        if (isBoTheoDoi_(k.theo_doi)) {
          unfollowedKh[mk] = true;
        } else {
          validKh[mk] = true;
          if (k.id) mapKhId[mk] = String(k.id).trim();
        }
      }
    });

    var tP = readTable_("DB_PHAN_CONG");
    var cKh = colOf_(tP, "ma_kh");
    var cNv = colOf_(tP, "ma_nv");
    var cVt = colOf_(tP, "vai_tro");
    var cTu = colOf_(tP, "tu_ngay");
    var cDen = colOf_(tP, "den_ngay");
    var cDel = colOf_(tP, "da_xoa");

    var mainActiveByKh = {};
    var staffActiveByKh = {};
    for (var i = 0; i < tP.values.length; i++) {
      var r = tP.values[i];
      if (cDel >= 0 && (r[cDel] === true || String(r[cDel]).toUpperCase() === "TRUE")) continue;
      var rKh = cKh >= 0 ? String(r[cKh] || "").trim() : "";
      var rNv = cNv >= 0 ? String(r[cNv] || "").trim() : "";
      var rVt = cVt >= 0 ? String(r[cVt] || "").trim().toUpperCase() : "";
      var rTu = cTu >= 0 ? parseToIsoDate_(r[cTu]) : "";
      var rDen = cDen >= 0 ? parseToIsoDate_(r[cDen]) : "";
      if (!rKh) continue;
      var isCurrentlyActive = (!rDen || rDen >= todayIso) && (!rTu || rTu <= todayIso);
      if (rVt === "CHINH" && !rDen) {
        mainActiveByKh[rKh] = true;
      }
      if (isCurrentlyActive && rNv && (rNv === staffCode || (staffId && rNv === staffId))) {
        staffActiveByKh[rKh] = true;
      }
    }

    var newRows = [];
    var addedList = [];
    var skipped = [];
    for (var j = 0; j < maKhList.length; j++) {
      var mkItem = maKhList[j];
      if (unfollowedKh[mkItem]) {
        skipped.push({ ma_kh: mkItem, reason: "Khách hàng đã bỏ theo dõi" });
        continue;
      }
      if (!validKh[mkItem]) {
        skipped.push({ ma_kh: mkItem, reason: "Không tồn tại trong DB_KHACH_HANG" });
        continue;
      }
      if (staffActiveByKh[mkItem]) {
        skipped.push({ ma_kh: mkItem, reason: "Nhân viên này đã đang phụ trách khách hàng" });
        continue;
      }
      if (vaiTro === "CHINH" && !denNgay && mainActiveByKh[mkItem]) {
        skipped.push({ ma_kh: mkItem, reason: "Khách đã có phụ trách chính đang hiệu lực" });
        continue;
      }
      var pid = nextId_(tP, TABLES_.DB_PHAN_CONG);
      var nrow = new Array(tP.head.length).fill("");
      setCol_(tP, nrow, "id", pid);
      setCol_(tP, nrow, "ma_kh", mkItem);
      if (mapKhId[mkItem]) setCol_(tP, nrow, "kh_id", mapKhId[mkItem]);
      setCol_(tP, nrow, "ma_nv", staffCode);
      setCol_(tP, nrow, "vai_tro", vaiTro);
      setCol_(tP, nrow, "tu_ngay", tuNgay);
      setCol_(tP, nrow, "den_ngay", denNgay);
      if (ghiChu) setCol_(tP, nrow, "ghi_chu", ghiChu);
      setCol_(tP, nrow, "tao_luc", nowStr);
      setCol_(tP, nrow, "tao_boi", email);
      setCol_(tP, nrow, "da_xoa", false);
      tP.values.push(nrow);
      newRows.push(nrow);
      addedList.push({ id: pid, ma_kh: mkItem });
      if (vaiTro === "CHINH" && !denNgay) mainActiveByKh[mkItem] = true;
      staffActiveByKh[mkItem] = true;
    }

    if (newRows.length > 0) {
      var startRow = tP.sh.getLastRow() + 1;
      tP.sh.getRange(startRow, 1, newRows.length, tP.head.length).setValues(newRows);
      bumpVer_("DB_PHAN_CONG");
    }

    return { ok: true, added: addedList.length, added_list: addedList, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

/** Bàn giao phân công khách hàng từ NV A sang 1 hoặc nhiều NV nhận.
 *  p = { from_ma_nv, handover_date, items: [{ pc_id, ma_kh, to_ma_nv, vai_tro }], ghi_chu, update_ngay_nghi }
 */
function apiHandoverStaffAssignments(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "edit");
  if (auth.error) return auth;

  var fromKey = String(p.from_ma_nv || "").trim();
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var handoverDate = normVal_("date", p.handover_date) || todayIso;
  var rawItems = Array.isArray(p.items) ? p.items : [];
  var commonNote = String(p.ghi_chu || "").trim();
  var updateNgayNghi = !!p.update_ngay_nghi;

  if (!fromKey) return { error: "Thiếu thông tin nhân viên bàn giao" };
  if (!rawItems.length) return { error: "Vui lòng chọn ít nhất một khách hàng để bàn giao" };

  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var email = (auth.user && auth.user.email) ? auth.user.email : "";
    var nowStr = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd HH:mm:ss");
    var dParts = handoverDate.split("-");
    var dVn = dParts.length === 3 ? (dParts[2] + "/" + dParts[1] + "/" + dParts[0]) : handoverDate;

    var tNv = readTable_("DB_NHAN_VIEN");
    var staffByKey = {};
    var fromStaffRowIdx = -1;
    var fromStaff = null;
    var nvIdCol = colOf_(tNv, "id");
    var nvMaCol = colOf_(tNv, "ma_nv");
    var nvTenCol = colOf_(tNv, "ho_ten");
    var nvLamCol = colOf_(tNv, "ngay_vao_lam");
    var nvNghiCol = colOf_(tNv, "ngay_nghi");
    var nvDelCol = colOf_(tNv, "da_xoa");

    for (var si = 0; si < tNv.values.length; si++) {
      var sr = tNv.values[si];
      if (nvDelCol >= 0 && (sr[nvDelCol] === true || String(sr[nvDelCol]).toUpperCase() === "TRUE")) continue;
      var sId = nvIdCol >= 0 ? String(sr[nvIdCol] || "").trim() : "";
      var sMa = nvMaCol >= 0 ? String(sr[nvMaCol] || "").trim() : "";
      var sTen = nvTenCol >= 0 ? String(sr[nvTenCol] || sMa || "").trim() : sMa;
      var sLam = nvLamCol >= 0 ? parseToIsoDate_(sr[nvLamCol]) : "";
      var sNghi = nvNghiCol >= 0 ? parseToIsoDate_(sr[nvNghiCol]) : "";
      var sObj = {
        rowIdx: si,
        id: sId,
        ma_nv: sMa,
        ho_ten: sTen,
        ngay_vao_lam: sLam,
        ngay_nghi: sNghi,
        trang_thai: computeStaffStatus_({ ngay_vao_lam: sLam, ngay_nghi: sNghi }, todayIso)
      };
      if (sId) staffByKey[sId] = sObj;
      if (sMa) staffByKey[sMa] = sObj;
      if ((sMa && sMa === fromKey) || (sId && sId === fromKey)) {
        fromStaff = sObj;
        fromStaffRowIdx = si;
      }
    }
    if (!fromStaff) return { error: "Không tìm thấy nhân viên bàn giao: " + fromKey };

    var mapKhId = {};
    (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
      var mk = String(k.ma_kh || "").trim();
      if (mk && k.id) mapKhId[mk] = String(k.id).trim();
    });

    var tP = readTable_("DB_PHAN_CONG");
    var cId = colOf_(tP, "id");
    var cKh = colOf_(tP, "ma_kh");
    var cKhId = colOf_(tP, "kh_id");
    var cNv = colOf_(tP, "ma_nv");
    var cVt = colOf_(tP, "vai_tro");
    var cTu = colOf_(tP, "tu_ngay");
    var cDen = colOf_(tP, "den_ngay");
    var cNote = colOf_(tP, "ghi_chu");
    var cDel = colOf_(tP, "da_xoa");

    var pcRowById = {};
    var activeHolderByKhNv = {};
    for (var pi = 0; pi < tP.values.length; pi++) {
      var pr = tP.values[pi];
      if (cDel >= 0 && (pr[cDel] === true || String(pr[cDel]).toUpperCase() === "TRUE")) continue;
      var pidExisting = cId >= 0 ? String(pr[cId] || "").trim() : "";
      if (pidExisting) pcRowById[pidExisting] = pi;
      var pKh = cKh >= 0 ? String(pr[cKh] || "").trim() : "";
      var pNv = cNv >= 0 ? String(pr[cNv] || "").trim() : "";
      var pTu = cTu >= 0 ? parseToIsoDate_(pr[cTu]) : "";
      var pDen = cDen >= 0 ? parseToIsoDate_(pr[cDen]) : "";
      if (pKh && pNv && (!pDen || pDen > handoverDate) && (!pTu || pTu <= handoverDate)) {
        var stMatch = staffByKey[pNv];
        var canonNv = stMatch ? stMatch.ma_nv : pNv;
        activeHolderByKhNv[pKh + "|" + canonNv] = true;
      }
    }

    var handedOver = 0;
    var created = 0;
    var skipped = [];
    var newRows = [];
    var seenPc = {};

    for (var k = 0; k < rawItems.length; k++) {
      var it = rawItems[k] || {};
      var pcId = String(it.pc_id || "").trim();
      var toKey = String(it.to_ma_nv || "").trim();
      if (!pcId || seenPc[pcId]) continue;
      seenPc[pcId] = true;

      var rowIdx = pcRowById[pcId];
      if (rowIdx === undefined || rowIdx < 0) {
        skipped.push({ pc_id: pcId, ma_kh: it.ma_kh || "", reason: "Không tìm thấy bản ghi phân công" });
        continue;
      }
      var oldRow = tP.values[rowIdx];
      var oldNv = cNv >= 0 ? String(oldRow[cNv] || "").trim() : "";
      if (oldNv !== fromStaff.ma_nv && oldNv !== fromStaff.id) {
        skipped.push({ pc_id: pcId, ma_kh: it.ma_kh || "", reason: "Phân công không thuộc nhân viên bàn giao" });
        continue;
      }
      var oldKh = cKh >= 0 ? String(oldRow[cKh] || "").trim() : String(it.ma_kh || "").trim();
      var oldKhId = cKhId >= 0 ? String(oldRow[cKhId] || "").trim() : (mapKhId[oldKh] || "");
      var oldVt = cVt >= 0 ? String(oldRow[cVt] || "CHINH").trim().toUpperCase() : "CHINH";
      var oldTu = cTu >= 0 ? parseToIsoDate_(oldRow[cTu]) : "";
      var oldNote = cNote >= 0 ? String(oldRow[cNote] || "").trim() : "";

      var toStaff = staffByKey[toKey];
      if (!toStaff) {
        skipped.push({ pc_id: pcId, ma_kh: oldKh, reason: "Không tìm thấy nhân viên nhận bàn giao" });
        continue;
      }
      if (toStaff.ma_nv === fromStaff.ma_nv || (toStaff.id && toStaff.id === fromStaff.id)) {
        skipped.push({ pc_id: pcId, ma_kh: oldKh, reason: "Không thể bàn giao cho chính nhân viên cũ" });
        continue;
      }
      if (toStaff.trang_thai === "NGHI_VIEC") {
        skipped.push({ pc_id: pcId, ma_kh: oldKh, reason: "Nhân viên nhận đã nghỉ việc" });
        continue;
      }
      if (oldTu && handoverDate < oldTu) {
        skipped.push({ pc_id: pcId, ma_kh: oldKh, reason: "Ngày bàn giao nhỏ hơn ngày bắt đầu phân công (" + oldTu + ")" });
        continue;
      }

      var itemNote = String(it.ghi_chu || commonNote || "").trim();
      var closeNote = "Bàn giao cho " + toStaff.ho_ten + " ngày " + dVn + (itemNote ? (" — " + itemNote) : "");
      var mergedOldNote = oldNote ? (oldNote + " | " + closeNote) : closeNote;

      // 1. Đóng phân công cũ của NV A tại ngày handoverDate
      var updatedRow = oldRow.slice();
      setCol_(tP, updatedRow, "den_ngay", handoverDate);
      setCol_(tP, updatedRow, "ghi_chu", mergedOldNote);
      setCol_(tP, updatedRow, "sua_luc", nowStr);
      setCol_(tP, updatedRow, "sua_boi", email);
      tP.sh.getRange(rowIdx + 2, 1, 1, tP.head.length).setValues([updatedRow]);
      tP.values[rowIdx] = updatedRow;
      handedOver++;

      // 2. Tạo phân công mới cho NV B bắt đầu từ ngày handoverDate (tránh trùng nếu NV B đã đang phụ trách)
      var targetKey = oldKh + "|" + toStaff.ma_nv;
      if (activeHolderByKhNv[targetKey]) {
        skipped.push({ pc_id: pcId, ma_kh: oldKh, reason: "Đã đóng của " + fromStaff.ho_ten + "; " + toStaff.ho_ten + " đã đang phụ trách khách này" });
        continue;
      }

      var newPid = nextId_(tP, TABLES_.DB_PHAN_CONG);
      var nrow = new Array(tP.head.length).fill("");
      var openNote = "Nhận bàn giao từ " + fromStaff.ho_ten + " ngày " + dVn + (itemNote ? (" — " + itemNote) : "");
      setCol_(tP, nrow, "id", newPid);
      setCol_(tP, nrow, "ma_kh", oldKh);
      if (oldKhId || mapKhId[oldKh]) setCol_(tP, nrow, "kh_id", oldKhId || mapKhId[oldKh]);
      setCol_(tP, nrow, "ma_nv", toStaff.ma_nv);
      setCol_(tP, nrow, "vai_tro", oldVt);
      setCol_(tP, nrow, "tu_ngay", handoverDate);
      setCol_(tP, nrow, "den_ngay", "");
      setCol_(tP, nrow, "ghi_chu", openNote);
      setCol_(tP, nrow, "tao_luc", nowStr);
      setCol_(tP, nrow, "tao_boi", email);
      setCol_(tP, nrow, "da_xoa", false);
      tP.values.push(nrow);
      newRows.push(nrow);
      activeHolderByKhNv[targetKey] = true;
      created++;
    }

    if (newRows.length > 0) {
      var startRow = tP.sh.getLastRow() + 1;
      tP.sh.getRange(startRow, 1, newRows.length, tP.head.length).setValues(newRows);
    }
    if (handedOver > 0 || newRows.length > 0) {
      bumpVer_("DB_PHAN_CONG");
    }

    var updatedNgayNghi = false;
    if (updateNgayNghi && fromStaffRowIdx >= 0 && !fromStaff.ngay_nghi && handedOver > 0) {
      var nvCopy = tNv.values[fromStaffRowIdx].slice();
      setCol_(tNv, nvCopy, "ngay_nghi", handoverDate);
      setCol_(tNv, nvCopy, "trang_thai", computeStaffStatus_({ ngay_vao_lam: fromStaff.ngay_vao_lam, ngay_nghi: handoverDate }, todayIso));
      setCol_(tNv, nvCopy, "sua_luc", nowStr);
      setCol_(tNv, nvCopy, "sua_boi", email);
      tNv.sh.getRange(fromStaffRowIdx + 2, 1, 1, tNv.head.length).setValues([nvCopy]);
      bumpVer_("DB_NHAN_VIEN");
      updatedNgayNghi = true;
    }

    return {
      ok: true,
      handed_over: handedOver,
      created: created,
      updated_ngay_nghi: updatedNgayNghi,
      skipped: skipped
    };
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
  var auth = requirePermission_(p, "khach_hang", "edit");
  if (auth.error) return auth;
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

    var email = getCurrentActor_();
    var now = new Date();
    setCol_(t, row, "ma_kh", newMaKh);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);

    t.sh.getRange(rowIdx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_KHACH_HANG");

    // Cascade đồng bộ sang tất cả bảng con
    cascadeUpdateCustomerCode_(actualId, actualOldMa, newMaKh);
    writeAuditLog_("khach_hang", "CHANGE_CODE", actualId, "Đổi mã KH " + actualOldMa + " -> " + newMaKh, { ma_kh: actualOldMa }, { ma_kh: newMaKh });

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

/* ==========================================================================
 * HỆ THỐNG ĐĂNG NHẬP, PHÂN QUYỀN MA TRẬN (RBAC), AUDIT LOG & ARCHIVE
 * ========================================================================== */

var _REQ_SESSION_USER_ = null;
var _BYPASS_AUTH_FOR_SELF_TEST_ = false;

var PERMISSION_MODULES_ = [
  { key: "dashboard", label: "Dashboard & Báo cáo", actions: [{ key: "view", label: "Xem" }] },
  { key: "bieu_phi", label: "Hóa đơn & Biểu phí", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Tạo mới" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "thu_no", label: "Thu nợ & Tạm ứng", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thu tiền" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "cong_no", label: "Công nợ", actions: [{ key: "view", label: "Xem" }, { key: "export", label: "Xuất Excel" }] },
  { key: "chi_phi", label: "Quản lý Chi phí", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "khach_hang", label: "Khách hàng & Nhóm KH", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "tai_khoan", label: "Tài khoản Ngân hàng", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }
  ]},
  { key: "nhan_vien", label: "Nhân viên & Phân quyền", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "manage_rbac", label: "Phân quyền" }
  ]}
];

var ROLE_PRESETS_ = {
  ADMIN: {
    label: "Quản trị viên (Admin)",
    permissions: {
      dashboard: { view: true },
      bieu_phi: { view: true, create: true, edit: true, delete: true, export: true },
      thu_no: { view: true, create: true, edit: true, delete: true, export: true },
      cong_no: { view: true, export: true },
      chi_phi: { view: true, create: true, edit: true, delete: true, export: true },
      khach_hang: { view: true, create: true, edit: true, delete: true, export: true },
      tai_khoan: { view: true, create: true, edit: true, delete: true },
      nhan_vien: { view: true, create: true, edit: true, delete: true, manage_rbac: true }
    }
  },
  KE_TOAN: {
    label: "Kế toán viên",
    permissions: {
      dashboard: { view: true },
      bieu_phi: { view: true, create: true, edit: true, delete: false, export: true },
      thu_no: { view: true, create: true, edit: true, delete: false, export: true },
      cong_no: { view: true, export: true },
      chi_phi: { view: true, create: true, edit: true, delete: false, export: true },
      khach_hang: { view: true, create: true, edit: true, delete: false, export: true },
      tai_khoan: { view: true, create: false, edit: false, delete: false },
      nhan_vien: { view: true, create: false, edit: false, delete: false, manage_rbac: false }
    }
  },
  SALE: {
    label: "Sale / CSKH",
    permissions: {
      dashboard: { view: true },
      bieu_phi: { view: true, create: true, edit: true, delete: false, export: false },
      thu_no: { view: true, create: false, edit: false, delete: false, export: false },
      cong_no: { view: true, export: false },
      chi_phi: { view: false, create: false, edit: false, delete: false, export: false },
      khach_hang: { view: true, create: true, edit: true, delete: false, export: false },
      tai_khoan: { view: false, create: false, edit: false, delete: false },
      nhan_vien: { view: false, create: false, edit: false, delete: false, manage_rbac: false }
    }
  }
};

function generateSalt_() {
  return Utilities.getUuid().replace(/-/g, "").slice(0, 16);
}

function hashPassword_(password, salt) {
  var raw = String(salt || "") + ":" + String(password || "");
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function clonePermissionsMap_(src) {
  var out = {};
  PERMISSION_MODULES_.forEach(function (mod) {
    out[mod.key] = {};
    var sMod = (src && src[mod.key]) || {};
    mod.actions.forEach(function (act) {
      out[mod.key][act.key] = sMod[act.key] === true;
    });
  });
  return out;
}

function buildEffectivePermissions_(roleCode, permJsonStr) {
  var rc = String(roleCode || "").trim().toUpperCase();
  if (rc === "ADMIN") {
    return clonePermissionsMap_(ROLE_PRESETS_.ADMIN.permissions);
  }
  if (permJsonStr) {
    try {
      var parsed = typeof permJsonStr === "string" ? JSON.parse(permJsonStr) : permJsonStr;
      if (parsed && typeof parsed === "object") {
        return clonePermissionsMap_(parsed);
      }
    } catch (e) {}
  }
  var preset = ROLE_PRESETS_[rc];
  if (preset) return clonePermissionsMap_(preset.permissions);
  return clonePermissionsMap_(ROLE_PRESETS_.SALE.permissions);
}

function normEmail_(v) {
  return String(v || "").trim().toLowerCase();
}

function isValidEmail_(v) {
  var s = normEmail_(v);
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(s);
}

function sha256Hex_(raw) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(raw || ""), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function generateAuthToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
}

function formatAuthExpiry_(dateObj) {
  var ms = (dateObj instanceof Date) ? dateObj.getTime() : Number(dateObj || 0);
  if (!ms || isNaN(ms)) return "";
  return "TS:" + String(Math.floor(ms));
}

function parseAuthExpiryMs_(val) {
  if (val === null || val === undefined || val === "") return 0;
  if (val instanceof Date) {
    var dt = val.getTime();
    return isNaN(dt) ? 0 : dt;
  }
  if (typeof val === "number") {
    return isFinite(val) && val > 1e11 ? val : 0;
  }
  var s = String(val).trim();
  if (!s) return 0;
  var mTs = s.match(/^TS:(\d{10,16})$/i);
  if (mTs) return Number(mTs[1]);
  if (/^\d{12,16}$/.test(s)) return Number(s);
  var mDmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (mDmy) {
    return new Date(Number(mDmy[3]), Number(mDmy[2]) - 1, Number(mDmy[1]), 23, 59, 59, 999).getTime();
  }
  var parsed = new Date(s).getTime();
  return isNaN(parsed) ? 0 : parsed;
}

function computeStaffAuthStatus_(n) {
  if (!n) return "";
  var act = !(n.is_active === false || String(n.is_active).toUpperCase() === "FALSE");
  var hasPass = !!String(n.password_hash || "").trim();
  var stRaw = String(n.auth_status || "").trim().toUpperCase();
  if (hasPass || stRaw === "ACTIVE") return act ? "ACTIVE" : "LOCKED";
  if (stRaw === "PENDING" || String(n.invite_token_hash || "").trim()) return "PENDING";
  return "";
}

function getRoleLabel_(roleCode) {
  var rc = String(roleCode || "").trim().toUpperCase();
  if (ROLE_PRESETS_[rc] && ROLE_PRESETS_[rc].label) return ROLE_PRESETS_[rc].label;
  if (rc === "CUSTOM") return "Tùy chỉnh theo ma trận";
  return rc || "Nhân viên";
}

function buildPermissionsSummaryList_(roleCode, permsObj) {
  var rc = String(roleCode || "").trim().toUpperCase();
  var eff = buildEffectivePermissions_(rc, permsObj);
  var out = [];
  PERMISSION_MODULES_.forEach(function (mod) {
    var mMap = eff[mod.key] || {};
    var granted = [];
    (mod.actions || []).forEach(function (act) {
      if (rc === "ADMIN" || mMap[act.key] === true) granted.push(act.label);
    });
    if (granted.length) {
      out.push({ module_key: mod.key, module_label: mod.label, actions: granted });
    }
  });
  return out;
}

function getWebAppBaseUrl_() {
  var propUrl = "";
  try {
    var rawProp = String(PropertiesService.getScriptProperties().getProperty("WEBAPP_BASE_URL") || "").trim();
    if (/^https?:\/\//i.test(rawProp)) propUrl = rawProp.split("?")[0].split("#")[0];
  } catch (e2) {}
  if (propUrl) return propUrl;
  try {
    var u = String(ScriptApp.getService().getUrl() || "").trim();
    if (/^https?:\/\//i.test(u)) {
      var clean = u.split("?")[0].split("#")[0];
      if (!/\/dev$/i.test(clean)) return clean;
    }
  } catch (e) {}
  return DEFAULT_WEBAPP_EXEC_URL_;
}

function buildAuthActionUrl_(purpose, rawToken) {
  var base = getWebAppBaseUrl_();
  if (!base || !rawToken) return "";
  var qp = purpose === "RESET" ? "reset" : "invite";
  return base + "?" + qp + "=" + encodeURIComponent(rawToken);
}

function getCompanyDisplayName_() {
  try {
    var list = getSheetObjects_("DB_THONG_TIN_DN") || [];
    var def = list.filter(function (x) {
      return x.mac_dinh === true || String(x.mac_dinh).toUpperCase() === "TRUE";
    })[0] || list[0];
    if (def && def.ten_cong_ty) return String(def.ten_cong_ty).trim();
  } catch (e) {}
  return "Accounting Center";
}

function escEmailHtml_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildStaffAuthEmailHtml_(opts) {
  opts = opts || {};
  var company = escEmailHtml_(getCompanyDisplayName_());
  var hoTen = escEmailHtml_(opts.ho_ten || "Anh/Chị");
  var email = escEmailHtml_(opts.email || "");
  var roleLabel = escEmailHtml_(getRoleLabel_(opts.role_code));
  var purpose = String(opts.purpose || "INVITE").toUpperCase();
  var actionUrl = String(opts.action_url || "");
  var expiresHours = opts.expires_hours || (purpose === "RESET" ? 2 : 72);
  var summary = Array.isArray(opts.permissions_summary) ? opts.permissions_summary : [];

  var heading = purpose === "RESET"
    ? "Yêu cầu đặt lại mật khẩu"
    : (purpose === "PERM_UPDATE" ? "Cập nhật phân quyền tài khoản" : "Lời mời kích hoạt & xác nhận phân quyền");
  var intro = purpose === "RESET"
    ? "Hệ thống vừa nhận được yêu cầu đặt lại mật khẩu cho tài khoản <strong>" + email + "</strong>."
    : (purpose === "PERM_UPDATE"
      ? "Quản trị viên vừa cập nhật phạm vi phân quyền cho tài khoản <strong>" + email + "</strong>. Quyền mới đã có hiệu lực ngay."
      : "Bạn vừa được Quản trị viên cấp quyền truy cập vào hệ thống <strong>" + company + "</strong> với email đăng nhập <strong>" + email + "</strong>.");

  var permRows = summary.map(function (s) {
    return '<tr>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e5e5e5;font-size:13px;font-weight:600;color:#171717;width:36%">' + escEmailHtml_(s.module_label) + '</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e5e5e5;font-size:13px;color:#404040">' + escEmailHtml_((s.actions || []).join(", ")) + '</td>' +
    '</tr>';
  }).join("");

  var permBlock = (purpose === "INVITE" || purpose === "PERM_UPDATE") && summary.length
    ? '<div style="margin:18px 0;border:1px solid #e5e5e5;border-radius:8px;overflow:hidden">' +
        '<div style="padding:10px 12px;background:#fafafa;border-bottom:1px solid #e5e5e5;font-size:12px;font-weight:600;color:#525252">VAI TRÒ: <span style="color:#171717">' + roleLabel + '</span></div>' +
        '<table style="width:100%;border-collapse:collapse">' + permRows + '</table>' +
      '</div>'
    : '';

  var ctaLabel = purpose === "RESET" ? "Đặt lại mật khẩu" : "Xác nhận quyền &amp; Kích hoạt tài khoản";
  var ctaBlock = actionUrl && (purpose === "INVITE" || purpose === "RESET")
    ? '<div style="margin:22px 0;text-align:center">' +
        '<a href="' + escEmailHtml_(actionUrl) + '" target="_blank" style="display:inline-block;padding:11px 22px;background:#171717;color:#fafafa;text-decoration:none;border-radius:8px;font-size:14px;font-weight:600">' + ctaLabel + '</a>' +
      '</div>' +
      '<div style="font-size:12px;color:#737373;line-height:1.5;word-break:break-all">' +
        'Liên kết có hiệu lực trong <strong>' + expiresHours + ' giờ</strong>. Nếu nút không mở được, sao chép đường dẫn sau:<br>' +
        '<a href="' + escEmailHtml_(actionUrl) + '" style="color:#171717">' + escEmailHtml_(actionUrl) + '</a>' +
      '</div>'
    : '';

  return '<div style="font-family:Inter,Arial,sans-serif;background:#f5f5f5;padding:24px 12px;color:#171717">' +
    '<div style="max-width:580px;margin:0 auto;background:#ffffff;border:1px solid #e5e5e5;border-radius:10px;overflow:hidden">' +
      '<div style="padding:18px 22px;border-bottom:1px solid #e5e5e5;background:#fafafa">' +
        '<div style="font-size:12px;font-weight:600;color:#737373;letter-spacing:0.04em;text-transform:uppercase">' + company + '</div>' +
        '<div style="font-size:18px;font-weight:700;color:#171717;margin-top:4px">' + heading + '</div>' +
      '</div>' +
      '<div style="padding:20px 22px;font-size:14px;line-height:1.6;color:#262626">' +
        '<p style="margin:0 0 12px">Xin chào <strong>' + hoTen + '</strong>,</p>' +
        '<p style="margin:0 0 12px">' + intro + '</p>' +
        permBlock +
        ctaBlock +
        (purpose === "INVITE" ? '<p style="margin:14px 0 0;font-size:12.5px;color:#525252">Khi mở liên kết, bạn sẽ xem lại bảng quyền, tích xác nhận chấp nhận và tự đặt mật khẩu đăng nhập riêng.</p>' : '') +
        (purpose === "RESET" ? '<p style="margin:14px 0 0;font-size:12.5px;color:#525252">Nếu bạn không yêu cầu đặt lại mật khẩu, hãy bỏ qua email này.</p>' : '') +
      '</div>' +
      '<div style="padding:12px 22px;border-top:1px solid #e5e5e5;background:#fafafa;font-size:11.5px;color:#737373">' +
        'Email tự động từ Accounting Center.' +
      '</div>' +
    '</div>' +
  '</div>';
}

function sendStaffAuthEmail_(opts) {
  var to = normEmail_(opts && opts.email);
  if (!isValidEmail_(to)) return { sent: false, error: "Địa chỉ email không hợp lệ" };
  var purpose = String(opts.purpose || "INVITE").toUpperCase();
  var company = getCompanyDisplayName_();
  var subject = purpose === "RESET"
    ? "[" + company + "] Đặt lại mật khẩu đăng nhập"
    : (purpose === "PERM_UPDATE"
      ? "[" + company + "] Cập nhật phân quyền tài khoản"
      : "[" + company + "] Kích hoạt tài khoản & xác nhận phân quyền");
  try {
    MailApp.sendEmail({
      to: to,
      subject: subject,
      htmlBody: buildStaffAuthEmailHtml_(opts)
    });
    return { sent: true, error: "" };
  } catch (eMail) {
    console.warn("sendStaffAuthEmail_ error:", eMail);
    return { sent: false, error: String(eMail && eMail.message ? eMail.message : eMail) };
  }
}

function hasAnyConfiguredAccount_() {
  var staff = getSheetObjects_("DB_NHAN_VIEN") || [];
  for (var i = 0; i < staff.length; i++) {
    var n = staff[i];
    var hasIdentity = !!(String(n.email || "").trim() || String(n.username || "").trim());
    var isActivated = !!String(n.password_hash || "").trim() || String(n.auth_status || "").trim().toUpperCase() === "ACTIVE";
    if (hasIdentity && isActivated) {
      var act = n.is_active;
      if (act === false || String(act).toUpperCase() === "FALSE") continue;
      return true;
    }
  }
  return false;
}

function hasPerm_(user, moduleKey, actionKey) {
  if (!user) return false;
  var isAdmin = String(user.role_code || "").toUpperCase() === "ADMIN";
  if (isAdmin) return true;
  if (moduleKey === "he_thong" || moduleKey === "thong_tin_dn") return false;
  var p = user.permissions || {};
  return !!(p[moduleKey] && p[moduleKey][actionKey] === true);
}

function requireAdmin_(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (String(auth.user.role_code || "").toUpperCase() !== "ADMIN") {
    return { error: "Chức năng này chỉ dành cho Quản trị viên (Admin).", forbidden: true };
  }
  return auth;
}

function cleanExpiredPersistentSessions_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties();
    var now = Date.now();
    for (var k in all) {
      if (!Object.prototype.hasOwnProperty.call(all, k)) continue;
      if (k.indexOf("psess|") === 0) {
        try {
          var item = JSON.parse(all[k]);
          if (!item || !item.exp || Number(item.exp) <= now) {
            props.deleteProperty(k);
          }
        } catch (eParse) {
          props.deleteProperty(k);
        }
      } else if (k.indexOf("rev|") === 0) {
        var revExp = Number(all[k] || 0);
        if (!revExp || revExp <= now) {
          props.deleteProperty(k);
        }
      }
    }
  } catch (e) {}
}

function sessionKey_(token) {
  var s = String(token || "").trim();
  if (!s) return "";
  return s.length <= 48 ? s : sha256Hex_(s).slice(0, 32);
}

function getSessionSigningSecret_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var sec = String(props.getProperty("AC_SESSION_SECRET") || "").trim();
    if (sec && sec.length >= 32) return sec;
    var gen = generateAuthToken_();
    try { props.setProperty("AC_SESSION_SECRET", gen); } catch (eSet) {}
    var check = String(props.getProperty("AC_SESSION_SECRET") || "").trim();
    if (check && check.length >= 32) return check;
  } catch (e) {}
  var sid = "";
  try { sid = String(ScriptApp.getScriptId() || ""); } catch (eSid) {}
  return sha256Hex_("AC_SESS_FALLBACK_V1|" + SPREADSHEET_ID + "|" + sid);
}

function hmacSha256Hex_(msg, secret) {
  var bytes = Utilities.computeHmacSha256Signature(String(msg || ""), String(secret || ""), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function signSessionToken_(cleanUser, remember) {
  var jti = Utilities.getUuid().replace(/-/g, "").slice(0, 20);
  var ttlMs = remember ? (30 * 24 * 3600 * 1000) : (24 * 3600 * 1000);
  var payloadObj = {
    j: jti,
    u: String(cleanUser.user_id || cleanUser.ma_nv || "").trim(),
    e: normEmail_(cleanUser.email || ""),
    x: Date.now() + ttlMs
  };
  try {
    var b64 = Utilities.base64EncodeWebSafe(JSON.stringify(payloadObj), Utilities.Charset.UTF_8).replace(/=+$/, "");
    var sig = hmacSha256Hex_(b64, getSessionSigningSecret_());
    return { token: "ac1." + b64 + "." + sig, jti: jti, exp: payloadObj.x };
  } catch (eSign) {
    return { token: Utilities.getUuid(), jti: jti, exp: payloadObj.x };
  }
}

function parseSignedSessionPayload_(token) {
  var s = String(token || "").trim();
  var m = s.match(/^ac1\.([A-Za-z0-9_-]+)\.([0-9a-f]{64})$/);
  if (!m) return null;
  var b64 = m[1];
  var sig = m[2];
  var expected = hmacSha256Hex_(b64, getSessionSigningSecret_());
  if (sig !== expected) return null;
  try {
    var padLen = (4 - (b64.length % 4)) % 4;
    var padded = b64 + (padLen === 1 ? "=" : (padLen === 2 ? "==" : (padLen === 3 ? "===" : "")));
    var bytes = Utilities.base64DecodeWebSafe(padded);
    var jsonStr = Utilities.newBlob(bytes).getDataAsString("UTF-8");
    var obj = JSON.parse(jsonStr);
    var exp = Number((obj && (obj.x || obj.exp)) || 0);
    if (!obj || !exp || exp <= Date.now()) return null;
    return {
      jti: String(obj.j || obj.jti || ""),
      uid: String(obj.u || obj.uid || "").trim(),
      em: normEmail_(obj.e || obj.em || ""),
      un: String(obj.un || "").trim().toLowerCase(),
      exp: exp
    };
  } catch (eDec) {
    return null;
  }
}

function verifySignedSessionUser_(token) {
  var payload = parseSignedSessionPayload_(token);
  if (!payload) return null;
  try {
    if (payload.jti && getScriptCache_().get("rev|" + payload.jti)) return null;
  } catch (eRev) {}
  try {
    if (payload.jti && PropertiesService.getScriptProperties().getProperty("rev|" + payload.jti)) return null;
  } catch (eRevP) {}

  try {
    var staffList = getSheetObjects_("DB_NHAN_VIEN") || [];
    var matched = null;
    var wantUid = payload.uid;
    var wantEm = payload.em;
    var wantUn = payload.un;
    for (var i = 0; i < staffList.length; i++) {
      var n = staffList[i];
      if (wantUid && (String(n.id || "").trim() === wantUid || String(n.ma_nv || "").trim() === wantUid)) {
        matched = n;
        break;
      }
    }
    if (!matched && wantEm) {
      for (var j = 0; j < staffList.length; j++) {
        if (normEmail_(staffList[j].email) === wantEm) {
          matched = staffList[j];
          break;
        }
      }
    }
    if (!matched && wantUn) {
      for (var k = 0; k < staffList.length; k++) {
        if (String(staffList[k].username || "").trim().toLowerCase() === wantUn) {
          matched = staffList[k];
          break;
        }
      }
    }
    if (!matched) return null;
    if (matched.is_active === false || String(matched.is_active).toUpperCase() === "FALSE") return null;
    var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
    if (computeStaffStatus_(matched, todayIso) === "NGHI_VIEC") return null;
    var hasPass = !!String(matched.password_hash || "").trim();
    var stRaw = String(matched.auth_status || "").trim().toUpperCase();
    if (!hasPass && stRaw !== "ACTIVE") return null;

    var roleCode = String(matched.role_code || "SALE").trim().toUpperCase();
    var email = normEmail_(matched.email);
    var userObj = {
      user_id: String(matched.id || matched.ma_nv || email || matched.username || ""),
      ma_nv: String(matched.ma_nv || ""),
      ho_ten: String(matched.ho_ten || email || matched.username || "Nhân viên"),
      email: email,
      chuc_danh: String(matched.chuc_danh || "Nhân viên"),
      avatar_url: String(matched.avatar_url || "").trim(),
      username: String(matched.username || email || "").trim().toLowerCase(),
      role_code: roleCode,
      permissions: buildEffectivePermissions_(roleCode, matched.permissions_json)
    };
    var sk = sessionKey_(token);
    if (sk) {
      try { getScriptCache_().put("sess|" + sk, JSON.stringify(userObj), 21600); } catch (ePut) {}
    }
    userObj.token = token;
    _REQ_SESSION_USER_ = userObj;
    return userObj;
  } catch (eLookup) {
    console.warn("verifySignedSessionUser_ err:", eLookup);
    return null;
  }
}

function createSessionToken_(userObj, remember) {
  var clean = Object.assign({}, userObj || {});
  delete clean.token;
  if (!clean.user_id) {
    clean.user_id = String(clean.ma_nv || clean.email || clean.username || "").trim();
  }
  var signed = signSessionToken_(clean, !!remember);
  var token = signed.token;
  var sk = sessionKey_(token);
  try {
    getScriptCache_().put("sess|" + sk, JSON.stringify(clean), 21600);
  } catch (eC) {}
  try {
    cleanExpiredPersistentSessions_();
    PropertiesService.getScriptProperties().setProperty(
      "psess|" + sk,
      JSON.stringify({ user: clean, exp: signed.exp })
    );
  } catch (ePropSave) {}
  _REQ_SESSION_USER_ = Object.assign({}, clean, { token: token });
  return { token: token, user: clean };
}

function getSessionUser_(params) {
  var token = params && params._session_token ? String(params._session_token).trim() : "";
  if (!token) return _REQ_SESSION_USER_ || null;
  if (_REQ_SESSION_USER_ && _REQ_SESSION_USER_.token === token) return _REQ_SESSION_USER_;
  var sk = sessionKey_(token);
  var hasIdentity = function (u) {
    return !!(u && (u.user_id || u.ma_nv || u.email || u.username));
  };
  try {
    var raw = getScriptCache_().get("sess|" + sk);
    if (raw) {
      var parsed = JSON.parse(raw);
      if (hasIdentity(parsed)) {
        if (!parsed.user_id) parsed.user_id = String(parsed.ma_nv || parsed.email || parsed.username || "");
        parsed.token = token;
        _REQ_SESSION_USER_ = parsed;
        return parsed;
      }
    }
  } catch (e) {}
  try {
    var props = PropertiesService.getScriptProperties();
    var pRaw = props.getProperty("psess|" + sk);
    if (pRaw) {
      var pObj = JSON.parse(pRaw);
      if (pObj && hasIdentity(pObj.user) && Number(pObj.exp) > Date.now()) {
        if (!pObj.user.user_id) pObj.user.user_id = String(pObj.user.ma_nv || pObj.user.email || pObj.user.username || "");
        try { getScriptCache_().put("sess|" + sk, JSON.stringify(pObj.user), 21600); } catch (ePut) {}
        pObj.user.token = token;
        _REQ_SESSION_USER_ = pObj.user;
        return pObj.user;
      } else {
        props.deleteProperty("psess|" + sk);
      }
    }
  } catch (eProp) {}
  return verifySignedSessionUser_(token);
}

function requireAuth_(params) {
  if (_BYPASS_AUTH_FOR_SELF_TEST_) {
    return {
      ok: true,
      user: { user_id: "TEST", ma_nv: "TEST", ho_ten: "SelfTest", username: "selftest", role_code: "ADMIN", permissions: ROLE_PRESETS_.ADMIN.permissions }
    };
  }
  ensureDatabaseSchema_();
  if (!hasAnyConfiguredAccount_()) {
    return { error: "Hệ thống chưa thiết lập tài khoản Quản trị viên đầu tiên.", auth_required: true, needs_setup: true };
  }
  var user = getSessionUser_(params);
  if (!user) {
    return { error: "Phiên đăng nhập đã hết hạn hoặc chưa đăng nhập.", auth_required: true };
  }
  return { ok: true, user: user };
}

function requirePermission_(params, moduleOrList, actionKey) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (Array.isArray(moduleOrList)) {
    var allowed = moduleOrList.some(function (pair) {
      return hasPerm_(auth.user, pair[0], pair[1]);
    });
    if (!allowed) {
      return { error: "Bạn không có quyền truy cập chức năng này.", forbidden: true };
    }
    return auth;
  }
  if (!hasPerm_(auth.user, moduleOrList, actionKey)) {
    return { error: "Bạn không có quyền thực hiện thao tác này (" + moduleOrList + "." + actionKey + ").", forbidden: true };
  }
  return auth;
}

function getCurrentActor_(fallbackEmail) {
  if (_REQ_SESSION_USER_) {
    return _REQ_SESSION_USER_.ho_ten + " (" + _REQ_SESSION_USER_.username + ")";
  }
  if (fallbackEmail) return fallbackEmail;
  try {
    return Session.getActiveUser().getEmail() || "system";
  } catch (e) {
    return "system";
  }
}

function writeAuditLog_(moduleKey, actionKey, recordId, summary, beforeObj, afterObj) {
  try {
    var ss = getSs_();
    var sh = ss.getSheetByName("DB_AUDIT_LOG");
    if (!sh) return;
    var u = _REQ_SESSION_USER_ || {};
    var now = new Date();
    var id = "LOG-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss") + "-" + Math.random().toString(36).slice(2, 6).toUpperCase();
    var trunc = function (obj) {
      if (obj === undefined || obj === null) return "";
      var s = typeof obj === "string" ? obj : JSON.stringify(obj);
      return s.length > 8000 ? s.slice(0, 8000) + "...(truncated)" : s;
    };
    sh.appendRow([
      id,
      now,
      String(u.user_id || ""),
      String(u.username || ""),
      String(u.ho_ten || getCurrentActor_("")),
      String(moduleKey || ""),
      String(actionKey || ""),
      String(recordId || ""),
      String(summary || ""),
      trunc(beforeObj),
      trunc(afterObj)
    ]);
    bumpVer_("DB_AUDIT_LOG");
  } catch (e) {
    console.warn("writeAuditLog_ err:", e);
  }
}

function persistSessionUser_(token, userObj) {
  if (!token || !userObj) return;
  var clean = Object.assign({}, userObj);
  delete clean.token;
  var sk = sessionKey_(token);
  try {
    getScriptCache_().put("sess|" + sk, JSON.stringify(clean), 21600);
  } catch (eC) {}
  try {
    var props = PropertiesService.getScriptProperties();
    var pRaw = props.getProperty("psess|" + sk);
    if (pRaw) {
      var pObj = JSON.parse(pRaw);
      if (pObj && Number(pObj.exp) > Date.now()) {
        pObj.user = clean;
        props.setProperty("psess|" + sk, JSON.stringify(pObj));
      }
    }
  } catch (eP) {}
  _REQ_SESSION_USER_ = Object.assign({}, clean, { token: token });
}

function refreshSessionUserFromSheet_(user, token) {
  if (!user || !user.user_id) return user;
  try {
    var staffList = getSheetObjects_("DB_NHAN_VIEN") || [];
    var matched = null;
    var wantId = String(user.user_id || "").trim();
    var wantMa = String(user.ma_nv || "").trim();
    var wantEm = normEmail_(user.email || "");
    for (var i = 0; i < staffList.length; i++) {
      if (wantId && String(staffList[i].id || "").trim() === wantId) {
        matched = staffList[i];
        break;
      }
    }
    if (!matched && wantMa) {
      for (var j = 0; j < staffList.length; j++) {
        if (String(staffList[j].ma_nv || "").trim() === wantMa) {
          matched = staffList[j];
          break;
        }
      }
    }
    if (!matched && wantEm) {
      for (var k = 0; k < staffList.length; k++) {
        if (normEmail_(staffList[k].email) === wantEm) {
          matched = staffList[k];
          break;
        }
      }
    }
    if (!matched) return user;
    var roleCode = String(matched.role_code || user.role_code || "SALE").trim().toUpperCase();
    var refreshed = {
      user_id: String(matched.id || user.user_id),
      ma_nv: String(matched.ma_nv || user.ma_nv),
      ho_ten: String(matched.ho_ten || user.ho_ten || user.username),
      email: String(matched.email || ""),
      chuc_danh: String(matched.chuc_danh || user.chuc_danh || "Nhân viên"),
      avatar_url: String(matched.avatar_url || "").trim(),
      username: String(matched.username || user.username || "").trim().toLowerCase(),
      role_code: roleCode,
      permissions: buildEffectivePermissions_(roleCode, matched.permissions_json)
    };
    if (token) persistSessionUser_(token, refreshed);
    else _REQ_SESSION_USER_ = refreshed;
    return refreshed;
  } catch (eRef) {
    return user;
  }
}

function apiGetSession(params) {
  params = params || {};
  ensureDatabaseSchema_();
  if (!hasAnyConfiguredAccount_()) {
    var staff = (getSheetObjects_("DB_NHAN_VIEN") || []).map(function (n) {
      return { id: String(n.id || ""), ma_nv: String(n.ma_nv || ""), ho_ten: String(n.ho_ten || "") };
    });
    return { ok: true, authenticated: false, needs_setup: true, staff_candidates: staff };
  }
  var user = getSessionUser_(params);
  if (!user) {
    return { ok: true, authenticated: false, needs_setup: false };
  }
  var tok = String(params._session_token || user.token || "").trim();
  user = refreshSessionUserFromSheet_(user, tok);
  return {
    ok: true,
    authenticated: true,
    needs_setup: false,
    user: user,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_
  };
}

function apiSetupInitialAdmin(params) {
  params = params || {};
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    if (hasAnyConfiguredAccount_()) {
      return { error: "Hệ thống đã có tài khoản quản trị. Vui lòng đăng nhập." };
    }
    var email = normEmail_(params.email || params.username);
    var username = email;
    var password = String(params.password || "");
    var staffId = String(params.staff_id || "").trim();
    var hoTen = String(params.ho_ten || "").trim();
    var maNv = String(params.ma_nv || "").trim().toUpperCase();

    if (!isValidEmail_(email)) {
      return { error: "Vui lòng nhập địa chỉ Email hợp lệ cho Quản trị viên" };
    }
    if (!password || password.length < 6) {
      return { error: "Mật khẩu phải có ít nhất 6 ký tự" };
    }

    var t = readTable_("DB_NHAN_VIEN");
    var rowIdx = -1;
    if (staffId) {
      rowIdx = findRowIdx_(t, "id", staffId);
      if (rowIdx < 0) rowIdx = findRowIdx_(t, "ma_nv", staffId);
    }

    var salt = generateSalt_();
    var hash = hashPassword_(password, salt);
    var perms = clonePermissionsMap_(ROLE_PRESETS_.ADMIN.permissions);
    var now = new Date();
    var row;

    if (rowIdx >= 0) {
      row = t.values[rowIdx].slice();
      var cId = colOf_(t, "id");
      if (cId >= 0 && !row[cId]) setCol_(t, row, "id", nextId_(t, TABLES_.DB_NHAN_VIEN));
      setCol_(t, row, "email", email);
      setCol_(t, row, "username", username);
      setCol_(t, row, "password_hash", hash);
      setCol_(t, row, "password_salt", salt);
      setCol_(t, row, "role_code", "ADMIN");
      setCol_(t, row, "permissions_json", JSON.stringify(perms));
      setCol_(t, row, "is_active", true);
      setCol_(t, row, "auth_status", "ACTIVE");
      setCol_(t, row, "accepted_at", now);
      setCol_(t, row, "invite_token_hash", "");
      setCol_(t, row, "invite_purpose", "");
      setCol_(t, row, "invite_expires_at", "");
      setCol_(t, row, "last_login", now);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", email);
      t.sh.getRange(rowIdx + 2, 1, 1, t.head.length).setValues([row]);
    } else {
      if (!hoTen) hoTen = "Quản trị viên";
      if (!maNv) maNv = "ADMIN";
      var newId = nextId_(t, TABLES_.DB_NHAN_VIEN);
      row = new Array(t.head.length).fill("");
      setCol_(t, row, "id", newId);
      setCol_(t, row, "ma_nv", maNv);
      setCol_(t, row, "ho_ten", hoTen);
      setCol_(t, row, "email", email);
      setCol_(t, row, "chuc_danh", "Quản trị viên");
      setCol_(t, row, "trang_thai", "DANG_LAM");
      setCol_(t, row, "username", username);
      setCol_(t, row, "password_hash", hash);
      setCol_(t, row, "password_salt", salt);
      setCol_(t, row, "role_code", "ADMIN");
      setCol_(t, row, "permissions_json", JSON.stringify(perms));
      setCol_(t, row, "is_active", true);
      setCol_(t, row, "auth_status", "ACTIVE");
      setCol_(t, row, "accepted_at", now);
      setCol_(t, row, "last_login", now);
      setCol_(t, row, "tao_luc", now);
      setCol_(t, row, "tao_boi", email);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", email);
      setCol_(t, row, "da_xoa", false);
      t.sh.appendRow(row);
    }
    bumpVer_("DB_NHAN_VIEN");

    var userObj = {
      user_id: String(row[colOf_(t, "id")] || row[colOf_(t, "ma_nv")] || email || username || ""),
      ma_nv: String(row[colOf_(t, "ma_nv")] || ""),
      ho_ten: String(row[colOf_(t, "ho_ten")] || hoTen),
      email: String(row[colOf_(t, "email")] || ""),
      chuc_danh: String(row[colOf_(t, "chuc_danh")] || "Quản trị viên"),
      avatar_url: colOf_(t, "avatar_url") >= 0 ? String(row[colOf_(t, "avatar_url")] || "").trim() : "",
      username: username,
      role_code: "ADMIN",
      permissions: perms
    };
    var sessSetup = createSessionToken_(userObj, true);
    var token = sessSetup.token;
    userObj = sessSetup.user;
    writeAuditLog_("he_thong", "SETUP_ADMIN", userObj.user_id, "Khởi tạo tài khoản Admin đầu tiên: " + username, null, { username: username, role_code: "ADMIN" });

    return {
      ok: true,
      token: token,
      user: userObj,
      permissions_def: PERMISSION_MODULES_,
      role_presets: ROLE_PRESETS_
    };
  } finally {
    lock.releaseLock();
  }
}

function apiLogin(params) {
  params = params || {};
  ensureDatabaseSchema_();
  var identifier = String(params.email || params.username || "").trim().toLowerCase();
  var password = String(params.password || "");
  if (!identifier || !password) return { error: "Vui lòng nhập email (hoặc tên đăng nhập cũ) và mật khẩu" };

  var staff = getSheetObjects_("DB_NHAN_VIEN") || [];
  var matched = null;
  for (var i = 0; i < staff.length; i++) {
    if (normEmail_(staff[i].email) === identifier) {
      matched = staff[i];
      break;
    }
  }
  if (!matched) {
    for (var i2 = 0; i2 < staff.length; i2++) {
      if (String(staff[i2].username || "").trim().toLowerCase() === identifier) {
        matched = staff[i2];
        break;
      }
    }
  }
  if (matched && !matched.password_hash) {
    var mStatus = computeStaffAuthStatus_(matched);
    if (mStatus === "ACTIVE") {
      return { error: "Tài khoản này đang đăng nhập bằng Google và chưa đặt mật khẩu. Hãy bấm 'Đăng nhập bằng tài khoản Google' hoặc dùng 'Quên mật khẩu?' để tạo mật khẩu." };
    }
    if (mStatus === "PENDING") {
      return { error: "Tài khoản đang chờ kích hoạt. Vui lòng mở liên kết trong email hoặc bấm 'Đăng nhập bằng tài khoản Google' để xác nhận quyền." };
    }
  }
  if (!matched || !matched.password_hash) {
    return { error: "Email hoặc mật khẩu không đúng" };
  }
  if (matched.is_active === false || String(matched.is_active).toUpperCase() === "FALSE") {
    return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
  }
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  if (computeStaffStatus_(matched, todayIso) === "NGHI_VIEC") {
    return { error: "Nhân viên này đã nghỉ việc nên không thể đăng nhập." };
  }

  var actualHash = hashPassword_(password, String(matched.password_salt || ""));
  if (actualHash !== String(matched.password_hash || "")) {
    return { error: "Email hoặc mật khẩu không đúng" };
  }

  var roleCode = String(matched.role_code || "SALE").trim().toUpperCase();
  var perms = buildEffectivePermissions_(roleCode, matched.permissions_json);
  var resolvedEmail = normEmail_(matched.email);
  var resolvedUser = String(matched.username || resolvedEmail || identifier).trim().toLowerCase();
  var userObj = {
    user_id: String(matched.id || matched.ma_nv || resolvedEmail || resolvedUser || ""),
    ma_nv: String(matched.ma_nv || ""),
    ho_ten: String(matched.ho_ten || resolvedEmail || resolvedUser),
    email: resolvedEmail,
    chuc_danh: String(matched.chuc_danh || "Nhân viên"),
    avatar_url: String(matched.avatar_url || "").trim(),
    username: resolvedUser,
    role_code: roleCode,
    permissions: perms
  };

  var remember = params.remember === true || params.remember === "true";
  var sessLogin = createSessionToken_(userObj, remember);
  var token = sessLogin.token;
  userObj = sessLogin.user;

  // Cập nhật last_login (không khóa dài nếu đang bận)
  try {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) {
      try {
        var t = readTable_("DB_NHAN_VIEN");
        var idx = findRowIdx_(t, "id", matched.id);
        if (idx >= 0) {
          var row = t.values[idx].slice();
          setCol_(t, row, "last_login", new Date());
          t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
          bumpVer_("DB_NHAN_VIEN");
        }
      } finally {
        lock.releaseLock();
      }
    }
  } catch (eLoginTs) {}

  writeAuditLog_("he_thong", "LOGIN", userObj.user_id, "Đăng nhập hệ thống: " + (userObj.email || userObj.username), null, { role_code: roleCode });

  return {
    ok: true,
    token: token,
    user: userObj,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_
  };
}

function apiLogout(params) {
  params = params || {};
  var token = String(params._session_token || params.token || "").trim();
  if (token) {
    try {
      var u = getSessionUser_(params);
      if (u) writeAuditLog_("he_thong", "LOGOUT", u.user_id, "Đăng xuất: " + u.username, null, null);
      var skLogout = sessionKey_(token);
      getScriptCache_().remove("sess|" + skLogout);
      try { PropertiesService.getScriptProperties().deleteProperty("psess|" + skLogout); } catch (ePropDel) {}
      var signedP = parseSignedSessionPayload_(token);
      if (signedP && signedP.jti) {
        try { getScriptCache_().put("rev|" + signedP.jti, "1", 21600); } catch (eRevC) {}
        try { PropertiesService.getScriptProperties().setProperty("rev|" + signedP.jti, String(signedP.exp || Date.now())); } catch (eRevP) {}
      }
    } catch (e) {}
  }
  _REQ_SESSION_USER_ = null;
  return { ok: true };
}

function apiChangePassword(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var oldPass = String(params.old_password || "");
  var newPass = String(params.new_password || "");
  if (!oldPass || !newPass || newPass.length < 4) {
    return { error: "Mật khẩu mới phải có ít nhất 4 ký tự" };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", auth.user.user_id);
    if (idx < 0) return { error: "Không tìm thấy tài khoản" };
    var row = t.values[idx].slice();
    var curSalt = String(row[colOf_(t, "password_salt")] || "");
    var curHash = String(row[colOf_(t, "password_hash")] || "");
    if (hashPassword_(oldPass, curSalt) !== curHash) {
      return { error: "Mật khẩu hiện tại không đúng" };
    }
    var newSalt = generateSalt_();
    var newHash = hashPassword_(newPass, newSalt);
    setCol_(t, row, "password_salt", newSalt);
    setCol_(t, row, "password_hash", newHash);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", auth.user.username);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");
    writeAuditLog_("nhan_vien", "CHANGE_PASSWORD", auth.user.user_id, "Đổi mật khẩu cá nhân", null, null);
    return { ok: true, message: "Đã đổi mật khẩu thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveStaffAuth(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "manage_rbac");
  if (auth.error) return auth;

  ensureDatabaseSchema_();
  var staffId = String(p.id || "").trim();
  var email = normEmail_(p.email);
  var roleCode = String(p.role_code || "SALE").trim().toUpperCase();
  var isActive = p.is_active !== false && String(p.is_active).toUpperCase() !== "FALSE";
  var notifyPermChange = p.notify_perm_change === true || p.notify_perm_change === "true";

  if (!staffId) return { error: "Thiếu ID nhân viên" };
  if (!isValidEmail_(email)) {
    return { error: "Vui lòng nhập địa chỉ Email hợp lệ để cấp quyền & gửi mail kích hoạt" };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", staffId);
    if (idx < 0) idx = findRowIdx_(t, "ma_nv", staffId);
    if (idx < 0) return { error: "Không tìm thấy nhân viên " + staffId };

    // Kiểm tra trùng email với nhân viên khác (không tính bản ghi đã xóa)
    var cEmail = colOf_(t, "email");
    var cId = colOf_(t, "id");
    var cDx = colOf_(t, "da_xoa");
    for (var i = 0; i < t.values.length; i++) {
      if (i === idx) continue;
      var dxChk = cDx >= 0 ? t.values[i][cDx] : false;
      if (dxChk === true || String(dxChk).toUpperCase() === "TRUE") continue;
      var otherEm = cEmail >= 0 ? normEmail_(t.values[i][cEmail]) : "";
      if (otherEm && otherEm === email) {
        return { error: "Email '" + email + "' đã được dùng cho nhân viên khác" };
      }
    }

    var row = t.values[idx].slice();
    var cHash = colOf_(t, "password_hash");
    var cUser = colOf_(t, "username");
    var cHoTen = colOf_(t, "ho_ten");
    var cMaNv = colOf_(t, "ma_nv");
    var cRole = colOf_(t, "role_code");
    var cAct = colOf_(t, "is_active");
    var cAuthSt = colOf_(t, "auth_status");
    var hasPass = cHash >= 0 && !!String(row[cHash] || "").trim();
    var oldAuthSt = cAuthSt >= 0 ? String(row[cAuthSt] || "").trim().toUpperCase() : "";
    var isActivated = hasPass || oldAuthSt === "ACTIVE";
    var oldEmail = cEmail >= 0 ? normEmail_(row[cEmail]) : "";
    var oldUser = cUser >= 0 ? String(row[cUser] || "").trim().toLowerCase() : "";
    var actualId = cId >= 0 ? String(row[cId] || "").trim() : staffId;
    var hoTen = cHoTen >= 0 ? String(row[cHoTen] || "").trim() : "";
    var maNv = cMaNv >= 0 ? String(row[cMaNv] || "").trim() : "";
    var oldRole = cRole >= 0 ? String(row[cRole] || "").toUpperCase() : "";

    // Không cho tự khóa hoặc tự hạ quyền Admin cuối cùng
    if (oldRole === "ADMIN" && (roleCode !== "ADMIN" || !isActive)) {
      var adminCount = 0;
      for (var j = 0; j < t.values.length; j++) {
        var dx = cDx >= 0 ? t.values[j][cDx] : false;
        if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
        var rC = cRole >= 0 ? String(t.values[j][cRole] || "").toUpperCase() : "";
        var actV = cAct >= 0 ? t.values[j][cAct] : true;
        var actB = !(actV === false || String(actV).toUpperCase() === "FALSE");
        if (rC === "ADMIN" && actB) adminCount++;
      }
      if (adminCount <= 1) {
        return { error: "Không thể hạ quyền hoặc khóa Quản trị viên duy nhất của hệ thống" };
      }
    }

    var resolvedPerms = buildEffectivePermissions_(roleCode, p.permissions || p.permissions_json);
    var permSummary = buildPermissionsSummaryList_(roleCode, resolvedPerms);
    var actor = auth.user.email || auth.user.username || "admin";
    var now = new Date();

    setCol_(t, row, "email", email);
    setCol_(t, row, "username", email);
    setCol_(t, row, "role_code", roleCode);
    setCol_(t, row, "permissions_json", JSON.stringify(resolvedPerms));
    setCol_(t, row, "is_active", isActive);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", actor);

    var mailSent = false;
    var mailError = "";
    var inviteUrl = "";
    var inviteExpiresAt = "";
    var nextAuthStatus = isActivated ? (isActive ? "ACTIVE" : "LOCKED") : "PENDING";

    if (!isActivated) {
      var rawToken = generateAuthToken_();
      var expDate = new Date(now.getTime() + 72 * 3600 * 1000);
      inviteExpiresAt = expDate.toISOString();
      inviteUrl = buildAuthActionUrl_("INVITE", rawToken);
      setCol_(t, row, "auth_status", "PENDING");
      setCol_(t, row, "invite_token_hash", sha256Hex_(rawToken));
      setCol_(t, row, "invite_purpose", "INVITE");
      setCol_(t, row, "invite_expires_at", formatAuthExpiry_(expDate));
      nextAuthStatus = "PENDING";
    } else {
      setCol_(t, row, "auth_status", "ACTIVE");
    }

    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var selfUpdatedUser = null;
    if (auth.user && String(auth.user.user_id || "") === actualId) {
      var updUser = Object.assign({}, auth.user, {
        email: email,
        username: email,
        role_code: roleCode,
        permissions: resolvedPerms
      });
      persistSessionUser_(p._session_token || auth.user.token || "", updUser);
      selfUpdatedUser = updUser;
    }

    if (!isActivated) {
      var mailRes = sendStaffAuthEmail_({
        purpose: "INVITE",
        email: email,
        ho_ten: hoTen || maNv,
        role_code: roleCode,
        permissions_summary: permSummary,
        action_url: inviteUrl,
        expires_hours: 72
      });
      mailSent = mailRes.sent;
      mailError = mailRes.error;
    } else if (notifyPermChange) {
      var permRes = sendStaffAuthEmail_({
        purpose: "PERM_UPDATE",
        email: email,
        ho_ten: hoTen || maNv,
        role_code: roleCode,
        permissions_summary: permSummary
      });
      mailSent = permRes.sent;
      mailError = permRes.error;
    }

    writeAuditLog_(
      "nhan_vien",
      isActivated ? "UPDATE_RBAC" : "INVITE_RBAC",
      actualId,
      (isActivated ? "Cập nhật phân quyền cho " : "Cấp quyền & mời kích hoạt ") + email + " (" + roleCode + ")",
      { role_code: oldRole, email: oldEmail },
      { email: email, role_code: roleCode, is_active: isActive, auth_status: nextAuthStatus, mail_sent: mailSent }
    );

    return {
      ok: true,
      email: email,
      auth_status: nextAuthStatus,
      has_password: isActivated,
      mail_sent: mailSent,
      mail_error: mailError,
      invite_url: inviteUrl,
      invite_expires_at: inviteExpiresAt,
      self_user: selfUpdatedUser,
      message: !isActivated
        ? (mailSent ? ("Đã cấp quyền & gửi email kích hoạt tới " + email) : ("Đã lưu phân quyền (gửi email chưa thành công, bạn có thể sao chép link kích hoạt)"))
        : (notifyPermChange && mailSent ? "Đã lưu phân quyền & gửi email thông báo" : "Đã lưu phân quyền thành công")
    };
  } finally {
    lock.releaseLock();
  }
}

function apiResendStaffInvite(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "manage_rbac");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var staffId = String(p.id || "").trim();
  if (!staffId) return { error: "Thiếu ID nhân viên" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", staffId);
    if (idx < 0) idx = findRowIdx_(t, "ma_nv", staffId);
    if (idx < 0) return { error: "Không tìm thấy nhân viên" };

    var row = t.values[idx].slice();
    var email = normEmail_(row[colOf_(t, "email")]);
    if (!isValidEmail_(email)) return { error: "Nhân viên chưa có email hợp lệ" };
    var cHashR = colOf_(t, "password_hash");
    var cStR = colOf_(t, "auth_status");
    if ((cHashR >= 0 && String(row[cHashR] || "").trim()) || (cStR >= 0 && String(row[cStR] || "").trim().toUpperCase() === "ACTIVE")) {
      return { error: "Tài khoản này đã kích hoạt rồi. Hãy dùng 'Gửi link đặt lại MK' nếu nhân viên quên mật khẩu." };
    }

    var actualId = String(row[colOf_(t, "id")] || staffId);
    var hoTen = String(row[colOf_(t, "ho_ten")] || "");
    var maNv = String(row[colOf_(t, "ma_nv")] || "");
    var roleCode = String(row[colOf_(t, "role_code")] || "SALE").trim().toUpperCase();
    var perms = buildEffectivePermissions_(roleCode, row[colOf_(t, "permissions_json")]);
    var permSummary = buildPermissionsSummaryList_(roleCode, perms);

    var rawToken = generateAuthToken_();
    var now = new Date();
    var expDate = new Date(now.getTime() + 72 * 3600 * 1000);
    var inviteUrl = buildAuthActionUrl_("INVITE", rawToken);
    setCol_(t, row, "auth_status", "PENDING");
    setCol_(t, row, "invite_token_hash", sha256Hex_(rawToken));
    setCol_(t, row, "invite_purpose", "INVITE");
    setCol_(t, row, "invite_expires_at", formatAuthExpiry_(expDate));
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", auth.user.email || auth.user.username || "admin");
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var mailRes = sendStaffAuthEmail_({
      purpose: "INVITE",
      email: email,
      ho_ten: hoTen || maNv,
      role_code: roleCode,
      permissions_summary: permSummary,
      action_url: inviteUrl,
      expires_hours: 72
    });
    writeAuditLog_("nhan_vien", "RESEND_INVITE", actualId, "Gửi lại email kích hoạt tới " + email, null, { email: email, mail_sent: mailRes.sent });

    return {
      ok: true,
      email: email,
      mail_sent: mailRes.sent,
      mail_error: mailRes.error,
      invite_url: inviteUrl,
      invite_expires_at: expDate.toISOString(),
      message: mailRes.sent ? ("Đã gửi lại email kích hoạt tới " + email) : "Đã tạo link kích hoạt mới (gửi mail chưa thành công, hãy sao chép link)"
    };
  } finally {
    lock.releaseLock();
  }
}

function issuePasswordResetForRow_(t, idx, actorName) {
  var row = t.values[idx].slice();
  var email = normEmail_(row[colOf_(t, "email")]);
  if (!isValidEmail_(email)) return { error: "Tài khoản chưa có email hợp lệ" };
  var act = row[colOf_(t, "is_active")];
  if (act === false || String(act).toUpperCase() === "FALSE") {
    return { error: "Tài khoản này đang bị khóa" };
  }
  var rawToken = generateAuthToken_();
  var now = new Date();
  var expDate = new Date(now.getTime() + 2 * 3600 * 1000);
  var resetUrl = buildAuthActionUrl_("RESET", rawToken);
  setCol_(t, row, "invite_token_hash", sha256Hex_(rawToken));
  setCol_(t, row, "invite_purpose", "RESET");
  setCol_(t, row, "invite_expires_at", formatAuthExpiry_(expDate));
  setCol_(t, row, "sua_luc", now);
  setCol_(t, row, "sua_boi", actorName || "system");
  t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
  bumpVer_("DB_NHAN_VIEN");

  var mailRes = sendStaffAuthEmail_({
    purpose: "RESET",
    email: email,
    ho_ten: String(row[colOf_(t, "ho_ten")] || row[colOf_(t, "ma_nv")] || ""),
    role_code: String(row[colOf_(t, "role_code")] || "SALE"),
    action_url: resetUrl,
    expires_hours: 2
  });
  return {
    ok: true,
    id: String(row[colOf_(t, "id")] || ""),
    email: email,
    mail_sent: mailRes.sent,
    mail_error: mailRes.error,
    reset_url: resetUrl,
    invite_expires_at: expDate.toISOString()
  };
}

function apiSendStaffResetLink(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "manage_rbac");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var staffId = String(p.id || "").trim();
  if (!staffId) return { error: "Thiếu ID nhân viên" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", staffId);
    if (idx < 0) idx = findRowIdx_(t, "ma_nv", staffId);
    if (idx < 0) return { error: "Không tìm thấy nhân viên" };

    var res = issuePasswordResetForRow_(t, idx, auth.user.email || auth.user.username || "admin");
    if (res.error) return res;
    writeAuditLog_("nhan_vien", "SEND_RESET_LINK", res.id, "Gửi link đặt lại mật khẩu tới " + res.email, null, { email: res.email, mail_sent: res.mail_sent });
    res.message = res.mail_sent
      ? ("Đã gửi link đặt lại mật khẩu tới " + res.email)
      : "Đã tạo link đặt lại mật khẩu (gửi mail chưa thành công, hãy sao chép link)";
    return res;
  } finally {
    lock.releaseLock();
  }
}

function apiRequestPasswordReset(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var email = normEmail_(p.email);
  if (!isValidEmail_(email)) return { error: "Vui lòng nhập địa chỉ Email hợp lệ" };

  var rateKey = "pwreset_rl|" + sha256Hex_(email).slice(0, 16);
  var cache = getScriptCache_();
  try {
    if (cache && cache.get(rateKey)) {
      return { ok: true, message: "Nếu email tồn tại trong hệ thống, liên kết đặt lại mật khẩu đã được gửi. Vui lòng thử lại sau 60 giây." };
    }
    if (cache) cache.put(rateKey, "1", 60);
  } catch (eRl) {}

  var neutralMsg = "Nếu email tồn tại và đang hoạt động, hệ thống đã gửi liên kết đặt lại mật khẩu (hiệu lực 2 giờ).";
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: true, message: neutralMsg };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var cEmail = colOf_(t, "email");
    var cDx = colOf_(t, "da_xoa");
    var cHash = colOf_(t, "password_hash");
    var cSt = colOf_(t, "auth_status");
    var idx = -1;
    for (var i = 0; i < t.values.length; i++) {
      var dx = cDx >= 0 ? t.values[i][cDx] : false;
      if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
      if (cEmail >= 0 && normEmail_(t.values[i][cEmail]) === email) {
        idx = i;
        break;
      }
    }
    if (idx < 0) return { ok: true, message: neutralMsg };
    var hasPassReset = cHash >= 0 && !!String(t.values[idx][cHash] || "").trim();
    var isActReset = cSt >= 0 && String(t.values[idx][cSt] || "").trim().toUpperCase() === "ACTIVE";
    if (!hasPassReset && !isActReset) {
      return { ok: true, message: neutralMsg };
    }
    var res = issuePasswordResetForRow_(t, idx, "self_reset");
    if (res && res.ok) {
      writeAuditLog_("he_thong", "REQUEST_RESET", res.id, "Tự yêu cầu đặt lại mật khẩu: " + email, null, { email: email, mail_sent: res.mail_sent });
    }
    return { ok: true, message: neutralMsg };
  } finally {
    lock.releaseLock();
  }
}

function apiVerifyAuthToken(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var rawToken = String(p.token || "").trim();
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(rawToken)) {
    return { error: "Liên kết kích hoạt không hợp lệ." };
  }
  var wantHash = sha256Hex_(rawToken);
  var t = readTable_("DB_NHAN_VIEN");
  var cTok = colOf_(t, "invite_token_hash");
  var cDx = colOf_(t, "da_xoa");
  var row = null;
  for (var i = 0; i < t.values.length; i++) {
    var dx = cDx >= 0 ? t.values[i][cDx] : false;
    if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
    if (cTok >= 0 && String(t.values[i][cTok] || "").trim() === wantHash) {
      row = t.values[i];
      break;
    }
  }
  if (!row) {
    return { error: "Liên kết không hợp lệ hoặc đã được sử dụng. Vui lòng liên hệ Quản trị viên để nhận liên kết mới." };
  }
  var actV = colOf_(t, "is_active") >= 0 ? row[colOf_(t, "is_active")] : true;
  if (actV === false || String(actV).toUpperCase() === "FALSE") {
    return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
  }
  var rawExp = colOf_(t, "invite_expires_at") >= 0 ? row[colOf_(t, "invite_expires_at")] : "";
  var expMs = parseAuthExpiryMs_(rawExp);
  if (!expMs || isNaN(expMs) || expMs < Date.now()) {
    return { error: "Liên kết đã hết hạn. Vui lòng yêu cầu Quản trị viên gửi lại liên kết mới." };
  }

  var roleCode = String((colOf_(t, "role_code") >= 0 ? row[colOf_(t, "role_code")] : "") || "SALE").trim().toUpperCase();
  var purpose = String((colOf_(t, "invite_purpose") >= 0 ? row[colOf_(t, "invite_purpose")] : "") || "INVITE").trim().toUpperCase() === "RESET" ? "RESET" : "INVITE";
  var permsJson = colOf_(t, "permissions_json") >= 0 ? row[colOf_(t, "permissions_json")] : "";
  var perms = buildEffectivePermissions_(roleCode, permsJson);
  return {
    ok: true,
    purpose: purpose,
    ho_ten: String((colOf_(t, "ho_ten") >= 0 ? row[colOf_(t, "ho_ten")] : "") || ""),
    ma_nv: String((colOf_(t, "ma_nv") >= 0 ? row[colOf_(t, "ma_nv")] : "") || ""),
    email: normEmail_(colOf_(t, "email") >= 0 ? row[colOf_(t, "email")] : ""),
    role_code: roleCode,
    role_label: getRoleLabel_(roleCode),
    permissions_summary: buildPermissionsSummaryList_(roleCode, perms),
    expires_at: new Date(expMs).toISOString()
  };
}

function apiCompleteAuthToken(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var rawToken = String(p.token || "").trim();
  var password = String(p.password || "");
  var accepted = p.accepted_permissions === true || p.accepted_permissions === "true";

  if (!/^[A-Za-z0-9_-]{12,128}$/.test(rawToken)) {
    return { error: "Liên kết kích hoạt không hợp lệ." };
  }
  if (!password || password.length < 6) {
    return { error: "Mật khẩu phải có ít nhất 6 ký tự." };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var wantHash = sha256Hex_(rawToken);
    var t = readTable_("DB_NHAN_VIEN");
    var cTok = colOf_(t, "invite_token_hash");
    var cDx = colOf_(t, "da_xoa");
    var idx = -1;
    for (var i = 0; i < t.values.length; i++) {
      var dx = cDx >= 0 ? t.values[i][cDx] : false;
      if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
      if (cTok >= 0 && String(t.values[i][cTok] || "").trim() === wantHash) {
        idx = i;
        break;
      }
    }
    if (idx < 0) {
      return { error: "Liên kết không hợp lệ hoặc đã được sử dụng." };
    }

    var row = t.values[idx].slice();
    var actV = row[colOf_(t, "is_active")];
    if (actV === false || String(actV).toUpperCase() === "FALSE") {
      return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
    }
    var rawExp = colOf_(t, "invite_expires_at") >= 0 ? row[colOf_(t, "invite_expires_at")] : "";
    var expMs = parseAuthExpiryMs_(rawExp);
    if (!expMs || isNaN(expMs) || expMs < Date.now()) {
      return { error: "Liên kết đã hết hạn. Vui lòng yêu cầu Quản trị viên gửi lại liên kết mới." };
    }

    var purpose = String(row[colOf_(t, "invite_purpose")] || "INVITE").trim().toUpperCase() === "RESET" ? "RESET" : "INVITE";
    if (purpose === "INVITE" && !accepted) {
      return { error: "Vui lòng tích xác nhận chấp nhận vai trò và phạm vi phân quyền trước khi kích hoạt." };
    }

    var now = new Date();
    var email = normEmail_(row[colOf_(t, "email")]);
    var roleCode = String(row[colOf_(t, "role_code")] || "SALE").trim().toUpperCase();
    var perms = buildEffectivePermissions_(roleCode, row[colOf_(t, "permissions_json")]);
    var salt = generateSalt_();
    var hash = hashPassword_(password, salt);

    setCol_(t, row, "password_salt", salt);
    setCol_(t, row, "password_hash", hash);
    if (!String(row[colOf_(t, "username")] || "").trim() && email) {
      setCol_(t, row, "username", email);
    }
    setCol_(t, row, "auth_status", "ACTIVE");
    if (purpose === "INVITE" || !String(row[colOf_(t, "accepted_at")] || "").trim()) {
      setCol_(t, row, "accepted_at", now);
    }
    setCol_(t, row, "invite_token_hash", "");
    setCol_(t, row, "invite_purpose", "");
    setCol_(t, row, "invite_expires_at", "");
    setCol_(t, row, "last_login", now);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email || "system");
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var userObj = {
      user_id: String(row[colOf_(t, "id")] || row[colOf_(t, "ma_nv")] || email || ""),
      ma_nv: String(row[colOf_(t, "ma_nv")] || ""),
      ho_ten: String(row[colOf_(t, "ho_ten")] || email),
      email: email,
      chuc_danh: String(row[colOf_(t, "chuc_danh")] || "Nhân viên"),
      avatar_url: colOf_(t, "avatar_url") >= 0 ? String(row[colOf_(t, "avatar_url")] || "").trim() : "",
      username: String(row[colOf_(t, "username")] || email).trim().toLowerCase(),
      role_code: roleCode,
      permissions: perms
    };
    var sessAct = createSessionToken_(userObj, false);
    var token = sessAct.token;
    userObj = sessAct.user;

    writeAuditLog_(
      "nhan_vien",
      purpose === "RESET" ? "RESET_PASSWORD" : "ACTIVATE_ACCOUNT",
      userObj.user_id,
      (purpose === "RESET" ? "Đặt lại mật khẩu qua email: " : "Xác nhận quyền & kích hoạt tài khoản: ") + email,
      null,
      { email: email, role_code: roleCode, accepted_at: now.toISOString() }
    );

    return {
      ok: true,
      token: token,
      user: userObj,
      permissions_def: PERMISSION_MODULES_,
      role_presets: ROLE_PRESETS_,
      message: purpose === "RESET" ? "Đã đặt lại mật khẩu thành công!" : "Đã xác nhận quyền & kích hoạt tài khoản!"
    };
  } finally {
    lock.releaseLock();
  }
}

/* ===== ĐĂNG NHẬP BẰNG TÀI KHOẢN GOOGLE (OAUTH 2.0 + WORKSPACE, CHẶN CHẶT THEO PHÂN QUYỀN) ===== */

function getGoogleOAuthCreds_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var clientId = String(props.getProperty("GOOGLE_OAUTH_CLIENT_ID") || "").trim();
    var clientSecret = String(props.getProperty("GOOGLE_OAUTH_CLIENT_SECRET") || "").trim();
    return {
      client_id: clientId,
      client_secret: clientSecret,
      configured: !!(clientId && clientSecret)
    };
  } catch (e) {
    return { client_id: "", client_secret: "", configured: false };
  }
}

function getActiveGoogleEmailSafe_() {
  try {
    var em = normEmail_(Session.getActiveUser().getEmail());
    return isValidEmail_(em) ? em : "";
  } catch (e) {
    return "";
  }
}

function apiGetGoogleAuthConfig(p) {
  try {
    p = p || {};
    var auth = requireAdmin_(p);
    if (auth.error) return auth;
    var creds = getGoogleOAuthCreds_();
    var wsEmail = getActiveGoogleEmailSafe_();
    var baseUrl = getWebAppBaseUrl_();
    var customBase = "";
    try {
      customBase = String(PropertiesService.getScriptProperties().getProperty("WEBAPP_BASE_URL") || "").trim();
    } catch (e) {}
    return {
      ok: true,
      configured: creds.configured,
      client_id: creds.client_id,
      has_secret: !!creds.client_secret,
      redirect_uri: baseUrl,
      custom_base_url: customBase,
      workspace_available: !!wsEmail,
      workspace_email: wsEmail
    };
  } catch (err) {
    console.error("apiGetGoogleAuthConfig err:", err);
    return { error: "Không tải được cấu hình Google: " + String(err && err.message ? err.message : err) };
  }
}

function apiSaveGoogleAuthConfig(p) {
  try {
    p = p || {};
    var auth = requireAdmin_(p);
    if (auth.error) return auth;
    var props = PropertiesService.getScriptProperties();
    if (p.clear === true || p.clear === "true") {
      props.deleteProperty("GOOGLE_OAUTH_CLIENT_ID");
      props.deleteProperty("GOOGLE_OAUTH_CLIENT_SECRET");
      writeAuditLog_("he_thong", "CLEAR_GOOGLE_OAUTH", "GOOGLE_OAUTH", "Đã xóa cấu hình Google OAuth", null, null);
      return { ok: true, configured: false, message: "Đã xóa cấu hình đăng nhập Google OAuth" };
    }
    var clientId = String(p.client_id || "").trim();
    var clientSecret = String(p.client_secret || "").trim();
    var customBase = String(p.webapp_base_url || "").trim();
    if (!clientId) return { error: "Vui lòng nhập Google OAuth Client ID" };
    if (customBase && !/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/i.test(customBase)) {
      return { error: "Web App Base URL phải có dạng https://script.google.com/macros/s/.../exec" };
    }
    var existingSecret = String(props.getProperty("GOOGLE_OAUTH_CLIENT_SECRET") || "").trim();
    if (!clientSecret && !existingSecret) {
      return { error: "Vui lòng nhập Google OAuth Client Secret" };
    }
    props.setProperty("GOOGLE_OAUTH_CLIENT_ID", clientId);
    if (clientSecret) props.setProperty("GOOGLE_OAUTH_CLIENT_SECRET", clientSecret);
    if (customBase) props.setProperty("WEBAPP_BASE_URL", customBase.split("?")[0].split("#")[0]);
    else if (p.webapp_base_url !== undefined) props.deleteProperty("WEBAPP_BASE_URL");
    writeAuditLog_("he_thong", "UPDATE_GOOGLE_OAUTH", "GOOGLE_OAUTH", "Cập nhật cấu hình đăng nhập Google OAuth", null, { client_id: clientId, has_secret: true });
    return {
      ok: true,
      configured: true,
      redirect_uri: getWebAppBaseUrl_(),
      message: "Đã lưu cấu hình đăng nhập bằng tài khoản Google!"
    };
  } catch (err) {
    console.error("apiSaveGoogleAuthConfig err:", err);
    return { error: "Không lưu được cấu hình Google: " + String(err && err.message ? err.message : err) };
  }
}

function buildStaffObjFromRow_(t, row) {
  var obj = {};
  for (var c = 0; c < t.head.length; c++) {
    obj[normKey_(t.head[c])] = row[c];
  }
  return obj;
}

function authenticateVerifiedGoogleEmail_(verifiedEmail, remember) {
  ensureDatabaseSchema_();
  var email = normEmail_(verifiedEmail);
  if (!isValidEmail_(email)) {
    return {
      error_code: "OAUTH_ERROR",
      error: "Không xác thực được địa chỉ email Google."
    };
  }
  var t = readTable_("DB_NHAN_VIEN");
  var cEmail = colOf_(t, "email");
  var cDx = colOf_(t, "da_xoa");
  var idx = -1;
  for (var i = 0; i < t.values.length; i++) {
    var dx = cDx >= 0 ? t.values[i][cDx] : false;
    if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
    if (cEmail >= 0 && normEmail_(t.values[i][cEmail]) === email) {
      idx = i;
      break;
    }
  }
  if (idx < 0) {
    return {
      error_code: "NOT_FOUND",
      attempted_email: email,
      error: "Email " + email + " chưa được cấp quyền truy cập Accounting Center. Vui lòng liên hệ Quản trị viên."
    };
  }

  var row = t.values[idx].slice();
  var staffObj = buildStaffObjFromRow_(t, row);
  var roleCodeRaw = String(staffObj.role_code || "").trim().toUpperCase();
  var hasPass = !!String(staffObj.password_hash || "").trim();
  var authStatusRaw = String(staffObj.auth_status || "").trim().toUpperCase();
  var hasInvite = !!String(staffObj.invite_token_hash || "").trim();

  // Chỉ cho phép email đã được phân quyền (có role_code / đã kích hoạt / đang chờ kích hoạt)
  if (!roleCodeRaw && !hasPass && authStatusRaw !== "ACTIVE" && authStatusRaw !== "PENDING" && !hasInvite) {
    return {
      error_code: "NO_RBAC",
      attempted_email: email,
      error: "Email " + email + " chưa được phân quyền trong hệ thống. Vui lòng liên hệ Quản trị viên."
    };
  }
  if (staffObj.is_active === false || String(staffObj.is_active).toUpperCase() === "FALSE") {
    return {
      error_code: "LOCKED",
      attempted_email: email,
      error: "Tài khoản " + email + " đang bị khóa. Vui lòng liên hệ Quản trị viên."
    };
  }
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  if (computeStaffStatus_(staffObj, todayIso) === "NGHI_VIEC") {
    return {
      error_code: "RESIGNED",
      attempted_email: email,
      error: "Nhân viên sử dụng email " + email + " đã nghỉ việc nên không thể đăng nhập."
    };
  }

  var roleCode = roleCodeRaw || "SALE";
  var perms = buildEffectivePermissions_(roleCode, staffObj.permissions_json);
  var isActivated = hasPass || authStatusRaw === "ACTIVE";

  // Nếu nhân viên đang ở trạng thái PENDING (được phân quyền nhưng chưa xác nhận quyền), yêu cầu xác nhận quyền trước khi vào
  if (!isActivated) {
    var gAccToken = generateAuthToken_().slice(0, 40);
    getScriptCache_().put(
      "gacc|" + gAccToken,
      JSON.stringify({
        staff_id: String(staffObj.id || ""),
        ma_nv: String(staffObj.ma_nv || ""),
        email: email,
        remember: !!remember
      }),
      600
    );
    return {
      ok: true,
      needs_accept: true,
      purpose: "GOOGLE_ACCEPT",
      google_accept_token: gAccToken,
      ho_ten: String(staffObj.ho_ten || ""),
      ma_nv: String(staffObj.ma_nv || ""),
      email: email,
      role_code: roleCode,
      role_label: getRoleLabel_(roleCode),
      permissions_summary: buildPermissionsSummaryList_(roleCode, perms),
      remember: !!remember
    };
  }

  var resolvedUser = String(staffObj.username || email).trim().toLowerCase();
  var userObj = {
    user_id: String(staffObj.id || staffObj.ma_nv || email || resolvedUser || ""),
    ma_nv: String(staffObj.ma_nv || ""),
    ho_ten: String(staffObj.ho_ten || email),
    email: email,
    chuc_danh: String(staffObj.chuc_danh || "Nhân viên"),
    avatar_url: String(staffObj.avatar_url || "").trim(),
    username: resolvedUser,
    role_code: roleCode,
    permissions: perms
  };

  var sessGoogle = createSessionToken_(userObj, !!remember);
  var token = sessGoogle.token;
  userObj = sessGoogle.user;

  try {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) {
      try {
        var t2 = readTable_("DB_NHAN_VIEN");
        var idx2 = findRowIdx_(t2, "id", staffObj.id);
        if (idx2 < 0) idx2 = idx;
        if (idx2 >= 0 && idx2 < t2.values.length) {
          var row2 = t2.values[idx2].slice();
          setCol_(t2, row2, "last_login", new Date());
          t2.sh.getRange(idx2 + 2, 1, 1, t2.head.length).setValues([row2]);
          bumpVer_("DB_NHAN_VIEN");
        }
      } finally {
        lock.releaseLock();
      }
    }
  } catch (eLoginTs) {}

  writeAuditLog_("he_thong", "LOGIN_GOOGLE", userObj.user_id, "Đăng nhập bằng Google: " + email, null, { role_code: roleCode });

  return {
    ok: true,
    token: token,
    remember: !!remember,
    user: userObj,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_
  };
}

function apiGetGoogleLoginUrl(p) {
  p = p || {};
  ensureDatabaseSchema_();
  if (!hasAnyConfiguredAccount_()) {
    return { error: "Hệ thống chưa khởi tạo tài khoản Quản trị viên đầu tiên." };
  }
  var remember = p.remember === true || p.remember === "true";
  var creds = getGoogleOAuthCreds_();
  if (creds.configured) {
    var redirectUri = getWebAppBaseUrl_();
    if (!redirectUri) {
      return { error: "Không xác định được URL Web App (/exec) để cấu hình chuyển hướng Google OAuth." };
    }
    var state = "gauth_" + generateAuthToken_().slice(0, 32);
    getScriptCache_().put("gauth_st|" + state, JSON.stringify({ remember: remember, ts: Date.now() }), 600);
    var authUrl = "https://accounts.google.com/o/oauth2/v2/auth" +
      "?client_id=" + encodeURIComponent(creds.client_id) +
      "&redirect_uri=" + encodeURIComponent(redirectUri) +
      "&response_type=code" +
      "&scope=" + encodeURIComponent("openid email profile") +
      "&state=" + encodeURIComponent(state) +
      "&prompt=select_account";
    return { ok: true, mode: "oauth", auth_url: authUrl };
  }
  var wsEmail = getActiveGoogleEmailSafe_();
  if (wsEmail) {
    var wsRes = authenticateVerifiedGoogleEmail_(wsEmail, remember);
    if (wsRes.error) return wsRes;
    wsRes.mode = "workspace";
    return wsRes;
  }
  return { error: "Chưa cấu hình Google OAuth Client ID. Quản trị viên hãy đăng nhập và vào Hệ thống -> Đăng nhập Google để thiết lập (chỉ 1 lần)." };
}

function stashGoogleAuthHandoff_(payload) {
  var handoff = generateAuthToken_().slice(0, 32);
  try {
    getScriptCache_().put("gauth_res|" + handoff, JSON.stringify(payload || {}), 180);
  } catch (e) {}
  return handoff;
}

function handleGoogleOAuthCallback_(e) {
  try {
    var params = (e && e.parameter) || {};
    var state = String(params.state || "").trim();
    var cache = getScriptCache_();
    var stateRaw = state ? cache.get("gauth_st|" + state) : null;
    if (state) {
      try { cache.remove("gauth_st|" + state); } catch (eRm) {}
    }
    if (!stateRaw) {
      return stashGoogleAuthHandoff_({ error: "Phiên xác thực Google không hợp lệ hoặc đã hết hạn. Vui lòng thử đăng nhập lại." });
    }
    var stateObj = {};
    try { stateObj = JSON.parse(stateRaw) || {}; } catch (eJs) {}

    if (params.error) {
      var isCancelled = String(params.error) === "access_denied";
      var errMsg = isCancelled
        ? "Bạn đã hủy đăng nhập bằng tài khoản Google."
        : ("Google từ chối đăng nhập (" + String(params.error) + ").");
      return stashGoogleAuthHandoff_({
        error_code: isCancelled ? "CANCELLED" : "OAUTH_ERROR",
        error: errMsg
      });
    }
    var code = String(params.code || "").trim();
    if (!code) {
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Thiếu mã xác thực từ Google. Vui lòng thử lại." });
    }
    var creds = getGoogleOAuthCreds_();
    if (!creds.configured) {
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Hệ thống chưa cấu hình Google OAuth Client ID/Secret." });
    }
    var redirectUri = getWebAppBaseUrl_();
    var tokResp = UrlFetchApp.fetch("https://oauth2.googleapis.com/token", {
      method: "post",
      contentType: "application/x-www-form-urlencoded",
      payload: {
        code: code,
        client_id: creds.client_id,
        client_secret: creds.client_secret,
        redirect_uri: redirectUri,
        grant_type: "authorization_code"
      },
      muteHttpExceptions: true
    });
    var tokCode = tokResp.getResponseCode();
    var tokJson = {};
    try { tokJson = JSON.parse(tokResp.getContentText() || "{}"); } catch (eT) {}
    if (tokCode < 200 || tokCode >= 300 || !tokJson.access_token) {
      var tokErr = tokJson.error_description || tokJson.error || ("HTTP " + tokCode);
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Không đổi được mã xác thực Google (" + tokErr + "). Kiểm tra lại Client Secret & Redirect URI." });
    }

    var uiResp = UrlFetchApp.fetch("https://openidconnect.googleapis.com/v1/userinfo", {
      method: "get",
      headers: { Authorization: "Bearer " + tokJson.access_token },
      muteHttpExceptions: true
    });
    var uiCode = uiResp.getResponseCode();
    var uiJson = {};
    try { uiJson = JSON.parse(uiResp.getContentText() || "{}"); } catch (eU) {}
    if (uiCode < 200 || uiCode >= 300 || !uiJson.email) {
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Không lấy được thông tin email từ Google." });
    }
    if (uiJson.email_verified === false || String(uiJson.email_verified).toLowerCase() === "false") {
      return stashGoogleAuthHandoff_({
        error_code: "EMAIL_UNVERIFIED",
        attempted_email: normEmail_(uiJson.email),
        error: "Email Google của bạn chưa được xác minh."
      });
    }

    var authRes = authenticateVerifiedGoogleEmail_(uiJson.email, !!stateObj.remember);
    return stashGoogleAuthHandoff_(authRes);
  } catch (err) {
    console.error("handleGoogleOAuthCallback_ err:", err);
    return stashGoogleAuthHandoff_({ error: "Lỗi xử lý đăng nhập Google: " + String(err && err.message ? err.message : err) });
  }
}

function apiConsumeGoogleAuth(p) {
  p = p || {};
  var code = String(p.code || "").trim();
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(code)) {
    return { error: "Mã xác thực Google không hợp lệ." };
  }
  var cache = getScriptCache_();
  var raw = cache.get("gauth_res|" + code);
  try { cache.remove("gauth_res|" + code); } catch (e) {}
  if (!raw) {
    return { error: "Phiên đăng nhập Google đã hết hạn. Vui lòng thử lại." };
  }
  try {
    var parsed = JSON.parse(raw);
    if (parsed && parsed.ok && parsed.token && parsed.user) {
      persistSessionUser_(parsed.token, parsed.user);
    }
    return parsed;
  } catch (eP) {
    return { error: "Không đọc được kết quả đăng nhập Google." };
  }
}

function apiCompleteGoogleAccept(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var rawToken = String(p.token || "").trim();
  var accepted = p.accepted_permissions === true || p.accepted_permissions === "true";
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(rawToken)) {
    return { error: "Phiên xác nhận quyền không hợp lệ hoặc đã hết hạn." };
  }
  if (!accepted) {
    return { error: "Vui lòng tích xác nhận chấp nhận vai trò và phạm vi phân quyền trước khi vào hệ thống." };
  }
  var cache = getScriptCache_();
  var accRaw = cache.get("gacc|" + rawToken);
  if (!accRaw) {
    return { error: "Phiên xác nhận quyền đã hết hạn. Vui lòng bấm 'Đăng nhập bằng tài khoản Google' lại." };
  }
  var accObj = {};
  try { accObj = JSON.parse(accRaw) || {}; } catch (eJs) {}
  var email = normEmail_(accObj.email);
  if (!isValidEmail_(email)) {
    return { error: "Không xác định được email xác nhận." };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var cEmail = colOf_(t, "email");
    var cDx = colOf_(t, "da_xoa");
    var idx = -1;
    for (var i = 0; i < t.values.length; i++) {
      var dx = cDx >= 0 ? t.values[i][cDx] : false;
      if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
      if (cEmail >= 0 && normEmail_(t.values[i][cEmail]) === email) {
        idx = i;
        break;
      }
    }
    if (idx < 0) return { error: "Không tìm thấy tài khoản nhân viên." };

    var row = t.values[idx].slice();
    var actV = row[colOf_(t, "is_active")];
    if (actV === false || String(actV).toUpperCase() === "FALSE") {
      return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
    }
    var staffObj = buildStaffObjFromRow_(t, row);
    var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
    if (computeStaffStatus_(staffObj, todayIso) === "NGHI_VIEC") {
      return { error: "Nhân viên này đã nghỉ việc nên không thể đăng nhập." };
    }

    var now = new Date();
    var roleCode = String(row[colOf_(t, "role_code")] || "SALE").trim().toUpperCase();
    var perms = buildEffectivePermissions_(roleCode, row[colOf_(t, "permissions_json")]);
    if (!String(row[colOf_(t, "username")] || "").trim()) {
      setCol_(t, row, "username", email);
    }
    setCol_(t, row, "auth_status", "ACTIVE");
    if (!String(row[colOf_(t, "accepted_at")] || "").trim()) {
      setCol_(t, row, "accepted_at", now);
    }
    setCol_(t, row, "invite_token_hash", "");
    setCol_(t, row, "invite_purpose", "");
    setCol_(t, row, "invite_expires_at", "");
    setCol_(t, row, "last_login", now);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    try { cache.remove("gacc|" + rawToken); } catch (eRm) {}

    var userObj = {
      user_id: String(row[colOf_(t, "id")] || row[colOf_(t, "ma_nv")] || email || ""),
      ma_nv: String(row[colOf_(t, "ma_nv")] || ""),
      ho_ten: String(row[colOf_(t, "ho_ten")] || email),
      email: email,
      chuc_danh: String(row[colOf_(t, "chuc_danh")] || "Nhân viên"),
      avatar_url: colOf_(t, "avatar_url") >= 0 ? String(row[colOf_(t, "avatar_url")] || "").trim() : "",
      username: String(row[colOf_(t, "username")] || email).trim().toLowerCase(),
      role_code: roleCode,
      permissions: perms
    };
    var remember = !!accObj.remember;
    var sessGAcc = createSessionToken_(userObj, remember);
    var token = sessGAcc.token;
    userObj = sessGAcc.user;

    writeAuditLog_("nhan_vien", "ACTIVATE_GOOGLE", userObj.user_id, "Xác nhận quyền & kích hoạt bằng Google: " + email, null, { email: email, role_code: roleCode, accepted_at: now.toISOString() });

    return {
      ok: true,
      token: token,
      remember: remember,
      user: userObj,
      permissions_def: PERMISSION_MODULES_,
      role_presets: ROLE_PRESETS_,
      message: "Đã xác nhận phân quyền & đăng nhập bằng Google!"
    };
  } finally {
    lock.releaseLock();
  }
}

/** Gom dữ liệu khởi tạo (session + company profile + options) trong 1 lần gọi. */
function getDbVersionsMap_() {
  var names = [
    "DB_GIAO_DICH", "DB_KHACH_HANG", "DB_NHAN_VIEN", "DB_CHI_PHI",
    "DB_TAI_KHOAN", "DB_NHOM_KH", "DB_DANH_MUC_CHI_PHI",
    "DB_TAI_KHOAN_KH", "DB_PHI_DV", "DB_HOA_HONG", "DB_PHAN_CONG",
    "DB_THONG_BAO", "DB_THONG_BAO_STATE"
  ];
  var keys = names.map(function (n) { return "ver|" + n; });
  var cache = getScriptCache_();
  var fetched = {};
  try { fetched = cache.getAll(keys) || {}; } catch (e) {}
  var out = {};
  names.forEach(function (n, idx) {
    var v = fetched[keys[idx]];
    if (!v) v = cacheVer_(n);
    out[n] = String(v);
  });
  return out;
}

function apiGetDbVersions(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  return { ok: true, versions: getDbVersionsMap_() };
}

function apiBootstrap(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var tok = String((params && params._session_token) || auth.user.token || "").trim();
  var freshUser = refreshSessionUserFromSheet_(auth.user, tok);
  var cpRes = apiGetCompanyProfile(params);
  var opts = apiGetOptions(params);
  return {
    ok: true,
    user: freshUser,
    company_profile: cpRes && cpRes.data ? cpRes.data : null,
    options: opts && !opts.error ? opts : null,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_,
    versions: getDbVersionsMap_()
  };
}

/* ===== HỒ SƠ CÁ NHÂN & AVATAR (THIẾT LẬP TÀI KHOẢN) ===== */

function getAvatarFolder_() {
  var parentFolderId = "1G4_ZkiJv2YBTcXOw7GVQdzCeVnsHvHOq";
  var folderName = "AccountingCenter_Avatar";
  var parentFolder;
  try {
    parentFolder = DriveApp.getFolderById(parentFolderId);
  } catch (eParent) {
    parentFolder = DriveApp.getRootFolder();
  }
  var subFolders = parentFolder.getFoldersByName(folderName);
  return subFolders.hasNext() ? subFolders.next() : parentFolder.createFolder(folderName);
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

function apiUploadStaffAvatar(payload) {
  payload = payload || {};
  var auth = requireAuth_(payload);
  if (auth.error) return auth;

  var reqStaffId = String(payload.staff_id || "").trim();
  var isSelf = !reqStaffId ||
    reqStaffId === String(auth.user.user_id || "").trim() ||
    reqStaffId === String(auth.user.ma_nv || "").trim();
  if (!isSelf && !hasPerm_(auth.user, "nhan_vien", "edit")) {
    return { error: "Bạn không có quyền cập nhật ảnh đại diện của nhân viên khác.", forbidden: true };
  }

  var base64Data = String(payload.base64 || "");
  if (!base64Data) return { error: "Không có dữ liệu ảnh đại diện" };
  var mimeType = String(payload.mimeType || "image/jpeg").trim();
  if (["image/jpeg", "image/png", "image/webp", "image/gif"].indexOf(mimeType) < 0) {
    mimeType = "image/jpeg";
  }

  try {
    var rawBase64 = base64Data.indexOf(",") >= 0 ? base64Data.split(",")[1] : base64Data;
    var decoded = Utilities.base64Decode(rawBase64);
    if (decoded.length > 2 * 1024 * 1024) {
      return { error: "Ảnh đại diện quá lớn (tối đa 2MB sau nén)." };
    }
    var targetCode = (isSelf ? (auth.user.ma_nv || auth.user.user_id) : reqStaffId).replace(/[^A-Za-z0-9_-]/g, "") || "NV";
    var ext = mimeType === "image/png" ? "png" : (mimeType === "image/webp" ? "webp" : "jpg");
    var fileName = "AVATAR_" + targetCode + "_" + Utilities.formatDate(new Date(), TZ_, "yyyyMMdd_HHmmss") + "." + ext;
    var folder = getAvatarFolder_();
    var blob = Utilities.newBlob(decoded, mimeType, fileName);
    var file = folder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (eShare) {}
    var fileId = file.getId();
    var thumbUrl = "https://drive.google.com/thumbnail?id=" + fileId + "&sz=w256";

    var updatedUser = null;
    if (payload.save_to_profile) {
      var lock = LockService.getScriptLock();
      if (lock.tryLock(15000)) {
        try {
          var t = readTable_("DB_NHAN_VIEN");
          var lookupKey = isSelf ? auth.user.user_id : reqStaffId;
          var idx = findRowIdx_(t, "id", lookupKey);
          if (idx < 0) idx = findRowIdx_(t, "ma_nv", lookupKey);
          if (idx >= 0) {
            var row = t.values[idx].slice();
            setCol_(t, row, "avatar_url", thumbUrl);
            setCol_(t, row, "sua_luc", new Date());
            setCol_(t, row, "sua_boi", auth.user.username);
            t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
            bumpVer_("DB_NHAN_VIEN");
            var rowId = String(row[colOf_(t, "id")] || lookupKey);
            writeAuditLog_("nhan_vien", "UPDATE_AVATAR", rowId, "Cập nhật ảnh đại diện", null, { avatar_url: thumbUrl });
            if (isSelf) {
              updatedUser = Object.assign({}, auth.user, { avatar_url: thumbUrl });
              persistSessionUser_(payload._session_token || auth.user.token || "", updatedUser);
            }
          }
        } finally {
          lock.releaseLock();
        }
      }
    }

    return {
      ok: true,
      id: fileId,
      url: thumbUrl,
      viewUrl: file.getUrl(),
      user: updatedUser
    };
  } catch (err) {
    return { error: "Lỗi upload ảnh đại diện: " + err.message };
  }
}

function apiGetMyProfile(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;

  ensureDatabaseSchema_();
  var myUserId = String(auth.user.user_id || "").trim();
  var myMaNv = String(auth.user.ma_nv || "").trim();
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  var curMonth = todayIso.slice(0, 7);

  var staffList = getSheetObjects_("DB_NHAN_VIEN") || [];
  var found = null;
  for (var i = 0; i < staffList.length; i++) {
    var sId = String(staffList[i].id || "").trim();
    var sMa = String(staffList[i].ma_nv || "").trim();
    if ((myUserId && sId === myUserId) || (!myUserId && myMaNv && sMa === myMaNv)) {
      found = staffList[i];
      break;
    }
  }
  if (!found) return { error: "Không tìm thấy hồ sơ nhân viên tương ứng với tài khoản đang đăng nhập." };

  var nvId = String(found.id || "").trim();
  var maNv = String(found.ma_nv || "").trim();
  var emailNorm = String(found.email || "").trim().toLowerCase();
  var username = emailNorm || String(found.username || auth.user.username || "").trim().toLowerCase();
  var roleCode = String(found.role_code || auth.user.role_code || "SALE").trim().toUpperCase();
  var perms = buildEffectivePermissions_(roleCode, found.permissions_json);
  var rolePreset = ROLE_PRESETS_[roleCode];

  var profile = {
    id: nvId,
    ma_nv: maNv,
    ho_ten: String(found.ho_ten || ""),
    avatar_url: String(found.avatar_url || "").trim(),
    email: String(found.email || ""),
    sdt: String(found.sdt || ""),
    gioi_tinh: String(found.gioi_tinh || ""),
    ngay_sinh: parseToIsoDate_(found.ngay_sinh),
    so_cccd: String(found.so_cccd || ""),
    ngay_cap_cccd: parseToIsoDate_(found.ngay_cap_cccd),
    noi_cap_cccd: String(found.noi_cap_cccd || ""),
    dia_chi: String(found.dia_chi || ""),
    bank_code: String(found.bank_code || ""),
    bank_short_name: String(found.bank_short_name || ""),
    bank_bin: String(found.bank_bin || ""),
    bank_logo: String(found.bank_logo || ""),
    so_tk_nh: String(found.so_tk_nh || ""),
    chu_tk_nh: String(found.chu_tk_nh || ""),
    chuc_danh: String(found.chuc_danh || ""),
    ngay_vao_lam: parseToIsoDate_(found.ngay_vao_lam),
    ngay_nghi: parseToIsoDate_(found.ngay_nghi),
    trang_thai: computeStaffStatus_(found, todayIso),
    ghi_chu: String(found.ghi_chu || ""),
    username: username,
    role_code: roleCode,
    role_label: rolePreset ? rolePreset.label : (roleCode === "CUSTOM" ? "Tùy chỉnh theo ma trận" : roleCode),
    is_active: !(found.is_active === false || String(found.is_active).toUpperCase() === "FALSE"),
    last_login: formatAuditTimeStr_(found.last_login),
    permissions: perms
  };

  // Làm tươi cache phiên theo dữ liệu mới nhất
  var tok = String(params._session_token || auth.user.token || "").trim();
  if (tok) {
    persistSessionUser_(tok, {
      user_id: nvId,
      ma_nv: maNv,
      ho_ten: profile.ho_ten || username,
      email: profile.email,
      chuc_danh: profile.chuc_danh || "Nhân viên",
      avatar_url: profile.avatar_url,
      username: username,
      role_code: roleCode,
      permissions: perms
    });
  }

  // 1. Khách hàng đảm nhận (DB_PHAN_CONG join DB_KHACH_HANG)
  var mapKh = {};
  (getSheetObjects_("DB_KHACH_HANG", true) || []).forEach(function (k) {
    if (k.ma_kh) mapKh[String(k.ma_kh).trim()] = k;
    if (k.id) mapKh[String(k.id).trim()] = k;
  });
  var mapVaiTro = getDanhMucMap_("VAI_TRO");
  var mapLoaiHinh = getDanhMucMap_("LOAI_HINH");
  var allPc = getSheetObjects_("DB_PHAN_CONG") || [];
  var handoverMap = buildHandoverNewMap_(allPc, todayIso);

  var customers = allPc.filter(function (pc) {
    var pcNv = String(pc.ma_nv || "").trim();
    return pcNv && ((maNv && pcNv === maNv) || (nvId && pcNv === nvId));
  }).map(function (pc) {
    var k = mapKh[String(pc.ma_kh || "").trim()] || mapKh[String(pc.kh_id || "").trim()] || {};
    var isActive = isAssignmentActive_(pc, todayIso, handoverMap);
    var loaiHinh = String(k.loai_hinh || "").trim();
    return {
      id: String(pc.id || ""),
      ma_kh: String(k.ma_kh || pc.ma_kh || ""),
      ten_kh: String(k.ten_kh || pc.ma_kh || ""),
      mst: String(k.mst || ""),
      logo_url: String(k.logo_url || "").trim(),
      loai_hinh: loaiHinh,
      loai_hinh_ten: loaiHinh ? (lookupTen_(mapLoaiHinh, loaiHinh) || loaiHinh) : "",
      ke_khai_gtgt: String(k.ke_khai_gtgt || "").trim(),
      vai_tro: String(pc.vai_tro || "").trim().toUpperCase(),
      vai_tro_ten: lookupTen_(mapVaiTro, pc.vai_tro) || String(pc.vai_tro || ""),
      tu_ngay: parseToIsoDate_(pc.tu_ngay),
      den_ngay: parseToIsoDate_(pc.den_ngay),
      ghi_chu: String(pc.ghi_chu || ""),
      bo_theo_doi: isBoTheoDoi_(k.theo_doi),
      dang_dam_nhan: isActive
    };
  });
  customers.sort(function (a, b) {
    if (a.dang_dam_nhan !== b.dang_dam_nhan) return a.dang_dam_nhan ? -1 : 1;
    return (b.tu_ngay || "").localeCompare(a.tu_ngay || "");
  });

  var activeMain = 0, activeSub = 0, activeTotal = 0;
  customers.forEach(function (c) {
    if (c.dang_dam_nhan) {
      activeTotal++;
      if (c.vai_tro === "CHINH") activeMain++;
      else activeSub++;
    }
  });

  // 2. Hoa hồng cá nhân (DB_HOA_HONG + DB_GIAO_DICH)
  var hhThang = String(params.hh_thang || "").trim();
  var hhTuNgay = String(params.hh_tu_ngay || "").trim();
  var hhDenNgay = String(params.hh_den_ngay || "").trim();

  var allComm = getCommissionRecords_(mapKh);
  var nameNorm = normalizeSearch_(profile.ho_ten);
  var nvIdUpper = nvId.toUpperCase();
  var maNvUpper = maNv.toUpperCase();

  var allMyCommissions = [];
  var monthAmount = 0, monthCount = 0;
  var totalPaidAll = 0, totalPendingAll = 0;

  allComm.forEach(function (c) {
    var matched = c.staffTokens.some(function (t) {
      var tTrim = String(t || "").trim();
      if (!tTrim) return false;
      var tUpper = tTrim.toUpperCase();
      if ((nvIdUpper && tUpper === nvIdUpper) || (maNvUpper && tUpper === maNvUpper)) return true;
      var paren = tTrim.match(/\(([^)]+)\)/);
      if (paren && paren[1]) {
        var pUpper = paren[1].trim().toUpperCase();
        if ((nvIdUpper && pUpper === nvIdUpper) || (maNvUpper && pUpper === maNvUpper)) return true;
      }
      return nameNorm && normalizeSearch_(tTrim) === nameNorm;
    });
    if (!matched) return;

    var recMonth = c.thang || (c.ngay && c.ngay.length >= 7 ? c.ngay.slice(0, 7) : "");
    var recAmt = Number(c.hoa_hong_nhan) || 0;
    if (recMonth === curMonth) {
      monthAmount += recAmt;
      monthCount++;
    }
    if (String(c.trang_thai || "").toUpperCase() === "DA_CHI_TRA") totalPaidAll += recAmt;
    else totalPendingAll += recAmt;

    allMyCommissions.push({
      id: c.id,
      ngay: c.ngay,
      thang: recMonth,
      ma_kh: c.ma_kh,
      ten_kh: c.ten_kh,
      so_hd: c.so_hd,
      noi_dung: c.noi_dung,
      so_tien: c.so_tien,
      ti_le_hoa_hong: c.ti_le_hoa_hong,
      tong_hoa_hong: c.tong_hoa_hong,
      so_nv_chia: c.so_nv_chia,
      hoa_hong_nhan: recAmt,
      trang_thai: c.trang_thai,
      ghi_chu: c.ghi_chu,
      nguon: c.nguon
    });
  });

  var filteredComm = allMyCommissions.filter(function (c) {
    var recDate = c.ngay || (c.thang ? c.thang + "-01" : "");
    if (hhThang) return c.thang === hhThang;
    if (hhTuNgay && recDate && recDate < hhTuNgay) return false;
    if (hhDenNgay && recDate && recDate > hhDenNgay) return false;
    return true;
  });
  filteredComm.sort(function (a, b) {
    return (b.ngay || b.thang || "").localeCompare(a.ngay || a.thang || "");
  });

  var filteredCollected = 0, filteredHhAmount = 0;
  filteredComm.forEach(function (c) {
    filteredCollected += Number(c.so_tien) || 0;
    filteredHhAmount += Number(c.hoa_hong_nhan) || 0;
  });

  return {
    ok: true,
    profile: profile,
    customers: customers,
    commissions: filteredComm,
    summary: {
      total_customers: customers.length,
      active_customers: activeTotal,
      active_main: activeMain,
      active_sub: activeSub,
      month_commission_amount: monthAmount,
      month_commission_count: monthCount,
      total_paid_amount: totalPaidAll,
      total_pending_amount: totalPendingAll,
      filtered_commission_count: filteredComm.length,
      filtered_collected: filteredCollected,
      filtered_commission_amount: filteredHhAmount
    }
  };
}

function apiUpdateMyProfile(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;

  var hoTen = String(params.ho_ten || "").trim();
  if (!hoTen) return { error: "Họ và tên không được để trống." };
  if (hoTen.length > 120) return { error: "Họ và tên quá dài (tối đa 120 ký tự)." };

  var sdt = String(params.sdt || "").trim();
  if (sdt && !/^[0-9+\-\s().]{6,25}$/.test(sdt)) {
    return { error: "Số điện thoại không hợp lệ." };
  }
  var email = String(params.email || "").trim();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { error: "Địa chỉ email không hợp lệ." };
  }
  var avatarUrl = String(params.avatar_url || "").trim();
  if (!isSafeHttpUrl_(avatarUrl)) {
    return { error: "Đường dẫn ảnh đại diện không hợp lệ." };
  }
  var gioiTinh = String(params.gioi_tinh || "").trim();
  var ngaySinh = params.ngay_sinh ? String(params.ngay_sinh).trim() : "";
  var soCccd = String(params.so_cccd || "").replace(/\s+/g, "").trim();
  if (soCccd && !/^\d{12}$/.test(soCccd)) {
    return { error: "Số CCCD phải gồm đúng 12 chữ số." };
  }
  var ngayCapCccd = params.ngay_cap_cccd ? String(params.ngay_cap_cccd).trim() : "";
  var noiCapCccd = String(params.noi_cap_cccd || "").trim();
  var diaChi = String(params.dia_chi || "").trim();
  var bankCode = String(params.bank_code || "").trim();
  var bankShortName = String(params.bank_short_name || "").trim();
  var bankBin = String(params.bank_bin || "").trim();
  var bankLogo = String(params.bank_logo || "").trim();
  if (bankLogo && !isSafeHttpUrl_(bankLogo)) bankLogo = "";
  var soTkNh = String(params.so_tk_nh || "").replace(/\s+/g, "").trim();
  var chuTkNh = String(params.chu_tk_nh || "").trim().toUpperCase();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", auth.user.user_id);
    if (idx < 0 && auth.user.ma_nv) idx = findRowIdx_(t, "ma_nv", auth.user.ma_nv);
    if (idx < 0) return { error: "Không tìm thấy hồ sơ tài khoản." };

    var row = t.values[idx].slice();
    var rowNum = idx + 2;

    var before = {
      ho_ten: String(row[colOf_(t, "ho_ten")] || ""),
      sdt: String(row[colOf_(t, "sdt")] || ""),
      email: String(row[colOf_(t, "email")] || ""),
      gioi_tinh: String(row[colOf_(t, "gioi_tinh")] || ""),
      ngay_sinh: parseToIsoDate_(row[colOf_(t, "ngay_sinh")]),
      so_cccd: String(row[colOf_(t, "so_cccd")] || ""),
      ngay_cap_cccd: parseToIsoDate_(row[colOf_(t, "ngay_cap_cccd")]),
      noi_cap_cccd: String(row[colOf_(t, "noi_cap_cccd")] || ""),
      dia_chi: String(row[colOf_(t, "dia_chi")] || ""),
      bank_code: String(row[colOf_(t, "bank_code")] || ""),
      so_tk_nh: String(row[colOf_(t, "so_tk_nh")] || ""),
      chu_tk_nh: String(row[colOf_(t, "chu_tk_nh")] || "")
    };

    var nsDate = ngaySinh ? parseIso_(ngaySinh) : "";
    var ncDate = ngayCapCccd ? parseIso_(ngayCapCccd) : "";
    var existingEmail = String(row[colOf_(t, "email")] || "").trim();
    email = existingEmail; // Khóa không cho nhân viên tự đổi Email đăng nhập ở Hồ sơ cá nhân
    setCol_(t, row, "ho_ten", hoTen);
    setCol_(t, row, "sdt", sdt);
    setCol_(t, row, "gioi_tinh", gioiTinh);
    setCol_(t, row, "ngay_sinh", nsDate && !isNaN(nsDate.getTime()) ? nsDate : "");
    setCol_(t, row, "so_cccd", soCccd);
    setCol_(t, row, "ngay_cap_cccd", ncDate && !isNaN(ncDate.getTime()) ? ncDate : "");
    setCol_(t, row, "noi_cap_cccd", noiCapCccd);
    setCol_(t, row, "dia_chi", diaChi);
    setCol_(t, row, "avatar_url", avatarUrl);
    setCol_(t, row, "bank_code", bankCode);
    setCol_(t, row, "bank_short_name", bankShortName);
    setCol_(t, row, "bank_bin", bankBin);
    setCol_(t, row, "bank_logo", bankLogo);
    setCol_(t, row, "so_tk_nh", soTkNh);
    setCol_(t, row, "chu_tk_nh", chuTkNh);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", auth.user.username);

    // Giữ số 0 đầu cho SĐT, CCCD, STK ngân hàng và BIN
    ["sdt", "so_cccd", "so_tk_nh", "bank_bin"].forEach(function (colName) {
      var cIdx = colOf_(t, colName);
      if (cIdx >= 0) {
        var valStr = String(row[cIdx] == null ? "" : row[cIdx]).trim();
        if (valStr.length > 0 && valStr.charAt(0) === "0") {
          try { t.sh.getRange(rowNum, cIdx + 1).setNumberFormat("@"); } catch (eFmt) {}
          row[cIdx] = "'" + valStr;
        }
      }
    });

    t.sh.getRange(rowNum, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var actualId = String(row[colOf_(t, "id")] || auth.user.user_id);
    var actualMaNv = String(row[colOf_(t, "ma_nv")] || auth.user.ma_nv);
    var updatedUser = Object.assign({}, auth.user, {
      user_id: actualId,
      ma_nv: actualMaNv,
      ho_ten: hoTen,
      email: email,
      avatar_url: avatarUrl
    });
    persistSessionUser_(params._session_token || auth.user.token || "", updatedUser);

    var after = {
      ho_ten: hoTen,
      sdt: sdt,
      email: email,
      gioi_tinh: gioiTinh,
      ngay_sinh: ngaySinh,
      so_cccd: soCccd,
      ngay_cap_cccd: ngayCapCccd,
      noi_cap_cccd: noiCapCccd,
      dia_chi: diaChi,
      bank_code: bankCode,
      so_tk_nh: soTkNh,
      chu_tk_nh: chuTkNh
    };
    writeAuditLog_("nhan_vien", "UPDATE_MY_PROFILE", actualId, "Tự cập nhật hồ sơ cá nhân (" + hoTen + ")", before, after);

    return {
      ok: true,
      message: "Đã cập nhật hồ sơ cá nhân thành công!",
      user: updatedUser,
      profile: {
        id: actualId,
        ma_nv: actualMaNv,
        ho_ten: hoTen,
        avatar_url: avatarUrl,
        email: email,
        sdt: sdt,
        gioi_tinh: gioiTinh,
        ngay_sinh: ngaySinh,
        so_cccd: soCccd,
        ngay_cap_cccd: ngayCapCccd,
        noi_cap_cccd: noiCapCccd,
        dia_chi: diaChi,
        bank_code: bankCode,
        bank_short_name: bankShortName,
        bank_bin: bankBin,
        bank_logo: bankLogo,
        so_tk_nh: soTkNh,
        chu_tk_nh: chuTkNh
      }
    };
  } finally {
    lock.releaseLock();
  }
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

/* ===== QUẢN LÝ HOA HỒNG (DB_HOA_HONG) ===== */

function apiSaveCommission(params) {
  params = params || {};
  var auth = requirePermission_(params, [["nhan_vien", "edit"], ["nhan_vien", "manage_rbac"]]);
  if (auth.error) return auth;

  var maNv = String(params.ma_nv || "").trim();
  if (!maNv) return { error: "Thiếu mã nhân viên nhận hoa hồng" };
  var tenNv = String(params.ten_nv || "").trim();
  var maKh = String(params.ma_kh || "").trim();
  var tenKh = String(params.ten_kh || "").trim();
  var ngayStr = String(params.ngay || "").trim();
  var ngayDate = ngayStr ? parseIso_(ngayStr) : new Date();
  var ky = String(params.ky || "").trim();
  if (!ky && ngayDate) {
    ky = Utilities.formatDate(ngayDate, TZ_, "yyyy-MM");
  }
  var soTienThu = Math.max(0, Number(params.so_tien_thu) || 0);
  var tiLe = Math.max(0, Number(params.ti_le_hoa_hong) || 0);
  var tienHh = Math.max(0, Number(params.tien_hoa_hong) || 0);
  if (tienHh <= 0 && soTienThu > 0 && tiLe > 0) {
    tienHh = Math.round(soTienThu * tiLe / 100);
  }
  if (tienHh <= 0) return { error: "Tiền hoa hồng phải lớn hơn 0" };

  var trangThai = String(params.trang_thai || "CHO_CHI_TRA").trim().toUpperCase();
  if (trangThai !== "DA_CHI_TRA") trangThai = "CHO_CHI_TRA";
  var ngayChiTra = trangThai === "DA_CHI_TRA"
    ? (params.ngay_chi_tra ? parseIso_(params.ngay_chi_tra) : new Date())
    : "";
  var ghiChu = String(params.ghi_chu || "").trim();

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_HOA_HONG");
    var actor = getCurrentActor_("");
    var now = new Date();
    var id = String(params.id || "").trim();

    if (id) {
      var idx = findRowIdx_(t, "id", id);
      if (idx < 0) return { error: "Không tìm thấy bản ghi hoa hồng: " + id };
      var row = t.values[idx].slice();
      setCol_(t, row, "ma_nv", maNv);
      setCol_(t, row, "ten_nv", tenNv);
      setCol_(t, row, "ma_kh", maKh);
      setCol_(t, row, "ten_kh", tenKh);
      setCol_(t, row, "ngay", ngayDate || "");
      setCol_(t, row, "ky", ky);
      setCol_(t, row, "so_tien_thu", soTienThu);
      setCol_(t, row, "ti_le_hoa_hong", tiLe);
      setCol_(t, row, "tien_hoa_hong", tienHh);
      setCol_(t, row, "trang_thai", trangThai);
      setCol_(t, row, "ngay_chi_tra", ngayChiTra);
      setCol_(t, row, "ghi_chu", ghiChu);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", actor);
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
      bumpVer_("DB_HOA_HONG");
      writeAuditLog_("nhan_vien", "UPDATE_COMMISSION", id, "Cập nhật hoa hồng " + maNv + " (" + tienHh + ")", null, { id: id, trang_thai: trangThai });
      return { ok: true, id: id };
    } else {
      var newId = nextId_(t, { key: "id", prefix: "HH" });
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "gd_id", "");
      setCol_(t, newRow, "ref_id", "");
      setCol_(t, newRow, "ma_nv", maNv);
      setCol_(t, newRow, "ten_nv", tenNv);
      setCol_(t, newRow, "ma_kh", maKh);
      setCol_(t, newRow, "ten_kh", tenKh);
      setCol_(t, newRow, "ngay", ngayDate || "");
      setCol_(t, newRow, "ky", ky);
      setCol_(t, newRow, "so_tien_thu", soTienThu);
      setCol_(t, newRow, "ti_le_hoa_hong", tiLe);
      setCol_(t, newRow, "tien_hoa_hong", tienHh);
      setCol_(t, newRow, "trang_thai", trangThai);
      setCol_(t, newRow, "ngay_chi_tra", ngayChiTra);
      setCol_(t, newRow, "ghi_chu", ghiChu);
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", actor);
      setCol_(t, newRow, "da_xoa", false);
      t.sh.appendRow(newRow);
      bumpVer_("DB_HOA_HONG");
      writeAuditLog_("nhan_vien", "CREATE_COMMISSION", newId, "Thêm hoa hồng thủ công cho " + maNv + " (" + tienHh + ")", null, { ma_nv: maNv, tien_hoa_hong: tienHh, trang_thai: trangThai });
      return { ok: true, id: newId };
    }
  } finally {
    lock.releaseLock();
  }
}

function apiUpdateCommissionStatus(params) {
  params = params || {};
  var auth = requirePermission_(params, [["nhan_vien", "edit"], ["nhan_vien", "manage_rbac"]]);
  if (auth.error) return auth;

  var id = String(params.id || "").trim();
  if (!id) return { error: "Thiếu mã bản ghi hoa hồng" };
  var nguon = String(params.nguon || "").trim();
  var trangThai = String(params.trang_thai || "DA_CHI_TRA").trim().toUpperCase();
  if (trangThai !== "DA_CHI_TRA") trangThai = "CHO_CHI_TRA";
  var ngayChiTra = trangThai === "DA_CHI_TRA"
    ? (params.ngay_chi_tra ? parseIso_(params.ngay_chi_tra) : new Date())
    : "";

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    ensureDatabaseSchema_();
    var t = readTable_("DB_HOA_HONG");
    var actor = getCurrentActor_("");
    var now = new Date();
    var idx = nguon === "DB_HOA_HONG" ? findRowIdx_(t, "id", id) : findRowIdx_(t, "gd_id", id);
    if (idx < 0 && nguon !== "DB_HOA_HONG") idx = findRowIdx_(t, "ref_id", id);

    if (idx >= 0) {
      var row = t.values[idx].slice();
      setCol_(t, row, "trang_thai", trangThai);
      setCol_(t, row, "ngay_chi_tra", ngayChiTra);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", actor);
      t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
      bumpVer_("DB_HOA_HONG");
      writeAuditLog_("nhan_vien", "COMMISSION_STATUS", String(row[colOf_(t, "id")] || id), "Đổi trạng thái chi trả hoa hồng -> " + trangThai, null, { trang_thai: trangThai });
      return { ok: true, id: String(row[colOf_(t, "id")] || id), trang_thai: trangThai };
    } else {
      var newId = nextId_(t, { key: "id", prefix: "HH" });
      var ngayDate = params.ngay ? parseIso_(params.ngay) : new Date();
      var ky = String(params.thang || "").trim();
      if (!ky && ngayDate) ky = Utilities.formatDate(ngayDate, TZ_, "yyyy-MM");
      var newRow = new Array(t.head.length).fill("");
      setCol_(t, newRow, "id", newId);
      setCol_(t, newRow, "gd_id", id);
      setCol_(t, newRow, "ref_id", id);
      setCol_(t, newRow, "ma_nv", String(params.ma_nv || "").trim());
      setCol_(t, newRow, "ten_nv", String(params.ten_nv || "").trim());
      setCol_(t, newRow, "ma_kh", String(params.ma_kh || "").trim());
      setCol_(t, newRow, "ten_kh", String(params.ten_kh || "").trim());
      setCol_(t, newRow, "ngay", ngayDate || "");
      setCol_(t, newRow, "ky", ky);
      setCol_(t, newRow, "so_tien_thu", Number(params.so_tien) || 0);
      setCol_(t, newRow, "ti_le_hoa_hong", Number(params.ti_le_hoa_hong) || 0);
      setCol_(t, newRow, "tien_hoa_hong", Number(params.hoa_hong_nhan) || 0);
      setCol_(t, newRow, "trang_thai", trangThai);
      setCol_(t, newRow, "ngay_chi_tra", ngayChiTra);
      setCol_(t, newRow, "ghi_chu", String(params.ghi_chu || "").trim());
      setCol_(t, newRow, "tao_luc", now);
      setCol_(t, newRow, "tao_boi", actor);
      setCol_(t, newRow, "sua_luc", now);
      setCol_(t, newRow, "sua_boi", actor);
      setCol_(t, newRow, "da_xoa", false);
      t.sh.appendRow(newRow);
      bumpVer_("DB_HOA_HONG");
      writeAuditLog_("nhan_vien", "COMMISSION_STATUS", newId, "Ghi nhận trạng thái chi trả hoa hồng từ GD " + id + " -> " + trangThai, null, { gd_id: id, trang_thai: trangThai });
      return { ok: true, id: newId, trang_thai: trangThai };
    }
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
    var stateKey = "ACC_EXP|" + String(r.id || (kh.ma_kh + "_" + nhomCode)) + "|" + expIso;

    var leadPrefix = nhomCode === "CKS" ? "Chữ ký số" : nhomTen;
    var title = leadPrefix + (ncc ? (" " + ncc) : "") + " - " + (kh.ten_kh || kh.ma_kh);
    var subParts = [];
    if (tkName) subParts.push("TK: " + tkName);
    subParts.push("Hết hạn " + expDmy);
    if (r.noi_luu_tru) subParts.push("Lưu: " + String(r.noi_luu_tru).trim());

    var tkFilterCode = (nhomCode === "CKS" || nhomCode === "THUE" || nhomCode === "HDDT" || nhomCode === "BHXH" || nhomCode === "NGAN_HANG") ? nhomCode : "ALL";
    var accSentMs = Math.min(ctx.nowMs || Date.now(), expDate.getTime() - warnDays * 86400000);
    out.push({
      id: stateKey,
      state_key: stateKey,
      category: "ACCOUNT_EXPIRY",
      sub_category: nhomCode || "OTHER",
      category_label: nhomCode === "CKS" ? "Chữ ký số" : "Tài khoản & Phần mềm",
      severity: sev,
      days_left: diff,
      due_date: expIso,
      due_label: expDmy,
      sent_at_ms: accSentMs,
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

    var nvSet = {};
    list.forEach(function (kh) {
      (kh.ma_nv_list || []).forEach(function (mn) { if (mn) nvSet[mn] = true; });
    });

    var totalCount = list.length;
    var dueIso = notifIsoDate_(w.due_date);
    var dueDmy = notifFmtDmy_(w.due_date);
    var sev = w.diff < 0 ? "OVERDUE" : (w.diff <= w.urgent_days ? "URGENT" : "UPCOMING");
    var groupStateKey = "TAX_GROUP|" + w.period_code;

    var taxSentMs = Math.min(ctx.nowMs || Date.now(), w.due_date.getTime() - notifNum_(w.warn_days, 10) * 86400000);
    out.push({
      id: groupStateKey,
      state_key: groupStateKey,
      period_code: w.period_code,
      tax_kind: w.kind,
      category: "TAX_DEADLINE",
      category_label: "Kê khai thuế",
      severity: sev,
      days_left: w.diff,
      due_date: dueIso,
      due_label: dueDmy,
      sent_at_ms: taxSentMs,
      title: w.title,
      subtitle: "Áp dụng cho " + totalCount + " khách hàng đang theo dõi - Hạn nộp " + dueDmy,
      total_count: totalCount,
      ma_nv_list: Object.keys(nvSet),
      ten_nv: "",
      action: { type: "PAGE", page: "khach-hang" }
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
    var stateKey = "CONTRACT_EXP|" + String(item.r.id || item.keyKh) + "|" + denIso;

    var ctrSentMs = Math.min(ctx.nowMs || Date.now(), item.den.getTime() - warnDays * 86400000);
    out.push({
      id: stateKey,
      state_key: stateKey,
      category: "CONTRACT_EXPIRY",
      category_label: "Hợp đồng & Biểu phí",
      severity: sev,
      days_left: diff,
      due_date: denIso,
      due_label: denDmy,
      sent_at_ms: ctrSentMs,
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
    var sev = maxAge >= urgentDays ? "OVERDUE" : "URGENT";
    var stateKey = "DEBT|" + keyKh + "|" + oldestInv.id;
    var invDateIso = notifIsoDate_(oldestInv.ngay);

    var debtSentMs = Math.min(ctx.nowMs || Date.now(), oldestInv.ngay.getTime() + warnDays * 86400000);
    out.push({
      id: stateKey,
      state_key: stateKey,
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
    if (sysRetentionDays > 0 && createdMs > 0 && (nowMs - createdMs) >= sysRetentionDays * 86400000) return;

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

    var stateKey = "EVENT|" + String(r.dedup_key || r.id || "");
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

    var evSentMs = notifDateTimeMs_(r.tao_luc) || notifDateTimeMs_(r.sua_luc) || (due ? Math.min(ctx.nowMs || Date.now(), due.getTime() - warnDays * 86400000) : (ctx.nowMs || Date.now()));
    out.push({
      id: stateKey,
      state_key: stateKey,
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
    var da = Number(a.days_left) || 0;
    var db = Number(b.days_left) || 0;
    if (da !== db) return da - db;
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
