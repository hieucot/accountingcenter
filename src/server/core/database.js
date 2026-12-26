/* ===== CORE: DATABASE CONNECTION, SCHEMA & MIGRATIONS ===== */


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
    if (cache && cache.get("schema_ok_v23")) return;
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

    // Đảm bảo tab DB_CONG_VIEC (Quản lý Công việc - Pha 1)
    var shCv = ss.getSheetByName("DB_CONG_VIEC");
    var cvHeaders = [
      "id", "tieu_de", "mo_ta", "loai_cv", "mau_id", "batch_id", "batch_type",
      "kh_id", "ma_kh", "ky", "tax_period_code", "ma_nv", "nv_id",
      "trang_thai", "uu_tien", "ngay_bat_dau", "han_hoan_thanh", "ngay_hoan_thanh",
      "checklist_json", "docs_in_json", "docs_done_json", "ghi_chu", "dedup_key",
      "tao_luc", "tao_boi", "tao_boi_id", "sua_luc", "sua_boi", "da_xoa"
    ];
    if (!shCv) {
      shCv = ss.insertSheet("DB_CONG_VIEC");
      shCv.getRange(1, 1, 1, cvHeaders.length).setValues([cvHeaders]);
      var cvHead = shCv.getRange(1, 1, 1, cvHeaders.length);
      cvHead.setFontWeight("bold");
      cvHead.setBackground("#f1f5f9");
      cvHead.setFontColor("#0f172a");
      shCv.setFrozenRows(1);
      try {
        shCv.getRange("J:K").setNumberFormat("@");
        shCv.getRange("P:R").setNumberFormat("@");
      } catch (eCvFmt) {}
      bumpVer_("DB_CONG_VIEC");
    } else {
      ensureSheetColumns_(ss, "DB_CONG_VIEC", cvHeaders);
    }

    // Đảm bảo tab DB_MAU_CONG_VIEC (Mẫu công việc định kỳ)
    var shMcv = ss.getSheetByName("DB_MAU_CONG_VIEC");
    var mcvHeaders = [
      "id", "ten_mau", "tieu_de_mau", "loai_cv", "chu_ky", "ap_dung_cho",
      "uu_tien_mac_dinh", "quy_tac_han", "so_ngay_han", "mo_ta_mau",
      "hoat_dong", "tao_luc", "tao_boi", "sua_luc", "sua_boi", "da_xoa"
    ];
    if (!shMcv) {
      shMcv = ss.insertSheet("DB_MAU_CONG_VIEC");
      shMcv.getRange(1, 1, 1, mcvHeaders.length).setValues([mcvHeaders]);
      var mcvHead = shMcv.getRange(1, 1, 1, mcvHeaders.length);
      mcvHead.setFontWeight("bold");
      mcvHead.setBackground("#f1f5f9");
      mcvHead.setFontColor("#0f172a");
      shMcv.setFrozenRows(1);
      var nowMcv = new Date();
      var seedMcv = [
        ["MCV-0001", "Kê khai Thuế GTGT Tháng", "Kê khai Thuế GTGT ({KY})", "KE_KHAI_THUE", "THANG", "KHACH_HANG", "HIGH", "NGAY_20_THANG_SAU", 0, "Đối chiếu hóa đơn điện tử đầu vào/ra, lập tờ khai và lưu hồ sơ sau khi nộp.", true, nowMcv, "system", nowMcv, "system", false],
        ["MCV-0002", "Kê khai Thuế GTGT & TNCN Quý", "Kê khai Thuế GTGT & TNCN ({KY})", "KE_KHAI_THUE", "QUY", "KHACH_HANG", "HIGH", "CUOI_THANG_QUY_SAU", 0, "Tổng hợp sao kê, hóa đơn và bảng lương quý để kê khai GTGT và TNCN.", true, nowMcv, "system", nowMcv, "system", false],
        ["MCV-0003", "Lập BCTC & Quyết toán Thuế Năm", "BCTC & Quyết toán ({KY})", "KE_KHAI_THUE", "NAM", "KHACH_HANG", "URGENT", "NGAY_31_03_NAM_SAU", 0, "Khóa sổ kế toán, đối chiếu công nợ, lập và nộp BCTC cùng quyết toán thuế năm.", true, nowMcv, "system", nowMcv, "system", false],
        ["MCV-0004", "Gia hạn Chữ ký số / HĐĐT", "Gia hạn Chữ ký số / HĐĐT", "GIA_HAN", "KHONG_DINH_KY", "KHACH_HANG", "URGENT", "SAU_X_NGAY", 7, "Liên hệ khách hàng gia hạn sớm, cập nhật chứng thư mới lên eTax và lưu hạn mới.", true, nowMcv, "system", nowMcv, "system", false],
        ["MCV-0005", "Báo cáo tiến độ định kỳ (Nội bộ NV)", "Báo cáo tiến độ công việc ({KY})", "NOI_BO", "THANG", "NHAN_VIEN", "MEDIUM", "SAU_X_NGAY", 3, "Tổng hợp tình trạng xử lý hồ sơ và vướng mắc của các khách hàng đang phụ trách.", true, nowMcv, "system", nowMcv, "system", false]
      ];
      shMcv.getRange(2, 1, seedMcv.length, mcvHeaders.length).setValues(seedMcv);
      bumpVer_("DB_MAU_CONG_VIEC");
    } else {
      ensureSheetColumns_(ss, "DB_MAU_CONG_VIEC", mcvHeaders);
      // Gỡ "- {TEN_KH}" khỏi 4 mẫu mặc định seed ban đầu (không đụng mẫu tùy chỉnh của người dùng)
      try {
        var mcvLastR = shMcv.getLastRow();
        var mcvLastC = shMcv.getLastColumn();
        if (mcvLastR >= 2 && mcvLastC >= 3) {
          var mcvHeadRow = shMcv.getRange(1, 1, 1, mcvLastC).getValues()[0].map(function (h) { return normKey_(h); });
          var cMId = mcvHeadRow.indexOf("id");
          var cMTd = mcvHeadRow.indexOf("tieu_de_mau");
          if (cMId >= 0 && cMTd >= 0) {
            var mcvVals = shMcv.getRange(2, 1, mcvLastR - 1, mcvLastC).getValues();
            var defaultCleanMap = {
              "MCV-0001": "Kê khai Thuế GTGT ({KY})",
              "MCV-0002": "Kê khai Thuế GTGT & TNCN ({KY})",
              "MCV-0003": "BCTC & Quyết toán ({KY})",
              "MCV-0004": "Gia hạn Chữ ký số / HĐĐT"
            };
            var mcvDirty = false;
            for (var mi = 0; mi < mcvVals.length; mi++) {
              var mid = String(mcvVals[mi][cMId] || "").trim().toUpperCase();
              var nextTd = defaultCleanMap[mid];
              if (!nextTd) continue;
              var curTd = String(mcvVals[mi][cMTd] || "").trim();
              if (/\{TEN_KH\}|\{MA_KH\}/i.test(curTd)) {
                mcvVals[mi][cMTd] = nextTd;
                mcvDirty = true;
              }
            }
            if (mcvDirty) {
              var tdColVals = mcvVals.map(function (r) { return [r[cMTd]]; });
              shMcv.getRange(2, cMTd + 1, mcvVals.length, 1).setValues(tdColVals);
              bumpVer_("DB_MAU_CONG_VIEC");
            }
          }
        }
      } catch (eMcvMig) {
        console.error("migrate default task templates err:", eMcvMig);
      }
    }

    // Tự động chuyển đổi id DB_NHAN_VIEN & dọn cột cũ DB_GIAO_DICH nếu còn tồn tại
    try {
      migrateStaffIdsAndGiaoDichColumns_(ss);
    } catch (eMig) {
      console.error("migrateStaffIdsAndGiaoDichColumns_ err:", eMig);
    }

    try { CacheService.getScriptCache().put("schema_ok_v23", "1", 21600); } catch (eC) {}
    return { ok: true, createdSheet: !shTk };
  } catch (err) {
    console.error("ensureDatabaseSchema_ error:", err);
    return { error: String(err) };
  }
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
