/* ===== MODULE: COMPANY PROFILES & BANK ACCOUNTS ===== */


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
