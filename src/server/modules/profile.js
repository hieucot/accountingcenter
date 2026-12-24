/* ===== MODULE: PERSONAL PROFILE & AVATAR ===== */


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
