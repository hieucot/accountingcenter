/* ===== MODULE: CUSTOMERS, GROUPS & DIGITAL ACCOUNTS ===== */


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

/**
 * Đồng bộ mã khách hàng mới sang tất cả bảng con và liên kết công ty con.
 * Đảm bảo cả hai cột: kh_id (khóa bất biến) và ma_kh (mã hiển thị) đều nhất quán.
 */
function cascadeUpdateCustomerCode_(khId, oldMaKh, newMaKh) {
  if (!oldMaKh || !newMaKh || oldMaKh === newMaKh) return;
  var ss = getSs_();
  var tables = ["DB_PHI_DV", "DB_LICH_SU_HOAT_DONG", "DB_PHAN_CONG", "DB_GIAO_DICH", "DB_TAI_KHOAN_KH", "DB_CONG_VIEC"];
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
