/* ===== MODULE: EMPLOYEES, ASSIGNMENTS & COMMISSIONS ===== */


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
