/* ===== MODULE: CUSTOMER DEBTS (CONG NO) ===== */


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
