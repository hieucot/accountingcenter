/* ===== MODULE: DASHBOARD & ANALYTICS ===== */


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
