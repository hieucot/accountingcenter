/* ===== MODULE: INVOICES (BIEU PHI), PAYMENTS & ADVANCES ===== */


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

/** Tự động sinh số hóa đơn kế tiếp theo ký hiệu và năm lập */
function apiGetNextInvoiceNumber(p) {
  p = p || {};
  var auth = requirePermission_(p, [["bieu_phi", "create"], ["bieu_phi", "view"]]);
  if (auth.error) return auth;
  var currentYear = new Date().getFullYear();
  var targetYear = parseInt(p.nam, 10);
  if (isNaN(targetYear) || targetYear < 2000 || targetYear > 2100) {
    var khMatch = String(p.kyHieu || "").trim().toUpperCase().match(/^AC(\d{2})$/);
    targetYear = khMatch ? (2000 + parseInt(khMatch[1], 10)) : currentYear;
  }
  var year2 = String(targetYear).slice(-2);
  var kyHieu = "AC" + year2;
  var allGd = getSheetObjects_("DB_GIAO_DICH") || [];
  var maxNum = 0;
  allGd.forEach(function (r) {
    if (r.da_xoa) return;
    // Reset theo năm: chỉ xét các giao dịch cùng năm targetYear
    var recYear = r.ngay ? new Date(r.ngay).getFullYear() : 0;
    if (recYear && recYear !== targetYear) return;
    var rKyHieu = String(r.ky_hieu || "").trim().toUpperCase();
    if (rKyHieu === kyHieu || (!rKyHieu && targetYear === currentYear)) {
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
  return { ok: true, nextNumber: nextStr, kyHieu: kyHieu, nam: targetYear };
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
      var suffix = sHd ? " (HD " + (kHieu ? kHieu + "-" : "") + sHd + ")" : "";
      var noiDung = itemDesc || (noiDungChung ? (noiDungChung + suffix) : ("Thu tiền hóa đơn " + (kHieu ? kHieu + "-" : "") + sHd));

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

function formatPaymentRow_(r, mapTk, mapNv, mapKh, mapHangMuc, mapPs) {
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
  var refTrim = String(r.ref_id || "").trim();
  var psObj = (refTrim && mapPs && mapPs[refTrim]) ? mapPs[refTrim] : null;
  var kyHieuTrim = String(r.ky_hieu || "").trim() || (psObj ? String(psObj.ky_hieu || "").trim() : "");
  var soHdRaw = String(r.so_hd || "").trim();
  var soHdTrim = (soHdRaw && soHdRaw.toUpperCase() !== "TAM_UNG")
    ? soHdRaw
    : (psObj ? String(psObj.so || psObj.so_hd || "").trim() : soHdRaw);
  var hasLinkedInv = Boolean(refTrim) || (Boolean(soHdTrim) && soHdTrim.toUpperCase() !== "TAM_UNG");
  var isAdv = !hasLinkedInv && (loaiUp === "TAM_UNG" || soHdRaw.toUpperCase() === "TAM_UNG");
  var rawHangMuc = String(r.hang_muc || "KE_TOAN").trim() || "KE_TOAN";
  var hangMucTen = resolveHangMucLabel_(mapHangMuc, rawHangMuc);

  return {
    id: String(r.id || ""),
    ngay: parseToIsoDate_(r.ngay),
    loai_gd: hasLinkedInv && loaiUp === "TAM_UNG" ? "THU" : String(r.loai_gd || ""),
    is_advance: isAdv,
    ma_kh: String(r.ma_kh || ""),
    kh_id: String(r.kh_id || ""),
    nhom_id: String(r.nhom_id || ""),
    hang_muc: rawHangMuc,
    hang_muc_ten: hangMucTen,
    ten_kh: String(khObj.ten_kh || r.ten_kh || r.ma_kh || ""),
    mst: String(khObj.mst || r.mst || ""),
    ky_hieu: kyHieuTrim,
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
  var mapPs = {};
  if (found.ref_id) {
    (getSheetObjects_("DB_PHAT_SINH") || []).forEach(function (ps) {
      if (ps && ps.id) mapPs[String(ps.id).trim()] = ps;
    });
  }
  return { ok: true, item: formatPaymentRow_(found, mapTk, mapNv, mapKh, mapHangMuc, mapPs) };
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
    payPoolCacheKey = "pay_pool_v2|" +
      cacheVer_("DB_GIAO_DICH") + "|" +
      cacheVer_("DB_PHAT_SINH") + "|" +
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
  var mapPs = {};
  (getSheetObjects_("DB_PHAT_SINH") || []).forEach(function (ps) {
    if (ps && ps.id) mapPs[String(ps.id).trim()] = ps;
  });
  var distinctKyHieuSet = {};
  var items = [];
  (getSheetObjects_("DB_GIAO_DICH") || []).forEach(function (r) {
    if (r.da_xoa) return;
    var loai = String(r.loai_gd || "").trim().toUpperCase();
    if (loai !== "THU" && loai !== "TAM_UNG") return;

    var row = formatPaymentRow_(r, mapTk, mapNv, mapKh, mapHangMuc, mapPs);
    if (row.ky_hieu) distinctKyHieuSet[row.ky_hieu] = true;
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

    var targetPs = (getSheetObjects_("DB_PHAT_SINH") || []).filter(function (ps) {
      return ps && String(ps.id || "").trim() === refId;
    })[0] || null;
    var targetKyHieu = targetPs ? String(targetPs.ky_hieu || "").trim() : "";
    var targetSoHd = targetPs ? String(targetPs.so || targetPs.so_hd || "").trim() : "";

    var email = getCurrentActor_();
    var now = new Date();
    var updated = 0;

    for (var i = 0; i < t.values.length; i++) {
      var rowId = String(t.values[i][cId] || "").trim();
      if (advanceIds.indexOf(rowId) >= 0) {
        var row = t.values[i].slice();
        row[cRef] = refId;
        setCol_(t, row, "loai_gd", "THU");
        if (targetKyHieu) setCol_(t, row, "ky_hieu", targetKyHieu);
        if (targetSoHd) setCol_(t, row, "so_hd", targetSoHd);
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
        setCol_(t, row, "noi_dung", first.noi_dung ? String(first.noi_dung).trim() : (baseDesc + (firstCode ? " (HD " + firstCode + ")" : "")));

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
          setCol_(t, newRow, "noi_dung", al.noi_dung ? String(al.noi_dung).trim() : (baseDesc + (alCode ? " (HD " + alCode + ")" : "")));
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
