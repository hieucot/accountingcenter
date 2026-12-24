/* ===== CORE: GENERIC TABLE CRUD ENGINE (TABLES_) ===== */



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
