const SRC = 'KHACH_HANG';
const LH = {'Công ty':'CONG_TY','Chi nhánh':'CHI_NHANH','HKD':'HKD','Đối tác':'DOI_TAC','Địa điểm kinh doanh':'DIA_DIEM_KD'};
const DV = {'Kế toán trọn gói':'KE_TOAN_TRON_GOI','Giấy phép KD':'GIAY_PHEP_KD','Giải thể':'GIAI_THE','Dịch vụ khác':'DICH_VU_KHAC'};
const TT = {'Đang hoạt động':'DANG_HOAT_DONG','Kết thúc dịch vụ':'KET_THUC','Tiềm năng':'TIEM_NANG','Chưa triển khai':'CHUA_TRIEN_KHAI','Đang triển khai':'DANG_TRIEN_KHAI','Hoàn thành dịch vụ':'HOAN_THANH','Tạm ngưng':'TAM_NGUNG','Nợ xấu':'NO_XAU','Thuế khóa':'THUE_KHOA'};
const CANH_BAO = ['NO_XAU', 'THUE_KHOA'];
const KET = ['KET_THUC', 'HOAN_THANH'];
const PERIOD = {'tháng':'THANG', 'quý':'QUY', 'năm':'NAM'};

const norm = s => String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, ' ').trim();
const pd = s => {
  if (s instanceof Date) return s;
  const m = norm(s).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(+m[3], +m[2]-1, +m[1]) : null;
};
const pad = n => ('000' + n).slice(-4);

function parseFee(text) {
  const out = [];
  norm(text).split(';').forEach(part => {
    const m = part.match(/([\d.,]+)\s*(tr|k)\s*\/\s*(tháng|quý|năm)/i);
    if (!m) return;
    const num = parseFloat(m[1].replace(/\./g, '').replace(',', '.'));
    const mult = m[2].toLowerCase() === 'tr' ? 1e6 : 1e3;
    out.push({ loai: PERIOD[m[3].toLowerCase()], tien: Math.round(num * mult), ghi: norm(part.replace(m[0], '')) });
  });
  return out;
}

function run_(dry) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = [];
  const src = ss.getSheetByName(SRC).getDataRange().getValues();
  src.shift();

  const nvMap = {};
  ss.getSheetByName('DB_NHAN_VIEN').getRange(2, 1, 200, 2).getValues()
    .forEach(r => { if (r[0] && r[1]) nvMap[norm(r[1])] = r[0]; });

  const seen = {}, kh = [], phi = [], lich = [], pc = [];
  let tmpN = 0;

  src.forEach((r, i) => {
    const orig = norm(r[1]);
    if (!orig) return;
    const rowNo = i + 2;
    let ma = orig;

    if (/CHUA$/.test(orig)) {
      tmpN++;
      ma = 'KH-TMP-' + ('000' + tmpN).slice(-3);
      log.push(['MA_TAM', orig, 'dòng ' + rowNo + ' đổi thành ' + ma]);
    } else if (seen[orig]) {
      const letter = String.fromCharCode(65 + seen[orig]);
      seen[orig]++;
      ma = orig + '-' + letter;
      log.push(['TRUNG_MA', orig, 'dòng ' + rowNo + ' đổi thành ' + ma]);
    } else {
      seen[orig] = 1;
    }

    const ten = norm(r[2]);
    const mst = norm(r[3]).replace(/\s+/g, '');
    const lhRaw = norm(r[7]), dvRaw = norm(r[6]), ttRaw = norm(r[5]);
    const lh = LH[lhRaw] || '';
    if (!lh) log.push(['LOAI_HINH', ma, lhRaw]);
    const dv = DV[dvRaw] || '';
    if (dvRaw && !dv) log.push(['LOAI_DV', ma, dvRaw]);
    const tt = TT[ttRaw] || '';
    if (!tt) log.push(['TRANG_THAI', ma, ttRaw || '(trống)']);
    const bat = pd(r[10]), ket = pd(r[11]);
    const ghi = (ma !== orig ? 'Mã gốc: ' + orig + '. ' : '') + norm(r[12]);
    kh.push({ ma, ten, mst, cha: '', lh, dv, xuat: norm(r[9]).toLowerCase() === 'có', ghi });

    const fees = parseFee(r[8]);
    if (fees.length && !bat) log.push(['PHI_THIEU_NGAY', ma, norm(r[8])]);
    else if (fees.length) fees.forEach(f => phi.push({ ma, chot: bat, loai: f.loai, tien: f.tien,
      ghi: [f.ghi, 'chưa rõ ngày chốt phí'].filter(Boolean).join('; ') }));
    else if (norm(r[8])) log.push(['PHI_KHONG_PARSE', ma, norm(r[8])]);

    const pcRaw = norm(r[4]);
    const chinh = norm(pcRaw.replace(/\([^)]*\)/g, ''));
    const sup = (pcRaw.match(/\(([^)]*)\)/) || [])[1];
    const assign = (name, vai) => {
      const clean = norm(name.replace(/\s*-\s*Hỗ trợ/i, ''));
      if (!clean) return;
      const id = nvMap[clean];
      if (!id) log.push(['PHU_TRACH_KHONG_KHOP', ma, clean]);
      else pc.push({ ma, id, vai, tu: bat, den: KET.includes(tt) ? ket : null });
    };
    if (chinh) assign(chinh, 'CHINH');
    if (sup) assign(sup, 'HO_TRO');

    if (!tt) return;
    if (!bat) { log.push(['LICH_THIEU_NGAY', ma, ttRaw]); return; }
    const main = CANH_BAO.includes(tt) ? 'DANG_HOAT_DONG' : tt;
    if (CANH_BAO.includes(tt)) {
      log.push(['CANH_BAO', ma, ttRaw + ': tạm ghi là đang hoạt động, cần xem lại']);
      lich.push({ ma, loai: 'CANH_BAO', tt, tu: bat, den: null, ghi: 'Từ tab cũ' });
    }
    if (KET.includes(main) && !ket) log.push(['KET_THUC_THIEU_NGAY', ma, ttRaw]);
    lich.push({ ma, loai: 'TRANG_THAI', tt: main, tu: bat, den: KET.includes(main) ? ket : null, ghi: '' });
  });

  kh.forEach(k => {
    if (k.lh !== 'CHI_NHANH') return;
    const base = k.mst.split('-')[0];
    const p = kh.find(x => x.mst === base && x.lh !== 'CHI_NHANH');
    if (p) k.cha = p.ma; else log.push(['CHI_NHANH_KHONG_CHA', k.ma, k.mst]);
  });

  if (!dry) {
    const copy = ss.copy('BACKUP_' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd_HHmm'));
    log.unshift(['SAO_LUU', copy.getUrl(), 'bản sao trước khi ghi']);
    clearData_(ss, ['DB_KHACH_HANG', 'DB_PHI_DV', 'DB_LICH_SU_HOAT_DONG', 'DB_PHAN_CONG']);

    const cKH = ss.getSheetByName('DB_KHACH_HANG');
    cKH.getRange(2, 3, 1000, 1).setNumberFormat('@');
    put_(cKH, kh.map(k => [k.ma, k.ten, k.mst, k.cha, k.lh, k.dv, k.xuat, k.ghi]));

    let n = 0;
    put_(ss.getSheetByName('DB_PHI_DV'), phi.map(p => ['PF-' + pad(++n), p.ma, p.chot, p.chot, p.loai, p.tien, p.ghi]));
    n = 0;
    put_(ss.getSheetByName('DB_LICH_SU_HOAT_DONG'), lich.map(l => ['LH-' + pad(++n), l.ma, l.loai, l.tt, l.tu, l.den, l.ghi]));
    n = 0;
    put_(ss.getSheetByName('DB_PHAN_CONG'), pc.map(p => ['PC-' + pad(++n), p.ma, p.id, p.vai, p.tu, p.den]));
  }
  writeLog_(ss, log);
}

function clearData_(ss, names) {
  names.forEach(nm => {
    const sh = ss.getSheetByName(nm);
    const last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
  });
}
function put_(sh, rows) { if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows); }
function writeLog_(ss, log) {
  let sh = ss.getSheetByName('DB_MIGRATION_LOG');
  if (!sh) sh = ss.insertSheet('DB_MIGRATION_LOG');
  sh.clear();
  const rows = [['loại', 'mã / giá trị', 'chi tiết'], ...log];
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange(1, 1, 1, 3).setFontWeight('bold');
}

function dryRun() { run_(true); }
function migrate() { run_(false); }

function dryRunMigrate_() {
  var SPREADSHEET_ID = "1c1vsa12i7doVj6dpihAUITcDePYttDXhJrUkVJy19MY";
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  var khSh = ss.getSheetByName("DB_KHACH_HANG");
  var khData = khSh ? khSh.getDataRange().getValues() : [];
  var khHeaders = khData[0] || [];
  var khIdCol = khHeaders.indexOf("id");
  var khMaCol = khHeaders.indexOf("ma_kh");
  var khTenCol = khHeaders.indexOf("ten_kh");
  var khMstCol = khHeaders.indexOf("mst");
  var khNhomCol = khHeaders.indexOf("nhom_id");
  var khGhiCol = khHeaders.indexOf("ghi_chu");

  var byMa = {}, byMst = {}, byOrig = {}, allKh = [];
  for (var i = 1; i < khData.length; i++) {
    var r = khData[i];
    var c = {
      id: String(r[khIdCol] >= 0 ? r[khIdCol] : r[0] || ""),
      ma: norm(r[khMaCol] >= 0 ? r[khMaCol] : r[1]),
      ten: norm(r[khTenCol] >= 0 ? r[khTenCol] : r[2]),
      mst: norm(r[khMstCol] >= 0 ? r[khMstCol] : r[3]).replace(/[\s.-]/g, ""),
      nhom_id: String(r[khNhomCol] >= 0 ? r[khNhomCol] : ""),
      ghi: norm(r[khGhiCol] >= 0 ? r[khGhiCol] : "")
    };
    allKh.push(c);
    if (c.ma) byMa[c.ma] = c;
    if (c.mst) byMst[c.mst] = c;
    var origM = c.ghi.match(/Mã gốc:\s*([^\s.]+)/);
    if (origM && origM[1]) byOrig[origM[1]] = c;
  }

  function findCustomer(ma, mst, ten) {
    var m = norm(ma);
    if (m && byMa[m]) return { cust: byMa[m], matchedBy: "ma" };
    if (m && byOrig[m]) return { cust: byOrig[m], matchedBy: "orig_code" };
    var cleanMst = norm(mst).replace(/[\s.-]/g, "");
    if (cleanMst && byMst[cleanMst]) return { cust: byMst[cleanMst], matchedBy: "mst" };
    return null;
  }

  // --- 1. DRY RUN DS_BIEU_PHI ---
  var bpSh = ss.getSheetByName("DS_BIEU_PHI");
  var bpData = bpSh ? bpSh.getDataRange().getValues() : [];
  var bpTotal = bpData.length - 1;
  var bpSuccess = 0, bpMatchedCust = 0, bpUnmatchedCust = 0;
  var bpTotalAmount = 0;
  var bpErrors = [];
  var bpSample = [];

  for (var i = 1; i < bpData.length; i++) {
    var row = bpData[i];
    var rowIdx = i + 1;
    var ngayRaw = row[0];
    var kyHieu = norm(row[1]);
    var soHd = norm(row[2]);
    var maKh = norm(row[3]);
    var tenKh = norm(row[4]);
    var mst = norm(row[5]);
    var noiDung = norm(row[6]);
    var soTienRaw = row[7];
    var linkBp = norm(row[9]);

    var amt = Number(soTienRaw) || 0;
    if (amt <= 0 && soTienRaw !== 0) {
      amt = parseFloat(String(soTienRaw).replace(/[^\d]/g, "")) || 0;
    }
    bpTotalAmount += amt;

    var custMatch = findCustomer(maKh, mst, tenKh);
    if (custMatch) {
      bpMatchedCust++;
    } else {
      bpUnmatchedCust++;
      if (bpErrors.length < 30) {
        bpErrors.push({ row: rowIdx, ma: maKh, ten: tenKh, mst: mst, amt: amt });
      }
    }

    if (bpSample.length < 5) {
      bpSample.push({
        row: rowIdx,
        ngay: ngayRaw,
        ky_hieu: kyHieu,
        so_hd: soHd,
        ma_kh: maKh,
        matched_cust: custMatch ? custMatch.cust.ma + " (" + custMatch.matchedBy + ")" : "KHONG_KHOP",
        kh_id: custMatch ? custMatch.cust.id : "",
        so_tien: amt,
        link: linkBp
      });
    }
  }

  // --- 2. DRY RUN DS_THANH_TOAN ---
  var ttSh = ss.getSheetByName("DS_THANH_TOAN");
  var ttData = ttSh ? ttSh.getDataRange().getValues() : [];
  var ttTotal = ttData.length - 1;
  var ttMatchedCust = 0, ttUnmatchedCust = 0;
  var ttTotalAmount = 0;
  var ttErrors = [];
  var ttSample = [];

  var mapHangMuc = {
    "Kế toán": "KE_TOAN",
    "GPKD": "GPKD",
    "Thu khác": "THU_KHAC",
    "Hoa hồng": "HOA_HONG"
  };

  for (var i = 1; i < ttData.length; i++) {
    var row = ttData[i];
    var rowIdx = i + 1;
    var ngayRaw = row[0];
    var kyHieu = norm(row[1]);
    var soHd = norm(row[2]);
    var maKh = norm(row[3]);
    var tenKh = norm(row[4]);
    var mst = norm(row[5]);
    var noiDung = norm(row[6]);
    var soTienRaw = row[8]; // Column 9: Tiền thanh toán
    var unc = norm(row[10]); // Column 11: UNC
    var tkNhan = norm(row[11]); // Column 12: Tài khoản nhận
    var hangMucRaw = norm(row[13]); // Column 14: Hạng mục thu
    var nguoiDamNhan = norm(row[14]); // Column 15: Người đảm nhận
    var tyLeHh = norm(row[15]);
    var tienHh = norm(row[16]);
    var hhMoiNguoi = norm(row[17]);

    var amt = Number(soTienRaw) || 0;
    if (amt <= 0 && soTienRaw !== 0) {
      amt = parseFloat(String(soTienRaw).replace(/[^\d]/g, "")) || 0;
    }
    ttTotalAmount += amt;

    var custMatch = findCustomer(maKh, mst, tenKh);
    if (custMatch) {
      ttMatchedCust++;
    } else {
      ttUnmatchedCust++;
      if (ttErrors.length < 30) {
        ttErrors.push({ row: rowIdx, ma: maKh, ten: tenKh, mst: mst, amt: amt });
      }
    }

    var hmCode = mapHangMuc[hangMucRaw] || "KE_TOAN";

    if (ttSample.length < 5) {
      ttSample.push({
        row: rowIdx,
        ngay: ngayRaw,
        ky_hieu: kyHieu,
        so_hd: soHd,
        ma_kh: maKh,
        matched_cust: custMatch ? custMatch.cust.ma + " (" + custMatch.matchedBy + ")" : "KHONG_KHOP",
        kh_id: custMatch ? custMatch.cust.id : "",
        so_tien: amt,
        hang_muc: hmCode,
        tk_nhan: tkNhan,
        unc: unc,
        nguoi_dam_nhan: nguoiDamNhan
      });
    }
  }

  return {
    customerTotal: allKh.length,
    bieuPhi: {
      totalRows: bpTotal,
      matched: bpMatchedCust,
      unmatched: bpUnmatchedCust,
      totalAmount: bpTotalAmount,
      unmatchedDetails: bpErrors,
      sample: bpSample
    },
    thanhToan: {
      totalRows: ttTotal,
      matched: ttMatchedCust,
      unmatched: ttUnmatchedCust,
      totalAmount: ttTotalAmount,
      unmatchedDetails: ttErrors,
      sample: ttSample
    }
  };
}

function executeMigration_() {
  var SPREADSHEET_ID = "1c1vsa12i7doVj6dpihAUITcDePYttDXhJrUkVJy19MY";
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var log = [];
  var now = new Date();

  // 1. Sao lưu toàn bộ Spreadsheet trước khi ghi
  var copyName = "BACKUP_MIGRATION_GD_" + Utilities.formatDate(now, "Asia/Ho_Chi_Minh", "yyyyMMdd_HHmmss");
  var copy = ss.copy(copyName);
  log.push(["SAO_LUU", copy.getUrl(), "Bản sao lưu trước khi ghi dữ liệu DB_GIAO_DICH"]);

  // 2. Tải danh mục khách hàng
  var khSh = ss.getSheetByName("DB_KHACH_HANG");
  var khData = khSh ? khSh.getDataRange().getValues() : [];
  var khHeaders = khData[0] || [];
  var khIdCol = khHeaders.indexOf("id");
  var khMaCol = khHeaders.indexOf("ma_kh");
  var khTenCol = khHeaders.indexOf("ten_kh");
  var khMstCol = khHeaders.indexOf("mst");
  var khNhomCol = khHeaders.indexOf("nhom_id");
  var khGhiCol = khHeaders.indexOf("ghi_chu");

  var byMa = {}, byMst = {}, byOrig = {};
  for (var i = 1; i < khData.length; i++) {
    var r = khData[i];
    var c = {
      id: String(khIdCol >= 0 ? r[khIdCol] : r[0] || ""),
      ma: norm(khMaCol >= 0 ? r[khMaCol] : r[1]),
      ten: norm(khTenCol >= 0 ? r[khTenCol] : r[2]),
      mst: norm(khMstCol >= 0 ? r[khMstCol] : r[3]).replace(/[\s.-]/g, ""),
      nhom_id: String(khNhomCol >= 0 ? r[khNhomCol] : ""),
      ghi: norm(khGhiCol >= 0 ? r[khGhiCol] : "")
    };
    if (c.ma) byMa[c.ma] = c;
    if (c.mst) byMst[c.mst] = c;
    var origM = c.ghi.match(/Mã gốc:\s*([^\s.]+)/);
    if (origM && origM[1]) byOrig[origM[1]] = c;
  }

  function findCustomer(ma, mst, ten) {
    var m = norm(ma);
    if (m && byMa[m]) return byMa[m];
    if (m && byOrig[m]) return byOrig[m];
    var cleanMst = norm(mst).replace(/[\s.-]/g, "");
    if (cleanMst && byMst[cleanMst]) return byMst[cleanMst];
    return null;
  }

  function parseDateVal(val) {
    if (!val) return null;
    if (val instanceof Date && !isNaN(val.getTime())) return val;
    var s = norm(val);
    var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
    var d = new Date(s);
    return isNaN(d.getTime()) ? null : d;
  }

  function parseNumVal(val) {
    if (typeof val === "number") return val;
    var s = String(val == null ? "" : val).replace(/[^\d.-]/g, "");
    return parseFloat(s) || 0;
  }

  var allRowsGD = [];
  var bpCount = 0, bpTotal = 0;
  var ttCount = 0, ttTotal = 0;

  // 3. Xử lý DS_BIEU_PHI -> DB_GIAO_DICH
  var bpSh = ss.getSheetByName("DS_BIEU_PHI");
  var bpData = bpSh ? bpSh.getDataRange().getValues() : [];
  for (var i = 1; i < bpData.length; i++) {
    var r = bpData[i];
    var ngayVal = parseDateVal(r[0]);
    var kyHieu = norm(r[1]);
    var soHd = norm(r[2]);
    var maKh = norm(r[3]);
    var tenKh = norm(r[4]);
    var mst = norm(r[5]);
    var noiDung = norm(r[6]);
    var amt = parseNumVal(r[7]);
    var linkBp = norm(r[9]);

    // Bỏ qua dòng hoàn toàn rỗng
    if (!kyHieu && !soHd && !maKh && !tenKh && amt === 0) continue;

    bpCount++;
    bpTotal += amt;
    var cust = findCustomer(maKh, mst, tenKh);
    var gdId = "GD-BP-" + ("0000" + bpCount).slice(-5);

    var note = "";
    if (!cust) {
      note = "KH gốc: " + (maKh || tenKh || "Chưa rõ");
      log.push(["BP_KH_KHONG_KHOP", maKh, "Dòng " + (i + 1) + ": " + tenKh]);
    }

    var rowGD = [
      gdId,                                           // 0: id
      ngayVal || now,                                 // 1: ngay
      "PHAT_SINH",                                    // 2: loai_gd
      cust ? cust.ma : (maKh || "KHONG_XAC_DINH"),    // 3: ma_kh
      kyHieu,                                         // 4: ky_hieu
      soHd,                                           // 5: so_hd
      noiDung || ("Biểu phí số " + kyHieu + soHd),    // 6: noi_dung
      amt,                                            // 7: so_tien
      "KE_TOAN",                                      // 8: hang_muc
      "",                                             // 9: ma_tk_nhan
      linkBp,                                         // 10: link_unc
      "",                                             // 11: nguoi_dam_nhan
      "",                                             // 12: ty_le_hh
      note,                                           // 13: ghi_chu
      "MIGRATION",                                    // 14: nguoi_nhap
      now,                                            // 15: ngay_nhap
      now,                                            // 16: tao_luc
      "MIGRATION",                                    // 17: tao_boi
      now,                                            // 18: sua_luc
      "",                                             // 19: sua_boi
      false,                                          // 20: da_xoa
      cust ? cust.id : "",                            // 21: kh_id
      cust ? cust.nhom_id : ""                        // 22: nhom_id
    ];
    allRowsGD.push(rowGD);
  }

  // 4. Xử lý DS_THANH_TOAN -> DB_GIAO_DICH
  var ttSh = ss.getSheetByName("DS_THANH_TOAN");
  var ttData = ttSh ? ttSh.getDataRange().getValues() : [];
  var mapHangMuc = {
    "Kế toán": "KE_TOAN",
    "GPKD": "GPKD",
    "Thu khác": "THU_KHAC",
    "Hoa hồng": "HOA_HONG"
  };

  var distinctTk = {};

  for (var i = 1; i < ttData.length; i++) {
    var r = ttData[i];
    var ngayVal = parseDateVal(r[0]);
    var kyHieu = norm(r[1]);
    var soHd = norm(r[2]);
    var maKh = norm(r[3]);
    var tenKh = norm(r[4]);
    var mst = norm(r[5]);
    var noiDung = norm(r[6]);
    var amt = parseNumVal(r[8]); // Column 9: Tiền thanh toán
    var unc = norm(r[10]); // Column 11: UNC
    var tkNhan = norm(r[11]); // Column 12: Tài khoản nhận
    var hangMucRaw = norm(r[13]); // Column 14: Hạng mục thu
    var nguoiDamNhan = norm(r[14]); // Column 15: Người đảm nhận
    var tyLeHh = norm(r[15]);
    var tienHh = norm(r[16]);
    var hhMoiNguoi = norm(r[17]);

    // Bỏ qua dòng hoàn toàn rỗng
    if (!kyHieu && !soHd && !maKh && !tenKh && amt === 0) continue;

    ttCount++;
    ttTotal += amt;
    if (tkNhan) distinctTk[tkNhan] = true;

    var cust = findCustomer(maKh, mst, tenKh);
    var gdId = "GD-TT-" + ("0000" + ttCount).slice(-5);

    var notes = [];
    if (!cust) {
      notes.push("KH gốc: " + (maKh || tenKh || "Chưa rõ"));
      log.push(["TT_KH_KHONG_KHOP", maKh, "Dòng " + (i + 1) + ": " + tenKh + " - " + amt.toLocaleString("vi-VN") + "đ"]);
    }
    if (tienHh) notes.push("Tiền HH: " + tienHh);
    if (hhMoiNguoi) notes.push("HH/người: " + hhMoiNguoi);

    var hmCode = mapHangMuc[hangMucRaw] || "KE_TOAN";

    var rowGD = [
      gdId,                                           // 0: id
      ngayVal || now,                                 // 1: ngay
      "THU",                                          // 2: loai_gd
      cust ? cust.ma : (maKh || "KHONG_XAC_DINH"),    // 3: ma_kh
      kyHieu,                                         // 4: ky_hieu
      soHd,                                           // 5: so_hd
      noiDung || ("Thanh toán biểu phí " + kyHieu + soHd), // 6: noi_dung
      amt,                                            // 7: so_tien
      hmCode,                                         // 8: hang_muc
      tkNhan,                                         // 9: ma_tk_nhan
      unc,                                            // 10: link_unc
      nguoiDamNhan,                                   // 11: nguoi_dam_nhan
      tyLeHh,                                         // 12: ty_le_hh
      notes.join("; "),                               // 13: ghi_chu
      "MIGRATION",                                    // 14: nguoi_nhap
      now,                                            // 15: ngay_nhap
      now,                                            // 16: tao_luc
      "MIGRATION",                                    // 17: tao_boi
      now,                                            // 18: sua_luc
      "",                                             // 19: sua_boi
      false,                                          // 20: da_xoa
      cust ? cust.id : "",                            // 21: kh_id
      cust ? cust.nhom_id : ""                        // 22: nhom_id
    ];
    allRowsGD.push(rowGD);
  }

  // 5. Ghi vào DB_GIAO_DICH
  var gdSh = ss.getSheetByName("DB_GIAO_DICH");
  if (!gdSh) {
    throw new Error("Không tìm thấy tab DB_GIAO_DICH");
  }
  var gdLast = gdSh.getLastRow();
  if (gdLast > 1) {
    gdSh.getRange(2, 1, gdLast - 1, gdSh.getLastColumn()).clearContent();
  }

  if (allRowsGD.length > 0) {
    gdSh.getRange(2, 1, allRowsGD.length, allRowsGD[0].length).setValues(allRowsGD);

    // Định dạng cột
    gdSh.getRange(2, 1, allRowsGD.length, 1).setNumberFormat("@"); // id
    gdSh.getRange(2, 2, allRowsGD.length, 1).setNumberFormat("yyyy-mm-dd"); // ngay
    gdSh.getRange(2, 4, allRowsGD.length, 3).setNumberFormat("@"); // ma_kh, ky_hieu, so_hd
    gdSh.getRange(2, 8, allRowsGD.length, 1).setNumberFormat("#,##0"); // so_tien
    gdSh.getRange(2, 22, allRowsGD.length, 2).setNumberFormat("@"); // kh_id, nhom_id
  }

  // 6. Cập nhật DB_TAI_KHOAN nếu chưa có
  var tkSh = ss.getSheetByName("DB_TAI_KHOAN");
  var tkAdded = 0;
  if (tkSh) {
    var tkHeaders = tkSh.getRange(1, 1, 1, tkSh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
    var tkColId = tkHeaders.indexOf("id");
    var tkColMa = tkHeaders.indexOf("ma_tk");
    if (tkColMa < 0) tkColMa = 0;

    var existingTk = {};
    var tkData = tkSh.getDataRange().getValues();
    var maxTkNum = 0;
    for (var i = 1; i < tkData.length; i++) {
      var m = norm(tkData[i][tkColMa]) || (tkColId >= 0 ? norm(tkData[i][tkColId]) : "");
      if (m) existingTk[m] = true;
      if (tkColId >= 0) {
        var idVal = String(tkData[i][tkColId] || "");
        var idM = idVal.match(/^TK(\d+)$/);
        if (idM) maxTkNum = Math.max(maxTkNum, parseInt(idM[1], 10));
      }
    }

    var bankCodeMap = {
      "MBBANK": "MB", "VIETCOMBANK": "VCB", "AGRIBANK": "VBA",
      "VPBANK": "VPB", "TECHCOMBANK": "TCB", "ACB": "ACB",
      "TPBANK": "TPB", "EXIMBANK": "EIB", "VIB": "VIB", "SEABANK": "SEAB"
    };

    var newTkRows = [];
    Object.keys(distinctTk).forEach(function(k) {
      if (!existingTk[k]) {
        var bankMatch = k.match(/(MBBANK|VIETCOMBANK|AGRIBANK|VPBANK|TECHCOMBANK|ACB|TPBANK|EXIMBANK|VIB|SEABANK)/i);
        var oldBank = bankMatch ? bankMatch[1].toUpperCase() : "";
        var bankCode = bankCodeMap[oldBank] || oldBank;
        var thuoc = "CA_NHAN";
        if (/^HKD/i.test(k)) thuoc = "HKD";
        else if (/^ABS/i.test(k)) thuoc = "CONG_TY";

        maxTkNum++;
        var newId = "TK" + String(maxTkNum).padStart(6, "0");
        var chuTk = bankMatch ? k.replace(bankMatch[0], "").trim() : k;

        // Định dạng theo các cột mới
        var rowObj = {
          id: newId,
          ma_tk: k,
          chu_tk: chuTk,
          so_tk: "",
          bank_code: bankCode,
          bank_name: oldBank,
          bank_short_name: bankCode,
          bank_bin: "",
          bank_logo: bankCode ? ("https://api.vietqr.io/img/" + bankCode + ".png") : "",
          thuoc: thuoc,
          trang_thai: "ACTIVE",
          ghi_chu: "Tự động trích xuất từ DS_THANH_TOAN",
          tao_luc: now,
          tao_boi: "MIGRATION",
          sua_luc: now,
          sua_boi: "",
          da_xoa: false
        };

        var rowArr = tkHeaders.map(function (colName) {
          return rowObj[colName] !== undefined ? rowObj[colName] : "";
        });

        newTkRows.push(rowArr);
        tkAdded++;
      }
    });
    if (newTkRows.length > 0) {
      tkSh.getRange(tkSh.getLastRow() + 1, 1, newTkRows.length, tkHeaders.length).setValues(newTkRows);
      bumpVer_("DB_TAI_KHOAN");
    }
  }

  // 7. Ghi nhật ký vào DB_MIGRATION_LOG
  log.push(["TONG_KET_BIEU_PHI", bpCount + " dòng", "Tổng phát sinh: " + bpTotal.toLocaleString("vi-VN") + " đ"]);
  log.push(["TONG_KET_THANH_TOAN", ttCount + " dòng", "Tổng thu tiền: " + ttTotal.toLocaleString("vi-VN") + " đ"]);
  log.push(["TONG_KET_TAI_KHOAN", tkAdded + " tài khoản mới", "Đã thêm vào DB_TAI_KHOAN"]);

  writeLog_(ss, log);
  bumpVer_("DB_GIAO_DICH");

  return {
    ok: true,
    backupUrl: copy.getUrl(),
    bieuPhiCount: bpCount,
    bieuPhiTotal: bpTotal,
    thanhToanCount: ttCount,
    thanhToanTotal: ttTotal,
    totalGiaoDich: allRowsGD.length,
    taiKhoanAdded: tkAdded,
    message: "Di chuyển dữ liệu thành công! Đã ghi " + allRowsGD.length + " giao dịch vào DB_GIAO_DICH."
  };
}


