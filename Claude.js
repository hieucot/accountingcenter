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