/* ===== CORE: AUTHENTICATION, RBAC, AUDIT HELPER & GOOGLE OAUTH ===== */


/* ==========================================================================
 * HỆ THỐNG ĐĂNG NHẬP, PHÂN QUYỀN MA TRẬN (RBAC), AUDIT LOG & ARCHIVE
 * ========================================================================== */

var _REQ_SESSION_USER_ = null;
var _BYPASS_AUTH_FOR_SELF_TEST_ = false;

var PERMISSION_MODULES_ = [
  { key: "dashboard", label: "Dashboard & Báo cáo", actions: [{ key: "view", label: "Xem" }] },
  { key: "cong_viec", label: "Quản lý Công việc", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Tạo mới" },
    { key: "edit", label: "Sửa / Cập nhật" }, { key: "delete", label: "Xóa" },
    { key: "manage", label: "Quản lý toàn CT & Hàng loạt" }
  ]},
  { key: "bieu_phi", label: "Hóa đơn & Biểu phí", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Tạo mới" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "thu_no", label: "Thu nợ & Tạm ứng", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thu tiền" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "cong_no", label: "Công nợ", actions: [{ key: "view", label: "Xem" }, { key: "export", label: "Xuất Excel" }] },
  { key: "chi_phi", label: "Quản lý Chi phí", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "khach_hang", label: "Khách hàng & Nhóm KH", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "export", label: "Xuất Excel" }
  ]},
  { key: "tai_khoan", label: "Tài khoản Ngân hàng", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }
  ]},
  { key: "nhan_vien", label: "Nhân viên & Phân quyền", actions: [
    { key: "view", label: "Xem" }, { key: "create", label: "Thêm" },
    { key: "edit", label: "Sửa" }, { key: "delete", label: "Xóa" }, { key: "manage_rbac", label: "Phân quyền" }
  ]}
];

var ROLE_PRESETS_ = {
  ADMIN: {
    label: "Quản trị viên (Admin)",
    permissions: {
      dashboard: { view: true },
      cong_viec: { view: true, create: true, edit: true, delete: true, manage: true },
      bieu_phi: { view: true, create: true, edit: true, delete: true, export: true },
      thu_no: { view: true, create: true, edit: true, delete: true, export: true },
      cong_no: { view: true, export: true },
      chi_phi: { view: true, create: true, edit: true, delete: true, export: true },
      khach_hang: { view: true, create: true, edit: true, delete: true, export: true },
      tai_khoan: { view: true, create: true, edit: true, delete: true },
      nhan_vien: { view: true, create: true, edit: true, delete: true, manage_rbac: true }
    }
  },
  KE_TOAN: {
    label: "Kế toán viên",
    permissions: {
      dashboard: { view: true },
      cong_viec: { view: true, create: true, edit: true, delete: false, manage: false },
      bieu_phi: { view: true, create: true, edit: true, delete: false, export: true },
      thu_no: { view: true, create: true, edit: true, delete: false, export: true },
      cong_no: { view: true, export: true },
      chi_phi: { view: true, create: true, edit: true, delete: false, export: true },
      khach_hang: { view: true, create: true, edit: true, delete: false, export: true },
      tai_khoan: { view: true, create: false, edit: false, delete: false },
      nhan_vien: { view: true, create: false, edit: false, delete: false, manage_rbac: false }
    }
  },
  SALE: {
    label: "Sale / CSKH",
    permissions: {
      dashboard: { view: true },
      cong_viec: { view: true, create: true, edit: true, delete: false, manage: false },
      bieu_phi: { view: true, create: true, edit: true, delete: false, export: false },
      thu_no: { view: true, create: false, edit: false, delete: false, export: false },
      cong_no: { view: true, export: false },
      chi_phi: { view: false, create: false, edit: false, delete: false, export: false },
      khach_hang: { view: true, create: true, edit: true, delete: false, export: false },
      tai_khoan: { view: false, create: false, edit: false, delete: false },
      nhan_vien: { view: false, create: false, edit: false, delete: false, manage_rbac: false }
    }
  }
};

function generateSalt_() {
  return Utilities.getUuid().replace(/-/g, "").slice(0, 16);
}

function hashPassword_(password, salt) {
  var raw = String(salt || "") + ":" + String(password || "");
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function clonePermissionsMap_(src) {
  var out = {};
  PERMISSION_MODULES_.forEach(function (mod) {
    out[mod.key] = {};
    var sMod = (src && src[mod.key]) || {};
    mod.actions.forEach(function (act) {
      out[mod.key][act.key] = sMod[act.key] === true;
    });
  });
  return out;
}

function buildEffectivePermissions_(roleCode, permJsonStr) {
  var rc = String(roleCode || "").trim().toUpperCase();
  if (rc === "ADMIN") {
    return clonePermissionsMap_(ROLE_PRESETS_.ADMIN.permissions);
  }
  var fallbackPreset = (ROLE_PRESETS_[rc] && ROLE_PRESETS_[rc].permissions) || ROLE_PRESETS_.SALE.permissions;
  if (permJsonStr) {
    try {
      var parsed = typeof permJsonStr === "string" ? JSON.parse(permJsonStr) : permJsonStr;
      if (parsed && typeof parsed === "object") {
        if (parsed.cong_viec === undefined && fallbackPreset && fallbackPreset.cong_viec) {
          parsed = Object.assign({}, parsed, { cong_viec: fallbackPreset.cong_viec });
        }
        return clonePermissionsMap_(parsed);
      }
    } catch (e) {}
  }
  return clonePermissionsMap_(fallbackPreset);
}

function normEmail_(v) {
  return String(v || "").trim().toLowerCase();
}

function isValidEmail_(v) {
  var s = normEmail_(v);
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(s);
}

function sha256Hex_(raw) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(raw || ""), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function generateAuthToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
}

function formatAuthExpiry_(dateObj) {
  var ms = (dateObj instanceof Date) ? dateObj.getTime() : Number(dateObj || 0);
  if (!ms || isNaN(ms)) return "";
  return "TS:" + String(Math.floor(ms));
}

function parseAuthExpiryMs_(val) {
  if (val === null || val === undefined || val === "") return 0;
  if (val instanceof Date) {
    var dt = val.getTime();
    return isNaN(dt) ? 0 : dt;
  }
  if (typeof val === "number") {
    return isFinite(val) && val > 1e11 ? val : 0;
  }
  var s = String(val).trim();
  if (!s) return 0;
  var mTs = s.match(/^TS:(\d{10,16})$/i);
  if (mTs) return Number(mTs[1]);
  if (/^\d{12,16}$/.test(s)) return Number(s);
  var mDmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (mDmy) {
    return new Date(Number(mDmy[3]), Number(mDmy[2]) - 1, Number(mDmy[1]), 23, 59, 59, 999).getTime();
  }
  var parsed = new Date(s).getTime();
  return isNaN(parsed) ? 0 : parsed;
}

function computeStaffAuthStatus_(n) {
  if (!n) return "";
  var act = !(n.is_active === false || String(n.is_active).toUpperCase() === "FALSE");
  var hasPass = !!String(n.password_hash || "").trim();
  var stRaw = String(n.auth_status || "").trim().toUpperCase();
  if (hasPass || stRaw === "ACTIVE") return act ? "ACTIVE" : "LOCKED";
  if (stRaw === "PENDING" || String(n.invite_token_hash || "").trim()) return "PENDING";
  return "";
}

function getRoleLabel_(roleCode) {
  var rc = String(roleCode || "").trim().toUpperCase();
  if (ROLE_PRESETS_[rc] && ROLE_PRESETS_[rc].label) return ROLE_PRESETS_[rc].label;
  if (rc === "CUSTOM") return "Tùy chỉnh theo ma trận";
  return rc || "Nhân viên";
}

function buildPermissionsSummaryList_(roleCode, permsObj) {
  var rc = String(roleCode || "").trim().toUpperCase();
  var eff = buildEffectivePermissions_(rc, permsObj);
  var out = [];
  PERMISSION_MODULES_.forEach(function (mod) {
    var mMap = eff[mod.key] || {};
    var granted = [];
    (mod.actions || []).forEach(function (act) {
      if (rc === "ADMIN" || mMap[act.key] === true) granted.push(act.label);
    });
    if (granted.length) {
      out.push({ module_key: mod.key, module_label: mod.label, actions: granted });
    }
  });
  return out;
}

function getWebAppBaseUrl_() {
  var propUrl = "";
  try {
    var rawProp = String(PropertiesService.getScriptProperties().getProperty("WEBAPP_BASE_URL") || "").trim();
    if (/^https?:\/\//i.test(rawProp)) propUrl = rawProp.split("?")[0].split("#")[0];
  } catch (e2) {}
  if (propUrl) return propUrl;
  try {
    var u = String(ScriptApp.getService().getUrl() || "").trim();
    if (/^https?:\/\//i.test(u)) {
      var clean = u.split("?")[0].split("#")[0];
      if (!/\/dev$/i.test(clean)) return clean;
    }
  } catch (e) {}
  return DEFAULT_WEBAPP_EXEC_URL_;
}

function buildAuthActionUrl_(purpose, rawToken) {
  var base = getWebAppBaseUrl_();
  if (!base || !rawToken) return "";
  var qp = purpose === "RESET" ? "reset" : "invite";
  return base + "?" + qp + "=" + encodeURIComponent(rawToken);
}

function getCompanyDisplayName_() {
  try {
    var list = getSheetObjects_("DB_THONG_TIN_DN") || [];
    var def = list.filter(function (x) {
      return x.mac_dinh === true || String(x.mac_dinh).toUpperCase() === "TRUE";
    })[0] || list[0];
    if (def && def.ten_cong_ty) return String(def.ten_cong_ty).trim();
  } catch (e) {}
  return "Accounting Center";
}

function escEmailHtml_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildStaffAuthEmailHtml_(opts) {
  opts = opts || {};
  var company = escEmailHtml_(getCompanyDisplayName_());
  var hoTen = escEmailHtml_(opts.ho_ten || "Anh/Chị");
  var email = escEmailHtml_(opts.email || "");
  var roleLabel = escEmailHtml_(getRoleLabel_(opts.role_code));
  var purpose = String(opts.purpose || "INVITE").toUpperCase();
  var actionUrl = String(opts.action_url || "");
  var expiresHours = opts.expires_hours || (purpose === "RESET" ? 2 : 72);
  var summary = Array.isArray(opts.permissions_summary) ? opts.permissions_summary : [];

  var heading = purpose === "RESET"
    ? "Yêu cầu đặt lại mật khẩu"
    : (purpose === "PERM_UPDATE" ? "Cập nhật phân quyền tài khoản" : "Lời mời kích hoạt & xác nhận phân quyền");
  var intro = purpose === "RESET"
    ? "Hệ thống vừa nhận được yêu cầu đặt lại mật khẩu cho tài khoản <strong>" + email + "</strong>."
    : (purpose === "PERM_UPDATE"
      ? "Quản trị viên vừa cập nhật phạm vi phân quyền cho tài khoản <strong>" + email + "</strong>. Quyền mới đã có hiệu lực ngay."
      : "Bạn vừa được Quản trị viên cấp quyền truy cập vào hệ thống <strong>" + company + "</strong> với email đăng nhập <strong>" + email + "</strong>.");

  var permRows = summary.map(function (s) {
    return '<tr>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e5e5e5;font-size:13px;font-weight:600;color:#171717;width:36%">' + escEmailHtml_(s.module_label) + '</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e5e5e5;font-size:13px;color:#404040">' + escEmailHtml_((s.actions || []).join(", ")) + '</td>' +
    '</tr>';
  }).join("");

  var permBlock = (purpose === "INVITE" || purpose === "PERM_UPDATE") && summary.length
    ? '<div style="margin:18px 0;border:1px solid #e5e5e5;border-radius:8px;overflow:hidden">' +
        '<div style="padding:10px 12px;background:#fafafa;border-bottom:1px solid #e5e5e5;font-size:12px;font-weight:600;color:#525252">VAI TRÒ: <span style="color:#171717">' + roleLabel + '</span></div>' +
        '<table style="width:100%;border-collapse:collapse">' + permRows + '</table>' +
      '</div>'
    : '';

  var ctaLabel = purpose === "RESET" ? "Đặt lại mật khẩu" : "Xác nhận quyền &amp; Kích hoạt tài khoản";
  var ctaBlock = actionUrl && (purpose === "INVITE" || purpose === "RESET")
    ? '<div style="margin:22px 0;text-align:center">' +
        '<a href="' + escEmailHtml_(actionUrl) + '" target="_blank" style="display:inline-block;padding:11px 22px;background:#171717;color:#fafafa;text-decoration:none;border-radius:8px;font-size:14px;font-weight:600">' + ctaLabel + '</a>' +
      '</div>' +
      '<div style="font-size:12px;color:#737373;line-height:1.5;word-break:break-all">' +
        'Liên kết có hiệu lực trong <strong>' + expiresHours + ' giờ</strong>. Nếu nút không mở được, sao chép đường dẫn sau:<br>' +
        '<a href="' + escEmailHtml_(actionUrl) + '" style="color:#171717">' + escEmailHtml_(actionUrl) + '</a>' +
      '</div>'
    : '';

  return '<div style="font-family:Inter,Arial,sans-serif;background:#f5f5f5;padding:24px 12px;color:#171717">' +
    '<div style="max-width:580px;margin:0 auto;background:#ffffff;border:1px solid #e5e5e5;border-radius:10px;overflow:hidden">' +
      '<div style="padding:18px 22px;border-bottom:1px solid #e5e5e5;background:#fafafa">' +
        '<div style="font-size:12px;font-weight:600;color:#737373;letter-spacing:0.04em;text-transform:uppercase">' + company + '</div>' +
        '<div style="font-size:18px;font-weight:700;color:#171717;margin-top:4px">' + heading + '</div>' +
      '</div>' +
      '<div style="padding:20px 22px;font-size:14px;line-height:1.6;color:#262626">' +
        '<p style="margin:0 0 12px">Xin chào <strong>' + hoTen + '</strong>,</p>' +
        '<p style="margin:0 0 12px">' + intro + '</p>' +
        permBlock +
        ctaBlock +
        (purpose === "INVITE" ? '<p style="margin:14px 0 0;font-size:12.5px;color:#525252">Khi mở liên kết, bạn sẽ xem lại bảng quyền, tích xác nhận chấp nhận và tự đặt mật khẩu đăng nhập riêng.</p>' : '') +
        (purpose === "RESET" ? '<p style="margin:14px 0 0;font-size:12.5px;color:#525252">Nếu bạn không yêu cầu đặt lại mật khẩu, hãy bỏ qua email này.</p>' : '') +
      '</div>' +
      '<div style="padding:12px 22px;border-top:1px solid #e5e5e5;background:#fafafa;font-size:11.5px;color:#737373">' +
        'Email tự động từ Accounting Center.' +
      '</div>' +
    '</div>' +
  '</div>';
}

function sendStaffAuthEmail_(opts) {
  var to = normEmail_(opts && opts.email);
  if (!isValidEmail_(to)) return { sent: false, error: "Địa chỉ email không hợp lệ" };
  var purpose = String(opts.purpose || "INVITE").toUpperCase();
  var company = getCompanyDisplayName_();
  var subject = purpose === "RESET"
    ? "[" + company + "] Đặt lại mật khẩu đăng nhập"
    : (purpose === "PERM_UPDATE"
      ? "[" + company + "] Cập nhật phân quyền tài khoản"
      : "[" + company + "] Kích hoạt tài khoản & xác nhận phân quyền");
  try {
    MailApp.sendEmail({
      to: to,
      subject: subject,
      htmlBody: buildStaffAuthEmailHtml_(opts)
    });
    return { sent: true, error: "" };
  } catch (eMail) {
    console.warn("sendStaffAuthEmail_ error:", eMail);
    return { sent: false, error: String(eMail && eMail.message ? eMail.message : eMail) };
  }
}

function hasAnyConfiguredAccount_() {
  var staff = getSheetObjects_("DB_NHAN_VIEN") || [];
  for (var i = 0; i < staff.length; i++) {
    var n = staff[i];
    var hasIdentity = !!(String(n.email || "").trim() || String(n.username || "").trim());
    var isActivated = !!String(n.password_hash || "").trim() || String(n.auth_status || "").trim().toUpperCase() === "ACTIVE";
    if (hasIdentity && isActivated) {
      var act = n.is_active;
      if (act === false || String(act).toUpperCase() === "FALSE") continue;
      return true;
    }
  }
  return false;
}

function hasPerm_(user, moduleKey, actionKey) {
  if (!user) return false;
  var isAdmin = String(user.role_code || "").toUpperCase() === "ADMIN";
  if (isAdmin) return true;
  if (moduleKey === "he_thong" || moduleKey === "thong_tin_dn") return false;
  var p = user.permissions || {};
  return !!(p[moduleKey] && p[moduleKey][actionKey] === true);
}

function requireAdmin_(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (String(auth.user.role_code || "").toUpperCase() !== "ADMIN") {
    return { error: "Chức năng này chỉ dành cho Quản trị viên (Admin).", forbidden: true };
  }
  return auth;
}

function cleanExpiredPersistentSessions_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties();
    var now = Date.now();
    for (var k in all) {
      if (!Object.prototype.hasOwnProperty.call(all, k)) continue;
      if (k.indexOf("psess|") === 0) {
        try {
          var item = JSON.parse(all[k]);
          if (!item || !item.exp || Number(item.exp) <= now) {
            props.deleteProperty(k);
          }
        } catch (eParse) {
          props.deleteProperty(k);
        }
      } else if (k.indexOf("rev|") === 0) {
        var revExp = Number(all[k] || 0);
        if (!revExp || revExp <= now) {
          props.deleteProperty(k);
        }
      }
    }
  } catch (e) {}
}

function sessionKey_(token) {
  var s = String(token || "").trim();
  if (!s) return "";
  return s.length <= 48 ? s : sha256Hex_(s).slice(0, 32);
}

function getSessionSigningSecret_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var sec = String(props.getProperty("AC_SESSION_SECRET") || "").trim();
    if (sec && sec.length >= 32) return sec;
    var gen = generateAuthToken_();
    try { props.setProperty("AC_SESSION_SECRET", gen); } catch (eSet) {}
    var check = String(props.getProperty("AC_SESSION_SECRET") || "").trim();
    if (check && check.length >= 32) return check;
  } catch (e) {}
  var sid = "";
  try { sid = String(ScriptApp.getScriptId() || ""); } catch (eSid) {}
  return sha256Hex_("AC_SESS_FALLBACK_V1|" + SPREADSHEET_ID + "|" + sid);
}

function hmacSha256Hex_(msg, secret) {
  var bytes = Utilities.computeHmacSha256Signature(String(msg || ""), String(secret || ""), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function signSessionToken_(cleanUser, remember) {
  var jti = Utilities.getUuid().replace(/-/g, "").slice(0, 20);
  var ttlMs = remember ? (30 * 24 * 3600 * 1000) : (24 * 3600 * 1000);
  var payloadObj = {
    j: jti,
    u: String(cleanUser.user_id || cleanUser.ma_nv || "").trim(),
    e: normEmail_(cleanUser.email || ""),
    x: Date.now() + ttlMs
  };
  try {
    var b64 = Utilities.base64EncodeWebSafe(JSON.stringify(payloadObj), Utilities.Charset.UTF_8).replace(/=+$/, "");
    var sig = hmacSha256Hex_(b64, getSessionSigningSecret_());
    return { token: "ac1." + b64 + "." + sig, jti: jti, exp: payloadObj.x };
  } catch (eSign) {
    return { token: Utilities.getUuid(), jti: jti, exp: payloadObj.x };
  }
}

function parseSignedSessionPayload_(token) {
  var s = String(token || "").trim();
  var m = s.match(/^ac1\.([A-Za-z0-9_-]+)\.([0-9a-f]{64})$/);
  if (!m) return null;
  var b64 = m[1];
  var sig = m[2];
  var expected = hmacSha256Hex_(b64, getSessionSigningSecret_());
  if (sig !== expected) return null;
  try {
    var padLen = (4 - (b64.length % 4)) % 4;
    var padded = b64 + (padLen === 1 ? "=" : (padLen === 2 ? "==" : (padLen === 3 ? "===" : "")));
    var bytes = Utilities.base64DecodeWebSafe(padded);
    var jsonStr = Utilities.newBlob(bytes).getDataAsString("UTF-8");
    var obj = JSON.parse(jsonStr);
    var exp = Number((obj && (obj.x || obj.exp)) || 0);
    if (!obj || !exp || exp <= Date.now()) return null;
    return {
      jti: String(obj.j || obj.jti || ""),
      uid: String(obj.u || obj.uid || "").trim(),
      em: normEmail_(obj.e || obj.em || ""),
      un: String(obj.un || "").trim().toLowerCase(),
      exp: exp
    };
  } catch (eDec) {
    return null;
  }
}

function verifySignedSessionUser_(token) {
  var payload = parseSignedSessionPayload_(token);
  if (!payload) return null;
  try {
    if (payload.jti && getScriptCache_().get("rev|" + payload.jti)) return null;
  } catch (eRev) {}
  try {
    if (payload.jti && PropertiesService.getScriptProperties().getProperty("rev|" + payload.jti)) return null;
  } catch (eRevP) {}

  try {
    var staffList = getSheetObjects_("DB_NHAN_VIEN") || [];
    var matched = null;
    var wantUid = payload.uid;
    var wantEm = payload.em;
    var wantUn = payload.un;
    for (var i = 0; i < staffList.length; i++) {
      var n = staffList[i];
      if (wantUid && (String(n.id || "").trim() === wantUid || String(n.ma_nv || "").trim() === wantUid)) {
        matched = n;
        break;
      }
    }
    if (!matched && wantEm) {
      for (var j = 0; j < staffList.length; j++) {
        if (normEmail_(staffList[j].email) === wantEm) {
          matched = staffList[j];
          break;
        }
      }
    }
    if (!matched && wantUn) {
      for (var k = 0; k < staffList.length; k++) {
        if (String(staffList[k].username || "").trim().toLowerCase() === wantUn) {
          matched = staffList[k];
          break;
        }
      }
    }
    if (!matched) return null;
    if (matched.is_active === false || String(matched.is_active).toUpperCase() === "FALSE") return null;
    var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
    if (computeStaffStatus_(matched, todayIso) === "NGHI_VIEC") return null;
    var hasPass = !!String(matched.password_hash || "").trim();
    var stRaw = String(matched.auth_status || "").trim().toUpperCase();
    if (!hasPass && stRaw !== "ACTIVE") return null;

    var roleCode = String(matched.role_code || "SALE").trim().toUpperCase();
    var email = normEmail_(matched.email);
    var userObj = {
      user_id: String(matched.id || matched.ma_nv || email || matched.username || ""),
      ma_nv: String(matched.ma_nv || ""),
      ho_ten: String(matched.ho_ten || email || matched.username || "Nhân viên"),
      email: email,
      chuc_danh: String(matched.chuc_danh || "Nhân viên"),
      avatar_url: String(matched.avatar_url || "").trim(),
      username: String(matched.username || email || "").trim().toLowerCase(),
      role_code: roleCode,
      permissions: buildEffectivePermissions_(roleCode, matched.permissions_json)
    };
    var sk = sessionKey_(token);
    if (sk) {
      try { getScriptCache_().put("sess|" + sk, JSON.stringify(userObj), 21600); } catch (ePut) {}
    }
    userObj.token = token;
    _REQ_SESSION_USER_ = userObj;
    return userObj;
  } catch (eLookup) {
    console.warn("verifySignedSessionUser_ err:", eLookup);
    return null;
  }
}

function createSessionToken_(userObj, remember) {
  var clean = Object.assign({}, userObj || {});
  delete clean.token;
  if (!clean.user_id) {
    clean.user_id = String(clean.ma_nv || clean.email || clean.username || "").trim();
  }
  var signed = signSessionToken_(clean, !!remember);
  var token = signed.token;
  var sk = sessionKey_(token);
  try {
    getScriptCache_().put("sess|" + sk, JSON.stringify(clean), 21600);
  } catch (eC) {}
  try {
    cleanExpiredPersistentSessions_();
    PropertiesService.getScriptProperties().setProperty(
      "psess|" + sk,
      JSON.stringify({ user: clean, exp: signed.exp })
    );
  } catch (ePropSave) {}
  _REQ_SESSION_USER_ = Object.assign({}, clean, { token: token });
  return { token: token, user: clean };
}

function getSessionUser_(params) {
  var token = params && params._session_token ? String(params._session_token).trim() : "";
  if (!token) return _REQ_SESSION_USER_ || null;
  if (_REQ_SESSION_USER_ && _REQ_SESSION_USER_.token === token) return _REQ_SESSION_USER_;
  var sk = sessionKey_(token);
  var hasIdentity = function (u) {
    return !!(u && (u.user_id || u.ma_nv || u.email || u.username));
  };
  try {
    var raw = getScriptCache_().get("sess|" + sk);
    if (raw) {
      var parsed = JSON.parse(raw);
      if (hasIdentity(parsed)) {
        if (!parsed.user_id) parsed.user_id = String(parsed.ma_nv || parsed.email || parsed.username || "");
        parsed.token = token;
        _REQ_SESSION_USER_ = parsed;
        return parsed;
      }
    }
  } catch (e) {}
  try {
    var props = PropertiesService.getScriptProperties();
    var pRaw = props.getProperty("psess|" + sk);
    if (pRaw) {
      var pObj = JSON.parse(pRaw);
      if (pObj && hasIdentity(pObj.user) && Number(pObj.exp) > Date.now()) {
        if (!pObj.user.user_id) pObj.user.user_id = String(pObj.user.ma_nv || pObj.user.email || pObj.user.username || "");
        try { getScriptCache_().put("sess|" + sk, JSON.stringify(pObj.user), 21600); } catch (ePut) {}
        pObj.user.token = token;
        _REQ_SESSION_USER_ = pObj.user;
        return pObj.user;
      } else {
        props.deleteProperty("psess|" + sk);
      }
    }
  } catch (eProp) {}
  return verifySignedSessionUser_(token);
}

function requireAuth_(params) {
  if (_BYPASS_AUTH_FOR_SELF_TEST_) {
    return {
      ok: true,
      user: { user_id: "TEST", ma_nv: "TEST", ho_ten: "SelfTest", username: "selftest", role_code: "ADMIN", permissions: ROLE_PRESETS_.ADMIN.permissions }
    };
  }
  ensureDatabaseSchema_();
  if (!hasAnyConfiguredAccount_()) {
    return { error: "Hệ thống chưa thiết lập tài khoản Quản trị viên đầu tiên.", auth_required: true, needs_setup: true };
  }
  var user = getSessionUser_(params);
  if (!user) {
    return { error: "Phiên đăng nhập đã hết hạn hoặc chưa đăng nhập.", auth_required: true };
  }
  return { ok: true, user: user };
}

function requirePermission_(params, moduleOrList, actionKey) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  if (Array.isArray(moduleOrList)) {
    var allowed = moduleOrList.some(function (pair) {
      return hasPerm_(auth.user, pair[0], pair[1]);
    });
    if (!allowed) {
      return { error: "Bạn không có quyền truy cập chức năng này.", forbidden: true };
    }
    return auth;
  }
  if (!hasPerm_(auth.user, moduleOrList, actionKey)) {
    return { error: "Bạn không có quyền thực hiện thao tác này (" + moduleOrList + "." + actionKey + ").", forbidden: true };
  }
  return auth;
}

function getCurrentActor_(fallbackEmail) {
  if (_REQ_SESSION_USER_) {
    return _REQ_SESSION_USER_.ho_ten + " (" + _REQ_SESSION_USER_.username + ")";
  }
  if (fallbackEmail) return fallbackEmail;
  try {
    return Session.getActiveUser().getEmail() || "system";
  } catch (e) {
    return "system";
  }
}

function writeAuditLog_(moduleKey, actionKey, recordId, summary, beforeObj, afterObj) {
  try {
    var ss = getSs_();
    var sh = ss.getSheetByName("DB_AUDIT_LOG");
    if (!sh) return;
    var u = _REQ_SESSION_USER_ || {};
    var now = new Date();
    var id = "LOG-" + Utilities.formatDate(now, TZ_, "yyyyMMddHHmmss") + "-" + Math.random().toString(36).slice(2, 6).toUpperCase();
    var trunc = function (obj) {
      if (obj === undefined || obj === null) return "";
      var s = typeof obj === "string" ? obj : JSON.stringify(obj);
      return s.length > 8000 ? s.slice(0, 8000) + "...(truncated)" : s;
    };
    sh.appendRow([
      id,
      now,
      String(u.user_id || ""),
      String(u.username || ""),
      String(u.ho_ten || getCurrentActor_("")),
      String(moduleKey || ""),
      String(actionKey || ""),
      String(recordId || ""),
      String(summary || ""),
      trunc(beforeObj),
      trunc(afterObj)
    ]);
    bumpVer_("DB_AUDIT_LOG");
  } catch (e) {
    console.warn("writeAuditLog_ err:", e);
  }
}

function persistSessionUser_(token, userObj) {
  if (!token || !userObj) return;
  var clean = Object.assign({}, userObj);
  delete clean.token;
  var sk = sessionKey_(token);
  try {
    getScriptCache_().put("sess|" + sk, JSON.stringify(clean), 21600);
  } catch (eC) {}
  try {
    var props = PropertiesService.getScriptProperties();
    var pRaw = props.getProperty("psess|" + sk);
    if (pRaw) {
      var pObj = JSON.parse(pRaw);
      if (pObj && Number(pObj.exp) > Date.now()) {
        pObj.user = clean;
        props.setProperty("psess|" + sk, JSON.stringify(pObj));
      }
    }
  } catch (eP) {}
  _REQ_SESSION_USER_ = Object.assign({}, clean, { token: token });
}

function refreshSessionUserFromSheet_(user, token) {
  if (!user || !user.user_id) return user;
  try {
    var staffList = getSheetObjects_("DB_NHAN_VIEN") || [];
    var matched = null;
    var wantId = String(user.user_id || "").trim();
    var wantMa = String(user.ma_nv || "").trim();
    var wantEm = normEmail_(user.email || "");
    for (var i = 0; i < staffList.length; i++) {
      if (wantId && String(staffList[i].id || "").trim() === wantId) {
        matched = staffList[i];
        break;
      }
    }
    if (!matched && wantMa) {
      for (var j = 0; j < staffList.length; j++) {
        if (String(staffList[j].ma_nv || "").trim() === wantMa) {
          matched = staffList[j];
          break;
        }
      }
    }
    if (!matched && wantEm) {
      for (var k = 0; k < staffList.length; k++) {
        if (normEmail_(staffList[k].email) === wantEm) {
          matched = staffList[k];
          break;
        }
      }
    }
    if (!matched) return user;
    var roleCode = String(matched.role_code || user.role_code || "SALE").trim().toUpperCase();
    var refreshed = {
      user_id: String(matched.id || user.user_id),
      ma_nv: String(matched.ma_nv || user.ma_nv),
      ho_ten: String(matched.ho_ten || user.ho_ten || user.username),
      email: String(matched.email || ""),
      chuc_danh: String(matched.chuc_danh || user.chuc_danh || "Nhân viên"),
      avatar_url: String(matched.avatar_url || "").trim(),
      username: String(matched.username || user.username || "").trim().toLowerCase(),
      role_code: roleCode,
      permissions: buildEffectivePermissions_(roleCode, matched.permissions_json)
    };
    if (token) persistSessionUser_(token, refreshed);
    else _REQ_SESSION_USER_ = refreshed;
    return refreshed;
  } catch (eRef) {
    return user;
  }
}

function apiGetSession(params) {
  params = params || {};
  ensureDatabaseSchema_();
  if (!hasAnyConfiguredAccount_()) {
    var staff = (getSheetObjects_("DB_NHAN_VIEN") || []).map(function (n) {
      return { id: String(n.id || ""), ma_nv: String(n.ma_nv || ""), ho_ten: String(n.ho_ten || "") };
    });
    return { ok: true, authenticated: false, needs_setup: true, staff_candidates: staff };
  }
  var user = getSessionUser_(params);
  if (!user) {
    return { ok: true, authenticated: false, needs_setup: false };
  }
  var tok = String(params._session_token || user.token || "").trim();
  user = refreshSessionUserFromSheet_(user, tok);
  return {
    ok: true,
    authenticated: true,
    needs_setup: false,
    user: user,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_
  };
}

function apiSetupInitialAdmin(params) {
  params = params || {};
  ensureDatabaseSchema_();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    if (hasAnyConfiguredAccount_()) {
      return { error: "Hệ thống đã có tài khoản quản trị. Vui lòng đăng nhập." };
    }
    var email = normEmail_(params.email || params.username);
    var username = email;
    var password = String(params.password || "");
    var staffId = String(params.staff_id || "").trim();
    var hoTen = String(params.ho_ten || "").trim();
    var maNv = String(params.ma_nv || "").trim().toUpperCase();

    if (!isValidEmail_(email)) {
      return { error: "Vui lòng nhập địa chỉ Email hợp lệ cho Quản trị viên" };
    }
    if (!password || password.length < 6) {
      return { error: "Mật khẩu phải có ít nhất 6 ký tự" };
    }

    var t = readTable_("DB_NHAN_VIEN");
    var rowIdx = -1;
    if (staffId) {
      rowIdx = findRowIdx_(t, "id", staffId);
      if (rowIdx < 0) rowIdx = findRowIdx_(t, "ma_nv", staffId);
    }

    var salt = generateSalt_();
    var hash = hashPassword_(password, salt);
    var perms = clonePermissionsMap_(ROLE_PRESETS_.ADMIN.permissions);
    var now = new Date();
    var row;

    if (rowIdx >= 0) {
      row = t.values[rowIdx].slice();
      var cId = colOf_(t, "id");
      if (cId >= 0 && !row[cId]) setCol_(t, row, "id", nextId_(t, TABLES_.DB_NHAN_VIEN));
      setCol_(t, row, "email", email);
      setCol_(t, row, "username", username);
      setCol_(t, row, "password_hash", hash);
      setCol_(t, row, "password_salt", salt);
      setCol_(t, row, "role_code", "ADMIN");
      setCol_(t, row, "permissions_json", JSON.stringify(perms));
      setCol_(t, row, "is_active", true);
      setCol_(t, row, "auth_status", "ACTIVE");
      setCol_(t, row, "accepted_at", now);
      setCol_(t, row, "invite_token_hash", "");
      setCol_(t, row, "invite_purpose", "");
      setCol_(t, row, "invite_expires_at", "");
      setCol_(t, row, "last_login", now);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", email);
      t.sh.getRange(rowIdx + 2, 1, 1, t.head.length).setValues([row]);
    } else {
      if (!hoTen) hoTen = "Quản trị viên";
      if (!maNv) maNv = "ADMIN";
      var newId = nextId_(t, TABLES_.DB_NHAN_VIEN);
      row = new Array(t.head.length).fill("");
      setCol_(t, row, "id", newId);
      setCol_(t, row, "ma_nv", maNv);
      setCol_(t, row, "ho_ten", hoTen);
      setCol_(t, row, "email", email);
      setCol_(t, row, "chuc_danh", "Quản trị viên");
      setCol_(t, row, "trang_thai", "DANG_LAM");
      setCol_(t, row, "username", username);
      setCol_(t, row, "password_hash", hash);
      setCol_(t, row, "password_salt", salt);
      setCol_(t, row, "role_code", "ADMIN");
      setCol_(t, row, "permissions_json", JSON.stringify(perms));
      setCol_(t, row, "is_active", true);
      setCol_(t, row, "auth_status", "ACTIVE");
      setCol_(t, row, "accepted_at", now);
      setCol_(t, row, "last_login", now);
      setCol_(t, row, "tao_luc", now);
      setCol_(t, row, "tao_boi", email);
      setCol_(t, row, "sua_luc", now);
      setCol_(t, row, "sua_boi", email);
      setCol_(t, row, "da_xoa", false);
      t.sh.appendRow(row);
    }
    bumpVer_("DB_NHAN_VIEN");

    var userObj = {
      user_id: String(row[colOf_(t, "id")] || row[colOf_(t, "ma_nv")] || email || username || ""),
      ma_nv: String(row[colOf_(t, "ma_nv")] || ""),
      ho_ten: String(row[colOf_(t, "ho_ten")] || hoTen),
      email: String(row[colOf_(t, "email")] || ""),
      chuc_danh: String(row[colOf_(t, "chuc_danh")] || "Quản trị viên"),
      avatar_url: colOf_(t, "avatar_url") >= 0 ? String(row[colOf_(t, "avatar_url")] || "").trim() : "",
      username: username,
      role_code: "ADMIN",
      permissions: perms
    };
    var sessSetup = createSessionToken_(userObj, true);
    var token = sessSetup.token;
    userObj = sessSetup.user;
    writeAuditLog_("he_thong", "SETUP_ADMIN", userObj.user_id, "Khởi tạo tài khoản Admin đầu tiên: " + username, null, { username: username, role_code: "ADMIN" });

    return {
      ok: true,
      token: token,
      user: userObj,
      permissions_def: PERMISSION_MODULES_,
      role_presets: ROLE_PRESETS_
    };
  } finally {
    lock.releaseLock();
  }
}

function apiLogin(params) {
  params = params || {};
  ensureDatabaseSchema_();
  var identifier = String(params.email || params.username || "").trim().toLowerCase();
  var password = String(params.password || "");
  if (!identifier || !password) return { error: "Vui lòng nhập email (hoặc tên đăng nhập cũ) và mật khẩu" };

  var staff = getSheetObjects_("DB_NHAN_VIEN") || [];
  var matched = null;
  for (var i = 0; i < staff.length; i++) {
    if (normEmail_(staff[i].email) === identifier) {
      matched = staff[i];
      break;
    }
  }
  if (!matched) {
    for (var i2 = 0; i2 < staff.length; i2++) {
      if (String(staff[i2].username || "").trim().toLowerCase() === identifier) {
        matched = staff[i2];
        break;
      }
    }
  }
  if (matched && !matched.password_hash) {
    var mStatus = computeStaffAuthStatus_(matched);
    if (mStatus === "ACTIVE") {
      return { error: "Tài khoản này đang đăng nhập bằng Google và chưa đặt mật khẩu. Hãy bấm 'Đăng nhập bằng tài khoản Google' hoặc dùng 'Quên mật khẩu?' để tạo mật khẩu." };
    }
    if (mStatus === "PENDING") {
      return { error: "Tài khoản đang chờ kích hoạt. Vui lòng mở liên kết trong email hoặc bấm 'Đăng nhập bằng tài khoản Google' để xác nhận quyền." };
    }
  }
  if (!matched || !matched.password_hash) {
    return { error: "Email hoặc mật khẩu không đúng" };
  }
  if (matched.is_active === false || String(matched.is_active).toUpperCase() === "FALSE") {
    return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
  }
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  if (computeStaffStatus_(matched, todayIso) === "NGHI_VIEC") {
    return { error: "Nhân viên này đã nghỉ việc nên không thể đăng nhập." };
  }

  var actualHash = hashPassword_(password, String(matched.password_salt || ""));
  if (actualHash !== String(matched.password_hash || "")) {
    return { error: "Email hoặc mật khẩu không đúng" };
  }

  var roleCode = String(matched.role_code || "SALE").trim().toUpperCase();
  var perms = buildEffectivePermissions_(roleCode, matched.permissions_json);
  var resolvedEmail = normEmail_(matched.email);
  var resolvedUser = String(matched.username || resolvedEmail || identifier).trim().toLowerCase();
  var userObj = {
    user_id: String(matched.id || matched.ma_nv || resolvedEmail || resolvedUser || ""),
    ma_nv: String(matched.ma_nv || ""),
    ho_ten: String(matched.ho_ten || resolvedEmail || resolvedUser),
    email: resolvedEmail,
    chuc_danh: String(matched.chuc_danh || "Nhân viên"),
    avatar_url: String(matched.avatar_url || "").trim(),
    username: resolvedUser,
    role_code: roleCode,
    permissions: perms
  };

  var remember = params.remember === true || params.remember === "true";
  var sessLogin = createSessionToken_(userObj, remember);
  var token = sessLogin.token;
  userObj = sessLogin.user;

  // Cập nhật last_login (không khóa dài nếu đang bận)
  try {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) {
      try {
        var t = readTable_("DB_NHAN_VIEN");
        var idx = findRowIdx_(t, "id", matched.id);
        if (idx >= 0) {
          var row = t.values[idx].slice();
          setCol_(t, row, "last_login", new Date());
          t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
          bumpVer_("DB_NHAN_VIEN");
        }
      } finally {
        lock.releaseLock();
      }
    }
  } catch (eLoginTs) {}

  writeAuditLog_("he_thong", "LOGIN", userObj.user_id, "Đăng nhập hệ thống: " + (userObj.email || userObj.username), null, { role_code: roleCode });

  return {
    ok: true,
    token: token,
    user: userObj,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_
  };
}

function apiLogout(params) {
  params = params || {};
  var token = String(params._session_token || params.token || "").trim();
  if (token) {
    try {
      var u = getSessionUser_(params);
      if (u) writeAuditLog_("he_thong", "LOGOUT", u.user_id, "Đăng xuất: " + u.username, null, null);
      var skLogout = sessionKey_(token);
      getScriptCache_().remove("sess|" + skLogout);
      try { PropertiesService.getScriptProperties().deleteProperty("psess|" + skLogout); } catch (ePropDel) {}
      var signedP = parseSignedSessionPayload_(token);
      if (signedP && signedP.jti) {
        try { getScriptCache_().put("rev|" + signedP.jti, "1", 21600); } catch (eRevC) {}
        try { PropertiesService.getScriptProperties().setProperty("rev|" + signedP.jti, String(signedP.exp || Date.now())); } catch (eRevP) {}
      }
    } catch (e) {}
  }
  _REQ_SESSION_USER_ = null;
  return { ok: true };
}

function apiChangePassword(params) {
  params = params || {};
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var oldPass = String(params.old_password || "");
  var newPass = String(params.new_password || "");
  if (!oldPass || !newPass || newPass.length < 4) {
    return { error: "Mật khẩu mới phải có ít nhất 4 ký tự" };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", auth.user.user_id);
    if (idx < 0) return { error: "Không tìm thấy tài khoản" };
    var row = t.values[idx].slice();
    var curSalt = String(row[colOf_(t, "password_salt")] || "");
    var curHash = String(row[colOf_(t, "password_hash")] || "");
    if (hashPassword_(oldPass, curSalt) !== curHash) {
      return { error: "Mật khẩu hiện tại không đúng" };
    }
    var newSalt = generateSalt_();
    var newHash = hashPassword_(newPass, newSalt);
    setCol_(t, row, "password_salt", newSalt);
    setCol_(t, row, "password_hash", newHash);
    setCol_(t, row, "sua_luc", new Date());
    setCol_(t, row, "sua_boi", auth.user.username);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");
    writeAuditLog_("nhan_vien", "CHANGE_PASSWORD", auth.user.user_id, "Đổi mật khẩu cá nhân", null, null);
    return { ok: true, message: "Đã đổi mật khẩu thành công" };
  } finally {
    lock.releaseLock();
  }
}

function apiSaveStaffAuth(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "manage_rbac");
  if (auth.error) return auth;

  ensureDatabaseSchema_();
  var staffId = String(p.id || "").trim();
  var email = normEmail_(p.email);
  var roleCode = String(p.role_code || "SALE").trim().toUpperCase();
  var isActive = p.is_active !== false && String(p.is_active).toUpperCase() !== "FALSE";
  var notifyPermChange = p.notify_perm_change === true || p.notify_perm_change === "true";

  if (!staffId) return { error: "Thiếu ID nhân viên" };
  if (!isValidEmail_(email)) {
    return { error: "Vui lòng nhập địa chỉ Email hợp lệ để cấp quyền & gửi mail kích hoạt" };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", staffId);
    if (idx < 0) idx = findRowIdx_(t, "ma_nv", staffId);
    if (idx < 0) return { error: "Không tìm thấy nhân viên " + staffId };

    // Kiểm tra trùng email với nhân viên khác (không tính bản ghi đã xóa)
    var cEmail = colOf_(t, "email");
    var cId = colOf_(t, "id");
    var cDx = colOf_(t, "da_xoa");
    for (var i = 0; i < t.values.length; i++) {
      if (i === idx) continue;
      var dxChk = cDx >= 0 ? t.values[i][cDx] : false;
      if (dxChk === true || String(dxChk).toUpperCase() === "TRUE") continue;
      var otherEm = cEmail >= 0 ? normEmail_(t.values[i][cEmail]) : "";
      if (otherEm && otherEm === email) {
        return { error: "Email '" + email + "' đã được dùng cho nhân viên khác" };
      }
    }

    var row = t.values[idx].slice();
    var cHash = colOf_(t, "password_hash");
    var cUser = colOf_(t, "username");
    var cHoTen = colOf_(t, "ho_ten");
    var cMaNv = colOf_(t, "ma_nv");
    var cRole = colOf_(t, "role_code");
    var cAct = colOf_(t, "is_active");
    var cAuthSt = colOf_(t, "auth_status");
    var hasPass = cHash >= 0 && !!String(row[cHash] || "").trim();
    var oldAuthSt = cAuthSt >= 0 ? String(row[cAuthSt] || "").trim().toUpperCase() : "";
    var isActivated = hasPass || oldAuthSt === "ACTIVE";
    var oldEmail = cEmail >= 0 ? normEmail_(row[cEmail]) : "";
    var oldUser = cUser >= 0 ? String(row[cUser] || "").trim().toLowerCase() : "";
    var actualId = cId >= 0 ? String(row[cId] || "").trim() : staffId;
    var hoTen = cHoTen >= 0 ? String(row[cHoTen] || "").trim() : "";
    var maNv = cMaNv >= 0 ? String(row[cMaNv] || "").trim() : "";
    var oldRole = cRole >= 0 ? String(row[cRole] || "").toUpperCase() : "";

    // Không cho tự khóa hoặc tự hạ quyền Admin cuối cùng
    if (oldRole === "ADMIN" && (roleCode !== "ADMIN" || !isActive)) {
      var adminCount = 0;
      for (var j = 0; j < t.values.length; j++) {
        var dx = cDx >= 0 ? t.values[j][cDx] : false;
        if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
        var rC = cRole >= 0 ? String(t.values[j][cRole] || "").toUpperCase() : "";
        var actV = cAct >= 0 ? t.values[j][cAct] : true;
        var actB = !(actV === false || String(actV).toUpperCase() === "FALSE");
        if (rC === "ADMIN" && actB) adminCount++;
      }
      if (adminCount <= 1) {
        return { error: "Không thể hạ quyền hoặc khóa Quản trị viên duy nhất của hệ thống" };
      }
    }

    var resolvedPerms = buildEffectivePermissions_(roleCode, p.permissions || p.permissions_json);
    var permSummary = buildPermissionsSummaryList_(roleCode, resolvedPerms);
    var actor = auth.user.email || auth.user.username || "admin";
    var now = new Date();

    setCol_(t, row, "email", email);
    setCol_(t, row, "username", email);
    setCol_(t, row, "role_code", roleCode);
    setCol_(t, row, "permissions_json", JSON.stringify(resolvedPerms));
    setCol_(t, row, "is_active", isActive);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", actor);

    var mailSent = false;
    var mailError = "";
    var inviteUrl = "";
    var inviteExpiresAt = "";
    var nextAuthStatus = isActivated ? (isActive ? "ACTIVE" : "LOCKED") : "PENDING";

    if (!isActivated) {
      var rawToken = generateAuthToken_();
      var expDate = new Date(now.getTime() + 72 * 3600 * 1000);
      inviteExpiresAt = expDate.toISOString();
      inviteUrl = buildAuthActionUrl_("INVITE", rawToken);
      setCol_(t, row, "auth_status", "PENDING");
      setCol_(t, row, "invite_token_hash", sha256Hex_(rawToken));
      setCol_(t, row, "invite_purpose", "INVITE");
      setCol_(t, row, "invite_expires_at", formatAuthExpiry_(expDate));
      nextAuthStatus = "PENDING";
    } else {
      setCol_(t, row, "auth_status", "ACTIVE");
    }

    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var selfUpdatedUser = null;
    if (auth.user && String(auth.user.user_id || "") === actualId) {
      var updUser = Object.assign({}, auth.user, {
        email: email,
        username: email,
        role_code: roleCode,
        permissions: resolvedPerms
      });
      persistSessionUser_(p._session_token || auth.user.token || "", updUser);
      selfUpdatedUser = updUser;
    }

    if (!isActivated) {
      var mailRes = sendStaffAuthEmail_({
        purpose: "INVITE",
        email: email,
        ho_ten: hoTen || maNv,
        role_code: roleCode,
        permissions_summary: permSummary,
        action_url: inviteUrl,
        expires_hours: 72
      });
      mailSent = mailRes.sent;
      mailError = mailRes.error;
    } else if (notifyPermChange) {
      var permRes = sendStaffAuthEmail_({
        purpose: "PERM_UPDATE",
        email: email,
        ho_ten: hoTen || maNv,
        role_code: roleCode,
        permissions_summary: permSummary
      });
      mailSent = permRes.sent;
      mailError = permRes.error;
    }

    writeAuditLog_(
      "nhan_vien",
      isActivated ? "UPDATE_RBAC" : "INVITE_RBAC",
      actualId,
      (isActivated ? "Cập nhật phân quyền cho " : "Cấp quyền & mời kích hoạt ") + email + " (" + roleCode + ")",
      { role_code: oldRole, email: oldEmail },
      { email: email, role_code: roleCode, is_active: isActive, auth_status: nextAuthStatus, mail_sent: mailSent }
    );

    return {
      ok: true,
      email: email,
      auth_status: nextAuthStatus,
      has_password: isActivated,
      mail_sent: mailSent,
      mail_error: mailError,
      invite_url: inviteUrl,
      invite_expires_at: inviteExpiresAt,
      self_user: selfUpdatedUser,
      message: !isActivated
        ? (mailSent ? ("Đã cấp quyền & gửi email kích hoạt tới " + email) : ("Đã lưu phân quyền (gửi email chưa thành công, bạn có thể sao chép link kích hoạt)"))
        : (notifyPermChange && mailSent ? "Đã lưu phân quyền & gửi email thông báo" : "Đã lưu phân quyền thành công")
    };
  } finally {
    lock.releaseLock();
  }
}

function apiResendStaffInvite(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "manage_rbac");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var staffId = String(p.id || "").trim();
  if (!staffId) return { error: "Thiếu ID nhân viên" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", staffId);
    if (idx < 0) idx = findRowIdx_(t, "ma_nv", staffId);
    if (idx < 0) return { error: "Không tìm thấy nhân viên" };

    var row = t.values[idx].slice();
    var email = normEmail_(row[colOf_(t, "email")]);
    if (!isValidEmail_(email)) return { error: "Nhân viên chưa có email hợp lệ" };
    var cHashR = colOf_(t, "password_hash");
    var cStR = colOf_(t, "auth_status");
    if ((cHashR >= 0 && String(row[cHashR] || "").trim()) || (cStR >= 0 && String(row[cStR] || "").trim().toUpperCase() === "ACTIVE")) {
      return { error: "Tài khoản này đã kích hoạt rồi. Hãy dùng 'Gửi link đặt lại MK' nếu nhân viên quên mật khẩu." };
    }

    var actualId = String(row[colOf_(t, "id")] || staffId);
    var hoTen = String(row[colOf_(t, "ho_ten")] || "");
    var maNv = String(row[colOf_(t, "ma_nv")] || "");
    var roleCode = String(row[colOf_(t, "role_code")] || "SALE").trim().toUpperCase();
    var perms = buildEffectivePermissions_(roleCode, row[colOf_(t, "permissions_json")]);
    var permSummary = buildPermissionsSummaryList_(roleCode, perms);

    var rawToken = generateAuthToken_();
    var now = new Date();
    var expDate = new Date(now.getTime() + 72 * 3600 * 1000);
    var inviteUrl = buildAuthActionUrl_("INVITE", rawToken);
    setCol_(t, row, "auth_status", "PENDING");
    setCol_(t, row, "invite_token_hash", sha256Hex_(rawToken));
    setCol_(t, row, "invite_purpose", "INVITE");
    setCol_(t, row, "invite_expires_at", formatAuthExpiry_(expDate));
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", auth.user.email || auth.user.username || "admin");
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var mailRes = sendStaffAuthEmail_({
      purpose: "INVITE",
      email: email,
      ho_ten: hoTen || maNv,
      role_code: roleCode,
      permissions_summary: permSummary,
      action_url: inviteUrl,
      expires_hours: 72
    });
    writeAuditLog_("nhan_vien", "RESEND_INVITE", actualId, "Gửi lại email kích hoạt tới " + email, null, { email: email, mail_sent: mailRes.sent });

    return {
      ok: true,
      email: email,
      mail_sent: mailRes.sent,
      mail_error: mailRes.error,
      invite_url: inviteUrl,
      invite_expires_at: expDate.toISOString(),
      message: mailRes.sent ? ("Đã gửi lại email kích hoạt tới " + email) : "Đã tạo link kích hoạt mới (gửi mail chưa thành công, hãy sao chép link)"
    };
  } finally {
    lock.releaseLock();
  }
}

function issuePasswordResetForRow_(t, idx, actorName) {
  var row = t.values[idx].slice();
  var email = normEmail_(row[colOf_(t, "email")]);
  if (!isValidEmail_(email)) return { error: "Tài khoản chưa có email hợp lệ" };
  var act = row[colOf_(t, "is_active")];
  if (act === false || String(act).toUpperCase() === "FALSE") {
    return { error: "Tài khoản này đang bị khóa" };
  }
  var rawToken = generateAuthToken_();
  var now = new Date();
  var expDate = new Date(now.getTime() + 2 * 3600 * 1000);
  var resetUrl = buildAuthActionUrl_("RESET", rawToken);
  setCol_(t, row, "invite_token_hash", sha256Hex_(rawToken));
  setCol_(t, row, "invite_purpose", "RESET");
  setCol_(t, row, "invite_expires_at", formatAuthExpiry_(expDate));
  setCol_(t, row, "sua_luc", now);
  setCol_(t, row, "sua_boi", actorName || "system");
  t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
  bumpVer_("DB_NHAN_VIEN");

  var mailRes = sendStaffAuthEmail_({
    purpose: "RESET",
    email: email,
    ho_ten: String(row[colOf_(t, "ho_ten")] || row[colOf_(t, "ma_nv")] || ""),
    role_code: String(row[colOf_(t, "role_code")] || "SALE"),
    action_url: resetUrl,
    expires_hours: 2
  });
  return {
    ok: true,
    id: String(row[colOf_(t, "id")] || ""),
    email: email,
    mail_sent: mailRes.sent,
    mail_error: mailRes.error,
    reset_url: resetUrl,
    invite_expires_at: expDate.toISOString()
  };
}

function apiSendStaffResetLink(p) {
  p = p || {};
  var auth = requirePermission_(p, "nhan_vien", "manage_rbac");
  if (auth.error) return auth;
  ensureDatabaseSchema_();
  var staffId = String(p.id || "").trim();
  if (!staffId) return { error: "Thiếu ID nhân viên" };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại" };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var idx = findRowIdx_(t, "id", staffId);
    if (idx < 0) idx = findRowIdx_(t, "ma_nv", staffId);
    if (idx < 0) return { error: "Không tìm thấy nhân viên" };

    var res = issuePasswordResetForRow_(t, idx, auth.user.email || auth.user.username || "admin");
    if (res.error) return res;
    writeAuditLog_("nhan_vien", "SEND_RESET_LINK", res.id, "Gửi link đặt lại mật khẩu tới " + res.email, null, { email: res.email, mail_sent: res.mail_sent });
    res.message = res.mail_sent
      ? ("Đã gửi link đặt lại mật khẩu tới " + res.email)
      : "Đã tạo link đặt lại mật khẩu (gửi mail chưa thành công, hãy sao chép link)";
    return res;
  } finally {
    lock.releaseLock();
  }
}

function apiRequestPasswordReset(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var email = normEmail_(p.email);
  if (!isValidEmail_(email)) return { error: "Vui lòng nhập địa chỉ Email hợp lệ" };

  var rateKey = "pwreset_rl|" + sha256Hex_(email).slice(0, 16);
  var cache = getScriptCache_();
  try {
    if (cache && cache.get(rateKey)) {
      return { ok: true, message: "Nếu email tồn tại trong hệ thống, liên kết đặt lại mật khẩu đã được gửi. Vui lòng thử lại sau 60 giây." };
    }
    if (cache) cache.put(rateKey, "1", 60);
  } catch (eRl) {}

  var neutralMsg = "Nếu email tồn tại và đang hoạt động, hệ thống đã gửi liên kết đặt lại mật khẩu (hiệu lực 2 giờ).";
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: true, message: neutralMsg };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var cEmail = colOf_(t, "email");
    var cDx = colOf_(t, "da_xoa");
    var cHash = colOf_(t, "password_hash");
    var cSt = colOf_(t, "auth_status");
    var idx = -1;
    for (var i = 0; i < t.values.length; i++) {
      var dx = cDx >= 0 ? t.values[i][cDx] : false;
      if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
      if (cEmail >= 0 && normEmail_(t.values[i][cEmail]) === email) {
        idx = i;
        break;
      }
    }
    if (idx < 0) return { ok: true, message: neutralMsg };
    var hasPassReset = cHash >= 0 && !!String(t.values[idx][cHash] || "").trim();
    var isActReset = cSt >= 0 && String(t.values[idx][cSt] || "").trim().toUpperCase() === "ACTIVE";
    if (!hasPassReset && !isActReset) {
      return { ok: true, message: neutralMsg };
    }
    var res = issuePasswordResetForRow_(t, idx, "self_reset");
    if (res && res.ok) {
      writeAuditLog_("he_thong", "REQUEST_RESET", res.id, "Tự yêu cầu đặt lại mật khẩu: " + email, null, { email: email, mail_sent: res.mail_sent });
    }
    return { ok: true, message: neutralMsg };
  } finally {
    lock.releaseLock();
  }
}

function apiVerifyAuthToken(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var rawToken = String(p.token || "").trim();
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(rawToken)) {
    return { error: "Liên kết kích hoạt không hợp lệ." };
  }
  var wantHash = sha256Hex_(rawToken);
  var t = readTable_("DB_NHAN_VIEN");
  var cTok = colOf_(t, "invite_token_hash");
  var cDx = colOf_(t, "da_xoa");
  var row = null;
  for (var i = 0; i < t.values.length; i++) {
    var dx = cDx >= 0 ? t.values[i][cDx] : false;
    if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
    if (cTok >= 0 && String(t.values[i][cTok] || "").trim() === wantHash) {
      row = t.values[i];
      break;
    }
  }
  if (!row) {
    return { error: "Liên kết không hợp lệ hoặc đã được sử dụng. Vui lòng liên hệ Quản trị viên để nhận liên kết mới." };
  }
  var actV = colOf_(t, "is_active") >= 0 ? row[colOf_(t, "is_active")] : true;
  if (actV === false || String(actV).toUpperCase() === "FALSE") {
    return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
  }
  var rawExp = colOf_(t, "invite_expires_at") >= 0 ? row[colOf_(t, "invite_expires_at")] : "";
  var expMs = parseAuthExpiryMs_(rawExp);
  if (!expMs || isNaN(expMs) || expMs < Date.now()) {
    return { error: "Liên kết đã hết hạn. Vui lòng yêu cầu Quản trị viên gửi lại liên kết mới." };
  }

  var roleCode = String((colOf_(t, "role_code") >= 0 ? row[colOf_(t, "role_code")] : "") || "SALE").trim().toUpperCase();
  var purpose = String((colOf_(t, "invite_purpose") >= 0 ? row[colOf_(t, "invite_purpose")] : "") || "INVITE").trim().toUpperCase() === "RESET" ? "RESET" : "INVITE";
  var permsJson = colOf_(t, "permissions_json") >= 0 ? row[colOf_(t, "permissions_json")] : "";
  var perms = buildEffectivePermissions_(roleCode, permsJson);
  return {
    ok: true,
    purpose: purpose,
    ho_ten: String((colOf_(t, "ho_ten") >= 0 ? row[colOf_(t, "ho_ten")] : "") || ""),
    ma_nv: String((colOf_(t, "ma_nv") >= 0 ? row[colOf_(t, "ma_nv")] : "") || ""),
    email: normEmail_(colOf_(t, "email") >= 0 ? row[colOf_(t, "email")] : ""),
    role_code: roleCode,
    role_label: getRoleLabel_(roleCode),
    permissions_summary: buildPermissionsSummaryList_(roleCode, perms),
    expires_at: new Date(expMs).toISOString()
  };
}

function apiCompleteAuthToken(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var rawToken = String(p.token || "").trim();
  var password = String(p.password || "");
  var accepted = p.accepted_permissions === true || p.accepted_permissions === "true";

  if (!/^[A-Za-z0-9_-]{12,128}$/.test(rawToken)) {
    return { error: "Liên kết kích hoạt không hợp lệ." };
  }
  if (!password || password.length < 6) {
    return { error: "Mật khẩu phải có ít nhất 6 ký tự." };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var wantHash = sha256Hex_(rawToken);
    var t = readTable_("DB_NHAN_VIEN");
    var cTok = colOf_(t, "invite_token_hash");
    var cDx = colOf_(t, "da_xoa");
    var idx = -1;
    for (var i = 0; i < t.values.length; i++) {
      var dx = cDx >= 0 ? t.values[i][cDx] : false;
      if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
      if (cTok >= 0 && String(t.values[i][cTok] || "").trim() === wantHash) {
        idx = i;
        break;
      }
    }
    if (idx < 0) {
      return { error: "Liên kết không hợp lệ hoặc đã được sử dụng." };
    }

    var row = t.values[idx].slice();
    var actV = row[colOf_(t, "is_active")];
    if (actV === false || String(actV).toUpperCase() === "FALSE") {
      return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
    }
    var rawExp = colOf_(t, "invite_expires_at") >= 0 ? row[colOf_(t, "invite_expires_at")] : "";
    var expMs = parseAuthExpiryMs_(rawExp);
    if (!expMs || isNaN(expMs) || expMs < Date.now()) {
      return { error: "Liên kết đã hết hạn. Vui lòng yêu cầu Quản trị viên gửi lại liên kết mới." };
    }

    var purpose = String(row[colOf_(t, "invite_purpose")] || "INVITE").trim().toUpperCase() === "RESET" ? "RESET" : "INVITE";
    if (purpose === "INVITE" && !accepted) {
      return { error: "Vui lòng tích xác nhận chấp nhận vai trò và phạm vi phân quyền trước khi kích hoạt." };
    }

    var now = new Date();
    var email = normEmail_(row[colOf_(t, "email")]);
    var roleCode = String(row[colOf_(t, "role_code")] || "SALE").trim().toUpperCase();
    var perms = buildEffectivePermissions_(roleCode, row[colOf_(t, "permissions_json")]);
    var salt = generateSalt_();
    var hash = hashPassword_(password, salt);

    setCol_(t, row, "password_salt", salt);
    setCol_(t, row, "password_hash", hash);
    if (!String(row[colOf_(t, "username")] || "").trim() && email) {
      setCol_(t, row, "username", email);
    }
    setCol_(t, row, "auth_status", "ACTIVE");
    if (purpose === "INVITE" || !String(row[colOf_(t, "accepted_at")] || "").trim()) {
      setCol_(t, row, "accepted_at", now);
    }
    setCol_(t, row, "invite_token_hash", "");
    setCol_(t, row, "invite_purpose", "");
    setCol_(t, row, "invite_expires_at", "");
    setCol_(t, row, "last_login", now);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email || "system");
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    var userObj = {
      user_id: String(row[colOf_(t, "id")] || row[colOf_(t, "ma_nv")] || email || ""),
      ma_nv: String(row[colOf_(t, "ma_nv")] || ""),
      ho_ten: String(row[colOf_(t, "ho_ten")] || email),
      email: email,
      chuc_danh: String(row[colOf_(t, "chuc_danh")] || "Nhân viên"),
      avatar_url: colOf_(t, "avatar_url") >= 0 ? String(row[colOf_(t, "avatar_url")] || "").trim() : "",
      username: String(row[colOf_(t, "username")] || email).trim().toLowerCase(),
      role_code: roleCode,
      permissions: perms
    };
    var sessAct = createSessionToken_(userObj, false);
    var token = sessAct.token;
    userObj = sessAct.user;

    writeAuditLog_(
      "nhan_vien",
      purpose === "RESET" ? "RESET_PASSWORD" : "ACTIVATE_ACCOUNT",
      userObj.user_id,
      (purpose === "RESET" ? "Đặt lại mật khẩu qua email: " : "Xác nhận quyền & kích hoạt tài khoản: ") + email,
      null,
      { email: email, role_code: roleCode, accepted_at: now.toISOString() }
    );

    return {
      ok: true,
      token: token,
      user: userObj,
      permissions_def: PERMISSION_MODULES_,
      role_presets: ROLE_PRESETS_,
      message: purpose === "RESET" ? "Đã đặt lại mật khẩu thành công!" : "Đã xác nhận quyền & kích hoạt tài khoản!"
    };
  } finally {
    lock.releaseLock();
  }
}

/* ===== ĐĂNG NHẬP BẰNG TÀI KHOẢN GOOGLE (OAUTH 2.0 + WORKSPACE, CHẶN CHẶT THEO PHÂN QUYỀN) ===== */

function getGoogleOAuthCreds_() {
  try {
    var props = PropertiesService.getScriptProperties();
    var clientId = String(props.getProperty("GOOGLE_OAUTH_CLIENT_ID") || "").trim();
    var clientSecret = String(props.getProperty("GOOGLE_OAUTH_CLIENT_SECRET") || "").trim();
    return {
      client_id: clientId,
      client_secret: clientSecret,
      configured: !!(clientId && clientSecret)
    };
  } catch (e) {
    return { client_id: "", client_secret: "", configured: false };
  }
}

function getActiveGoogleEmailSafe_() {
  try {
    var em = normEmail_(Session.getActiveUser().getEmail());
    return isValidEmail_(em) ? em : "";
  } catch (e) {
    return "";
  }
}

function apiGetGoogleAuthConfig(p) {
  try {
    p = p || {};
    var auth = requireAdmin_(p);
    if (auth.error) return auth;
    var creds = getGoogleOAuthCreds_();
    var wsEmail = getActiveGoogleEmailSafe_();
    var baseUrl = getWebAppBaseUrl_();
    var customBase = "";
    try {
      customBase = String(PropertiesService.getScriptProperties().getProperty("WEBAPP_BASE_URL") || "").trim();
    } catch (e) {}
    return {
      ok: true,
      configured: creds.configured,
      client_id: creds.client_id,
      has_secret: !!creds.client_secret,
      redirect_uri: baseUrl,
      custom_base_url: customBase,
      workspace_available: !!wsEmail,
      workspace_email: wsEmail
    };
  } catch (err) {
    console.error("apiGetGoogleAuthConfig err:", err);
    return { error: "Không tải được cấu hình Google: " + String(err && err.message ? err.message : err) };
  }
}

function apiSaveGoogleAuthConfig(p) {
  try {
    p = p || {};
    var auth = requireAdmin_(p);
    if (auth.error) return auth;
    var props = PropertiesService.getScriptProperties();
    if (p.clear === true || p.clear === "true") {
      props.deleteProperty("GOOGLE_OAUTH_CLIENT_ID");
      props.deleteProperty("GOOGLE_OAUTH_CLIENT_SECRET");
      writeAuditLog_("he_thong", "CLEAR_GOOGLE_OAUTH", "GOOGLE_OAUTH", "Đã xóa cấu hình Google OAuth", null, null);
      return { ok: true, configured: false, message: "Đã xóa cấu hình đăng nhập Google OAuth" };
    }
    var clientId = String(p.client_id || "").trim();
    var clientSecret = String(p.client_secret || "").trim();
    var customBase = String(p.webapp_base_url || "").trim();
    if (!clientId) return { error: "Vui lòng nhập Google OAuth Client ID" };
    if (customBase && !/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/i.test(customBase)) {
      return { error: "Web App Base URL phải có dạng https://script.google.com/macros/s/.../exec" };
    }
    var existingSecret = String(props.getProperty("GOOGLE_OAUTH_CLIENT_SECRET") || "").trim();
    if (!clientSecret && !existingSecret) {
      return { error: "Vui lòng nhập Google OAuth Client Secret" };
    }
    props.setProperty("GOOGLE_OAUTH_CLIENT_ID", clientId);
    if (clientSecret) props.setProperty("GOOGLE_OAUTH_CLIENT_SECRET", clientSecret);
    if (customBase) props.setProperty("WEBAPP_BASE_URL", customBase.split("?")[0].split("#")[0]);
    else if (p.webapp_base_url !== undefined) props.deleteProperty("WEBAPP_BASE_URL");
    writeAuditLog_("he_thong", "UPDATE_GOOGLE_OAUTH", "GOOGLE_OAUTH", "Cập nhật cấu hình đăng nhập Google OAuth", null, { client_id: clientId, has_secret: true });
    return {
      ok: true,
      configured: true,
      redirect_uri: getWebAppBaseUrl_(),
      message: "Đã lưu cấu hình đăng nhập bằng tài khoản Google!"
    };
  } catch (err) {
    console.error("apiSaveGoogleAuthConfig err:", err);
    return { error: "Không lưu được cấu hình Google: " + String(err && err.message ? err.message : err) };
  }
}

function buildStaffObjFromRow_(t, row) {
  var obj = {};
  for (var c = 0; c < t.head.length; c++) {
    obj[normKey_(t.head[c])] = row[c];
  }
  return obj;
}

function authenticateVerifiedGoogleEmail_(verifiedEmail, remember) {
  ensureDatabaseSchema_();
  var email = normEmail_(verifiedEmail);
  if (!isValidEmail_(email)) {
    return {
      error_code: "OAUTH_ERROR",
      error: "Không xác thực được địa chỉ email Google."
    };
  }
  var t = readTable_("DB_NHAN_VIEN");
  var cEmail = colOf_(t, "email");
  var cDx = colOf_(t, "da_xoa");
  var idx = -1;
  for (var i = 0; i < t.values.length; i++) {
    var dx = cDx >= 0 ? t.values[i][cDx] : false;
    if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
    if (cEmail >= 0 && normEmail_(t.values[i][cEmail]) === email) {
      idx = i;
      break;
    }
  }
  if (idx < 0) {
    return {
      error_code: "NOT_FOUND",
      attempted_email: email,
      error: "Email " + email + " chưa được cấp quyền truy cập Accounting Center. Vui lòng liên hệ Quản trị viên."
    };
  }

  var row = t.values[idx].slice();
  var staffObj = buildStaffObjFromRow_(t, row);
  var roleCodeRaw = String(staffObj.role_code || "").trim().toUpperCase();
  var hasPass = !!String(staffObj.password_hash || "").trim();
  var authStatusRaw = String(staffObj.auth_status || "").trim().toUpperCase();
  var hasInvite = !!String(staffObj.invite_token_hash || "").trim();

  // Chỉ cho phép email đã được phân quyền (có role_code / đã kích hoạt / đang chờ kích hoạt)
  if (!roleCodeRaw && !hasPass && authStatusRaw !== "ACTIVE" && authStatusRaw !== "PENDING" && !hasInvite) {
    return {
      error_code: "NO_RBAC",
      attempted_email: email,
      error: "Email " + email + " chưa được phân quyền trong hệ thống. Vui lòng liên hệ Quản trị viên."
    };
  }
  if (staffObj.is_active === false || String(staffObj.is_active).toUpperCase() === "FALSE") {
    return {
      error_code: "LOCKED",
      attempted_email: email,
      error: "Tài khoản " + email + " đang bị khóa. Vui lòng liên hệ Quản trị viên."
    };
  }
  var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
  if (computeStaffStatus_(staffObj, todayIso) === "NGHI_VIEC") {
    return {
      error_code: "RESIGNED",
      attempted_email: email,
      error: "Nhân viên sử dụng email " + email + " đã nghỉ việc nên không thể đăng nhập."
    };
  }

  var roleCode = roleCodeRaw || "SALE";
  var perms = buildEffectivePermissions_(roleCode, staffObj.permissions_json);
  var isActivated = hasPass || authStatusRaw === "ACTIVE";

  // Nếu nhân viên đang ở trạng thái PENDING (được phân quyền nhưng chưa xác nhận quyền), yêu cầu xác nhận quyền trước khi vào
  if (!isActivated) {
    var gAccToken = generateAuthToken_().slice(0, 40);
    getScriptCache_().put(
      "gacc|" + gAccToken,
      JSON.stringify({
        staff_id: String(staffObj.id || ""),
        ma_nv: String(staffObj.ma_nv || ""),
        email: email,
        remember: !!remember
      }),
      600
    );
    return {
      ok: true,
      needs_accept: true,
      purpose: "GOOGLE_ACCEPT",
      google_accept_token: gAccToken,
      ho_ten: String(staffObj.ho_ten || ""),
      ma_nv: String(staffObj.ma_nv || ""),
      email: email,
      role_code: roleCode,
      role_label: getRoleLabel_(roleCode),
      permissions_summary: buildPermissionsSummaryList_(roleCode, perms),
      remember: !!remember
    };
  }

  var resolvedUser = String(staffObj.username || email).trim().toLowerCase();
  var userObj = {
    user_id: String(staffObj.id || staffObj.ma_nv || email || resolvedUser || ""),
    ma_nv: String(staffObj.ma_nv || ""),
    ho_ten: String(staffObj.ho_ten || email),
    email: email,
    chuc_danh: String(staffObj.chuc_danh || "Nhân viên"),
    avatar_url: String(staffObj.avatar_url || "").trim(),
    username: resolvedUser,
    role_code: roleCode,
    permissions: perms
  };

  var sessGoogle = createSessionToken_(userObj, !!remember);
  var token = sessGoogle.token;
  userObj = sessGoogle.user;

  try {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) {
      try {
        var t2 = readTable_("DB_NHAN_VIEN");
        var idx2 = findRowIdx_(t2, "id", staffObj.id);
        if (idx2 < 0) idx2 = idx;
        if (idx2 >= 0 && idx2 < t2.values.length) {
          var row2 = t2.values[idx2].slice();
          setCol_(t2, row2, "last_login", new Date());
          t2.sh.getRange(idx2 + 2, 1, 1, t2.head.length).setValues([row2]);
          bumpVer_("DB_NHAN_VIEN");
        }
      } finally {
        lock.releaseLock();
      }
    }
  } catch (eLoginTs) {}

  writeAuditLog_("he_thong", "LOGIN_GOOGLE", userObj.user_id, "Đăng nhập bằng Google: " + email, null, { role_code: roleCode });

  return {
    ok: true,
    token: token,
    remember: !!remember,
    user: userObj,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_
  };
}

function apiGetGoogleLoginUrl(p) {
  p = p || {};
  ensureDatabaseSchema_();
  if (!hasAnyConfiguredAccount_()) {
    return { error: "Hệ thống chưa khởi tạo tài khoản Quản trị viên đầu tiên." };
  }
  var remember = p.remember === true || p.remember === "true";
  var creds = getGoogleOAuthCreds_();
  if (creds.configured) {
    var redirectUri = getWebAppBaseUrl_();
    if (!redirectUri) {
      return { error: "Không xác định được URL Web App (/exec) để cấu hình chuyển hướng Google OAuth." };
    }
    var state = "gauth_" + generateAuthToken_().slice(0, 32);
    getScriptCache_().put("gauth_st|" + state, JSON.stringify({ remember: remember, ts: Date.now() }), 600);
    var authUrl = "https://accounts.google.com/o/oauth2/v2/auth" +
      "?client_id=" + encodeURIComponent(creds.client_id) +
      "&redirect_uri=" + encodeURIComponent(redirectUri) +
      "&response_type=code" +
      "&scope=" + encodeURIComponent("openid email profile") +
      "&state=" + encodeURIComponent(state) +
      "&prompt=select_account";
    return { ok: true, mode: "oauth", auth_url: authUrl };
  }
  var wsEmail = getActiveGoogleEmailSafe_();
  if (wsEmail) {
    var wsRes = authenticateVerifiedGoogleEmail_(wsEmail, remember);
    if (wsRes.error) return wsRes;
    wsRes.mode = "workspace";
    return wsRes;
  }
  return { error: "Chưa cấu hình Google OAuth Client ID. Quản trị viên hãy đăng nhập và vào Hệ thống -> Đăng nhập Google để thiết lập (chỉ 1 lần)." };
}

function stashGoogleAuthHandoff_(payload) {
  var handoff = generateAuthToken_().slice(0, 32);
  try {
    getScriptCache_().put("gauth_res|" + handoff, JSON.stringify(payload || {}), 180);
  } catch (e) {}
  return handoff;
}

function handleGoogleOAuthCallback_(e) {
  try {
    var params = (e && e.parameter) || {};
    var state = String(params.state || "").trim();
    var cache = getScriptCache_();
    var stateRaw = state ? cache.get("gauth_st|" + state) : null;
    if (state) {
      try { cache.remove("gauth_st|" + state); } catch (eRm) {}
    }
    if (!stateRaw) {
      return stashGoogleAuthHandoff_({ error: "Phiên xác thực Google không hợp lệ hoặc đã hết hạn. Vui lòng thử đăng nhập lại." });
    }
    var stateObj = {};
    try { stateObj = JSON.parse(stateRaw) || {}; } catch (eJs) {}

    if (params.error) {
      var isCancelled = String(params.error) === "access_denied";
      var errMsg = isCancelled
        ? "Bạn đã hủy đăng nhập bằng tài khoản Google."
        : ("Google từ chối đăng nhập (" + String(params.error) + ").");
      return stashGoogleAuthHandoff_({
        error_code: isCancelled ? "CANCELLED" : "OAUTH_ERROR",
        error: errMsg
      });
    }
    var code = String(params.code || "").trim();
    if (!code) {
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Thiếu mã xác thực từ Google. Vui lòng thử lại." });
    }
    var creds = getGoogleOAuthCreds_();
    if (!creds.configured) {
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Hệ thống chưa cấu hình Google OAuth Client ID/Secret." });
    }
    var redirectUri = getWebAppBaseUrl_();
    var tokResp = UrlFetchApp.fetch("https://oauth2.googleapis.com/token", {
      method: "post",
      contentType: "application/x-www-form-urlencoded",
      payload: {
        code: code,
        client_id: creds.client_id,
        client_secret: creds.client_secret,
        redirect_uri: redirectUri,
        grant_type: "authorization_code"
      },
      muteHttpExceptions: true
    });
    var tokCode = tokResp.getResponseCode();
    var tokJson = {};
    try { tokJson = JSON.parse(tokResp.getContentText() || "{}"); } catch (eT) {}
    if (tokCode < 200 || tokCode >= 300 || !tokJson.access_token) {
      var tokErr = tokJson.error_description || tokJson.error || ("HTTP " + tokCode);
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Không đổi được mã xác thực Google (" + tokErr + "). Kiểm tra lại Client Secret & Redirect URI." });
    }

    var uiResp = UrlFetchApp.fetch("https://openidconnect.googleapis.com/v1/userinfo", {
      method: "get",
      headers: { Authorization: "Bearer " + tokJson.access_token },
      muteHttpExceptions: true
    });
    var uiCode = uiResp.getResponseCode();
    var uiJson = {};
    try { uiJson = JSON.parse(uiResp.getContentText() || "{}"); } catch (eU) {}
    if (uiCode < 200 || uiCode >= 300 || !uiJson.email) {
      return stashGoogleAuthHandoff_({ error_code: "OAUTH_ERROR", error: "Không lấy được thông tin email từ Google." });
    }
    if (uiJson.email_verified === false || String(uiJson.email_verified).toLowerCase() === "false") {
      return stashGoogleAuthHandoff_({
        error_code: "EMAIL_UNVERIFIED",
        attempted_email: normEmail_(uiJson.email),
        error: "Email Google của bạn chưa được xác minh."
      });
    }

    var authRes = authenticateVerifiedGoogleEmail_(uiJson.email, !!stateObj.remember);
    return stashGoogleAuthHandoff_(authRes);
  } catch (err) {
    console.error("handleGoogleOAuthCallback_ err:", err);
    return stashGoogleAuthHandoff_({ error: "Lỗi xử lý đăng nhập Google: " + String(err && err.message ? err.message : err) });
  }
}

function apiConsumeGoogleAuth(p) {
  p = p || {};
  var code = String(p.code || "").trim();
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(code)) {
    return { error: "Mã xác thực Google không hợp lệ." };
  }
  var cache = getScriptCache_();
  var raw = cache.get("gauth_res|" + code);
  try { cache.remove("gauth_res|" + code); } catch (e) {}
  if (!raw) {
    return { error: "Phiên đăng nhập Google đã hết hạn. Vui lòng thử lại." };
  }
  try {
    var parsed = JSON.parse(raw);
    if (parsed && parsed.ok && parsed.token && parsed.user) {
      persistSessionUser_(parsed.token, parsed.user);
    }
    return parsed;
  } catch (eP) {
    return { error: "Không đọc được kết quả đăng nhập Google." };
  }
}

function apiCompleteGoogleAccept(p) {
  p = p || {};
  ensureDatabaseSchema_();
  var rawToken = String(p.token || "").trim();
  var accepted = p.accepted_permissions === true || p.accepted_permissions === "true";
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(rawToken)) {
    return { error: "Phiên xác nhận quyền không hợp lệ hoặc đã hết hạn." };
  }
  if (!accepted) {
    return { error: "Vui lòng tích xác nhận chấp nhận vai trò và phạm vi phân quyền trước khi vào hệ thống." };
  }
  var cache = getScriptCache_();
  var accRaw = cache.get("gacc|" + rawToken);
  if (!accRaw) {
    return { error: "Phiên xác nhận quyền đã hết hạn. Vui lòng bấm 'Đăng nhập bằng tài khoản Google' lại." };
  }
  var accObj = {};
  try { accObj = JSON.parse(accRaw) || {}; } catch (eJs) {}
  var email = normEmail_(accObj.email);
  if (!isValidEmail_(email)) {
    return { error: "Không xác định được email xác nhận." };
  }

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: "Hệ thống đang bận, vui lòng thử lại." };
  try {
    var t = readTable_("DB_NHAN_VIEN");
    var cEmail = colOf_(t, "email");
    var cDx = colOf_(t, "da_xoa");
    var idx = -1;
    for (var i = 0; i < t.values.length; i++) {
      var dx = cDx >= 0 ? t.values[i][cDx] : false;
      if (dx === true || String(dx).toUpperCase() === "TRUE") continue;
      if (cEmail >= 0 && normEmail_(t.values[i][cEmail]) === email) {
        idx = i;
        break;
      }
    }
    if (idx < 0) return { error: "Không tìm thấy tài khoản nhân viên." };

    var row = t.values[idx].slice();
    var actV = row[colOf_(t, "is_active")];
    if (actV === false || String(actV).toUpperCase() === "FALSE") {
      return { error: "Tài khoản này đang bị khóa. Vui lòng liên hệ Quản trị viên." };
    }
    var staffObj = buildStaffObjFromRow_(t, row);
    var todayIso = Utilities.formatDate(new Date(), TZ_, "yyyy-MM-dd");
    if (computeStaffStatus_(staffObj, todayIso) === "NGHI_VIEC") {
      return { error: "Nhân viên này đã nghỉ việc nên không thể đăng nhập." };
    }

    var now = new Date();
    var roleCode = String(row[colOf_(t, "role_code")] || "SALE").trim().toUpperCase();
    var perms = buildEffectivePermissions_(roleCode, row[colOf_(t, "permissions_json")]);
    if (!String(row[colOf_(t, "username")] || "").trim()) {
      setCol_(t, row, "username", email);
    }
    setCol_(t, row, "auth_status", "ACTIVE");
    if (!String(row[colOf_(t, "accepted_at")] || "").trim()) {
      setCol_(t, row, "accepted_at", now);
    }
    setCol_(t, row, "invite_token_hash", "");
    setCol_(t, row, "invite_purpose", "");
    setCol_(t, row, "invite_expires_at", "");
    setCol_(t, row, "last_login", now);
    setCol_(t, row, "sua_luc", now);
    setCol_(t, row, "sua_boi", email);
    t.sh.getRange(idx + 2, 1, 1, t.head.length).setValues([row]);
    bumpVer_("DB_NHAN_VIEN");

    try { cache.remove("gacc|" + rawToken); } catch (eRm) {}

    var userObj = {
      user_id: String(row[colOf_(t, "id")] || row[colOf_(t, "ma_nv")] || email || ""),
      ma_nv: String(row[colOf_(t, "ma_nv")] || ""),
      ho_ten: String(row[colOf_(t, "ho_ten")] || email),
      email: email,
      chuc_danh: String(row[colOf_(t, "chuc_danh")] || "Nhân viên"),
      avatar_url: colOf_(t, "avatar_url") >= 0 ? String(row[colOf_(t, "avatar_url")] || "").trim() : "",
      username: String(row[colOf_(t, "username")] || email).trim().toLowerCase(),
      role_code: roleCode,
      permissions: perms
    };
    var remember = !!accObj.remember;
    var sessGAcc = createSessionToken_(userObj, remember);
    var token = sessGAcc.token;
    userObj = sessGAcc.user;

    writeAuditLog_("nhan_vien", "ACTIVATE_GOOGLE", userObj.user_id, "Xác nhận quyền & kích hoạt bằng Google: " + email, null, { email: email, role_code: roleCode, accepted_at: now.toISOString() });

    return {
      ok: true,
      token: token,
      remember: remember,
      user: userObj,
      permissions_def: PERMISSION_MODULES_,
      role_presets: ROLE_PRESETS_,
      message: "Đã xác nhận phân quyền & đăng nhập bằng Google!"
    };
  } finally {
    lock.releaseLock();
  }
}
