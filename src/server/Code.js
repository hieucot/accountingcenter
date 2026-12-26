/*****************************************************
 * ACCOUNTING CENTER — Google Apps Script Web App
 * Version: 2.0.0
 *****************************************************/

var APP_VERSION = "2.0.0";
var APP_BUILD_DATE = "2026-12-26";
var SPREADSHEET_ID = "1c1vsa12i7doVj6dpihAUITcDePYttDXhJrUkVJy19MY";
var DEFAULT_WEBAPP_EXEC_URL_ = "https://script.google.com/macros/s/AKfycbzwqpNmcWTKT6MDMhwNaM1XqbM771JUoo_YKd6fgFbDC3oNjxxZZf_a_pjwoGKCG2aiNQ/exec";
var TZ_ = "Asia/Ho_Chi_Minh";

function doGet(e) {
  if (e && e.parameter && e.parameter.api) {
    try {
      ensureDatabaseSchema_();
      if (hasAnyConfiguredAccount_()) {
        var apiAuth = requirePermission_({ _session_token: e.parameter.token || "" }, "he_thong", "view_audit");
        if (apiAuth.error) {
          return ContentService.createTextOutput(JSON.stringify({ ok: false, error: apiAuth.error, auth_required: !!apiAuth.auth_required }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      var act = e.parameter.api;
      var ss = getSs_();
      var res = { ok: true, act: act };

      if (act === "inspectSheets") {
        res.sheets = ss.getSheets().map(function (s) {
          return { name: s.getName(), rows: s.getLastRow(), cols: s.getLastColumn() };
        });
      } else if (act === "sampleSheet") {
        var shName = e.parameter.name;
        var sh = ss.getSheetByName(shName);
        if (!sh) {
          res = { ok: false, error: "Sheet not found: " + shName };
        } else {
          var numRows = Math.min(sh.getLastRow(), 10);
          var numCols = Math.min(sh.getLastColumn(), 30);
          if (numRows > 0 && numCols > 0) {
            res.data = sh.getRange(1, 1, numRows, numCols).getValues();
          } else {
            res.data = [];
          }
        }
      } else if (act === "testInvoices") {
        res.data = apiGetInvoices(e.parameter);
      } else if (act === "runMigration") {
        res.result = migrateDsToDb_();
      }

      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err && err.stack ? err.stack : err) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  try {
    ensureDatabaseSchema_();
  } catch (err) {
    console.error("doGet schema init err:", err);
  }
  var t = HtmlService.createTemplateFromFile("client/Index");
  var authLinkAction = "";
  var authLinkToken = "";
  var googleAuthCode = "";
  if (e && e.parameter) {
    if (e.parameter.state && String(e.parameter.state).indexOf("gauth_") === 0) {
      googleAuthCode = handleGoogleOAuthCallback_(e);
    } else if (e.parameter.invite) {
      var invTok = String(e.parameter.invite || "").trim();
      if (/^[A-Za-z0-9_-]{12,128}$/.test(invTok)) {
        authLinkAction = "INVITE";
        authLinkToken = invTok;
      }
    } else if (e.parameter.reset) {
      var rstTok = String(e.parameter.reset || "").trim();
      if (/^[A-Za-z0-9_-]{12,128}$/.test(rstTok)) {
        authLinkAction = "RESET";
        authLinkToken = rstTok;
      }
    }
  }
  var companyLogoUrl = "";
  var companyName = "Accounting Center";
  try {
    var dnList = getSheetObjects_("DB_THONG_TIN_DN") || [];
    var dnDef = dnList.filter(function (x) {
      return x.mac_dinh === true || String(x.mac_dinh).toUpperCase() === "TRUE";
    })[0] || dnList[0];
    if (dnDef) {
      var rawLogo = String(dnDef.logo_url || "").trim();
      if (/^https?:\/\//i.test(rawLogo)) companyLogoUrl = rawLogo;
      var rawName = String(dnDef.ten_cong_ty || "").trim();
      if (rawName) companyName = rawName;
    }
  } catch (dnErr) {}
  var companyFaviconUrl = buildGasFaviconUrl_(companyLogoUrl);
  t.authLinkAction = authLinkAction;
  t.authLinkToken = authLinkToken;
  t.googleAuthCode = googleAuthCode;
  t.appVersion = APP_VERSION;
  t.appBuildDate = APP_BUILD_DATE;
  t.companyLogoUrl = companyLogoUrl;
  t.companyFaviconUrl = companyFaviconUrl;
  t.companyName = companyName;
  var htmlOut = t.evaluate()
    .setTitle("ACCOUNTING CENTER")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
  try {
    if (companyFaviconUrl) {
      htmlOut.setFaviconUrl(companyFaviconUrl);
    }
  } catch (favErr) {}
  return htmlOut;
}

/** Chuẩn hóa URL logo thành URL kết thúc bằng đuôi ảnh (.png/.ico) để Apps Script setFaviconUrl chấp nhận */
function buildGasFaviconUrl_(rawUrl) {
  var u = String(rawUrl || "").trim();
  if (!/^https?:\/\//i.test(u)) return "";
  var mId = u.match(/[?&]id=([a-zA-Z0-9_-]+)/) || u.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (mId && /(?:drive\.google\.com|googleusercontent\.com)/i.test(u)) {
    return "https://lh3.googleusercontent.com/d/" + mId[1] + "=s64#.png";
  }
  if (/\.(png|ico|gif|jpe?g|webp|svg)(?:[?#].*)?$/i.test(u)) {
    return u;
  }
  return u + (u.indexOf("#") >= 0 ? "" : "#.png");
}




function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ===== API ===== */

function apiPing() {
  try { ensureDatabaseSchema_(); } catch (e) {}
  return { ok: true, mode: "live", version: APP_VERSION, build_date: APP_BUILD_DATE };
}

function apiInitDatabaseSchema() {
  return ensureDatabaseSchema_();
}

/** Gom dữ liệu khởi tạo (session + company profile + options) trong 1 lần gọi. */
function getDbVersionsMap_() {
  var names = [
    "DB_GIAO_DICH", "DB_KHACH_HANG", "DB_NHAN_VIEN", "DB_CHI_PHI",
    "DB_TAI_KHOAN", "DB_NHOM_KH", "DB_DANH_MUC_CHI_PHI",
    "DB_TAI_KHOAN_KH", "DB_PHI_DV", "DB_HOA_HONG", "DB_PHAN_CONG",
    "DB_THONG_BAO", "DB_THONG_BAO_STATE", "DB_CONG_VIEC", "DB_MAU_CONG_VIEC"
  ];
  var keys = names.map(function (n) { return "ver|" + n; });
  var cache = getScriptCache_();
  var fetched = {};
  try { fetched = cache.getAll(keys) || {}; } catch (e) {}
  var out = {};
  names.forEach(function (n, idx) {
    var v = fetched[keys[idx]];
    if (!v) v = cacheVer_(n);
    out[n] = String(v);
  });
  return out;
}

function apiGetDbVersions(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  return { ok: true, versions: getDbVersionsMap_() };
}

function apiBootstrap(params) {
  var auth = requireAuth_(params);
  if (auth.error) return auth;
  var tok = String((params && params._session_token) || auth.user.token || "").trim();
  var freshUser = refreshSessionUserFromSheet_(auth.user, tok);
  var cpRes = apiGetCompanyProfile(params);
  var opts = apiGetOptions(params);
  return {
    ok: true,
    user: freshUser,
    company_profile: cpRes && cpRes.data ? cpRes.data : null,
    options: opts && !opts.error ? opts : null,
    permissions_def: PERMISSION_MODULES_,
    role_presets: ROLE_PRESETS_,
    versions: getDbVersionsMap_()
  };
}
