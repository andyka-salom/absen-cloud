// ============================================================
// PRAKTIK KOMPUTASI AWAN — API Contract Simple v1  [FIXED]
// FIX: sheetToObjects & findRow sekarang mendeteksi baris header
//      yang benar, meski sheet punya 1-2 baris judul/deskripsi di atas.
// ============================================================

const SHEETS = {
  USERS:"users", SESSIONS:"sessions", TOKENS:"tokens",
  PRESENCE:"presence", ACCEL:"accel", GPS:"gps",
};
const TOKEN_TTL_MS   = 5 * 60 * 1000;
const SESSION_TTL_MS = 8 * 60 * 60 * 1000;
const COURSE_ID      = "cloud-101";

// ──────────────────────────────────────────
// ENTRY POINT
// ──────────────────────────────────────────
function doGet(e) {
  const out = handle(e);
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const out = handle(e);
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function handle(e) {
  try {
    const params = e.parameter || {};
    const rawPath = params.path || (e.pathInfo || "");
    const path    = decodeURIComponent(rawPath).replace(/^\/+/, "").trim();

    let data = {};
    if (e.postData && e.postData.contents) {
      try { data = JSON.parse(e.postData.contents); } catch(_) {}
    }
    if (params.data) {
      try { const d = JSON.parse(decodeURIComponent(params.data)); data = { ...d, ...data }; } catch(_) {}
    }
    Object.keys(params).forEach(k => {
      if (k !== "path" && k !== "data" && !(k in data)) data[k] = params[k];
    });

    const auth = data._t || data._auth_token || params._t || params._auth_token || "";
    return route(path, params, auth, data);
  } catch(err) {
    return { ok: false, error: "server_error: " + err.message };
  }
}

// ──────────────────────────────────────────
// ROUTER
// ──────────────────────────────────────────
function route(path, params, auth, data) {
  if (!path) return { ok: false, error: "missing path. gunakan ?path=auth/login" };

  const routes = {
    "auth/register":         () => register(data),
    "auth/login":            () => login(data),
    "auth/logout":           () => logout(auth),
    "auth/me":               () => withRole(auth, null, s => getMe(s)),
    "presence/qr/generate":  () => withRole(auth, ["dosen","admin"], s => generateQR(data, s)),
    "presence/checkin":      () => withRole(auth, ["mahasiswa","dosen","admin"], s => checkIn(data, s)),
    "presence/status":       () => withRole(auth, null, s => getPresenceStatus(data, s)),
    "presence/list":         () => withRole(auth, ["dosen","admin"], () => listPresence(data)),
    "presence/sessions":     () => withRole(auth, ["dosen","admin"], () => listSessions()),
    "telemetry/accel":       () => withRole(auth, ["mahasiswa","dosen","admin"], s => postAccel(data, s)),
    "telemetry/accel/latest":() => withRole(auth, null, s => getAccelLatest(data, s)),
    "telemetry/gps":         () => withRole(auth, ["mahasiswa","dosen","admin"], s => postGPS(data, s)),
    "telemetry/gps/latest":  () => withRole(auth, null, s => getGPSLatest(data, s)),
    "telemetry/gps/history": () => withRole(auth, null, s => getGPSHistory(data, s)),
    "admin/users":           () => withRole(auth, ["admin"], () => data.name ? adminCreateUser(data) : listUsers()),
    "admin/users/update":    () => withRole(auth, ["admin"], () => adminUpdateUser(data)),
    "debug":                 () => ({ ok: true, data: { path, params, dataKeys: Object.keys(data) } }),
    // ── DEBUG KHUSUS: cek isi sheet users ──
    "debug/users":           () => debugUsers(),
  };

  const handler = routes[path];
  if (!handler) return { ok: false, error: "endpoint_not_found: '" + path + "'" };
  return handler();
}

// ──────────────────────────────────────────
// HELPERS — FIXED
// ──────────────────────────────────────────
function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh   = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const hdrs = {
      users:    ["user_id","name","email","password_hash","role","nim_nip","created_at","active"],
      sessions: ["session_token","user_id","role","created_at","expires_at","active"],
      tokens:   ["qr_token","course_id","session_id","expires_at","created_by","created_at"],
      presence: ["presence_id","user_id","name","nim_nip","device_id","course_id","session_id","qr_token","ts","lat","lng","accuracy_m"],
      accel:    ["device_id","user_id","ts_batch","t","x","y","z"],
      gps:      ["device_id","user_id","ts","lat","lng","accuracy_m"],
    };
    if (hdrs[name]) {
      sh.appendRow(hdrs[name]);
      sh.getRange(1,1,1,hdrs[name].length).setFontWeight("bold").setBackground("#0d0d0d").setFontColor("#ffffff");
    }
  }
  return sh;
}

// ── KUNCI FIX: Deteksi baris header yang benar ──
// Sheet bisa punya 1-2 baris judul/deskripsi SEBELUM baris header kolom.
// Baris header kolom dikenali karena:
//   1. Semua karakter ASCII (tidak ada emoji/unicode)
//   2. Panjang nilai < 50 karakter
//   3. Minimal 2 kolom berisi nilai
function findHeaderRowIndex(d) {
  for (let i = 0; i < Math.min(d.length, 6); i++) {
    const cell = String(d[i][0] || "").trim();
    if (!cell) continue;
    // Cek apakah sel pertama adalah ASCII murni (nama kolom, bukan judul berisi emoji/spasi)
    const isAscii      = /^[a-zA-Z0-9_\-]+$/.test(cell);
    const isShortEnough = cell.length <= 40;
    // Hitung berapa banyak kolom terisi di baris ini
    const filledCols   = d[i].filter(c => c !== null && String(c).trim() !== "").length;
    if (isAscii && isShortEnough && filledCols >= 2) {
      return i;
    }
  }
  return 0; // fallback
}

// sheetToObjects dengan header detection
function sheetToObjects(sh) {
  const d  = sh.getDataRange().getValues();
  if (d.length < 2) return [];
  const hi = findHeaderRowIndex(d);
  const h  = d[hi].map(k => String(k).trim());
  return d.slice(hi + 1)
    .filter(row => row[0] !== null && String(row[0]).trim() !== "")
    .map(row => {
      const o = {};
      h.forEach((k, i) => { o[k] = row[i]; });
      return o;
    });
}

// findRow dengan header detection
function findRow(sh, col, val) {
  const d  = sh.getDataRange().getValues();
  const hi = findHeaderRowIndex(d);
  const h  = d[hi].map(k => String(k).trim());
  const ci = h.indexOf(col);
  if (ci < 0) return null;
  for (let i = hi + 1; i < d.length; i++) {
    if (d[i][0] === null || String(d[i][0]).trim() === "") continue;
    if (String(d[i][ci]) === String(val)) {
      return { row: i + 1, data: d[i], headers: h };
    }
  }
  return null;
}

function nowISO()   { return new Date().toISOString(); }
function uid()      { return Utilities.getUuid().replace(/-/g,"").substring(0,12).toUpperCase(); }
function hash(s)    {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)
    .map(b => ("0"+(b & 0xFF).toString(16)).slice(-2)).join("");
}

// ── DEBUG: lihat raw sheet users tanpa transformasi ──
function debugUsers() {
  const sh = getSheet(SHEETS.USERS);
  const d  = sh.getDataRange().getValues();
  const hi = findHeaderRowIndex(d);
  return {
    ok: true,
    data: {
      total_rows: d.length,
      detected_header_row_index: hi,
      header_row: d[hi],
      first_data_row: d[hi + 1] || null,
      parsed_users: sheetToObjects(sh).map(r => ({ ...r, password_hash: "***" })),
    }
  };
}

// ──────────────────────────────────────────
// AUTH MIDDLEWARE
// ──────────────────────────────────────────
function resolveSession(token) {
  if (!token) return null;
  const f = findRow(getSheet(SHEETS.SESSIONS), "session_token", token);
  if (!f) return null;
  const o = {}; f.headers.forEach((h,i) => { o[h] = f.data[i]; });
  if (o.active !== true && String(o.active).toUpperCase() !== "TRUE") return null;
  if (new Date(o.expires_at) < new Date()) return null;
  return o;
}

function withRole(token, allowed, fn) {
  const s = resolveSession(token);
  if (!s) return { ok: false, error: "unauthorized: sesi tidak valid atau sudah expired" };
  if (allowed && !allowed.includes(s.role))
    return { ok: false, error: "forbidden: butuh role " + allowed.join("/") };
  return fn(s);
}

// ──────────────────────────────────────────
// AUTH
// ──────────────────────────────────────────
function register(d) {
  for (const f of ["name","email","password","role"])
    if (!d[f]) return { ok: false, error: "missing_field: " + f };
  const role = String(d.role).toLowerCase();
  if (!["mahasiswa","dosen","admin"].includes(role)) return { ok: false, error: "invalid_role" };
  if (role === "mahasiswa" && !d.nim) return { ok: false, error: "missing_field: nim" };
  if (role === "dosen"     && !d.nip) return { ok: false, error: "missing_field: nip" };

  const sh   = getSheet(SHEETS.USERS);
  const rows = sheetToObjects(sh);
  if (rows.find(r => r.email === d.email)) return { ok: false, error: "email_taken" };

  const nimNip = role === "mahasiswa" ? String(d.nim) : role === "dosen" ? String(d.nip) : "ADMIN";
  if (role === "mahasiswa" && rows.find(r => String(r.nim_nip) === nimNip && r.role === "mahasiswa"))
    return { ok: false, error: "nim_taken" };

  const uid_ = (role === "mahasiswa" ? "MHS" : role === "dosen" ? "DSN" : "ADM") + "-" + uid();
  sh.appendRow([uid_, d.name, d.email, hash(d.password), role, nimNip, nowISO(), true]);
  return { ok: true, data: { user_id: uid_, name: d.name, role, nim_nip: nimNip } };
}

function login(d) {
  if (!d.email || !d.password) return { ok: false, error: "missing_field: email/password" };
  const rows = sheetToObjects(getSheet(SHEETS.USERS));
  const user = rows.find(r =>
    r.email === d.email &&
    (r.active === true || String(r.active).toUpperCase() === "TRUE")
  );
  if (!user) return { ok: false, error: "user_not_found" };
  if (user.password_hash !== hash(d.password)) return { ok: false, error: "wrong_password" };
  const tok = uid() + uid();
  const exp = new Date(Date.now() + SESSION_TTL_MS).toISOString();
  getSheet(SHEETS.SESSIONS).appendRow([tok, user.user_id, user.role, nowISO(), exp, true]);
  return {
    ok: true,
    data: {
      session_token: tok,
      expires_at: exp,
      user: { user_id: user.user_id, name: user.name, email: user.email, role: user.role, nim_nip: user.nim_nip }
    }
  };
}

function logout(token) {
  if (!token) return { ok: false, error: "missing token" };
  const f = findRow(getSheet(SHEETS.SESSIONS), "session_token", token);
  if (!f) return { ok: false, error: "session_not_found" };
  getSheet(SHEETS.SESSIONS).getRange(f.row, f.headers.indexOf("active") + 1).setValue(false);
  return { ok: true, data: { message: "logged out" } };
}

function getMe(s) {
  const f = findRow(getSheet(SHEETS.USERS), "user_id", s.user_id);
  if (!f) return { ok: false, error: "user_not_found" };
  const o = {}; f.headers.forEach((h,i) => { o[h] = f.data[i]; }); delete o.password_hash;
  return { ok: true, data: o };
}

// ──────────────────────────────────────────
// ADMIN
// ──────────────────────────────────────────
function adminCreateUser(d) { return register(d); }

function listUsers() {
  return {
    ok: true,
    data: sheetToObjects(getSheet(SHEETS.USERS))
      .map(r => { const c = { ...r }; delete c.password_hash; return c; })
  };
}

function adminUpdateUser(d) {
  if (!d.user_id) return { ok: false, error: "missing_field: user_id" };
  const f = findRow(getSheet(SHEETS.USERS), "user_id", d.user_id);
  if (!f) return { ok: false, error: "user_not_found" };
  if (d.active !== undefined)
    getSheet(SHEETS.USERS).getRange(f.row, f.headers.indexOf("active") + 1).setValue(d.active);
  return { ok: true, data: { message: "updated" } };
}

// ──────────────────────────────────────────
// MODULE 1: QR
// ──────────────────────────────────────────
function generateQR(d, s) {
  const now = new Date();
  const tok = "TKN-" + uid().substring(0, 6);
  const sid = "SESI-" + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMdd-HHmm");
  const exp = new Date(now.getTime() + TOKEN_TTL_MS).toISOString();
  getSheet(SHEETS.TOKENS).appendRow([tok, COURSE_ID, sid, exp, s.user_id, now.toISOString()]);
  return { ok: true, data: { qr_token: tok, course_id: COURSE_ID, session_id: sid, expires_at: exp, label: d.label || sid } };
}

function checkIn(d, s) {
  if (!d.qr_token) return { ok: false, error: "missing_field: qr_token" };
  d.ts = d.ts || nowISO();

  const uRow = findRow(getSheet(SHEETS.USERS), "user_id", s.user_id);
  if (!uRow) return { ok: false, error: "user_not_found" };
  const u = {}; uRow.headers.forEach((h,i) => { u[h] = uRow.data[i]; });

  const tRow = findRow(getSheet(SHEETS.TOKENS), "qr_token", d.qr_token);
  if (!tRow) return { ok: false, error: "token_invalid" };
  const t = {}; tRow.headers.forEach((h,i) => { t[h] = tRow.data[i]; });
  if (new Date(t.expires_at) < new Date()) return { ok: false, error: "token_expired" };

  const presRows = sheetToObjects(getSheet(SHEETS.PRESENCE));
  if (presRows.find(r => String(r.user_id) === String(s.user_id) && r.session_id === t.session_id))
    return { ok: false, error: "already_checked_in" };

  const pid = "PR-" + String(presRows.length + 1).padStart(4, "0");
  const lat = (d.lat != null && d.lat !== "") ? parseFloat(d.lat) : null;
  const lng = (d.lng != null && d.lng !== "") ? parseFloat(d.lng) : null;
  const acc = (d.accuracy_m != null && d.accuracy_m !== "") ? parseFloat(d.accuracy_m) : null;

  getSheet(SHEETS.PRESENCE).appendRow([pid, s.user_id, u.name, u.nim_nip,
    d.device_id || s.user_id, t.course_id, t.session_id, d.qr_token, d.ts, lat, lng, acc]);
  if (lat !== null && lng !== null)
    getSheet(SHEETS.GPS).appendRow([d.device_id || s.user_id, s.user_id, d.ts, lat, lng, acc]);

  return { ok: true, data: { presence_id: pid, status: "checked_in", name: u.name,
    nim_nip: u.nim_nip, course_id: t.course_id, session_id: t.session_id, has_gps: lat !== null } };
}

function getPresenceStatus(d, s) {
  let uid_ = s.user_id;
  if ((s.role === "dosen" || s.role === "admin") && d.user_id) uid_ = d.user_id;
  const now  = new Date();
  const auto = "SESI-" + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMdd-HHmm");
  const sid  = d.session_id || auto;
  const rows = sheetToObjects(getSheet(SHEETS.PRESENCE));
  const row  = [...rows].reverse().find(r => String(r.user_id) === String(uid_) && r.session_id === sid);
  if (!row) return { ok: true, data: { user_id: uid_, session_id: sid, status: "not_checked_in", last_ts: null } };
  return { ok: true, data: { ...row, status: "checked_in" } };
}

function listPresence(d) {
  const rows = sheetToObjects(getSheet(SHEETS.PRESENCE));
  const f    = d.session_id ? rows.filter(r => r.session_id === d.session_id) : rows;
  return { ok: true, data: { count: f.length, items: f } };
}

function listSessions() {
  return {
    ok: true,
    data: sheetToObjects(getSheet(SHEETS.TOKENS))
      .map(r => ({ qr_token: r.qr_token, session_id: r.session_id,
        course_id: r.course_id, expires_at: r.expires_at, created_at: r.created_at }))
  };
}

// ──────────────────────────────────────────
// MODULE 2: ACCELEROMETER
// ──────────────────────────────────────────
function postAccel(d, s) {
  if (!d.device_id) return { ok: false, error: "missing_field: device_id" };
  let samples = d.samples;
  if (typeof samples === "string") try { samples = JSON.parse(samples); } catch(_) { samples = []; }
  if (!Array.isArray(samples)) return { ok: false, error: "missing_field: samples" };
  const sh = getSheet(SHEETS.ACCEL);
  for (const sp of samples) sh.appendRow([d.device_id, s.user_id, d.ts || nowISO(), sp.t, sp.x, sp.y, sp.z]);
  return { ok: true, data: { accepted: samples.length } };
}

function getAccelLatest(d, s) {
  const dev  = d.device_id || s.user_id;
  const rows = sheetToObjects(getSheet(SHEETS.ACCEL)).filter(r => r.device_id === dev);
  if (!rows.length) return { ok: false, error: "device_not_found" };
  const last = rows[rows.length - 1];
  return { ok: true, data: { t: last.t, x: last.x, y: last.y, z: last.z } };
}

// ──────────────────────────────────────────
// MODULE 3: GPS
// ──────────────────────────────────────────
function postGPS(d, s) {
  for (const f of ["device_id","ts","lat","lng"])
    if (!d[f] && d[f] !== 0) return { ok: false, error: "missing_field: " + f };
  getSheet(SHEETS.GPS).appendRow([d.device_id, s.user_id, d.ts,
    parseFloat(d.lat), parseFloat(d.lng), d.accuracy_m ? parseFloat(d.accuracy_m) : null]);
  return { ok: true, data: { accepted: true } };
}

function getGPSLatest(d, s) {
  const dev  = d.device_id || s.user_id;
  const rows = sheetToObjects(getSheet(SHEETS.GPS)).filter(r => r.device_id === dev);
  if (!rows.length) return { ok: false, error: "device_not_found" };
  const last = rows[rows.length - 1];
  return { ok: true, data: { ts: last.ts, lat: last.lat, lng: last.lng, accuracy_m: last.accuracy_m } };
}

function getGPSHistory(d, s) {
  const dev   = d.device_id || s.user_id;
  const limit = parseInt(d.limit || "200");
  const items = sheetToObjects(getSheet(SHEETS.GPS))
    .filter(r => r.device_id === dev).slice(-limit).map(r => ({ ts: r.ts, lat: r.lat, lng: r.lng }));
  return { ok: true, data: { device_id: dev, items } };
}

// ──────────────────────────────────────────
// SEED — jalankan 1x dari editor Script
// ──────────────────────────────────────────
function seedAdminAccount() {
  Logger.log(JSON.stringify(register({
    name: "Administrator", email: "admin@cloud.id", password: "admin123", role: "admin"
  })));
}
