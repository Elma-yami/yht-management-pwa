// YHT 관리장부 Cloudflare D1 Backend API (Pages Functions)
// - HttpOnly HMAC-SHA256 Session Cookie Auth (admin / viewer)
// - Server-side price/amount/billing masking for viewer (생산팀)
// - IP-based login rate limiting (D1 auth_attempts)
// - Settled-row delete/undo protection & snapshot verification
// - Audit logs & full backup export

const VALID_KEYS = new Set(["mt", "gas"]);
const VALID_STATUSES = new Set(["대기", "진행중", "완료"]);
const SESSION_COOKIE_NAME = "yht_session";
const SESSION_TTL_SEC = 60 * 60 * 24 * 7; // 7 days
const RATE_WINDOW_MS = 10 * 60 * 1000; // 10 minutes
const RATE_LOCK_MS = 10 * 60 * 1000; // 10 minutes
const RATE_MAX_FAILS = 5;

const DEFAULT_SUPPLIER = {
  company: "케이에스티주식회사",
  bizNo: "125-81-90741",
  ceo: "류 주 환",
  address: "경기도 평택시 진위면 동천1길 28",
  bizType: "제조업",
  bizItem: "반도체 실험실용장비",
};

const DEFAULT_RECIPIENT = {
  company: "㈜예스히팅테크닉스",
  bizNo: "125-81-85705",
  ceo: "장 동 복, 김 도 하",
  address: "경기도 평택시 진위면 마산12로 27",
  bizType: "제조업",
  bizItem: "반도체부품,자동화기계",
};

const DEFAULT_WORK_ORDER = {
  manager: "방현기 팀장",
  client: "예스히팅테크닉스",
  dept: "기술2팀",
  footerVersion: "Last update 2024-01-11 v.2",
};

function jsonResponse(payload, status = 200, extraHeaders = {}) {
  const headers = new Headers({
    "Content-Type": "application/json; charset=UTF-8",
    "Cache-Control": "no-store",
  });
  for (const [k, v] of Object.entries(extraHeaders)) {
    if (v !== undefined && v !== null) headers.set(k, v);
  }
  return new Response(JSON.stringify(payload), { status, headers });
}

function getTodayKST() {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Seoul",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(new Date());
}

function getNowKST() {
  const parts = new Intl.DateTimeFormat("sv-SE", {
    timeZone: "Asia/Seoul",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hour12: false,
  }).formatToParts(new Date());
  const map = Object.fromEntries(parts.map((p) => [p.type, p.value]));
  return `${map.year}-${map.month}-${map.day} ${map.hour}:${map.minute}:${map.second}`;
}

function normalizeText(value) {
  return String(value ?? "")
    .normalize("NFC")
    .replace(/\\_/g, "_")
    .replace(/\s+/g, " ")
    .trim();
}

function compareText(value) {
  return String(value ?? "")
    .normalize("NFKC")
    .toLowerCase()
    .replace(/\s+/g, "")
    .trim();
}

function itemAlias(value) {
  const name = compareText(value);
  return /^shaft교체작업(?:\(구형가이드\))?$/.test(name) ? "shaft교체작업" : null;
}

function parseOptionalNumber(value) {
  if (value === "" || value === null || value === undefined) return null;
  const cleaned = String(value).replace(/[,\s₩원]/g, "");
  if (cleaned === "") return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function parseRequiredPositiveNumber(value, label) {
  const num = parseOptionalNumber(value);
  if (num === null || num <= 0) {
    throw new Error(`${label} 값이 올바르지 않습니다.`);
  }
  return num;
}

function computeAmount(qty, price) {
  if (price === null || price === undefined) return null;
  return Math.round(Number(qty) * Number(price));
}

function assertValidKey(key) {
  if (!VALID_KEYS.has(key)) throw new Error("잘못된 장부 구분입니다.");
}

function bytesToHex(bytes) {
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

function base64UrlEncode(bytes) {
  let bin = "";
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

function base64UrlDecode(str) {
  const padded = String(str).replace(/-/g, "+").replace(/_/g, "/") + "===".slice((String(str).length + 3) % 4);
  const bin = atob(padded);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function constantTimeEqual(aBytes, bBytes) {
  if (aBytes.length !== bBytes.length) return false;
  if (typeof crypto.subtle.timingSafeEqual === "function") {
    return crypto.subtle.timingSafeEqual(aBytes, bBytes);
  }
  let diff = 0;
  for (let i = 0; i < aBytes.length; i++) diff |= aBytes[i] ^ bBytes[i];
  return diff === 0;
}

async function sha256Bytes(text) {
  const buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(String(text)));
  return new Uint8Array(buf);
}

async function constantTimeTextEqual(a, b) {
  if (typeof a !== "string" || typeof b !== "string" || !a || !b) return false;
  const [ah, bh] = await Promise.all([sha256Bytes(a), sha256Bytes(b)]);
  return constantTimeEqual(ah, bh);
}

async function hashViewerPassword(plain) {
  const saltBytes = crypto.getRandomValues(new Uint8Array(16));
  const saltHex = bytesToHex(saltBytes);
  const key = await crypto.subtle.importKey(
    "raw",
    new TextEncoder().encode(plain),
    "PBKDF2",
    false,
    ["deriveBits"]
  );
  const bits = await crypto.subtle.deriveBits(
    { name: "PBKDF2", hash: "SHA-256", salt: saltBytes, iterations: 100000 },
    key,
    256
  );
  return `pbkdf2:${saltHex}:${bytesToHex(new Uint8Array(bits))}`;
}

async function verifyViewerPasswordHash(plain, stored) {
  if (!plain || !stored || typeof stored !== "string") return false;
  const parts = stored.split(":");
  if (parts.length !== 3 || parts[0] !== "pbkdf2") return false;
  const [, saltHex, expectedHex] = parts;
  const saltBytes = new Uint8Array(saltHex.match(/.{1,2}/g).map((h) => parseInt(h, 16)));
  const key = await crypto.subtle.importKey(
    "raw",
    new TextEncoder().encode(plain),
    "PBKDF2",
    false,
    ["deriveBits"]
  );
  const bits = await crypto.subtle.deriveBits(
    { name: "PBKDF2", hash: "SHA-256", salt: saltBytes, iterations: 100000 },
    key,
    256
  );
  const actualHex = bytesToHex(new Uint8Array(bits));
  return constantTimeTextEqual(actualHex, expectedHex);
}

async function getSigningKey(env) {
  const secretSource =
    (env && typeof env.SESSION_SECRET === "string" && env.SESSION_SECRET) ||
    (env && typeof env.ADMIN_PASSWORD === "string" && env.ADMIN_PASSWORD
      ? `yht-session-key-v1:${env.ADMIN_PASSWORD}`
      : "");
  if (!secretSource) return null;
  const keyBytes = await sha256Bytes(secretSource);
  return crypto.subtle.importKey("raw", keyBytes, { name: "HMAC", hash: "SHA-256" }, false, ["sign", "verify"]);
}

async function createSessionToken(payload, env) {
  const key = await getSigningKey(env);
  if (!key) throw new Error("서버 세션 서명 키가 설정되지 않았습니다.");
  const bodyBytes = new TextEncoder().encode(JSON.stringify(payload));
  const bodyB64 = base64UrlEncode(bodyBytes);
  const sigBuf = await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(bodyB64));
  const sigB64 = base64UrlEncode(new Uint8Array(sigBuf));
  return `${bodyB64}.${sigB64}`;
}

async function verifySessionToken(token, env) {
  if (!token || typeof token !== "string") return null;
  const dot = token.indexOf(".");
  if (dot <= 0) return null;
  const bodyB64 = token.slice(0, dot);
  const sigB64 = token.slice(dot + 1);
  const key = await getSigningKey(env);
  if (!key) return null;
  try {
    const expectedBuf = await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(bodyB64));
    const expectedBytes = new Uint8Array(expectedBuf);
    const actualBytes = base64UrlDecode(sigB64);
    if (!constantTimeEqual(expectedBytes, actualBytes)) return null;
    const payload = JSON.parse(new TextDecoder().decode(base64UrlDecode(bodyB64)));
    if (!payload || (payload.role !== "admin" && payload.role !== "viewer")) return null;
    if (typeof payload.exp !== "number" || payload.exp < Math.floor(Date.now() / 1000)) return null;
    return payload;
  } catch (_) {
    return null;
  }
}

function parseCookies(cookieHeader) {
  const out = {};
  if (!cookieHeader) return out;
  for (const part of String(cookieHeader).split(";")) {
    const eq = part.indexOf("=");
    if (eq <= 0) continue;
    const k = part.slice(0, eq).trim();
    const v = part.slice(eq + 1).trim();
    if (k) out[k] = v;
  }
  return out;
}

function buildSessionCookieHeader(token, isHttps, maxAge = SESSION_TTL_SEC) {
  const parts = [
    `${SESSION_COOKIE_NAME}=${token}`,
    "Path=/",
    "HttpOnly",
    "SameSite=Lax",
    `Max-Age=${maxAge}`,
  ];
  if (isHttps) parts.push("Secure");
  return parts.join("; ");
}

async function getViewerAuthConfig(db, env) {
  const rows = await db
    .prepare("SELECT key, value FROM app_settings WHERE key IN ('viewer_password_hash', 'viewer_pw_version')")
    .all();
  const map = Object.fromEntries((rows.results || []).map((r) => [r.key, r.value]));
  const dbHash = map.viewer_password_hash || "";
  const envPw = env && typeof env.VIEWER_PASSWORD === "string" ? env.VIEWER_PASSWORD : "";
  const version = Number(map.viewer_pw_version || 1) || 1;
  return {
    enabled: Boolean(dbHash || envPw),
    dbHash,
    envPw,
    version,
  };
}

async function verifyAdminPassword(inputPw, env) {
  const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
  if (!configured) return false;
  return constantTimeTextEqual(String(inputPw || ""), configured);
}

async function verifyViewerPassword(inputPw, db, env) {
  const cfg = await getViewerAuthConfig(db, env);
  if (!cfg.enabled || !inputPw) return { ok: false, version: cfg.version };
  if (cfg.dbHash) {
    const ok = await verifyViewerPasswordHash(String(inputPw), cfg.dbHash);
    return { ok, version: cfg.version };
  }
  if (cfg.envPw) {
    const ok = await constantTimeTextEqual(String(inputPw), cfg.envPw);
    return { ok, version: cfg.version };
  }
  return { ok: false, version: cfg.version };
}

async function getIpHash(reqCtx) {
  const ip = String(reqCtx?.clientIp || "unknown").trim() || "unknown";
  return bytesToHex(await sha256Bytes(`yht-rl:${ip}`));
}

async function checkRateLimit(db, reqCtx) {
  const ipHash = await getIpHash(reqCtx);
  const now = Date.now();
  const row = await db
    .prepare("SELECT fail_count, first_fail_at, locked_until FROM auth_attempts WHERE ip_hash = ?")
    .bind(ipHash)
    .first();
  if (row && Number(row.locked_until) > now) {
    const mins = Math.max(1, Math.ceil((Number(row.locked_until) - now) / 60000));
    throw new Error(`로그인 실패가 누적되어 ${mins}분 동안 잠금되었습니다. 잠시 후 다시 시도해 주세요.`);
  }
  return { ipHash, row, now };
}

async function recordLoginFailure(db, rlState) {
  const { ipHash, row, now } = rlState;
  const expired = !row || now - Number(row.first_fail_at || 0) > RATE_WINDOW_MS;
  const nextCount = expired ? 1 : Number(row.fail_count || 0) + 1;
  const firstFailAt = expired ? now : Number(row.first_fail_at || now);
  const lockedUntil = nextCount >= RATE_MAX_FAILS ? now + RATE_LOCK_MS : 0;
  await db
    .prepare(
      `INSERT INTO auth_attempts (ip_hash, fail_count, first_fail_at, locked_until, updated_at)
       VALUES (?, ?, ?, ?, ?)
       ON CONFLICT(ip_hash) DO UPDATE SET
         fail_count = excluded.fail_count,
         first_fail_at = excluded.first_fail_at,
         locked_until = excluded.locked_until,
         updated_at = excluded.updated_at`
    )
    .bind(ipHash, nextCount, firstFailAt, lockedUntil, now)
    .run();
  return { nextCount, lockedUntil };
}

async function clearLoginFailures(db, ipHash) {
  await db.prepare("DELETE FROM auth_attempts WHERE ip_hash = ?").bind(ipHash).run();
}

async function resolveSession(db, env, reqCtx) {
  const cookies = parseCookies(reqCtx?.cookieHeader || "");
  const token = cookies[SESSION_COOKIE_NAME];
  if (!token) return { authenticated: false, role: null };
  const payload = await verifySessionToken(token, env);
  if (!payload) return { authenticated: false, role: null };
  if (payload.role === "viewer") {
    const cfg = await getViewerAuthConfig(db, env);
    if (!cfg.enabled || Number(payload.v || 0) !== cfg.version) {
      return { authenticated: false, role: null };
    }
  }
  return { authenticated: true, role: payload.role };
}

async function requireAdmin(session, fallbackPw, env) {
  if (session?.authenticated && session.role === "admin") return;
  const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
  if (!configured) {
    throw new Error("관리자 비밀번호가 서버(Cloudflare 환경변수 ADMIN_PASSWORD)에 설정되지 않았습니다.");
  }
  if (fallbackPw && (await verifyAdminPassword(fallbackPw, env))) return;
  throw new Error("관리자 로그인이 필요합니다.");
}

async function writeAuditLog(db, actor, action, ledgerKey, targetCount, summary, detailObj = null) {
  try {
    const detailJson = detailObj ? JSON.stringify(detailObj).slice(0, 4000) : "";
    await db
      .prepare(
        `INSERT INTO audit_logs (kst_time, actor, action, ledger_key, target_count, summary, detail_json)
         VALUES (?, ?, ?, ?, ?, ?, ?)`
      )
      .bind(getNowKST(), actor || "admin", action, ledgerKey || "", Number(targetCount) || 0, String(summary || ""), detailJson)
      .run();
  } catch (_) {
    // Audit logging must not crash main transaction if table not present in legacy test
  }
}

export function serializeOrderRow(r) {
  const qty = Number(r.qty) || 0;
  const hasPrice = r.price !== null && r.price !== undefined && r.price !== "";
  const price = hasPrice ? Number(r.price) : "";
  const hasAmount = r.amount !== null && r.amount !== undefined && r.amount !== "";
  const amount = hasAmount ? Number(r.amount) : (hasPrice ? Math.round(qty * Number(price)) : "");
  return {
    rowIndex: Number(r.id),
    id: String(r.order_no ?? ""),
    vud: String(r.vud ?? ""),
    line: String(r.line ?? ""),
    process: String(r.process ?? ""),
    eqp: String(r.eqp ?? ""),
    sn: String(r.sn ?? ""),
    item: String(r.item ?? ""),
    qty,
    price,
    amount,
    orderDate: String(r.order_date ?? ""),
    dueDate: String(r.due_date ?? ""),
    doneDate: String(r.done_date ?? ""),
    status: String(r.status ?? "대기"),
    owner: String(r.owner ?? ""),
    billing: String(r.billing ?? ""),
    note: String(r.note ?? ""),
  };
}

export function maskOrderRowForViewer(row) {
  return {
    ...row,
    price: "",
    amount: "",
    billing: "",
  };
}

function snapshotsMatch(currentRow, snapshotStr) {
  if (!snapshotStr) return false;
  if (JSON.stringify(currentRow) === snapshotStr) return true;
  let parsed;
  try {
    parsed = JSON.parse(snapshotStr);
  } catch (_) {
    return false;
  }
  const fields = [
    "rowIndex", "id", "vud", "line", "process", "eqp", "sn", "item",
    "qty", "price", "amount", "orderDate", "dueDate", "doneDate",
    "status", "owner", "billing", "note",
  ];
  return fields.every((f) => {
    const a = currentRow[f];
    const b = parsed[f];
    if ((a === "" || a === null || a === undefined) && (b === "" || b === null || b === undefined)) return true;
    if (f === "qty" || f === "price" || f === "amount" || f === "rowIndex") {
      return Number(a) === Number(b);
    }
    return String(a ?? "") === String(b ?? "");
  });
}

async function fetchLedgerRows(db, key) {
  assertValidKey(key);
  const { results } = await db
    .prepare(
      `SELECT id, ledger_key, order_no, vud, line, process, eqp, sn, item,
              qty, price, amount, order_date, due_date, done_date, status,
              owner, billing, note
       FROM orders
       WHERE ledger_key = ?
       ORDER BY id ASC`
    )
    .bind(key)
    .all();
  return (results || []).map(serializeOrderRow);
}

async function fetchAllLedgers(db) {
  const [mt, gas] = await Promise.all([fetchLedgerRows(db, "mt"), fetchLedgerRows(db, "gas")]);
  return { mt, gas };
}

async function fetchPriceItems(db) {
  const { results } = await db
    .prepare("SELECT id, item, price, sort_order FROM price_items ORDER BY sort_order ASC, id ASC")
    .all();
  return (results || []).map((r) => ({
    id: Number(r.id),
    item: String(r.item),
    price: Number(r.price),
  }));
}

function buildPriceLookup(priceItems) {
  const exactMap = new Map();
  const aliasMap = new Map();
  for (const row of priceItems) {
    const norm = normalizeText(row.item);
    if (norm && !exactMap.has(norm)) exactMap.set(norm, Number(row.price));
    const al = itemAlias(row.item);
    if (al && !aliasMap.has(al)) aliasMap.set(al, Number(row.price));
  }
  return (itemName) => {
    const norm = normalizeText(itemName);
    if (exactMap.has(norm)) return exactMap.get(norm);
    const al = itemAlias(itemName);
    if (al && aliasMap.has(al)) return aliasMap.get(al);
    return null;
  };
}

async function fetchWorkOrderSettings(db) {
  const row = await db
    .prepare("SELECT value FROM app_settings WHERE key = 'work_order_settings'")
    .first();
  if (!row || !row.value) return { ...DEFAULT_WORK_ORDER };
  try {
    return { ...DEFAULT_WORK_ORDER, ...JSON.parse(row.value) };
  } catch (_) {
    return { ...DEFAULT_WORK_ORDER };
  }
}

async function fetchStatementParties(db) {
  const row = await db
    .prepare("SELECT value FROM app_settings WHERE key = 'statement_parties'")
    .first();
  if (!row || !row.value) {
    return { supplier: { ...DEFAULT_SUPPLIER }, recipient: { ...DEFAULT_RECIPIENT } };
  }
  try {
    const parsed = JSON.parse(row.value);
    return {
      supplier: { ...DEFAULT_SUPPLIER, ...(parsed.supplier || {}) },
      recipient: { ...DEFAULT_RECIPIENT, ...(parsed.recipient || {}) },
    };
  } catch (_) {
    return { supplier: { ...DEFAULT_SUPPLIER }, recipient: { ...DEFAULT_RECIPIENT } };
  }
}

function prepareOrderInput(data, lookupPrice, todayStr, isUpdate = false) {
  const orderNo = String(data?.id ?? "").trim();
  const item = String(data?.item ?? "").trim();
  if (!orderNo) throw new Error("관리번호를 입력해 주세요.");
  if (!item) throw new Error("품목을 입력해 주세요.");
  const qty = parseRequiredPositiveNumber(data?.qty, "수량");

  let price = parseOptionalNumber(data?.price);
  if (!isUpdate && price === null && typeof lookupPrice === "function") {
    price = lookupPrice(item);
  }
  const amount = computeAmount(qty, price);

  const rawStatus = String(data?.status ?? "대기").trim() || "대기";
  const status = VALID_STATUSES.has(rawStatus) ? rawStatus : "대기";
  const orderDate = String(data?.orderDate ?? "").trim() || todayStr;
  const dueDate = String(data?.dueDate ?? "").trim();
  let doneDate = String(data?.doneDate ?? "").trim();
  if (status === "완료" && !doneDate) doneDate = todayStr;
  if (status !== "완료") doneDate = "";

  return {
    order_no: orderNo,
    vud: String(data?.vud ?? "").trim(),
    line: String(data?.line ?? "").trim(),
    process: String(data?.process ?? "").trim(),
    eqp: String(data?.eqp ?? "").trim(),
    sn: String(data?.sn ?? "").trim(),
    item,
    qty,
    price,
    amount,
    order_date: orderDate,
    due_date: dueDate,
    done_date: doneDate,
    status,
    owner: String(data?.owner ?? "").trim(),
    billing: status === "완료" ? String(data?.billing ?? "").trim() : "",
    note: String(data?.note ?? "").trim(),
  };
}

export async function handleYhtAction(action, args, env, reqCtx = {}) {
  const db = env?.DB;
  if (!db) throw new Error("Cloudflare D1 데이터베이스 바인딩(DB)이 연결되지 않았습니다.");
  const safeArgs = Array.isArray(args) ? args : [];
  const todayStr = getTodayKST();
  const isHttps = Boolean(reqCtx?.isHttps);
  const responseHeaders = {};

  const session = await resolveSession(db, env, reqCtx);

  const finish = (result) => ({ result, headers: responseHeaders });

  switch (action) {
    case "login": {
      const [inputPw] = safeArgs;
      const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
      if (!configured) {
        throw new Error("관리자 비밀번호가 서버(Cloudflare 환경변수 ADMIN_PASSWORD)에 설정되지 않았습니다.");
      }
      const rl = await checkRateLimit(db, reqCtx);
      const pwStr = String(inputPw || "");
      let role = null;
      let viewerVersion = 0;

      if (await verifyAdminPassword(pwStr, env)) {
        role = "admin";
      } else {
        const vr = await verifyViewerPassword(pwStr, db, env);
        if (vr.ok) {
          role = "viewer";
          viewerVersion = vr.version;
        }
      }

      if (!role) {
        const fail = await recordLoginFailure(db, rl);
        if (fail.lockedUntil) {
          throw new Error("비밀번호 5회 오류로 10분 동안 로그인이 제한됩니다.");
        }
        throw new Error(`비밀번호가 올바르지 않습니다. (${fail.nextCount}/${RATE_MAX_FAILS})`);
      }

      await clearLoginFailures(db, rl.ipHash);
      const token = await createSessionToken(
        { role, v: viewerVersion, exp: Math.floor(Date.now() / 1000) + SESSION_TTL_SEC },
        env
      );
      responseHeaders["Set-Cookie"] = buildSessionCookieHeader(token, isHttps, SESSION_TTL_SEC);
      return finish({ authenticated: true, role, isOwner: role === "admin", canSeePrices: role === "admin" });
    }

    case "logout": {
      responseHeaders["Set-Cookie"] = buildSessionCookieHeader("", isHttps, 0);
      return finish({ authenticated: false, role: null });
    }

    case "getAllData": {
      const [legacyPw] = safeArgs;
      let activeSession = session;
      // Seamless one-time upgrade if caller still sends valid legacy pw
      if (!activeSession.authenticated && legacyPw) {
        if (await verifyAdminPassword(legacyPw, env)) {
          const token = await createSessionToken(
            { role: "admin", v: 0, exp: Math.floor(Date.now() / 1000) + SESSION_TTL_SEC },
            env
          );
          responseHeaders["Set-Cookie"] = buildSessionCookieHeader(token, isHttps, SESSION_TTL_SEC);
          activeSession = { authenticated: true, role: "admin" };
        }
      }

      if (!activeSession.authenticated) {
        return finish({
          authenticated: false,
          role: null,
          isOwner: false,
          canSeePrices: false,
          mt: [],
          gas: [],
          todayStr,
        });
      }

      const ledgers = await fetchAllLedgers(db);
      if (activeSession.role === "admin") {
        const [viewerCfg, workOrderSettings] = await Promise.all([
          getViewerAuthConfig(db, env),
          fetchWorkOrderSettings(db),
        ]);
        return finish({
          authenticated: true,
          role: "admin",
          isOwner: true,
          canSeePrices: true,
          viewerEnabled: viewerCfg.enabled,
          workOrderSettings,
          mt: ledgers.mt,
          gas: ledgers.gas,
          todayStr,
        });
      }

      // Viewer (생산팀): Strip price, amount, billing on the server so sensitive pricing never leaves D1
      return finish({
        authenticated: true,
        role: "viewer",
        isOwner: false,
        canSeePrices: false,
        mt: ledgers.mt.map(maskOrderRowForViewer),
        gas: ledgers.gas.map(maskOrderRowForViewer),
        todayStr,
      });
    }

    case "checkAdminPassword": {
      const [pw] = safeArgs;
      const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
      if (!configured) {
        throw new Error("관리자 비밀번호가 서버(Cloudflare 환경변수 ADMIN_PASSWORD)에 설정되지 않았습니다.");
      }
      const rl = await checkRateLimit(db, reqCtx);
      const ok = await verifyAdminPassword(pw, env);
      if (!ok) {
        const fail = await recordLoginFailure(db, rl);
        if (fail.lockedUntil) {
          throw new Error("비밀번호 5회 오류로 10분 동안 로그인이 제한됩니다.");
        }
        return finish(false);
      }
      await clearLoginFailures(db, rl.ipHash);
      const token = await createSessionToken(
        { role: "admin", v: 0, exp: Math.floor(Date.now() / 1000) + SESSION_TTL_SEC },
        env
      );
      responseHeaders["Set-Cookie"] = buildSessionCookieHeader(token, isHttps, SESSION_TTL_SEC);
      return finish(true);
    }

    case "setViewerPassword": {
      const [newPw, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const clean = String(newPw ?? "").trim();
      const cfg = await getViewerAuthConfig(db, env);
      const nextVersion = cfg.version + 1;

      if (!clean) {
        await db.batch([
          db.prepare("DELETE FROM app_settings WHERE key = 'viewer_password_hash'"),
          db
            .prepare(
              `INSERT INTO app_settings (key, value, updated_at) VALUES ('viewer_pw_version', ?, datetime('now'))
               ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = datetime('now')`
            )
            .bind(String(nextVersion)),
        ]);
        await writeAuditLog(db, "admin", "setViewerPassword", "", 0, "생산팀 조회 비밀번호 비활성화");
        return finish({ viewerEnabled: Boolean(cfg.envPw), disabledInDb: true });
      }

      if (clean.length < 4) {
        throw new Error("생산팀 조회 비밀번호는 4자 이상으로 입력해 주세요.");
      }
      if (await verifyAdminPassword(clean, env)) {
        throw new Error("생산팀 조회 비밀번호는 관리자 비밀번호와 다르게 설정해 주세요.");
      }

      const hashed = await hashViewerPassword(clean);
      await db.batch([
        db
          .prepare(
            `INSERT INTO app_settings (key, value, updated_at) VALUES ('viewer_password_hash', ?, datetime('now'))
             ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = datetime('now')`
          )
          .bind(hashed),
        db
          .prepare(
            `INSERT INTO app_settings (key, value, updated_at) VALUES ('viewer_pw_version', ?, datetime('now'))
             ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = datetime('now')`
          )
          .bind(String(nextVersion)),
      ]);
      await writeAuditLog(db, "admin", "setViewerPassword", "", 1, "생산팀 조회 비밀번호 설정/변경");
      return finish({ viewerEnabled: true });
    }

    case "getAuditLogs": {
      const [limitRaw, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const limit = Math.min(300, Math.max(10, Number(limitRaw) || 100));
      const { results } = await db
        .prepare(
          "SELECT id, kst_time, actor, action, ledger_key, target_count, summary FROM audit_logs ORDER BY id DESC LIMIT ?"
        )
        .bind(limit)
        .all();
      return finish(results || []);
    }

    case "exportFullBackup": {
      const [legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const [ledgers, priceItems, statementParties] = await Promise.all([
        fetchAllLedgers(db),
        fetchPriceItems(db),
        fetchStatementParties(db),
      ]);
      return finish({
        exportedAt: getNowKST(),
        todayStr,
        mt: ledgers.mt,
        gas: ledgers.gas,
        priceItems,
        statementParties,
      });
    }

    case "getPriceTable": {
      const [legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      return finish(await fetchPriceItems(db));
    }

    case "savePriceItem": {
      const [payload, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const item = normalizeText(payload?.item);
      if (!item) throw new Error("품목명을 입력해 주세요.");
      const price = parseOptionalNumber(payload?.price);
      if (price === null || price < 0) throw new Error("단가를 올바르게 입력해 주세요.");

      const existingId = parseOptionalNumber(payload?.id);
      if (existingId) {
        await db
          .prepare("UPDATE price_items SET item = ?, price = ?, updated_at = datetime('now') WHERE id = ?")
          .bind(item, price, existingId)
          .run();
      } else {
        await db
          .prepare(
            `INSERT INTO price_items (item, price, sort_order, updated_at)
             VALUES (?, ?, COALESCE((SELECT MAX(sort_order) + 1 FROM price_items), 1), datetime('now'))
             ON CONFLICT(item) DO UPDATE SET price = excluded.price, updated_at = datetime('now')`
          )
          .bind(item, price)
          .run();
      }
      await writeAuditLog(db, "admin", "savePriceItem", "prices", 1, `${item} · ${price.toLocaleString("ko-KR")}원`);
      return finish(await fetchPriceItems(db));
    }

    case "deletePriceItem": {
      const [itemId, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const id = parseRequiredPositiveNumber(itemId, "단가 항목 ID");
      const prev = await db.prepare("SELECT item, price FROM price_items WHERE id = ?").bind(id).first();
      await db.prepare("DELETE FROM price_items WHERE id = ?").bind(id).run();
      await writeAuditLog(db, "admin", "deletePriceItem", "prices", 1, prev ? `${prev.item} 삭제` : `단가 #${id} 삭제`);
      return finish(await fetchPriceItems(db));
    }

    case "importPriceItems": {
      const [items, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      if (!Array.isArray(items) || !items.length) throw new Error("반영할 단가 항목이 없습니다.");
      const stmts = [];
      let order = 1;
      for (const entry of items) {
        const item = normalizeText(entry?.item);
        const price = parseOptionalNumber(entry?.price);
        if (!item || price === null || price < 0) continue;
        stmts.push(
          db
            .prepare(
              `INSERT INTO price_items (item, price, sort_order, updated_at)
               VALUES (?, ?, ?, datetime('now'))
               ON CONFLICT(item) DO UPDATE SET price = excluded.price, updated_at = datetime('now')`
            )
            .bind(item, price, order++)
        );
      }
      if (!stmts.length) throw new Error("유효한 품목·단가 행이 없습니다.");
      await db.batch(stmts);
      await writeAuditLog(db, "admin", "importPriceItems", "prices", stmts.length, `단가표 ${stmts.length}건 일괄 반영`);
      return finish(await fetchPriceItems(db));
    }

    case "addRow": {
      const [key, data, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      const priceItems = await fetchPriceItems(db);
      const rec = prepareOrderInput(data, buildPriceLookup(priceItems), todayStr, false);
      await db
        .prepare(
          `INSERT INTO orders (
            ledger_key, order_no, vud, line, process, eqp, sn, item,
            qty, price, amount, order_date, due_date, done_date,
            status, owner, billing, note
          ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
        )
        .bind(
          key, rec.order_no, rec.vud, rec.line, rec.process, rec.eqp, rec.sn, rec.item,
          rec.qty, rec.price, rec.amount, rec.order_date, rec.due_date, rec.done_date,
          rec.status, rec.owner, rec.billing, rec.note
        )
        .run();
      await writeAuditLog(db, "admin", "addRow", key, 1, `${rec.order_no} · ${rec.item} (${rec.qty}개)`);
      return finish(await fetchLedgerRows(db, key));
    }

    case "addRowsBulk": {
      const [key, rows, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      if (!Array.isArray(rows) || !rows.length) throw new Error("등록할 건이 없습니다.");
      if (rows.length > 500) throw new Error("한 번에 500건 이하로 등록해 주세요.");
      const priceItems = await fetchPriceItems(db);
      const lookupPrice = buildPriceLookup(priceItems);
      const prepared = rows.map((row) => prepareOrderInput(row, lookupPrice, todayStr, false));
      const stmts = prepared.map((rec) =>
        db
          .prepare(
            `INSERT INTO orders (
              ledger_key, order_no, vud, line, process, eqp, sn, item,
              qty, price, amount, order_date, due_date, done_date,
              status, owner, billing, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
          )
          .bind(
            key, rec.order_no, rec.vud, rec.line, rec.process, rec.eqp, rec.sn, rec.item,
            rec.qty, rec.price, rec.amount, rec.order_date, rec.due_date, rec.done_date,
            rec.status, rec.owner, rec.billing, rec.note
          )
      );
      await db.batch(stmts);
      const sampleIds = [...new Set(prepared.map((r) => r.order_no))].slice(0, 5).join(", ");
      await writeAuditLog(db, "admin", "addRowsBulk", key, prepared.length, `${prepared.length}건 일괄 등록 (${sampleIds})`);
      return finish(await fetchLedgerRows(db, key));
    }

    case "updateRow": {
      const [key, rowIndex, data, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      const id = parseRequiredPositiveNumber(rowIndex, "행 번호");
      const existing = await db
        .prepare("SELECT * FROM orders WHERE id = ? AND ledger_key = ?")
        .bind(id, key)
        .first();
      if (!existing) throw new Error("수정할 수주 건을 찾지 못했습니다.");

      const rec = prepareOrderInput(
        {
          ...data,
          status: existing.status,
          billing: existing.billing,
          doneDate: existing.status === "완료" ? (data?.doneDate ?? existing.done_date) : "",
        },
        null,
        todayStr,
        true
      );
      await db
        .prepare(
          `UPDATE orders
           SET order_no = ?, vud = ?, line = ?, process = ?, eqp = ?, sn = ?, item = ?,
               qty = ?, price = ?, amount = ?, order_date = ?, due_date = ?, done_date = ?,
               owner = ?, note = ?, updated_at = datetime('now')
           WHERE id = ? AND ledger_key = ?`
        )
        .bind(
          rec.order_no, rec.vud, rec.line, rec.process, rec.eqp, rec.sn, rec.item,
          rec.qty, rec.price, rec.amount, rec.order_date, rec.due_date, rec.done_date,
          rec.owner, rec.note, id, key
        )
        .run();
      await writeAuditLog(db, "admin", "updateRow", key, 1, `#${id} ${rec.order_no} · ${rec.item} 수정`);
      return finish(await fetchLedgerRows(db, key));
    }

    case "deleteRows": {
      const [key, ids, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("삭제할 건을 선택해 주세요.");
      const cleanIds = [...new Set(ids.map((rawId) => parseRequiredPositiveNumber(rawId, "행 번호")))];
      const targets = [];
      for (const id of cleanIds) {
        const row = await db
          .prepare("SELECT id, order_no, item, billing FROM orders WHERE id = ? AND ledger_key = ?")
          .bind(id, key)
          .first();
        if (!row) continue;
        if (String(row.billing || "") === "완료") {
          throw new Error(`정산완료된 건(${row.order_no} · ${row.item})은 삭제할 수 없습니다. 먼저 정산 취소를 진행해 주세요.`);
        }
        targets.push(row);
      }
      if (!targets.length) throw new Error("삭제할 대상 건을 찾지 못했습니다.");
      const stmts = targets.map((t) =>
        db.prepare("DELETE FROM orders WHERE id = ? AND ledger_key = ? AND billing != '완료'").bind(t.id, key)
      );
      await db.batch(stmts);
      const summaryIds = targets.slice(0, 5).map((t) => t.order_no).join(", ");
      await writeAuditLog(db, "admin", "deleteRows", key, targets.length, `${targets.length}건 삭제 (${summaryIds})`, targets);
      return finish(await fetchLedgerRows(db, key));
    }

    case "bulkComplete": {
      const [key, ids, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("납품완료 처리할 건을 선택해 주세요.");
      const cleanIds = [...new Set(ids.map((rawId) => parseRequiredPositiveNumber(rawId, "행 번호")))];
      const stmts = cleanIds.map((id) =>
        db
          .prepare(
            `UPDATE orders
             SET status = '완료',
                 done_date = CASE WHEN done_date = '' THEN ? ELSE done_date END,
                 updated_at = datetime('now')
             WHERE id = ? AND ledger_key = ? AND status != '완료'`
          )
          .bind(todayStr, id, key)
      );
      await db.batch(stmts);
      await writeAuditLog(db, "admin", "bulkComplete", key, cleanIds.length, `${cleanIds.length}건 납품완료 처리`);
      return finish({ rows: await fetchLedgerRows(db, key) });
    }

    case "partialComplete": {
      const [key, rowIndex, deliverQtyRaw, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      const id = parseRequiredPositiveNumber(rowIndex, "행 번호");
      const deliverQty = parseRequiredPositiveNumber(deliverQtyRaw, "부분납품 수량");

      const existing = await db
        .prepare("SELECT * FROM orders WHERE id = ? AND ledger_key = ?")
        .bind(id, key)
        .first();
      if (!existing) throw new Error("대상 수주 건을 찾지 못했습니다.");
      if (existing.status === "완료") throw new Error("이미 납품완료된 건입니다.");

      const totalQty = Number(existing.qty);
      if (!(deliverQty > 0 && deliverQty < totalQty)) {
        throw new Error(`부분납품 수량은 0보다 크고 현재 수량(${totalQty})보다 작아야 합니다.`);
      }

      const remainQty = Number((totalQty - deliverQty).toFixed(6));
      const price = existing.price === null || existing.price === undefined ? null : Number(existing.price);
      const remainAmount = computeAmount(remainQty, price);
      const deliverAmount = computeAmount(deliverQty, price);

      await db.batch([
        db
          .prepare(
            `UPDATE orders
             SET qty = ?, amount = ?, updated_at = datetime('now')
             WHERE id = ? AND ledger_key = ? AND status != '완료'`
          )
          .bind(remainQty, remainAmount, id, key),
        db
          .prepare(
            `INSERT INTO orders (
              ledger_key, order_no, vud, line, process, eqp, sn, item,
              qty, price, amount, order_date, due_date, done_date,
              status, owner, billing, note
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '완료', ?, '', ?)`
          )
          .bind(
            key, existing.order_no, existing.vud, existing.line, existing.process,
            existing.eqp, existing.sn, existing.item,
            deliverQty, price, deliverAmount,
            existing.order_date, existing.due_date, todayStr,
            existing.owner, existing.note
          ),
      ]);
      await writeAuditLog(
        db, "admin", "partialComplete", key, 1,
        `${existing.order_no} · ${existing.item} 부분납품 ${deliverQty}/${totalQty}개`
      );
      return finish({ rows: await fetchLedgerRows(db, key) });
    }

    case "undoComplete": {
      const [key, ids, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("납품 취소할 건을 선택해 주세요.");
      const cleanIds = [...new Set(ids.map((rawId) => parseRequiredPositiveNumber(rawId, "행 번호")))];
      const targets = [];
      for (const id of cleanIds) {
        const row = await db
          .prepare("SELECT id, order_no, item, status, billing FROM orders WHERE id = ? AND ledger_key = ?")
          .bind(id, key)
          .first();
        if (!row) continue;
        if (String(row.billing || "") === "완료") {
          throw new Error(`정산완료된 건(${row.order_no} · ${row.item})은 납품 취소할 수 없습니다. 먼저 정산 취소를 진행해 주세요.`);
        }
        if (String(row.status || "") === "완료") targets.push(row);
      }
      if (!targets.length) throw new Error("납품 취소할 납품완료 건이 없습니다.");
      const stmts = targets.map((t) =>
        db
          .prepare(
            `UPDATE orders
             SET status = '대기', done_date = '', updated_at = datetime('now')
             WHERE id = ? AND ledger_key = ? AND status = '완료' AND billing != '완료'`
          )
          .bind(t.id, key)
      );
      await db.batch(stmts);
      await writeAuditLog(db, "admin", "undoComplete", key, targets.length, `${targets.length}건 납품완료 취소`);
      return finish(await fetchLedgerRows(db, key));
    }

    case "previewSettlement": {
      const [requests, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      if (!Array.isArray(requests)) throw new Error("대조 요청 형식이 올바르지 않습니다.");
      const { mt, gas } = await fetchAllLedgers(db);
      const allRows = [
        ...mt.map((row) => ({ key: "mt", row })),
        ...gas.map((row) => ({ key: "gas", row })),
      ];

      return finish(
        requests.map((entry) => {
          const reqId = compareText(entry?.id);
          const reqItem = itemAlias(entry?.item) || compareText(entry?.item);
          const reqQty = parseOptionalNumber(entry?.qty);
          const reqPrice = parseOptionalNumber(entry?.price);

          const candidates = allRows.filter(
            ({ row }) =>
              compareText(row.id) === reqId &&
              (itemAlias(row.item) || compareText(row.item)) === reqItem
          );

          if (!candidates.length) {
            return {
              entry,
              key: null,
              row: null,
              snapshot: "",
              errors: ["일치하는 수주를 찾지 못했습니다"],
            };
          }
          if (candidates.length > 1) {
            return {
              entry,
              key: candidates[0].key,
              row: candidates[0].row,
              snapshot: JSON.stringify(candidates[0].row),
              errors: ["동일 관리번호 품목 중복: 수동 확인 필요"],
            };
          }

          const { key, row } = candidates[0];
          const errors = [];
          if (row.status !== "완료") errors.push("미납품 건입니다");
          if (row.billing === "완료") errors.push("이미 정산완료된 건입니다");
          if (reqQty === null || Number(row.qty) !== reqQty) {
            errors.push(`수량 불일치 (업체 ${entry?.qty ?? ""} / 장부 ${row.qty})`);
          }
          if (reqPrice === null || row.price === "" || Number(row.price) !== reqPrice) {
            errors.push(`단가 불일치 (업체 ${entry?.price ?? ""} / 장부 ${row.price === "" ? "미등록" : row.price})`);
          }

          return {
            entry,
            key,
            row,
            snapshot: JSON.stringify(row),
            errors,
          };
        })
      );
    }

    case "commitSettlement": {
      const [items, isUndo, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      if (!Array.isArray(items) || !items.length) throw new Error("정산 처리할 대상이 없습니다.");

      const undo = Boolean(isUndo);
      const seen = new Set();
      const verified = [];

      for (const item of items) {
        const key = item?.key;
        assertValidKey(key);
        const id = parseRequiredPositiveNumber(item?.rowIndex, "행 번호");
        const uid = `${key}:${id}`;
        if (seen.has(uid)) continue;
        seen.add(uid);

        const dbRow = await db
          .prepare("SELECT * FROM orders WHERE id = ? AND ledger_key = ?")
          .bind(id, key)
          .first();
        if (!dbRow) {
          throw new Error(`행 #${id}을(를) 찾지 못했습니다. 새로고침 후 다시 시도해 주세요.`);
        }
        const current = serializeOrderRow(dbRow);
        if (!snapshotsMatch(current, item?.snapshot)) {
          throw new Error(`관리번호 ${current.id} (${current.item})의 내용이 변경되어 정산을 중단했습니다. 새로고침 후 다시 확인해 주세요.`);
        }
        if (!undo) {
          if (current.status !== "완료") {
            throw new Error(`관리번호 ${current.id}은(는) 납품완료 상태가 아닙니다.`);
          }
          if (current.billing === "완료") {
            throw new Error(`관리번호 ${current.id}은(는) 이미 정산완료된 건입니다.`);
          }
        } else {
          if (current.billing !== "완료") {
            throw new Error(`관리번호 ${current.id}은(는) 정산완료 상태가 아닙니다.`);
          }
        }
        verified.push({ key, id, orderNo: current.id, amount: Number(current.amount) || 0 });
      }

      const nextBilling = undo ? "" : "완료";
      const stmts = verified.map(({ key, id }) =>
        db
          .prepare(
            "UPDATE orders SET billing = ?, updated_at = datetime('now') WHERE id = ? AND ledger_key = ?"
          )
          .bind(nextBilling, id, key)
      );
      await db.batch(stmts);
      const totalAmt = verified.reduce((s, x) => s + x.amount, 0);
      await writeAuditLog(
        db, "admin", undo ? "cancelSettlement" : "commitSettlement", "all",
        verified.length,
        `${verified.length}건 ${undo ? "정산 취소" : "정산 확정"} (${totalAmt.toLocaleString("ko-KR")}원)`
      );
      return finish(await fetchAllLedgers(db));
    }

    case "writeStatement": {
      const [key, ids, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("거래명세서에 포함할 건을 선택해 주세요.");

      const rows = [];
      for (const rawId of ids) {
        const id = parseRequiredPositiveNumber(rawId, "행 번호");
        const dbRow = await db
          .prepare("SELECT * FROM orders WHERE id = ? AND ledger_key = ?")
          .bind(id, key)
          .first();
        if (!dbRow) throw new Error(`행 #${id}을(를) 찾지 못했습니다.`);
        const serialized = serializeOrderRow(dbRow);
        if (serialized.status !== "완료") {
          throw new Error(`관리번호 ${serialized.id}은(는) 납품완료 상태가 아닙니다.`);
        }
        rows.push(serialized);
      }

      const parties = await fetchStatementParties(db);
      const supplyAmount = rows.reduce((sum, r) => sum + (Number(r.amount) || 0), 0);
      const stamp = new Date().toISOString().replace(/[-:TZ.]/g, "").slice(8, 14);

      return finish({
        statementNo: `YHT-${todayStr.replace(/-/g, "")}-${stamp}`,
        issueDate: todayStr,
        ledgerKey: key,
        ledgerLabel: key === "mt" ? "유지보수" : "국소배기",
        supplier: parties.supplier,
        recipient: parties.recipient,
        rows,
        supplyAmount,
        totalAmount: supplyAmount,
      });
    }

    case "saveWorkOrderSettings": {
      const [payload, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const clean = {
        manager: String(payload?.manager ?? DEFAULT_WORK_ORDER.manager).trim() || DEFAULT_WORK_ORDER.manager,
        client: String(payload?.client ?? DEFAULT_WORK_ORDER.client).trim() || DEFAULT_WORK_ORDER.client,
        dept: String(payload?.dept ?? DEFAULT_WORK_ORDER.dept).trim() || DEFAULT_WORK_ORDER.dept,
        footerVersion: String(payload?.footerVersion ?? DEFAULT_WORK_ORDER.footerVersion).trim() || DEFAULT_WORK_ORDER.footerVersion,
      };
      await db
        .prepare(
          `INSERT INTO app_settings (key, value, updated_at)
           VALUES ('work_order_settings', ?, datetime('now'))
           ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = datetime('now')`
        )
        .bind(JSON.stringify(clean))
        .run();
      await writeAuditLog(db, "admin", "saveWorkOrderSettings", "settings", 1, `주문지시서 기본값 저장 (${clean.manager} / ${clean.dept})`);
      return finish(clean);
    }

    case "getStatementSettings": {
      const [legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      return finish(await fetchStatementParties(db));
    }

    case "saveStatementSettings": {
      const [payload, legacyPw] = safeArgs;
      await requireAdmin(session, legacyPw, env);
      const cleanParty = (src, fallback) => ({
        company: String(src?.company ?? fallback.company).trim() || fallback.company,
        bizNo: String(src?.bizNo ?? fallback.bizNo).trim(),
        ceo: String(src?.ceo ?? fallback.ceo).trim(),
        address: String(src?.address ?? fallback.address).trim(),
        bizType: String(src?.bizType ?? fallback.bizType).trim(),
        bizItem: String(src?.bizItem ?? fallback.bizItem).trim(),
      });
      const clean = {
        supplier: cleanParty(payload?.supplier || payload, DEFAULT_SUPPLIER),
        recipient: cleanParty(payload?.recipient, DEFAULT_RECIPIENT),
      };
      await db
        .prepare(
          `INSERT INTO app_settings (key, value, updated_at)
           VALUES ('statement_parties', ?, datetime('now'))
           ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = datetime('now')`
        )
        .bind(JSON.stringify(clean))
        .run();
      await writeAuditLog(db, "admin", "saveStatementSettings", "settings", 1, "거래명세서 공급자·공급받는자 정보 저장");
      return finish(clean);
    }

    default:
      throw new Error(`지원하지 않는 요청입니다: ${action}`);
  }
}

export async function onRequestPost(context) {
  try {
    let body;
    try {
      body = await context.request.json();
    } catch (_) {
      return jsonResponse({ ok: false, error: "요청 JSON 형식이 올바르지 않습니다." }, 400);
    }
    const action = String(body?.action || "");
    const args = Array.isArray(body?.args) ? body.args : [];
    const reqUrl = new URL(context.request.url);
    const reqCtx = {
      cookieHeader: context.request.headers.get("Cookie") || "",
      clientIp: context.request.headers.get("CF-Connecting-IP") || context.request.headers.get("X-Forwarded-For") || "unknown",
      isHttps: reqUrl.protocol === "https:",
    };
    const { result, headers } = await handleYhtAction(action, args, context.env, reqCtx);
    return jsonResponse({ ok: true, result }, 200, headers);
  } catch (err) {
    const message = err && err.message ? err.message : String(err);
    return jsonResponse({ ok: false, error: message }, 200);
  }
}

export function onRequestGet() {
  return jsonResponse({
    ok: true,
    backend: "cloudflare-d1",
    auth: "session-cookie-rbac",
    message: "YHT D1 API is running",
  });
}
