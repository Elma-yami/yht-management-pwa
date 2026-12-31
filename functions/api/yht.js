// YHT 관리장부 Cloudflare D1 Backend API (Pages Functions)

const VALID_KEYS = new Set(["mt", "gas"]);
const VALID_STATUSES = new Set(["대기", "진행중", "완료"]);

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

function jsonResponse(payload, status = 200) {
  return new Response(JSON.stringify(payload), {
    status,
    headers: {
      "Content-Type": "application/json; charset=UTF-8",
      "Cache-Control": "no-store",
    },
  });
}

function getTodayKST() {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Seoul",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(new Date());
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

async function verifyAdminPassword(inputPw, env) {
  const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
  if (!configured) return false;
  const provided = typeof inputPw === "string" ? inputPw : "";
  if (!provided) return false;
  const enc = new TextEncoder();
  const [aHash, bHash] = await Promise.all([
    crypto.subtle.digest("SHA-256", enc.encode(provided)),
    crypto.subtle.digest("SHA-256", enc.encode(configured)),
  ]);
  const aBytes = new Uint8Array(aHash);
  const bBytes = new Uint8Array(bHash);
  if (typeof crypto.subtle.timingSafeEqual === "function") {
    return crypto.subtle.timingSafeEqual(aBytes, bBytes);
  }
  let diff = 0;
  for (let i = 0; i < aBytes.length; i++) diff |= aBytes[i] ^ bBytes[i];
  return diff === 0;
}

async function requireAdmin(pw, env) {
  const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
  if (!configured) {
    throw new Error("관리자 비밀번호가 서버(Cloudflare 환경변수 ADMIN_PASSWORD)에 설정되지 않았습니다.");
  }
  const ok = await verifyAdminPassword(pw, env);
  if (!ok) {
    throw new Error("비밀번호가 올바르지 않습니다.");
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

export async function handleYhtAction(action, args, env) {
  const db = env?.DB;
  if (!db) throw new Error("Cloudflare D1 데이터베이스 바인딩(DB)이 연결되지 않았습니다.");
  const safeArgs = Array.isArray(args) ? args : [];
  const todayStr = getTodayKST();

  switch (action) {
    case "getAllData": {
      const [pw] = safeArgs;
      const [ledgers, isOwner] = await Promise.all([
        fetchAllLedgers(db),
        verifyAdminPassword(pw, env),
      ]);
      return {
        mt: ledgers.mt,
        gas: ledgers.gas,
        isOwner,
        todayStr,
      };
    }

    case "checkAdminPassword": {
      const [pw] = safeArgs;
      const configured = env && typeof env.ADMIN_PASSWORD === "string" ? env.ADMIN_PASSWORD : "";
      if (!configured) {
        throw new Error("관리자 비밀번호가 서버(Cloudflare 환경변수 ADMIN_PASSWORD)에 설정되지 않았습니다.");
      }
      return await verifyAdminPassword(pw, env);
    }

    case "getPriceTable": {
      const [pw] = safeArgs;
      await requireAdmin(pw, env);
      return await fetchPriceItems(db);
    }

    case "savePriceItem": {
      const [payload, pw] = safeArgs;
      await requireAdmin(pw, env);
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
      return await fetchPriceItems(db);
    }

    case "deletePriceItem": {
      const [itemId, pw] = safeArgs;
      await requireAdmin(pw, env);
      const id = parseRequiredPositiveNumber(itemId, "단가 항목 ID");
      await db.prepare("DELETE FROM price_items WHERE id = ?").bind(id).run();
      return await fetchPriceItems(db);
    }

    case "importPriceItems": {
      const [items, pw] = safeArgs;
      await requireAdmin(pw, env);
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
      return await fetchPriceItems(db);
    }

    case "addRow": {
      const [key, data, pw] = safeArgs;
      await requireAdmin(pw, env);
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
      return await fetchLedgerRows(db, key);
    }

    case "addRowsBulk": {
      const [key, rows, pw] = safeArgs;
      await requireAdmin(pw, env);
      assertValidKey(key);
      if (!Array.isArray(rows) || !rows.length) throw new Error("등록할 건이 없습니다.");
      if (rows.length > 1000) throw new Error("한 번에 1,000건 이하로 등록해 주세요.");
      const priceItems = await fetchPriceItems(db);
      const lookupPrice = buildPriceLookup(priceItems);
      const stmts = rows.map((row) => {
        const rec = prepareOrderInput(row, lookupPrice, todayStr, false);
        return db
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
          );
      });
      await db.batch(stmts);
      return await fetchLedgerRows(db, key);
    }

    case "updateRow": {
      const [key, rowIndex, data, pw] = safeArgs;
      await requireAdmin(pw, env);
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
      return await fetchLedgerRows(db, key);
    }

    case "deleteRows": {
      const [key, ids, pw] = safeArgs;
      await requireAdmin(pw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("삭제할 건을 선택해 주세요.");
      const stmts = ids.map((rawId) => {
        const id = parseRequiredPositiveNumber(rawId, "행 번호");
        return db.prepare("DELETE FROM orders WHERE id = ? AND ledger_key = ?").bind(id, key);
      });
      await db.batch(stmts);
      return await fetchLedgerRows(db, key);
    }

    case "bulkComplete": {
      const [key, ids, pw] = safeArgs;
      await requireAdmin(pw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("납품완료 처리할 건을 선택해 주세요.");
      const stmts = ids.map((rawId) => {
        const id = parseRequiredPositiveNumber(rawId, "행 번호");
        return db
          .prepare(
            `UPDATE orders
             SET status = '완료',
                 done_date = CASE WHEN done_date = '' THEN ? ELSE done_date END,
                 updated_at = datetime('now')
             WHERE id = ? AND ledger_key = ? AND status != '완료'`
          )
          .bind(todayStr, id, key);
      });
      await db.batch(stmts);
      return { rows: await fetchLedgerRows(db, key) };
    }

    case "partialComplete": {
      const [key, rowIndex, deliverQtyRaw, pw] = safeArgs;
      await requireAdmin(pw, env);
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
      return { rows: await fetchLedgerRows(db, key) };
    }

    case "undoComplete": {
      const [key, ids, pw] = safeArgs;
      await requireAdmin(pw, env);
      assertValidKey(key);
      if (!Array.isArray(ids) || !ids.length) throw new Error("납품 취소할 건을 선택해 주세요.");
      const stmts = ids.map((rawId) => {
        const id = parseRequiredPositiveNumber(rawId, "행 번호");
        return db
          .prepare(
            `UPDATE orders
             SET status = '대기', done_date = '', billing = '', updated_at = datetime('now')
             WHERE id = ? AND ledger_key = ? AND status = '완료'`
          )
          .bind(id, key);
      });
      await db.batch(stmts);
      return await fetchLedgerRows(db, key);
    }

    case "previewSettlement": {
      const [requests, pw] = safeArgs;
      await requireAdmin(pw, env);
      if (!Array.isArray(requests)) throw new Error("대조 요청 형식이 올바르지 않습니다.");
      const { mt, gas } = await fetchAllLedgers(db);
      const allRows = [
        ...mt.map((row) => ({ key: "mt", row })),
        ...gas.map((row) => ({ key: "gas", row })),
      ];

      return requests.map((entry) => {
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
      });
    }

    case "commitSettlement": {
      const [items, isUndo, pw] = safeArgs;
      await requireAdmin(pw, env);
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
        verified.push({ key, id });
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
      return await fetchAllLedgers(db);
    }

    case "writeStatement": {
      const [key, ids, pw] = safeArgs;
      await requireAdmin(pw, env);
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

      return {
        statementNo: `YHT-${todayStr.replace(/-/g, "")}-${stamp}`,
        issueDate: todayStr,
        ledgerKey: key,
        ledgerLabel: key === "mt" ? "유지보수" : "국소배기",
        supplier: parties.supplier,
        recipient: parties.recipient,
        rows,
        supplyAmount,
        totalAmount: supplyAmount,
      };
    }

    case "getStatementSettings": {
      const [pw] = safeArgs;
      await requireAdmin(pw, env);
      return await fetchStatementParties(db);
    }

    case "saveStatementSettings": {
      const [payload, pw] = safeArgs;
      await requireAdmin(pw, env);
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
      return clean;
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
    const result = await handleYhtAction(action, args, context.env);
    return jsonResponse({ ok: true, result }, 200);
  } catch (err) {
    const message = err && err.message ? err.message : String(err);
    return jsonResponse({ ok: false, error: message }, 200);
  }
}

export function onRequestGet() {
  return jsonResponse({
    ok: true,
    backend: "cloudflare-d1",
    message: "YHT D1 API is running",
  });
}
