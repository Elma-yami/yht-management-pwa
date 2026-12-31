-- YHT 관리장부 Cloudflare D1 Schema (v1)

CREATE TABLE IF NOT EXISTS orders (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  ledger_key TEXT NOT NULL CHECK (ledger_key IN ('mt', 'gas')),
  order_no TEXT NOT NULL,
  vud TEXT NOT NULL DEFAULT '',
  line TEXT NOT NULL DEFAULT '',
  process TEXT NOT NULL DEFAULT '',
  eqp TEXT NOT NULL DEFAULT '',
  sn TEXT NOT NULL DEFAULT '',
  item TEXT NOT NULL,
  qty REAL NOT NULL,
  price REAL,
  amount REAL,
  order_date TEXT NOT NULL DEFAULT '',
  due_date TEXT NOT NULL DEFAULT '',
  done_date TEXT NOT NULL DEFAULT '',
  status TEXT NOT NULL DEFAULT '대기',
  owner TEXT NOT NULL DEFAULT '',
  billing TEXT NOT NULL DEFAULT '',
  note TEXT NOT NULL DEFAULT '',
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE INDEX IF NOT EXISTS idx_orders_ledger ON orders(ledger_key, id);
CREATE INDEX IF NOT EXISTS idx_orders_order_no ON orders(order_no);
CREATE INDEX IF NOT EXISTS idx_orders_status_billing ON orders(ledger_key, status, billing);

CREATE TABLE IF NOT EXISTS price_items (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item TEXT NOT NULL UNIQUE,
  price REAL NOT NULL,
  sort_order INTEGER NOT NULL DEFAULT 0,
  updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS app_settings (
  key TEXT PRIMARY KEY,
  value TEXT NOT NULL,
  updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
