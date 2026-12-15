-- LUX FO — shift-close checker database (Cloudflare D1)
CREATE TABLE IF NOT EXISTS users (
  id         TEXT PRIMARY KEY,
  email      TEXT NOT NULL UNIQUE COLLATE NOCASE,
  data       TEXT NOT NULL,            -- profile JSON: name, role, sites, empCode, phone, status, lastLogin…
  pw_hash    TEXT,
  pw_salt    TEXT,
  version    INTEGER NOT NULL DEFAULT 1,
  updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS sessions (
  token_hash TEXT PRIMARY KEY,
  user_id    TEXT NOT NULL,
  expires_at INTEGER NOT NULL,
  created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS sessions_user ON sessions(user_id);

CREATE TABLE IF NOT EXISTS login_fail (
  ident    TEXT PRIMARY KEY COLLATE NOCASE,
  count    INTEGER NOT NULL,
  first_at INTEGER NOT NULL
);

-- one row per branch, hotel day and shift (id = branch_yyyymmdd_shift)
CREATE TABLE IF NOT EXISTS shifts (
  id         TEXT PRIMARY KEY,
  branch     TEXT NOT NULL,
  day        TEXT NOT NULL,
  shift      TEXT NOT NULL,
  data       TEXT NOT NULL,
  note_open  INTEGER NOT NULL DEFAULT 0,
  updated_at TEXT NOT NULL,
  updated_by TEXT
);
CREATE INDEX IF NOT EXISTS shifts_branch_day ON shifts(branch, day);
CREATE INDEX IF NOT EXISTS shifts_day ON shifts(day);
CREATE INDEX IF NOT EXISTS shifts_note ON shifts(note_open);

CREATE TABLE IF NOT EXISTS ai_usage (
  day     TEXT NOT NULL,
  user_id TEXT NOT NULL,
  count   INTEGER NOT NULL,
  PRIMARY KEY (day, user_id)
);

CREATE TABLE IF NOT EXISTS audit (
  id      INTEGER PRIMARY KEY AUTOINCREMENT,
  at      TEXT NOT NULL,
  user_id TEXT,
  action  TEXT NOT NULL,
  ref     TEXT,
  note    TEXT
);
CREATE INDEX IF NOT EXISTS audit_ref ON audit(ref);
