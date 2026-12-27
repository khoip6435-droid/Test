CREATE TABLE IF NOT EXISTS users(id TEXT PRIMARY KEY, token_hash TEXT UNIQUE NOT NULL, name TEXT NOT NULL, role TEXT NOT NULL CHECK(role IN('staff','manager')), active INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS sessions(id TEXT PRIMARY KEY, name TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'open', created_at TEXT NOT NULL, closed_at TEXT);
CREATE TABLE IF NOT EXISTS events(event_id TEXT PRIMARY KEY, session_id TEXT NOT NULL, barcode TEXT NOT NULL, employee_name TEXT NOT NULL, user_id TEXT NOT NULL, note TEXT NOT NULL DEFAULT '', scanned_at TEXT NOT NULL, client_created_at TEXT NOT NULL, received_at TEXT NOT NULL, status TEXT NOT NULL, rev INTEGER NOT NULL DEFAULT 0, enqueued_at TEXT, synced_at TEXT, last_error TEXT);
CREATE INDEX IF NOT EXISTS ix_status ON events(status, enqueued_at);
CREATE INDEX IF NOT EXISTS ix_session ON events(session_id, scanned_at);
CREATE TABLE IF NOT EXISTS audit_log(id INTEGER PRIMARY KEY, actor TEXT NOT NULL, action TEXT NOT NULL, target TEXT, before TEXT, after TEXT, at TEXT NOT NULL);
