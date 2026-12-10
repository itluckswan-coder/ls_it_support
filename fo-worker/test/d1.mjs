import { DatabaseSync } from 'node:sqlite';
import fs from 'node:fs';
export function makeDB(migration) {
  const db = new DatabaseSync(':memory:');
  db.exec(fs.readFileSync(migration, 'utf8'));
  const stmt = (sql, args = []) => ({
    bind: (...a) => stmt(sql, a),
    first: async () => db.prepare(sql).get(...args) ?? null,
    all: async () => ({ results: db.prepare(sql).all(...args) }),
    run: async () => { db.prepare(sql).run(...args); return { success: true }; }
  });
  return { prepare: sql => stmt(sql), _db: db };
}
