// Database settings and first-run table setup, shared by the server and the scripts.
'use strict';
const fs = require('fs');
const path = require('path');
const mysql = require('mysql2/promise');
const bcrypt = require('bcryptjs');

/** Reads DATABASE_URL (mysql://user:pass@host:port/db) or DB_HOST, DB_PORT, DB_USER, DB_PASS, DB_NAME. */
function dbConfig(env = process.env) {
  let c = { host: env.DB_HOST || '127.0.0.1', port: +env.DB_PORT || 3306, user: env.DB_USER || 'root', password: env.DB_PASS || '', database: env.DB_NAME || 'luangme_hr' };
  const url = env.DATABASE_URL || env.MYSQL_URL;
  if (url && /^mysql2?:\/\//i.test(url)) {
    const u = new URL(url.replace(/^mysql2:/i, 'mysql:'));
    c = { host: u.hostname, port: +u.port || 3306, user: decodeURIComponent(u.username), password: decodeURIComponent(u.password), database: decodeURIComponent(u.pathname.replace(/^\//, '')) || c.database };
  }
  if (env.DB_SSL === 'true') c.ssl = { rejectUnauthorized: env.DB_SSL_STRICT !== 'false' };
  return { ...c, charset: 'utf8mb4' };
}

/** Creates any missing tables and the first admin account (admin / admin123). Safe to run every start. */
async function ensureSchema(cfg, log = console.log) {
  const db = await mysql.createConnection({ ...cfg, multipleStatements: true });
  try {
    const [have] = await db.query("SELECT table_name AS t FROM information_schema.tables WHERE table_schema = DATABASE() AND table_name IN ('users','stored_files','sessions')");
    const u = have.filter(r => r.t === 'users');
    if (have.length === 3) return false;
    const sql = fs.readFileSync(path.join(__dirname, '..', 'database.sql'), 'utf8')
      .replace('__ADMIN_HASH__', await bcrypt.hash('admin123', 10));
    await db.query(sql);
    log(u.length ? 'Database updated with new tables.' : 'Database tables created. First sign-in: admin / admin123');
    return true;
  } finally { await db.end(); }
}

module.exports = { dbConfig, ensureSchema };
