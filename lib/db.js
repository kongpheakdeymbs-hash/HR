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
  if (env.DB_ALLOW_PUBLIC_KEY_RETRIEVAL === 'true') c.allowPublicKeyRetrieval = true;
  return { ...c, charset: 'utf8mb4' };
}

/**
 * Finds connection settings that work with this server.
 * MySQL 8 uses caching_sha2_password, which needs either TLS or the server's RSA key.
 * If the plain settings fail for that reason (and nothing was set by hand), try TLS first;
 * if the server has no TLS, allow fetching the RSA key from the server.
 */
async function resolveDbConfig(cfg, log = console.log) {
  const tryIt = async c => { const db = await mysql.createConnection(c); await db.query('SELECT 1'); await db.end(); return c; };
  try { return await tryIt(cfg); }
  catch (e) {
    if (e.code !== 'PUBLIC_KEY_RETRIEVAL_NOT_ALLOWED' || cfg.ssl || cfg.allowPublicKeyRetrieval) throw e;
  }
  try {
    const c = await tryIt({ ...cfg, ssl: { rejectUnauthorized: false } });
    log('MySQL 8 sign-in: using an encrypted (TLS) connection.');
    return c;
  } catch (e) {
    if (!/SSL|TLS|secure/i.test(String(e.code) + e.message)) throw e;
  }
  const c = await tryIt({ ...cfg, allowPublicKeyRetrieval: true });
  log('MySQL 8 sign-in: server has no TLS, so the password is sent encrypted with the server\'s RSA key.');
  return c;
}

const MIGRATIONS = [
  ['staff', 'religion', 'VARCHAR(50) NULL'],
  ['staff', 'pob_village', 'VARCHAR(80) NULL'],
  ['staff', 'pob_commune', 'VARCHAR(80) NULL'],
  ['staff', 'pob_district', 'VARCHAR(80) NULL'],
  ['staff', 'pob_province', 'VARCHAR(80) NULL'],
  ['staff', 'addr_house', 'VARCHAR(30) NULL'],
  ['staff', 'addr_street', 'VARCHAR(50) NULL'],
  ['staff', 'addr_village', 'VARCHAR(80) NULL'],
  ['staff', 'addr_commune', 'VARCHAR(80) NULL'],
  ['staff', 'addr_district', 'VARCHAR(80) NULL'],
  ['staff', 'addr_province', 'VARCHAR(80) NULL'],
  ['staff', 'nid_expiry', 'DATE NULL'],
  ['staff', 'general_edu', 'VARCHAR(100) NULL'],
  ['staff', 'tech_level', 'VARCHAR(150) NULL'],
  ['staff', 'languages', 'VARCHAR(200) NULL'],
  ['staff', 'fa_address', 'TEXT NULL'],
  ['staff', 'mo_address', 'TEXT NULL'],
  ['staff', 'gu_name', 'VARCHAR(120) NULL'],
  ['staff', 'gu_gender', 'VARCHAR(1) NULL'],
  ['staff', 'gu_dob', 'DATE NULL'],
  ['staff', 'gu_pob', 'VARCHAR(120) NULL'],
  ['staff', 'gu_job', 'VARCHAR(100) NULL'],
  ['staff', 'gu_phone', 'VARCHAR(40) NULL'],
  ['staff', 'gu_relation', 'VARCHAR(60) NULL'],
  ['staff', 'gu_address', 'TEXT NULL'],
  ['staff_education', 'duration', 'VARCHAR(50) NULL'],
  ['staff', 'doc_check', 'TEXT NULL'],
  ['staff', 'doc_year', 'VARCHAR(4) NULL'],
  ['staff', 'profession', 'VARCHAR(30) NULL'],
  ['staff', 'specialty', 'VARCHAR(30) NULL'],
  ['incoming_letters', 'file_id', 'VARCHAR(40) NULL'],
  ['incoming_letters', 'file_name', 'VARCHAR(255) NULL'],
  ['letters', 'seq2', 'INT NULL'],
];

/** Adds columns that newer versions need to an older database. */
async function migrate(db, log) {
  await db.query('CREATE TABLE IF NOT EXISTS app_settings (k VARCHAR(50) NOT NULL PRIMARY KEY, v TEXT NULL) DEFAULT CHARSET=utf8mb4');
  const schema = fs.readFileSync(path.join(__dirname, '..', 'database.sql'), 'utf8');
  for (const t of ['letters', 'outgoing_letters', 'incoming_letters']) await db.query(new RegExp(`CREATE TABLE IF NOT EXISTS ${t} [\\s\\S]*?;`).exec(schema)[0]);
  const [cols] = await db.query('SELECT table_name AS t, column_name AS c FROM information_schema.columns WHERE table_schema = DATABASE()');
  const have = new Set(cols.map(r => (r.t + '.' + r.c).toLowerCase()));
  let n = 0;
  for (const [t, c, def] of MIGRATIONS) {
    if (have.has((t + '.' + c).toLowerCase())) continue;
    await db.query(`ALTER TABLE \`${t}\` ADD COLUMN \`${c}\` ${def}`); n++;
  }
  const [[role]] = await db.query("SELECT column_type AS t FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = 'users' AND column_name = 'role'");
  if (role && !String(role.t).includes("'office'")) {
    await db.query("ALTER TABLE users MODIFY role ENUM('admin','hr','approver','viewer','office') NOT NULL DEFAULT 'viewer'"); n++;
  }
  if (n) log(`Database updated: ${n} column(s) added or changed.`);
}

/** Creates any missing tables and the first admin account (admin / admin123). Safe to run every start. */
async function ensureSchema(cfg, log = console.log) {
  const db = await mysql.createConnection({ ...cfg, multipleStatements: true });
  try {
    const [have] = await db.query("SELECT table_name AS t FROM information_schema.tables WHERE table_schema = DATABASE() AND table_name IN ('users','stored_files','sessions')");
    const u = have.filter(r => r.t === 'users');
    if (have.length === 3) { await migrate(db, log); return false; }
    const sql = fs.readFileSync(path.join(__dirname, '..', 'database.sql'), 'utf8')
      .replace('__ADMIN_HASH__', await bcrypt.hash('admin123', 10));
    await db.query(sql);
    await migrate(db, log);
    log(u.length ? 'Database updated with new tables.' : 'Database tables created. First sign-in: admin / admin123');
    return true;
  } finally { await db.end(); }
}

module.exports = { dbConfig, resolveDbConfig, ensureSchema };
