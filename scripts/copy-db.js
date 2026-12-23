// Copies all HR data (staff, documents, accounts, settings, activity log) from an old MySQL database to a new one.
//   SOURCE_DATABASE_URL = the old database (only read, never changed)
//   DATABASE_URL        = the new database
// It refuses to run when the new database already holds staff. KEEP_NEW_STAFF=true copies anyway and keeps those
// staff as well; it still stops if one of them has the same staff number or id as an old record.
// Once a copy has finished, running it again does nothing, so it is safe to leave in a start command: node scripts/copy-db.js && node server.js
'use strict';
require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });
const mysql = require('mysql2/promise');
const { dbConfig, resolveDbConfig, ensureSchema } = require('../lib/db');

// Parents before children. Sign-in sessions are not copied: people sign in again on the new site.
const TABLES = ['users', 'staff', 'staff_children', 'staff_education', 'staff_status', 'staff_ranks', 'staff_positions',
  'staff_experience', 'staff_awards', 'staff_discipline', 'staff_documents', 'stored_files', 'audit_log', 'app_settings'];
const KEY = { app_settings: 'k' };
const DONE = 'copied_from_old_db';
const q = c => '`' + c + '`';

async function columns(db, table) {
  const [r] = await db.query('SELECT column_name AS c FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = ? ORDER BY ordinal_position', [table]);
  return r.map(x => x.c);
}

const CHILDREN = TABLES.filter(t => t.startsWith('staff_'));

/** Reads the staff that were added on the new site, with everything that belongs to them. */
async function readKept(db) {
  const kept = {};
  for (const t of ['staff', ...CHILDREN, 'audit_log']) [kept[t]] = await db.query(`SELECT * FROM ${q(t)}`);
  [kept.stored_files] = await db.query('SELECT * FROM stored_files WHERE id IN (SELECT file_path FROM staff_documents WHERE file_path IS NOT NULL)');
  return kept;
}
async function writeKept(db, kept) {
  for (const s of kept.staff) {
    const [[same]] = await db.query('SELECT staff_no FROM staff WHERE staff_no = ? OR id = ?', [s.staff_no, s.id]);
    if (same) throw new Error(`Staff number ${s.staff_no} is in both databases. Nothing was copied.`);
  }
  for (const t of ['staff', ...CHILDREN, 'stored_files', 'audit_log']) {
    for (const row of kept[t]) {
      const o = { ...row };
      if (t !== 'staff' && t !== 'stored_files') delete o.id;                          // numbered again after the old rows
      await db.query(`INSERT INTO ${q(t)} (${Object.keys(o).map(q).join(',')}) VALUES (?)`, [Object.values(o)]);
    }
  }
}

/** Rows and a content checksum of a table, over the given columns, so both sides can be compared. */
async function fingerprint(db, table, cols) {
  const parts = cols.map(c => `COALESCE(SHA2(${q(c)}, 256), '-')`).join(',');
  const [[r]] = await db.query(`SELECT COUNT(*) AS n, COALESCE(SUM(CAST(CONV(LEFT(SHA2(CONCAT_WS('|', ${parts}), 256), 12), 16, 10) AS UNSIGNED)), 0) AS s FROM ${q(table)}`);
  return { n: Number(r.n), s: String(r.s) };
}

async function copy(srcCfg, dstCfg, { keep = false, log = console.log } = {}) {
  if (srcCfg.host === dstCfg.host && srcCfg.port === dstCfg.port && srcCfg.database === dstCfg.database) throw new Error('The old and the new database are the same.');
  const dst0 = await resolveDbConfig(dstCfg, () => {});
  await ensureSchema(dst0, log);
  const opts = { dateStrings: true, supportBigNumbers: true, bigNumberStrings: true };
  const dst = await mysql.createConnection({ ...dst0, ...opts });
  let src;
  try {
    const [[done]] = await dst.query('SELECT v FROM app_settings WHERE k = ?', [DONE]);
    if (done) { log(`Data was already copied on ${done.v}. Nothing to do.`); return false; }
    const [[{ n }]] = await dst.query('SELECT COUNT(*) AS n FROM staff');
    if (Number(n) && !keep) throw new Error(`The new database already has ${n} staff records. Nothing was copied.`);

    src = await mysql.createConnection({ ...await resolveDbConfig(srcCfg, () => {}), ...opts });
    await src.query('SET TRANSACTION ISOLATION LEVEL REPEATABLE READ');
    await src.query('START TRANSACTION WITH CONSISTENT SNAPSHOT, READ ONLY');
    await dst.beginTransaction();
    try {
      const kept = Number(n) ? await readKept(dst) : null;
      for (const t of [...TABLES].reverse()) await dst.query(`DELETE FROM ${q(t)}`);   // undone if anything below fails
      for (const t of TABLES) {
        const have = await columns(src, t);
        if (!have.length) { log(`${t}: not in the old database, skipped`); continue; }
        const cols = await columns(dst, t), lost = have.filter(c => !cols.includes(c));
        if (lost.length) throw new Error(`Table ${t} has columns the new database lacks: ${lost.join(', ')}`);
        const key = KEY[t] || 'id', list = have.map(q).join(',');
        const [ids] = await src.query(`SELECT ${q(key)} AS id FROM ${q(t)} ORDER BY ${q(key)}`);
        const step = t === 'stored_files' ? 1 : 50;                                     // files can be 10 MB each
        for (let i = 0; i < ids.length; i += step) {
          const [rows] = await src.query({ sql: `SELECT ${list} FROM ${q(t)} WHERE ${q(key)} IN (?)`, rowsAsArray: true }, [ids.slice(i, i + step).map(x => x.id)]);
          await dst.query(`INSERT INTO ${q(t)} (${list}) VALUES ?`, [rows]);
        }
        const a = await fingerprint(src, t, have), b = await fingerprint(dst, t, have);
        if (a.n !== b.n || a.s !== b.s) throw new Error(`Table ${t} does not match after copying (${a.n} rows before, ${b.n} after).`);
        log(`${t}: ${b.n} rows copied and checked`);
      }
      if (kept) { await writeKept(dst, kept); log(`${kept.staff.length} staff added on the new site were kept`); }
      await dst.query('INSERT INTO app_settings (k, v) VALUES (?, ?)', [DONE, new Date().toISOString()]);
      await dst.commit();
    } catch (e) { await dst.rollback(); throw e; }
    log('All data copied. The old database was not changed.');
    return true;
  } finally { if (src) await src.end(); await dst.end(); }
}

module.exports = { copy };

if (require.main === module) (async () => {
  if (!process.env.SOURCE_DATABASE_URL) { console.log('SOURCE_DATABASE_URL is not set, so there is nothing to copy.'); return; }
  await copy(dbConfig({ DATABASE_URL: process.env.SOURCE_DATABASE_URL }), dbConfig(), { keep: process.env.KEEP_NEW_STAFF === 'true' });
})().catch(e => { console.error('Copy failed, the new database was left as it was:', e.message || e.code); process.exit(1); });
