// Creates the database (if your MySQL user may), the tables and the first admin account (admin / admin123).
'use strict';
require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });
const mysql = require('mysql2/promise');
const { dbConfig, ensureSchema } = require('../lib/db');

(async () => {
  const cfg = dbConfig();
  if (!/^\w+$/.test(cfg.database)) throw new Error('Database name may only use letters, numbers and _');
  try {
    const { database, ...noDb } = cfg;
    const db = await mysql.createConnection(noDb);
    await db.query(`CREATE DATABASE IF NOT EXISTS \`${database}\` CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci`);
    await db.end();
  } catch (e) { console.log('Skipping CREATE DATABASE (' + e.code + '); using the existing database.'); }
  const made = await ensureSchema(cfg);
  console.log(made ? `Database "${cfg.database}" is ready. Sign in with admin / admin123, then change the password.` : `Database "${cfg.database}" already has its tables. Nothing to do.`);
})().catch(e => { console.error('Setup failed:', e.message); process.exit(1); });
