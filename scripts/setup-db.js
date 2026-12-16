// Creates the database, tables and the first admin account (username admin / password admin123).
'use strict';
require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });
const fs = require('fs');
const path = require('path');
const mysql = require('mysql2/promise');
const bcrypt = require('bcryptjs');

(async () => {
  const env = process.env, name = env.DB_NAME || 'luangme_hr';
  if (!/^\w+$/.test(name)) throw new Error('DB_NAME may only use letters, numbers and _');
  const db = await mysql.createConnection({ host: env.DB_HOST || '127.0.0.1', port: +env.DB_PORT || 3306, user: env.DB_USER || 'root', password: env.DB_PASS || '', multipleStatements: true, charset: 'utf8mb4' });
  const sql = fs.readFileSync(path.join(__dirname, '..', 'database.sql'), 'utf8')
    .replace(/luangme_hr/g, name)
    .replace('__ADMIN_HASH__', await bcrypt.hash('admin123', 10));
  await db.query(sql);
  await db.end();
  console.log(`Database "${name}" is ready. Sign in with username "admin" and password "admin123", then change the password.`);
})().catch(e => { console.error('Setup failed:', e.message); process.exit(1); });
