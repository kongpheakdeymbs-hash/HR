// Resets (or creates) the "admin" account with password admin123. Use it if the admin password is lost.
'use strict';
require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });
const mysql = require('mysql2/promise');
const { dbConfig } = require('../lib/db');
const bcrypt = require('bcryptjs');
(async () => {
  const db = await mysql.createConnection(dbConfig());
  const hash = await bcrypt.hash('admin123', 10);
  await db.query(`INSERT INTO users (username, password_hash, full_name, role, active, must_change_pw) VALUES ('admin', ?, 'System administrator', 'admin', 1, 1)
    ON DUPLICATE KEY UPDATE password_hash=VALUES(password_hash), role='admin', active=1, must_change_pw=1`, [hash]);
  await db.end();
  console.log('Admin account reset. Username: admin  Password: admin123');
})().catch(e => { console.error('Failed:', e.message); process.exit(1); });
