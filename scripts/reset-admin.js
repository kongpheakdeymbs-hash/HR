// Resets (or creates) the "admin" account with password admin123. Use it if the admin password is lost.
'use strict';
require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });
const mysql = require('mysql2/promise');
const bcrypt = require('bcryptjs');
(async () => {
  const env = process.env;
  const db = await mysql.createConnection({ host: env.DB_HOST || '127.0.0.1', port: +env.DB_PORT || 3306, user: env.DB_USER || 'root', password: env.DB_PASS || '', database: env.DB_NAME || 'luangme_hr' });
  const hash = await bcrypt.hash('admin123', 10);
  await db.query(`INSERT INTO users (username, password_hash, full_name, role, active, must_change_pw) VALUES ('admin', ?, 'System administrator', 'admin', 1, 1)
    ON DUPLICATE KEY UPDATE password_hash=VALUES(password_hash), role='admin', active=1, must_change_pw=1`, [hash]);
  await db.end();
  console.log('Admin account reset. Username: admin  Password: admin123');
})().catch(e => { console.error('Failed:', e.message); process.exit(1); });
