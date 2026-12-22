// Sends a full backup of the staff records to a Telegram chat through a Telegram bot,
// once a day at a chosen hour (Cambodia time) and on demand. Settings live in the app_settings table;
// TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID environment variables are used when nothing is saved there.
'use strict';
const zlib = require('zlib');

const API = (process.env.TELEGRAM_API || 'https://api.telegram.org').replace(/\/+$/, '');
const TZ_OFFSET_H = 7;                         // Asia/Phnom_Penh, no daylight saving
const LIMIT = 45 * 1024 * 1024;                // Telegram bots may send files up to 50 MB

async function getAll(pool) {
  const [rows] = await pool.query("SELECT k, v FROM app_settings WHERE k LIKE 'tg_%'");
  const o = Object.fromEntries(rows.map(r => [r.k, r.v]));
  return {
    token: o.tg_token || process.env.TELEGRAM_BOT_TOKEN || '',
    chatId: o.tg_chat || process.env.TELEGRAM_CHAT_ID || '',
    hour: o.tg_hour !== undefined ? +o.tg_hour : 2,
    enabled: o.tg_enabled !== undefined ? o.tg_enabled === '1' : !!(process.env.TELEGRAM_BOT_TOKEN && process.env.TELEGRAM_CHAT_ID),
    lastDate: o.tg_last_date || '', lastAt: o.tg_last_at || '', lastError: o.tg_last_error || '',
  };
}
const put = (pool, k, v) => pool.query('INSERT INTO app_settings (k, v) VALUES (?, ?) ON DUPLICATE KEY UPDATE v = VALUES(v)', [k, v == null ? null : String(v)]);

/** Settings as the admin page sees them: the token is never sent back, only whether one is set. */
async function publicSettings(pool) {
  const s = await getAll(pool);
  return { chatId: s.chatId, hour: s.hour, enabled: s.enabled, hasToken: !!s.token,
    tokenHint: s.token ? '…' + s.token.slice(-4) : '', lastAt: s.lastAt, lastError: s.lastError };
}
async function saveSettings(pool, b) {
  if (typeof b.token === 'string' && b.token.trim()) {
    const t = b.token.trim();
    if (!/^\d{5,15}:[A-Za-z0-9_-]{30,60}$/.test(t)) throw Object.assign(new Error('That does not look like a Telegram bot token (it should look like 123456789:AA...)'), { code: 400 });
    await put(pool, 'tg_token', t);
  }
  if (b.chatId !== undefined) {
    const c = String(b.chatId).trim();
    if (c && !/^(-?\d{3,20}|@[A-Za-z0-9_]{5,32})$/.test(c)) throw Object.assign(new Error('The chat ID should be a number like -1001234567890 (or @channelname)'), { code: 400 });
    await put(pool, 'tg_chat', c);
  }
  if (b.hour !== undefined) await put(pool, 'tg_hour', Math.min(23, Math.max(0, parseInt(b.hour, 10) || 0)));
  if (b.enabled !== undefined) await put(pool, 'tg_enabled', b.enabled ? '1' : '0');
}

const cambodiaNow = () => new Date(Date.now() + TZ_OFFSET_H * 3600e3);   // read with getUTC*
const stamp = d => d.toISOString().slice(0, 16).replace('T', ' ');

/** Builds the backup file: the same JSON array as "Download JSON", so Import can restore it. */
async function buildFile(full, pool) {
  const [ids] = await pool.query('SELECT id FROM staff ORDER BY staff_no');
  const out = [];
  for (const { id } of ids) out.push(await full(pool, id));
  const day = cambodiaNow().toISOString().slice(0, 10);
  let data = Buffer.from(JSON.stringify(out, null, 1), 'utf8'), name = `luang-me-staff-backup-${day}.json`;
  if (data.length > LIMIT) { data = zlib.gzipSync(data, { level: 9 }); name += '.gz'; }
  if (data.length > LIMIT) throw new Error('The backup is larger than Telegram allows (50 MB). Use Download JSON instead.');
  return { data, name, count: out.length };
}

async function send(pool, full, reason = 'manual') {
  const s = await getAll(pool);
  if (!s.token || !s.chatId) throw Object.assign(new Error('Add the Telegram bot token and chat ID first'), { code: 400 });
  try {
    const f = await buildFile(full, pool);
    const form = new FormData();
    form.append('chat_id', s.chatId);
    form.append('caption', `💾 Luang Mè HR backup · ${stamp(cambodiaNow())} (Cambodia time)\n${f.count} staff records · ${reason === 'daily' ? 'daily backup' : 'sent by hand'}\nRestore: Backup & export → Import.`);
    form.append('document', new Blob([f.data], { type: f.name.endsWith('.gz') ? 'application/gzip' : 'application/json' }), f.name);
    const r = await fetch(`${API}/bot${s.token}/sendDocument`, { method: 'POST', body: form, signal: AbortSignal.timeout(120000) });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.ok) throw new Error('Telegram: ' + (j.description || ('HTTP ' + r.status)));
    await put(pool, 'tg_last_at', stamp(cambodiaNow()));
    await put(pool, 'tg_last_error', '');
    return { count: f.count, file: f.name, bytes: f.data.length };
  } catch (e) {
    const msg = String(e.message || e).replace(s.token, '***').slice(0, 300);   // never log or show the token
    await put(pool, 'tg_last_error', `${stamp(cambodiaNow())} ${msg}`);
    throw Object.assign(new Error(msg), { code: e.code === 400 ? 400 : 502 });
  }
}

/** Checks every minute; sends once a day after the chosen hour. Claiming the day in the database
 *  first means only one copy of the app sends it, even if several are running. */
function startSchedule(getPool, full, log = console.log) {
  const tick = async () => {
    const pool = getPool(); if (!pool) return;
    try {
      const s = await getAll(pool);
      if (!s.enabled || !s.token || !s.chatId) return;
      const now = cambodiaNow(), day = now.toISOString().slice(0, 10);
      if (now.getUTCHours() < s.hour || s.lastDate === day) return;
      await pool.query("INSERT IGNORE INTO app_settings (k, v) VALUES ('tg_last_date', '')");
      const [r] = await pool.query("UPDATE app_settings SET v = ? WHERE k = 'tg_last_date' AND (v IS NULL OR v <> ?)", [day, day]);
      if (!r.affectedRows) return;
      const out = await send(pool, full, 'daily');
      log(`Telegram backup sent: ${out.count} records, ${out.file}`);
    } catch (e) { log('Telegram backup failed: ' + e.message); }
  };
  setTimeout(tick, 20000);
  return setInterval(tick, 60000);
}

module.exports = { publicSettings, saveSettings, send, startSchedule };
