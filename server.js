// Luang Mè Hospital HR system: Node.js (Express) + MySQL API
'use strict';
require('dotenv').config();
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const session = require('express-session');
const MySQLStore = require('express-mysql-session')(session);
const mysql = require('mysql2/promise');
const bcrypt = require('bcryptjs');
const multer = require('multer');
const helmet = require('helmet');
const { rateLimit } = require('express-rate-limit');
const { dbConfig, resolveDbConfig, ensureSchema } = require('./lib/db');
const { buildBioDocx } = require('./lib/bio-docx');
const { buildChecklistDocx } = require('./lib/checklist-docx');
const { buildLetterDocx, LETTER_KINDS, LETTER_FIELDS } = require('./lib/letter-docx');
const { buildRegisterDocx } = require('./lib/register-docx');
const { buildRegisterXlsx } = require('./lib/register-xlsx');
const tg = require('./lib/telegram-backup');

const env = process.env;
const PORT = +env.PORT || 3000;
const MAX_MB = +env.MAX_UPLOAD_MB || 10;
let DB = dbConfig();
let pool; // created at start-up, once working connection settings are known

/* ---------- field maps: JSON key => column ---------- */
const MAIN = {staffNo:'staff_no',civilId:'civil_id',nid:'nid',lastKh:'last_kh',firstKh:'first_kh',lastEn:'last_en',firstEn:'first_en',
  gender:'gender',dob:'dob',nationality:'nationality',marital:'marital',phone:'phone',email:'email',type:'type',dept:'dept',position:'position',
  startDate:'start_date',license:'license',pob:'pob',address:'address',permAddress:'perm_address',photo:'photo',
  fa_name:'fa_name',fa_nameEn:'fa_name_en',fa_dob:'fa_dob',fa_nationality:'fa_nationality',fa_job:'fa_job',fa_alive:'fa_alive',fa_phone:'fa_phone',fa_pob:'fa_pob',
  mo_name:'mo_name',mo_nameEn:'mo_name_en',mo_dob:'mo_dob',mo_nationality:'mo_nationality',mo_job:'mo_job',mo_alive:'mo_alive',mo_phone:'mo_phone',mo_pob:'mo_pob',
  sp_name:'sp_name',sp_nameEn:'sp_name_en',sp_marriageNo:'sp_marriage_no',sp_nid:'sp_nid',sp_dob:'sp_dob',sp_nationality:'sp_nationality',sp_job:'sp_job',sp_workplace:'sp_workplace',sp_phone:'sp_phone',sp_alive:'sp_alive',sp_pob:'sp_pob',sp_address:'sp_address',
  religion:'religion',pobVillage:'pob_village',pobCommune:'pob_commune',pobDistrict:'pob_district',pobProvince:'pob_province',addrHouse:'addr_house',addrStreet:'addr_street',addrVillage:'addr_village',addrCommune:'addr_commune',addrDistrict:'addr_district',addrProvince:'addr_province',nidExpiry:'nid_expiry',generalEdu:'general_edu',techLevel:'tech_level',languages:'languages',fa_address:'fa_address',mo_address:'mo_address',gu_name:'gu_name',gu_gender:'gu_gender',gu_dob:'gu_dob',gu_pob:'gu_pob',gu_job:'gu_job',gu_phone:'gu_phone',gu_relation:'gu_relation',gu_address:'gu_address',docCheck:'doc_check',docYear:'doc_year',profession:'profession',specialty:'specialty'};
const LISTS = {
  children:['staff_children',{name:'name',nameEn:'name_en',birthCert:'birth_cert',nid:'nid',gender:'gender',dob:'dob',job:'job'}],
  education:['staff_education',{level:'level',cert:'cert',major:'major',institution:'institution',country:'country',start:'start_date',end:'end_date',duration:'duration'}],
  status:['staff_status',{refNo:'ref_no',refDate:'ref_date',refType:'ref_type',status:'status',unit:'unit',note:'note'}],
  ranks:['staff_ranks',{refNo:'ref_no',refDate:'ref_date',refType:'ref_type',rank:'rank',grade:'grade',unit:'unit'}],
  positions:['staff_positions',{refNo:'ref_no',refDate:'ref_date',refType:'ref_type',position:'position',dept:'dept',unit:'unit'}],
  experience:['staff_experience',{org:'org',role:'role',start:'start_date',end:'end_date',skills:'skills'}],
  awards:['staff_awards',{refNo:'ref_no',refDate:'ref_date',refType:'ref_type',award:'award',unit:'unit',reason:'reason'}],
  discipline:['staff_discipline',{refNo:'ref_no',refDate:'ref_date',refType:'ref_type',penalty:'penalty',unit:'unit',reason:'reason'}],
  documents:['staff_documents',{code:'code',docType:'doc_type',refNo:'ref_no',refDate:'ref_date',name:'name',link:'link',filePath:'file_path',fileName:'file_name'}],
};
const SECTIONS = ['personal','parents','spouse','guarantor','checklist',...Object.keys(LISTS)];
const ROLES = ['admin','hr','approver','viewer','office'];
// 'office' (Administration Office) may only work with letters: every HR page and record is closed to it.
// The letters are closed to HR in turn; only an Administrator has both.
const HR_VIEW = ['admin','hr','approver','viewer'], LETTER_ROLES = ['admin','office'];

/* ---------- helpers ---------- */
class HttpError extends Error { constructor(code, msg) { super(msg); this.code = code; } }
const fail = (code, msg) => { throw new HttpError(code, msg); };
const q = c => '`' + c + '`';
const isDateCol = c => /(^|_)(dob|date|expiry)$/.test(c);
/** The 9-document checklist, kept as JSON: [{ has: 'yes'|'no'|'', reason, date }]. */
function checklist(v) {
  let a = v;
  if (typeof a === 'string') { try { a = JSON.parse(a); } catch { return null; } }
  if (!Array.isArray(a)) return null;
  const out = Array.from({ length: 9 }, (_, i) => {
    const x = a[i] && typeof a[i] === 'object' ? a[i] : {};
    return { has: ['yes', 'no'].includes(x.has) ? x.has : '', reason: String(x.reason || '').trim().slice(0, 300),
      date: /^\d{4}-\d{2}-\d{2}$/.test(String(x.date || '')) ? String(x.date) : '' };
  });
  return out.some(x => x.has || x.reason || x.date) ? JSON.stringify(out) : null;
}
function val(v, col) {
  if (col === 'doc_check') return v === null || v === undefined || v === '' ? null : checklist(v);
  if (v === null || v === undefined || typeof v === 'object') return null;
  v = String(v).trim();
  if (v === '') return null;
  if (isDateCol(col) && !/^\d{4}-\d{2}-\d{2}$/.test(v)) return null;
  if (col === 'photo' && !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(v)) return null;
  if (col === 'link' && !/^https:\/\//i.test(v)) return null;
  if (col === 'gender' && !['M','F'].includes(v)) return null;
  if (col === 'doc_year' && !/^\d{4}$/.test(v)) return null;
  return v;
}
const toJson = (row, map) => Object.fromEntries(Object.entries(map).map(([k, c]) => [k, row[c] ?? '']));
const ms = d => d ? new Date(d.replace(' ', 'T')).getTime() : null;
function summary(r, all = false) {
  const o = toJson(r, MAIN);
  if (!all) for (const k of ['fa_pob','mo_pob','sp_pob','fa_address','mo_address','gu_address','sp_address']) delete o[k];
  return Object.assign(o, { id: r.id, approval: r.approval, changed: r.changed ? r.changed.split(',') : [],
    returnNote: r.return_note || '', updatedAt: ms(r.updated_at), approvedAt: ms(r.approved_at) });
}
async function full(db, id) {
  const [[r]] = await db.query('SELECT * FROM staff WHERE id=?', [id]);
  if (!r) return null;
  const o = summary(r, true);
  for (const [k, [t, map]] of Object.entries(LISTS)) {
    const [rows] = await db.query(`SELECT * FROM ${t} WHERE staff_id=? ORDER BY sort_order, id`, [id]);
    o[k] = rows.map(x => toJson(x, map));
  }
  return o;
}
async function audit(db, req, staffId, action, detail = '') {
  await db.query('INSERT INTO audit_log (user_id, staff_id, action, detail) VALUES (?,?,?,?)',
    [req.session.user?.id ?? null, staffId, action, String(detail).slice(0, 255)]);
}
/** Save one staff record inside a transaction. sections: list names to replace (null = every list present). */
async function saveRecord(db, req, r, sections, keepApproval = false) {
  const id = /^[a-z0-9]{6,20}$/.test(String(r.id || '')) ? r.id : crypto.randomBytes(7).toString('hex');
  for (const k of ['staffNo','lastKh','firstKh']) if (val(r[k], 'x') === null) fail(400, 'Missing required field: ' + k);
  const [[dup]] = await db.query('SELECT id FROM staff WHERE staff_no=? AND id<>?', [String(r.staffNo).trim(), id]);
  if (dup) fail(409, 'That staff number is already used');
  const cols = [], vals = [];
  for (const [k, c] of Object.entries(MAIN)) if (k in r) { cols.push(c); vals.push(val(r[k], c)); }
  const approval = keepApproval && ['draft','pending','approved','returned'].includes(r.approval) ? r.approval : 'pending';
  const [[old]] = await db.query('SELECT changed FROM staff WHERE id=?', [id]);
  let changed = old?.changed ? old.changed.split(',') : [];
  for (const s of [].concat(r.changedSection || [])) if (SECTIONS.includes(s)) changed.push(s);
  changed = approval === 'pending' ? [...new Set(changed)].join(',') : null;
  cols.push('approval', 'changed', 'updated_by'); vals.push(approval, changed, req.session.user.id);
  if (approval === 'pending') { cols.push('return_note'); vals.push(null); }
  if (old) await db.query(`UPDATE staff SET ${cols.map(c => q(c) + '=?').join(',')} WHERE id=?`, [...vals, id]);
  else await db.query(`INSERT INTO staff (${[...cols, 'id'].map(q).join(',')}) VALUES (${[...cols, 'id'].map(() => '?').join(',')})`, [...vals, id]);
  for (const [k, [t, map]] of Object.entries(LISTS)) {
    if (!Array.isArray(r[k])) continue;
    if (sections && !sections.includes(k)) continue;
    await db.query(`DELETE FROM ${t} WHERE staff_id=?`, [id]);
    const c = Object.values(map);
    let i = 0;
    for (const row of r[k]) {
      if (!row || typeof row !== 'object') continue;
      await db.query(`INSERT INTO ${t} (staff_id, sort_order, ${c.map(q).join(',')}) VALUES (?,?,${c.map(() => '?').join(',')})`,
        [id, i++, ...Object.entries(map).map(([jk, col]) => val(row[jk], col))]);
    }
  }
  return id;
}
async function tx(fn) {
  const db = await pool.getConnection();
  try { await db.beginTransaction(); const out = await fn(db); await db.commit(); return out; }
  catch (e) { await db.rollback().catch(() => {}); throw e; }
  finally { db.release(); }
}

/* ---------- app ---------- */
const app = express();
app.set('trust proxy', 1);
app.use(helmet({ contentSecurityPolicy: { directives: {
  'default-src': ["'self'"], 'script-src': ["'self'", "'unsafe-inline'"], 'style-src': ["'self'", "'unsafe-inline'", 'https://fonts.googleapis.com'],
  'font-src': ["'self'", 'https://fonts.gstatic.com'], 'img-src': ["'self'", 'data:', 'blob:'], 'frame-src': ["'self'"] } } }));
app.use(express.json({ limit: '25mb' }));
app.use(session({
  name: 'lmhr.sid', secret: env.SESSION_SECRET || 'change-me', resave: false, saveUninitialized: false,
  store: new MySQLStore({ createDatabaseTable: false }, { query: (sql, params, cb) => pool ? pool.pool.query(sql, params, cb) : cb(new Error('Database not ready')) }),
  cookie: { httpOnly: true, sameSite: 'strict', secure: env.COOKIE_SECURE === 'true', maxAge: 10 * 60 * 60 * 1000 },
}));
// Reject cross-site JSON posts: browsers must send JSON or multipart from this origin
app.use('/api', (req, res, next) => {
  if (req.method === 'POST' && !req.is('application/json') && !req.is('multipart/form-data')) return res.status(415).json({ error: 'Expected JSON' });
  next();
});
const need = (...roles) => (req, res, next) => {
  const u = req.session.user;
  if (!u) return res.status(401).json({ error: 'Please sign in' });
  if (roles.length && !roles.includes(u.role)) return res.status(403).json({ error: 'Your account is not allowed to do this' });
  next();
};
const h = fn => (req, res, next) => Promise.resolve(fn(req, res)).catch(next);
const api = express.Router();

api.get('/health', h(async (req, res) => { await pool.query('SELECT 1'); res.json({ ok: true }); }));

api.get('/me', (req, res) => res.json({ user: req.session.user || null }));

api.post('/login', rateLimit({ windowMs: 5 * 60 * 1000, limit: 10, message: { error: 'Too many attempts. Wait 5 minutes.' } }), h(async (req, res) => {
  const [[u]] = await pool.query('SELECT * FROM users WHERE username=? AND active=1', [String(req.body.username || '').trim()]);
  if (!u || !(await bcrypt.compare(String(req.body.password || ''), u.password_hash))) fail(401, 'Wrong username or password');
  await new Promise((ok, no) => req.session.regenerate(e => e ? no(e) : ok()));
  req.session.user = { id: u.id, username: u.username, name: u.full_name, role: u.role, mustChangePw: !!u.must_change_pw };
  await pool.query('UPDATE users SET last_login=NOW() WHERE id=?', [u.id]);
  await audit(pool, req, null, 'login');
  res.json({ user: req.session.user });
}));

api.post('/logout', (req, res) => req.session.destroy(() => { res.clearCookie('lmhr.sid'); res.json({ ok: true }); }));

api.post('/password', need(), h(async (req, res) => {
  const [[u]] = await pool.query('SELECT password_hash FROM users WHERE id=?', [req.session.user.id]);
  if (!u || !(await bcrypt.compare(String(req.body.old || ''), u.password_hash))) fail(403, 'Current password is wrong');
  if (String(req.body.new || '').length < 8) fail(400, 'New password must be at least 8 characters');
  await pool.query('UPDATE users SET password_hash=?, must_change_pw=0 WHERE id=?', [await bcrypt.hash(String(req.body.new), 10), req.session.user.id]);
  req.session.user.mustChangePw = false;
  res.json({ ok: true });
}));

api.get('/list', need(...HR_VIEW), h(async (req, res) => {
  const [rows] = await pool.query('SELECT * FROM staff ORDER BY staff_no');
  // status history (leave, resigned, ...) lets the dashboard count staff for any month
  const [st] = await pool.query('SELECT staff_id, status, ref_date FROM staff_status ORDER BY staff_id, sort_order, id');
  const hist = new Map();
  for (const x of st) { if (!hist.has(x.staff_id)) hist.set(x.staff_id, []); hist.get(x.staff_id).push({ status: x.status, refDate: x.ref_date || '' }); }
  res.json({ staff: rows.map(r => Object.assign(summary(r), { status: hist.get(r.id) || [] })) });
}));

api.get('/get', need(...HR_VIEW), h(async (req, res) => {
  const r = await full(pool, String(req.query.id || ''));
  if (!r) fail(404, 'Not found');
  res.json({ staff: r });
}));

api.post('/save', need('admin', 'hr'), h(async (req, res) => {
  const r = req.body.record; if (!r || typeof r !== 'object') fail(400, 'No record');
  const sec = SECTIONS.includes(req.body.section) ? req.body.section : 'personal';
  r.changedSection = [sec];
  const id = await tx(async db => { const id = await saveRecord(db, req, r, LISTS[sec] ? [sec] : []); await audit(db, req, id, 'save', sec); return id; });
  res.json({ staff: await full(pool, id) });
}));

api.post('/approve', need('admin', 'approver'), h(async (req, res) => {
  const id = String(req.body.id || '');
  await pool.query("UPDATE staff SET approval='approved', approved_at=NOW(), approved_by=?, changed=NULL, return_note=NULL WHERE id=?", [req.session.user.id, id]);
  await audit(pool, req, id, 'approve');
  res.json({ ok: true });
}));

api.post('/return', need('admin', 'approver'), h(async (req, res) => {
  const id = String(req.body.id || ''), note = String(req.body.note || '').trim().slice(0, 1000);
  await pool.query("UPDATE staff SET approval='returned', return_note=? WHERE id=?", [note, id]);
  await audit(pool, req, id, 'return', note);
  res.json({ ok: true });
}));

api.post('/delete', need('admin'), h(async (req, res) => {
  const id = String(req.body.id || '');
  await pool.query('DELETE FROM stored_files WHERE id IN (SELECT file_path FROM staff_documents WHERE staff_id=? AND file_path IS NOT NULL)', [id]);
  await pool.query('DELETE FROM staff WHERE id=?', [id]);
  await audit(pool, req, id, 'delete');
  res.json({ ok: true });
}));

api.get('/export', need('admin', 'hr'), h(async (req, res) => {
  const [ids] = await pool.query('SELECT id FROM staff ORDER BY staff_no');
  const out = []; for (const { id } of ids) out.push(await full(pool, id));
  res.json({ staff: out });
}));

api.post('/import', need('admin'), h(async (req, res) => {
  const list = req.body.records; if (!Array.isArray(list)) fail(400, 'No records');
  const n = await tx(async db => {
    let n = 0;
    for (const r of list) if (r && typeof r === 'object' && r.staffNo) { await saveRecord(db, req, r, null, true); n++; }
    await audit(db, req, null, 'import', n + ' records');
    return n;
  });
  res.json({ imported: n });
}));

const OK_TYPES = { '.pdf': 'application/pdf', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.png': 'image/png' };
const MAGIC = { 'application/pdf': '25504446', 'image/jpeg': 'ffd8ff', 'image/png': '89504e47' };
// Files are kept inside MySQL (table stored_files), so they survive restarts and redeploys on cloud hosting.
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: MAX_MB * 1048576, files: 1 },
  fileFilter: (req, f, cb) => cb(null, OK_TYPES[path.extname(f.originalname).toLowerCase()] === f.mimetype),
});
/** Checks and stores an uploaded file. Files of incoming letters have ids starting with "in-", which keeps them apart from staff documents. */
async function storeFile(f, prefix = '') {
  if (!f) fail(400, 'Only PDF, JPG or PNG files up to ' + MAX_MB + ' MB');
  if (!f.buffer.subarray(0, 4).toString('hex').startsWith(MAGIC[f.mimetype])) fail(400, 'That file is not a real PDF, JPG or PNG');
  const id = prefix + crypto.randomBytes(16).toString('hex') + path.extname(f.originalname).toLowerCase();
  await pool.query('INSERT INTO stored_files (id, mime, size, data) VALUES (?,?,?,?)', [id, f.mimetype, f.size, f.buffer]);
  return { filePath: id, fileName: Buffer.from(f.originalname, 'latin1').toString('utf8').slice(0, 200) };
}
function sendFile(res, f, name) {
  res.type(f.mime);
  res.setHeader('Content-Disposition', `inline; filename*=UTF-8''${encodeURIComponent(name)}`);
  res.send(f.data);
}
api.post('/upload', need('admin', 'hr'), upload.single('file'), h(async (req, res) => {
  const out = await storeFile(req.file);
  // tidy up files that were uploaded more than a day ago but never saved on a document
  pool.query("DELETE FROM stored_files WHERE created_at < NOW() - INTERVAL 1 DAY AND id NOT LIKE 'in-%' AND id NOT IN (SELECT file_path FROM staff_documents WHERE file_path IS NOT NULL)").catch(() => {});
  res.json(out);
}));

api.get('/file', need(...HR_VIEW), h(async (req, res) => {
  const p = path.basename(String(req.query.p || ''));
  const [[d]] = await pool.query('SELECT file_name FROM staff_documents WHERE file_path=? LIMIT 1', [p]);
  const [[f]] = await pool.query('SELECT mime, data FROM stored_files WHERE id=?', [p]);
  if (!d || !f) fail(404, 'Not found');
  sendFile(res, f, d.file_name || p);
}));

// Word export of the "ជីវប្រវត្តិសង្ខេប" form, filled from the values the app sends
api.post('/bio-docx', need(...HR_VIEW), h(async (req, res) => {
  const bio = req.body.bio; if (!bio || typeof bio !== 'object') fail(400, 'No data');
  const buf = await buildBioDocx(bio);
  const name = String(req.body.filename || 'biography').replace(/[\\/:*?"<>|\r\n]+/g, '_').slice(0, 120) + '.docx';
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  res.setHeader('Content-Disposition', `attachment; filename="biography.docx"; filename*=UTF-8''${encodeURIComponent(name)}`);
  res.send(buf);
}));

// Word export of the "បញ្ជីរាយឈ្មោះឯកសារ" checklist (9 documents for the Administration and HR office)
api.post('/checklist-docx', need(...HR_VIEW), h(async (req, res) => {
  const b = req.body || {};
  const items = JSON.parse(checklist(b.items) || '[]').map((x, i) => ({ ...x, date: String((b.items[i] || {}).dateText || x.date || '').slice(0, 60) }));
  const buf = await buildChecklistDocx({ year: String(b.year || ''), name: String(b.name || '').slice(0, 120), items });
  const name = String(b.filename || 'checklist').replace(/[\\/:*?"<>|\r\n]+/g, '_').slice(0, 120) + '.docx';
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  res.setHeader('Content-Disposition', `attachment; filename="checklist.docx"; filename*=UTF-8''${encodeURIComponent(name)}`);
  res.send(buf);
}));

// Administration Office letters: the list of issued letters, saving one, and its Word file.
// They can hold a salary, so only admin, HR and the Administration Office may see them.
/** How many people a nomination letter names after the first one (one line each). */
const moreNames = data => Math.max(0, String(data.nominees || '').split('\n').filter(x => x.trim()).length - 1);
const letterRow = r => ({ id: r.id, kind: r.kind, year: r.year, seq: r.seq, seq2: r.seq2, staffId: r.staff_id, staffNo: r.staff_no || '', staffName: r.staff_name,
  signDate: r.sign_date || '', withPhoto: !!r.with_photo, data: JSON.parse(r.data), more: moreNames(JSON.parse(r.data)), by: r.by_name || '', createdAt: ms(r.created_at) });
// Register of outgoing letters: the letter types, and those whose numbers are also given out on the Administration Office page
const OUT_TYPES = ['ដអ','បគក','បថគ','បបក','របក','លផព','លថគ','លធដ','លបជ','លស','លអជ','វប','វវ','សសរ','សជណ','ឧទន'];
const OUT_KIND = { 'វប': 'certificate', 'លបជ': 'confirmation', 'ឧទន': 'nomination', 'លធដ': 'travel', 'បបក': 'mission' }, OUT_MAX = 1000;
// A mission order is the second page of a travel letter, so its number is in seq2 of that letter.
const numberAt = kind => kind === 'mission' ? ['travel', 'seq2'] : [kind, 'seq'];
const LETTER_SQL = "SELECT l.*, COALESCE(NULLIF(u.full_name,''), u.username) AS by_name FROM letters l LEFT JOIN users u ON u.id=l.created_by";
// The only staff details an Administration Office account gets: what is printed on the letters.
const LETTER_STAFF = ['staffNo','lastKh','firstKh','lastEn','firstEn','gender','dob','nationality','civilId','position','profession','specialty','techLevel','startDate',
  'pob','pobVillage','pobCommune','pobDistrict','pobProvince','address','addrHouse','addrStreet','addrVillage','addrCommune','addrDistrict','addrProvince'];
const LEFT = ['transfer','retired','resigned','terminated','deceased'];
api.get('/letter_staff', need(...LETTER_ROLES), h(async (req, res) => {
  const today = new Date(Date.now() + 7 * 3600e3).toISOString().slice(0, 10);   // Cambodia
  const [rows] = await pool.query(`SELECT id, type, approval, photo IS NOT NULL AS has_photo, ${LETTER_STAFF.map(k => q(MAIN[k])).join(',')} FROM staff ORDER BY staff_no`);
  const [st] = await pool.query("SELECT staff_id, status, ref_date FROM staff_status WHERE ref_date IS NULL OR ref_date<=? ORDER BY COALESCE(ref_date,''), sort_order, id", [today]);
  const last = new Map(st.map(x => [x.staff_id, x.status]));
  res.json({ staff: rows.map(r => ({ id: r.id, ...toJson(r, Object.fromEntries(LETTER_STAFF.map(k => [k, MAIN[k]]))), approval: r.approval, hasPhoto: !!r.has_photo,
    working: !(r.start_date > today) && !LEFT.includes(last.get(r.id)) && r.type !== 'retired' })) });
}));

api.get('/letters', need(...LETTER_ROLES), h(async (req, res) => {
  const [rows] = await pool.query(LETTER_SQL + ' ORDER BY l.id DESC');
  const [out] = await pool.query('SELECT type, year, seq FROM outgoing_letters WHERE type IN (?)', [Object.keys(OUT_KIND)]);
  res.json({ letters: rows.map(letterRow), taken: out.filter(x => OUT_KIND[x.type] !== 'mission').map(x => ({ kind: OUT_KIND[x.type], year: x.year, seq: x.seq })),
    taken2: out.filter(x => OUT_KIND[x.type] === 'mission').map(x => ({ year: x.year, seq2: x.seq })) });
}));

api.post('/letter_save', need(...LETTER_ROLES), h(async (req, res) => {
  const b = req.body || {}, id = +b.id || 0;
  if (!Object.hasOwn(LETTER_KINDS, String(b.kind))) fail(400, 'Unknown letter');
  const num = v => v === '' || v == null ? null : +v;
  const year = +b.year, seq = num(b.seq), seq2 = LETTER_KINDS[b.kind].second ? num(b.seq2) : null;
  if (!Number.isInteger(year) || year < 2000 || year > 2100) fail(400, 'Enter the year as 4 digits');
  for (const n of [seq, seq2]) if (n !== null && (!Number.isInteger(n) || n < 1 || n > 999999)) fail(400, 'The letter number must be a whole number');
  const signDate = val(b.signDate, 'date');
  const [[st]] = await pool.query('SELECT id, staff_no, last_kh, first_kh FROM staff WHERE id=?', [String(b.staffId || '')]);
  let old = null;
  if (id) { [[old]] = await pool.query('SELECT * FROM letters WHERE id=?', [id]); if (!old) fail(404, 'Not found'); }
  if (!st && !(old && old.staff_id === b.staffId)) fail(400, 'Choose a staff member');
  const outType = Object.keys(OUT_KIND).find(t => OUT_KIND[t] === b.kind);
  if (outType && seq !== null && !(old && old.kind === b.kind && old.year === year && old.seq === seq)) {
    const [[used]] = await pool.query('SELECT id FROM outgoing_letters WHERE type=? AND year=? AND seq=?', [outType, year, seq]);
    if (used) fail(409, `Number ${seq} is already used in the outgoing letter register for ${year}`);
  }
  if (seq2 !== null && !(old && old.kind === b.kind && old.year === year && old.seq2 === seq2)) {
    const [[a]] = await pool.query('SELECT id FROM outgoing_letters WHERE type=? AND year=? AND seq=?', ['បបក', year, seq2]);
    const [[l]] = await pool.query('SELECT id FROM letters WHERE kind=? AND year=? AND seq2=? AND id<>?', [b.kind, year, seq2, id]);
    if (a || l) fail(409, `Mission order number ${seq2} is already used in ${year}`);
  }
  // the English and French certificates carry the same code (CA.LMH), so they share one series of numbers
  const shared = Object.keys(LETTER_KINDS).filter(k => k !== b.kind && LETTER_KINDS[k].code === LETTER_KINDS[b.kind].code);
  if (shared.length && seq !== null) {
    const [[used]] = await pool.query('SELECT id FROM letters WHERE kind IN (?) AND year=? AND seq=? AND id<>?', [shared, year, seq, id]);
    if (used) fail(409, `Number ${seq} is already used on another ${LETTER_KINDS[b.kind].code} letter in ${year}`);
  }
  const src = b.data && typeof b.data === 'object' ? b.data : {};
  const data = Object.fromEntries(LETTER_FIELDS.map(k => [k, typeof src[k] === 'string' ? src[k].trim().slice(0, ['nominees', 'purpose', 'duty', 'ref', 'copies'].includes(k) ? 3000 : 400) : '']));
  const row = { kind: b.kind, year, seq, seq2, staff_id: st ? st.id : old.staff_id, staff_no: st ? st.staff_no : old.staff_no,
    staff_name: st ? `${st.last_kh} ${st.first_kh}` : old.staff_name, sign_date: signDate, with_photo: b.withPhoto ? 1 : 0, data: JSON.stringify(data) };
  let out = id;
  try {
    if (id) await pool.query('UPDATE letters SET ? WHERE id=?', [row, id]);
    else [{ insertId: out }] = await pool.query('INSERT INTO letters SET ?', [{ ...row, created_by: req.session.user.id }]);
  } catch (e) { if (e.code === 'ER_DUP_ENTRY') fail(409, `Number ${seq} is already used on another letter of this kind in ${year}`); throw e; }
  await audit(pool, req, row.staff_id, id ? 'letter edit' : 'letter', `${row.kind} ${seq ?? '-'}/${year}`);
  const [[r]] = await pool.query(LETTER_SQL + ' WHERE l.id=?', [out]);
  res.json({ letter: letterRow(r) });
}));

api.post('/letter_delete', need('admin'), h(async (req, res) => {
  const [[r]] = await pool.query('SELECT * FROM letters WHERE id=?', [+req.body.id || 0]);
  if (!r) fail(404, 'Not found');
  await pool.query('DELETE FROM letters WHERE id=?', [r.id]);
  await audit(pool, req, r.staff_id, 'letter delete', `${r.kind} ${r.seq ?? '-'}/${r.year} ${r.staff_name}`);
  res.json({ ok: true });
}));

// Register of outgoing letters. Numbers 1-1000 per type and year; a number that is used anywhere is refused.
const outRow = r => ({ id: r.id, type: r.type, year: r.year, seq: r.seq, date: r.letter_date || '', subject: r.subject || '', recipient: r.recipient || '', copies: r.copies, by: r.by_name || '' });
const outNo = (type, year, seq) => `${type} ${String(seq).padStart(3, '0')}/${year}`;
const outYear = y => { y = +y; if (!Number.isInteger(y) || y < 2000 || y > 2100) fail(400, 'Enter the year as 4 digits'); return y; };
const outType = t => OUT_TYPES.includes(t) ? t : fail(400, 'Choose the letter type');
const outSeq = n => { n = +n; if (!Number.isInteger(n) || n < 1 || n > OUT_MAX) fail(400, `The letter number must be from 1 to ${OUT_MAX}`); return n; };
api.get('/outgoing', need(...LETTER_ROLES), h(async (req, res) => {
  const year = outYear(req.query.year);
  const [rows] = await pool.query("SELECT o.*, COALESCE(NULLIF(u.full_name,''), u.username) AS by_name FROM outgoing_letters o LEFT JOIN users u ON u.id=o.created_by WHERE o.year=? ORDER BY o.letter_date, o.type, o.seq", [year]);
  const [issued] = await pool.query(LETTER_SQL + ' WHERE l.year=? AND l.kind IN (?)', [year, Object.values(OUT_KIND)]);
  const [to] = await pool.query("SELECT recipient FROM outgoing_letters WHERE recipient<>'' GROUP BY recipient ORDER BY MAX(id) DESC LIMIT 200");
  res.json({ year, letters: rows.filter(r => !r.reserved).map(outRow), reserved: rows.filter(r => r.reserved).map(r => ({ type: r.type, seq: r.seq })),
    issued: Object.entries(OUT_KIND).flatMap(([type, k]) => issued.filter(r => r.kind === numberAt(k)[0] && r[numberAt(k)[1]]).map(r => ({ type, kind: k, year, seq: r[numberAt(k)[1]], date: r.sign_date || '', made: String(r.created_at).slice(0, 10), name: r.staff_name, more: moreNames(JSON.parse(r.data)), by: r.by_name || '' }))),
    recipients: to.map(x => x.recipient) });
}));

api.post('/outgoing_save', need(...LETTER_ROLES), h(async (req, res) => {
  const b = req.body || {}, id = +b.id || 0, type = outType(b.type), seq = outSeq(b.seq);
  const date = val(b.date, 'date'); if (!date) fail(400, 'Enter the date');
  const year = outYear(date.slice(0, 4)), subject = String(b.subject || '').trim().slice(0, 2000), copies = +b.copies;
  if (!subject) fail(400, 'Enter the subject');
  if (!Number.isInteger(copies) || copies < 1 || copies > 999) fail(400, 'Copies must be from 1 to 999');
  let old = null;
  if (id) { [[old]] = await pool.query('SELECT * FROM outgoing_letters WHERE id=? AND reserved=0', [id]); if (!old) fail(404, 'Not found'); }
  const used = () => fail(409, `Number ${outNo(type, year, seq)} is already used. Choose another number.`);
  if (OUT_KIND[type] && !(old && old.type === type && old.year === year && old.seq === seq)) {
    const [[l]] = await pool.query(`SELECT id FROM letters WHERE kind=? AND year=? AND ${numberAt(OUT_KIND[type])[1]}=?`, [numberAt(OUT_KIND[type])[0], year, seq]);
    if (l) used();
  }
  const row = { type, year, seq, letter_date: date, subject, recipient: String(b.recipient || '').trim().slice(0, 255), copies };
  let out = id;
  try {
    if (id) await pool.query('UPDATE outgoing_letters SET ? WHERE id=?', [row, id]);
    else [{ insertId: out }] = await pool.query('INSERT INTO outgoing_letters SET ?', [{ ...row, created_by: req.session.user.id }]);
  } catch (e) { if (e.code === 'ER_DUP_ENTRY') used(); throw e; }
  await audit(pool, req, null, id ? 'outgoing edit' : 'outgoing', outNo(type, year, seq));
  res.json({ id: out });
}));

api.post('/outgoing_delete', need('admin'), h(async (req, res) => {
  const [[r]] = await pool.query('SELECT * FROM outgoing_letters WHERE id=? AND reserved=0', [+req.body.id || 0]);
  if (!r) fail(404, 'Not found');
  await pool.query('DELETE FROM outgoing_letters WHERE id=?', [r.id]);
  await audit(pool, req, null, 'outgoing delete', `${outNo(r.type, r.year, r.seq)} ${r.subject}`);
  res.json({ ok: true });
}));

// Word or Excel file of a register, for the letters shown on the page (period, type and search are chosen there)
const REGISTER_FILES = { docx: [buildRegisterDocx, 'wordprocessingml.document'], xlsx: [buildRegisterXlsx, 'spreadsheetml.sheet'] };
const registerFile = (form, ext) => h(async (req, res) => {
  const b = req.body || {}, t = (v, n) => String(v ?? '').slice(0, n);
  if (!Array.isArray(b.rows) || b.rows.length > 20000) fail(400, 'No data');
  const title = t(b.title, 200) || (form === 'incoming' ? 'តារាងលិខិតចូល' : 'តារាងលិខិតចេញ');
  const [build, mime] = REGISTER_FILES[ext];
  const buf = await build({ form, title, rows: b.rows.map(r => ({ no: t(r?.no, 100), subject: t(r?.subject, 2000), recipient: t(r?.recipient, 255), sender: t(r?.sender, 255), copies: t(r?.copies, 5), date: t(r?.date, 10) })) });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.' + mime);
  res.setHeader('Content-Disposition', `attachment; filename="register.${ext}"; filename*=UTF-8''${encodeURIComponent(title.replace(/[\\/:*?"<>|\r\n]+/g, '_') + '.' + ext)}`);
  res.send(buf);
});
for (const form of ['outgoing', 'incoming']) for (const ext of ['docx', 'xlsx']) api.post(`/${form}-${ext}`, need(...LETTER_ROLES), registerFile(form, ext));

// Register of incoming letters. The number is the sender's own, so it may be empty or repeat.
api.get('/incoming', need(...LETTER_ROLES), h(async (req, res) => {
  const year = outYear(req.query.year);
  const [rows] = await pool.query("SELECT i.*, COALESCE(NULLIF(u.full_name,''), u.username) AS by_name FROM incoming_letters i LEFT JOIN users u ON u.id=i.created_by WHERE i.received_date BETWEEN ? AND ? ORDER BY i.received_date, i.id", [`${year}-01-01`, `${year}-12-31`]);
  const [from] = await pool.query('SELECT sender FROM incoming_letters GROUP BY sender ORDER BY MAX(id) DESC LIMIT 200');
  res.json({ year, letters: rows.map(r => ({ id: r.id, date: r.received_date, no: r.letter_no, subject: r.subject, sender: r.sender, file: r.file_id || '', fileName: r.file_name || '', by: r.by_name || '' })), senders: from.map(x => x.sender) });
}));

api.post('/incoming_save', need(...LETTER_ROLES), h(async (req, res) => {
  const b = req.body || {}, id = +b.id || 0, t = (v, n) => String(v ?? '').trim().slice(0, n);
  const date = val(b.date, 'date'); if (!date) fail(400, 'Enter the date received');
  outYear(date.slice(0, 4));
  const row = { received_date: date, letter_no: t(b.no, 100), subject: t(b.subject, 2000), sender: t(b.sender, 255) };
  if (!row.subject) fail(400, 'Enter the subject');
  if (!row.sender) fail(400, 'Enter who the letter is from');
  let out = id, old = null;
  if (id) { [[old]] = await pool.query('SELECT id, file_id FROM incoming_letters WHERE id=?', [id]); if (!old) fail(404, 'Not found'); }
  // file: left out = keep the one it has, '' = remove it, otherwise the id that /incoming_upload gave
  if (b.file !== undefined && (b.file || null) !== (old?.file_id || null)) {
    if (b.file) {
      const [[ok]] = /^in-[0-9a-f]{32}\.[a-z]+$/.test(b.file) ? await pool.query('SELECT id FROM stored_files WHERE id=?', [b.file]) : [[]];
      const [[used]] = await pool.query('SELECT id FROM incoming_letters WHERE file_id=?', [String(b.file)]);
      if (!ok || used) fail(400, 'The file was not found. Attach it again.');
    }
    row.file_id = b.file || null; row.file_name = b.file ? t(b.fileName, 200) || b.file : null;
  }
  if (id) {
    await pool.query('UPDATE incoming_letters SET ? WHERE id=?', [row, id]);
  } else [{ insertId: out }] = await pool.query('INSERT INTO incoming_letters SET ?', [{ ...row, created_by: req.session.user.id }]);
  if (old?.file_id && row.file_id !== undefined) await pool.query('DELETE FROM stored_files WHERE id=?', [old.file_id]);
  await audit(pool, req, null, id ? 'incoming edit' : 'incoming', `${row.letter_no || '-'} ${row.sender}`);
  res.json({ id: out });
}));

api.post('/incoming_delete', need(...LETTER_ROLES), h(async (req, res) => {
  const [[r]] = await pool.query('SELECT * FROM incoming_letters WHERE id=?', [+req.body.id || 0]);
  if (!r) fail(404, 'Not found');
  await pool.query('DELETE FROM incoming_letters WHERE id=?', [r.id]);
  if (r.file_id) await pool.query('DELETE FROM stored_files WHERE id=?', [r.file_id]);
  await audit(pool, req, null, 'incoming delete', `${r.letter_no || '-'} ${r.sender} ${r.subject}`);
  res.json({ ok: true });
}));

// The scan or PDF of an incoming letter. It is uploaded first and joined to the letter when the letter is saved.
api.post('/incoming_upload', need(...LETTER_ROLES), upload.single('file'), h(async (req, res) => {
  const out = await storeFile(req.file, 'in-');
  // tidy up files that were uploaded more than a day ago but whose letter was never saved
  pool.query("DELETE s FROM stored_files s WHERE s.id LIKE 'in-%' AND s.created_at < NOW() - INTERVAL 1 DAY AND NOT EXISTS (SELECT 1 FROM incoming_letters i WHERE CAST(i.file_id AS BINARY) = CAST(s.id AS BINARY))").catch(e => console.error('File tidy-up:', e.message));
  res.json(out);
}));

api.get('/incoming_file', need(...LETTER_ROLES), h(async (req, res) => {
  const [[r]] = await pool.query('SELECT file_id, file_name FROM incoming_letters WHERE id=?', [+req.query.id || 0]);
  const [[f]] = r?.file_id ? await pool.query('SELECT mime, data FROM stored_files WHERE id=?', [r.file_id]) : [[]];
  if (!f) fail(404, 'Not found');
  sendFile(res, f, r.file_name || r.file_id);
}));

// Marks numbers from the old paper or Excel list as used, so they are not offered again; free=true undoes it.
api.post('/outgoing_reserve', need(...LETTER_ROLES), h(async (req, res) => {
  const b = req.body || {}, type = outType(b.type), year = outYear(b.year), from = outSeq(b.from), to = outSeq(b.to);
  if (to < from) fail(400, 'The last number must not be smaller than the first');
  let r;
  if (b.free) [r] = await pool.query('DELETE FROM outgoing_letters WHERE reserved=1 AND type=? AND year=? AND seq BETWEEN ? AND ?', [type, year, from, to]);
  else [r] = await pool.query('INSERT IGNORE INTO outgoing_letters (type, year, seq, reserved, created_by) VALUES ?',
    [Array.from({ length: to - from + 1 }, (_, i) => [type, year, from + i, 1, req.session.user.id])]);
  await audit(pool, req, null, b.free ? 'outgoing free' : 'outgoing used', `${type} ${from}-${to}/${year}`);
  res.json({ count: r.affectedRows });
}));

// ?id= gives an issued letter; ?kind=&year=&era= gives the blank form
api.get('/letter-docx', need(...LETTER_ROLES), h(async (req, res) => {
  let d, name;
  if (req.query.id) {
    const [[r]] = await pool.query('SELECT * FROM letters WHERE id=?', [+req.query.id || 0]);
    if (!r) fail(404, 'Not found');
    const [[st]] = r.with_photo ? await pool.query('SELECT photo FROM staff WHERE id=?', [r.staff_id]) : [[]];
    d = { kind: r.kind, number: r.seq ?? '', number2: r.seq2 ?? '', year: r.year, signDate: r.sign_date, data: JSON.parse(r.data), photo: st && st.photo };
    name = [LETTER_KINDS[r.kind].file, r.seq ? `${String(r.seq).padStart(3, '0')}-${r.year}` : r.year, r.staff_name].join('-');
  } else {
    const kind = String(req.query.kind);
    if (!Object.hasOwn(LETTER_KINDS, kind) || !/^20\d\d$/.test(String(req.query.year))) fail(400, 'Unknown letter');
    d = { kind, year: req.query.year, data: { era: String(req.query.era || '').slice(0, 80) } };
    name = LETTER_KINDS[kind].file;
  }
  const buf = await buildLetterDocx(d);
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  res.setHeader('Content-Disposition', `attachment; filename="letter.docx"; filename*=UTF-8''${encodeURIComponent(name.replace(/[\\/:*?"<>|\r\n]+/g, '_').slice(0, 120) + '.docx')}`);
  res.send(buf);
}));

// Backup to Telegram: settings (admin only; the bot token is never sent back) and "send now"
const tgFail = e => fail(e.code === 400 ? 400 : 502, e.message);
api.get('/tg', need('admin'), h(async (req, res) => res.json(await tg.publicSettings(pool))));
api.post('/tg_save', need('admin'), h(async (req, res) => {
  try { await tg.saveSettings(pool, req.body || {}); } catch (e) { tgFail(e); }
  await audit(pool, req, null, 'telegram settings');
  res.json(await tg.publicSettings(pool));
}));
api.post('/tg_send', need('admin'), rateLimit({ windowMs: 60 * 1000, limit: 3, message: { error: 'Wait a minute before sending again.' } }), h(async (req, res) => {
  let out; try { out = await tg.send(pool, full, 'manual'); } catch (e) { tgFail(e); }
  await audit(pool, req, null, 'telegram backup', out.count + ' records');
  res.json({ ...out, settings: await tg.publicSettings(pool) });
}));

api.get('/users', need('admin'), h(async (req, res) => {
  const [users] = await pool.query('SELECT id, username, full_name AS name, role, active, last_login AS lastLogin FROM users ORDER BY username');
  res.json({ users });
}));

api.post('/user_save', need('admin'), h(async (req, res) => {
  const b = req.body, me = req.session.user;
  const role = ROLES.includes(b.role) ? b.role : 'viewer', name = String(b.name || '').trim().slice(0, 120), active = b.active ? 1 : 0;
  const pw = String(b.password || '');
  if (b.id) {
    if (+b.id === me.id && (role !== 'admin' || !active)) fail(400, 'You cannot remove your own admin access');
    const [[was]] = await pool.query('SELECT role, active FROM users WHERE id=?', [+b.id]);
    await pool.query('UPDATE users SET full_name=?, role=?, active=? WHERE id=?', [name, role, active, +b.id]);
    // the role is kept in the sign-in session, so sign the person out when it changes or the account is closed
    if (was && (was.role !== role || was.active !== active)) await pool.query('DELETE FROM sessions WHERE data LIKE ?', [`%"user":{"id":${+b.id},%`]);
    if (pw) {
      if (pw.length < 8) fail(400, 'Password must be at least 8 characters');
      await pool.query('UPDATE users SET password_hash=?, must_change_pw=1 WHERE id=?', [await bcrypt.hash(pw, 10), +b.id]);
    }
  } else {
    const un = String(b.username || '').trim();
    if (!/^[A-Za-z0-9._-]{3,50}$/.test(un)) fail(400, 'Username: 3-50 letters, numbers, dot, dash or underscore');
    if (pw.length < 8) fail(400, 'Password must be at least 8 characters');
    try { await pool.query('INSERT INTO users (username, password_hash, full_name, role, active, must_change_pw) VALUES (?,?,?,?,?,1)', [un, await bcrypt.hash(pw, 10), name, role, active]); }
    catch (e) { if (e.code === 'ER_DUP_ENTRY') fail(409, 'That username already exists'); throw e; }
  }
  await audit(pool, req, null, 'user_save', b.username || 'id ' + b.id);
  res.json({ ok: true });
}));

api.get('/audit', need('admin'), h(async (req, res) => {
  const [log] = await pool.query(`SELECT l.created_at AS at, u.username, l.action, l.detail, s.staff_no AS staffNo, CONCAT(s.last_kh,' ',s.first_kh) AS staffName
    FROM audit_log l LEFT JOIN users u ON u.id=l.user_id LEFT JOIN staff s ON s.id=l.staff_id ORDER BY l.id DESC LIMIT 200`);
  res.json({ log });
}));

app.use('/api', api);
app.use('/api', (req, res) => res.status(404).json({ error: 'Unknown action' }));
// the page itself is never kept by browsers or the edge cache, so a redeploy shows at once
app.use(express.static(path.join(__dirname, 'public'), { setHeaders: (res, f) => { if (f.endsWith('.html')) res.setHeader('Cache-Control', 'no-cache'); } }));

// errors → JSON
app.use((err, req, res, next) => {
  if (err instanceof HttpError) return res.status(err.code).json({ error: err.message });
  if (err instanceof multer.MulterError) return res.status(400).json({ error: err.code === 'LIMIT_FILE_SIZE' ? `File is larger than ${MAX_MB} MB` : 'Upload failed' });
  if (err.type === 'entity.too.large') return res.status(413).json({ error: 'Request is too large' });
  if (err.code === 'ECONNREFUSED' || err.code === 'ER_ACCESS_DENIED_ERROR' || err.code === 'ER_BAD_DB_ERROR') {
    console.error('Database connection problem:', err.message);
    return res.status(500).json({ error: 'Cannot connect to the MySQL database. Check .env and run npm run setup-db.' });
  }
  console.error(err);
  res.status(500).json({ error: 'Server error' });
});

(async () => {
  for (let i = 1; ; i++) {
    try { DB = await resolveDbConfig(DB); await ensureSchema(DB); break; }
    catch (e) {
      console.error(`Database not ready (${e.code || e.message}). Attempt ${i}; retrying in 5 s...`);
      if (i >= 12) { console.error('Giving up. Check DATABASE_URL or the DB_* settings.'); process.exit(1); }
      await new Promise(r => setTimeout(r, 5000));
    }
  }
  pool = mysql.createPool({ ...DB, dateStrings: true, connectionLimit: 10 });
  app.listen(PORT, '0.0.0.0', () => console.log(`Luang Mè HR system running on port ${PORT}`));
  tg.startSchedule(() => pool, full);
})();
