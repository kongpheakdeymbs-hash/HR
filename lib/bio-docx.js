// Builds the hospital's "ជីវប្រវត្តិសង្ខេប" (short biography) form as a Word file.
// The layout copies the paper form: same headings, label and colon positions, dotted lines,
// square check boxes and tables, two A4 pages (sections 1-6 on page 1, 7-8 and signature on page 2).
// Input is the plain "bio" object made by the app. All positions are twips from the left margin.
'use strict';
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  TabStopType, LeaderType, AlignmentType, VerticalAlign, HeightRule, ImageRun, Footer, PageNumber, LineRuleType,
} = require('docx');

const BODY = 'Khmer OS Siemreap';
const HEAD = 'Khmer OS Muol Light';
const SIZE = 22;           // half-points (11 pt), as on the paper form
const PITCH = 405;         // exact line pitch of the form lines (20.25 pt)
const MARGIN = { top: 420, bottom: 820, left: 870, right: 650, footer: 460 };
const W = 11906 - MARGIN.left - MARGIN.right;   // 10386: text width
const END = 9900;          // where the dotted lines stop
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NO_BORDERS = { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE };
const LINE = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
const BOX = { top: LINE, bottom: LINE, left: LINE, right: LINE };

const asset = f => fs.readFileSync(path.join(__dirname, 'form-assets', f));
const IMG = { box: asset('box.png'), on: asset('box-on.png'), orn: asset('ornament.png') };
const BOX_PX = 22, BOX_TW = BOX_PX * 15;   // check box size (about 0.58 cm)

const s = v => (v === undefined || v === null ? '' : String(v));
const run = (text, o = {}) => {
  const f = o.font || BODY, z = o.size || SIZE;
  const r = new TextRun({ text, font: { name: f, eastAsia: f, cs: f }, size: z, sizeComplexScript: z, bold: o.bold, boldComplexScript: o.bold, color: o.color });
  r._label = text; r._size = z;
  return r;
};
const head = (text, size = SIZE) => run(text, { font: HEAD, size });
const box = on => new ImageRun({ type: 'png', data: on ? IMG.on : IMG.box, transformation: { width: BOX_PX, height: BOX_PX } });

/** Rough printed width of text in twips (Khmer clusters, digits, Latin). */
function estW(text, size = SIZE) {
  const em = size * 10; let w = 0, afterCoeng = false;
  for (const ch of s(text)) {
    const c = ch.codePointAt(0);
    if (afterCoeng) { afterCoeng = false; continue; }                       // subscript consonant
    if (c === 0x17D2) { afterCoeng = true; continue; }                      // coeng
    if ((c >= 0x17B7 && c <= 0x17BD) || c === 0x17C6 || (c >= 0x17C9 && c <= 0x17D1) || c === 0x17D3 || c === 0x17DD) continue;
    if (c === 0x17B6 || (c >= 0x17BE && c <= 0x17C5) || c === 0x17C7 || c === 0x17C8) { w += em * 0.42; continue; }
    if (c >= 0x1780 && c <= 0x17FF) { w += em * 0.62; continue; }
    if (c === 0x20) { w += em * 0.3; continue; }
    w += em * 0.55;
  }
  return Math.round(w * 1.08);   // a little wide on purpose: Khmer OS Siemreap runs wider than most Khmer fonts
}

/**
 * One form line. parts:
 *   'text' or a run             text
 *   { v: value, to: twips }     value, then dots up to that position
 *   { tab: twips }              jump to that position (no dots)
 *   { box: true|false }         square check box
 */
function line(parts, o = {}) {
  // Pass 1: runs, the tab stops the form wants, and the estimated width of the text between stops.
  const runs = [], stops = [], seg = [0];
  const add = (r, w) => { runs.push(...r); seg[seg.length - 1] += w; };
  const stop = (pos, leader) => { stops.push({ pos, leader, at: runs.length }); runs.push(new TextRun({ text: '\t', size: SIZE })); seg.push(0); };
  for (const p of parts) {
    if (typeof p === 'string') add([run(p)], estW(p));
    else if (p instanceof TextRun) add([p], estW(p._label || '', p._size || SIZE));
    else if (p.box !== undefined) add([run(' '), box(p.box), run(' ')], BOX_TW + estW('  '));
    else if (p.tab !== undefined) stop(p.tab);
    else if (p.to !== undefined) {
      if (s(p.v)) add([run(' ' + s(p.v) + ' ')], estW(' ' + s(p.v) + ' '));
      stop(p.to, LeaderType.DOT);
    }
  }
  // Pass 2: long values push the following stops right; if the line would run past the margin,
  // pull stops back left (shortening earlier dots) so everything stays on one line like the form.
  const gap = st => (st.leader ? 200 : 60);
  const q = [];
  let x = (o.indent || 0) + seg[0];
  stops.forEach((st, i) => { q[i] = Math.max(st.pos, x + gap(st)); x = q[i] + seg[i + 1]; });
  for (let i = stops.length - 1; i >= 0; i--) {
    const limit = i === stops.length - 1 ? W - seg[i + 1] : q[i + 1] - gap(stops[i + 1]) - seg[i + 1];
    q[i] = Math.min(q[i], limit);
  }
  // A stop the text cannot reach before the margin would push the rest onto an empty extra line: drop it.
  const tabStops = [];
  x = (o.indent || 0) + seg[0];
  stops.forEach((st, i) => {
    const pos = Math.min(Math.round(q[i]), W - 120);
    if (pos < x + 40) runs[st.at] = run(' ');
    else { tabStops.push({ type: TabStopType.LEFT, position: pos, leader: st.leader }); x = pos; }
    x += seg[i + 1];
  });
  return new Paragraph({
    children: runs, tabStops, indent: o.indent ? { left: o.indent } : undefined, alignment: o.align,
    spacing: { before: o.before || 0, after: o.after || 0, line: o.pitch || PITCH, lineRule: LineRuleType.EXACT },
    pageBreakBefore: o.pageBreak, keepNext: o.keepNext,
  });
}
const heading = (text, o = {}) => line([head(text)], { ...o, keepNext: true });
const blank = h => new Paragraph({ children: [run('')], spacing: { before: 0, after: 0, line: h, lineRule: LineRuleType.EXACT } });
const ornament = () => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0, line: 300, lineRule: LineRuleType.EXACT },
  children: [new ImageRun({ type: 'png', data: IMG.orn, transformation: { width: 100, height: 6 } })] });
const centered = (children, pitch) => new Paragraph({ children, alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0, line: pitch, lineRule: LineRuleType.EXACT } });

function cell(text, width, o = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, rowSpan: o.rowSpan,
    borders: BOX, margins: { left: 80, right: 80, top: 0, bottom: 0 },
    children: [new Paragraph({ alignment: o.align || AlignmentType.LEFT, spacing: { after: 0, line: o.size === CELL_SIZE ? 300 : 340, lineRule: LineRuleType.EXACT }, children: [run(s(text), { size: o.size || SIZE })] })],
  });
}
const ROW_H = 425;                 // table row height, as on the form (0.75 cm)
const CELL_SIZE = 20;              // filled-in table text is 10 pt so dates fit on one line
/** How many text lines a row needs, so the page-1 fit can be checked. */
const rowLines = (r, widths) => Math.max(1, ...r.map((t, i) => Math.ceil(estW(t, CELL_SIZE) / (widths[i] - 160))));
function grid(widths, headRows, rows, minRows) {
  const all = [...rows];
  while (all.length < minRows) all.push(widths.map(() => ''));
  return gridOf(widths, headRows, all);
}
function gridOf(widths, headRows, all) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, indent: { size: 95, type: WidthType.DXA },
    borders: { top: LINE, bottom: LINE, left: LINE, right: LINE, insideHorizontal: LINE, insideVertical: LINE },
    rows: [
      ...headRows,
      ...all.map(r => new TableRow({ height: { value: ROW_H, rule: HeightRule.ATLEAST }, cantSplit: true, children: r.map((t, i) => cell(t, widths[i], { size: CELL_SIZE })) })),
    ],
  });
}

function photoCell(bio) {
  const PW = 1520, PH = 2040;      // 2.7 cm x 3.6 cm frame, as on the form
  let inner = [new Paragraph({ alignment: AlignmentType.CENTER, children: [run('៤x៦')] })];
  const m = /^data:image\/(jpeg|png);base64,(.+)$/.exec(s(bio.photo));
  if (m) {
    const buf = Buffer.from(m[2], 'base64');
    inner = [new Paragraph({ alignment: AlignmentType.CENTER, children: [new ImageRun({ type: m[1] === 'png' ? 'png' : 'jpg', data: buf, transformation: { width: 96, height: 128 } })] })];
  }
  return new Table({
    width: { size: PW, type: WidthType.DXA }, columnWidths: [PW], indent: { size: 0, type: WidthType.DXA },
    borders: NO_BORDERS,
    rows: [new TableRow({ height: { value: PH, rule: HeightRule.EXACT }, children: [new TableCell({ width: { size: PW, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: BOX, children: inner })] })],
  });
}

function header(bio) {
  const c1 = 2700, c3 = 2500, c2 = W - c1 - c3;   // the middle column is centred like the motto on the form
  const nb = { top: NONE, bottom: NONE, left: NONE, right: NONE };
  const ministry = t => new Paragraph({ children: [head(t)], spacing: { before: 0, after: 0, line: 420, lineRule: LineRuleType.EXACT } });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [c1, c2, c3], borders: NO_BORDERS,
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: c1, type: WidthType.DXA }, borders: nb, margins: { left: 120 }, children: [blank(1180),
        ministry('ក្រសួងសុខាភិបាល'), ministry('មន្ទីរពេទ្យ ហ្លួង ម៉ែ')] }),
      new TableCell({ width: { size: c2, type: WidthType.DXA }, borders: nb, children: [
        centered([head('ព្រះរាជាណាចក្រកម្ពុជា', 24)], 460), centered([head('ជាតិ សាសនា ព្រះមហាក្សត្រ', 24)], 460), ornament(),
        blank(640), centered([head('ជីវប្រវត្តិសង្ខេប', 24)], 480), ornament()] }),
      new TableCell({ width: { size: c3, type: WidthType.DXA }, borders: nb, margins: { left: 440, top: 470 }, children: [photoCell(bio)] }),
    ] })],
  });
}

const D = d => d || {};
const kh = n => String(n).replace(/\d/g, x => '០១២៣៤៥៦៧៨៩'[x]);

async function buildBioDocx(bio) {
  const b = bio || {};
  const L = 760, COL = 3430, COL2 = 4190;        // label indent, colon column, colon column of the long labels
  const pob = D(b.pob), addr = D(b.addr), dob = D(b.dob), nidEx = D(b.nidExpiry);
  const kids = D(b.children), sp = D(b.spouse), g = D(b.guarantor);
  const ind = { indent: L };

  const out = [header(b)];

  // 1 personal
  out.push(heading('១-ព័ត៌មានផ្ទាល់ខ្លួន', { before: 170 }));
  out.push(line(['-  នាមត្រកូល និងនាមខ្លួន', { tab: COL }, '៖', { v: b.nameKh, to: END - 100 }], ind));
  out.push(line(['-    អក្សរឡាតាំង', { tab: COL }, '៖', { v: b.nameEn, to: 6630 }, 'ប្រុស', { box: b.gender === 'M' }, '   ស្រី', { box: b.gender === 'F' }], ind));
  out.push(line(['-  ថ្ងៃខែឆ្នាំកំណើត', { tab: COL }, '៖ ថ្ងៃទី', { v: dob.d, to: 4690 }, 'ខែ', { v: dob.m, to: 5780 }, 'ឆ្នាំ', { v: dob.y, to: 6710 }, ' សញ្ជាតិ', { v: b.nationality, to: 7850 }, 'សាសនា', { v: b.religion, to: END }], ind));
  if (pob.free) out.push(line(['-  ទីកន្លែងកំណើត', { tab: COL }, '៖', { v: pob.free, to: END }], ind));
  else {
    out.push(line(['-  ទីកន្លែងកំណើត', { tab: COL }, '៖ ភូមិ', { v: pob.village, to: 5550 }, 'ឃុំ/សង្កាត់', { v: pob.commune, to: END }], ind));
    out.push(line([{ tab: COL }, '៖ ស្រុក/ខណ្ឌ', { v: pob.district, to: 5470 }, 'រាជធានី/ខេត្ត', { v: pob.province, to: END }], ind));
  }
  if (addr.free) out.push(line(['-  អាសយដ្ឋានបច្ចុប្បន្ន', { tab: COL }, '៖', { v: addr.free, to: END }], ind));
  else {
    out.push(line(['-  អាសយដ្ឋានបច្ចុប្បន្ន', { tab: COL }, '៖ ផ្ទះលេខ', { v: addr.house, to: 4850 }, ' ផ្លូវលេខ', { v: addr.street, to: 6280 }, ' ភូមិ', { v: addr.village, to: 7410 }, 'ឃុំ/សង្កាត់', { v: addr.commune, to: END }], ind));
    out.push(line([{ tab: COL }, '៖ ស្រុក/ខណ្ឌ', { v: addr.district, to: 6770 }, ' រាជធានី/ខេត្ត', { v: addr.province, to: END }], ind));
  }
  out.push(line(['-  លេខទូរស័ព្ទ', { tab: COL2 }, '៖', { v: b.phone, to: END }], ind));
  out.push(line(['-  លេខអត្តសញ្ញាណប័ណ្ណសញ្ជាតិខ្មែរ', { tab: COL2 }, '៖', { v: b.nid, to: 6070 }, ' សុពលភាព', { v: '', to: 7990 }, ' ដល់ថ្ងៃ', { v: nidEx.full, to: END }], ind));

  // 2-4
  out.push(line([head('២-កម្រិតវប្បធម៌ទូទៅ'), { tab: COL }, '៖', { v: b.generalEdu, to: END }], { before: 120, pitch: 450 }));
  out.push(line([head('៣-កម្រិតជំនាញបច្ចេកទេស'), { tab: COL }, '៖', { v: b.techLevel, to: END }], { before: 70, pitch: 450 }));
  out.push(line([head('៤-ចំណេះដឹងភាសាបរទេស'), { tab: COL }, '៖', { v: b.languages, to: END }], { before: 70, pitch: 450 }));

  // 5 training
  out.push(line([head('៥-កម្រិតបណ្តុះបណ្តាលវិជ្ជាជីវៈ'), run(': ( '), head('ជំនាញ បច្ចេកទេស ឯកទេស'), run(' )')], { before: 170, keepNext: true }));
  out.push(line(['សូមរៀបរាប់បណ្តុះបណ្តាល និងថ្ងៃ ខែ ឆ្នាំដែលបានសិក្សាកន្លងមក ៖'], { indent: 620, keepNext: true, after: 40 }));
  const tw = [2175, 2163, 3059, 2896];
  const th = new TableRow({ tableHeader: true, height: { value: ROW_H, rule: HeightRule.ATLEAST }, children: ['កាលបរិច្ឆេទ', 'រយៈពេលសិក្សា', 'ជំនាញនៃវគ្គបណ្តុះបណ្តាល', 'គ្រឹះស្ថានសិក្សា'].map((t, i) => cell(t, tw[i], { align: AlignmentType.CENTER })) });
  const training = (b.training || []).map(r => [r.period, r.duration, r.skill, r.institution].map(s));
  const work = (b.work || []).map(r => [r.period, r.position, r.org].map(s));
  const ww = [3163, 4234, 2896];
  // Page 1 holds 9 one-line table rows (5 training + 4 work, as on the form). When filled rows wrap,
  // drop empty rows so sections 7-8 still start on page 2; with too many rows page 1 just flows on.
  const lines = (rows, w) => rows.reduce((a, r) => a + rowLines(r, w), 0);
  let tMin = 5, wMin = 4;
  const total = () => lines(training, tw) + Math.max(0, tMin - training.length) + lines(work, ww) + Math.max(0, wMin - work.length);
  while (total() > 9 && (tMin > Math.max(1, training.length) || wMin > Math.max(1, work.length))) {
    if (tMin - training.length >= wMin - work.length && tMin > Math.max(1, training.length)) tMin--; else wMin--;
  }
  const fitsPage1 = total() <= 9;
  out.push(grid(tw, [th], training, tMin));

  // 6 work history
  out.push(heading('៦-ប្រវត្តិការងារ', { indent: 95, after: 20 }));
  const wh1 = new TableRow({ tableHeader: true, height: { value: 400, rule: HeightRule.ATLEAST }, children: [
    cell('កាលបរិច្ឆេទ', ww[0], { align: AlignmentType.CENTER }),
    cell('មុខដំណែងការងារដែលធ្លាប់ទទួលបាន', ww[1], { align: AlignmentType.CENTER, rowSpan: 2 }),
    cell('អង្គភាព', ww[2], { align: AlignmentType.CENTER, rowSpan: 2 })] });
  const wh2 = new TableRow({ tableHeader: true, height: { value: 400, rule: HeightRule.ATLEAST }, children: [cell('ពីថ្ងៃ ខែ ឆ្នាំ ដល់ ថ្ងៃ ខែ ឆ្នាំ', ww[0], { align: AlignmentType.CENTER })] });
  out.push(grid(ww, [wh1, wh2], work, wMin));

  // 7 family on page 2 (a forced break only when page 1 fits, or page 2 would be left almost empty)
  out.push(heading('៧-ព័ត៌មានគ្រួសារ', { indent: 120, pageBreak: fitsPage1, before: fitsPage1 ? 0 : 200 }));
  const I = 550, IS = 270, SCOL = 2730;
  const person = (label, p) => {
    p = D(p); const d = D(p.dob);
    out.push(line([label, { v: p.name, to: 4340 }, 'រស់', { box: p.alive === 'alive' }, 'ស្លាប់', { box: p.alive === 'dead' }, ' កើតនៅថ្ងៃទី', { v: d.d, to: 7480 }, 'ខែ', { v: d.m, to: 8490 }, 'ឆ្នាំ', { v: d.y, to: END - 130 }], { indent: I }));
  };
  const origin = p => {
    out.push(line(['ខេត្តកំណើត', { v: p.pob, to: 5350 }, 'មុខរបរ', { v: p.job, to: END - 130 }], { indent: I }));
    out.push(line(['អាសយដ្ឋានបច្ចុប្បន្ន', { v: p.address, to: END - 160 }], { indent: I }));
  };
  person('ក-ឪពុកបង្កើតឈ្មោះ:', b.father); origin(D(b.father));
  person('ក-ម្តាយបង្កើតឈ្មោះ:', b.mother); origin(D(b.mother));
  person('គ-ប្រពន្ធ ឬ ប្តីឈ្មោះ: ', sp);
  out.push(line(['-  ទីកន្លែងកំណើត', { tab: SCOL }, '៖', { v: sp.pob, to: END - 130 }], { indent: IS }));
  out.push(line(['-  មុខរបរបច្ចុប្បន្ន', { tab: SCOL }, '៖', { v: sp.job, to: 5990 }, 'លេខទូរស័ព្ទ', { v: sp.phone, to: END - 130 }], { indent: IS }));
  out.push(line(['-  អាសយដ្ឋានបច្ចុប្បន្ន', { tab: SCOL }, '៖', { v: sp.address, to: END - 130 }], { indent: IS }));
  out.push(line(['យ-មានកូនចំនួន', { tab: SCOL }, '៖', { v: kh(s(kids.total)), to: 3640 }, ' នាក់, ស្រីចំនួន', { v: kh(s(kids.female)), to: 6070 }, ' នាក់, ប្រុសចំនួន', { v: kh(s(kids.male)), to: 8525 }, ' នាក់'], { indent: 465 }));
  const list = [...(kids.list || [])];
  while (list.length < 4) list.push({});
  list.forEach((c, i) => out.push(line([kh(i + 1) + '. ឈ្មោះ:', { v: c.name, to: 3605 }, ' ភេទ', { v: c.gender, to: 4477 }, ' ថ្ងៃខែឆ្នាំកំណើត', { v: c.dob, to: 7270 }, ' មុខរបរ', { v: c.job, to: END - 130 }], { indent: 465 })));

  // 8 guarantor
  const gd = D(g.dob);
  out.push(heading('៨- ព័ត៌មានអ្នកធានា', { before: 60 }));
  out.push(line(['ឈ្មោះ:', { v: g.name, to: 3720 }, 'ប្រុស', { box: g.gender === 'M' }, '  ស្រី', { box: g.gender === 'F' }, 'កើតនៅថ្ងៃទី', { v: gd.d, to: 7440 }, 'ខែ', { v: gd.m, to: 8430 }, 'ឆ្នាំ', { v: gd.y, to: END - 250 }], { indent: 465 }));
  out.push(line(['ខេត្តកំណើត', { v: g.pob, to: 5270 }, 'មុខរបរ', { v: g.job, to: END - 250 }], { indent: 465 }));
  out.push(line(['អាសយដ្ឋានបច្ចុប្បន្ន', { v: g.address, to: END - 250 }], { indent: 465 }));

  // declaration and signature
  out.push(line(['ខ្ញុំសូមធានាអះអាងចំពោះមុខច្បាប់ថា សេចក្តីរាយការណ៍ក្នុងប្រវត្តិរូបនេះសុទ្ធតែពិតប្រាកដទាំងអស់។'], { indent: 850, before: 100 }));
  out.push(line([{ tab: 4010 }, 'ថ្ងៃ', { v: '', to: 5990 }, ' ខែ', { v: '', to: 7150 }, ' ឆ្នាំ', { v: '', to: 8690 }, ' ព.ស.២៥៧', { v: '', to: 10050 }], { before: 120 }));
  out.push(line([{ tab: 5000 }, 'រាជធានីភ្នំពេញ ថ្ងៃទី', { v: '', to: 6710 }, ' ខែ', { v: '', to: 8025 }, ' ឆ្នាំ២០២', { v: '', to: 9360 }], { before: 160 }));
  out.push(line([run('ហត្ថលេខា និងឈ្មោះសាមីខ្លួន', { bold: true })], { indent: 3500, align: AlignmentType.CENTER }));

  const doc = new Document({
    creator: 'Luang Mè Hospital HR system', title: 'ជីវប្រវត្តិសង្ខេប ' + s(b.nameKh),
    styles: { default: { document: { run: { font: BODY, size: SIZE } } } },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: MARGIN.top, bottom: MARGIN.bottom, left: MARGIN.left, right: MARGIN.right, footer: MARGIN.footer } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, indent: { right: 400 }, children: [
        new TextRun({ children: [PageNumber.CURRENT], size: 22 }), new TextRun({ text: ' / ', size: 22 }), new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 22 })] })] }) },
      children: out,
    }],
  });
  return Packer.toBuffer(doc);
}

module.exports = { buildBioDocx };
