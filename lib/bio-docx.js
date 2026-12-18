// Builds the hospital's "ជីវប្រវត្តិសង្ខេប" (short biography) form as a Word file,
// following the layout of the paper form. Input is the plain "bio" object made by the app.
'use strict';
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  TabStopType, LeaderType, AlignmentType, VerticalAlign, HeightRule, ImageRun, Footer, PageNumber,
} = require('docx');

const BODY = 'Khmer OS Siemreap';
const HEAD = 'Khmer OS Muol Light';
const SIZE = 20;          // half-points (10 pt)
const W = 10060;          // text width in twips (A4, 1.7 cm / 1.55 cm margins)
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NO_BORDERS = { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE };
const LINE = { style: BorderStyle.SINGLE, size: 6, color: '000000' };

const s = v => (v === undefined || v === null ? '' : String(v));
const run = (text, o = {}) => new TextRun({ text, font: { name: o.font || BODY, eastAsia: o.font || BODY, cs: o.font || BODY }, size: o.size || SIZE, sizeComplexScript: o.size || SIZE, bold: o.bold, color: o.color });
const head = (text, size = SIZE) => { const r = run(text, { font: HEAD, size }); r._label = text; return r; };
const box = on => new TextRun({ text: on ? '☑' : '☐', font: 'Segoe UI Symbol', size: 26 });

/** Rough printed width of text in twips at the body size (Khmer clusters, digits, Latin). */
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
    if (c === 0x2610 || c === 0x2611) { w += em * 0.9; continue; }
    w += em * 0.55;
  }
  return Math.round(w);
}

/**
 * One form line. parts:
 *   'text'                      plain text
 *   { v: value, to: twips }     value, then dots up to that position
 *   { tab: twips }              jump to that position (no dots)
 *   { box: true|false }         check box
 */
function line(parts, o = {}) {
  const runs = [], stops = [];
  let x = o.indent || 0;                       // estimated pen position, so a long value pushes the next stop along
  const stop = (pos, leader) => {
    if (x > W - 300) return;                   // already at the right edge: a tab here would only start an empty line
    const at = Math.min(W, Math.max(pos, x + (leader ? 250 : 60)));
    stops.push({ type: TabStopType.LEFT, position: at, leader }); runs.push(new TextRun({ text: '\t' })); x = at;
  };
  for (const p of parts) {
    if (typeof p === 'string') { runs.push(run(p)); x += estW(p); }
    else if (p instanceof TextRun) { runs.push(p); x += estW(p._label || '', 22); }
    else if (p.box !== undefined) { runs.push(box(p.box)); x += estW('☐'); }
    else if (p.tab !== undefined) stop(p.tab);
    else if (p.to !== undefined) {
      if (s(p.v)) { runs.push(run(' ' + s(p.v) + ' ')); x += estW(' ' + s(p.v) + ' '); }
      stop(p.to, LeaderType.DOT);
    }
  }
  return new Paragraph({ children: runs, tabStops: stops, indent: o.indent ? { left: o.indent } : undefined,
    spacing: { before: o.before || 0, after: o.after ?? 30, line: 270 }, alignment: o.align, pageBreakBefore: o.pageBreak, keepNext: o.keepNext });
}
const heading = (text, o = {}) => new Paragraph({ children: [head(text, 22)], spacing: { before: o.before ?? 120, after: 60 }, indent: o.indent ? { left: o.indent } : undefined, pageBreakBefore: o.pageBreak, keepNext: true });
const center = (children, after = 0) => new Paragraph({ children, alignment: AlignmentType.CENTER, spacing: { after, line: 290 } });
const ornament = () => center([run('━━━ ❖ ━━━', { size: 12, color: '555555' })], 60);

function cell(text, width, o = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, rowSpan: o.rowSpan,
    borders: o.borders, margins: { left: 70, right: 70, top: 30, bottom: 30 },
    children: [new Paragraph({ alignment: o.align || AlignmentType.LEFT, children: o.children || [o.head ? run(s(text), { size: SIZE + 1 }) : run(s(text), { size: 20 })] })],
  });
}
function grid(widths, headRows, rows, minRows) {
  const all = [...rows];
  while (all.length < minRows) all.push(widths.map(() => ''));
  const borders = { top: LINE, bottom: LINE, left: LINE, right: LINE };
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: widths, borders: { ...NO_BORDERS, top: LINE, bottom: LINE, left: LINE, right: LINE, insideHorizontal: LINE, insideVertical: LINE },
    rows: [
      ...headRows,
      ...all.map(r => new TableRow({ height: { value: 380, rule: HeightRule.ATLEAST }, children: r.map((t, i) => cell(t, widths[i], { borders })) })),
    ],
  });
}

function photoCell(bio) {
  const W3 = 1700;
  let inner = [new Paragraph({ alignment: AlignmentType.CENTER, children: [run('៤x៦', { size: 20 })] })];
  const m = /^data:image\/(jpeg|png);base64,(.+)$/.exec(s(bio.photo));
  if (m) {
    const buf = Buffer.from(m[2], 'base64');
    inner = [new Paragraph({ alignment: AlignmentType.CENTER, children: [new ImageRun({ type: m[1] === 'png' ? 'png' : 'jpg', data: buf, transformation: { width: 102, height: 136 } })] })];
  }
  return new Table({
    width: { size: W3, type: WidthType.DXA }, columnWidths: [W3], alignment: AlignmentType.RIGHT,
    rows: [new TableRow({ height: { value: 2150, rule: HeightRule.EXACT }, children: [new TableCell({ width: { size: W3, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: { top: LINE, bottom: LINE, left: LINE, right: LINE }, children: inner })] })],
  });
}

function header(bio) {
  const c1 = 3000, c3 = 2200, c2 = W - c1 - c3;
  const blank = () => new Paragraph({ children: [run('')], spacing: { after: 0, line: 260 } });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [c1, c2, c3], borders: NO_BORDERS,
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: c1, type: WidthType.DXA }, borders: NO_BORDERS, children: [blank(), blank(),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [head('ក្រសួងសុខាភិបាល')], spacing: { after: 0, line: 320 } }),
        new Paragraph({ alignment: AlignmentType.CENTER, children: [head('មន្ទីរពេទ្យ ហ្លួង ម៉ែ')], spacing: { after: 0, line: 320 } })] }),
      new TableCell({ width: { size: c2, type: WidthType.DXA }, borders: NO_BORDERS, children: [
        center([head('ព្រះរាជាណាចក្រកម្ពុជា', 24)]), center([head('ជាតិ សាសនា ព្រះមហាក្សត្រ', 24)]), ornament(),
        new Paragraph({ children: [run('')], spacing: { after: 40 } }),
        center([head('ជីវប្រវត្តិសង្ខេប', 26)]), ornament()] }),
      new TableCell({ width: { size: c3, type: WidthType.DXA }, borders: NO_BORDERS, children: [photoCell(bio)] }),
    ] })],
  });
}

const D = d => d || {};
async function buildBioDocx(bio) {
  const b = bio || {};
  const L = 1150, COL = 3700, END = W;               // label indent, colon position, line end
  const dash = t => '- ' + t;
  const pob = D(b.pob), addr = D(b.addr), dob = D(b.dob), nidEx = D(b.nidExpiry);
  const kids = D(b.children), sp = D(b.spouse), g = D(b.guarantor);

  const out = [header(b)];

  // 1 personal
  out.push(heading('១-ព័ត៌មានផ្ទាល់ខ្លួន', { before: 60 }));
  out.push(line([dash('នាមត្រកូល និងនាមខ្លួន'), { tab: COL }, '៖', { v: b.nameKh, to: END }], { indent: L }));
  out.push(line([dash('អក្សរឡាតាំង'), { tab: COL }, '៖', { v: b.nameEn, to: 7600 }, 'ប្រុស ', { box: b.gender === 'M' }, '    ស្រី ', { box: b.gender === 'F' }], { indent: L }));
  out.push(line([dash('ថ្ងៃខែឆ្នាំកំណើត'), { tab: COL }, '៖ ថ្ងៃទី', { v: dob.d, to: 4750 }, 'ខែ', { v: dob.m, to: 5950 }, 'ឆ្នាំ', { v: dob.y, to: 6900 }, ' សញ្ជាតិ', { v: b.nationality, to: 8100 }, 'សាសនា', { v: b.religion, to: END }], { indent: L }));
  if (pob.free) out.push(line([dash('ទីកន្លែងកំណើត'), { tab: COL }, '៖', { v: pob.free, to: END }], { indent: L }));
  else {
    out.push(line([dash('ទីកន្លែងកំណើត'), { tab: COL }, '៖ ភូមិ', { v: pob.village, to: 6500 }, 'ឃុំ/សង្កាត់', { v: pob.commune, to: END }], { indent: L }));
    out.push(line([{ tab: COL }, '៖ ស្រុក/ខណ្ឌ', { v: pob.district, to: 6500 }, 'រាជធានី/ខេត្ត', { v: pob.province, to: END }], { indent: L }));
  }
  if (addr.free) out.push(line([dash('អាសយដ្ឋានបច្ចុប្បន្ន'), { tab: COL }, '៖', { v: addr.free, to: END }], { indent: L }));
  else {
    out.push(line([dash('អាសយដ្ឋានបច្ចុប្បន្ន'), { tab: COL }, '៖ ផ្ទះលេខ', { v: addr.house, to: 5300 }, 'ផ្លូវលេខ', { v: addr.street, to: 6750 }, 'ភូមិ', { v: addr.village, to: 8000 }, 'ឃុំ/សង្កាត់', { v: addr.commune, to: END }], { indent: L }));
    out.push(line([{ tab: COL }, '៖ ស្រុក/ខណ្ឌ', { v: addr.district, to: 7100 }, 'រាជធានី/ខេត្ត', { v: addr.province, to: END }], { indent: L }));
  }
  out.push(line([dash('លេខទូរស័ព្ទ'), { tab: COL }, '៖', { v: b.phone, to: END }], { indent: L }));
  out.push(line([dash('លេខអត្តសញ្ញាណប័ណ្ណសញ្ជាតិខ្មែរ'), { tab: COL + 650 }, '៖', { v: b.nid, to: 6600 }, 'សុពលភាព', { v: '', to: 7700 }, 'ដល់ថ្ងៃ', { v: nidEx.full, to: END }], { indent: L }));

  // 2-4
  out.push(line([head('២-កម្រិតវប្បធម៌ទូទៅ', 22), { tab: COL + L }, '៖', { v: b.generalEdu, to: END + L }], { before: 120 }));
  out.push(line([head('៣-កម្រិតជំនាញបច្ចេកទេស', 22), { tab: COL + L }, '៖', { v: b.techLevel, to: END + L }], { before: 80 }));
  out.push(line([head('៤-ចំណេះដឹងភាសាបរទេស', 22), { tab: COL + L }, '៖', { v: b.languages, to: END + L }], { before: 80 }));

  // 5 training
  out.push(new Paragraph({ children: [head('៥-កម្រិតបណ្តុះបណ្តាលវិជ្ជាជីវៈ', 22), run(' ( '), head('ជំនាញ បច្ចេកទេស ឯកទេស', 20), run(' )')], spacing: { before: 140, after: 20 }, keepNext: true }));
  out.push(new Paragraph({ children: [run('សូមរៀបរាប់បណ្តុះបណ្តាល និងថ្ងៃ ខែ ឆ្នាំដែលបានសិក្សាកន្លងមក ៖')], indent: { left: 600 }, spacing: { after: 60 }, keepNext: true }));
  const tw = [2110, 2110, 3000, 2840];
  const th = new TableRow({ tableHeader: true, height: { value: 420, rule: HeightRule.ATLEAST }, children: ['កាលបរិច្ឆេទ', 'រយៈពេលសិក្សា', 'ជំនាញនៃវគ្គបណ្តុះបណ្តាល', 'គ្រឹះស្ថានសិក្សា'].map((t, i) => cell(t, tw[i], { head: true, align: AlignmentType.CENTER })) });
  const training = (b.training || []).map(r => [r.period, r.duration, r.skill, r.institution]);
  out.push(grid(tw, [th], training, 5));

  // 6 work history
  out.push(heading('៦-ប្រវត្តិការងារ', { before: 120 }));
  const ww = [3100, 4150, 2810];
  const wh1 = new TableRow({ tableHeader: true, children: [
    cell('កាលបរិច្ឆេទ', ww[0], { head: true, align: AlignmentType.CENTER }),
    cell('មុខដំណែងការងារដែលធ្លាប់ទទួលបាន', ww[1], { head: true, align: AlignmentType.CENTER, rowSpan: 2 }),
    cell('អង្គភាព', ww[2], { head: true, align: AlignmentType.CENTER, rowSpan: 2 })] });
  const wh2 = new TableRow({ tableHeader: true, children: [cell('ពីថ្ងៃ ខែ ឆ្នាំ ដល់ ថ្ងៃ ខែ ឆ្នាំ', ww[0], { head: true, align: AlignmentType.CENTER })] });
  const work = (b.work || []).map(r => [r.period, r.position, r.org]);
  out.push(grid(ww, [wh1, wh2], work, 4));

  // 7 family (page 2)
  const longPage1 = Math.max(5, training.length) + Math.max(4, work.length) > 10;
  out.push(heading('៧-ព័ត៌មានគ្រួសារ', { before: 120, pageBreak: !longPage1 }));
  const I = 600, I2 = 950;
  const parent = (label, p) => {
    p = D(p); const d = D(p.dob);
    out.push(line([label, { v: p.name, to: 4900 }, 'រស់ ', { box: p.alive === 'alive' }, '  ស្លាប់ ', { box: p.alive === 'dead' }, '  កើតនៅថ្ងៃទី', { v: d.d, to: 7900 }, 'ខែ', { v: d.m, to: 9150 }, 'ឆ្នាំ', { v: d.y, to: END }], { indent: I }));
    if (p.pob !== undefined) {
      out.push(line(['ខេត្តកំណើត', { v: p.pob, to: 5600 }, 'មុខរបរ', { v: p.job, to: END }], { indent: I2 }));
      out.push(line(['អាសយដ្ឋានបច្ចុប្បន្ន', { v: p.address, to: END }], { indent: I2 }));
    }
  };
  parent('ក-ឪពុកបង្កើតឈ្មោះ៖', b.father);
  parent('ខ-ម្តាយបង្កើតឈ្មោះ៖', b.mother);
  parent('គ-ប្រពន្ធ ឬ ប្តីឈ្មោះ៖', { ...sp, pob: undefined });
  out.push(line([dash('ទីកន្លែងកំណើត'), { tab: 3000 }, '៖', { v: sp.pob, to: END }], { indent: I }));
  out.push(line([dash('មុខរបរបច្ចុប្បន្ន'), { tab: 3000 }, '៖', { v: sp.job, to: 6800 }, 'លេខទូរស័ព្ទ', { v: sp.phone, to: END }], { indent: I }));
  out.push(line([dash('អាសយដ្ឋានបច្ចុប្បន្ន'), { tab: 3000 }, '៖', { v: sp.address, to: END }], { indent: I }));
  out.push(line(['ឃ-មានកូនចំនួន', { tab: 3000 }, '៖', { v: kids.total, to: 4300 }, 'នាក់, ស្រីចំនួន', { v: kids.female, to: 6900 }, 'នាក់, ប្រុសចំនួន', { v: kids.male, to: 9300 }, 'នាក់'], { indent: I }));
  const list = [...(kids.list || [])];
  while (list.length < 4) list.push({});
  const kh = n => String(n).replace(/\d/g, x => '០១២៣៤៥៦៧៨៩'[x]);
  list.forEach((c, i) => out.push(line([kh(i + 1) + '. ឈ្មោះ៖', { v: c.name, to: 4700 }, 'ភេទ', { v: c.gender, to: 5700 }, 'ថ្ងៃខែឆ្នាំកំណើត', { v: c.dob, to: 8300 }, 'មុខរបរ', { v: c.job, to: END }], { indent: I })));

  // 8 guarantor
  const gd = D(g.dob);
  out.push(heading('៨- ព័ត៌មានអ្នកធានា', { before: 60 }));
  out.push(line(['ឈ្មោះ៖', { v: g.name, to: 4400 }, 'ប្រុស ', { box: g.gender === 'M' }, '   ស្រី ', { box: g.gender === 'F' }, ' កើតនៅថ្ងៃទី', { v: gd.d, to: 7800 }, 'ខែ', { v: gd.m, to: 9100 }, 'ឆ្នាំ', { v: gd.y, to: END }], { indent: I }));
  out.push(line(['ខេត្តកំណើត', { v: g.pob, to: 5600 }, 'មុខរបរ', { v: g.job, to: END }], { indent: I }));
  out.push(line(['អាសយដ្ឋានបច្ចុប្បន្ន', { v: g.address, to: END }], { indent: I }));

  // declaration and signature
  out.push(new Paragraph({ children: [run('ខ្ញុំសូមធានាអះអាងចំពោះមុខច្បាប់ថា សេចក្តីរាយការណ៍ក្នុងប្រវត្តិរូបនេះសុទ្ធតែពិតប្រាកដទាំងអស់។')], indent: { left: 900 }, spacing: { before: 120, after: 120 } }));
  out.push(line([{ tab: 4900 }, 'ថ្ងៃ', { v: '', to: 6700 }, 'ខែ', { v: '', to: 7850 }, 'ឆ្នាំ', { v: '', to: 8900 }, 'ព.ស.២៥៧', { v: '', to: 9900 }], { after: 100 }));
  out.push(line([{ tab: 4400 }, 'រាជធានីភ្នំពេញ ថ្ងៃទី', { v: '', to: 7600 }, 'ខែ', { v: '', to: 8900 }, 'ឆ្នាំ២០២', { v: '', to: 9700 }]));
  out.push(new Paragraph({ children: [head('ហត្ថលេខា និងឈ្មោះសាមីខ្លួន', 22)], indent: { left: 5600 }, spacing: { before: 40 } }));

  const doc = new Document({
    creator: 'Luang Mè Hospital HR system', title: 'ជីវប្រវត្តិសង្ខេប ' + s(b.nameKh),
    styles: { default: { document: { run: { font: BODY, size: SIZE } } } },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 850, bottom: 850, left: 960, right: 880 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [
        new TextRun({ children: [PageNumber.CURRENT], size: 22 }), new TextRun({ text: ' / ', size: 22 }), new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 22 })] })] }) },
      children: out,
    }],
  });
  return Packer.toBuffer(doc);
}

module.exports = { buildBioDocx };
