// Builds the Administration Office letters as Word files, laid out like the hospital's own forms:
//   certificate   វិញ្ញាបនបត្ររដ្ឋបាល
//   confirmation  លិខិតបញ្ជាក់ (with photo and salary)
//   english       CERTIFICATION OF ADMINISTRATION (with photo)
//   french        CERTIFICAT D’ADMINISTRATION (with photo)
//   nomination    លិខិតឧទ្ទេសនាម (names one or more staff members for a task)
//   travel        លិខិតធ្វើដំណើរ on page 1 and លិខិតបញ្ជាបេសកកម្ម on page 2, each with its own number
// Anything left empty prints as a dotted line, so a letter can also be finished by hand.
// Positions marked "pt" were measured on the hospital's PDF forms, from the top left corner of the A4 page.
'use strict';
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Footer, Table, TableRow, TableCell, WidthType, BorderStyle, HeightRule,
  AlignmentType, TabStopType, LineRuleType, VerticalAlign, TableLayoutType, TableAnchorType, OverlapType,
  HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, TextWrappingType,
} = require('docx');

const BODY = 'Khmer OS Siemreap', HEAD = 'Khmer OS Muol Light', LATIN = 'Times New Roman';
const BLUE = '0070C0', BLUE_EN = '4F81BD', BLUE_FR = '2E74B5';
const tw = pt => Math.round(pt * 20);
const LEFT = 56.65, RIGHT = 56.65, PAGE_W = 595.3;
const C = AlignmentType.CENTER;

const asset = f => fs.readFileSync(path.join(__dirname, 'form-assets', f));
const IMG = Object.fromEntries(['watermark', 'emblem', 'mail', 'phone', 'facebook', 'qr-telegram', 'qr-map', 'title-ornament']
  .map(k => [k, asset(`letter-${k}.png`)]));
IMG.motto = asset('ornament-blue.png'); IMG.line = asset('ornament.png');

const MONTHS_KH = ['មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា', 'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'];
const MONTHS_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const MONTHS_FR = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
const s = v => (v === undefined || v === null ? '' : String(v).trim());
const kh = v => s(v).replace(/\d/g, d => '០១២៣៤៥៦៧៨៩'[d]);
const iso = v => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s(v)); return m ? { y: m[1], m: +m[2], d: +m[3] } : null; };
const dateKh = v => { const d = iso(v); return d ? `ថ្ងៃទី${kh(d.d)} ខែ${MONTHS_KH[d.m - 1]} ឆ្នាំ${kh(d.y)}` : ''; };
const ordinal = n => (n % 100 >= 11 && n % 100 <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th');
const dateEn = v => { const d = iso(v); return d ? `${MONTHS_EN[d.m - 1]} ${d.d}, ${d.y}` : ''; };

const dateFr = v => { const d = iso(v); return d ? `${d.d === 1 ? '1er' : d.d} ${MONTHS_FR[d.m - 1]} ${d.y}` : ''; };

/** The letters. en: Latin script; fr: French. rows: [field, label]; code: the letters after the number. */
const KINDS = {
  certificate: {
    title: 'វិញ្ញាបនបត្ររដ្ឋបាល', code: 'វប.មហម', file: 'វិញ្ញាបនបត្ររដ្ឋបាល',
    rows: [['name', ''], ['gender', 'ភេទ'], ['dob', 'ថ្ងៃ ខែ ឆ្នាំ កំណើត'], ['nationality', 'សញ្ជាតិ'], ['pob', 'ទីកន្លែងកំណើត'],
      ['address', 'ទីលំនៅបច្ចុប្បន្ន'], ['specialty', 'មុខជំនាញ'], ['position', 'តួនាទី']],
  },
  confirmation: {
    title: 'លិខិតបញ្ជាក់', code: 'លបជ.មហម', file: 'លិខិតបញ្ជាក់', photo: { x: 447.2, y: 239.5, w: 48.6, h: 67.7, line: 16 },
    rows: [['name', ''], ['gender', 'ភេទ'], ['dob', 'ថ្ងៃ ខែ ឆ្នាំ កំណើត'], ['nationality', 'សញ្ជាតិ'], ['pob', 'ទីកន្លែងកំណើត'],
      ['address', 'ទីលំនៅបច្ចុប្បន្ន'], ['startDate', 'ថ្ងៃ ខែ ឆ្នាំ ចូលបម្រើការងារ'], ['specialty', 'មុខជំនាញ'], ['position', 'តួនាទី'], ['salary', 'ប្រាក់បៀវត្ស']],
  },
  english: {
    en: true, title: 'CERTIFICATION OF ADMINISTRATION', code: 'CA.LMH', file: 'Certification of Administration', photo: { x: 448, y: 238.6, w: 78.8, h: 92.2, line: 6 },
    rows: [['name', ''], ['gender', 'Gender'], ['dob', 'Date of Birth'], ['nationality', 'Nationality'], ['pob', 'Place of Birth'],
      ['address', 'Present Address'], ['specialty', 'Specialty'], ['officerId', 'Government Officer ID'], ['position', 'Position']],
  },
  french: {
    en: true, fr: true, title: 'CERTIFICAT D’ADMINISTRATION', code: 'CA.LMH', file: 'Certificat d’administration', photo: { x: 448, y: 206.7, w: 78.8, h: 92.2, line: 6 },
    rows: [['name', ''], ['gender', 'Sexe'], ['dob', 'Date de naissance'], ['nationality', 'Nationalité'], ['pob', 'Lieu de naissance'],
      ['address', 'Adresse actuelle'], ['specialty', 'Spécialité'], ['position', 'Fonction']],
  },
  nomination: {
    title: 'លិខិតឧទ្ទេសនាម', code: 'ឧទន.មហម', file: 'លិខិតឧទ្ទេសនាម', build: nominationBody,
    // the third value is the space above the row, in pt
    rows: [['ref', 'យោង', 0], ['nominees', 'សូមឧទ្ទេសនាម', 0], ['purpose', 'ដើម្បី', 14], ['when', 'កាលបរិច្ឆេទ', 3], ['where', 'ទីកន្លែង', 3]],
    copies: ['ថ្នាក់ដឹកនាំមន្ទីរពេទ្យ', 'គ្រប់ផ្នែកពាក់ព័ន្ធ', 'សាមីខ្លួន', 'ឯកសារ កាលប្បវត្តិ'],
  },
  travel: {
    title: 'លិខិតធ្វើដំណើរ', code: 'លធដ.មហម', file: 'លិខិតធ្វើដំណើរ និងលិខិតបញ្ជាបេសកកម្ម', build: travelPages,
    second: { title: 'លិខិតបញ្ជាបេសកកម្ម', code: 'បបក.មហម' },
  },
};
const FIELDS = ['title', 'name', 'gender', 'dob', 'nationality', 'pob', 'address', 'startDate', 'specialty', 'position', 'salary', 'officerId', 'lunarDay', 'lunarMonth', 'era',
  'ref', 'nominees', 'purpose', 'when', 'where', 'duty', 'transport', 'depart', 'back', 'copies'];

/* ---------- small builders ---------- */
const run = (text, o = {}) => {
  const f = o.font || BODY, z = Math.round((o.size || 12) * 2);
  return new TextRun({ text, font: { name: f, ascii: f, hAnsi: f, eastAsia: f, cs: f }, size: z, sizeComplexScript: z, color: o.color, bold: o.bold, boldComplexScript: o.bold, superScript: o.sup, position: o.raise ? `${o.raise}pt` : undefined });
};
const para = (children, line, o = {}) => new Paragraph({
  children, alignment: o.align, tabStops: o.tabs,
  indent: { left: tw(o.left || 0), right: tw(o.right || 0), ...(o.hanging ? { hanging: tw(o.hanging) } : {}), ...(o.first ? { firstLine: tw(o.first) } : {}) },
  border: o.border, spacing: { before: tw(o.before || 0), after: tw(o.after || 0), line: tw(line), lineRule: LineRuleType.EXACT },
});
/** Picture at a fixed place on the page (pt), over or behind the text. */
const place = (data, x, y, w, h, behind) => new ImageRun({
  type: 'png', data, transformation: { width: w * 96 / 72, height: h * 96 / 72 },
  floating: {
    horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: Math.round(x * 12700) },
    verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: Math.round(y * 12700) },
    wrap: { type: TextWrappingType.NONE }, behindDocument: !!behind, allowOverlap: true,
  },
});
const tab = x => ({ type: TabStopType.LEFT, position: tw(x - LEFT) });

/** Width and height of a JPEG or PNG, so a photo keeps its shape. */
function imageSize(b) {
  if (b.length > 24 && b.readUInt32BE(0) === 0x89504e47) return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
  for (let i = 2; i + 9 < b.length && b[i] === 0xff;) {
    const m = b[i + 1];
    if (m >= 0xc0 && m <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(m)) return { h: b.readUInt16BE(i + 5), w: b.readUInt16BE(i + 7) };
    i += 2 + b.readUInt16BE(i + 2);
  }
  return null;
}
/** The photo frame: a one-cell table at a fixed place, so long values wrap beside it. Empty when there is no photo. */
function photoFrame(p, photo) {
  const inner = [];
  const m = /^data:image\/(jpeg|png);base64,(.+)$/.exec(s(photo));
  const data = m && Buffer.from(m[2], 'base64'), size = data && imageSize(data);
  if (size && size.w && size.h) {
    const k = Math.min((p.w - 3) / size.w, (p.h - 3) / size.h) * 96 / 72;
    inner.push(new ImageRun({ type: m[1] === 'png' ? 'png' : 'jpg', data, transformation: { width: size.w * k, height: size.h * k } }));
  }
  const line = { style: BorderStyle.SINGLE, size: p.line, color: '000000' };
  return new Table({
    width: { size: tw(p.w), type: WidthType.DXA }, columnWidths: [tw(p.w)], layout: TableLayoutType.FIXED,
    float: { horizontalAnchor: TableAnchorType.PAGE, verticalAnchor: TableAnchorType.PAGE, absoluteHorizontalPosition: tw(p.x), absoluteVerticalPosition: tw(p.y),
      leftFromText: 120, rightFromText: 0, topFromText: 0, bottomFromText: 0, overlap: OverlapType.OVERLAP },
    rows: [new TableRow({ height: { value: tw(p.h), rule: HeightRule.EXACT }, children: [new TableCell({
      width: { size: tw(p.w), type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, margins: { left: 0, right: 0, top: 0, bottom: 0 },
      borders: { top: line, bottom: line, left: line, right: line },
      children: [new Paragraph({ children: inner, alignment: C, spacing: { before: 0, after: 0 } })] })] })],
  });
}

function footer(en) {
  const t = (x, font) => run(x, { size: 10, color: BLUE, font });
  const pics = [place(IMG.mail, 347.3, 793.1, 16.8, 11.5), place(IMG.phone, 334.5, 811.5, 14, 14.2), place(IMG.facebook, 143.1, 812, 11.8, 12),
    place(IMG['qr-telegram'], 503.8, 787.6, 35.9, 35.9), place(IMG['qr-map'], 544.8, 787.5, 35.3, 36.3)];
  const address = en ? t('St. 109 Sangkat Preysor Khan Dangkor Phnom Penh Cambodia', 'Cambria') : t('ផ្លូវលេខ១០៩ ភូមិព្រៃសខាងកើត សង្កាត់ព្រៃស ខណ្ឌដង្កោ រាជធានីភ្នំពេញ');
  return new Footer({ children: [
    para([...pics, address, t('\tLuangme.hospital@gmail.com', 'Cambria')], 21, {
      tabs: [tab(370.4)], border: { top: { style: BorderStyle.SINGLE, size: 4, color: BLUE_EN, space: 1 } } }),
    para([t('\tមន្ទីរពេទ្យ ហ្លួង ម៉ែ-'), t('LUANG MÈ HOSPITAL', 'Cambria'), t('\t( +855 ) 85 222 565')], 18.5, { tabs: [tab(156), tab(354)] }),
  ] });
}

/** លិខិតឧទ្ទេសនាម: its own layout, without watermark, photo or a time limit. */
function nominationBody(K, d) {
  const v = d.data || {}, num = s(d.number), sign = iso(d.signDate), gap = n => '\u00a0'.repeat(n);
  const head = (x, o) => run(x, { font: HEAD, size: 12, ...o });
  const mid = { align: C, left: 11 };   // the heading and title are centred at x = 303 pt
  const out = [];
  out.push(para([place(IMG.emblem, 67.9, 44.3, 85.6, 127.1), place(IMG.line, 272, 240.2, 58, 3.5), head('ព្រះរាជាណាចក្រកម្ពុជា', { size: 13, color: BLUE_FR })], 23, { ...mid, before: 5 }));
  out.push(para([head('ជាតិ សាសនា ព្រះមហាក្សត្រ', { size: 13, color: BLUE_FR })], 23, mid));
  out.push(para([new ImageRun({ type: 'png', data: IMG.motto, transformation: { width: 72, height: 5 } })], 14, { ...mid, before: 4 }));
  // the name and number are centred under the emblem (x = 111 pt)
  const under = { align: C, left: 19 - LEFT, right: PAGE_W - RIGHT - 203 };
  out.push(para([head('មន្ទីរពេទ្យ ហ្លួង ម៉ែ', { color: BLUE })], 22, { ...under, before: 65 }));
  out.push(para([run(`លេខ៖ ${num ? kh(num.padStart(3, '0')) : '.....'}/${kh(s(d.year).slice(-2))} ${K.code}`, { color: BLUE, bold: true })], 22, under));
  out.push(para([head(K.title, { size: 14 })], 26, { ...mid, before: 8 }));

  // label : value rows. A line break in a value starts a new line under the value.
  let extra = 0;
  K.rows.forEach(([k, label, before], i) => {
    const lines = s(v[k]).split(/\s*\n\s*/).filter(Boolean), blank = k === 'purpose' ? 2 : 1;
    if (!lines.length) lines.push(...Array(blank).fill('.'.repeat(92)));
    extra += lines.length - blank;
    const at = { left: 156.3 - LEFT, tabs: [tab(143.5), tab(156.3)] };
    lines.forEach((x, n) => out.push(para(n ? [run(x)] : [head(label), run('\t៖\t'), run(x)], n && !s(v[k]) ? 31 : 22,
      { ...at, ...(n ? {} : { hanging: 156.3 - 50 }), before: n ? 0 : i ? before : 24 })));
  });

  const c = { align: C, left: 300 - LEFT, right: PAGE_W - RIGHT - 579 };   // centred at x = 439.5 pt
  out.push(para([run(`ថ្ងៃ${s(v.lunarDay) || gap(16)} ខែ${s(v.lunarMonth) || gap(10)} ${s(v.era)}`)], 22.5, { ...c, before: 7 }));
  out.push(para([run(sign ? `រាជធានីភ្នំពេញ ${dateKh(d.signDate)}` : `រាជធានីភ្នំពេញ ថ្ងៃទី${gap(10)}ខែ${gap(13)}ឆ្នាំ${kh(d.year)}`)], 22.5, c));
  out.push(para([head('ជ.នាយកមន្ទីរពេទ្យ')], 24, c));
  out.push(para([head('នាយករង')], 22, c));
  // room to sign; it gives way a little when the values above take more lines, so the letter stays on one page
  out.push(para([run('ចម្លងជូន៖', { size: 10, bold: true })], 18, { left: 54 - LEFT, before: Math.max(56, 78 - Math.max(0, extra) * 11) }));
  K.copies.forEach(x => out.push(para([run('-' + x, { size: 10 })], 16.6, { left: 54 - LEFT })));
  return out;
}

/* ---------- travel letter and mission order ---------- */
const linesIn = x => s(x).split(/\s*\n\s*/).filter(Boolean);
/** About how many lines a value takes in a column of this width (pt), so the space below can give way. */
const rowsOf = (x, width) => Math.max(1, Math.ceil([...s(x).replace(/\u17d2./g, '').replace(/[\u17b7-\u17bd\u17c6\u17c9-\u17d1\u200b]/g, '')].length * 7.6 / width));
/** Heading of both pages: kingdom, motto, emblem, hospital name and number (centred at x = o.x), and the title. */
function pageHead(o) {
  const head = (x, z, color) => run(x, { font: HEAD, size: z, color });
  const under = { align: C, left: o.x - 92 - LEFT, right: PAGE_W - RIGHT - o.x - 92 };
  return [
    para([...o.pics, head('ព្រះរាជាណាចក្រកម្ពុជា', 13, o.color)], 22, { align: C }),
    para([head('ជាតិ សាសនា ព្រះមហាក្សត្រ', 13, o.color)], 22, { align: C }),
    para([new ImageRun({ type: 'png', data: IMG.motto, transformation: { width: 72, height: 5 } })], 14, { align: C, before: 4 }),
    para([head('មន្ទីរពេទ្យ ហ្លួង ម៉ែ', 12, BLUE)], 22, { ...under, before: 52 }),
    para([run(`លេខ៖ ${o.number ? kh(s(o.number).padStart(3, '0')) : '....'}/${kh(s(o.year).slice(-2))} ${o.code}`, { color: BLUE, bold: true })], 20, under),
    para([head(o.title, 14)], 24, { align: C, before: o.gap }),
  ];
}
/** Khmer date line, date line and the signer, centred at x. */
function signedAt(d, x, before) {
  const v = d.data || {}, sign = iso(d.signDate), gap = n => '\u00a0'.repeat(n);
  const c = { align: C, left: x - 140 - LEFT, right: PAGE_W - RIGHT - x - 140 };
  return [
    para([run(`ថ្ងៃ${s(v.lunarDay) || gap(16)} ខែ${s(v.lunarMonth) || gap(10)} ${s(v.era)}`)], 22, { ...c, before }),
    para([run(sign ? `រាជធានីភ្នំពេញ ${dateKh(d.signDate)}` : `រាជធានីភ្នំពេញ ថ្ងៃទី${gap(10)}ខែ${gap(13)}ឆ្នាំ${kh(d.year)}`)], 22, c),
    para([run('ជ.នាយកមន្ទីរពេទ្យ', { font: HEAD, size: 12 })], 22, c),
  ];
}
/** The four boxes that are filled in and signed by hand along the way. */
function travelBoxes(d, height) {
  const v = d.data || {}, y1 = kh((iso(v.depart) || { y: d.year }).y), y2 = kh((iso(v.back) || iso(v.depart) || { y: d.year }).y), W = [257.5, 251];
  const line = { style: BorderStyle.SINGLE, size: 6, color: '000000' }, t = (x, o) => run(x, { size: 10, ...o });
  const cell = (w, first, year, dots) => new TableCell({
    width: { size: tw(w), type: WidthType.DXA }, margins: { left: 110, right: 40, top: 0, bottom: 0 }, borders: { top: line, bottom: line, left: line, right: line },
    children: [para([t(first)], 18.4), para([t(`ថ្ងៃទី.........ខែ............ឆ្នាំ${year} ចំងាយ${'.'.repeat(dots)}គីឡូម៉ែត្រ`)], 18.4), para([t('បានឃើញ និងបញ្ជាក់', { bold: true })], 18.4, { align: C })],
  });
  const row = children => new TableRow({ height: { value: tw(height), rule: HeightRule.EXACT }, cantSplit: true, children });
  return new Table({
    width: { size: tw(W[0] + W[1]), type: WidthType.DXA }, columnWidths: W.map(tw), layout: TableLayoutType.FIXED, indent: { size: tw(42.6 - LEFT), type: WidthType.DXA },
    rows: [
      row([cell(W[0], 'ចេញដំណើរពី មន្ទីរពេទ្យ ហ្លួង ម៉ែ', y1, 18), cell(W[1], `មកដល់${'.'.repeat(70)}`, y1, 13)]),
      row([cell(W[0], `ចេញដំណើរពី${'.'.repeat(68)}`, y2, 17), cell(W[1], 'មកដល់ មន្ទីរពេទ្យ ហ្លួង ម៉ែ', y2, 13)]),
    ],
  });
}
/** One file with two pages: the travel letter, then the mission order it belongs to. */
function travelPages(K, d) {
  const v = d.data || {}, yy = kh(s(d.year).slice(-2)), order = s(d.number2);
  // label : value, with the label at x = 43 pt. Lines that are left empty print as dots.
  const row = (label, values, o) => values.map((x, n) => para(n ? [run(x)] : [run(label, o.head ? { font: HEAD, size: 12 } : {}), run('\t៖\t'), run(x)], o.line || 22,
    { left: o.value - LEFT, tabs: [tab(o.colon), tab(o.value)], ...(n ? {} : { hanging: o.value - 43 }), before: n ? 0 : o.before || 0 }));
  const or = (x, dots, blank = 1) => linesIn(x).length ? linesIn(x) : Array(blank).fill('.'.repeat(dots));
  const extra = (x, width, blank = 1) => Math.max(0, linesIn(x).reduce((n, l) => n + rowsOf(l, width), 0) - blank);

  const at = { colon: 244.3, value: 257 }, names = linesIn(v.nominees), duty = linesIn(v.duty);
  const more = (names.length ? extra(v.nominees, 280) : 0) + (duty.length ? extra(v.duty, 280) : 0) + extra(v.where, 280) + extra(v.transport, 280);
  // the room to sign gives way first, then the height of the boxes, so the letter stays on one page
  const room = Math.max(48, 114 - more * 22), height = Math.max(88, 129.5 - Math.max(0, more * 22 - (114 - room)) / 2);
  const letter = [
    ...pageHead({ x: 93, color: BLUE_FR, pics: [place(IMG.emblem, 49, 20.9, 87.3, 132)], number: d.number, year: d.year, code: K.code, title: K.title, gap: 0 }),
    ...row('ផ្តល់ជូន', or(v.nominees, 53), { ...at, before: 5 }),
    ...row('ឋានៈ និងកន្លែងធ្វើការ', or(v.duty, 53), at),
    ...row('បានចាត់ឲ្យទៅបំពេញបេសកកម្មនៅ', or(v.where, 52), at),
    ...row('ភ្ជាប់ជាមួយនូវលិខិតបញ្ជាបេសកកម្មលេខ', [order ? `${kh(order.padStart(3, '0'))}/${yy} ${K.second.code}` : '.'.repeat(52)], at),
    ...row('មធ្យោបាយធ្វើដំណើរ', or(v.transport, 21), at),
    ...signedAt(d, 398, 20),
    para([], room, {}), travelBoxes(d, height), para([], 1, {}),
  ];

  const b = { head: true, colon: 135, value: 149.3 }, W = 390, copies = linesIn(v.copies);
  const down = extra(v.ref, 432, 2) + extra(v.purpose, W, 2) + extra(v.where, W) + extra(v.transport, W);
  const mission = [
    ...pageHead({ x: 89, color: BLUE, pics: [place(IMG.emblem, 50.8, 33, 75.1, 113.1), place(IMG.line, 269.5, 211.9, 56, 3.4)], number: order, year: d.year, code: K.second.code, title: K.second.title, gap: 7 }),
    ...row('យោង', or(v.ref, 122, 2), { head: true, colon: 94.6, value: 107, before: 34 }),
    ...row('មូលហេតុ', or(v.purpose, 114, 2), { ...b, before: 24 }),
    ...row('ចេញដំណើរ', or(dateKh(v.depart), 32), { ...b, before: 6 }),
    ...row('ត្រឡប់វិញ', or(dateKh(v.back), 32), { ...b, before: 6 }),
    ...row('ទីកន្លែង', or(v.where, 31), { ...b, before: 6 }),
    ...row('មធ្យោបាយ', or(v.transport, 31), { ...b, before: 6 }),
    ...signedAt(d, 435, 30),
    para([run('ចម្លងជូន៖', { size: 10, bold: true })], 20, { left: 43 - LEFT, before: Math.max(50, 60 - down * 5) }),
    ...(copies.length ? copies : ['.'.repeat(40), 'សាមីខ្លួន', 'ឯកសារកាលប្បវត្តិ']).map(x => para([run('- ' + x.replace(/^-\s*/, ''), { size: 10 })], 18.4, { left: 45.8 - LEFT })),
  ];
  return [letter, mission];
}

/**
 * d: { kind, number (or empty), number2 (of the second letter in the file), year (4 digits), signDate (ISO or empty), data: { title, name, ... }, photo (data URL) }
 */
async function buildLetterDocx(d) {
  const K = KINDS[d.kind];
  if (!K) throw new Error('Unknown letter');
  if (K.build) { const b = K.build(K, d); return pack(K, d, Array.isArray(b[0]) ? b : [b]); }
  const en = !!K.en, fr = !!K.fr, v = d.data || {}, yy = s(d.year).slice(-2), num = s(d.number);
  const F = en ? { font: LATIN, size: 14 } : { font: BODY, size: 12 };
  const text = (x, o) => run(x, { ...F, ...o });
  const sign = iso(d.signDate);
  const out = [];
  if (K.photo) out.push(photoFrame(K.photo, d.photo));

  // heading: kingdom, motto, emblem, hospital name and letter number
  const pics = [place(IMG.watermark, fr ? 133 : en ? 128.2 : 134.4, fr ? 128.5 : en ? 161 : 164.4, 328.2, 492, true), place(IMG.emblem, 50.9, fr ? 47.5 : en ? 36 : 41.3, 89, 133.5),
    place(IMG['title-ornament'], 268.5, fr ? 203 : en ? 235.5 : 252, 58.2, 11.8)];
  const top = en ? [run(fr ? 'ROYAUME DU CAMBODGE' : 'KINGDOM OF CAMBODIA', { font: LATIN, size: 16, bold: true, color: fr ? BLUE_FR : BLUE })] : [run('ព្រះរាជាណាចក្រកម្ពុជា', { font: HEAD, size: 13, color: BLUE })];
  out.push(para([...pics, ...top], en ? 19 : 24, { align: C, before: en ? 1 : 0 }));
  out.push(para(en ? [run(fr ? 'NATION-RELIGION-ROI' : 'NATION RELIGION KING', { font: LATIN, size: 15, bold: true, color: fr ? BLUE_FR : BLUE })] : [run('ជាតិ សាសនា ព្រះមហាក្សត្រ', { font: HEAD, size: 13, color: BLUE })], en ? 17.5 : 24, { align: C, before: fr ? 10 : 0 }));
  out.push(para([new ImageRun({ type: 'png', data: IMG.motto, transformation: { width: 72, height: 5 } })], 14, { align: C, before: fr ? 9 : en ? 13 : 3 }));
  // the name and number are centred under the emblem (x = 96 pt), so both hang into the left margin
  const under = { align: C, left: 4 - LEFT, right: PAGE_W - RIGHT - 188 };
  const no = num ? num.padStart(3, '0') : '';
  if (fr) {
    // on this form the title stands beside the hospital name and number, a little lower than the name
    const b = { font: LATIN, size: 12, bold: true, color: BLUE }, mid = x => ({ type: TabStopType.CENTER, position: tw(x - LEFT) });
    const row = { left: 4 - LEFT, right: -20 };
    out.push(para([run('\tLUANG MÈ HOSPITAL', { ...b, raise: 9 }), run(`\t${K.title}`, { font: LATIN, size: 15, bold: true })], 23, { ...row, before: 80, tabs: [mid(94), mid(299.5)] }));
    out.push(para([run('\tN', b), run('o', { ...b, sup: true }), run(` ${no || '......................'}/${yy} ${K.code}`, b)], 15, { ...row, tabs: [mid(94)] }));
  } else if (en) {
    const b = { font: LATIN, size: 12, bold: true, color: BLUE_EN };
    out.push(para([run('LUANG MÈ HOSPITAL', b)], 20, { ...under, before: 75 }));
    out.push(para([run('N', b), run('o', { ...b, sup: true }), run(` ${no || '......................'}/${yy} ${K.code}`, b)], 20, under));
  } else {
    out.push(para([run('មន្ទីរពេទ្យ ហ្លួង ម៉ែ', { font: HEAD, size: 12, color: BLUE })], 22, { ...under, before: 80 }));
    out.push(para([run(`លេខ៖${no ? ' ' + kh(no) : '................'}/${kh(yy)} ${K.code}`, { size: 12, color: BLUE, bold: true })], 22, under));
  }

  // title
  if (!fr) out.push(para([run(K.title, en ? { font: LATIN, size: 15, bold: true } : { font: HEAD, size: 14 })], 26, { align: C, before: en ? 7 : 1 }));
  out.push(para([text('')], 18, { before: fr ? 3 : en ? 10 : 20 }));   // room for the ornament, which is placed on the page

  // label : value rows
  const shown = { ...v, dob: fr ? dateFr(v.dob) : en ? dateEn(v.dob) : dateKh(v.dob), startDate: dateKh(v.startDate) };
  const LABEL = en ? 7 : 22, titles = fr ? 'Docteur' : en ? 'Mr/Mrs' : 'លោក/លោកស្រី';
  K.rows.forEach(([k, label], i) => {
    const long = ['pob', 'address', 'startDate'].includes(k) ? 46 : 30;
    out.push(para([text(k === 'name' ? s(v.title) || titles : label), text('\t:\t', { font: BODY, size: 12 }), text(s(shown[k]) || (en ? '…'.repeat(long / 3 + 2) : '.'.repeat(long)))], 25.4,
      { before: i ? (fr && k === 'specialty' && s(v.address).length < 45 ? 18.6 : 0) : LABEL, left: 255.1 - LEFT, hanging: 255.1 - LEFT, tabs: [tab(212.6), tab(255.1)] }));
  });

  // body. \u200b marks where a Khmer line may break.
  const wide = { right: -8 };   // a little spare width, so the lines break where they do on the form
  if (fr) {
    const who = /^(Madame|Mademoiselle)$/.test(s(v.title)) || /^f/i.test(s(v.gender)) ? 'intéressée' : s(v.name) ? 'intéressé' : 'intéressé(e)';
    out.push(para([text('Travaille actuellement à l’Hôpital LUANG MÈ.')], 20, { first: 42.55, before: 25 }));
    out.push(para([text(`Cette attestation est délivrée à l’${who} pour servir et valoir ce que de droit, pour une durée de trois mois à compter de la date de signature.`)], 16.5, { first: 42.55, before: 12 }));
  } else if (en) {
    out.push(para([text('is currently working at LUANG MÈ HOSPITAL.')], 20, { ...wide, first: 42.55, before: 9 }));
    out.push(para([text('This certificate is issued to the bearer to use in case of need for three months from signing date.')], 16.5, { ...wide, first: 42.55, before: 13 }));
  } else if (d.kind === 'certificate') {
    const st = iso(v.startDate);
    const from = st ? `ថ្ងៃទី${kh(st.d)} ខែ${MONTHS_KH[st.m - 1]} ឆ្នាំ${kh(st.y)}` : 'ថ្ងៃទី......ខែ.......... ឆ្នាំ...........';
    out.push(para([text(`ពិតជា\u200bមន្ត្រី\u200bបម្រើ\u200bការងារ\u200bនៅ\u200bមន្ទីរពេទ្យ ហ្លួង ម៉ែ ចាប់ពី${from} ប្រាកដ\u200bមែន\u00a0។`)], 25, { ...wide, first: 42.55 }));
    out.push(para([text('វិញ្ញាបនបត្រ\u200bនេះ\u200bចេញ\u200bជូន\u200bសាមីខ្លួន តាម\u200bដែល\u200bអាច\u200bប្រើប្រាស់\u200bបាន និង\u200bមាន\u200bសុពលភាព\u200bបី\u200bខែ គិត\u200bចាប់ពី\u200bថ្ងៃ\u200bចុះ\u200bហត្ថលេខា ត\u200bទៅ\u00a0។')], 22.1, { ...wide, first: 42.55, before: 5 }));
  } else {
    out.push(para([text('ពិតជា\u200bមន្ត្រី\u200bបម្រើ\u200bការងារ\u200bនៅ\u200bមន្ទីរពេទ្យ ហ្លួង ម៉ែ ប្រាកដ\u200bមែន\u00a0។')], 25, { ...wide, first: 42.55, before: 7 }));
    out.push(para([text('លិខិត\u200bបញ្ជាក់\u200bនេះ\u200bចេញ\u200bជូន\u200bសាមីខ្លួន តាម\u200bដែល\u200bអាច\u200bប្រើប្រាស់\u200bបាន និង\u200bមាន\u200bសុពលភាព\u200bបី\u200bខែ គិត\u200bចាប់ពី\u200bថ្ងៃ\u200bចុះ\u200bហត្ថលេខា ត\u200bទៅ\u00a0។')], 25, { ...wide, first: 42.55, before: 6 }));
  }

  // date and signature, centred around x = 393 pt (440 pt on the English letter); empty dates leave room to write by hand
  const gap = n => '\u00a0'.repeat(n);
  if (fr) {
    const c = { align: C, left: 290 - LEFT, right: PAGE_W - RIGHT - 594 };
    out.push(para([text(`Fait à Phnom Penh, le ${sign ? dateFr(d.signDate) : `${'.'.repeat(20)} ${s(d.year)}`}`)], 22, { ...c, before: 14 }));
    out.push(para([text('LE DIRECTEUR ADJOINT', { bold: true })], 22, c));
  } else if (en) {
    const c = { align: C, left: 330 - LEFT, right: PAGE_W - RIGHT - 550 };
    out.push(para(sign ? [text(`Phnom Penh, ${MONTHS_EN[sign.m - 1]} ${sign.d}`), text(ordinal(sign.d), { sup: true }), text(`, ${sign.y}`)] : [text(`Phnom Penh, ${'.'.repeat(24)} ${s(d.year)}`)], 22, { ...c, before: 24 }));
    out.push(para([text('DIRECTOR', { bold: true })], 22, c));
  } else {
    const c = { align: C, left: 236 - LEFT, right: PAGE_W - RIGHT - 550 };
    out.push(para([text(`ថ្ងៃ${s(v.lunarDay) || gap(26)} ខែ${s(v.lunarMonth) || gap(15)} ${s(v.era)}`)], 22.1, c));
    out.push(para([text(sign ? `រាជធានីភ្នំពេញ ${dateKh(d.signDate)}` : `រាជធានីភ្នំពេញ ថ្ងៃទី${gap(10)}ខែ${gap(13)}ឆ្នាំ${kh(d.year)}`)], 22.1, c));
    out.push(para([run('ជ.នាយកមន្ទីរពេទ្យ', { font: HEAD, size: 12 })], 24, c));
  }

  return pack(K, d, [out]);
}

/** The pages: A4, the footer, and the parts built above (one list for each page). */
function pack(K, d, pages) {
  const en = !!K.en, F = en ? { font: LATIN, size: 14 } : { font: BODY, size: 12 };
  const doc = new Document({
    creator: 'Luang Mè Hospital HR system', title: `${K.title} ${s((d.data || {}).name)}`.trim(),
    styles: { default: { document: { run: { font: F.font, size: F.size * 2 } } } },
    sections: pages.map(children => ({
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: tw(14), bottom: tw(62), left: tw(LEFT), right: tw(RIGHT), header: 0, footer: tw(13) } } },
      footers: { default: footer(en) }, children,
    })),
  });
  return Packer.toBuffer(doc);
}

module.exports = { buildLetterDocx, LETTER_KINDS: KINDS, LETTER_FIELDS: FIELDS };
