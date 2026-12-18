// Builds the hospital's "បញ្ជីរាយឈ្មោះឯកសារ" (list of documents to hand to the Administration and HR office)
// as a Word file, laid out like the paper form. Input: { year, name, items: [{ has: 'yes'|'no'|'', reason, date }] x 9 }.
'use strict';
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  AlignmentType, VerticalAlign, HeightRule, ImageRun, LineRuleType,
} = require('docx');

const BODY = 'Khmer OS Siemreap';
const HEAD = 'Khmer OS Muol Light';
const BLUE = '2F6EBA';
const SIZE = 22;                                  // 11 pt
const MARGIN = { top: 380, bottom: 700, left: 350, right: 380 };
const W = 11906 - MARGIN.left - MARGIN.right;     // 11176: the table runs almost edge to edge, as on the form
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NB = { top: NONE, bottom: NONE, left: NONE, right: NONE };
const LINE = { style: BorderStyle.SINGLE, size: 6, color: '555555' };
const BOX = { top: LINE, bottom: LINE, left: LINE, right: LINE };
const asset = f => fs.readFileSync(path.join(__dirname, 'form-assets', f));
const EMBLEM = asset('emblem.png'), ORN = asset('ornament-blue.png');

/** The nine documents, as printed on the form. */
const ITEMS = [
  'ពាក្យសុំចូលបម្រើការងារ (មានបិតរូបថត)',
  'កិច្ចសន្យាការងារ (២ច្បាប់ មានបិតរូបថត)',
  'ប្រវត្តិរូបសង្ខេប (មានបិតរូបថត)',
  'សញ្ញាបត្រ (បញ្ជាក់)',
  'អត្តសញ្ញាណប័ណ្ណ (បញ្ជាក់)',
  'សំបុត្រកំណើត (បញ្ជាក់)',
  'សៀវភៅគ្រួសារ (បញ្ជាក់)',
  'គណៈវិជ្ជាជីវៈសុខាភិបាល (សម្រាប់មន្ត្រីបច្ចេកទេសប្រើប្រាស់សញ្ញាបត្រសុខាភិបាល)',
  'ថតចម្លងប័ណ្ណធនាគារអេស៊ីលីដាលុយរៀល (ប្រសិនបើចង់ផ្លាស់ប្តូរ)',
];
const NOTES = [
  'គណៈវិជ្ជាជីវៈសុខាភិបាល សម្រាប់មន្ត្រីបច្ចេកទេសដាច់ខាតត្រូវតែមានភ្ជាប់ ក្នុងករណីផុតសុពលភាពសូមស្នើសុំថ្មីដាក់កំហិត ឬក៏កំពុងតែស្នើសុំ សូមថតចម្លងវិក័យបត្រភ្ជាប់ជាមួយ និងបញ្ជាក់ថ្ងៃខែឆ្នាំប្រគល់ជូនការិយាល័យរដ្ឋបាលឱ្យបានច្បាស់លាស់',
  'មន្ត្រីដែលបញ្ចប់ការសិក្សាមកពីក្រៅប្រទេស ដាច់ខាតត្រូវតែសមមូលសញ្ញាបត្រ ប្រសិនបើដាក់ស្នើសុំសមមូលសញ្ញាបត្ររួច ប៉ុន្តែ ទាន់បានត្រូវថតចម្លងវិក័យបត្រភ្ជាប់ជាមួយ និងបញ្ជាក់ថ្ងៃខែឆ្នាំប្រគល់ជូនការិយាល័យរដ្ឋបាលឱ្យបានច្បាស់លាស់',
  'ក្នុងករណីខ្វះឯកសារ សូមបញ្ជាក់ពីមូលហេតុឱ្យបានច្បាស់លាស់ និងថ្ងៃខែឆ្នាំយកមកសង',
];

const s = v => (v === undefined || v === null ? '' : String(v));
const kh = n => String(n).replace(/\d/g, x => '០១២៣៤៥៦៧៨៩'[x]);
const run = (text, o = {}) => {
  const f = o.font || BODY, z = o.size || SIZE;
  return new TextRun({ text, font: { name: f, eastAsia: f, cs: f }, size: z, sizeComplexScript: z, color: o.color, bold: o.bold, boldComplexScript: o.bold });
};
const head = (text, o = {}) => run(text, { ...o, font: HEAD });
const para = (children, o = {}) => new Paragraph({
  children, alignment: o.align, indent: o.indent,
  spacing: { before: o.before || 0, after: o.after || 0, line: o.line || 360, lineRule: o.exact === false ? LineRuleType.AUTO : LineRuleType.EXACT },
});

function cell(children, width, o = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: BOX,
    margins: { left: 90, right: 90, top: 20, bottom: 20 },
    children: [para(children, { align: o.align, line: 340 })],
  });
}

function header(year) {
  const c1 = 2860, c2 = 5320, c3 = W - c1 - c2;
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [c1, c2, c3],
    borders: { ...NB, insideHorizontal: NONE, insideVertical: NONE },
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: c1, type: WidthType.DXA }, borders: NB, children: [
        para([new ImageRun({ type: 'png', data: EMBLEM, transformation: { width: 104, height: 135 } })], { align: AlignmentType.CENTER, line: 2080, before: 0 }),
        para([head('មន្ទីរពេទ្យ ហ្លួង ម៉ែ', { color: BLUE, size: 24 })], { align: AlignmentType.CENTER, line: 460 })] }),
      new TableCell({ width: { size: c2, type: WidthType.DXA }, borders: NB, children: [
        para([head('ព្រះរាជាណាចក្រកម្ពុជា', { color: BLUE, size: 26 })], { align: AlignmentType.CENTER, line: 480 }),
        para([head('ជាតិ  សាសនា  ព្រះមហាក្សត្រ', { color: BLUE, size: 26 })], { align: AlignmentType.CENTER, line: 480 }),
        para([new ImageRun({ type: 'png', data: ORN, transformation: { width: 110, height: 8 } })], { align: AlignmentType.CENTER, line: 320 })] }),
      new TableCell({ width: { size: c3, type: WidthType.DXA }, borders: NB, children: [para([run('')])] }),
    ] })],
  });
}

async function buildChecklistDocx(data) {
  const d = data || {};
  const items = Array.from({ length: 9 }, (_, i) => (d.items && d.items[i]) || {});
  const year = /^\d{4}$/.test(s(d.year)) ? s(d.year) : String(new Date().getFullYear() + 1);
  const out = [header(year)];

  out.push(para([head('បញ្ជីរាយឈ្មោះឯកសារត្រូវប្រគល់ជូនការិយាល័យរដ្ឋបាល និងធនធានមនុស្ស', { size: 24 })], { align: AlignmentType.CENTER, before: 600, line: 480 }));
  out.push(para([run(`(សម្រាប់មន្ត្រីជាប់កិច្ចសន្យាមន្ទីរពេទ្យស្នើសុំបន្តកិច្ចសន្យាការងារឆ្នាំ${kh(year)})`)], { align: AlignmentType.CENTER, line: 420, after: 160 }));

  // table: ល.រ | បរិយាយ | មាន | គ្មាន | មូលហេតុដែលខ្វះឯកសារ | បញ្ជាក់ថ្ងៃខែឆ្នាំសងឯកសារ
  const cw = [650, 3860, 630, 640, 2610, 2786];
  const C = AlignmentType.CENTER;
  const hdr = new TableRow({ height: { value: 500, rule: HeightRule.ATLEAST }, children:
    ['ល.រ', 'បរិយាយ', 'មាន', 'គ្មាន', 'មូលហេតុដែលខ្វះឯកសារ', 'បញ្ជាក់ថ្ងៃខែឆ្នាំសងឯកសារ'].map((t, i) => cell([head(t, { size: 20 })], cw[i], { align: C })) });
  const tick = on => (on ? [run('✓', { font: 'Segoe UI Symbol', size: 26 })] : [run('')]);
  const rows = ITEMS.map((t, i) => {
    const it = items[i];
    return new TableRow({ height: { value: i >= 7 ? 740 : 485, rule: HeightRule.ATLEAST }, cantSplit: true, children: [
      cell([run(kh(i + 1))], cw[0], { align: C }),
      cell([run(t)], cw[1]),
      cell(tick(it.has === 'yes'), cw[2], { align: C }),
      cell(tick(it.has === 'no'), cw[3], { align: C }),
      cell([run(s(it.reason), { size: 20 })], cw[4]),
      cell([run(s(it.date), { size: 20 })], cw[5], { align: C }),
    ] });
  });
  out.push(new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cw, rows: [hdr, ...rows],
    borders: { top: LINE, bottom: LINE, left: LINE, right: LINE, insideHorizontal: LINE, insideVertical: LINE } }));

  // notes
  out.push(para([run('បញ្ជាក់:')], { indent: { left: 350 }, before: 520, line: 420, after: 80 }));
  for (const n of NOTES) {
    out.push(new Paragraph({ children: [run('-\t' + n)], alignment: AlignmentType.BOTH,
      indent: { left: 1080, hanging: 350 }, tabStops: [{ type: 'left', position: 1080 }],
      spacing: { before: 0, after: 60, line: 390, lineRule: LineRuleType.EXACT } }));
  }

  // signature
  out.push(para([head('ហត្ថលេខា និងឈ្មោះ', { size: 24 })], { align: AlignmentType.RIGHT, indent: { right: 450 }, before: 700, line: 480 }));
  if (s(d.name)) out.push(para([run(s(d.name))], { align: AlignmentType.RIGHT, indent: { right: 450 }, before: 900, line: 420 }));

  const doc = new Document({
    creator: 'Luang Mè Hospital HR system', title: 'បញ្ជីរាយឈ្មោះឯកសារ ' + s(d.name),
    styles: { default: { document: { run: { font: BODY, size: SIZE } } } },
    sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: MARGIN } }, children: out }],
  });
  return Packer.toBuffer(doc);
}

module.exports = { buildChecklistDocx, CHECKLIST_ITEMS: ITEMS };
