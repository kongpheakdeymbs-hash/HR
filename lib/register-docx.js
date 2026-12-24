// Builds the registers of outgoing (តារាងលិខិតចេញ) and incoming letters (តារាងលិខិតចូល) as Word files, laid out like the hospital's own lists.
// Input: { title, rows }. Outgoing rows: { no, subject, recipient, copies, date: 'YYYY-MM-DD' }; incoming rows: { no, subject, sender }.
'use strict';
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  AlignmentType, VerticalAlign, HeightRule, ImageRun, ShadingType, UnderlineType, PageOrientation,
} = require('docx');

const BODY = 'Khmer OS Siemreap', HEAD = 'Khmer OS Muol Light';
const SIZE = 20;                                       // 10 pt
const MARGIN = { top: 700, bottom: 600, left: 650, right: 650 };
const W = 16838 - MARGIN.left - MARGIN.right;          // A4 landscape
const HEAD_FILL = '95B3DE';
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NB = { top: NONE, bottom: NONE, left: NONE, right: NONE };
const LINE = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
const BOX = { top: LINE, bottom: LINE, left: LINE, right: LINE };
const ORN = fs.readFileSync(path.join(__dirname, 'form-assets', 'ornament.png'));
const MINISTRY = ['ក្រសួងសុខាភិបាល', 'មន្ទីរពេទ្យ ហ្លួង ម៉ែ'], NATION = ['ព្រះរាជាណាចក្រកម្ពុជា', 'ជាតិ  សាសនា  ព្រះមហាក្សត្រ'];
const C = AlignmentType.CENTER, UNDERLINE = { underline: { type: UnderlineType.SINGLE } };

const kh = n => String(n).replace(/\d/g, x => '០១២៣៤៥៦៧៨៩'[x]);
/** 2026-01-05 -> 5/1/26, as on the paper list. */
const shortDate = d => { const m = /^\d\d(\d\d)-(\d\d)-(\d\d)$/.exec(d || ''); return m ? `${+m[3]}/${+m[2]}/${m[1]}` : ''; };
const font = (f, size) => ({ font: { name: f, eastAsia: f, cs: f }, size, sizeComplexScript: size });
/** Text with its line breaks kept. */
const runs = (text, f = BODY, size = SIZE, o = {}) => String(text ?? '').split(/\r?\n/).map((t, i) => new TextRun({ text: t, break: i ? 1 : 0, ...font(f, size), ...o }));
const para = (children, o = {}) => new Paragraph({ children, alignment: o.align, spacing: { before: o.before || 0, after: o.after || 0 } });
const cell = (children, width, o = {}) => new TableCell({
  width: { size: width, type: WidthType.DXA }, borders: o.borders || BOX, verticalAlign: VerticalAlign.CENTER,
  shading: o.fill ? { type: ShadingType.CLEAR, color: 'auto', fill: o.fill } : undefined,
  margins: { left: 80, right: 80, top: 30, bottom: 30 }, children });

/** Column widths keep the proportions of the paper lists. */
const FORMS = {
  outgoing: {
    cols: [845, 2300, 5175, 3745, 1340, W - 13405], titles: ['ល/រ', 'លេខលិខិត', 'កម្មវត្ថុ', 'កន្លែងទទួល', 'ចំនួន', 'កាលបរិច្ឆេទ'], headFont: HEAD, headSize: SIZE,
    cells: r => [[r.no, C], [r.subject], [r.recipient, C], [r.copies ? kh(r.copies) + 'ច្បាប់' : '', C], [shortDate(r.date), C]],
    top: title => [header(), para(runs(title, HEAD, 24, UNDERLINE), { align: C, before: 60, after: 160 })],
  },
  // the incoming list has no national heading, and its title stands right of the middle in plain letters
  incoming: {
    cols: [745, 2780, 7700, W - 11225], titles: ['ល/រ', 'លេខលិខិត', 'កម្មវត្ថុ', 'មកពី'], headFont: BODY, headSize: 22,
    cells: r => [[r.no, C], [r.subject], [r.sender, C]],
    top: title => [
      new Paragraph({ children: runs(MINISTRY[0], HEAD, 22), alignment: C, spacing: { before: 700 }, indent: { right: W - 2100 } }),
      new Paragraph({ children: runs(MINISTRY[1], HEAD, 22), alignment: C, indent: { right: W - 2100 } }),
      new Paragraph({ children: runs(title, BODY, 24, UNDERLINE), alignment: C, spacing: { after: 120 }, indent: { left: Math.round(W * 0.32) } })],
  },
};

function header() {
  const left = 3400, right = 7400, mid = W - left - right;
  const line = t => para(runs(t, HEAD, 22), { align: C });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [left, mid, right], borders: { ...NB, insideHorizontal: NONE, insideVertical: NONE },
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: left, type: WidthType.DXA }, borders: NB, verticalAlign: VerticalAlign.BOTTOM, children: MINISTRY.map(line) }),
      cell([para([])], mid, { borders: NB }),
      new TableCell({ width: { size: right, type: WidthType.DXA }, borders: NB, children: [...NATION.map(line),
        para([new ImageRun({ type: 'png', data: ORN, transformation: { width: 90, height: 6 } })], { align: C }), para([]), para([])] }),
    ] })],
  });
}

async function buildRegisterDocx({ form = 'outgoing', title, rows }) {
  const F = FORMS[form];
  const top = new TableRow({ tableHeader: true, cantSplit: true, height: { value: 440, rule: HeightRule.ATLEAST },
    children: F.titles.map((t, i) => cell([para(runs(t, F.headFont, F.headSize), { align: C })], F.cols[i], { fill: HEAD_FILL })) });
  const body = rows.map((r, i) => new TableRow({ cantSplit: true, height: { value: 560, rule: HeightRule.ATLEAST },
    children: [[kh(i + 1), C], ...F.cells(r)].map(([t, align], k) => cell([para(runs(t), { align })], F.cols[k])) }));
  const doc = new Document({
    creator: 'Luang Mè Hospital HR system', title,
    styles: { default: { document: { run: font(BODY, SIZE) } } },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: MARGIN } },
      children: [...F.top(title), new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: F.cols, rows: [top, ...body] })],
    }],
  });
  return Packer.toBuffer(doc);
}

// the rest is shared with the Excel version
module.exports = { buildRegisterDocx, FORMS, HEAD_FILL, BODY, HEAD, ORN, MINISTRY, NATION, kh };
