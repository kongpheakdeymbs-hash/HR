// Builds the hospital's "តារាងលិខិតចេញ" (register of outgoing letters) as a Word file, laid out like the hospital's own list.
// Input: { title, rows: [{ no, subject, recipient, copies, date: 'YYYY-MM-DD' }] }.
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
const COLS = [845, 2300, 5175, 3745, 1340, W - 13405]; // same proportions as the paper list
const TITLES = ['ល/រ', 'លេខលិខិត', 'កម្មវត្ថុ', 'កន្លែងទទួល', 'ចំនួន', 'កាលបរិច្ឆេទ'];
const HEAD_FILL = '95B3DE';
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NB = { top: NONE, bottom: NONE, left: NONE, right: NONE };
const LINE = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
const BOX = { top: LINE, bottom: LINE, left: LINE, right: LINE };
const ORN = fs.readFileSync(path.join(__dirname, 'form-assets', 'ornament.png'));
const C = AlignmentType.CENTER;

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

function header() {
  const left = 3400, right = 7400, mid = W - left - right;
  const line = t => para(runs(t, HEAD, 22), { align: C });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [left, mid, right], borders: { ...NB, insideHorizontal: NONE, insideVertical: NONE },
    rows: [new TableRow({ children: [
      new TableCell({ width: { size: left, type: WidthType.DXA }, borders: NB, verticalAlign: VerticalAlign.BOTTOM, children: [line('ក្រសួងសុខាភិបាល'), line('មន្ទីរពេទ្យ ហ្លួង ម៉ែ')] }),
      cell([para([])], mid, { borders: NB }),
      new TableCell({ width: { size: right, type: WidthType.DXA }, borders: NB, children: [line('ព្រះរាជាណាចក្រកម្ពុជា'), line('ជាតិ  សាសនា  ព្រះមហាក្សត្រ'),
        para([new ImageRun({ type: 'png', data: ORN, transformation: { width: 90, height: 6 } })], { align: C }), para([]), para([])] }),
    ] })],
  });
}

async function buildRegisterDocx({ title, rows }) {
  const top = new TableRow({ tableHeader: true, cantSplit: true, height: { value: 440, rule: HeightRule.ATLEAST },
    children: TITLES.map((t, i) => cell([para(runs(t, HEAD), { align: C })], COLS[i], { fill: HEAD_FILL })) });
  const body = rows.map((r, i) => new TableRow({ cantSplit: true, height: { value: 560, rule: HeightRule.ATLEAST }, children: [
    [kh(i + 1), C], [r.no, C], [r.subject], [r.recipient, C], [r.copies ? kh(r.copies) + 'ច្បាប់' : '', C], [shortDate(r.date), C],
  ].map(([t, align], k) => cell([para(runs(t), { align })], COLS[k])) }));
  const doc = new Document({
    creator: 'Luang Mè Hospital HR system', title,
    styles: { default: { document: { run: font(BODY, SIZE) } } },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: MARGIN } },
      children: [header(), para(runs(title, HEAD, 24, { underline: { type: UnderlineType.SINGLE } }), { align: C, before: 60, after: 160 }),
        new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: COLS, rows: [top, ...body] })],
    }],
  });
  return Packer.toBuffer(doc);
}

module.exports = { buildRegisterDocx };
