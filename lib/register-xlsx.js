// Builds the registers of outgoing and incoming letters as Excel files, in the same form as the Word files
// (lib/register-docx.js, which also explains the input). An .xlsx file is a zip of a few XML parts, written here directly.
'use strict';
const JSZip = require('jszip');
const { FORMS, HEAD_FILL, BODY, HEAD, ORN, MINISTRY, NATION, kh } = require('./register-docx');

const xml = v => String(v ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/\r\n?/g, '\n')
  .replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const col = i => 'ABCDEFGH'[i];

const font = (name, size, u) => `<font>${u ? '<u/>' : ''}<sz val="${size}"/><color rgb="FF000000"/><name val="${name}"/></font>`;
const xf = (f, o = {}) => `<xf numFmtId="${o.fmt || 0}" fontId="${f}" fillId="${o.fill || 0}" borderId="${o.box ? 1 : 0}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="${o.left ? 'left' : 'center'}" vertical="center"${o.box ? ' wrapText="1"' : ''}${o.indent ? ` indent="${o.indent}"` : ''}/></xf>`;
// cell styles, by position in the list below
const S = { cell: 1, text: 2, date: 3, headMuol: 4, headPlain: 5, ministry: 6, titleMuol: 7, titlePlain: 8, ministryLeft: 9 };
const line = s => `<${s} style="thin"><color rgb="FF000000"/></${s}>`;
const STYLES = `${DECL}<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="d/m/yy"/></numFmts>
<fonts count="7">${font('Calibri', 11)}${font(BODY, 10)}${font(HEAD, 11)}${font(HEAD, 12, true)}${font(HEAD, 10)}${font(BODY, 11)}${font(BODY, 12, true)}</fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF${HEAD_FILL}"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${['left', 'right', 'top', 'bottom'].map(line).join('')}<diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="10"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xf(1, { box: 1 })}${xf(1, { box: 1, left: 1 })}${xf(1, { box: 1, fmt: 164 })}${xf(4, { box: 1, fill: 2 })}${xf(5, { box: 1, fill: 2 })}${xf(2)}${xf(3)}${xf(6)}${xf(2, { left: 1, indent: 1 })}</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

/** Excel does not fit row heights to wrapped Khmer text by itself, so the number of lines is estimated from the width of the letters. */
function lines(text, twips) {
  const room = twips / 20 - 10;                       // points, less the cell's inner space
  return String(text ?? '').split(/\r\n?|\n/).reduce((n, t) => {
    let w = 0;
    // a consonant written below another one and marks above or below take no width of their own
    for (const c of t.replace(/\u17d2[\u1780-\u17a2]/g, '')) w += /\p{Mn}/u.test(c) ? 0 : /\p{Mc}/u.test(c) ? 4.5 : /[\u1780-\u17ff]/.test(c) ? 7 : 5.8;
    return n + Math.max(1, Math.ceil(w * 1.05 / room));
  }, 0);
}
const serial = d => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(d || ''); return m ? Date.UTC(+m[1], m[2] - 1, +m[3]) / 864e5 + 25569 : null; };

async function buildRegisterXlsx({ form = 'outgoing', title, rows }) {
  const F = FORMS[form], out = form === 'outgoing', last = F.cols.length - 1;
  const sheetRows = [], merges = [];
  const row = (cells, height) => {
    const n = sheetRows.length + 1;
    sheetRows.push(`<row r="${n}" ht="${height}" customHeight="1">${cells.map(([i, v, s]) => typeof v === 'number'
      ? `<c r="${col(i)}${n}" s="${s}"><v>${v}</v></c>`
      : `<c r="${col(i)}${n}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`).join('')}</row>`);
    return n;
  };
  /** One line of text across several columns. */
  const across = (text, from, to, style, height) => { const n = row([[from, text, style]], height); merges.push(`${col(from)}${n}:${col(to)}${n}`); };

  if (out) {
    for (const t of NATION) across(t, 3, last, S.ministry, 23);
    row([], 14);                                       // the ornament stands here
    for (const t of MINISTRY) across(t, 0, 1, S.ministry, 23);
    across(title, 0, last, S.titleMuol, 34);
  } else {
    row([], 34);
    for (const t of MINISTRY) across(t, 0, 1, S.ministryLeft, 23);
    across(title, 2, 3, S.titlePlain, 28);
  }
  const head = row(F.titles.map((t, i) => [i, t, out ? S.headMuol : S.headPlain]), 24);
  rows.forEach((r, i) => {
    const cells = out
      ? [r.no, r.subject, r.recipient, r.copies ? kh(r.copies) + 'ច្បាប់' : '', serial(r.date) ?? '']
      : [r.no, r.subject, r.sender];
    const n = Math.max(1, ...cells.map((v, k) => typeof v === 'number' ? 1 : lines(v, F.cols[k + 1])));
    row([kh(i + 1), ...cells].map((v, k) => [k, v, k === 2 ? S.text : typeof v === 'number' ? S.date : S.cell]), Math.min(409, Math.max(28, n * 19 + 6)));
  });

  const widths = F.cols.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${((w / 15 - 5) / 7).toFixed(2)}" customWidth="1"/>`).join('');
  const name = out ? 'លិខិតចេញ' : 'លិខិតចូល';
  const rels = list => `${DECL}<Relationships xmlns="${PKG}/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `${DECL}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${out ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : ''}</Types>`);
  zip.file('_rels/.rels', rels([['rId1', 'officeDocument', 'xl/workbook.xml']]));
  zip.file('xl/workbook.xml', `${DECL}<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">'${name}'!$${head}:$${head}</definedName></definedNames></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']]));
  zip.file('xl/styles.xml', STYLES);
  // A4 landscape, as wide as the page, with the blue heading repeated on every page
  zip.file('xl/worksheets/sheet1.xml', `${DECL}<worksheet xmlns="${NS}" xmlns:r="${REL}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${widths}</cols><sheetData>${sheetRows.join('')}</sheetData><mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.45" right="0.45" top="0.48" bottom="0.42" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>${out ? '<drawing r:id="rId1"/>' : ''}</worksheet>`);
  if (out) {
    const pt = 12700, w = 68, left = (F.cols.slice(3).reduce((a, b) => a + b, 0) / 20 - w) / 2;   // centred under the national heading
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels([['rId1', 'drawing', '../drawings/drawing1.xml']]));
    zip.file('xl/drawings/_rels/drawing1.xml.rels', rels([['rId1', 'image', '../media/ornament.png']]));
    zip.file('xl/drawings/drawing1.xml', `${DECL}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>${Math.round(left * pt)}</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>${3 * pt}</xdr:rowOff></xdr:from><xdr:ext cx="${w * pt}" cy="${Math.round(4.1 * pt)}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Ornament"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * pt}" cy="${Math.round(4.1 * pt)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`);
    zip.file('xl/media/ornament.png', ORN);
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

module.exports = { buildRegisterXlsx };
