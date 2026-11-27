'use strict';
/* Builds .docx and .xlsx files from the block model produced by renderer/export-model.js. */
const docx = require('docx');
const ExcelJS = require('exceljs');

const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink, ImageRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, WidthType, BorderStyle, LevelFormat, ShadingType,
} = docx;

const HEADINGS = [null, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6];
const ALIGN = { left: AlignmentType.LEFT, right: AlignmentType.RIGHT, center: AlignmentType.CENTER, justify: AlignmentType.JUSTIFIED };
const IMG_TYPES = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/jpg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp' };
const MAX_BLOCKS = 200000;

// strip characters that are not allowed in XML 1.0 documents
// eslint-disable-next-line no-control-regex
const XML_BAD = new RegExp('[\\u0000-\\u0008\\u000b\\u000c\\u000e-\\u001f\\ufffe\\uffff]', 'g');
const clean = (s) => String(s == null ? '' : s).replace(XML_BAD, '');

function validate(model) {
  if (!model || typeof model !== 'object' || !Array.isArray(model.sections)) throw new Error('Invalid export data.');
  let n = 0;
  const count = (blocks) => { for (const b of blocks || []) { n++; if (b.t === 'table') for (const r of b.rows || []) for (const c of r) count(c.blocks); } };
  for (const s of model.sections) for (const p of s.pages || []) count(p.blocks);
  if (n > MAX_BLOCKS) throw new Error('This export is too large.');
}

// ---------------------------------------------------------------- DOCX
function runOpts(r) {
  const o = { text: clean(r.text) };
  if (r.b) o.bold = true;
  if (r.i) o.italics = true;
  if (r.u) o.underline = {};
  if (r.s) o.strike = true;
  if (r.sup) o.superScript = true;
  if (r.sub) o.subScript = true;
  if (r.code) { o.font = 'Consolas'; }
  if (r.color && /^[0-9A-F]{6}$/i.test(r.color)) o.color = r.color;
  if (r.bg && /^[0-9A-F]{6}$/i.test(r.bg)) o.shading = { type: ShadingType.CLEAR, fill: r.bg, color: 'auto' };
  return o;
}

function makeRuns(runs, extra) {
  const out = [];
  for (const r of runs) {
    if (r.br) { out.push(new TextRun({ break: 1 })); continue; }
    if (!r.text) continue;
    const o = Object.assign(runOpts(r), extra || {});
    if (r.href && /^(https?:|mailto:|tel:)/i.test(r.href)) {
      out.push(new ExternalHyperlink({ link: r.href, children: [new TextRun(o)] }));
    } else out.push(new TextRun(o));
  }
  return out;
}

function listRef(kind, id) { return kind === 'ol' ? { reference: 'decimal', instance: id } : { reference: 'bullets' }; }

function blockToDocx(b, ctx, headingShift) {
  if (b.t === 'p') {
    const opts = { children: makeRuns(b.runs, b.style === 'pre' ? { font: 'Consolas', size: 20 } : null) };
    if (b.align && ALIGN[b.align]) opts.alignment = ALIGN[b.align];
    const hm = /^h([1-6])$/.exec(b.style);
    if (hm) {
      opts.heading = HEADINGS[Math.min(6, Number(hm[1]) + headingShift)];
    } else if (b.style === 'quote') {
      opts.indent = { left: 540 };
      opts.border = { left: { style: BorderStyle.SINGLE, size: 12, color: 'BBBBBB', space: 8 } };
    } else if (b.style === 'pre') {
      opts.shading = { type: ShadingType.CLEAR, fill: 'F4F4F4', color: 'auto' };
    }
    if (b.list) {
      const l = listRef(b.list.kind, b.list.id);
      opts.numbering = { reference: l.reference, level: Math.min(3, b.list.level), instance: l.instance };
    }
    return [new Paragraph(opts)];
  }
  if (b.t === 'hr') {
    return [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '999999', space: 1 } }, children: [] })];
  }
  if (b.t === 'img') {
    const type = IMG_TYPES[b.mime];
    if (!type) return [new Paragraph({ children: [new TextRun({ text: '[image: format not supported in Word]', italics: true })] })];
    try {
      return [new Paragraph({
        children: [new ImageRun({ type, data: Buffer.from(b.b64, 'base64'), transformation: { width: b.w, height: b.h }, altText: { name: 'image', description: clean(b.alt || 'image'), title: 'image' } })],
      })];
    } catch (_) {
      return [new Paragraph({ children: [new TextRun({ text: '[image could not be exported]', italics: true })] })];
    }
  }
  if (b.t === 'table') {
    const cols = Math.max(...b.rows.map((r) => r.length));
    const border = { style: BorderStyle.SINGLE, size: 4, color: 'BBBBBB' };
    const rows = b.rows.map((r) => {
      const cells = r.slice();
      const children = cells.map((c) => {
        let inner = [];
        for (const nb of c.blocks) inner.push(...blockToDocx(nb, ctx, headingShift));
        if (!inner.length || inner[inner.length - 1] instanceof Table) inner.push(new Paragraph({ children: [] }));
        const o = { children: inner, borders: { top: border, bottom: border, left: border, right: border } };
        if (c.bg && /^[0-9A-F]{6}$/i.test(c.bg)) o.shading = { type: ShadingType.CLEAR, fill: c.bg, color: 'auto' };
        return new TableCell(o);
      });
      while (children.length < cols) children.push(new TableCell({ children: [new Paragraph({ children: [] })] }));
      return new TableRow({ children });
    });
    return [new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } }), new Paragraph({ children: [] })];
  }
  return [];
}

async function buildDocx(model) {
  validate(model);
  const children = [];
  const ctx = {};
  const mode = model.mode;
  children.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun({ text: clean(model.title) })] }));
  let first = true;
  for (const s of model.sections) {
    if (mode === 'notebook' && s.name) {
      children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: !first, children: [new TextRun({ text: clean(s.name) })] }));
    }
    let firstPage = true;
    for (const p of s.pages) {
      if (mode !== 'page') {
        const needBreak = !(firstPage && mode === 'notebook' && s.name) && !(first && firstPage);
        const level = p.level | 0;
        children.push(new Paragraph({
          heading: HEADINGS[Math.min(6, (mode === 'notebook' ? 2 : 1) + 0)],
          pageBreakBefore: needBreak,
          indent: level ? { left: level * 360 } : undefined,
          children: [new TextRun({ text: clean(p.title) })],
        }));
      }
      const shift = mode === 'page' ? 0 : (mode === 'notebook' ? 2 : 1);
      for (const b of p.blocks) children.push(...blockToDocx(b, ctx, shift));
      firstPage = false;
    }
    first = false;
  }
  const bullets = ['•', '◦', '▪', '•'];
  const levels = (fmt, texts) => [0, 1, 2, 3].map((i) => ({
    level: i, format: fmt, text: texts(i), alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 720 + i * 360, hanging: 360 } } },
  }));
  // Every ordered list gets its own instance so numbering restarts at 1.
  const doc = new Document({
    creator: 'Notebook',
    title: clean(model.title),
    styles: { default: { document: { run: { font: 'Calibri', size: 22 } } } },
    numbering: {
      config: [
        { reference: 'bullets', levels: levels(LevelFormat.BULLET, (i) => bullets[i]) },
        { reference: 'decimal', levels: levels(LevelFormat.DECIMAL, (i) => '%' + (i + 1) + '.') },
      ],
    },
    sections: [{ children }],
  });
  return Packer.toBuffer(doc);
}

// ---------------------------------------------------------------- XLSX
const COLS = 8;
const COL_W = 16;

function runsPlain(runs) {
  let out = '';
  for (const r of runs) {
    if (r.br) { out += '\n'; continue; }
    out += r.text;
    if (r.href && r.href !== r.text && /^https?:/i.test(r.href)) out += ' (' + r.href + ')';
  }
  return out;
}
function blocksPlain(blocks) {
  return blocks.map((b) => {
    if (b.t === 'p') {
      const pre = b.list ? '  '.repeat(b.list.level) + (b.list.kind === 'ol' ? b.list.n + '. ' : '• ') : '';
      return pre + runsPlain(b.runs);
    }
    if (b.t === 'table') return b.rows.map((r) => r.map((c) => blocksPlain(c.blocks).replace(/\n+/g, ' ')).join('  |  ')).join('\n');
    if (b.t === 'img') return '[image]';
    return '';
  }).filter((x) => x !== '').join('\n');
}
function richText(runs, prefix) {
  const parts = [];
  if (prefix) parts.push({ text: prefix });
  for (const r of runs) {
    if (r.br) { parts.push({ text: '\n' }); continue; }
    if (!r.text) continue;
    const font = { name: r.code ? 'Consolas' : 'Calibri', size: 11 };
    if (r.b) font.bold = true;
    if (r.i) font.italic = true;
    if (r.u) font.underline = true;
    if (r.s) font.strike = true;
    if (r.color && /^[0-9A-F]{6}$/i.test(r.color)) font.color = { argb: 'FF' + r.color.toUpperCase() };
    let text = clean(r.text);
    if (r.href && r.href !== r.text && /^https?:/i.test(r.href)) text += ' (' + r.href + ')';
    parts.push({ text, font });
  }
  return parts.length ? { richText: parts } : '';
}
const estLines = (text, width) => text.split('\n').reduce((n, ln) => n + Math.max(1, Math.ceil(ln.length / width)), 0);

function sheetName(title, used) {
  let base = clean(title).replace(/[\\/?*[\]:]/g, ' ').replace(/^'+|'+$/g, '').trim().slice(0, 31) || 'Page';
  let name = base;
  let i = 2;
  while (used.has(name.toLowerCase())) { const suf = ' (' + i++ + ')'; name = base.slice(0, 31 - suf.length) + suf; }
  used.add(name.toLowerCase());
  return name;
}

function writePage(wb, ws, page) {
  for (let c = 1; c <= COLS; c++) ws.getColumn(c).width = COL_W;
  let row = 1;
  const t = ws.getCell(row, 1);
  t.value = clean(page.title);
  t.font = { name: 'Calibri', size: 16, bold: true };
  ws.mergeCells(row, 1, row, COLS);
  ws.getRow(row).height = 26;
  row += 2;

  const mergedRow = (r) => ws.mergeCells(r, 1, r, COLS);
  const putBlocks = (blocks) => {
    for (const b of blocks) {
      if (b.t === 'p') {
        if (!b.runs.length && !b.list) { row++; continue; }
        const isH = /^h[1-6]$/.test(b.style);
        const prefix = b.list ? '  '.repeat(b.list.level) + (b.list.kind === 'ol' ? b.list.n + '. ' : '• ') : '';
        const cell = ws.getCell(row, 1);
        const runs = isH ? b.runs.map((r) => Object.assign({}, r, { b: true })) : b.runs;
        cell.value = richText(runs, prefix);
        cell.alignment = { wrapText: true, vertical: 'top', horizontal: b.align && ['left', 'right', 'center'].includes(b.align) ? b.align : undefined };
        if (isH) cell.font = { name: 'Calibri', size: Math.max(11, 17 - Number(b.style[1]) * 1.5), bold: true };
        mergedRow(row);
        const plain = prefix + runsPlain(b.runs);
        ws.getRow(row).height = Math.max(15, estLines(plain, COLS * COL_W * 1.05) * 15);
        row++;
      } else if (b.t === 'hr') {
        const c = ws.getCell(row, 1);
        c.border = { bottom: { style: 'thin', color: { argb: 'FF999999' } } };
        mergedRow(row);
        row++;
      } else if (b.t === 'img') {
        const ext = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif' }[b.mime];
        if (!ext) { ws.getCell(row, 1).value = '[image: format not supported in Excel]'; row++; continue; }
        try {
          const id = wb.addImage({ base64: b.b64, extension: ext });
          ws.addImage(id, { tl: { col: 0, row: row - 1 }, ext: { width: b.w, height: b.h } });
          row += Math.ceil(b.h / 20) + 1;
        } catch (_) { ws.getCell(row, 1).value = '[image could not be exported]'; row++; }
      } else if (b.t === 'table') {
        const startRow = row;
        for (const r of b.rows) {
          let h = 15;
          r.forEach((c, ci) => {
            const cell = ws.getCell(row, ci + 1);
            const text = blocksPlain(c.blocks);
            cell.value = clean(text);
            cell.alignment = { wrapText: true, vertical: 'top' };
            cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
            if (c.bg && /^[0-9A-F]{6}$/i.test(c.bg)) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + c.bg } };
            h = Math.max(h, estLines(text, COL_W * 1.05) * 15);
          });
          ws.getRow(row).height = Math.min(h, 400);
          row++;
        }
        if (row === startRow) row++;
        row++;
      }
    }
  };
  putBlocks(page.blocks);
}

async function buildXlsx(model) {
  validate(model);
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Notebook';
  wb.title = clean(model.title);
  const used = new Set();
  const multi = model.mode !== 'page';
  const toc = multi ? wb.addWorksheet(sheetName('Contents', used)) : null;
  const entries = [];
  for (const s of model.sections) {
    for (const p of s.pages) {
      const name = sheetName(p.title, used);
      const ws = wb.addWorksheet(name);
      writePage(wb, ws, p);
      entries.push({ section: s.name, page: p, sheet: name });
    }
  }
  if (toc) {
    toc.getColumn(1).width = 30;
    toc.getColumn(2).width = 60;
    const h = toc.getCell(1, 1);
    h.value = clean(model.title);
    h.font = { name: 'Calibri', size: 16, bold: true };
    toc.getRow(3).values = ['Section', 'Page'];
    toc.getRow(3).font = { bold: true };
    entries.forEach((e, i) => {
      const r = 4 + i;
      toc.getCell(r, 1).value = clean(e.section);
      toc.getCell(r, 2).value = { text: '  '.repeat(e.page.level | 0) + clean(e.page.title), hyperlink: "#'" + e.sheet.replace(/'/g, "''") + "'!A1" };
      toc.getCell(r, 2).font = { color: { argb: 'FF0563C1' }, underline: true };
    });
  }
  if (!wb.worksheets.length) wb.addWorksheet('Empty');
  return Buffer.from(await wb.xlsx.writeBuffer());
}

module.exports = { buildDocx, buildXlsx };
