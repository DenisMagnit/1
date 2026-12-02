// Render the KPI_Comm backup note (JSON blocks from kpi_comm_backup_content.py) to .docx, A4 landscape.
// Usage: node kpi_comm_backup_docx.js content.json out.docx
const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType,
        HeadingLevel, LevelFormat, PageOrientation, BorderStyle, Footer, PageNumber } = require('docx');
const [IN, OUT] = process.argv.slice(2);
const blocks = JSON.parse(fs.readFileSync(IN, 'utf8'));
const LANG = { value: 'ru-RU' };
const run = (text, o = {}) => new TextRun({ text, font: 'Arial', language: LANG, ...o });
const B = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
const borders = { top: B, bottom: B, left: B, right: B };
const children = [];
for (const b of blocks) {
  if (b.t === 'title') children.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [run(b.x)] }));
  else if (b.t === 'h1') children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [run(b.x)] }));
  else if (b.t === 'h2') children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [run(b.x)] }));
  else if (b.t === 'p') children.push(new Paragraph({ spacing: { after: 120 }, children: [run(b.x, { italics: !!b.i, size: 21 })] }));
  else if (b.t === 'ul') for (const [lead, rest] of b.x)
    children.push(new Paragraph({ numbering: { reference: 'bul', level: 0 }, spacing: { after: 80 },
      children: [run(lead, { bold: true, size: 21 }), run(rest, { size: 21 })] }));
  else if (b.t === 'table') {
    const sz = b.small ? 15 : 19, total = b.w.reduce((a, c) => a + c, 0);
    const cell = (text, w, o = {}) => new TableCell({
      width: { size: w, type: WidthType.DXA }, borders,
      shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
      margins: { top: 40, bottom: 40, left: 50, right: 50 },
      children: [new Paragraph({ alignment: o.align || AlignmentType.LEFT, children: [run(String(text), { size: sz, bold: !!o.bold, color: o.color })] })] });
    const isNum = s => /^[−+\-]?[\d\s]+(,\d)?%?( \/ [−+\-]?\d+%)?$|^–$/.test(String(s).trim());
    const rows = [new TableRow({ tableHeader: true, children: b.h.map((h, i) => cell(h, b.w[i], { bold: true, fill: 'F2F2F2', color: 'C00000',
      align: i === 0 || i === b.h.length - 1 && !isNum(b.r[0][i]) ? AlignmentType.LEFT : AlignmentType.CENTER })) })];
    b.r.forEach((r, ri) => rows.push(new TableRow({ cantSplit: true, children: r.map((v, i) => cell(v, b.w[i], {
      bold: b.bold.includes(ri), fill: b.bold.includes(ri) ? 'EDEDED' : undefined,
      align: i > 0 && isNum(v) ? AlignmentType.RIGHT : AlignmentType.LEFT })) })));
    children.push(new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: b.w, rows }));
    children.push(new Paragraph({ spacing: { after: 120 }, children: [] }));
  }
}
const doc = new Document({
  creator: 'FP&A AdTech', title: 'Коммерческие КПЭ: бэкап по числам',
  styles: {
    default: { document: { run: { font: 'Arial', size: 21, language: LANG } } },
    paragraphStyles: [
      { id: 'Title', name: 'Title', basedOn: 'Normal', next: 'Normal', run: { font: 'Arial', size: 36, bold: true, language: LANG }, paragraph: { spacing: { before: 0, after: 160 }, keepNext: true } },
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Arial', size: 28, bold: true, color: 'C00000', language: LANG }, paragraph: { spacing: { before: 300, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: 'Arial', size: 23, bold: true, language: LANG }, paragraph: { spacing: { before: 160, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 360, hanging: 240 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 1000, bottom: 1000, left: 1134, right: 1134 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [run('KPI_Comm_102_1202 — бэкап по числам · стр. ', { size: 16, color: '7F7F7F' }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: '7F7F7F', font: 'Arial' })] })] }) },
    children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(OUT, buf); console.log('saved', OUT); });
