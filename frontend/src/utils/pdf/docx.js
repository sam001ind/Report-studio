/** Writes a Word file (.docx) from the blocks read out of a PDF. */
const xml = (text) =>
  String(text ?? '')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

const run = (text, size, bold) => {
  const half = Math.max(12, Math.min(96, Math.round(size * 2)));
  return `<w:r><w:rPr>${bold ? '<w:b/><w:bCs/>' : ''}<w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr><w:t xml:space="preserve">${xml(text)}</w:t></w:r>`;
};

const paragraph = (text, size = 11, bold = false, extra = '') =>
  `<w:p><w:pPr>${extra}<w:spacing w:after="80"/></w:pPr>${text ? run(text, size, bold) : ''}</w:p>`;

const table = (rows, contentTwips) => {
  const columns = Math.max(...rows.map((r) => r.length));
  const width = Math.floor(contentTwips / columns);
  const border = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`)
    .join('');
  const body = rows
    .map((row) => {
      const cells = [];
      for (let c = 0; c < columns; c++) {
        cells.push(`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p>${row[c] ? run(row[c], 9, false) : ''}</w:p></w:tc>`);
      }
      return `<w:tr>${cells.join('')}</w:tr>`;
    })
    .join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="${width * columns}" w:type="dxa"/><w:tblBorders>${border}</w:tblBorders></w:tblPr><w:tblGrid>${Array.from({ length: columns }, () => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${body}</w:tbl><w:p/>`;
};

/** Joins the lines of one paragraph: same size, and the line before did not end a sentence early. */
const toParagraphs = (blocks, pageWidth) => {
  const out = [];
  for (const b of blocks) {
    const last = out[out.length - 1];
    if (
      b.type === 'line' && last?.type === 'line' &&
      Math.abs(last.size - b.size) < 0.6 && last.bold === b.bold &&
      b.y - last.y < b.size * 1.7 &&
      last.lastLength * b.size * 0.5 > pageWidth * 0.55
    ) {
      last.text = last.text.endsWith('-') ? last.text.slice(0, -1) + b.text : `${last.text} ${b.text}`;
      last.y = b.y;
      last.lastLength = b.text.length;
    } else out.push(b.type === 'line' ? { ...b, lastLength: b.text.length } : b);
  }
  return out;
};

export const writeDocx = async (pages) => {
  const { default: JSZip } = await import('jszip');
  const first = pages[0] || { width: 595, height: 842 };
  const twips = (pt) => Math.round(pt * 20);
  const margin = 1000;
  const contentTwips = twips(first.width) - margin * 2;
  const body = pages
    .map((page, i) => {
      const parts = toParagraphs(page.blocks, page.width).map((b) =>
        b.type === 'table' ? table(b.rows, contentTwips) : paragraph(b.text, b.size, b.bold)
      );
      return (i > 0 ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' : '') + parts.join('');
    })
    .join('');
  const landscape = first.width > first.height ? ' w:orient="landscape"' : '';
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `${head}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  zip.file(
    '_rels/.rels',
    `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  zip.file(
    'word/_rels/document.xml.rels',
    `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
  );
  zip.file(
    'word/styles.xml',
    `${head}<w:styles ${ns}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Nirmala UI"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
  );
  zip.file(
    'word/document.xml',
    `${head}<w:document ${ns}><w:body>${body}<w:sectPr><w:pgSz w:w="${twips(first.width)}" w:h="${twips(first.height)}"${landscape}/><w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`
  );
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
};
