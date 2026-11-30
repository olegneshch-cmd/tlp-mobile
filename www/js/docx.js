/* =====================================================================
   docx.js — генератор файлів Word (.docx) БЕЗ зовнішніх бібліотек.
   .docx — це ZIP-архів з XML-файлами. Тут ми:
     1) будуємо XML документа з простих блоків (заголовок, абзац, таблиця);
     2) пакуємо XML у ZIP (метод STORE, без стиснення) з CRC32.
   Працює офлайн у браузері, в Android/iOS (Capacitor) і в Node.js (тести).
   ===================================================================== */
(function (root) {
  'use strict';

  // ---------- 1. ZIP ----------
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  const utf8 = (s) => new TextEncoder().encode(s);

  // files: [{name: 'word/document.xml', data: 'рядок XML'}]
  function zip(files) {
    const parts = [];
    const central = [];
    let offset = 0;
    for (const f of files) {
      const name = utf8(f.name);
      const data = typeof f.data === 'string' ? utf8(f.data) : f.data;
      const crc = crc32(data);
      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true); // підпис локального заголовка
      local.setUint16(4, 20, true);          // версія
      local.setUint16(6, 0x0800, true);      // прапорець UTF-8
      local.setUint16(8, 0, true);           // метод 0 = STORE
      local.setUint16(10, 0, true);          // час
      local.setUint16(12, 0x21, true);       // дата (1980-01-01)
      local.setUint32(14, crc, true);
      local.setUint32(18, data.length, true);
      local.setUint32(22, data.length, true);
      local.setUint16(26, name.length, true);
      local.setUint16(28, 0, true);
      parts.push(new Uint8Array(local.buffer), name, data);

      const cen = new DataView(new ArrayBuffer(46));
      cen.setUint32(0, 0x02014b50, true);
      cen.setUint16(4, 20, true);
      cen.setUint16(6, 20, true);
      cen.setUint16(8, 0x0800, true);
      cen.setUint16(10, 0, true);
      cen.setUint16(12, 0, true);
      cen.setUint16(14, 0x21, true);
      cen.setUint32(16, crc, true);
      cen.setUint32(20, data.length, true);
      cen.setUint32(24, data.length, true);
      cen.setUint16(28, name.length, true);
      cen.setUint32(42, offset, true);
      central.push(new Uint8Array(cen.buffer), name);
      offset += 30 + name.length + data.length;
    }
    const cenSize = central.reduce((s, a) => s + a.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true);
    end.setUint16(10, files.length, true);
    end.setUint32(12, cenSize, true);
    end.setUint32(16, offset, true);
    const all = parts.concat(central, [new Uint8Array(end.buffer)]);
    const out = new Uint8Array(all.reduce((s, a) => s + a.length, 0));
    let p = 0;
    for (const a of all) { out.set(a, p); p += a.length; }
    return out;
  }

  // ---------- 2. XML-будівельники ----------
  const esc = (s) => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    // прибираємо керівні символи, які ламають XML
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');

  // Один фрагмент тексту з форматуванням. "\n" у тексті → справжній перенос рядка.
  function run(r) {
    if (typeof r === 'string') r = { text: r };
    const pr = [];
    if (r.bold) pr.push('<w:b/>');
    if (r.italic) pr.push('<w:i/>');
    if (r.color) pr.push(`<w:color w:val="${r.color}"/>`);
    if (r.size) pr.push(`<w:sz w:val="${Math.round(r.size * 2)}"/>`);
    const rPr = pr.length ? `<w:rPr>${pr.join('')}</w:rPr>` : '';
    const lines = String(r.text == null ? '' : r.text).split('\n');
    const body = lines.map((l, i) => (i ? '<w:br/>' : '') + `<w:t xml:space="preserve">${esc(l)}</w:t>`).join('');
    return `<w:r>${rPr}${body}</w:r>`;
  }

  const JC = { left: 'left', center: 'center', right: 'right', both: 'both' };

  function para(b) {
    const pPr = [];
    if (b.style) pPr.push(`<w:pStyle w:val="${b.style}"/>`);
    if (b.indent) pPr.push(`<w:ind w:left="${Math.round(b.indent * 1440)}"/>`);
    if (b.align) pPr.push(`<w:jc w:val="${JC[b.align] || 'left'}"/>`);
    const runs = (b.runs || [b.text || '']).map(run).join('');
    return `<w:p>${pPr.length ? `<w:pPr>${pPr.join('')}</w:pPr>` : ''}${runs}</w:p>`;
  }

  // Клітинка: рядок або {text, bold, fill:'RRGGBB', span:N, size, color, align}
  function cell(c, width, isHeader) {
    if (c == null || typeof c !== 'object') c = { text: c == null ? '' : String(c) };
    const tcPr = [`<w:tcW w:w="${width}" w:type="dxa"/>`];
    if (c.span > 1) tcPr.push(`<w:gridSpan w:val="${c.span}"/>`);
    if (c.fill) tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${c.fill}"/>`);
    tcPr.push('<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>');
    const r = { text: c.text, bold: c.bold || isHeader, size: c.size || 10, color: c.color };
    const jc = c.align ? `<w:pPr><w:jc w:val="${JC[c.align]}"/></w:pPr>` : '';
    return `<w:tc><w:tcPr>${tcPr.join('')}</w:tcPr><w:p>${jc}${run(r)}</w:p></w:tc>`;
  }

  // Таблиця: {header:[...], rows:[[...]], widths:[dxa...], totalWidth}
  function table(b, pageInnerWidth) {
    const ncols = Math.max((b.header || []).reduce((s, c) => s + ((c && c.span) || 1), 0),
      ...(b.rows || []).map(r => r.reduce((s, c) => s + ((c && c.span) || 1), 0)), 1);
    const total = b.totalWidth || pageInnerWidth;
    const widths = b.widths || Array(ncols).fill(Math.floor(total / ncols));
    const grid = widths.map(w => `<w:gridCol w:w="${w}"/>`).join('');
    const rowXml = (cells, header) => {
      let col = 0;
      const tcs = cells.map(c => {
        const span = (c && typeof c === 'object' && c.span) || 1;
        const w = widths.slice(col, col + span).reduce((s, x) => s + x, 0);
        col += span;
        return cell(c, w, header);
      }).join('');
      return `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${tcs}</w:tr>`;
    };
    const rows = [];
    if (b.header) rows.push(rowXml(b.header, true));
    for (const r of (b.rows || [])) rows.push(rowXml(r, false));
    return `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${total}" w:type="dxa"/>` +
      `${b.center ? '<w:jc w:val="center"/>' : ''}<w:tblLayout w:type="fixed"/></w:tblPr>` +
      `<w:tblGrid>${grid}</w:tblGrid>${rows.join('')}</w:tbl><w:p/>`;
  }

  // ---------- 3. Збирання документа ----------
  // blocks: [{t:'h1'|'h2', text}, {t:'p', runs:[...], indent, align}, {t:'table', ...}, {t:'pagebreak'}]
  // page: {w, h, landscape, margin} у twips (1 дюйм = 1440)
  const A4 = { w: 11906, h: 16838, margin: 1134 };
  const A3_LANDSCAPE = { w: 23818, h: 16834, margin: 576, landscape: true };

  function buildDocx(blocks, opts) {
    opts = opts || {};
    const page = opts.page || A4;
    const inner = page.w - 2 * page.margin;
    const body = blocks.map(b => {
      switch (b.t) {
        case 'h1': return para({ style: 'Heading1', text: b.text });
        case 'h2': return para({ style: 'Heading2', text: b.text });
        case 'title': return para({ align: 'center', runs: [{ text: b.text, bold: true, size: 16 }] });
        case 'table': return table(b, inner);
        case 'pagebreak': return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
        default: return para(b);
      }
    }).join('');
    const sect = `<w:sectPr><w:pgSz w:w="${page.w}" w:h="${page.h}"${page.landscape ? ' w:orient="landscape"' : ''}/>` +
      `<w:pgMar w:top="${page.margin}" w:right="${page.margin}" w:bottom="${page.margin}" w:left="${page.margin}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
    const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`;

    const font = opts.font || 'Arial';
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:eastAsia="${font}"/><w:sz w:val="22"/><w:lang w:val="uk-UA"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1976D2"/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="0D47A1"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:after="0"/></w:pPr><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders></w:tblPr></w:style>
</w:styles>`;

    const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>${esc(opts.title || 'TLP')}</dc:title><dc:creator>${esc(opts.author || '')}</dc:creator>
<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`;

    const files = [
      { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>` },
      { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>` },
      { name: 'word/_rels/document.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
      { name: 'word/document.xml', data: documentXml },
      { name: 'word/styles.xml', data: stylesXml },
      { name: 'docProps/core.xml', data: coreXml }
    ];
    return zip(files);
  }

  const api = { buildDocx, zip, crc32, A4, A3_LANDSCAPE };
  root.TLPDocx = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
