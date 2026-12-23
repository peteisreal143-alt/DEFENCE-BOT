// ============================================================
// src/utils/xlsxBuilder.js
// Builds a real Excel workbook (.xlsx) with NO extra packages (Node's zlib only).
// Google Drive converts an uploaded .xlsx into a Google Sheet and keeps the
// formatting — colours, merged cells, column widths, frozen rows, filters,
// clickable links — so the bot needs no extra Google permission.
//
//   const wb = new Workbook();
//   const ws = wb.addSheet('Overview', { tabColor: '1F2A44', gridlines: false, cols: [4, 30, 12], freeze: { row: 1 } });
//   ws.set(1, 1, 'Title', { bold: true, size: 20, color: 'FFFFFF', bg: '1F2A44' });   // row, column (1-based)
//   ws.set(2, 2, { link: 'https://…', text: 'Click me' }, { color: '2C6FBB', underline: true });
//   ws.merge(1, 1, 1, 8);  ws.rowHeight(1, 38);  ws.filter(3, 1, 20, 8);
//   const buffer = wb.toBuffer();
//
// Style keys: bold, italic, underline, size, color (hex, no #), bg (hex), font,
//   h ('left'|'center'|'right'), v ('top'|'center'|'bottom'), wrap, indent,
//   border (hex colour => thin border on all sides), numFmt ('#,##0', '0', '0.0' ...)
// ============================================================

const zlib = require('zlib');

// ── helpers ──────────────────────────────────────────────────
const esc = s => String(s ?? '')
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')        // illegal in XML
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
const ref = (r, c) => `${colLetter(c)}${r}`;
const safeSheetName = (name, used) => {
  let n = String(name).replace(/[\[\]:*?/\\]/g, ' ').trim().slice(0, 31) || 'Sheet';
  let i = 2, base = n;
  while (used.has(n.toLowerCase())) n = `${base.slice(0, 28)} ${i++}`;
  used.add(n.toLowerCase());
  return n;
};

// ── CRC32 + ZIP (stored by deflate) ──────────────────────────
const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(buf) { let c = 0xFFFFFFFF; for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

function zip(files) {                       // files: [{ name, data:Buffer }]
  const locals = [], centrals = [];
  let offset = 0;
  const dos = new Date(Date.UTC(2026, 0, 1));
  const time = (dos.getUTCHours() << 11) | (dos.getUTCMinutes() << 5), date = ((dos.getUTCFullYear() - 1980) << 9) | ((dos.getUTCMonth() + 1) << 5) | dos.getUTCDate();
  for (const f of files) {
    const name = Buffer.from(f.name, 'utf8'), raw = Buffer.from(f.data), comp = zlib.deflateRawSync(raw), crc = crc32(raw);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6); lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(time, 10); lh.writeUInt16LE(date, 12); lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(comp.length, 18); lh.writeUInt32LE(raw.length, 22);
    lh.writeUInt16LE(name.length, 26); lh.writeUInt16LE(0, 28);
    locals.push(lh, name, comp);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(0x0800, 8); ch.writeUInt16LE(8, 10);
    ch.writeUInt16LE(time, 12); ch.writeUInt16LE(date, 14); ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(comp.length, 20); ch.writeUInt32LE(raw.length, 24);
    ch.writeUInt16LE(name.length, 28); ch.writeUInt32LE(offset, 42);
    centrals.push(ch, name);
    offset += 30 + name.length + comp.length;
  }
  const centralBuf = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(centralBuf.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, centralBuf, end]);
}

// ── Styles registry ──────────────────────────────────────────
class Styles {
  constructor() {
    this.fonts = ['<font><sz val="10"/><color rgb="FF222222"/><name val="Arial"/></font>'];
    this.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    this.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
    this.numFmts = [];                                  // [{id, code}]
    this.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    this.cache = new Map();
  }
  _idx(list, xml) { let i = list.indexOf(xml); if (i < 0) { list.push(xml); i = list.length - 1; } return i; }
  get(style = {}) {
    const key = JSON.stringify(style);
    if (this.cache.has(key)) return this.cache.get(key);
    const argb = h => `FF${String(h).replace('#', '').toUpperCase()}`;
    const font = `<font>${style.bold ? '<b/>' : ''}${style.italic ? '<i/>' : ''}${style.underline ? '<u/>' : ''}<sz val="${style.size || 10}"/><color rgb="${argb(style.color || '222222')}"/><name val="${esc(style.font || 'Arial')}"/></font>`;
    const fill = style.bg ? `<fill><patternFill patternType="solid"><fgColor rgb="${argb(style.bg)}"/><bgColor indexed="64"/></patternFill></fill>` : null;
    const b = style.border ? `<border><left style="thin"><color rgb="${argb(style.border)}"/></left><right style="thin"><color rgb="${argb(style.border)}"/></right><top style="thin"><color rgb="${argb(style.border)}"/></top><bottom style="thin"><color rgb="${argb(style.border)}"/></bottom><diagonal/></border>` : null;
    let numFmtId = 0;
    if (style.numFmt === '#,##0') numFmtId = 3;
    else if (style.numFmt === '0') numFmtId = 1;
    else if (style.numFmt) {
      let nf = this.numFmts.find(x => x.code === style.numFmt);
      if (!nf) { nf = { id: 164 + this.numFmts.length, code: style.numFmt }; this.numFmts.push(nf); }
      numFmtId = nf.id;
    }
    const fontId = this._idx(this.fonts, font), fillId = fill ? this._idx(this.fills, fill) : 0, borderId = b ? this._idx(this.borders, b) : 0;
    const align = `<alignment horizontal="${style.h || 'general'}" vertical="${style.v || 'center'}"${style.wrap ? ' wrapText="1"' : ''}${style.indent ? ` indent="${style.indent}"` : ''}/>`;
    const xf = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"${numFmtId ? ' applyNumberFormat="1"' : ''}>${align}</xf>`;
    const id = this._idx(this.xfs, xf);
    this.cache.set(key, id);
    return id;
  }
  xml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      (this.numFmts.length ? `<numFmts count="${this.numFmts.length}">${this.numFmts.map(n => `<numFmt numFmtId="${n.id}" formatCode="${esc(n.code)}"/>`).join('')}</numFmts>` : '') +
      `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts><fills count="${this.fills.length}">${this.fills.join('')}</fills>` +
      `<borders count="${this.borders.length}">${this.borders.join('')}</borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  }
}

// ── Worksheet ────────────────────────────────────────────────
class Sheet {
  constructor(name, styles, opts = {}) {
    this.name = name; this.styles = styles; this.opts = opts;
    this.cells = new Map(); this.merges = []; this.heights = new Map(); this.autoFilter = null;
  }
  // value: string | number | null | { link, text }
  set(r, c, value, style = {}) { this.cells.set(`${r}:${c}`, { r, c, value, s: this.styles.get(style) }); return this; }
  fill(r1, c1, r2, c2, style) { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (!this.cells.has(`${r}:${c}`)) this.set(r, c, null, style); return this; }
  merge(r1, c1, r2, c2) { this.merges.push(`${ref(r1, c1)}:${ref(r2, c2)}`); return this; }
  rowHeight(r, pts) { this.heights.set(r, pts); return this; }
  filter(r1, c1, r2, c2) { this.autoFilter = `${ref(r1, c1)}:${ref(r2, c2)}`; return this; }

  xml() {
    const o = this.opts;
    const rows = new Map();
    for (const cell of this.cells.values()) { if (!rows.has(cell.r)) rows.set(cell.r, []); rows.get(cell.r).push(cell); }
    for (const r of this.heights.keys()) if (!rows.has(r)) rows.set(r, []);
    const maxC = Math.max(1, ...[...this.cells.values()].map(c => c.c)), maxR = Math.max(1, ...rows.keys());

    const cellXml = ({ r, c, value, s }) => {
      const a = ref(r, c);
      if (value === null || value === undefined || value === '') return `<c r="${a}" s="${s}"/>`;
      if (typeof value === 'number' && Number.isFinite(value)) return `<c r="${a}" s="${s}"><v>${value}</v></c>`;
      if (typeof value === 'object' && value.link) {
        const f = `HYPERLINK("${String(value.link).replace(/"/g, '""')}","${String(value.text ?? value.link).replace(/"/g, '""')}")`;
        return `<c r="${a}" s="${s}" t="str"><f>${esc(f)}</f><v>${esc(value.text ?? value.link)}</v></c>`;
      }
      return `<c r="${a}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
    };

    const sheetData = [...rows.keys()].sort((x, y) => x - y).map(r => {
      const ht = this.heights.get(r);
      const cs = rows.get(r).sort((x, y) => x.c - y.c).map(cellXml).join('');
      return `<row r="${r}"${ht ? ` ht="${ht}" customHeight="1"` : ''}>${cs}</row>`;
    }).join('');

    let pane = '';
    if (o.freeze) {
      const fr = o.freeze.row || 0, fc = o.freeze.col || 0;
      const active = fr && fc ? 'bottomRight' : fr ? 'bottomLeft' : 'topRight';
      pane = `<pane${fc ? ` xSplit="${fc}"` : ''}${fr ? ` ySplit="${fr}"` : ''} topLeftCell="${ref(fr + 1, fc + 1)}" activePane="${active}" state="frozen"/><selection pane="${active}"/>`;
    }
    const cols = (o.cols || []).map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<sheetPr>${o.tabColor ? `<tabColor rgb="FF${o.tabColor}"/>` : ''}<pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:${ref(maxR, maxC)}"/>` +
      `<sheetViews><sheetView workbookViewId="0"${o.gridlines === false ? ' showGridLines="0"' : ''}${o.first ? ' tabSelected="1"' : ''}${o.zoom ? ` zoomScale="${o.zoom}"` : ''}>${pane}</sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="${o.defaultRowHeight || 15}"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${sheetData}</sheetData>` +
      (this.autoFilter ? `<autoFilter ref="${this.autoFilter}"/>` : '') +
      (this.merges.length ? `<mergeCells count="${this.merges.length}">${this.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '') +
      `<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`;
  }
}

// ── Workbook ─────────────────────────────────────────────────
class Workbook {
  constructor() { this.styles = new Styles(); this.sheets = []; this.used = new Set(); }
  addSheet(name, opts = {}) {
    const sheet = new Sheet(safeSheetName(name, this.used), this.styles, { ...opts, first: this.sheets.length === 0 });
    this.sheets.push(sheet);
    return sheet;
  }
  toBuffer() {
    const n = this.sheets.length;
    const files = [
      { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${this.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>` },
      { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
      { name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${this.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>` },
      { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${this.sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    ];
    // sheets first (so every style they use is registered), then the styles part
    const sheetFiles = this.sheets.map((s, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: s.xml() }));
    files.push({ name: 'xl/styles.xml', data: this.styles.xml() }, ...sheetFiles);
    return zip(files.map(f => ({ name: f.name, data: Buffer.from(f.data, 'utf8') })));
  }
}

module.exports = { Workbook, colLetter, crc32, zip };
