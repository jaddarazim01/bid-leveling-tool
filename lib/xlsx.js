/*
 * Tiny dependency-free .xlsx writer plus the bid leveling workbook layout.
 * Formulas are written with their computed values stored beside them, so the
 * file previews correctly and Excel recalculates on open.
 * Works in the browser (window.XlsxExport) and in Node (module.exports).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.XlsxExport = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- zip (store, no compression) ----------
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function zip(files) {
    const enc = new TextEncoder();
    const parts = [], central = [];
    let offset = 0;
    const u16 = n => [n & 0xFF, (n >>> 8) & 0xFF];
    const u32 = n => [n & 0xFF, (n >>> 8) & 0xFF, (n >>> 16) & 0xFF, (n >>> 24) & 0xFF];
    const DOS_TIME = 0, DOS_DATE = ((2026 - 1980) << 9) | (1 << 5) | 1;
    files.forEach(f => {
      const name = enc.encode(f.name);
      const data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
      const crc = crc32(data);
      const local = [].concat([0x50, 0x4B, 0x03, 0x04], u16(20), u16(0), u16(0), u16(DOS_TIME), u16(DOS_DATE),
        u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0));
      parts.push(Uint8Array.from(local), name, data);
      central.push([].concat([0x50, 0x4B, 0x01, 0x02], u16(20), u16(20), u16(0), u16(0), u16(DOS_TIME), u16(DOS_DATE),
        u32(crc), u32(data.length), u32(data.length), u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(offset)), name);
      offset += local.length + name.length + data.length;
    });
    let cdSize = 0;
    central.forEach(c => { const b = Array.isArray(c) ? Uint8Array.from(c) : c; parts.push(b); cdSize += b.length; });
    parts.push(Uint8Array.from([].concat([0x50, 0x4B, 0x05, 0x06], u16(0), u16(0), u16(files.length), u16(files.length), u32(cdSize), u32(offset), u16(0))));
    const total = parts.reduce((s, p) => s + p.length, 0);
    const out = new Uint8Array(total);
    let pos = 0;
    parts.forEach(p => { out.set(p, pos); pos += p.length; });
    return out;
  }

  // ---------- workbook model ----------
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    // strip characters XML 1.0 does not allow
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  function colName(c) { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  const ref = (r, c) => colName(c) + (r + 1);

  const STYLE_NAMES = ['default', 'title', 'meta', 'legend', 'hdr', 'hdrBidder', 'text', 'textBold', 'code', 'qty', 'money', 'plug',
    'flag', 'note', 'totLabel', 'totMoney', 'lowMoney', 'rank', 'unitPrice', 'section', 'textWrapTop', 'lowLabel'];
  const S = {}; STYLE_NAMES.forEach((n, i) => { S[n] = i; });

  function stylesXml() {
    const fonts = [
      '<font><sz val="10"/><name val="Arial"/></font>',
      '<font><b/><sz val="10"/><name val="Arial"/></font>',
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>',
      '<font><b/><sz val="14"/><color rgb="FF1F3A5F"/><name val="Arial"/></font>',
      '<font><i/><sz val="9"/><color rgb="FF666666"/><name val="Arial"/></font>',
      '<font><sz val="10"/><color rgb="FF0000FF"/><name val="Arial"/></font>',
      '<font><b/><sz val="10"/><color rgb="FF1E6B34"/><name val="Arial"/></font>',
      '<font><sz val="9"/><color rgb="FF9C2A00"/><name val="Arial"/></font>',
      '<font><b/><sz val="11"/><color rgb="FF1F3A5F"/><name val="Arial"/></font>',
    ];
    const fill = rgb => `<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/><bgColor indexed="64"/></patternFill></fill>`;
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>',
      fill('1F3A5F'), fill('FFF2CC'), fill('FDE9E7'), fill('E2F0D9'), fill('F2F2F2'), fill('DCE6F1')];
    const b = 'FFD0D0D0';
    const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>',
      `<border><left style="thin"><color rgb="${b}"/></left><right style="thin"><color rgb="${b}"/></right><top style="thin"><color rgb="${b}"/></top><bottom style="thin"><color rgb="${b}"/></bottom><diagonal/></border>`];
    // [font, fill, border, numFmt, align]
    const X = {
      default: [0, 0, 0, 0, ''], title: [3, 0, 0, 0, ''], meta: [0, 0, 0, 0, ''], legend: [4, 0, 0, 0, ''],
      hdr: [2, 2, 1, 0, '<alignment horizontal="center" vertical="center" wrapText="1"/>'],
      hdrBidder: [1, 7, 1, 0, '<alignment horizontal="center" vertical="center" wrapText="1"/>'],
      text: [0, 0, 1, 0, '<alignment vertical="top" wrapText="1"/>'], textBold: [1, 0, 1, 0, '<alignment vertical="top" wrapText="1"/>'],
      code: [0, 0, 1, 0, '<alignment vertical="top"/>'], qty: [0, 0, 1, 165, '<alignment vertical="top"/>'],
      money: [0, 0, 1, 164, '<alignment vertical="top"/>'], plug: [5, 3, 1, 164, '<alignment vertical="top"/>'],
      flag: [7, 4, 1, 0, '<alignment vertical="top" wrapText="1"/>'], note: [4, 0, 1, 0, '<alignment vertical="top" wrapText="1"/>'],
      totLabel: [1, 6, 1, 0, '<alignment vertical="center"/>'], totMoney: [1, 6, 1, 164, '<alignment vertical="center"/>'],
      lowMoney: [6, 5, 1, 164, '<alignment vertical="center"/>'], rank: [1, 6, 1, 0, '<alignment horizontal="center" vertical="center"/>'],
      unitPrice: [0, 0, 1, 166, '<alignment vertical="top"/>'], section: [8, 0, 0, 0, ''],
      textWrapTop: [0, 0, 1, 0, '<alignment vertical="top" wrapText="1"/>'], lowLabel: [6, 5, 1, 0, '<alignment horizontal="center" vertical="center"/>'],
    };
    const xfs = STYLE_NAMES.map(n => {
      const [fo, fi, bo, nf, al] = X[n];
      return `<xf numFmtId="${nf}" fontId="${fo}" fillId="${fi}" borderId="${bo}" xfId="0"${nf ? ' applyNumberFormat="1"' : ''}${fo ? ' applyFont="1"' : ''}${fi ? ' applyFill="1"' : ''}${bo ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1">' + al + '</xf>' : '/>'}`;
    });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="3"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0;(&quot;$&quot;#,##0);&quot;-&quot;"/><numFmt numFmtId="165" formatCode="#,##0.##"/><numFmt numFmtId="166" formatCode="&quot;$&quot;#,##0.00"/></numFmts>' +
      `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills>` +
      `<borders count="${borders.length}">${borders.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  }

  class Sheet {
    constructor(name) { this.name = name; this.cells = {}; this.cols = []; this.merges = []; this.heights = {}; this.freeze = null; }
    set(r, c, value, style, formula) {
      (this.cells[r] = this.cells[r] || {})[c] = { v: value, s: S[style || 'default'] || 0, f: formula || null };
      return ref(r, c);
    }
    merge(r1, c1, r2, c2) { this.merges.push(ref(r1, c1) + ':' + ref(r2, c2)); }
    xml() {
      const rows = Object.keys(this.cells).map(Number).sort((a, b) => a - b).map(r => {
        const cs = Object.keys(this.cells[r]).map(Number).sort((a, b) => a - b).map(c => {
          const cell = this.cells[r][c];
          const a = ref(r, c);
          if (cell.f) {
            const v = cell.v === null || cell.v === undefined || cell.v === '' ? '' : `<v>${typeof cell.v === 'number' ? cell.v : esc(cell.v)}</v>`;
            const t = typeof cell.v === 'string' ? ' t="str"' : '';
            return `<c r="${a}" s="${cell.s}"${t}><f>${esc(cell.f)}</f>${v}</c>`;
          }
          if (cell.v === null || cell.v === undefined || cell.v === '') return `<c r="${a}" s="${cell.s}"/>`;
          if (typeof cell.v === 'number') return `<c r="${a}" s="${cell.s}"><v>${cell.v}</v></c>`;
          return `<c r="${a}" s="${cell.s}" t="inlineStr"><is><t xml:space="preserve">${esc(cell.v)}</t></is></c>`;
        }).join('');
        const h = this.heights[r] ? ` ht="${this.heights[r]}" customHeight="1"` : '';
        return `<row r="${r + 1}"${h}>${cs}</row>`;
      }).join('');
      const cols = this.cols.length ? '<cols>' + this.cols.map((w, i) => w ? `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>` : '').join('') + '</cols>' : '';
      const pane = this.freeze ? `<sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane xSplit="${this.freeze.c}" ySplit="${this.freeze.r}" topLeftCell="${ref(this.freeze.r, this.freeze.c)}" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>`
        : '<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>';
      const merges = this.merges.length ? `<mergeCells count="${this.merges.length}">${this.merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '';
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' + pane + '<sheetFormatPr defaultRowHeight="15"/>' + cols + `<sheetData>${rows}</sheetData>` + merges +
        '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
        '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>';
    }
  }

  function workbook(sheets) {
    const files = [];
    files.push({ name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') + '</Types>' });
    files.push({ name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' });
    files.push({ name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
      sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') + '</sheets>' +
      (sheets.some(s => s.freeze && s.freeze.r) ? '<definedNames>' + sheets.map((s, i) => s.freeze && s.freeze.r ? `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${esc(s.name).replace(/'/g, "''")}'!$1:$${s.freeze.r}</definedName>` : '').join('') + '</definedNames>' : '') +
      '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>' });
    files.push({ name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
      `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` });
    files.push({ name: 'xl/styles.xml', data: stylesXml() });
    sheets.forEach((s, i) => files.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: s.xml() }));
    return zip(files);
  }

  // ---------- leveling workbook ----------
  const SEV_LABEL = { high: 'High', medium: 'Check', info: 'Info' };

  function buildLevelingWorkbook(result, info, Leveling) {
    info = info || {};
    const { items, cells, bidders } = result;
    const ws = new Sheet('Leveling');
    const nB = bidders.length;
    const firstB = 4; // column index of first bidder block
    ws.cols = [9, 46, 11, 7];
    bidders.forEach(() => ws.cols.push(15, 14, 38));

    ws.set(0, 0, 'Bid Leveling: ' + (info.packageName || 'Subcontractor Quotes'), 'title');
    ws.set(1, 0, 'Project: ' + (info.projectName || ''), 'meta');
    ws.set(2, 0, 'Bid date: ' + (info.bidDate || '') + (info.preparedBy ? '    Prepared by: ' + info.preparedBy : ''), 'meta');
    ws.set(3, 0, 'Yellow cells are plug values for scope a bidder excluded or did not address; edit them and the totals recalculate. ' +
      'Adjustments in black are formulas (quantity leveled to the reference quantity at the bidder\'s own unit price).', 'legend');
    ws.merge(3, 0, 3, firstB + nB * 3 - 1);
    ws.heights[3] = 26;

    const H1 = 5, H2 = 6;
    ['Code', 'Scope item', 'Ref qty', 'Unit'].forEach((h, c) => { ws.set(H1, c, h, 'hdr'); ws.set(H2, c, '', 'hdr'); ws.merge(H1, c, H2, c); });
    bidders.forEach((b, i) => {
      const c0 = firstB + i * 3;
      ws.set(H1, c0, b.name, 'hdrBidder'); ws.set(H1, c0 + 1, '', 'hdrBidder'); ws.set(H1, c0 + 2, '', 'hdrBidder');
      ws.merge(H1, c0, H1, c0 + 2);
      ws.set(H2, c0, 'Bid amount', 'hdr'); ws.set(H2, c0 + 1, 'Leveling adj.', 'hdr'); ws.set(H2, c0 + 2, 'Notes / flags', 'hdr');
    });
    ws.freeze = { r: H2 + 1, c: 2 };

    const fmtQty = n => Number(n).toLocaleString('en-US', { maximumFractionDigits: 2 });
    const r0 = H2 + 1;
    items.forEach((it, k) => {
      const r = r0 + k;
      ws.set(r, 0, it.code, 'code');
      ws.set(r, 1, it.description, 'text');
      ws.set(r, 2, it.refQty === null ? (it.unit === 'LS' ? 1 : '') : it.refQty, 'qty');
      ws.set(r, 3, it.unit || '', 'code');
      bidders.forEach((b, i) => {
        const c0 = firstB + i * 3;
        const cell = cells[b.name][it.code];
        const l = cell.line;
        const notes = [];
        if (cell.plugNeeded) {
          ws.set(r, c0, 0, 'money');
          ws.set(r, c0 + 1, cell.plug === null ? '' : cell.plug, 'plug');
          notes.push(cell.status === 'missing' ? 'NOT ADDRESSED in quote. Plug value.' : (cell.status === 'byothers' ? 'BY OTHERS per quote. Plug value.' : 'EXCLUDED per quote. Plug value.'));
          if (l && l.note) notes.push(l.note);
          if (cell.plug === null) notes.push('Plug needed.');
        } else {
          ws.set(r, c0, l.amount, 'money');
          if (cell.qtyAdj) {
            const up = Math.round(l.unitPrice * 10000) / 10000;
            ws.set(r, c0 + 1, cell.qtyAdj, 'money', `ROUND(($C${r + 1}-${l.qty})*${up},2)`);
            notes.push(`Qty ${fmtQty(l.qty)} ${l.unit} vs ref ${fmtQty(it.refQty)}; leveled at $${l.unitPrice.toFixed(2)}/${l.unit}.`);
          } else ws.set(r, c0 + 1, '', 'money');
          if (l.status === 'allowance') notes.push('ALLOWANCE, not a firm price.');
          if (l.mathError) notes.push(`Extension error: calc ${'$' + Math.round(l.mathError.calc).toLocaleString('en-US')}, quote shows ${'$' + Math.round(l.mathError.stated).toLocaleString('en-US')}.`);
          if (l.converted) notes.push(`Quoted ${fmtQty(l.qtyOrig)} ${l.unitOrig} @ $${l.unitPriceOrig.toLocaleString('en-US')}/${l.unitOrig}.`);
          if (l.note && l.status !== 'allowance') notes.push(l.note);
          if (l.note && l.status === 'allowance') notes.push(l.note);
        }
        const flagged = cell.plugNeeded || cell.flags.some(f => f !== 'unit-converted');
        ws.set(r, c0 + 2, notes.join(' '), flagged ? 'flag' : 'note');
      });
      ws.heights[r] = 27;
    });
    const rLast = r0 + items.length - 1;

    // totals
    const rBase = rLast + 2, rAdj = rBase + 1, rLev = rBase + 2, rVar = rBase + 3, rRank = rBase + 4;
    const labels = [[rBase, 'Base bid (as quoted)'], [rAdj, 'Leveling adjustments (plugs + quantity)'], [rLev, 'LEVELED TOTAL'], [rVar, 'Over leveled low'], [rRank, 'Rank (leveled)']];
    labels.forEach(([r, t]) => { ws.set(r, 0, '', 'totLabel'); ws.set(r, 1, t, 'totLabel'); ws.set(r, 2, '', 'totLabel'); ws.set(r, 3, '', 'totLabel'); });
    const levRefs = bidders.map((b, i) => ref(rLev, firstB + i * 3));
    const minLev = Math.min.apply(null, bidders.map(b => b.leveled));
    bidders.forEach((b, i) => {
      const c0 = firstB + i * 3, A = colName(c0), Bc = colName(c0 + 1);
      const adjTotal = Math.round((b.plugTotal + b.qtyAdj) * 100) / 100;
      ws.set(rBase, c0, b.base, 'totMoney', `SUM(${A}${r0 + 1}:${A}${rLast + 1})`);
      ws.set(rAdj, c0, adjTotal, 'totMoney', `SUM(${Bc}${r0 + 1}:${Bc}${rLast + 1})`);
      const isLow = result.recommendedLow && result.recommendedLow.name === b.name;
      ws.set(rLev, c0, b.leveled, isLow ? 'lowMoney' : 'totMoney', `${A}${rBase + 1}+${A}${rAdj + 1}`);
      ws.set(rVar, c0, Math.round((b.leveled - minLev) * 100) / 100, 'totMoney', `${A}${rLev + 1}-MIN(${levRefs.join(',')})`);
      const rankVal = 1 + bidders.filter(o => o.leveled < b.leveled).length;
      ws.set(rRank, c0, rankVal, 'rank', '1+' + levRefs.map(x => `(${x}<${A}${rLev + 1})`).join('+'));
      [rBase, rAdj, rLev, rVar, rRank].forEach(r => { ws.set(r, c0 + 1, '', 'totLabel'); ws.set(r, c0 + 2, '', 'totLabel'); });
      const status = b.complete ? (isLow ? 'RECOMMENDED LOW after leveling' : '') : `${b.plugsMissing} plug value(s) still blank`;
      ws.set(rLev, c0 + 1, status, isLow ? 'lowLabel' : 'totLabel');
      ws.merge(rLev, c0 + 1, rLev, c0 + 2);
    });

    // alternates
    let r = rRank + 2;
    if (result.alternates.length) {
      ws.set(r, 0, 'Alternates (not in leveled totals)', 'section'); r++;
      result.alternates.forEach(a => {
        ws.set(r, 0, a.code, 'code'); ws.set(r, 1, a.description, 'text'); ws.set(r, 2, '', 'code'); ws.set(r, 3, '', 'code');
        bidders.forEach((b, i) => {
          const c0 = firstB + i * 3, l = a.prices[b.name];
          if (l && l.amount !== null) ws.set(r, c0, l.amount, 'money'); else ws.set(r, c0, 'No price', 'flag');
          ws.set(r, c0 + 1, '', 'money');
          ws.set(r, c0 + 2, l ? (l.note || '') : 'Not addressed', l && l.amount !== null ? 'note' : 'flag');
        });
        ws.heights[r] = 27;
        r++;
      });
      r++;
    }

    // qualifications
    ws.set(r, 0, 'Exclusions & qualifications (as written on each quote)', 'section'); r++;
    ws.set(r, 0, '', 'textBold'); ws.set(r, 1, 'Per quote', 'textBold'); ws.set(r, 2, '', 'textBold'); ws.set(r, 3, '', 'textBold');
    let maxLines = 1;
    bidders.forEach((b, i) => {
      const c0 = firstB + i * 3;
      ws.set(r, c0, b.notes.map(n => '• ' + n).join('\n'), 'textWrapTop'); ws.set(r, c0 + 1, '', 'textWrapTop'); ws.set(r, c0 + 2, '', 'textWrapTop');
      ws.merge(r, c0, r, c0 + 2);
      maxLines = Math.max(maxLines, b.notes.length);
    });
    ws.heights[r] = Math.max(15, maxLines * 14 + 4);

    // clarifications
    const cq = new Sheet('Clarifications');
    cq.cols = [26, 5, 110];
    cq.set(0, 0, 'Scope clarification questions to send each bidder', 'title');
    cq.set(1, 0, 'Generated from the flags on the Leveling sheet. Review before sending.', 'legend');
    ['Bidder', '#', 'Question'].forEach((h, c) => cq.set(3, c, h, 'hdr'));
    let rq = 4;
    const qs = Leveling.clarifications(result);
    bidders.forEach(b => {
      (qs[b.name] || []).forEach((q, n) => {
        cq.set(rq, 0, b.name, n === 0 ? 'textBold' : 'text'); cq.set(rq, 1, n + 1, 'code'); cq.set(rq, 2, q, 'text');
        cq.heights[rq] = 27; rq++;
      });
      if (!(qs[b.name] || []).length) { cq.set(rq, 0, b.name, 'textBold'); cq.set(rq, 1, '', 'code'); cq.set(rq, 2, 'No questions.', 'note'); rq++; }
    });
    cq.freeze = { r: 4, c: 0 };

    // flags
    const fs = new Sheet('Flags');
    fs.cols = [24, 9, 42, 8, 90];
    fs.set(0, 0, 'Issues found', 'title');
    ['Bidder', 'Code', 'Scope item', 'Level', 'Issue'].forEach((h, c) => fs.set(2, c, h, 'hdr'));
    let rf = 3;
    const sevOrder = { high: 0, medium: 1, info: 2 };
    result.flags.slice().sort((a, b) => (bidders.findIndex(x => x.name === a.bidder) - bidders.findIndex(x => x.name === b.bidder)) || (sevOrder[a.severity] - sevOrder[b.severity]))
      .forEach(f => {
        const it = items.find(x => x.code === f.code);
        fs.set(rf, 0, f.bidder, 'text'); fs.set(rf, 1, f.code, 'code'); fs.set(rf, 2, it ? it.description : f.code, 'text');
        fs.set(rf, 3, SEV_LABEL[f.severity], f.severity === 'high' ? 'flag' : 'text'); fs.set(rf, 4, f.message, 'text');
        fs.heights[rf] = 27; rf++;
      });
    fs.freeze = { r: 3, c: 0 };

    // normalized lines
    const ls = new Sheet('Bid Lines');
    ls.cols = [24, 9, 46, 10, 8, 12, 12, 8, 12, 14, 11, 40];
    ls.set(0, 0, 'Bid lines, normalized', 'title');
    ls.set(1, 0, 'Each quote line as received, with quantities and unit prices converted to common units (SY and MSF to SF, etc.).', 'legend');
    ['Bidder', 'Code', 'Description (as quoted)', 'Qty (as quoted)', 'Unit', 'Unit price', 'Qty (normalized)', 'Unit', 'Unit price (norm.)', 'Amount', 'Status', 'Note']
      .forEach((h, c) => ls.set(3, c, h, 'hdr'));
    let rl = 4;
    const statusLabel = { included: 'Included', excluded: 'Excluded', byothers: 'By others', allowance: 'Allowance', alternate: 'Alternate' };
    result._quotes.forEach(q => q.lines.concat(q.alternates).forEach(l => {
      ls.set(rl, 0, q.name, 'text'); ls.set(rl, 1, l.code, 'code'); ls.set(rl, 2, l.description, 'text');
      ls.set(rl, 3, l.qtyOrig === null ? '' : l.qtyOrig, 'qty'); ls.set(rl, 4, l.unitOrig, 'code');
      ls.set(rl, 5, l.unitPriceOrig === null ? '' : l.unitPriceOrig, 'unitPrice');
      ls.set(rl, 6, l.qty === null ? '' : l.qty, 'qty'); ls.set(rl, 7, l.unit, 'code');
      ls.set(rl, 8, l.unitPrice === null ? '' : Math.round(l.unitPrice * 10000) / 10000, 'unitPrice');
      ls.set(rl, 9, l.amount === null ? '' : l.amount, 'money');
      ls.set(rl, 10, l.isAlternate ? 'Alternate' + (l.status !== 'included' && l.status !== 'alternate' ? ' (' + statusLabel[l.status] + ')' : '') : statusLabel[l.status] || l.status, 'code');
      ls.set(rl, 11, l.note, 'note');
      rl++;
    }));
    ls.freeze = { r: 4, c: 0 };

    return workbook([ws, cq, fs, ls]);
  }

  return { zip, crc32, Sheet, workbook, buildLevelingWorkbook, colName };
});
