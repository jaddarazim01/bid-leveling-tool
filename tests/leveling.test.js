// Run with: node --test tests/
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const L = require('../lib/leveling.js');
const X = require('../lib/xlsx.js');

const sampleCSV = fs.readFileSync(path.join(__dirname, '..', 'data', 'sample-quotes.csv'), 'utf8');
const close = (a, b, msg) => assert.ok(Math.abs(a - b) < 0.01, `${msg || ''} expected ${b}, got ${a}`);

test('parseCSV handles quotes, escaped quotes, commas and CRLF', () => {
  const rows = L.parseCSV('Bidder,Description,Total\r\n"Acme, Inc.","5/8"" Type X, L4","$1,200.50"\r\n\r\n');
  assert.equal(rows.length, 1);
  assert.equal(rows[0].bidder, 'Acme, Inc.');
  assert.equal(rows[0].description, '5/8" Type X, L4');
  assert.equal(L.parseNumber(rows[0].total), 1200.5);
});

test('parseNumber reads currency, commas, parentheses negatives and blanks', () => {
  assert.equal(L.parseNumber('$12,345.67'), 12345.67);
  assert.equal(L.parseNumber('(500)'), -500);
  assert.equal(L.parseNumber('-$40'), -40);
  assert.equal(L.parseNumber(''), null);
  assert.equal(L.parseNumber('n/a'), null);
});

test('normalizeUnit converts SY, MSF and squares to SF and keeps LF/EA/LS', () => {
  assert.deepEqual([L.normalizeUnit('SY').unit, L.normalizeUnit('SY').factor], ['SF', 9]);
  assert.deepEqual([L.normalizeUnit('msf').unit, L.normalizeUnit('msf').factor], ['SF', 1000]);
  assert.deepEqual([L.normalizeUnit('Sq. Ft.').unit, L.normalizeUnit('Sq. Ft.').factor], ['SF', 1]);
  assert.equal(L.normalizeUnit('lin ft').unit, 'LF');
  assert.equal(L.normalizeUnit('each').unit, 'EA');
  assert.equal(L.normalizeUnit('Lump Sum').unit, 'LS');
  assert.equal(L.normalizeUnit('bdft').known, false);
});

test('unit conversion keeps the line amount and converts qty and unit price', () => {
  const { quotes } = L.buildQuotes(L.parseCSV('bidder,scope_code,description,qty,unit,unit_price,total\nA,INS,Batts,100,SY,9,900'));
  const l = quotes[0].lines[0];
  assert.equal(l.qty, 900);
  close(l.unitPrice, 1);
  assert.equal(l.amount, 900);
  assert.equal(l.converted, true);
});

test('status words normalize', () => {
  assert.equal(L.normalizeStatus(''), 'included');
  assert.equal(L.normalizeStatus('NIC'), 'excluded');
  assert.equal(L.normalizeStatus('By Others'), 'byothers');
  assert.equal(L.normalizeStatus('Allowance'), 'allowance');
  assert.equal(L.normalizeStatus('Add Alt'), 'alternate');
  assert.equal(L.normalizeStatus('Qualification'), 'note');
});

const small = [
  'bidder,scope_code,description,qty,unit,unit_price,total,status,note',
  'A,GWB,Board,1000,SF,2,2000,,',
  'A,ACT,Ceiling grid,500,SF,1,500,,',
  'A,TAX,Tax,1,LS,100,100,,',
  'B,GWB,Board,1000,SF,1.5,1500,,',
  'B,ACT,Ceiling grid,,,,,By Others,ceilings by others',
  'B,TAX,Tax,1,LS,90,90,,',
  'C,GWB,Board,0.8,MSF,2000,1600,,',
  'C,ACT,Ceiling grid,500,SF,1.2,600,,',
  'C,,Bond excluded,,,,,Note,',
].join('\n');

test('scope gaps: explicit exclusion and silent omission both need plugs', () => {
  const { quotes } = L.buildQuotes(L.parseCSV(small));
  const r = L.level(quotes);
  assert.equal(r.cells.B.ACT.status, 'byothers');
  assert.equal(r.cells.B.ACT.plugNeeded, true);
  assert.equal(r.cells.C.TAX.status, 'missing');
  assert.equal(r.cells.C.TAX.plugNeeded, true);
  assert.equal(r.cells.A.ACT.plugNeeded, false);
  assert.ok(r.flags.some(f => f.bidder === 'B' && f.type === 'scope-excluded'));
  assert.ok(r.flags.some(f => f.bidder === 'C' && f.type === 'scope-missing'));
  assert.deepEqual(quotes[2].notes, ['Bond excluded']);
});

test('no recommended low until every gap has a plug', () => {
  const { quotes } = L.buildQuotes(L.parseCSV(small));
  const r = L.level(quotes);
  assert.equal(r.allComplete, false);
  assert.equal(r.recommendedLow, null);
  assert.equal(r.apparentLow.name, 'B');
  assert.match(L.headline(r), /B has the lowest base bid/);
});

test('reference plug is the average of the other bids, and totals add up', () => {
  const { quotes } = L.buildQuotes(L.parseCSV(small));
  let r = L.level(quotes, { levelQuantities: false });
  assert.equal(r.cells.B.ACT.reference, 550); // (500 + 600) / 2
  assert.equal(r.cells.C.TAX.reference, 95);  // (100 + 90) / 2
  r = L.level(quotes, { levelQuantities: false, plugs: L.referencePlugs(r) });
  const b = Object.fromEntries(r.bidders.map(x => [x.name, x]));
  close(b.A.leveled, 2600);
  close(b.B.base, 1590); close(b.B.plugTotal, 550); close(b.B.leveled, 2140);
  close(b.C.base, 2200); close(b.C.plugTotal, 95); close(b.C.leveled, 2295);
  assert.equal(r.recommendedLow.name, 'B');
  assert.equal(b.A.rank, 3);
  close(b.C.deltaToLow, 155);
});

test('a plug the user types overrides the reference', () => {
  const { quotes } = L.buildQuotes(L.parseCSV(small));
  const r = L.level(quotes, { levelQuantities: false, plugs: { B: { ACT: '$1,500' }, C: { TAX: 95 } } });
  const B = r.bidders.find(x => x.name === 'B');
  close(B.leveled, 3090);
  assert.equal(r.recommendedLow.name, 'C');
});

test('quantity variance is flagged and leveled at the bidder unit price', () => {
  const { quotes } = L.buildQuotes(L.parseCSV(small));
  // C carried 800 SF of board vs 1000 reference (median), at $2.00/SF
  let r = L.level(quotes, { levelQuantities: true });
  assert.ok(r.flags.some(f => f.bidder === 'C' && f.code === 'GWB' && f.type === 'qty-variance'));
  close(r.cells.C.GWB.qtyAdj, 400);
  r = L.level(quotes, { levelQuantities: false });
  close(r.cells.C.GWB.qtyAdj, 0);
  assert.ok(r.flags.some(f => f.bidder === 'C' && f.type === 'qty-variance'), 'still flagged when not leveling');
});

test('extension errors are flagged and the stated amount is kept', () => {
  const { quotes } = L.buildQuotes(L.parseCSV('bidder,scope_code,description,qty,unit,unit_price,total\nA,DR,Frames,86,EA,92,8912\nB,DR,Frames,86,EA,90,7740'));
  const r = L.level(quotes);
  const f = r.flags.find(x => x.type === 'math-error');
  assert.ok(f);
  assert.equal(f.bidder, 'A');
  assert.equal(r.cells.A.DR.amount, 8912);
  assert.equal(quotes[0].lines[0].mathError.diff, 1000);
});

test('alternates stay out of the base and leveled totals', () => {
  const csv = 'bidder,scope_code,description,qty,unit,unit_price,total,status\nA,GWB,Board,1,LS,100,100,\nA,ALT-01,Alternate 1,1,LS,50,50,Alternate\nB,GWB,Board,1,LS,90,90,\nB,ALT-01,Alternate 1,,,,,Alternate';
  const { quotes, errors } = L.buildQuotes(L.parseCSV(csv));
  assert.deepEqual(errors, []);
  const r = L.level(quotes);
  assert.equal(r.items.length, 1);
  close(r.bidders[0].base, 100);
  assert.equal(r.alternates[0].prices.B.amount, null);
});

test('rows without a scope code line up by description', () => {
  const csv = 'bidder,description,total\nA,Daily Cleanup,500\nB,daily cleanup.,450\nB,Lift rental,900';
  const { quotes } = L.buildQuotes(L.parseCSV(csv));
  const r = L.level(quotes);
  assert.equal(r.items.length, 2);
  assert.equal(r.cells.A['daily-cleanup'].plugNeeded, false);
  assert.equal(r.cells.A['lift-rental'].status, 'missing');
});

test('unit mismatch across bidders is flagged instead of compared', () => {
  const csv = 'bidder,scope_code,description,qty,unit,unit_price,total\nA,SOF,Soffits,620,LF,38,23560\nB,SOF,Soffits,1,LS,22000,22000\nC,SOF,Soffits,620,LF,37,22940';
  const { quotes } = L.buildQuotes(L.parseCSV(csv));
  const r = L.level(quotes);
  assert.ok(r.flags.some(f => f.bidder === 'B' && f.type === 'unit-mismatch'));
  assert.equal(r.cells.B.SOF.qtyAdj, 0);
});

test('sample data tells the intended story', () => {
  const { quotes, errors } = L.buildQuotes(L.parseCSV(sampleCSV));
  assert.deepEqual(errors, []);
  let r = L.level(quotes);
  assert.equal(r.apparentLow.name, 'Pine Ridge Drywall');
  assert.equal(r.recommendedLow, null);
  const pr = r.bidders.find(b => b.name === 'Pine Ridge Drywall');
  assert.equal(pr.plugsNeeded, 4); // ACT grid, ACT tile, firestopping, bond
  r = L.level(quotes, { plugs: L.referencePlugs(r) });
  assert.equal(r.recommendedLow.name, 'Summit Wall Systems');
  const types = new Set(r.flags.filter(f => f.bidder === 'Summit Wall Systems').map(f => f.type));
  ['unit-converted', 'qty-variance', 'allowance', 'math-error', 'scope-missing'].forEach(t => assert.ok(types.has(t), t));
  assert.ok(r.bidders.find(b => b.name === 'Pine Ridge Drywall').leveled > r.recommendedLow.leveled);
});

test('addenda acknowledgment is compared across bidders', () => {
  assert.deepEqual([...L.addendaAcknowledged(['Addenda 1 and 2 acknowledged']).nums].sort(), [1, 2]);
  assert.deepEqual([...L.addendaAcknowledged(['Addenda 1-3 acknowledged']).nums].sort(), [1, 2, 3]);
  assert.equal(L.addendaAcknowledged(['Bond excluded']).mentioned, false);
  const { quotes } = L.buildQuotes(L.parseCSV(sampleCSV));
  const r = L.level(quotes);
  const f = r.flags.filter(x => x.type === 'addenda');
  assert.equal(f.length, 1);
  assert.equal(f[0].bidder, 'Summit Wall Systems');
  assert.match(f[0].question, /Addendum 2/);
});

test('xlsx export is a valid zip with the expected parts and correct CRCs', () => {
  const { quotes } = L.buildQuotes(L.parseCSV(sampleCSV));
  let r = L.level(quotes); r = L.level(quotes, { plugs: L.referencePlugs(r) });
  const bytes = X.buildLevelingWorkbook(r, { projectName: 'Test', packageName: 'Drywall', bidDate: '12/16/2026' }, L);
  const buf = Buffer.from(bytes);
  assert.equal(buf.readUInt32LE(0), 0x04034b50);
  // walk local headers and verify each CRC
  let pos = 0; const names = [];
  while (buf.readUInt32LE(pos) === 0x04034b50) {
    const crc = buf.readUInt32LE(pos + 14), size = buf.readUInt32LE(pos + 18), nlen = buf.readUInt16LE(pos + 26);
    const name = buf.slice(pos + 30, pos + 30 + nlen).toString();
    const data = buf.slice(pos + 30 + nlen, pos + 30 + nlen + size);
    assert.equal(X.crc32(data), crc, name);
    names.push(name);
    pos += 30 + nlen + size;
  }
  ['[Content_Types].xml', 'xl/workbook.xml', 'xl/styles.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet4.xml'].forEach(n => assert.ok(names.includes(n), n));
  const sheet1 = names.indexOf('xl/worksheets/sheet1.xml');
  assert.ok(sheet1 >= 0);
});
