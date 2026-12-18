/*
 * Bid leveling engine.
 * Parses subcontractor quotes (CSV), normalizes units, lines up scope,
 * flags gaps and discrepancies, and computes leveled (apples-to-apples) totals.
 * Works in the browser (window.Leveling) and in Node (module.exports).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.Leveling = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- CSV ----------
  function parseCSV(text) {
    const rows = [];
    let row = [], field = '', inQuotes = false;
    text = String(text || '').replace(/^\uFEFF/, '');
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (inQuotes) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i++; }
          else inQuotes = false;
        } else field += c;
      } else if (c === '"') inQuotes = true;
      else if (c === ',') { row.push(field); field = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(field); field = '';
        rows.push(row); row = [];
      } else field += c;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    const nonEmpty = rows.filter(r => r.some(v => String(v).trim() !== ''));
    if (!nonEmpty.length) return [];
    const headers = nonEmpty[0].map(h => h.trim().toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, ''));
    return nonEmpty.slice(1).map(r => {
      const o = {};
      headers.forEach((h, idx) => { o[h] = r[idx] !== undefined ? String(r[idx]).trim() : ''; });
      return o;
    });
  }

  function toCSV(rows, headers) {
    const esc = v => {
      const s = v === null || v === undefined ? '' : String(v);
      return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    };
    return [headers.join(',')].concat(rows.map(r => headers.map(h => esc(r[h])).join(','))).join('\n') + '\n';
  }

  // ---------- numbers & units ----------
  function parseNumber(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = String(v).trim();
    if (!s) return null;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.startsWith('-')) { neg = !neg; s = s.slice(1); }
    if (!/^\d*\.?\d+$/.test(s)) return null;
    const n = parseFloat(s);
    return neg ? -n : n;
  }

  // canonical unit -> list of spellings; factor converts the spelled unit into the canonical one
  const UNIT_TABLE = [
    { unit: 'SF', factor: 1, names: ['sf', 'sqft', 'sq ft', 'sq. ft.', 'sq.ft.', 'sq ft.', 'ft2', 'ft²', 's.f.', 'square feet', 'square foot', 'sq feet'] },
    { unit: 'SF', factor: 9, names: ['sy', 'sq yd', 'sq. yd.', 'sqyd', 'yd2', 'square yards', 'square yard', 's.y.'] },
    { unit: 'SF', factor: 1000, names: ['msf', 'm sf', 'mft2', '1000 sf', 'thousand sf', 'm.s.f.'] },
    { unit: 'SF', factor: 100, names: ['sq', 'square', 'squares'] },
    { unit: 'LF', factor: 1, names: ['lf', 'lin ft', 'lin. ft.', 'linear feet', 'linear foot', 'l.f.', 'ft', 'feet'] },
    { unit: 'LF', factor: 1000, names: ['mlf', 'm lf'] },
    { unit: 'EA', factor: 1, names: ['ea', 'each', 'no', 'no.', 'pcs', 'pc', 'unit', 'units'] },
    { unit: 'LS', factor: 1, names: ['ls', 'l.s.', 'lump sum', 'lump', 'lot', 'job'] },
    { unit: 'HR', factor: 1, names: ['hr', 'hrs', 'hour', 'hours', 'mh', 'manhour'] },
  ];
  const UNIT_INDEX = {};
  UNIT_TABLE.forEach(u => u.names.forEach(n => { UNIT_INDEX[n] = { unit: u.unit, factor: u.factor }; }));

  function normalizeUnit(raw) {
    const s = String(raw || '').trim().toLowerCase().replace(/\s+/g, ' ');
    if (!s) return { unit: '', factor: 1, known: false, original: '' };
    const hit = UNIT_INDEX[s] || UNIT_INDEX[s.replace(/\./g, '')];
    if (hit) return { unit: hit.unit, factor: hit.factor, known: true, original: String(raw).trim() };
    return { unit: String(raw).trim().toUpperCase(), factor: 1, known: false, original: String(raw).trim() };
  }

  function normalizeStatus(raw) {
    const s = String(raw || '').trim().toLowerCase();
    if (!s || ['included', 'incl', 'incl.', 'yes', 'y', 'base', 'in'].includes(s)) return 'included';
    if (/^(excl|excluded|exclude|nic|n\.i\.c\.|not included|no|n)$/.test(s)) return 'excluded';
    if (/by others|^bo$|by gc|by owner|others/.test(s)) return 'byothers';
    if (/allow/.test(s)) return 'allowance';
    if (/^alt|alternate|add alt|deduct alt/.test(s)) return 'alternate';
    if (/note|qualif|clarif|exclusion|condition|comment/.test(s)) return 'note';
    return 'included';
  }

  function keyFromDescription(desc) {
    return String(desc || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().replace(/\s+/g, '-').slice(0, 60);
  }

  const round2 = n => Math.round(n * 100) / 100;
  // lower-case a leading capital for use mid-sentence, but leave acronyms (ACT, GWB) alone
  const lcFirst = s => /^[A-Z][a-z]/.test(s) ? s[0].toLowerCase() + s.slice(1) : s;

  // addenda numbers a bidder acknowledges in its notes, e.g. "Addenda 1 and 2 acknowledged", "Addendum #3"
  function addendaAcknowledged(notes) {
    const nums = new Set();
    let mentioned = false;
    (notes || []).forEach(n => {
      const re = /addend(?:a|um)s?\s*((?:#?\s*\d+\s*(?:,|&|and|thru|through|-|to)?\s*)+)/ig;
      let m;
      while ((m = re.exec(n))) {
        mentioned = true;
        const part = m[1];
        const range = part.match(/(\d+)\s*(?:-|thru|through|to)\s*(\d+)/i);
        if (range) for (let k = +range[1]; k <= +range[2] && k - range[1] < 50; k++) nums.add(k);
        (part.match(/\d+/g) || []).forEach(x => nums.add(+x));
      }
    });
    return { mentioned, nums };
  }

  // ---------- build quotes ----------
  function buildQuotes(rows) {
    const errors = [];
    const order = [];
    const byName = {};
    rows.forEach((r, i) => {
      const name = (r.bidder || r.subcontractor || r.company || r.vendor || '').trim();
      if (!name) { errors.push(`Row ${i + 2}: no bidder name.`); return; }
      if (!byName[name]) { byName[name] = { name, lines: [], notes: [], alternates: [] }; order.push(name); }
      const q = byName[name];
      let status = normalizeStatus(r.status);
      const description = r.description || r.item || r.scope || '';
      if (status === 'note') {
        if (description || r.note) q.notes.push([description, r.note].filter(Boolean).join(' — '));
        return;
      }
      const code = (r.scope_code || r.code || r.item_code || '').trim().toUpperCase() || keyFromDescription(description);
      if (!code) { errors.push(`Row ${i + 2} (${name}): no scope code or description.`); return; }
      const isAlternate = status === 'alternate' || /^ALT/.test(code) || /^alternate\b/i.test(description);
      const u = normalizeUnit(r.unit || r.uom);
      const qtyOrig = parseNumber(r.qty || r.quantity);
      const unitPriceOrig = parseNumber(r.unit_price || r.rate || r.price);
      const totalStated = parseNumber(r.total || r.amount || r.extended || r.ext);
      const line = {
        code, description, status, note: r.note || '',
        qtyOrig, unitOrig: u.original, unitPriceOrig, totalStated,
        unit: u.unit, unitKnown: u.known, factor: u.factor,
        qty: qtyOrig === null ? null : round2(qtyOrig * u.factor),
        unitPrice: unitPriceOrig === null ? null : unitPriceOrig / u.factor,
        converted: u.known && u.factor !== 1,
        mathError: null,
      };
      const calc = qtyOrig !== null && unitPriceOrig !== null ? round2(qtyOrig * unitPriceOrig) : null;
      line.isAlternate = isAlternate;
      if (status === 'excluded' || status === 'byothers') line.amount = isAlternate ? null : 0;
      else if (totalStated !== null) line.amount = totalStated;
      else if (calc !== null) line.amount = calc;
      else if (isAlternate) line.amount = null;
      else { line.amount = 0; errors.push(`Row ${i + 2} (${name}, ${description || code}): no total or qty × unit price.`); }
      if (calc !== null && totalStated !== null && status !== 'excluded' && status !== 'byothers') {
        const diff = totalStated - calc;
        if (Math.abs(diff) > Math.max(1, Math.abs(calc) * 0.005)) line.mathError = { calc, stated: totalStated, diff: round2(diff) };
      }
      if (isAlternate) q.alternates.push(line);
      else q.lines.push(line);
    });
    return { quotes: order.map(n => byName[n]), errors };
  }

  function median(arr) {
    const a = arr.slice().sort((x, y) => x - y);
    if (!a.length) return null;
    const m = Math.floor(a.length / 2);
    return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2;
  }

  // ---------- level ----------
  function level(quotes, options) {
    options = Object.assign({ plugs: {}, levelQuantities: true, qtyTolerance: 0.05 }, options || {});
    const plugs = options.plugs || {};

    // scope list in first-seen order
    const items = [];
    const itemIdx = {};
    quotes.forEach(q => q.lines.forEach(l => {
      if (!(l.code in itemIdx)) { itemIdx[l.code] = items.length; items.push({ code: l.code, description: l.description }); }
    }));

    // reference unit & quantity per item
    items.forEach(it => {
      const lines = quotes.map(q => q.lines.find(l => l.code === it.code)).filter(Boolean);
      const unitCounts = {};
      lines.forEach(l => { if (l.unit) unitCounts[l.unit] = (unitCounts[l.unit] || 0) + 1; });
      let refUnit = '', best = 0;
      lines.forEach(l => { if (l.unit && unitCounts[l.unit] > best) { best = unitCounts[l.unit]; refUnit = l.unit; } });
      it.unit = refUnit;
      const qtys = lines.filter(l => l.unit === refUnit && l.qty && (l.status === 'included' || l.status === 'allowance')).map(l => l.qty);
      it.refQty = refUnit && refUnit !== 'LS' && qtys.length ? median(qtys) : null;
    });

    const flags = [];
    const addFlag = (bidder, code, type, severity, message, question) => flags.push({ bidder, code, type, severity, message, question });
    const money = n => '$' + Math.round(n).toLocaleString('en-US');
    const fmtQty = n => Number(n).toLocaleString('en-US', { maximumFractionDigits: 2 });

    // cells
    const cells = {}; // cells[bidder][code]
    quotes.forEach(q => {
      cells[q.name] = {};
      items.forEach(it => {
        const line = q.lines.find(l => l.code === it.code) || null;
        const cell = { line, status: line ? line.status : 'missing', amount: line ? line.amount : 0, qtyAdj: 0, plugNeeded: false, plug: null, flags: [] };
        const desc = it.description;
        const d = lcFirst(desc);
        const f = (type, sev, msg, ques) => { addFlag(q.name, it.code, type, sev, msg, ques); cell.flags.push(type); };

        if (!line) {
          cell.plugNeeded = true;
          f('scope-missing', 'high', `${desc} is not addressed in the quote.`,
            `${desc} isn't listed in your quote. Please confirm whether it is included in your base bid, and if not, provide a price to add it.`);
        } else if (line.status === 'excluded' || line.status === 'byothers') {
          cell.plugNeeded = true;
          const how = line.status === 'byothers' ? 'carried as "by others"' : 'excluded';
          f('scope-excluded', 'high', `${desc} is ${how}${line.note ? ` (${line.note})` : ''}.`,
            `Your quote lists ${d} as ${line.status === 'byothers' ? 'by others' : 'excluded'}. It is part of this bid package's scope. Please confirm, or provide an add price to include it.`);
        } else {
          if (line.status === 'allowance') {
            f('allowance', 'medium', `${desc} is carried as a ${money(line.amount)} allowance, not a firm price.`,
              `${desc} is carried as a ${money(line.amount)} allowance. Please confirm what it covers and give a firm price if you can.`);
          }
          if (line.mathError) {
            const m = line.mathError;
            f('math-error', 'high', `Extension error: ${fmtQty(line.qtyOrig)} ${line.unitOrig} × $${line.unitPriceOrig.toLocaleString('en-US')} = ${money(m.calc)}, but the line shows ${money(m.stated)} (${m.diff > 0 ? '+' : ''}${money(m.diff).replace('$-', '-$')}). The stated amount is used.`,
              `${desc}: ${fmtQty(line.qtyOrig)} ${line.unitOrig} × $${line.unitPriceOrig.toLocaleString('en-US')} works out to ${money(m.calc)}, but the line total shows ${money(m.stated)}. Please confirm the correct amount.`);
          }
          if (line.converted) {
            f('unit-converted', 'info', `Quoted as ${fmtQty(line.qtyOrig)} ${line.unitOrig} at $${line.unitPriceOrig.toLocaleString('en-US')}/${line.unitOrig}; normalized to ${fmtQty(line.qty)} ${line.unit} at $${line.unitPrice.toFixed(2)}/${line.unit}.`, null);
          } else if (line.unitOrig && !line.unitKnown) {
            f('unit-unknown', 'medium', `Unit "${line.unitOrig}" isn't recognized, so the quantity can't be compared.`,
              `Please confirm the unit of measure on ${d} ("${line.unitOrig}").`);
          }
          if (it.unit && line.unit && line.unit !== it.unit && line.unitKnown) {
            f('unit-mismatch', 'medium', `Priced per ${line.unit} while the other bids price per ${it.unit}, so unit prices can't be compared directly.`,
              `You priced ${d} per ${line.unit}. Please break it out as a quantity and unit price per ${it.unit} so it can be compared.`);
          } else if (it.refQty && line.qty && line.unit === it.unit) {
            const pct = (line.qty - it.refQty) / it.refQty;
            if (Math.abs(pct) > options.qtyTolerance) {
              const adj = line.unitPrice !== null ? round2((it.refQty - line.qty) * line.unitPrice) : 0;
              if (options.levelQuantities && line.unitPrice !== null) cell.qtyAdj = adj;
              f('qty-variance', 'medium',
                `Quantity ${fmtQty(line.qty)} ${line.unit} is ${Math.abs(pct * 100).toFixed(1)}% ${pct < 0 ? 'below' : 'above'} the reference ${fmtQty(it.refQty)} ${it.unit}. ` +
                (line.unitPrice !== null ? `At their unit price that is ${money(Math.abs(adj))} ${adj > 0 ? 'short' : 'over'}${options.levelQuantities ? ' (adjusted in the leveled total)' : ''}.` : ''),
                `Your quantity for ${d} is ${fmtQty(line.qty)} ${line.unit}, about ${Math.abs(pct * 100).toFixed(0)}% ${pct < 0 ? 'below' : 'above'} the other bids (${fmtQty(it.refQty)} ${it.unit}). Please confirm your takeoff and whether your price covers the full scope.`);
            }
          }
        }

        if (cell.plugNeeded) {
          const p = plugs[q.name] && plugs[q.name][it.code];
          const v = parseNumber(p);
          cell.plug = v === null ? null : v;
        }
        cells[q.name][it.code] = cell;
      });
    });

    // addenda: flag a bidder that acknowledges fewer addenda than the others
    const ack = quotes.map(q => ({ q, a: addendaAcknowledged(q.notes) }));
    const maxAdd = Math.max(0, ...ack.map(x => Math.max(0, ...x.a.nums)));
    if (maxAdd > 0) ack.forEach(({ q, a }) => {
      const missingNums = [];
      for (let k = 1; k <= maxAdd; k++) if (!a.nums.has(k)) missingNums.push(k);
      if (!missingNums.length) return;
      const list = missingNums.length === 1 ? `Addendum ${missingNums[0]}` : `Addenda ${missingNums.join(', ')}`;
      addFlag(q.name, 'ADDENDA', 'addenda', 'medium',
        a.mentioned ? `Does not acknowledge ${list}; other bidders acknowledge through Addendum ${maxAdd}.` : `No addenda acknowledged; other bidders acknowledge through Addendum ${maxAdd}.`,
        `Your quote doesn't acknowledge ${list}. Please confirm your price includes ${missingNums.length === 1 ? 'it' : 'them'}.`);
    });

    // reference plug value = average of other bidders' leveled amounts for that item
    items.forEach(it => {
      quotes.forEach(q => {
        const cell = cells[q.name][it.code];
        if (!cell.plugNeeded) return;
        const others = quotes.filter(o => o !== q).map(o => cells[o.name][it.code]).filter(c => !c.plugNeeded && c.line);
        cell.reference = others.length ? Math.round(others.reduce((s, c) => s + c.amount + c.qtyAdj, 0) / others.length) : null;
        cell.referenceCount = others.length;
      });
    });

    // totals
    const bidders = quotes.map(q => {
      let base = 0, plugTotal = 0, qtyAdj = 0, plugsNeeded = 0, plugsMissing = 0;
      items.forEach(it => {
        const c = cells[q.name][it.code];
        base += c.amount;
        qtyAdj += c.qtyAdj;
        if (c.plugNeeded) { plugsNeeded++; if (c.plug === null) plugsMissing++; else plugTotal += c.plug; }
      });
      const fl = flags.filter(f => f.bidder === q.name);
      return {
        name: q.name, notes: q.notes, alternates: q.alternates,
        base: round2(base), plugTotal: round2(plugTotal), qtyAdj: round2(qtyAdj),
        leveled: round2(base + plugTotal + qtyAdj),
        plugsNeeded, plugsMissing, complete: plugsMissing === 0,
        flagCount: fl.filter(f => f.severity !== 'info').length,
        highCount: fl.filter(f => f.severity === 'high').length,
      };
    });

    const apparentLow = bidders.length ? bidders.reduce((a, b) => (b.base < a.base ? b : a)) : null;
    const complete = bidders.filter(b => b.complete);
    const allComplete = complete.length === bidders.length;
    const recommendedLow = allComplete && complete.length ? complete.reduce((a, b) => (b.leveled < a.leveled ? b : a)) : null;
    const sorted = bidders.slice().sort((a, b) => a.leveled - b.leveled);
    bidders.forEach(b => {
      b.rank = allComplete ? sorted.indexOf(b) + 1 : null;
      b.deltaToLow = recommendedLow ? round2(b.leveled - recommendedLow.leveled) : null;
      b.baseRank = bidders.slice().sort((x, y) => x.base - y.base).indexOf(b) + 1;
    });

    // alternates
    const altItems = [];
    quotes.forEach(q => q.alternates.forEach(a => {
      let it = altItems.find(x => x.code === a.code);
      if (!it) { it = { code: a.code, description: a.description, prices: {} }; altItems.push(it); }
      it.prices[q.name] = a;
    }));

    return { items, cells, bidders, flags, apparentLow, recommendedLow, allComplete, alternates: altItems, options, _quotes: quotes };
  }

  function headline(result) {
    const money = n => '$' + Math.round(Math.abs(n)).toLocaleString('en-US');
    const { apparentLow, recommendedLow, bidders } = result;
    if (!apparentLow) return '';
    const gaps = apparentLow.plugsNeeded;
    if (!result.allComplete) {
      const missing = bidders.reduce((s, b) => s + b.plugsMissing, 0);
      if (gaps) {
        const next = bidders.filter(b => b !== apparentLow).sort((a, b) => a.base - b.base)[0];
        const gapText = next ? ` and ${money(next.base - apparentLow.base)} under the next bid` : '';
        return `${apparentLow.name} has the lowest base bid${gapText}, but it is missing ${gaps} scope item${gaps > 1 ? 's' : ''}. Enter ${missing} plug value${missing > 1 ? 's' : ''} to level the bids.`;
      }
      return `Enter ${missing} plug value${missing > 1 ? 's' : ''} to level the bids.`;
    }
    if (recommendedLow === apparentLow) {
      return `${recommendedLow.name} is low on the base bid and stays low after leveling, at ${money(recommendedLow.leveled)}.`;
    }
    const swing = apparentLow.leveled - recommendedLow.leveled;
    return `${apparentLow.name} looked lowest by base bid, but after plugging its scope gaps it comes in ${money(swing)} above ${recommendedLow.name}. ${recommendedLow.name} is the low bid at ${money(recommendedLow.leveled)} leveled.`;
  }

  // questions to send each sub
  function clarifications(result) {
    const out = {};
    result.bidders.forEach(b => { out[b.name] = []; });
    result.flags.forEach(f => { if (f.question) out[f.bidder].push(f.question); });
    return out;
  }

  // suggested plug values: reference for every gap
  function referencePlugs(result) {
    const plugs = {};
    result.bidders.forEach(b => {
      plugs[b.name] = {};
      result.items.forEach(it => {
        const c = result.cells[b.name][it.code];
        if (c.plugNeeded && c.reference !== null && c.reference !== undefined) plugs[b.name][it.code] = c.reference;
      });
    });
    return plugs;
  }

  return { addendaAcknowledged, parseCSV, toCSV, parseNumber, normalizeUnit, normalizeStatus, buildQuotes, level, headline, clarifications, referencePlugs, median };
});
