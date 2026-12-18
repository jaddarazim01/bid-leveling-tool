/* Bid Leveler UI. Depends on Leveling (lib/leveling.js) and XlsxExport (lib/xlsx.js). */
(function () {
  'use strict';
  const L = window.Leveling, X = window.XlsxExport;
  const $ = id => document.getElementById(id);

  const state = { quotes: [], plugs: {}, levelQuantities: true, isSample: true, result: null };

  const esc = s => String(s === null || s === undefined ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const money = n => (n < 0 ? '-' : '') + '$' + Math.round(Math.abs(n)).toLocaleString('en-US');
  const money2 = n => '$' + Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const qtyFmt = n => Number(n).toLocaleString('en-US', { maximumFractionDigits: 2 });
  const signed = n => (n > 0 ? '+' : n < 0 ? '-' : '') + '$' + Math.round(Math.abs(n)).toLocaleString('en-US');

  function toast(msg) {
    let t = document.querySelector('.toast');
    if (!t) { t = document.createElement('div'); t.className = 'toast'; document.body.appendChild(t); }
    t.textContent = msg; t.classList.add('show');
    clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('show'), 2200);
  }

  function showErrors(list) {
    const box = $('errors');
    if (!list || !list.length) { box.hidden = true; box.innerHTML = ''; return; }
    box.hidden = false;
    box.innerHTML = '<strong>Some rows could not be read:</strong><ul>' + list.slice(0, 12).map(e => `<li>${esc(e)}</li>`).join('') + (list.length > 12 ? `<li>and ${list.length - 12} more</li>` : '') + '</ul>';
  }

  function loadCSV(text, opts) {
    const rows = L.parseCSV(text);
    if (!rows.length) { showErrors(['The file is empty or has no data rows.']); return false; }
    const cols = Object.keys(rows[0]);
    const missing = [];
    if (!cols.some(c => ['bidder', 'subcontractor', 'company', 'vendor'].includes(c))) missing.push('a "bidder" column');
    if (!cols.some(c => ['description', 'item', 'scope', 'scope_code', 'code'].includes(c))) missing.push('a "description" or "scope_code" column');
    if (!cols.some(c => ['total', 'amount', 'extended', 'ext', 'unit_price', 'rate', 'price'].includes(c))) missing.push('a "total" or "unit_price" column');
    if (missing.length) { showErrors([`The CSV needs ${missing.join(', ')}. Download the CSV template to see the format.`]); return false; }
    const { quotes, errors } = L.buildQuotes(rows);
    if (!quotes.length) { showErrors(errors.length ? errors : ['No bidders found in the file.']); return false; }
    state.quotes = quotes;
    state.csvText = text;
    state.plugs = (opts && opts.plugs) || {};
    state.isSample = !!(opts && opts.sample);
    showErrors(errors);
    $('sampleBanner').hidden = !state.isSample;
    render();
    return true;
  }

  function loadSample() {
    $('projectName').value = window.SAMPLE_PROJECT.projectName;
    $('packageName').value = window.SAMPLE_PROJECT.packageName;
    $('bidDate').value = window.SAMPLE_PROJECT.bidDate;
    loadCSV(window.SAMPLE_QUOTES_CSV, { sample: true });
  }

  // Keep the viewer's work if the page reloads (claude.ai republish); harmless elsewhere.
  const hot = window.claude && window.claude.hot;
  if (hot && hot.snapshot) hot.snapshot(() => ({
    v: 1, plugs: state.plugs, lq: state.levelQuantities, sample: state.isSample,
    csv: state.isSample ? null : state.csvText,
    project: [$('projectName').value, $('packageName').value, $('bidDate').value],
  }));
  function start(saved) {
    if (saved && saved.v === 1) {
      state.levelQuantities = saved.lq !== false;
      $('levelQty').checked = state.levelQuantities;
      if (saved.csv) loadCSV(saved.csv, { plugs: saved.plugs || {} });
      else { loadSample(); state.plugs = saved.plugs || {}; render(); }
      if (Array.isArray(saved.project)) [$('projectName').value, $('packageName').value, $('bidDate').value] = saved.project;
    } else loadSample();
  }

  function setPlug(bidder, code, value) {
    state.plugs[bidder] = state.plugs[bidder] || {};
    const v = L.parseNumber(value);
    if (v === null) delete state.plugs[bidder][code];
    else state.plugs[bidder][code] = v;
  }

  function statusText(cell) {
    if (cell.status === 'missing') return 'Not addressed';
    if (cell.status === 'byothers') return 'By others';
    if (cell.status === 'excluded') return 'Excluded';
    return '';
  }

  function plugInput(bidder, code, cell) {
    const v = cell.plug === null ? '' : Math.round(cell.plug).toLocaleString('en-US');
    return `<span class="plug-input${cell.plug === null ? ' empty' : ''}"><span>$</span><input type="text" inputmode="decimal" data-bidder="${esc(bidder)}" data-code="${esc(code)}" value="${esc(v)}" placeholder="plug" aria-label="Plug value for ${esc(bidder)} ${esc(code)}"></span>`;
  }

  // ---------- render ----------
  function render() {
    const r = state.result = L.level(state.quotes, { plugs: state.plugs, levelQuantities: state.levelQuantities });
    renderHeadline(r);
    renderCards(r);
    renderPlugs(r);
    renderTable(r);
    renderQuestions(r);
    renderQualifications(r);
  }

  function renderHeadline(r) {
    const h = $('headline');
    const text = L.headline(r);
    h.className = 'headline' + (r.allComplete ? ' done' : '');
    let html = esc(text);
    r.bidders.forEach(b => { html = html.split(esc(b.name)).join('<b>' + esc(b.name) + '</b>'); });
    h.innerHTML = `<div class="icon">${r.allComplete ? '✓' : '!'}</div><div>${html}</div>`;
  }

  function renderCards(r) {
    const maxV = Math.max.apply(null, r.bidders.map(b => Math.max(b.base, b.leveled, b.base + b.plugTotal + Math.max(0, b.qtyAdj))));
    $('bidderCards').style.setProperty('--n', Math.max(1, r.bidders.length));
    $('bidderCards').innerHTML = r.bidders.map(b => {
      const isLow = r.recommendedLow && r.recommendedLow.name === b.name;
      const badges = [];
      if (isLow) badges.push('<span class="badge ok">Recommended low</span>');
      if (r.apparentLow && r.apparentLow.name === b.name && r.bidders.length > 1) badges.push('<span class="badge neutral">Lowest base bid</span>');
      if (b.plugsNeeded) badges.push(`<span class="badge gap">${b.plugsNeeded} scope gap${b.plugsNeeded > 1 ? 's' : ''}</span>`);
      const checks = r.flags.filter(f => f.bidder === b.name && f.severity !== 'info' && !/^scope-/.test(f.type)).length;
      if (checks) badges.push(`<span class="badge warn">${checks} item${checks > 1 ? 's' : ''} to check</span>`);
      if (!b.plugsNeeded && !checks) badges.push('<span class="badge ok">Complete scope</span>');
      const basePct = maxV ? (b.base / maxV) * 100 : 0;
      const adjAmt = b.plugTotal + b.qtyAdj;
      const adjPct = maxV ? (Math.max(0, adjAmt) / maxV) * 100 : 0;
      const leveled = b.complete ? `<strong>${money(b.leveled)}</strong>` : `<strong class="pending">${b.plugsMissing} plug${b.plugsMissing > 1 ? 's' : ''} needed</strong>`;
      const delta = b.deltaToLow === null ? '' : (b.deltaToLow === 0 ? 'Low bid' : `${money(b.deltaToLow)} over low`);
      return `<article class="bcard${isLow ? ' low' : ''}">
        <h3>${esc(b.name)}</h3>
        <div class="badges">${badges.join('')}</div>
        <div class="rows">
          <span>Base bid as quoted</span><span>${money(b.base)}</span>
          <span>Plugs for scope gaps</span><span class="${b.plugTotal ? 'pos' : ''}">${!b.plugsNeeded ? '-' : (b.plugsMissing === b.plugsNeeded ? `${b.plugsMissing} needed` : signed(b.plugTotal) + (b.plugsMissing ? ' *' : ''))}</span>
          <span>Quantity leveling</span><span class="${b.qtyAdj ? 'pos' : ''}">${b.qtyAdj ? signed(b.qtyAdj) : '-'}</span>
        </div>
        <div class="leveled"><span>Leveled total</span>${leveled}</div>
        <div class="delta">${esc(delta)}${b.rank ? ` · Rank ${b.rank} of ${r.bidders.length}` : ''}</div>
        <div class="bar" title="Base bid and leveling adjustments"><i class="base" style="width:${basePct.toFixed(1)}%"></i><i class="adj" style="left:${basePct.toFixed(1)}%;width:${adjPct.toFixed(1)}%"></i></div>
      </article>`;
    }).join('');
    $('barLegend').innerHTML = (r.bidders.length ? `<div class="bar-legend"><span><i style="background:#9fb3cc"></i>Base bid</span><span><i style="background:#b3261e;opacity:.75"></i>Plugs and quantity adjustments</span>${r.bidders.some(b => b.plugsMissing && b.plugsMissing < b.plugsNeeded) ? '<span>* some plugs still blank</span>' : ''}</div>` : '');
  }

  function renderPlugs(r) {
    const rows = [];
    r.bidders.forEach(b => r.items.forEach(it => {
      const c = r.cells[b.name][it.code];
      if (c.plugNeeded) rows.push({ b, it, c });
    }));
    $('btnFillPlugs').disabled = !rows.some(x => x.c.plug === null && x.c.reference !== null);
    if (!rows.length) { $('plugList').innerHTML = '<p class="empty-note">No scope gaps. Every bidder covers every item.</p>'; return; }
    $('plugList').innerHTML = `<table class="plug-table"><thead><tr><th>Bidder</th><th>Scope item</th><th>On the quote</th><th class="num">Reference</th><th class="num">Plug value</th></tr></thead><tbody>` +
      rows.map(({ b, it, c }) => `<tr>
        <td><strong>${esc(b.name)}</strong></td>
        <td>${esc(it.description)} <span class="muted">${esc(it.code)}</span></td>
        <td><span class="chip gap">${statusText(c)}</span>${c.line && c.line.note ? ` <span class="muted">${esc(c.line.note)}</span>` : ''}</td>
        <td class="num">${c.reference !== null ? `${money(c.reference)} <button class="link" data-use="${esc(b.name)}|${esc(it.code)}">use</button><div class="muted">avg of ${c.referenceCount} other bid${c.referenceCount > 1 ? 's' : ''}</div>` : '<span class="muted">no other bid carries it</span>'}</td>
        <td class="num">${plugInput(b.name, it.code, c)}</td>
      </tr>`).join('') + '</tbody></table>';
  }

  function cellHtml(b, it, c) {
    const l = c.line;
    if (c.plugNeeded) {
      return `<td class="amt gap"><div class="gapline"><span class="chip gap">${statusText(c)}</span>${plugInput(b.name, it.code, c)}</div>${l && l.note ? `<div class="why">${esc(l.note)}</div>` : ''}</td>`;
    }
    const tags = [];
    const tip = r => esc(r.message);
    const fl = state.result.flags.filter(f => f.bidder === b.name && f.code === it.code);
    fl.forEach(f => {
      const label = { allowance: 'Allowance', 'math-error': 'Math error', 'qty-variance': 'Qty', 'unit-converted': 'Converted', 'unit-mismatch': 'Unit', 'unit-unknown': 'Unit?' }[f.type];
      if (!label) return;
      const cls = f.severity === 'info' ? 'info' : (f.severity === 'high' ? 'gap' : 'warn');
      tags.push(`<span class="chip ${cls}" title="${tip(f)}">${label}</span>`);
    });
    let sub = '';
    if (l.qty !== null && l.unitPrice !== null && l.unit && l.unit !== 'LS') sub = `${qtyFmt(l.qty)} ${esc(l.unit)} @ ${money2(l.unitPrice)}`;
    else if (l.unit === 'LS') sub = 'Lump sum';
    const warn = fl.some(f => f.severity !== 'info');
    return `<td class="amt${warn ? ' warn' : ''}">
      <div class="v">${money(l.amount)}</div>
      ${sub ? `<div class="sub">${sub}</div>` : ''}
      ${c.qtyAdj ? `<div class="adj" title="Priced at the reference quantity with this bidder's unit price">${signed(c.qtyAdj)} qty leveling</div>` : ''}
      ${tags.length ? `<div class="tags">${tags.join('')}</div>` : ''}
    </td>`;
  }

  function renderTable(r) {
    const t = $('levelTable');
    if (!r.bidders.length) { t.innerHTML = ''; return; }
    const lowName = r.recommendedLow && r.recommendedLow.name;
    let html = '<thead><tr class="bidders"><th colspan="3" style="text-align:left;border-left:0">Scope</th>' +
      r.bidders.map(b => `<th class="${b.name === lowName ? 'low' : ''}">${esc(b.name)}${b.name === lowName ? ' · low' : ''}</th>`).join('') + '</tr>' +
      '<tr><th>Code</th><th>Scope item</th><th style="text-align:right">Ref qty</th>' + r.bidders.map(() => '<th style="text-align:right;border-left:1px solid var(--line)">Amount</th>').join('') + '</tr></thead><tbody>';
    r.items.forEach(it => {
      html += `<tr><td class="code">${esc(it.code)}</td><td class="desc">${esc(it.description)}</td><td class="ref">${it.refQty !== null ? qtyFmt(it.refQty) + ' ' + esc(it.unit) : esc(it.unit || '')}</td>` +
        r.bidders.map(b => cellHtml(b, it, r.cells[b.name][it.code])).join('') + '</tr>';
    });
    html += '</tbody><tfoot>';
    const foot = (label, fn, cls) => `<tr class="${cls || ''}"><td class="lbl" colspan="3">${label}</td>` + r.bidders.map(b => fn(b)).join('') + '</tr>';
    html += foot('Base bid as quoted', b => `<td class="n">${money(b.base)}</td>`);
    html += foot('Plugs for scope gaps', b => `<td class="n">${b.plugsNeeded ? signed(b.plugTotal) + (b.plugsMissing ? ` <span class="chip gap">${b.plugsMissing} blank</span>` : '') : '-'}</td>`);
    html += foot('Quantity leveling', b => `<td class="n">${b.qtyAdj ? signed(b.qtyAdj) : '-'}</td>`);
    html += foot('Leveled total', b => `<td class="n${b.name === lowName ? ' low' : ''}">${b.complete ? money(b.leveled) : '—'}</td>`, 'total');
    html += foot('Over leveled low', b => `<td class="n">${b.deltaToLow === null ? '—' : (b.deltaToLow === 0 ? 'Low' : money(b.deltaToLow))}</td>`);
    html += '</tfoot>';
    t.innerHTML = html;
    let top = 0;
    Array.from(t.tHead.rows).forEach(row => {
      Array.from(row.cells).forEach(th => { th.style.top = top + 'px'; });
      top += row.getBoundingClientRect().height - 0.5;
    });
    // keep the totals rows pinned to the bottom of the scrolling sheet
    let bottom = 0;
    Array.from(t.tFoot.rows).reverse().forEach(row => {
      Array.from(row.cells).forEach(td => { td.style.bottom = bottom + 'px'; });
      bottom += row.getBoundingClientRect().height - 0.5;
    });
  }

  function renderQuestions(r) {
    const qs = L.clarifications(r);
    $('questions').innerHTML = r.bidders.map(b => {
      const list = qs[b.name] || [];
      return `<div class="qblock"><div class="qhead"><strong>${esc(b.name)}</strong>${list.length ? `<button class="link" data-copy="${esc(b.name)}">Copy</button>` : ''}</div>` +
        (list.length ? '<ol>' + list.map(q => `<li>${esc(q)}</li>`).join('') + '</ol>' : '<p class="muted">No questions. The quote covers the full scope with no discrepancies.</p>') + '</div>';
    }).join('');
  }

  function renderQualifications(r) {
    $('qualifications').innerHTML = r.bidders.map(b => `<div class="qblock"><div class="qhead"><strong>${esc(b.name)}</strong></div>` +
      (b.notes.length ? '<ul>' + b.notes.map(n => `<li>${esc(n)}</li>`).join('') + '</ul>' : '<p class="muted">No qualifications listed.</p>') + '</div>').join('');
    if (!r.alternates.length) { $('alternates').innerHTML = ''; return; }
    $('alternates').innerHTML = '<div class="alts"><h3 style="font-size:14px;margin-bottom:6px">Alternates <span class="muted">(not in leveled totals)</span></h3><table><thead><tr><th>Alternate</th>' +
      r.bidders.map(b => `<th style="text-align:right">${esc(b.name)}</th>`).join('') + '</tr></thead><tbody>' +
      r.alternates.map(a => `<tr><td>${esc(a.description)}</td>` + r.bidders.map(b => {
        const l = a.prices[b.name];
        return `<td class="num">${l && l.amount !== null ? money(l.amount) : '<span class="chip gap">No price</span>'}</td>`;
      }).join('') + '</tr>').join('') + '</tbody></table></div>';
  }

  // ---------- export ----------
  function info() {
    const d = $('bidDate').value;
    let bidDate = d;
    if (/^\d{4}-\d{2}-\d{2}$/.test(d)) { const [y, m, dd] = d.split('-'); bidDate = `${m}/${dd}/${y}`; }
    return { projectName: $('projectName').value.trim(), packageName: $('packageName').value.trim(), bidDate };
  }

  // Inside claude.ai the page runs in a sandboxed frame, where downloads go through the platform.
  let platformDownloads = null;
  const inClaude = !!(window.claude && typeof window.claude.use === 'function');
  if (inClaude) window.claude.use('downloads').then(d => { platformDownloads = d; }).catch(() => {});

  function download(name, blob) {
    if (platformDownloads) {
      return platformDownloads.save({ filename: name, data: blob }).then(() => true, err => {
        const code = err && err.code;
        if (code === 'declined') toast('Download cancelled.');
        else if (code === 'rate_limited') toast('A download prompt is already open.');
        else toast('Downloads are not available in this view.');
        return false;
      });
    }
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
    return Promise.resolve(true);
  }

  function exportXlsx() {
    if (!state.result || !state.result.bidders.length) { toast('Load some bids first.'); return; }
    const bytes = X.buildLevelingWorkbook(state.result, info(), L);
    const slug = (info().packageName || 'bids').replace(/[^A-Za-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40) || 'bids';
    const blank = state.result.bidders.reduce((s, b) => s + b.plugsMissing, 0);
    download(`Bid-Leveling-${slug}.xlsx`, new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })).then(ok => {
      if (ok) toast(blank ? `Exported. ${blank} plug value${blank > 1 ? 's are' : ' is'} still blank in the file.` : 'Exported to Excel.');
    });
  }

  // ---------- events ----------
  document.addEventListener('change', e => {
    const t = e.target;
    if (t.matches('.plug-input input')) { setPlug(t.dataset.bidder, t.dataset.code, t.value); render(); }
  });
  document.addEventListener('keydown', e => {
    if (e.key === 'Enter' && e.target.matches('.plug-input input')) e.target.blur();
  });
  document.addEventListener('click', e => {
    const t = e.target;
    if (t.dataset.use) {
      const [b, code] = t.dataset.use.split('|');
      const c = state.result.cells[b][code];
      setPlug(b, code, c.reference); render();
    } else if (t.dataset.copy) {
      const qs = L.clarifications(state.result)[t.dataset.copy] || [];
      const text = `Questions on your ${info().packageName || ''} quote:\n` + qs.map((q, i) => `${i + 1}. ${q}`).join('\n');
      (navigator.clipboard ? navigator.clipboard.writeText(text) : Promise.reject()).then(() => toast('Questions copied.'), () => toast('Copy not available in this browser.'));
    }
  });
  $('btnFillPlugs').addEventListener('click', () => {
    const ref = L.referencePlugs(state.result);
    Object.keys(ref).forEach(b => Object.keys(ref[b]).forEach(code => {
      if (!(state.plugs[b] && code in state.plugs[b])) setPlug(b, code, ref[b][code]);
    }));
    render();
  });
  $('btnClearPlugs').addEventListener('click', () => { state.plugs = {}; render(); });
  $('levelQty').addEventListener('change', e => { state.levelQuantities = e.target.checked; render(); });
  $('btnSample').addEventListener('click', loadSample);
  $('btnExport').addEventListener('click', exportXlsx);
  $('btnPrint').addEventListener('click', () => window.print());
  $('btnTemplate').addEventListener('click', () => download('bid-leveling-template.csv', new Blob([window.SAMPLE_QUOTES_CSV], { type: 'text/csv' })));
  $('fileInput').addEventListener('change', e => {
    const f = e.target.files[0];
    if (!f) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (loadCSV(String(reader.result))) {
        if (!$('packageName').value || state.isSample === false) {
          $('projectName').value = ''; $('packageName').value = f.name.replace(/\.csv$/i, ''); $('bidDate').value = '';
        }
        toast(`Loaded ${state.quotes.length} bidder${state.quotes.length > 1 ? 's' : ''} from ${f.name}.`);
      }
      e.target.value = '';
    };
    reader.readAsText(f);
  });

  if (inClaude) $('btnPrint').hidden = true; // printing is blocked inside the claude.ai frame
  if (hot && hot.ready) hot.ready(start); else start(hot && hot.data);
})();
