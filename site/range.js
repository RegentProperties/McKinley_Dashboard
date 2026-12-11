/* Month picker for the Leasing tab.
 *
 * Shared by every property dashboard (copied into each site/ folder - edit the copy in
 * Portfolio_Dashboard/shared/range.js and run sync_range.ps1 there to update all six).
 *
 * The build keeps every month in data.js; this script narrows the month-based sections to the
 * months picked - Lead Sources, Marketing Spend (Marketing tab), Lease Trade-Outs (monthly table and
 * period total) and Resident Retention (chart) - and hides data notes about those sections whose
 * months are all outside the range. The Leasing Funnel's 30/60/90/180-day windows, the other
 * 30/60/90/180-day figures and the Overview tab are unaffected. The picker shows on the Leasing tab
 * (above Lead Sources) and on the Marketing tab; both set the same months.
 * Default: DATA.viewStart (config "viewStart") through the latest month. Loaded after the page's
 * own script, so renderLeasing() / renderFooter() already exist.
 */
(function(){
  const D = window.DATA;
  if (!D || typeof renderLeasing !== 'function') return;

  const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const keyFromLabel = s => { const m = /^([A-Z][a-z]{2})\s*['’](\d\d)/.exec(String(s || '')); return m && MON.includes(m[1]) ? `20${m[2]}-${String(MON.indexOf(m[1]) + 1).padStart(2, '0')}` : null; };
  const keyFromDate = s => { const m = /^(\d{1,2})\/\d{1,2}\/(\d{4})$/.exec(String(s || '')); return m ? `${m[2]}-${m[1].padStart(2, '0')}` : null; };
  const labelOf = k => `${MON[+k.slice(5) - 1]} ’${k.slice(2, 4)}`;
  const parseDate = s => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(s || '')); return m ? new Date(+m[3], +m[1] - 1, +m[2]) : null; };
  const fmtDate = d => `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
  const firstDay = k => new Date(+k.slice(0, 4), +k.slice(5) - 1, 1);
  const lastDay = k => new Date(+k.slice(0, 4), +k.slice(5), 0);
  const clone = o => o == null ? o : JSON.parse(JSON.stringify(o));

  // untouched copies of everything the picker narrows
  const FULL = {
    funnel: D.leasingFunnel ? clone(D.leasingFunnel.months) : null,
    mkt: D.marketingSpend ? clone(D.marketingSpend.months) : null,
    to: clone(D.tradeOutReport),
    rt: clone(D.retentionReport),
    warnings: (D.warnings || []).slice(),
  };
  const fKey = m => keyFromDate(m.start) || keyFromLabel(m.month);

  const keys = new Set();
  (FULL.funnel || []).forEach(m => { const k = fKey(m); if (k) keys.add(k); });
  (FULL.mkt || []).forEach(m => m.key && keys.add(m.key));
  (FULL.to ? FULL.to.monthly : []).forEach(m => { const k = keyFromLabel(m.month); if (k) keys.add(k); });
  (FULL.rt ? FULL.rt.months : []).forEach(m => { const k = keyFromLabel(m.month); if (k) keys.add(k); });
  const ALL = [...keys].sort();
  if (!ALL.length) return;

  const defFrom = () => {
    const v = /^\d{4}-\d{2}$/.test(D.viewStart || '') ? D.viewStart : ALL[0];
    return ALL.find(k => k >= v) || ALL[0];
  };
  const defTo = () => ALL[ALL.length - 1];
  let from = defFrom(), to = defTo();
  const inRange = k => k && k >= from && k <= to;

  function rentTotal(rows, k, signed){
    let P = 0, C = 0, N = 0, S = 0, exact = true;
    rows.forEach(r => {
      N += r[k + 'N'] || 0;
      if (signed) S += r[k + 'Signed'] || 0;
      if (r[k + 'Prior'] == null) exact = false;
      P += r[k + 'Prior'] || 0; C += r[k + 'Cur'] || 0;
    });
    let ytd = P ? Math.round((C - P) / P * 1000) / 10 : null;
    if (!exact){   // data built before rent sums were added: lease-weighted average of the monthly figures
      const w = rows.filter(r => r[k] != null && r[k + 'N']);
      const n = w.reduce((a, r) => a + r[k + 'N'], 0);
      ytd = n ? Math.round(w.reduce((a, r) => a + r[k] * r[k + 'N'], 0) / n * 10) / 10 : null;
    }
    return {ytd, ytdN: N, ytdSigned: S};
  }
  function clampPeriod(obj, src){
    const s = parseDate(src.start), e = parseDate(src.asOf), f = firstDay(from), l = lastDay(to);
    obj.start = fmtDate(s && s > f ? s : f);
    obj.asOf = fmtDate(e && e < l ? e : l);
  }

  // data notes about the range-controlled sections, hidden when every month they mention is outside the range
  const SECTION_NOTE = /^(Leasing funnel|Lead source|Marketing Spend|ILS spend)|trade-?out|retention/i;
  const MONTH_RE = /\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*['’](\d\d)\b/g;
  function noteShown(w){
    if (!SECTION_NOTE.test(w)) return true;
    const ks = [...w.matchAll(MONTH_RE)].map(m => keyFromLabel(m[0]));
    return !ks.length || ks.some(inRange);
  }

  function apply(){
    if (FULL.funnel) D.leasingFunnel.months = FULL.funnel.filter(m => inRange(fKey(m)));
    if (FULL.mkt) D.marketingSpend.months = FULL.mkt.filter(m => inRange(m.key));
    if (FULL.to){
      const tr = D.tradeOutReport, rows = FULL.to.monthly.filter(m => inRange(keyFromLabel(m.month)));
      tr.monthly = rows;
      ['new', 'renewal', 'mtm'].forEach(k => { if (FULL.to[k]) Object.assign(tr[k], rentTotal(rows, k, true)); });
      if (FULL.to.newNE){ const t = rentTotal(rows, 'newNE', false); tr.newNE = {ytd: t.ytd, ytdN: t.ytdN}; }
      clampPeriod(tr, FULL.to);
    }
    if (FULL.rt){
      const rt = D.retentionReport, ms = FULL.rt.months.filter(m => inRange(keyFromLabel(m.month)));
      rt.months = ms;
      rt.chartMonths = ms.filter(m => m.expiring);
      clampPeriod(rt, FULL.rt);
    }
    D.warnings = FULL.warnings.filter(noteShown);
  }

  const css = document.createElement('style');
  css.textContent = `
    .range-bar{display:flex;align-items:center;flex-wrap:wrap;gap:8px 12px;background:var(--surface);border:1px solid var(--line);border-radius:6px;padding:10px 14px;margin:0 0 22px;font-size:13px;}
    .range-bar strong{font-weight:600;color:var(--ink);}
    .range-bar select{font:inherit;color:var(--ink);background:var(--bg);border:1px solid var(--line);border-radius:4px;padding:4px 6px;}
    .range-bar button{font:inherit;font-size:12px;color:var(--navy);background:none;border:1px solid var(--line);border-radius:4px;padding:4px 10px;cursor:pointer;}
    .range-bar button:hover{background:var(--navy-soft);}
    .range-bar button[hidden]{display:none;}
    .range-bar .range-scope{color:var(--ink-soft);font-size:12px;flex-basis:100%;}
    @media print{ .range-bar select,.range-bar button{display:none;} }`;
  document.head.appendChild(css);

  function bar(){
    const opts = sel => ALL.map(k => `<option value="${k}"${k === sel ? ' selected' : ''}>${labelOf(k)}</option>`).join('');
    const div = document.createElement('div');
    div.className = 'range-bar';
    div.innerHTML = `<strong>Months shown</strong>
      <select class="range-from" aria-label="First month shown">${opts(from)}</select>
      <span>to</span>
      <select class="range-to" aria-label="Last month shown">${opts(to)}</select>
      <button type="button" class="range-reset"${from === defFrom() && to === defTo() ? ' hidden' : ''}>Reset to ${labelOf(defFrom())} onward</button>
      <span class="range-scope">Applies to Lead Sources, Marketing Spend, Lease Trade-Outs (monthly) and Resident Retention (chart). The Leasing Funnel and the 30/60/90/180-day figures always cover the latest days.</span>`;
    div.querySelector('.range-from').onchange = e => { from = e.target.value; if (to < from) to = from; redraw(); };
    div.querySelector('.range-to').onchange = e => { to = e.target.value; if (from > to) from = to; redraw(); };
    div.querySelector('.range-reset').onclick = () => { from = defFrom(); to = defTo(); redraw(); };
    return div;
  }
  function placeBar(){
    // Leasing tab: above Lead Sources (the funnel above it isn't narrowed), else above Lease Trade-Outs
    const panel = document.getElementById('panel-leasing');
    if (panel){
      const h = [...panel.querySelectorAll('h2.section-title')].find(x => /^Lead Sources/.test(x.textContent.trim()))
             || [...panel.querySelectorAll('h2.section-title')].find(x => /^Lease Trade-Outs/.test(x.textContent.trim()));
      const anchor = h ? h.closest('section') : null;
      if (anchor) anchor.parentNode.insertBefore(bar(), anchor); else panel.prepend(bar());
    }
    // Marketing tab: at the top
    const mp = document.getElementById('panel-marketing');
    if (mp && FULL.mkt) mp.prepend(bar());
  }
  // a section that has data, just none in the months picked: say so instead of "no exports yet" / empty tiles
  function emptyNotes(){
    const span = from === to ? labelOf(from) : `${labelOf(from)} – ${labelOf(to)}`;
    const blank = (title, all, firstKey, lastKey) => {
      const h = [...document.querySelectorAll('#panel-leasing h2.section-title, #panel-marketing h2.section-title')].find(x => x.textContent.trim().startsWith(title));
      if (!h) return;
      const sec = h.closest('section');
      sec.innerHTML = `<h2 class="section-title">${title} <small>${span}</small></h2>
        <p class="muted" style="font-size:13px;margin:4px 0 0;">No ${title.toLowerCase()} data for ${span}. This property's ${title.toLowerCase()} data runs ${labelOf(firstKey)} – ${labelOf(lastKey)}; pick months in that range above.</p>`;
    };
    if (FULL.mkt && FULL.mkt.length && !D.marketingSpend.months.length){
      const ks = FULL.mkt.map(m => m.key).filter(Boolean).sort();
      blank('Marketing Spend', FULL.mkt, ks[0], ks[ks.length - 1]);
    }
  }
  function redraw(){
    const y = window.scrollY;
    apply();
    renderLeasing();
    if (typeof renderMarketing === 'function') renderMarketing();
    emptyNotes();
    placeBar();
    if (typeof renderFooter === 'function') renderFooter();
    window.scrollTo(0, y);
  }
  redraw();
})();
