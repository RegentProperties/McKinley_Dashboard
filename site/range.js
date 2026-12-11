/* Last-180-days view for the month-based sections of the Leasing and Marketing tabs.
 *
 * Shared by every property dashboard (copied into each site/ folder - edit this copy in
 * Portfolio_Dashboard/shared/range.js and copy it to the six sites).
 *
 * The build keeps every month in data.js; this script narrows the month-based sections to the latest
 * six months, the same span as the pages' 180-day figures (it replaced the "Months shown" picker,
 * 12/10/2026):
 *   - Lead Sources: the last 6 closed months of the funnel exports (month to date left out), the
 *     Leasing Funnel's 180-day window
 *   - Marketing Spend (Marketing tab): the same 6 closed months as the funnel, so spend and the leads,
 *     apps and leases it's divided by cover the same months (the last 6 months on file when there is no
 *     funnel data)
 *   - Lease Trade-Outs: the monthly table and its period total, the last 6 months signed
 *   - Resident Retention: the chart, the last 6 expiration months (the 180-day retention window)
 * Data notes about those sections whose months all fall before the window are hidden. The Leasing
 * Funnel table (its own 30/60/90/180-day windows), the other 30/60/90/180-day figures and the
 * Overview tab are unaffected. Loaded after the page's own script, so renderLeasing() exists.
 */
(function(){
  const D = window.DATA;
  if (!D || typeof renderLeasing !== 'function') return;

  const N = 6;   // months: 180 days
  const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const keyFromLabel = s => { const m = /^([A-Z][a-z]{2})\s*['’](\d\d)/.exec(String(s || '')); return m && MON.includes(m[1]) ? `20${m[2]}-${String(MON.indexOf(m[1]) + 1).padStart(2, '0')}` : null; };
  const keyFromDate = s => { const m = /^(\d{1,2})\/\d{1,2}\/(\d{4})$/.exec(String(s || '')); return m ? `${m[2]}-${m[1].padStart(2, '0')}` : null; };
  const parseDate = s => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(s || '')); return m ? new Date(+m[3], +m[1] - 1, +m[2]) : null; };
  const fmtDate = d => `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
  const firstDay = k => new Date(+k.slice(0, 4), +k.slice(5) - 1, 1);
  const lastDay = k => new Date(+k.slice(0, 4), +k.slice(5), 0);
  const clone = o => o == null ? o : JSON.parse(JSON.stringify(o));
  const lastN = keys => [...new Set(keys.filter(Boolean))].sort().slice(-N);

  const FULL = {
    funnel: D.leasingFunnel ? clone(D.leasingFunnel.months) : null,
    mkt: D.marketingSpend ? clone(D.marketingSpend.months) : null,
    to: clone(D.tradeOutReport),
    rt: clone(D.retentionReport),
    warnings: (D.warnings || []).slice(),
  };
  const fKey = m => keyFromDate(m.start) || keyFromLabel(m.month);

  function rentTotal(rows, k, signed){
    let P = 0, C = 0, Nn = 0, S = 0, exact = true;
    rows.forEach(r => {
      Nn += r[k + 'N'] || 0;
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
    return {ytd, ytdN: Nn, ytdSigned: S};
  }
  // the section's period: its own dates, cut to the months kept
  function clampPeriod(obj, src, keys){
    if (!keys.length) return;
    const s = parseDate(src.start), e = parseDate(src.asOf), f = firstDay(keys[0]), l = lastDay(keys[keys.length - 1]);
    obj.start = fmtDate(s && s > f ? s : f);
    obj.asOf = fmtDate(e && e < l ? e : l);
  }

  const kept = [];
  let funnelKeys = null;
  if (FULL.funnel){
    const ks = lastN(FULL.funnel.filter(m => !m.mtd).map(fKey));
    D.leasingFunnel.months = FULL.funnel.filter(m => !m.mtd && ks.includes(fKey(m)));
    kept.push(...ks);
    if (ks.length) funnelKeys = ks;
  }
  if (FULL.mkt){
    const ks = funnelKeys || lastN(FULL.mkt.map(m => m.key));
    D.marketingSpend.months = FULL.mkt.filter(m => ks.includes(m.key));
    kept.push(...ks);
  }
  if (FULL.to){
    const ks = lastN(FULL.to.monthly.map(m => keyFromLabel(m.month)));
    const tr = D.tradeOutReport, rows = FULL.to.monthly.filter(m => ks.includes(keyFromLabel(m.month)));
    tr.monthly = rows;
    ['new', 'renewal', 'mtm'].forEach(k => { if (FULL.to[k]) Object.assign(tr[k], rentTotal(rows, k, true)); });
    if (FULL.to.newNE){ const t = rentTotal(rows, 'newNE', false); tr.newNE = {ytd: t.ytd, ytdN: t.ytdN}; }
    clampPeriod(tr, FULL.to, ks);
    kept.push(...ks);
  }
  if (FULL.rt){
    const ks = lastN(FULL.rt.months.map(m => keyFromLabel(m.month)));
    const rt = D.retentionReport, ms = FULL.rt.months.filter(m => ks.includes(keyFromLabel(m.month)));
    rt.months = ms;
    rt.chartMonths = ms.filter(m => m.expiring);
    clampPeriod(rt, FULL.rt, ks);
    kept.push(...ks);
  }

  // data notes about these sections, hidden when every month they mention is before the months kept
  const SECTION_NOTE = /^(Leasing funnel|Lead source|Marketing Spend|ILS spend)|trade-?out|retention/i;
  const MONTH_RE = /\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s*['’](\d\d)\b/g;
  const first = kept.sort()[0];
  const noteShown = w => {
    if (!SECTION_NOTE.test(w) || !first) return true;
    const ks = [...w.matchAll(MONTH_RE)].map(m => keyFromLabel(m[0]));
    return !ks.length || ks.some(k => k >= first);
  };
  D.warnings = FULL.warnings.filter(noteShown);

  renderLeasing();
  if (typeof renderMarketing === 'function') renderMarketing();
  if (typeof renderFooter === 'function') renderFooter();
})();
