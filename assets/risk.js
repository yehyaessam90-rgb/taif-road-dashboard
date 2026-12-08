/* Risk & Issues — monitoring page built from the weekly risk files (register, issue log, weekly key risks
   report, supply chain survey, lessons learnt, approvals & permits). Published copy: data/risk.json.
   New weeks are imported from the Import tab (kept in this browser until published with the publish bar). */
(function () {
  'use strict';
  const A = window.APP, P = window.RISKP;
  const $ = s => document.querySelector(s);
  const $$ = s => [...document.querySelectorAll(s)];
  const esc = A.esc;
  const DAY = 864e5, IDB = 'trd_risk';
  let D = null, SRC = '', VIEW = 'overview', LOADED = false;
  const F = { rs: 'Open', rt: '', rr: '', rq: '', is: 'Open', iq: '', ss: '', sq: '', hm: 'current' };

  // ---------------- helpers ----------------
  const fd = s => s ? new Date(s + 'T00:00:00Z').toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: '2-digit', timeZone: 'UTC' }) : '—';
  const today = () => { const d = new Date(); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()); };
  const days = s => s ? Math.round((Date.parse(s) - today()) / DAY) : null;
  const nf = (v, d = 0) => v === null || v === undefined || !isFinite(v) ? '—' : Number(v).toLocaleString('en-US', { maximumFractionDigits: d });
  const RCLS = { 'Very High': 'vh', High: 'hi', Medium: 'md', Low: 'lo', 'Very Low': 'vl' };
  const RORD = { 'Very High': 5, High: 4, Medium: 3, Low: 2, 'Very Low': 1 };
  const chip = r => r ? `<span class="rk-chip ${RCLS[r] || ''}">${esc(r)}</span>` : '<span class="muted">—</span>';
  const isOpen = x => /^open/i.test(x.status || '');
  const isOpp = x => /opportunit/i.test(x.type || '') || (x.score || 0) < 0;
  const maxImp = o => Math.max(0, ...Object.values(o || {}).filter(v => isFinite(v) && v !== null));
  const DIMN = { cost: 'Cost', time: 'Time', scope: 'Scope', quality: 'Quality', hse: 'HSE', stake: 'Stakeholders' };
  const multi = s => s ? esc(s).replace(/\n/g, '<br>') : '<span class="muted">—</span>';
  const trendI = t => /up/i.test(t || '') ? '<span class="neg" title="Upward">▲</span>' : /down/i.test(t || '') ? '<span class="pos" title="Downward">▼</span>' : t ? '<span class="muted" title="No change">►</span>' : '';
  const weekEnd = w => { const W = D.weeks[w] || {}, H = D.history[w] || {}; if (W.to || H.to) return W.to || H.to; const ref = Object.values(D.history).find(h => h.to); return ref ? new Date(Date.parse(ref.to) + (w - ref.week) * 7 * DAY).toISOString().slice(0, 10) : null; };
  // the most recent week that has a given part (a week may have been imported without all its files)
  const latest = k => { const ws = Object.keys(D.weeks).map(Number).sort((a, b) => b - a); for (const w of ws) if (D.weeks[w][k]) return { w, v: D.weeks[w][k] }; return { w: null, v: [] }; };
  const P6 = id => { const X = window.SCHEDX && SCHEDX.X; return X && X.A && X.A[id] ? id : null; };
  const actLink = text => { if (!text) return '<span class="muted">—</span>'; return multi(text).replace(/\b([A-Z]{2}\.[A-Z]{2}\.[A-Z0-9.]+[A-Z0-9])\b/g, m => P6(m) ? `<a class="rk-act" data-act="${m}" title="Open the P6 activity">${m}</a>` : m); };

  // ---------------- data ----------------
  const idb = (mode, fn) => new Promise((res, rej) => { const o = indexedDB.open(IDB, 1); o.onupgradeneeded = () => o.result.createObjectStore('kv'); o.onsuccess = () => { const t = o.result.transaction('kv', mode), q = fn(t.objectStore('kv')); t.oncomplete = () => res(q && q.result); t.onerror = () => rej(t.error); }; o.onerror = () => rej(o.error); });
  const kvGet = k => idb('readonly', s => s.get(k)).catch(() => null);
  const kvSet = (k, v) => idb('readwrite', s => s.put(v, k));
  const kvDel = k => idb('readwrite', s => s.delete(k));
  async function load() {
    let pub = null, local = await kvGet('data');
    try { const r = await fetch('data/risk.json', { cache: 'no-store' }); if (r.ok) pub = await r.json(); } catch (e) { }
    if (local && pub && (local.updated || '') < (pub.updated || '')) { await kvDel('data'); local = null; }
    D = local || pub; SRC = local ? 'local import (not published yet)' : pub ? 'published' : '';
    LOADED = true; renderImport(); render();
  }

  // ---------------- numbers used on the page ----------------
  function stats() {
    const cw = latest('risks'), iw = latest('issues');
    const R = cw.v, I = iw.v;
    const oR = R.filter(isOpen), oT = oR.filter(x => !isOpp(x)), oO = oR.filter(isOpp), oI = I.filter(isOpen);
    const expR = oT.reduce((s, x) => s + Math.max(0, x.score || 0), 0), expI = oI.reduce((s, x) => s + Math.max(0, x.prio || 0), 0);
    const t = today();
    const overdue = [...oR.map(x => ({ x, k: 'risk', d: x.revDate || x.actDate, done: /^(closed|completed?)$/i.test(x.actStatus || '') })), ...oI.map(x => ({ x, k: 'issue', d: x.planDate, done: /complete/i.test(x.resStatus || '') }))]
      .filter(o => o.d && !o.done && Date.parse(o.d) < t);
    return { week: cw.w, iweek: iw.w, R, I, oR, oT, oO, oI, expR, expI, exp: expR + expI, overdue };
  }
  function series() {
    return Object.keys(D.history).map(Number).sort((a, b) => a - b).map(w => {
      const H = D.history[w], r = (H.r || []).filter(x => /^open/i.test(x[1] || '')), i = (H.i || []).filter(x => /^open/i.test(x[1] || ''));
      return { w, to: weekEnd(w), openR: H.r ? r.length : null, openI: H.i ? i.length : null, expR: H.r ? r.filter(x => x[2] > 0).reduce((s, x) => s + x[2], 0) : null, expI: H.i ? i.filter(x => x[2] > 0).reduce((s, x) => s + x[2], 0) : null, H };
    });
  }

  // ---------------- page ----------------
  function render() {
    const host = $('#riskBody'); if (!host) return;
    if (!LOADED) { host.innerHTML = '<div class="card empty">Loading…</div>'; return; }
    if (!D) { host.innerHTML = '<div class="card empty"><h3>No risk files yet</h3><p class="muted">Import the weekly risk register, issue log and key risks report from the Import tab.</p></div>'; return; }
    try {
      const S = stats(), W = D.weeks[S.week] || {};
      const tabs = [['overview', 'Overview'], ['register', `Risk Register (${S.R.length})`], ['issues', `Issue Log (${S.I.length})`], ['key', `Key Risks vs Schedule (${latest('key').v.length})`], ['supply', `Supply Chain (${latest('supply').v.length})`], ['permits', `Permits (${(D.permits || []).length})`], ['lessons', `Lessons Learnt (${(D.lessons || []).length})`]];
      host.innerHTML = `<div class="card rk-top"><div class="rk-head"><div><h3>Risk &amp; Issue Management</h3>
          <div class="muted small">Weekly report #${S.week ?? '—'}${W.from ? ` · ${fd(W.from)} → ${fd(W.to)}` : weekEnd(S.week) ? ` · week ending ${fd(weekEnd(S.week))}` : ''} · ${Object.keys(D.history).length} weeks of history · source: ${esc(SRC)}</div></div></div>
        <div class="seg rk-tabs" id="rkTabs">${tabs.map(t => `<button data-v="${t[0]}" class="${VIEW === t[0] ? 'on' : ''}">${t[1]}</button>`).join('')}</div></div>
        <div id="rkView"></div>`;
      $$('#rkTabs button').forEach(b => b.onclick = () => { VIEW = b.dataset.v; render(); });
      const V = { overview, register: regView, issues: issueView, key: keyView, supply: supplyView, permits: permitView, lessons: lessonView }[VIEW] || overview;
      $('#rkView').innerHTML = V(S);
      wire(S);
    } catch (e) {
      console.error(e);
      host.innerHTML = `<div class="card empty"><h3>The risk page could not be drawn</h3><p class="muted">${esc(e.message)}</p>${SRC.includes('local') ? '<p><button class="btn" id="rkFix">Clear the data saved in this browser and reload</button></p>' : ''}</div>`;
      if ($('#rkFix')) $('#rkFix').onclick = async () => { await kvDel('data'); location.reload(); };
    }
  }

  // ---------------- overview ----------------
  function overview(S) {
    const ser = series(), last = ser[ser.length - 1], prev = ser[ser.length - 2];
    const dExp = last && prev && last.expR !== null && prev.expR !== null ? (last.expR + (last.expI || 0)) - (prev.expR + (prev.expI || 0)) : null;
    const vhh = [...S.oT, ...S.oI].filter(x => /^(very high|high)$/i.test(x.rating || '')).length;
    const crit = latest('supply').v.filter(x => /critical/i.test(x.gap || '')).length;
    const top = [...S.oT.map(x => ({ x, k: 'risk', s: x.score })), ...S.oI.map(x => ({ x, k: 'issue', s: x.prio }))].sort((a, b) => (b.s || 0) - (a.s || 0)).slice(0, 10);
    const moves = movements(S);
    return `<div class="kpis rk-kpis">
        <div class="kpi click" data-rk-x="open"><div class="lbl">Open risks <i class="ch-i">ⓘ</i></div><div class="val">${S.oR.length}</div><div class="muted small">${S.oT.length} threats · ${S.oO.length} opportunities · ${S.R.length - S.oR.length} closed</div></div>
        <div class="kpi click" data-rk-x="openi"><div class="lbl">Open issues <i class="ch-i">ⓘ</i></div><div class="val">${S.oI.length}</div><div class="muted small">${S.I.length - S.oI.length} closed · ${S.oI.filter(x => /^yes/i.test(x.esc || '')).length} escalated</div></div>
        <div class="kpi click" data-rk-x="exp"><div class="lbl">Exposure index <i class="ch-i">ⓘ</i></div><div class="val">${nf(S.exp)}</div><div class="muted small">${dExp === null ? 'threats ' + S.expR + ' + issues ' + S.expI : `<b class="${dExp > 0 ? 'neg' : dExp < 0 ? 'pos' : ''}">${dExp > 0 ? '▲ +' : dExp < 0 ? '▼ ' : '► '}${dExp}</b> vs week ${prev.w}`}</div></div>
        <div class="kpi click" data-rk-x="vh"><div class="lbl">Very High · High items <i class="ch-i">ⓘ</i></div><div class="val ${vhh ? 'neg' : ''}">${vhh}</div><div class="muted small">open threats and issues</div></div>
        <div class="kpi click" data-rk-x="overdue"><div class="lbl">Overdue actions <i class="ch-i">ⓘ</i></div><div class="val ${S.overdue.length ? 'neg' : ''}">${S.overdue.length}</div><div class="muted small">action date passed, not completed</div></div>
        <div class="kpi click" data-rk-x="lli"><div class="lbl">Critical long-lead items <i class="ch-i">ⓘ</i></div><div class="val ${crit ? 'neg' : ''}">${crit}</div><div class="muted small">of ${latest('supply').v.length} tracked</div></div>
      </div>
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Heat map — open threats</h3><div class="seg" id="rkHm"><button data-h="current" class="${F.hm === 'current' ? 'on' : ''}">Current</button><button data-h="target" class="${F.hm === 'target' ? 'on' : ''}">Target (after response)</button></div></div>${heat(S.oT, F.hm === 'target')}
          <p class="muted small">Score = likelihood × the highest of the six impacts (cost, time, scope, quality, HSE, stakeholders). Click a cell for its risks.${S.oO.length ? ` · ${S.oO.length} open opportunities are not shown (negative scores).` : ''}</p></div>
        <div class="card"><div class="card-h"><h3>Exposure index by week</h3><span class="muted small">sum of open threat scores + open issue priorities</span></div><div class="chart-box"><canvas id="rkTrend"></canvas></div></div>
      </div>
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Top open items</h3></div>${tbl([['ID'], ['Title'], ['Score', 1], ['Rating'], ['Trend'], ['Owner / action owner']], top.map(o => `<tr class="click" data-rk-open="${o.k}:${esc(o.x.id)}"><td class="mono">${esc(o.x.id)}</td><td class="rk-t">${esc(o.x.title)}</td><td class="n"><b>${o.s ?? '—'}</b></td><td>${chip(o.x.rating)}</td><td>${o.k === 'risk' ? trendI(o.x.trend) : '<span class="muted small">issue</span>'}</td><td class="small">${esc(o.x.actOwner || o.x.owner || '')}</td></tr>`))}</div>
        <div class="card"><div class="card-h"><h3>What moved since week ${moves.pw ?? '—'}</h3></div>${moves.rows.length ? tbl([['ID'], ['Title'], ['Was', 1], ['Now', 1], ['Change', 1]], moves.rows.map(m => `<tr class="click" data-rk-open="${m.k}:${esc(m.id)}"><td class="mono">${esc(m.id)}</td><td class="rk-t">${esc(m.title)}</td><td class="n">${m.was ?? '<span class="muted">new</span>'}</td><td class="n">${m.now ?? '<span class="muted">closed</span>'}</td><td class="n ${m.d > 0 ? 'neg' : m.d < 0 ? 'pos' : ''}">${m.d === null ? '' : (m.d > 0 ? '+' : '') + m.d}</td></tr>`)) : '<p class="muted">No score changes since the previous weekly register.</p>'}</div>
      </div>
      <div class="card"><div class="card-h"><h3>Open items by rating</h3></div><div class="rk-sev">${['Very High', 'High', 'Medium', 'Low', 'Very Low'].map(r => { const a = S.oT.filter(x => x.rating === r).length, b = S.oI.filter(x => x.rating === r).length, o = S.oO.filter(x => x.rating === r).length; return `<div class="rk-sevc ${RCLS[r]}"><b>${a + b}</b><span>${r}</span><em>${a} threats · ${b} issues${o ? ` · ${o} opp.` : ''}</em></div>`; }).join('')}</div></div>`;
  }
  function movements(S) {
    const ser = series(); if (ser.length < 2) return { pw: null, rows: [] };
    const now = ser[ser.length - 1].H, was = ser[ser.length - 2].H, rows = [];
    const cmp = (a, b, k) => { const m = {}; (b || []).forEach(x => { m[x[0]] = x; }); (a || []).forEach(x => { const o = m[x[0]], nowS = /^open/i.test(x[1] || '') ? x[2] : null, wasS = o && /^open/i.test(o[1] || '') ? o[2] : null; if (nowS !== wasS) rows.push({ k, id: x[0], now: nowS, was: wasS, d: nowS !== null && wasS !== null ? nowS - wasS : null }); }); };
    cmp(now.r, was.r, 'risk'); cmp(now.i, was.i, 'issue');
    const title = r => ((r.k === 'risk' ? S.R : S.I).find(x => x.id === r.id) || {}).title || '';
    rows.forEach(r => { r.title = title(r); });
    return { pw: ser[ser.length - 2].w, rows: rows.sort((a, b) => Math.abs(b.d || 99) - Math.abs(a.d || 99)) };
  }
  function heat(list, target) {
    const cell = {}; list.forEach(x => { const L = target ? x.tL : x.L, I = maxImp(target ? x.timp : x.imp); if (!L || !I) return; (cell[L + '|' + I] = cell[L + '|' + I] || []).push(x); });
    const LN = ['', 'Highly Unlikely', 'Unlikely', 'Possible', 'Likely', 'Almost Certain'], IN = ['', 'Negligible', 'Minor', 'Significant', 'Major', 'Catastrophic'];
    let h = '<div class="rk-hm"><div class="rk-hm-y">LIKELIHOOD</div><div class="rk-hm-g">';
    for (let L = 5; L >= 1; L--) {
      h += `<div class="rk-hm-l">${LN[L]}</div>`;
      for (let I = 1; I <= 5; I++) { const s = L * I, b = P.band(s), xs = cell[L + '|' + I] || []; h += `<div class="rk-hm-c ${RCLS[b]} ${xs.length ? 'click' : ''}" ${xs.length ? `data-rk-cell="${L}|${I}|${target ? 1 : 0}"` : ''} title="L${L} × I${I} = ${s} (${b})"><span class="rk-hm-s">${s}</span>${xs.map(x => `<b>${esc(x.id.replace(/^.*-0*/, ''))}</b>`).join('')}</div>`; }
    }
    h += '<div></div>' + IN.slice(1).map(n => `<div class="rk-hm-x">${n}</div>`).join('') + '</div><div class="rk-hm-xl">IMPACT</div></div>';
    return h;
  }

  // ---------------- register / issues ----------------
  const tbl = (head, rows) => `<div class="table-wrap"><table class="tbl small"><thead><tr>${head.map(h => `<th class="${h[1] ? 'n' : ''}">${h[0]}</th>`).join('')}</tr></thead><tbody>${rows.join('') || `<tr><td colspan="${head.length}" class="muted">Nothing to show</td></tr>`}</tbody></table></div>`;
  function regView(S) {
    let L = S.R.filter(x => (!F.rs || (F.rs === 'Open' ? isOpen(x) : !isOpen(x))) && (!F.rt || (F.rt === 'Opportunity') === isOpp(x)) && (!F.rr || x.rating === F.rr));
    if (F.rq) { const q = F.rq.toLowerCase(); L = L.filter(x => JSON.stringify(x).toLowerCase().includes(q)); }
    L.sort((a, b) => (isOpen(b) - isOpen(a)) || Math.abs(b.score || 0) - Math.abs(a.score || 0));
    const rows = L.map(x => { const due = x.revDate || x.actDate, dd = days(due), late = isOpen(x) && dd !== null && dd < 0 && !/^(closed|completed?)$/i.test(x.actStatus || '');
      return `<tr class="click" data-rk-open="risk:${esc(x.id)}"><td class="mono">${esc(x.id)}</td><td class="rk-t"><b>${esc(x.title)}</b><div class="muted small">${esc(x.type)}${x.prox ? ' · ' + esc(x.prox) : ''}</div></td><td class="n">${x.L ?? '—'}</td><td class="n">${maxImp(x.imp) || '—'}</td><td class="n"><b>${x.score ?? '—'}</b></td><td>${chip(x.rating)}</td><td class="n">${x.tscore ?? '—'}</td><td>${trendI(x.trend)}</td><td class="small">${esc(x.strategy || '')}</td><td class="small">${esc(x.actOwner || '')}</td><td class="${late ? 'neg' : ''}">${fd(due)}${late ? `<div class="small">${-dd} d overdue</div>` : ''}</td><td class="n">${x.actPct === null ? '—' : Math.round(x.actPct * 100) + '%'}</td><td><span class="status ${isOpen(x) ? 'warn' : 'good'}">${esc(x.status)}</span></td></tr>`; });
    return `<div class="card"><div class="card-h"><h3>Risk register — week ${S.week}</h3><div class="rk-filt">
        <select id="rkRs"><option value="Open">Open</option><option value="Closed">Closed</option><option value="">All</option></select>
        <select id="rkRt"><option value="">Threats & opportunities</option><option value="Threat">Threats</option><option value="Opportunity">Opportunities</option></select>
        <select id="rkRr"><option value="">All ratings</option>${['Very High', 'High', 'Medium', 'Low', 'Very Low'].map(r => `<option>${r}</option>`).join('')}</select>
        <input type="search" id="rkRq" placeholder="Search…" value="${esc(F.rq)}"></div></div>
      ${tbl([['ID'], ['Risk'], ['L', 1], ['Max impact', 1], ['Score', 1], ['Rating'], ['Target', 1], ['Trend'], ['Strategy'], ['Action owner'], ['Action due'], ['Done', 1], ['Status']], rows)}
      <p class="muted small">${L.length} of ${S.R.length} risks · click a row for cause → event → impact, the six impact ratings, the response plan and the score history.</p></div>`;
  }
  function issueView(S) {
    let L = S.I.filter(x => !F.is || (F.is === 'Open' ? isOpen(x) : !isOpen(x)));
    if (F.iq) { const q = F.iq.toLowerCase(); L = L.filter(x => JSON.stringify(x).toLowerCase().includes(q)); }
    L.sort((a, b) => (isOpen(b) - isOpen(a)) || (b.prio || 0) - (a.prio || 0));
    const rows = L.map(x => { const dd = days(x.planDate), late = isOpen(x) && dd !== null && dd < 0;
      return `<tr class="click" data-rk-open="issue:${esc(x.id)}"><td class="mono">${esc(x.id)}</td><td class="rk-t"><b>${esc(x.title)}</b><div class="muted small">${esc(x.cat || '')}${x.sub ? ' · ' + esc(x.sub) : ''}</div></td><td class="n">${x.U ?? '—'}</td><td class="n">${maxImp(x.imp) || '—'}</td><td class="n"><b>${x.prio ?? '—'}</b></td><td>${chip(x.rating)}</td><td class="small">${esc(x.owner || '')}</td><td class="${late ? 'neg' : ''}">${fd(x.planDate)}${late ? `<div class="small">${-dd} d overdue</div>` : ''}</td><td class="small">${esc(x.resStatus || '')}</td><td>${x.risk ? `<a class="rk-lnk" data-rk-open="risk:${esc(x.risk)}">${esc(x.risk)}</a>` : ''}</td><td><span class="status ${isOpen(x) ? 'warn' : 'good'}">${esc(x.status)}</span></td></tr>`; });
    return `<div class="card"><div class="card-h"><h3>Issue log — week ${S.iweek}</h3><div class="rk-filt"><select id="rkIs"><option value="Open">Open</option><option value="Closed">Closed</option><option value="">All</option></select><input type="search" id="rkIq" placeholder="Search…" value="${esc(F.iq)}"></div></div>
      ${tbl([['ID'], ['Issue'], ['Urgency', 1], ['Max impact', 1], ['Priority', 1], ['Rating'], ['Action owner'], ['Planned resolution'], ['Resolution'], ['From risk'], ['Status']], rows)}
      <p class="muted small">Priority = urgency × the highest impact. An issue is a risk that has happened — "From risk" opens the original risk.</p></div>`;
  }

  // ---------------- key risks vs P6 ----------------
  function keyView() {
    const K = latest('key').v;
    const t0 = Math.min(...K.flatMap(k => [k.lateStart, k.ceaFS, k.mustStart].filter(Boolean).map(Date.parse)), today()), t1 = Math.max(...K.flatMap(k => [k.lateStart, k.fcStart, k.ceaFF].filter(Boolean).map(Date.parse)), today());
    const x = t => ((Date.parse(t) - t0) / (t1 - t0 || 1) * 100).toFixed(2);
    const rows = K.map(k => {
      const bar = `<div class="rk-tl">${k.ceaFS && k.ceaFF ? `<i class="rk-cea" style="left:${x(k.ceaFS)}%;width:${Math.max(0.6, x(k.ceaFF) - x(k.ceaFS))}%" title="CEA ${fd(k.ceaFS)} → ${fd(k.ceaFF)}"></i>` : ''}${k.lateStart ? `<b class="rk-ls" style="left:${x(k.lateStart)}%" title="Late start of the impacted activity ${fd(k.lateStart)}"></b>` : ''}${k.mustStart ? `<b class="rk-ms" style="left:${x(k.mustStart)}%" title="CEA must start by ${fd(k.mustStart)}"></b>` : ''}<b class="rk-td" style="left:${x(new Date(today()).toISOString().slice(0, 10))}%" title="Today"></b></div>`;
      return `<tr class="click" data-rk-key="${esc(k.id)}"><td class="mono">${esc(k.id)}</td><td class="rk-t"><b>${esc((k.title || '').split('\n')[0])}</b><div class="muted small">${esc(k.cat || '')} · ${esc(k.area || '')}</div></td><td>${chip(k.severity)}</td><td class="small rk-a">${actLink(k.act)}</td><td class="nowrap">${fd(k.lateStart)}<div class="muted small">fc ${fd(k.fcStart)}</div></td><td class="n ${k.remain < 0 ? 'neg' : 'pos'}"><b>${k.remain ?? '—'}</b></td><td class="nowrap">${fd(k.mustStart)}</td><td class="rk-bar">${bar}<div class="muted small">${esc(k.ceaStatus || '')}${k.trend ? ' · ' + esc(k.trend) : ''}</div></td></tr>`;
    });
    return `<div class="card"><div class="card-h"><h3>Key risks &amp; issues vs the P6 schedule</h3><span class="muted small">Weekly report — impacted activity, its late start and the Critical Enabling Action (CEA)</span></div>
      <p class="small rk-lg"><i class="rk-cea"></i> Critical Enabling Action window &nbsp; <b class="rk-ls"></b> late start of the impacted activity &nbsp; <b class="rk-ms"></b> CEA must start by &nbsp; <b class="rk-td"></b> today</p>
      ${tbl([['ID'], ['Item'], ['Severity'], ['First impacted P6 activity'], ['Late start / forecast'], ['Time left (d)', 1], ['CEA must start by'], ['CEA timeline · status']], rows)}
      <p class="muted small"><b>Time left after response</b> = the impacted activity's late start − the CEA forecast finish (− most-likely duration of the secondary actions); negative = the response finishes after the activity had to start. <b>CEA must start by</b> = late start − CEA most-likely duration − secondary actions. Activity IDs found in the P6 programme open its details.</p></div>`;
  }

  // ---------------- supply chain ----------------
  function supplyView() {
    const all = latest('supply').v;
    let L = all.filter(x => !F.ss || (x.gap || '') === F.ss);
    if (F.sq) { const q = F.sq.toLowerCase(); L = L.filter(x => JSON.stringify(x).toLowerCase().includes(q)); }
    L = [...L].sort((a, b) => (a.variance ?? 999) - (b.variance ?? 999));
    const cnt = k => all.filter(x => (x.gap || '') === k).length, stg = {}; all.forEach(x => { stg[x.stage || '—'] = (stg[x.stage || '—'] || 0) + 1; });
    const rows = L.map(x => `<tr><td class="rk-t"><b>${esc(x.item)}</b><div class="muted small">${esc(x.cat || '')} · ${esc(x.vendor || '')} · ${esc(x.origin || '')} · ${esc(x.mode || '')}</div></td><td>${x.gap ? `<span class="status ${/critical/i.test(x.gap) ? 'bad' : /monitor/i.test(x.gap) ? 'warn' : 'good'}">${esc(x.gap)}</span>` : ''}</td><td class="n ${x.variance < 0 ? 'neg' : 'pos'}"><b>${x.variance ?? '—'}</b></td><td class="small">${esc(x.stage || '')}</td><td class="nowrap">${fd(x.expected)}${x.delivered ? `<div class="pos small">delivered ${fd(x.delivered)}</div>` : ''}</td><td class="nowrap">${fd(x.needBL)}<div class="muted small">latest ${fd(x.needFC)}</div></td><td class="small rk-a">${esc(x.activity || '')}<div>${x.actId ? (P6(x.actId) ? `<a class="rk-act" data-act="${esc(x.actId)}">${esc(x.actId)}</a>` : `<span class="mono muted">${esc(x.actId)}</span>`) : ''}</div></td><td class="n">${nf(x.qty, 2)} <span class="muted small">${esc(x.unit || '')}</span><div class="muted small">on site ${nf(x.onSite, 2)}</div></td><td class="n">${x.lead ?? '—'}</td></tr>`);
    return `<div class="kpis rk-kpis"><div class="kpi"><div class="lbl">Items tracked</div><div class="val">${all.length}</div><div class="muted small">data date ${fd(latest('supply').w !== null ? D.weeks[latest('supply').w].supplyDate : null)}</div></div>
        <div class="kpi"><div class="lbl">Critical</div><div class="val neg">${cnt('Critical')}</div><div class="muted small">expected later than needed</div></div><div class="kpi"><div class="lbl">Monitor</div><div class="val">${cnt('Monitor')}</div></div><div class="kpi"><div class="lbl">OK</div><div class="val pos">${cnt('OK')}</div></div>
        <div class="kpi"><div class="lbl">By stage</div><div class="small">${Object.entries(stg).sort().map(([k, v]) => `${esc(k)}: <b>${v}</b>`).join('<br>')}</div></div></div>
      <div class="card"><div class="card-h"><h3>Long-lead items — procurement &amp; supply chain</h3><div class="rk-filt"><select id="rkSs"><option value="">All</option><option>Critical</option><option>Monitor</option><option>OK</option></select><input type="search" id="rkSq" placeholder="Search item, vendor, activity…" value="${esc(F.sq)}"></div></div>
      ${tbl([['Item / category · vendor'], ['Gap'], ['Variance (d)', 1], ['Stage'], ['Expected at site'], ['Needed by (baseline / latest)'], ['Needed for (P6)'], ['Qty', 1], ['Lead time (d)', 1]], rows)}
      <p class="muted small"><b>Variance</b> = needed-by date (approved baseline) − expected delivery date; negative = the material arrives after the baseline date of the activity that needs it.</p></div>`;
  }

  // ---------------- permits / lessons ----------------
  function permitView() {
    const L = D.permits || [];
    const st = {}; L.forEach(x => { st[x.status || '—'] = (st[x.status || '—'] || 0) + 1; });
    const rows = L.map(x => { const d = days(x.expiry); return `<tr><td class="mono">${esc(x.ref)}</td><td><b>${esc(x.title)}</b><div class="muted small">${esc(x.type || '')}${x.from !== null && x.to !== null ? ` · Ch ${(x.from / 1000).toFixed(3)} → ${(x.to / 1000).toFixed(3)}` : ''}</div></td><td class="small">${esc(x.authority || '')}</td><td class="mono small">${esc(x.no || '')}</td><td>${fd(x.submitted)}</td><td>${fd(x.approved)}</td><td>${fd(x.expiry)}</td><td class="n ${d !== null && d < 30 ? 'neg' : ''}">${d === null ? '—' : d}</td><td><span class="status ${/approved/i.test(x.status || '') ? 'good' : /reject/i.test(x.status || '') ? 'bad' : 'warn'}">${esc(x.status || '—')}</span></td><td class="small">${esc(x.next || x.remarks || '')}</td></tr>`; });
    const soon = L.filter(x => { const d = days(x.expiry); return d !== null && d <= 30; }).length;
    return `<div class="kpis rk-kpis"><div class="kpi"><div class="lbl">Approvals &amp; permits</div><div class="val">${L.length}</div></div>${Object.entries(st).map(([k, v]) => `<div class="kpi"><div class="lbl">${esc(k)}</div><div class="val">${v}</div></div>`).join('')}<div class="kpi"><div class="lbl">Expired or expiring ≤ 30 d</div><div class="val ${soon ? 'neg' : ''}">${soon}</div><div class="muted small">counted to today</div></div></div>
      <div class="card"><div class="card-h"><h3>Approvals &amp; permits register</h3></div>${tbl([['Ref'], ['Title'], ['Authority'], ['Permit No.'], ['Submitted'], ['Approved'], ['Expiry'], ['Days left', 1], ['Status'], ['Next action']], rows)}</div>`;
  }
  function lessonView() {
    const L = D.lessons || [];
    return `<div class="card"><div class="card-h"><h3>Lessons learnt</h3></div>${tbl([['#', 1], ['Date'], ['Raised by'], ['Discipline'], ['Lesson'], ['Root cause'], ['Impact'], ['Recommended actions'], ['Implemented'], ['Status']],
      L.map(x => `<tr><td class="n">${x.n ?? ''}</td><td>${fd(x.date)}</td><td class="small">${esc(x.by || '')}<div class="muted">${esc(x.entity || '')}</div></td><td class="small">${esc(x.discipline || '')}</td><td><b>${esc(x.title)}</b><div class="small">${multi(x.desc)}</div></td><td class="small">${multi(x.cause)}</td><td class="small">${esc(x.impacts.join(', '))}</td><td class="small">${multi(x.recommended)}</td><td class="small">${multi(x.implemented)}</td><td>${x.status ? `<span class="status ${/complete/i.test(x.status) ? 'good' : 'warn'}">${esc(x.status)}</span>` : ''}</td></tr>`))}</div>`;
  }

  // ---------------- detail windows ----------------
  const impRow = (o, t) => `<table class="tbl small rk-imp"><thead><tr><th></th>${Object.values(DIMN).map(n => `<th class="n">${n}</th>`).join('')}</tr></thead><tbody><tr><td>Current</td>${Object.keys(DIMN).map(k => `<td class="n">${o[k] ?? '—'}</td>`).join('')}</tr>${t ? `<tr><td>Target</td>${Object.keys(DIMN).map(k => `<td class="n">${t[k] ?? '—'}</td>`).join('')}</tr>` : ''}</tbody></table>`;
  function histOf(k, id) { return series().map(s => { const a = (k === 'risk' ? s.H.r : s.H.i) || [], x = a.find(y => y[0] === id); return x ? { w: s.w, st: x[1], v: x[2] } : null; }).filter(Boolean); }
  function riskDetail(id) {
    const S = stats(), x = S.R.find(r => r.id === id); if (!x) return { title: id, body: '<p>Not in the latest register.</p>' };
    const h = histOf('risk', id), iss = S.I.filter(i => i.risk === id), mi = maxImp(x.imp), mt = maxImp(x.timp);
    return { title: `${esc(x.id)} — ${esc(x.title)}`, sub: `${esc(x.type)} · ${esc(x.status)} · owner ${esc(x.owner || '—')} · raised by ${esc(x.raisedBy || '—')} on ${fd(x.entry)}`,
      body: `<div class="rk-cei"><div><span>Cause</span>${multi(x.cause)}</div><div><span>Risk event</span>${multi(x.event)}</div><div><span>Impact</span>${multi(x.impact)}</div></div>
        <div class="ch-formula"><b>Score ${x.score ?? '—'} (${esc(x.rating || '—')})</b> = likelihood ${x.L ?? '—'} × highest impact ${mi || '—'}${x.tscore !== null && x.tscore !== undefined ? ` &nbsp;→&nbsp; <b>target ${x.tscore} (${esc(x.trating || '—')})</b> = ${x.tL ?? '—'} × ${mt || '—'} after the response` : ''}<br>Proximity: ${esc(x.prox || '—')} · Trend: ${esc(x.trend || '—')} ${trendI(x.trend)} · Strategy: ${esc(x.strategy || '—')}${x.comm ? ' · Communicate: ' + esc(x.comm) : ''}${x.esc ? ' · Escalate: ' + esc(x.esc) : ''}</div>
        ${impRow(x.imp, x.timp)}
        <h4 class="dsec">Response plan</h4><div class="rk-two"><div><span>Planned actions</span>${multi(x.planned)}</div><div><span>Implemented actions</span>${multi(x.implemented)}</div></div>
        <p class="small">Action owner <b>${esc(x.actOwner || '—')}</b> · due ${fd(x.actDate)}${x.revDate ? ` · revised ${fd(x.revDate)}` : ''} · ${x.actPct === null ? '—' : Math.round(x.actPct * 100) + '% complete'} · ${esc(x.actStatus || '')}</p>
        ${h.length ? `<h4 class="dsec">Score by week</h4><div class="rk-hist">${h.map(p => `<div><b>${p.v ?? '—'}</b><span>wk ${p.w}</span><em>${esc(p.st || '')}</em></div>`).join('')}</div>` : ''}
        ${iss.length ? `<h4 class="dsec">Issues raised from this risk</h4>${iss.map(i => `<p><a class="rk-lnk" data-rk-open="issue:${esc(i.id)}">${esc(i.id)}</a> ${esc(i.title)} · priority ${i.prio ?? '—'} · ${esc(i.status)}</p>`).join('')}` : ''}` };
  }
  function issueDetail(id) {
    const S = stats(), x = S.I.find(r => r.id === id); if (!x) return { title: id, body: '<p>Not in the latest issue log.</p>' };
    const h = histOf('issue', id), k = latest('key').v.find(y => y.id === id);
    return { title: `${esc(x.id)} — ${esc(x.title)}`, sub: `${esc(x.cat || '')}${x.sub ? ' · ' + esc(x.sub) : ''} · ${esc(x.status)} · raised by ${esc(x.raisedBy || '—')} on ${fd(x.entry)}`,
      body: `<div class="rk-cei"><div><span>Description</span>${multi(x.desc)}</div><div><span>Impact</span>${multi(x.impact)}</div></div>
        <div class="ch-formula"><b>Priority ${x.prio ?? '—'} (${esc(x.rating || '—')})</b> = urgency ${x.U ?? '—'} × highest impact ${maxImp(x.imp) || '—'}${x.risk ? ` · from risk <a class="rk-lnk" data-rk-open="risk:${esc(x.risk)}">${esc(x.risk)}</a>` : ''}${x.esc ? ` · escalated: ${esc(x.esc)}${x.escDate ? ' (' + fd(x.escDate) + ')' : ''}` : ''}</div>
        ${impRow(x.imp)}
        <h4 class="dsec">Resolution</h4><div class="rk-two"><div><span>Planned actions</span>${multi(x.planned)}</div><div><span>Implemented actions</span>${multi(x.implemented)}</div></div>
        <p class="small">Action owner <b>${esc(x.owner || '—')}</b> · planned resolution ${fd(x.planDate)}${x.resDate ? ` · resolved ${fd(x.resDate)}` : ''} · ${esc(x.resStatus || '')}</p>
        ${k ? `<h4 class="dsec">In the weekly key risks report</h4>${keyBody(k)}` : ''}
        ${h.length ? `<h4 class="dsec">Priority by week</h4><div class="rk-hist">${h.map(p => `<div><b>${p.v ?? '—'}</b><span>wk ${p.w}</span><em>${esc(p.st || '')}</em></div>`).join('')}</div>` : ''}` };
  }
  const keyBody = k => `<div class="ch-formula">First impacted activity: ${actLink(k.act)}<br>Late start <b>${fd(k.lateStart)}</b> · forecast start <b>${fd(k.fcStart)}</b> · ${esc(k.float || '')}<br>
      Critical Enabling Action: ${multi(k.cea)}<br>CEA ${fd(k.ceaFS)} → ${fd(k.ceaFF)}${k.ceaAS ? ` (started ${fd(k.ceaAS)})` : ''} · duration min / most likely / max = ${k.dMin ?? '—'} / ${k.dML ?? '—'} / ${k.dMax ?? '—'} d${k.sea ? `<br>Then: ${multi(k.sea)} (${k.seaDur ?? '—'} d)` : ''}<br>
      <b>Time left after response: ${k.remain ?? '—'} d</b> · CEA must start by <b>${fd(k.mustStart)}</b> · ${esc(k.ceaStatus || '')} · confidence ${esc(k.confidence || '—')} · ${esc(k.trend || '')}</div>
      <div class="rk-two"><div><span>Planned actions</span>${multi(k.planned)}</div><div><span>Status</span>${multi(k.actStatus)}</div></div>`;
  function keyDetail(id) { const k = latest('key').v.find(y => y.id === id); if (!k) return { title: id, body: '' }; return { title: `${esc(k.id)} — ${esc((k.title || '').split('\n')[0])}`, sub: `${esc(k.type || '')} · ${esc(k.cat || '')} · severity ${esc(k.severity || '—')} · ${esc(k.area || '')}`, body: keyBody(k) + `<p><a class="rk-lnk" data-rk-open="${/^ISU/.test(k.id) ? 'issue' : 'risk'}:${esc(k.id)}">Open the ${/^ISU/.test(k.id) ? 'issue' : 'risk'} →</a></p>` }; }

  // ---------------- "where does this number come from?" ----------------
  function explain(key) {
    const S = stats(), ser = series();
    const list = (arr, k) => tbl([['ID'], ['Title'], [k === 'risk' ? 'Score' : 'Priority', 1], ['Rating']], arr.map(x => `<tr class="click" data-rk-open="${k}:${esc(x.id)}"><td class="mono">${esc(x.id)}</td><td>${esc(x.title)}</td><td class="n">${k === 'risk' ? x.score ?? '—' : x.prio ?? '—'}</td><td>${chip(x.rating)}</td></tr>`));
    if (key === 'open') return { title: `Open risks: ${S.oR.length}`, body: `<div class="ch-formula">Rows of the <b>Risk Register</b> (week ${S.week}, sheet MASTER) whose Status is <b>Open</b> — ${S.oT.length} threats and ${S.oO.length} opportunities. ${S.R.length - S.oR.length} risks are closed.</div>` + list(S.oR, 'risk') };
    if (key === 'openi') return { title: `Open issues: ${S.oI.length}`, body: `<div class="ch-formula">Rows of the <b>Issue Log</b> (week ${S.iweek}, sheet MASTER) whose Status is <b>Open</b>.</div>` + list(S.oI, 'issue') };
    if (key === 'exp') return { title: `Exposure index: ${S.exp}`, body: `<div class="ch-formula"><b>Exposure index = Σ score of the open threats + Σ priority of the open issues = ${S.expR} + ${S.expI} = ${S.exp}</b><br>Score = likelihood × the highest impact; priority = urgency × the highest impact. Opportunities (negative scores) and closed items are not counted. It falls as risks are treated or closed.</div>`
        + tbl([['Week'], ['Week ending'], ['Threats', 1], ['Issues', 1], ['Exposure', 1], ['Open risks', 1], ['Open issues', 1]], ser.map(s => `<tr><td>${s.w}</td><td>${fd(s.to)}</td><td class="n">${s.expR ?? '—'}</td><td class="n">${s.expI ?? '—'}</td><td class="n"><b>${s.expR === null ? '—' : s.expR + (s.expI || 0)}</b></td><td class="n">${s.openR ?? '—'}</td><td class="n">${s.openI ?? '—'}</td></tr>`))
        + '<h4 class="dsec">Open threats</h4>' + list(S.oT, 'risk') + '<h4 class="dsec">Open issues</h4>' + list(S.oI, 'issue') };
    if (key === 'vh') { const a = [...S.oT, ...S.oI].filter(x => /^(very high|high)$/i.test(x.rating || '')); return { title: `Very High / High items: ${a.length}`, body: '<div class="ch-formula">Open threats with a score of 12 or more and open issues with a priority of 12 or more (12–16 High, 20–25 Very High).</div>' + list(a.filter(x => /^RSK/.test(x.id)), 'risk') + list(a.filter(x => /^ISU/.test(x.id)), 'issue') }; }
    if (key === 'overdue') return { title: `Overdue actions: ${S.overdue.length}`, body: `<div class="ch-formula">Open risks whose action date (revised date when given) is before today and whose action is not completed, and open issues whose planned resolution date is before today and not complete.</div>` + tbl([['ID'], ['Title'], ['Due'], ['Days late', 1], ['Owner']], S.overdue.sort((a, b) => Date.parse(a.d) - Date.parse(b.d)).map(o => `<tr class="click" data-rk-open="${o.k}:${esc(o.x.id)}"><td class="mono">${esc(o.x.id)}</td><td class="rk-t">${esc(o.x.title)}</td><td>${fd(o.d)}</td><td class="n neg">${-days(o.d)}</td><td class="small">${esc(o.x.actOwner || o.x.owner || '')}</td></tr>`)) };
    if (key === 'lli') { const a = latest('supply').v.filter(x => /critical/i.test(x.gap || '')); return { title: `Critical long-lead items: ${a.length}`, body: '<div class="ch-formula">Items of the Supply Chain Status Survey marked <b>Critical</b> — expected at site later than the date the dependent P6 activity needs them.</div>' + tbl([['Item'], ['Stage'], ['Expected'], ['Needed (BL)'], ['Variance (d)', 1]], a.map(x => `<tr><td>${esc(x.item)}</td><td class="small">${esc(x.stage || '')}</td><td>${fd(x.expected)}</td><td>${fd(x.needBL)}</td><td class="n neg">${x.variance ?? '—'}</td></tr>`)) }; }
    return null;
  }

  // ---------------- events / charts ----------------
  function wire(S) {
    const sel = (id, k) => { const e = $(id); if (e) { e.value = F[k]; e.onchange = () => { F[k] = e.value; render(); }; } };
    sel('#rkRs', 'rs'); sel('#rkRt', 'rt'); sel('#rkRr', 'rr'); sel('#rkIs', 'is'); sel('#rkSs', 'ss');
    const q = (id, k) => { const e = $(id); if (e) e.oninput = () => { F[k] = e.value; clearTimeout(q.t); q.t = setTimeout(() => { render(); const n = $(id); if (n) { n.focus(); n.setSelectionRange(n.value.length, n.value.length); } }, 300); }; };
    q('#rkRq', 'rq'); q('#rkIq', 'iq'); q('#rkSq', 'sq');
    $$('#rkHm button').forEach(b => b.onclick = () => { F.hm = b.dataset.h; render(); });
    const c = $('#rkTrend');
    if (c) {
      const ser = series(), css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
      if (wire.ch) wire.ch.destroy();
      wire.ch = new Chart(c, { type: 'bar', data: { labels: ser.map(s => 'Wk ' + s.w), datasets: [
        { label: 'Open threats (Σ score)', data: ser.map(s => s.expR), backgroundColor: css('--s2'), stack: 'e' },
        { label: 'Open issues (Σ priority)', data: ser.map(s => s.expI), backgroundColor: css('--s1'), stack: 'e' },
        { label: 'Open risks + issues', type: 'line', data: ser.map(s => s.openR === null ? null : s.openR + (s.openI || 0)), borderColor: css('--s3'), backgroundColor: css('--s3'), yAxisID: 'y1', tension: .25, pointRadius: 3 }] },
        options: A.baseOpts({ scales: { x: { stacked: true }, y: { stacked: true, title: { display: true, text: 'Exposure', color: css('--text-2') } }, y1: { position: 'right', beginAtZero: true, grid: { display: false }, title: { display: true, text: 'Open items', color: css('--text-2') } } } }) });
    }
  }
  document.addEventListener('click', e => {
    const host = $('#riskBody'), md = e.target.closest('.modal');
    if (!host || (!host.contains(e.target) && !md)) return;
    if (e.target.closest('[data-act]')) return;   // P6 activity → handled by the schedule page
    const o = e.target.closest('[data-rk-open]'), x = e.target.closest('[data-rk-x]'), cl = e.target.closest('[data-rk-cell]'), k = e.target.closest('[data-rk-key]');
    let v = null;
    if (o) { const [kind, id] = o.dataset.rkOpen.split(':'); v = kind === 'risk' ? riskDetail(id) : issueDetail(id); }
    else if (x) v = explain(x.dataset.rkX);
    else if (k) v = keyDetail(k.dataset.rkKey);
    else if (cl) { const [L, I, t] = cl.dataset.rkCell.split('|').map(Number), S = stats(); const a = S.oT.filter(r => (t ? r.tL : r.L) === L && maxImp(t ? r.timp : r.imp) === I); v = { title: `${t ? 'Target' : 'Current'} — likelihood ${L} × impact ${I} = ${L * I}`, body: tbl([['ID'], ['Title'], ['Score', 1], ['Rating']], a.map(r => `<tr class="click" data-rk-open="risk:${esc(r.id)}"><td class="mono">${esc(r.id)}</td><td>${esc(r.title)}</td><td class="n">${t ? r.tscore : r.score}</td><td>${chip(t ? r.trating : r.rating)}</td></tr>`)) }; }
    if (v) { e.stopPropagation(); A.Details.open(() => v); }
  });

  // ---------------- import (owner) ----------------
  function renderImport() {
    const host = $('#riskImport'); if (!host) return;
    host.innerHTML = `<label class="drop" id="rkDrop"><input type="file" id="rkFile" accept=".xlsx,.xlsm" multiple><span class="drop-ic">⚠</span><span><b>Drop this week's risk files here</b> — Risk Register, Issue Log, Weekly Risks &amp; Issues Report, Supply Chain Status Survey (and, when they change, the Lessons Learnt and Approvals &amp; Permits registers)</span><span class="muted small">Each file is recognised by its sheets; the week number is read from the file name (…_49.xlsx). Several weeks at once is fine — older weeks feed the trend.</span></label>
      <div id="rkStatus" class="muted small xer-status">${D ? `Weeks loaded: ${Object.keys(D.history).join(', ')} (${esc(SRC)})` : ''}</div>
      <div class="row-btns"><button class="btn danger" id="rkClear">↺ Clear local imports</button></div>`;
    $('#rkFile').onchange = e => importFiles([...e.target.files]);
    const dr = $('#rkDrop');
    dr.ondragover = e => { e.preventDefault(); dr.classList.add('over'); }; dr.ondragleave = () => dr.classList.remove('over');
    dr.ondrop = e => { e.preventDefault(); dr.classList.remove('over'); importFiles([...e.dataTransfer.files]); };
    $('#rkClear').onclick = async () => { await kvDel('data'); if (window.PUBLISHER) PUBLISHER.changed(); D = null; await load(); $('#rkStatus').textContent = 'Local imports cleared — showing the published data.'; };
  }
  async function importFiles(files) {
    const st = $('#rkStatus'), msgs = [], parsed = [];
    for (const f of files) {
      try { parsed.push(P.parse(XLSX, XLSX.read(new Uint8Array(await f.arrayBuffer()), { type: 'array' }), f.name)); }
      catch (e) { msgs.push(`✗ ${f.name}: ${e.message}`); }
    }
    // a file without a week number takes the week of the other files dropped with it
    const wk = parsed.map(r => r.week).filter(Boolean), def = wk.length ? Math.max(...wk) : null;
    let base = D ? JSON.parse(JSON.stringify(D)) : null;
    parsed.sort((a, b) => (a.week || def || 0) - (b.week || def || 0)).forEach(r => {
      if (!r.week && !['lessons', 'permits'].includes(r.kind)) r.week = def;
      base = P.merge(base, r);
      const n = Array.isArray(r.payload) ? r.payload.length : (r.payload.items || []).length;
      msgs.push(`✓ ${r.file} → ${{ register: 'Risk Register', issues: 'Issue Log', key: 'Key risks report', supply: 'Supply chain survey', lessons: 'Lessons learnt', permits: 'Approvals & permits' }[r.kind]}${r.week ? ' · week ' + r.week : ''} · ${n} rows`);
    });
    if (parsed.length) { D = base; SRC = 'local import (not published yet)'; await kvSet('data', D); render(); renderImport(); if (window.PUBLISHER) PUBLISHER.changed(); }
    $('#rkStatus').innerHTML = msgs.map(esc).join('<br>') + (parsed.length && window.PUBLISHER ? '<br>Publish with the bar at the top to update the public link.' : '');
  }
  async function localData() { const v = await kvGet('data'); return v ? JSON.stringify(v) : null; }

  window.RISK = { load, render, localData, get data() { return D; } };
  const prev = A.onTab;
  A.onTab = n => { if (prev) prev(n); if (n === 'risk') render(); };
  load();
})();
