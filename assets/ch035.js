/* Ch 0.00 – 3.50 — daily progress of the main carriage (first 3.5 km), one entry per DTR day folder:
   - progress against the recovery plan from the "… - Recovery.xlsx" report (11 scopes weighted by budget)
   - the teams and equipment of the day from the "Production Tracking Progress Report"
   - the "3.5KM Daily Dashboard" PowerPoint, shown as slides
   Published copy: data/ch035.json + data/ch035/<date>.pptx. New days are imported from the Import tab
   (kept in this browser until published with the publish bar). */
(function () {
  'use strict';

  // ---------------- workbook → day (shared with the build script, runs in Node too) ----------------
  const DAY = 864e5, X0 = Date.UTC(1899, 11, 30);
  const isNum = v => typeof v === 'number' && isFinite(v);
  const dstr = v => isNum(v) && v > 20000 ? new Date(X0 + Math.round(v) * DAY).toISOString().slice(0, 10) : (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v) ? v.slice(0, 10) : null);
  const tstr = v => { if (!isNum(v)) return typeof v === 'string' ? v.trim() : null; const m = Math.round((v % 1) * 1440); return String(Math.floor(m / 60) % 24).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0'); };
  const num = (v, d = 5) => isNum(v) ? +v.toFixed(d) : null;
  const txt = v => v === null || v === undefined ? null : String(v).replace(/\s+/g, ' ').trim() || null;
  // always from A1, so the column numbers below are the sheet's own columns
  const sheet = (XL, wb, re) => { const n = wb.SheetNames.find(s => re.test(s.trim())); if (!n || !wb.Sheets[n]['!ref']) return null; const rg = XL.utils.decode_range(wb.Sheets[n]['!ref']); rg.s.r = 0; rg.s.c = 0; return XL.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true, range: rg }); };
  const cell = (R, r, c) => (R[r] || [])[c] ?? null;

  // the day a file belongs to: the date in its name (DTR folder files are named by day), else its report date
  const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  function fileDate(name) {
    name = name || '';
    let m = /(\d{1,2})[-_ ]([A-Za-z]{3})[a-z]*[-_ ](\d{4})/.exec(name); if (m && MON[m[2].toLowerCase()]) return `${m[3]}-${String(MON[m[2].toLowerCase()]).padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    m = /(\d{2})\.(\d{2})\.(\d{4})/.exec(name); if (m) return `${m[3]}-${m[2]}-${m[1]}`;
    m = /(20\d{2})-(\d{2})-(\d{2})/.exec(name); if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    m = /(?:^|\D)(2\d)(\d{2})(\d{2})(?:\D|$)/.exec(name); if (m && +m[2] >= 1 && +m[2] <= 12) return `20${m[1]}-${m[2]}-${m[3]}`;
    return null;
  }
  const skey = s => { const k = (s || '').toLowerCase().replace(/[^a-z]/g, ''); return { stormwater: 'storm', security: 'securitycamera', securitycameraducts: 'securitycamera', streetlightingducts: 'streetlighting' }[k] || k; };

  /* One workbook → { kind, date, rep, prog?, works? }
     kind 'rec': the Recovery report (sheets Report + Weight%) — progress against the recovery plan,
                 11 scopes weighted by their budgeted cost
     kind 'pt' : the Production Tracking Progress Report — the teams / equipment of the day (and, when a day
                 has no Recovery file, its progress from "Plan & Actual %") */
  function parseWorkbook(XL, wb, fileName, forDate) {
    const R = sheet(XL, wb, /^report$/i);
    if (!R) throw new Error('No "Report" sheet — expected the Recovery or the Production Tracking Progress Report workbook');
    let rep = null, no = null, rem = null;
    for (let r = 0; r < 14; r++) for (let c = 0; c < 20; c++) {
      const v = txt(cell(R, r, c)); if (!v) continue;
      if (/^report date/i.test(v)) for (let k = c + 1; k < c + 4 && !rep; k++) rep = dstr(cell(R, r, k));
      if (/^report no/i.test(v)) for (let k = c + 1; k < c + 4 && !no; k++) no = txt(cell(R, r, k));
      if (/^remaining day/i.test(v)) for (let k = c + 1; k < c + 4 && rem === null; k++) if (isNum(cell(R, r, k))) rem = cell(R, r, k);
    }
    const date = forDate || fileDate(fileName) || rep;
    if (!date) throw new Error('Report date not found');
    // status by work item (rows above the activity table)
    const hdr = R.findIndex(row => row && /^wbs\s*\/\s*activity/i.test(txt(row[3]) || ''));
    const sum = [];
    let grp = '';
    for (let r = 14; r < (hdr > 0 ? hdr - 2 : 60); r++) {
      const item = txt(cell(R, r, 5)); if (!item || /^planned$/i.test(item)) continue;
      if (txt(cell(R, r, 0))) grp = txt(cell(R, r, 0));
      sum.push([grp, item, /\/\//.test(item) ? 1 : 0, num(cell(R, r, 6)), num(cell(R, r, 7)), num(cell(R, r, 8)), num(cell(R, r, 10), 2), num(cell(R, r, 11), 2), dstr(cell(R, r, 12)), dstr(cell(R, r, 13)), num(cell(R, r, 14))]);
    }
    // activity table: section → group (has its own progress) → activity
    const acts = [];
    if (hdr > 0) for (let r = hdr + 1; r < R.length; r++) {
      const id = txt(cell(R, r, 3)), nm = txt(cell(R, r, 5));
      if (!id && !nm) continue;
      const pp = num(cell(R, r, 8)), ap = num(cell(R, r, 11));
      const k = nm ? 'a' : (pp === null && ap === null ? 's' : 'g');
      acts.push([k, id, nm, dstr(cell(R, r, 6)), dstr(cell(R, r, 7)), pp, dstr(cell(R, r, 9)), dstr(cell(R, r, 10)), ap, num(cell(R, r, 12), 0), num(cell(R, r, 13), 0), dstr(cell(R, r, 14)), dstr(cell(R, r, 15)), txt(cell(R, r, 16))]);
    }
    const W = sheet(XL, wb, /^weight\s*%?$/i);
    const P = sheet(XL, wb, /^plan\s*&\s*actual/i);
    let sys = [], overall = null, wsum = null, kind = 'pt';
    if (W) {
      // Recovery: weights = budgeted amount of each scope; planned / actual = the scope's line in the Report
      // (the Weight% sheet's own % columns are typed and not updated every day — kept only for reference)
      kind = 'rec';
      const h = W.findIndex(row => row && /^scope$/i.test(txt(row[0]) || ''));
      const rows = [];
      for (let r = h + 1; h >= 0 && r < W.length; r++) {
        const row = W[r] || [], n = txt(row[0]);
        if (row.some(x => /^sum$/i.test(txt(x) || ''))) { const v = row.filter(isNum); wsum = { plan: num(v[0]), act: num(v[1]) }; break; }
        if (n && isNum(row[1])) rows.push({ n, amt: row[1], tp: num(row[3]), ta: num(row[4]) });
      }
      const tot = rows.reduce((s, x) => s + x.amt, 0) || 1;
      const heads = {}; sum.filter(x => x[2]).forEach(x => { heads[skey(x[0])] = x; });
      sys = rows.map(x => { const hd = heads[skey(x.n)]; return [x.n, num(x.amt / tot, 6), hd ? hd[4] : x.tp, hd ? hd[5] : x.ta, Math.round(x.amt), hd ? 1 : 0]; });
      overall = { plan: num(sys.reduce((s, x) => s + x[1] * (x[2] || 0), 0)), act: num(sys.reduce((s, x) => s + x[1] * (x[3] || 0), 0)) };
    } else if (P) {
      const h = P.findIndex(row => row && /^items$/i.test(txt(row[0]) || ''));
      for (let r = h + 1; h >= 0 && r < P.length; r++) {
        const row = P[r] || [];
        if (/^sum$/i.test(txt(row[3]) || '')) { overall = { plan: num(row[4]), act: num(row[5]) }; break; }
        if (txt(row[0])) sys.push([txt(row[0]), num(row[3]), num(row[1]), num(row[2]), null, 1]);
      }
      if (!overall && sys.length) overall = { plan: num(sys.reduce((s, x) => s + (x[1] || 0) * (x[2] || 0), 0)), act: num(sys.reduce((s, x) => s + (x[1] || 0) * (x[3] || 0), 0)) };
    }
    const prog = { rep, file: fileName || null, no, rem, overall, sys, sum, acts, wsum };
    const out = { kind, date, rep, prog };
    if (kind === 'pt') out.works = works(XL, wb, date, fileName);
    return out;
  }

  // teams (left block) and equipment (right block) of one day, from the Production Tracking Log
  function works(XL, wb, date, fileName) {
    const L = sheet(XL, wb, /^production tracking log$/i) || [];
    const lh = L.findIndex(row => row && /nos of labou?r/i.test(txt(row[3]) || ''));
    const w = { lab: [], mac: [], wsrc: 'log', wnote: null, wfile: fileName || null };
    for (let r = lh + 1; lh >= 0 && r < L.length; r++) {
      const row = L[r] || [];
      if (dstr(row[2]) === date && (row[3] !== null || txt(row[7]))) w.lab.push([num(row[3], 0), txt(row[4]), txt(row[5]), txt(row[6]), txt(row[7]), txt(row[8]), num(row[9], 2), txt(row[10]), tstr(row[11]), tstr(row[12])]);
      if (dstr(row[18]) === date && (row[19] !== null || txt(row[20]))) w.mac.push([num(row[19], 0), txt(row[20]), txt(row[21]), txt(row[22]), txt(row[23]), txt(row[24]), num(row[25], 2), txt(row[26]), tstr(row[27]), tstr(row[28])]);
    }
    // not in the log: use the daily sheet, but only when it carries this day's date
    if (!w.lab.length || !w.mac.length) {
      const S = sheet(XL, wb, /^production tracking$/i) || [];
      let sd = null; for (let r = 0; r < 8 && !sd; r++) for (let c = 0; c < 8 && !sd; c++) if (/^date/i.test(txt(cell(S, r, c)) || '')) sd = dstr(cell(S, r, c + 1));
      const none = !w.lab.length && !w.mac.length;
      if (sd === date) {
        const got = { lab: [], mac: [] };
        let mode = null;
        S.forEach(row => {
          const a = txt(row && row[2]) || '';
          if (/nos of labou?r/i.test(a)) { mode = 'lab'; return; }
          if (/nos of equipment|machinery/i.test(a)) { mode = /nos of/i.test(a) ? 'mac' : 'wait'; return; }
          if (mode === 'wait' && /nos of/i.test(a)) { mode = 'mac'; return; }
          if (!mode || mode === 'wait' || !row || (!isNum(row[2]) && !txt(row[6]))) return;
          got[mode].push([num(row[2], 0), txt(row[3]), txt(row[4]), txt(row[5]), txt(row[6]), txt(row[7]), num(row[8], 2), txt(row[9]), tstr(row[10]), tstr(row[11])]);
        });
        if (none) { w.lab = got.lab; w.mac = got.mac; w.wsrc = 'sheet'; w.wnote = 'Not in the Production Tracking Log — taken from the daily "Production Tracking" sheet.'; }
        else if (!w.mac.length && got.mac.length) { w.mac = got.mac; w.wnote = 'Equipment is not in the Production Tracking Log for this day — taken from the daily "Production Tracking" sheet.'; }
        else if (!w.lab.length && got.lab.length) { w.lab = got.lab; w.wnote = 'Teams are not in the Production Tracking Log for this day — taken from the daily "Production Tracking" sheet.'; }
      } else if (none) { w.wsrc = null; w.wnote = sd ? `No works entered for this day: the log has no ${date} rows and the daily sheet still shows ${sd}.` : 'No works entered for this day.'; }
    }
    return w;
  }

  // add one parsed file to the data set (a day = Recovery progress + works of the day + dashboard deck)
  function merge(D, res) {
    D = D || { v: 2, days: [] };
    D.v = 2; delete D.log;
    let d = D.days.find(x => x.date === res.date);
    if (!d) { d = { date: res.date, src: null, lab: [], mac: [], wsrc: null, wnote: null }; D.days.push(d); }
    if (res.kind === 'rec' || (res.kind === 'pt' && d.src !== 'rec')) Object.assign(d, res.prog, { src: res.kind });
    if (res.works) Object.assign(d, res.works);
    if (res.deck) d.deck = res.deck;
    D.days.sort((a, b) => a.date.localeCompare(b.date));
    // a daily sheet that repeats the previous day's works line for line was copied, not filled in
    const key = x => x.lab.map(y => y.slice(1, 7).join('|')).join('\n');
    D.days.forEach((x, i) => {
      if (x.wsrc !== 'sheet' && x.wsrc !== 'copy') return;
      const p = D.days[i - 1], same = p && x.lab.length && key(x) === key(p);
      x.wsrc = same ? 'copy' : 'sheet';
      x.wnote = same ? `Not in the Production Tracking Log. The daily sheet lists exactly the same works as ${p.date} (copied), so they are shown but not counted in the period totals.` : 'Not in the Production Tracking Log — taken from the daily "Production Tracking" sheet.';
    });
    return D;
  }
  const PARSER = { parseWorkbook, merge, fileDate };
  if (typeof window === 'undefined') { module.exports = PARSER; return; }

  // ---------------- page ----------------
  const A = window.APP;
  const $ = s => document.querySelector(s);
  const $$ = s => [...document.querySelectorAll(s)];
  const esc = A.esc;
  const IDB = 'trd_ch035';
  const RENDERER = 'assets/vendor/pptx-renderer/pptx-renderer.browser.es.js';
  let D = null, SRC = '', SEL = null, VIEW = 'day', LOADED = false, SLIDE = 0;
  const pc = (v, d = 2) => v === null || v === undefined ? '—' : (v * 100).toFixed(d) + '%';
  const pcd = (v, d = 2) => v === null || v === undefined || !isFinite(v) ? '—' : (v > 0 ? '+' : '') + (v * 100).toFixed(d) + '%';
  const fd = s => s ? new Date(s + 'T00:00:00Z').toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: '2-digit', timeZone: 'UTC' }) : '—';
  const fdw = s => s ? new Date(s + 'T00:00:00Z').toLocaleDateString('en-GB', { weekday: 'short', day: '2-digit', month: 'short', timeZone: 'UTC' }) : '—';
  const nf = (v, d = 0) => v === null || v === undefined ? '—' : Number(v).toLocaleString('en-US', { maximumFractionDigits: d });
  const dcls = v => v > 0.00005 ? 'pos' : v < -0.00005 ? 'neg' : 'muted';
  const stale = d => d.rep && d.rep !== d.date;

  // IndexedDB: the data set ('data') and imported decks ('deck:<date>')
  const idb = (mode, fn) => new Promise((res, rej) => { const o = indexedDB.open(IDB, 1); o.onupgradeneeded = () => o.result.createObjectStore('kv'); o.onsuccess = () => { const t = o.result.transaction('kv', mode), q = fn(t.objectStore('kv')); t.oncomplete = () => res(q && q.result); t.onerror = () => rej(t.error); }; o.onerror = () => rej(o.error); });
  const kvGet = k => idb('readonly', s => s.get(k)).catch(() => null);
  const kvSet = (k, v) => idb('readwrite', s => s.put(v, k));
  const kvDel = k => idb('readwrite', s => s.delete(k));
  const kvKeys = () => idb('readonly', s => s.getAllKeys()).catch(() => []);

  async function load() {
    const local = await kvGet('data');
    if (local) { D = local; SRC = 'local import (not published yet)'; }
    else {
      try { const r = await fetch('data/ch035.json', { cache: 'no-store' }); if (r.ok) { D = await r.json(); SRC = 'published'; } } catch (e) { }
    }
    LOADED = true;
    if (D && D.days.length && (!SEL || !D.days.some(d => d.date === SEL))) SEL = D.days[D.days.length - 1].date;
    render(); renderImport();
  }
  const prevOf = date => { const i = D.days.findIndex(d => d.date === date); return i > 0 ? D.days[i - 1] : null; };

  function render() {
    const host = $('#chBody'); if (!host) return;
    if (!LOADED) { host.innerHTML = '<div class="card empty">Loading…</div>'; return; }
    if (!D || !D.days.length) { host.innerHTML = `<div class="card empty"><h3>No daily reports yet</h3><p class="muted">Import the Recovery report, the Production Tracking report and the Daily Dashboard from the Import tab.</p></div>`; return; }
    const days = D.days, sel = days.find(d => d.date === SEL) || days[days.length - 1];
    host.innerHTML = `
      <div class="card ch-top">
        <div class="ch-head"><div><h3>Ch 0+000 → 3+500 · Main Carriage — daily progress (Recovery)</h3>
          <div class="muted small">${days.length} days · ${fd(days[0].date)} → ${fd(days[days.length - 1].date)} · progress against the recovery plan · source: ${esc(SRC)}</div></div>
          <div class="seg" id="chView"><button data-v="day" class="${VIEW === 'day' ? 'on' : ''}">Day by day</button><button data-v="cum" class="${VIEW === 'cum' ? 'on' : ''}">Cumulative — all days</button></div></div>
        <div class="ch-days">${VIEW === 'day' ? `<button class="btn ghost" id="chPrev" title="Previous day">◀</button>` : ''}${days.map(d => `<button class="ch-day ${VIEW === 'day' && d.date === sel.date ? 'on' : ''} ${stale(d) ? 'stale' : ''}" data-ch-day="${d.date}" title="${stale(d) ? 'Recovery file not updated — report of ' + fd(d.rep) : ''}"><b>${fdw(d.date)}</b><span>${pc(d.overall && d.overall.act)}${stale(d) ? ' *' : ''}</span></button>`).join('')}${VIEW === 'day' ? `<button class="btn ghost" id="chNext" title="Next day">▶</button>` : ''}</div>
        ${days.some(stale) ? '<div class="muted small" style="margin-top:6px">* the Recovery file in that day\'s folder is an earlier report (not updated that day)</div>' : ''}
      </div>
      ${VIEW === 'day' ? dayHtml(sel) : cumHtml()}`;
    $$('#chView button').forEach(b => b.onclick = () => { VIEW = b.dataset.v; render(); });
    $$('[data-ch-day]').forEach(b => b.onclick = () => { if (SEL !== b.dataset.chDay) SLIDE = 0; SEL = b.dataset.chDay; VIEW = 'day'; render(); });
    const i = days.indexOf(sel);
    if ($('#chPrev')) { $('#chPrev').disabled = i <= 0; $('#chPrev').onclick = () => { SEL = days[i - 1].date; SLIDE = 0; render(); }; }
    if ($('#chNext')) { $('#chNext').disabled = i >= days.length - 1; $('#chNext').onclick = () => { SEL = days[i + 1].date; SLIDE = 0; render(); }; }
    $$('.ch-acts .ch-sec').forEach(r => r.onclick = () => { r.classList.toggle('closed'); let n = r.nextElementSibling; while (n && !n.classList.contains('ch-sec')) { n.classList.toggle('hid', r.classList.contains('closed')); n = n.nextElementSibling; } });
    if ($('#chActQ')) $('#chActQ').oninput = e => { const q = e.target.value.trim().toLowerCase(); $$('.ch-acts tbody tr').forEach(tr => { tr.style.display = !q || tr.classList.contains('ch-sec') || tr.textContent.toLowerCase().includes(q) ? '' : 'none'; }); };
    if ($('#chXlsx')) $('#chXlsx').onclick = exportXlsx;
    drawCharts(sel);
    if (VIEW === 'day') showDeck(sel);
  }

  // ---------------- one day ----------------
  function dayHtml(d) {
    const p = prevOf(d.date), o = d.overall || {}, po = p && p.overall;
    const inc = po ? o.act - po.act : null;
    const labN = d.lab.reduce((s, x) => s + (x[0] || 0), 0), macN = d.mac.reduce((s, x) => s + (x[0] || 0), 0);
    const spi = o.plan ? o.act / o.plan : null;
    const prevSys = {}; (p ? p.sys : []).forEach(s => { prevSys[skey(s[0])] = s; });
    const prevAct = {}; (p ? p.acts : []).forEach(a => { if (a[1]) prevAct[a[1] + '|' + a[2]] = a[8]; });
    const sysRows = d.sys.map(s => { const q = prevSys[skey(s[0])], dv = q ? (s[3] - q[3]) : null; return `<tr><td><b>${esc(s[0])}</b></td><td class="n">${s[4] ? nf(s[4]) : ''}</td><td class="n">${pc(s[1], 1)}</td><td class="n">${pc(s[2], 1)}</td><td class="n">${pc(s[3], 1)}</td><td>${bar(s[3], s[2])}</td><td class="n">${pc(s[1] * s[3], 2)}</td><td class="n ${dcls(dv)}">${q && dv ? pcd(dv, 2) : ''}</td></tr>`; }).join('');
    const sumRows = d.sum.map(s => `<tr class="${s[2] ? 'ch-grp' : ''}"><td>${s[2] ? `<b>${esc(s[1].replace(/\s*\/\/.*$/, ''))}</b>` : '&nbsp;&nbsp;' + esc(s[1])}</td><td class="n">${pc(s[4], 0)}</td><td class="n">${pc(s[5], 1)}</td><td>${bar(s[5], s[4])}</td><td class="n">${pc(s[3], 1)}</td><td class="n">${nf(s[6])}</td><td class="n">${nf(s[7])}</td><td>${fd(s[8])}</td><td class="${s[9] && s[8] && s[9] > s[8] ? 'neg' : ''}">${fd(s[9])}</td><td class="n">${s[10] === null ? '' : s[10].toFixed(2)}</td></tr>`).join('');
    const actRows = d.acts.map(a => {
      if (a[0] === 's') return `<tr class="ch-sec click"><td colspan="13"><span class="tg">▾</span> ${esc(a[1])}</td></tr>`;
      const dv = a[1] && prevAct[a[1] + '|' + a[2]] !== undefined && a[8] !== null ? a[8] - prevAct[a[1] + '|' + a[2]] : null;
      if (a[0] === 'g') return `<tr class="ch-g"><td colspan="2"><b>${esc(a[1])}</b></td><td></td><td></td><td class="n">${pc(a[5], 0)}</td><td></td><td></td><td class="n"><b>${pc(a[8], 1)}</b></td><td>${bar(a[8], a[5])}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 1) : ''}</td><td></td><td></td><td></td></tr>`;
      return `<tr><td class="mono">${esc(a[1])}</td><td>${esc(a[2])}</td><td>${fd(a[3])}</td><td>${fd(a[4])}</td><td class="n">${pc(a[5], 0)}</td><td>${fd(a[6])}</td><td>${fd(a[7])}</td><td class="n">${pc(a[8], 1)}</td><td>${bar(a[8], a[5])}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 1) : ''}</td><td class="n ${a[9] < 0 ? 'neg' : ''}">${a[9] ?? ''}</td><td class="n ${a[10] !== null && a[10] < 0 ? 'neg' : ''}">${a[10] ?? ''}</td><td>${fd(a[12])}${a[13] ? ` <span class="muted small" title="${esc(a[13])}">ⓘ</span>` : ''}</td></tr>`;
    }).join('');
    const work = (rows, isMac) => (d.wnote && !isMac ? `<p class="ch-note ${d.wsrc === 'sheet' ? '' : 'warn'}">${esc(d.wnote)}</p>` : '') + (rows.length ? `<div class="table-wrap"><table class="tbl small"><thead><tr><th class="n">Nos</th><th>${isMac ? 'Equipment' : 'Team'}</th><th>Group</th><th>Activity</th><th>Work description</th><th>Chainage</th><th class="n">Qty</th><th>Unit</th><th>Time</th></tr></thead><tbody>${rows.map(x => `<tr><td class="n">${nf(x[0])}</td><td>${esc(x[1] || '')}</td><td><span class="chip">${esc(x[2] || '')}</span></td><td>${esc(x[3] || '')}</td><td class="desc">${esc(x[4] || '')}</td><td>${esc(x[5] || '')}</td><td class="n">${nf(x[6], 2)}</td><td>${esc(x[7] || '')}</td><td class="muted">${x[8] ? esc(x[8]) + '–' + esc(x[9] || '') : ''}</td></tr>`).join('')}</tbody></table></div>` : '');
    return `
      ${stale(d) ? `<p class="ch-note warn">The Recovery file in the ${fdw(d.date)} folder is still the report of <b>${fdw(d.rep)}</b> — the progress figures below are as of ${fd(d.rep)}.</p>` : ''}
      <div class="kpis ch-kpis">
        <div class="kpi"><div class="lbl">Cumulative actual</div><div class="val">${pc(o.act)}</div><div class="muted small">weighted by budget, ${d.sys.length} scopes</div></div>
        <div class="kpi"><div class="lbl">Planned (recovery plan)</div><div class="val">${pc(o.plan)}</div><div class="muted small">variance <b class="${o.act < o.plan ? 'neg' : 'pos'}">${pcd(o.act - o.plan)}</b></div></div>
        <div class="kpi"><div class="lbl">Progress vs previous day</div><div class="val ${dcls(inc)}">${inc === null ? '—' : pcd(inc, 2)}</div><div class="muted small">${p ? 'since ' + fdw(p.date) : 'first day'}</div></div>
        <div class="kpi"><div class="lbl">SPI</div><div class="val ${spi !== null && spi < .85 ? 'neg' : ''}">${spi === null ? '—' : spi.toFixed(2)}</div><div class="muted small">actual ÷ planned</div></div>
        <div class="kpi"><div class="lbl">Manpower · equipment</div><div class="val">${d.wsrc === null ? '—' : nf(labN) + ' · ' + nf(macN)}</div><div class="muted small">${d.wsrc === null ? 'not entered' : d.lab.length + ' teams · ' + d.mac.length + ' equipment lines'}</div></div>
        <div class="kpi"><div class="lbl">Days to contract completion</div><div class="val">${d.rem ?? '—'}</div><div class="muted small">as of ${fdw(d.rep || d.date)}</div></div>
      </div>
      <div class="card ch-dash"><div class="card-h"><h3>Daily Dashboard · ${fdw(d.date)}</h3>
        <div class="ch-dash-bar">${d.deck ? `<div class="seg" id="chSlides"></div><button class="btn ghost" id="chSlPrev" title="Previous slide">◀</button><button class="btn ghost" id="chSlNext" title="Next slide">▶</button><button class="btn ghost" id="chFull" title="Full screen">⛶</button><a class="btn ghost" id="chDl" title="Download the PowerPoint">⬇ .pptx</a>` : ''}</div></div>
        <div class="ch-deck" id="chDeck">${d.deck ? '<div class="muted">Opening the presentation…</div>' : '<div class="muted">No Daily Dashboard for this day.</div>'}</div></div>
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Planned vs actual up to ${fd(d.date)}</h3></div><div class="chart-box"><canvas id="chCum"></canvas></div></div>
        <div class="card"><div class="card-h"><h3>Progress by scope · ${fd(d.rep || d.date)}</h3><span class="muted small">weight = share of the budgeted cost</span></div>
          <div class="table-wrap"><table class="tbl"><thead><tr><th>Scope</th><th class="n">Budget SAR</th><th class="n">Weight</th><th class="n">Planned</th><th class="n">Actual</th><th style="width:100px"></th><th class="n" title="weight × actual">Earned</th><th class="n">Δ day</th></tr></thead>
          <tbody>${sysRows}<tr class="tot"><td><b>Total</b></td><td class="n">${nf(d.sys.reduce((s, x) => s + (x[4] || 0), 0))}</td><td class="n">100%</td><td class="n">${pc(o.plan, 1)}</td><td class="n"><b>${pc(o.act)}</b></td><td>${bar(o.act, o.plan)}</td><td class="n"><b>${pc(o.act)}</b></td><td class="n ${dcls(inc)}">${inc ? pcd(inc, 2) : ''}</td></tr></tbody></table></div></div>
      </div>
      <div class="card"><div class="card-h"><h3>Status by work item · ${fd(d.rep || d.date)}</h3><span class="muted small">Target / current = quantity per day needed / achieved</span></div>
        <div class="table-wrap"><table class="tbl"><thead><tr><th>Item</th><th class="n">Planned</th><th class="n">Actual</th><th style="width:110px"></th><th class="n">Remaining</th><th class="n">Target / day</th><th class="n">Current / day</th><th>Planned finish</th><th>Estimate finish</th><th class="n">SPI</th></tr></thead><tbody>${sumRows}</tbody></table></div></div>
      <div class="card"><div class="card-h"><h3>Works done on ${fdw(d.date)} — teams (${d.lab.length})</h3><span class="muted small">${nf(labN)} labour · from the Production Tracking report</span></div>${work(d.lab)}</div>
      <div class="card"><div class="card-h"><h3>Equipment on ${fdw(d.date)} (${d.mac.length})</h3><span class="muted small">${nf(macN)} units</span></div>${work(d.mac, true)}</div>
      <div class="card ch-acts"><div class="card-h"><h3>Activities · ${fd(d.rep || d.date)}</h3><input type="search" id="chActQ" placeholder="Search ID or activity…"></div>
        <div class="table-wrap"><table class="tbl small"><thead><tr><th>WBS / Activity ID</th><th>Activity</th><th>Planned start</th><th>Planned finish</th><th class="n">Planned</th><th>Actual start</th><th>Actual finish</th><th class="n">Actual</th><th style="width:90px"></th><th class="n" title="Actual % change since the previous day">Δ day</th><th class="n" title="Start variance (days)">S.Var</th><th class="n" title="Finish variance (days)">F.Var</th><th>Estimate finish</th></tr></thead><tbody>${actRows}</tbody></table></div></div>`;
  }
  const bar = (a, p) => a === null || a === undefined ? '' : `<div class="pbar"><div class="t"><i style="width:${Math.min(100, a * 100)}%"></i>${p !== null && p !== undefined ? `<span class="pl" style="left:${Math.min(100, p * 100)}%"></span>` : ''}</div></div>`;

  // ---------------- Daily Dashboard (PowerPoint rendered as slides) ----------------
  let LIB = null;
  const lib = () => LIB || (LIB = import(new URL(RENDERER, document.baseURI).href));
  const DECKS = {};
  async function deckBytes(d) { const loc = await kvGet('deck:' + d.date); if (loc) return loc.bytes; const r = await fetch(d.deck); if (!r.ok) throw new Error('Cannot load the presentation (' + r.status + ')'); return new Uint8Array(await r.arrayBuffer()); }
  function deck(d) {
    return DECKS[d.date] || (DECKS[d.date] = (async () => {
      const L = await lib(), bytes = await deckBytes(d);
      const host = document.createElement('div'); host.className = 'jm-offscreen'; document.body.appendChild(host);
      const viewer = await L.PptxViewer.open(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), host, { renderMode: 'slide', zipLimits: L.RECOMMENDED_ZIP_LIMITS, fitMode: 'contain' });
      return { viewer, host, bytes };
    })().catch(e => { delete DECKS[d.date]; throw e; }));
  }
  async function showDeck(d) {
    const box = $('#chDeck'); if (!box || !d.deck) return;
    try {
      const K = await deck(d);
      if (!box.isConnected || SEL !== d.date) return;
      box.innerHTML = ''; box.appendChild(K.host); K.host.className = 'jm-deck-in';
      const n = K.viewer.slideCount; SLIDE = Math.min(SLIDE, n - 1);
      await K.viewer.goToSlide(SLIDE);
      const seg = $('#chSlides');
      const pos = () => { $$('#chSlides button').forEach(b => b.classList.toggle('on', +b.dataset.sl === SLIDE)); $('#chSlPrev').disabled = SLIDE <= 0; $('#chSlNext').disabled = SLIDE >= n - 1; };
      seg.innerHTML = Array.from({ length: n }, (_, i) => `<button data-sl="${i}" title="Slide ${i + 1}">${i + 1}</button>`).join('');
      const go = async i => { SLIDE = Math.max(0, Math.min(n - 1, i)); await K.viewer.goToSlide(SLIDE); pos(); };
      seg.onclick = e => { const b = e.target.closest('[data-sl]'); if (b) go(+b.dataset.sl); };
      $('#chSlPrev').onclick = () => go(SLIDE - 1); $('#chSlNext').onclick = () => go(SLIDE + 1);
      $('#chFull').onclick = () => { const c = $('.ch-dash'); if (document.fullscreenElement) document.exitFullscreen(); else if (c.requestFullscreen) c.requestFullscreen(); };
      const dl = $('#chDl'); dl.href = URL.createObjectURL(new Blob([K.bytes], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' })); dl.download = `3.5KM Daily Dashboard - ${d.date}.pptx`;
      pos();
    } catch (e) { box.innerHTML = `<div class="muted">Could not open the presentation: ${esc(e.message)}</div>`; }
  }
  document.addEventListener('keydown', e => {
    if (!$('#chDeck') || !$('#tab-ch035.active') || /input|select|textarea/i.test(e.target.tagName) || document.querySelector('.modal:not(.hidden)')) return;
    if (e.key === 'ArrowRight' && $('#chSlNext')) $('#chSlNext').click(); else if (e.key === 'ArrowLeft' && $('#chSlPrev')) $('#chSlPrev').click();
  });

  // ---------------- all days (cumulative) ----------------
  // the real reports (a stale copy in a later folder adds no point to the curve)
  const reports = () => { const seen = new Set(); return D.days.filter(d => { const k = d.rep || d.date; if (seen.has(k)) return false; seen.add(k); return true; }); };
  function cumHtml() {
    const days = D.days, names = [];
    days.forEach(d => d.sys.forEach(s => { if (!names.some(n => skey(n) === skey(s[0]))) names.push(s[0]); }));
    const val = (d, n) => { const s = d.sys.find(x => skey(x[0]) === skey(n)); return s ? s[3] : null; };
    const rows = days.map((d, i) => {
      const p = i ? days[i - 1] : null, inc = p ? d.overall.act - p.overall.act : null;
      const labN = d.lab.reduce((s, x) => s + (x[0] || 0), 0), macN = d.mac.reduce((s, x) => s + (x[0] || 0), 0);
      return `<tr class="click ${stale(d) ? 'ch-stale' : ''}" data-ch-day="${d.date}"><td><b>${fdw(d.date)}</b>${stale(d) ? `<div class="muted small">report of ${fd(d.rep)}</div>` : ''}</td>${names.map(n => { const v = val(d, n), q = p ? val(p, n) : null; return `<td class="n">${pc(v, 1)}${q !== null && v !== null && Math.abs(v - q) > 0.00005 ? ` <span class="${dcls(v - q)} small">${pcd(v - q, 1)}</span>` : ''}</td>`; }).join('')}<td class="n">${pc(d.overall.plan, 1)}</td><td class="n"><b>${pc(d.overall.act)}</b></td><td class="n ${dcls(inc)}">${inc ? pcd(inc, 2) : ''}</td>${d.wsrc === null ? '<td class="n muted" colspan="2" title="No works entered for this day">not entered</td>' : `<td class="n">${nf(labN)}${d.wsrc === 'copy' ? ' <span class="muted small" title="Daily sheet copied from the previous day">(copy)</span>' : ''}</td><td class="n">${nf(macN)}</td>`}</tr>`;
    }).join('');
    const R = reports(), first = R[0], last = R[R.length - 1], gain = last.overall.act - first.overall.act;
    const span = Math.max(1, Math.round((Date.parse(last.rep || last.date) - Date.parse(first.rep || first.date)) / DAY));
    const rate = gain / span, need = 1 - last.overall.act;
    const agg = {};
    days.filter(d => d.wsrc !== 'copy').forEach(d => d.lab.forEach(x => { const nm = (x[3] || x[1] || '—').replace(/\s+/g, ' ').trim(), k = nm.toLowerCase() + '|' + (x[7] || '').toUpperCase(); const g = agg[k] || (agg[k] = { act: nm, unit: x[7] || '', q: 0, days: new Set(), men: 0 }); g.q += x[6] || 0; g.days.add(d.date); g.men += x[0] || 0; }));
    const aggRows = Object.values(agg).sort((a, b) => b.days.size - a.days.size || b.q - a.q).map(g => `<tr><td>${esc(g.act)}</td><td class="n">${nf(g.q, 1)}</td><td>${esc(g.unit)}</td><td class="n">${g.days.size}</td><td class="n">${nf(g.men)}</td></tr>`).join('');
    return `
      <div class="kpis ch-kpis">
        <div class="kpi"><div class="lbl">Cumulative actual · ${fd(last.rep || last.date)}</div><div class="val">${pc(last.overall.act)}</div><div class="muted small">planned ${pc(last.overall.plan, 1)} · SPI ${last.overall.plan ? (last.overall.act / last.overall.plan).toFixed(2) : '—'}</div></div>
        <div class="kpi"><div class="lbl">Gained in the period</div><div class="val ${dcls(gain)}">${pcd(gain)}</div><div class="muted small">${fd(first.rep || first.date)} (${pc(first.overall.act)}) → ${fd(last.rep || last.date)}</div></div>
        <div class="kpi"><div class="lbl">Planned in the same period</div><div class="val">${pcd(last.overall.plan - first.overall.plan)}</div><div class="muted small">recovery plan ${pc(first.overall.plan, 1)} → ${pc(last.overall.plan, 1)}</div></div>
        <div class="kpi"><div class="lbl">At this rate, 100% in</div><div class="val">${rate > 0 ? nf(need / rate) + ' d' : '—'}</div><div class="muted small">${R.length} distinct reports · ${pcd(rate, 3)} / day</div></div>
      </div>
      <div class="card"><div class="card-h"><h3>Cumulative progress — planned (recovery) vs actual</h3><button class="btn ghost" id="chXlsx">⬇ Excel (all days)</button></div><div class="chart-box tall"><canvas id="chCum"></canvas></div></div>
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Actual progress gained per report</h3></div><div class="chart-box"><canvas id="chInc"></canvas></div></div>
        <div class="card"><div class="card-h"><h3>Manpower &amp; equipment per day</h3></div><div class="chart-box"><canvas id="chRes"></canvas></div></div>
      </div>
      <div class="card"><div class="card-h"><h3>Cumulative actual by scope, day by day</h3><span class="muted small">Click a day to open it</span></div>
        <div class="table-wrap"><table class="tbl small"><thead><tr><th>Day</th>${names.map(n => `<th class="n">${esc(n)}</th>`).join('')}<th class="n">Planned</th><th class="n">Overall actual</th><th class="n">Δ</th><th class="n">Labour</th><th class="n">Equipment</th></tr></thead><tbody>${rows}</tbody></table></div></div>
      <div class="card"><div class="card-h"><h3>Works logged ${fd(days[0].date)} → ${fd(days[days.length - 1].date)}</h3><span class="muted small">Sum of the daily quantities by activity (copied days left out)</span></div>
        <div class="table-wrap"><table class="tbl"><thead><tr><th>Activity</th><th class="n">Quantity</th><th>Unit</th><th class="n">Days worked</th><th class="n">Labour (man-days)</th></tr></thead><tbody>${aggRows || '<tr><td colspan="5" class="muted">No works</td></tr>'}</tbody></table></div></div>`;
  }

  // ---------------- charts ----------------
  const css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
  const CH = {};
  function chart(id, cfg) { if (CH[id]) CH[id].destroy(); const el = document.getElementById(id); if (el) CH[id] = new Chart(el, cfg); }
  function drawCharts(sel) {
    const R = reports().filter(d => VIEW !== 'day' || (d.rep || d.date) <= (sel.rep || sel.date));
    const labels = R.map(d => fd(d.rep || d.date));
    const pct = v => v + '%';
    chart('chCum', {
      type: 'line',
      data: { labels, datasets: [
        { label: 'Planned (recovery plan)', data: R.map(d => +(d.overall.plan * 100).toFixed(2)), borderColor: css('--s2'), backgroundColor: css('--s2'), borderWidth: 2, borderDash: [6, 4], tension: .2, pointRadius: 3 },
        { label: 'Actual', data: R.map(d => +(d.overall.act * 100).toFixed(3)), borderColor: css('--s1'), backgroundColor: css('--s1'), borderWidth: 3, tension: .2, pointRadius: 4 }] },
      options: A.baseOpts({ scales: { y: { beginAtZero: true, max: 100, ticks: { callback: pct } } }, plugins: { tooltip: { callbacks: { label: c => `${c.dataset.label}: ${c.parsed.y.toFixed(2)}%` } } } })
    });
    if (VIEW !== 'cum') return;
    chart('chInc', { type: 'bar', data: { labels, datasets: [{ label: 'Actual gained (%)', data: R.map((d, i) => i ? +((d.overall.act - R[i - 1].overall.act) * 100).toFixed(3) : null), backgroundColor: css('--s1') }, { label: 'Planned (%)', data: R.map((d, i) => i ? +((d.overall.plan - R[i - 1].overall.plan) * 100).toFixed(3) : null), backgroundColor: css('--s2') }] },
      options: A.baseOpts({ scales: { y: { ticks: { callback: v => v + '%' } } } }) });
    const days = D.days;
    chart('chRes', { type: 'bar', data: { labels: days.map(d => fd(d.date)), datasets: [{ label: 'Labour', data: days.map(d => d.wsrc === null ? null : d.lab.reduce((s, x) => s + (x[0] || 0), 0)), backgroundColor: css('--s3') }, { label: 'Equipment', data: days.map(d => d.wsrc === null ? null : d.mac.reduce((s, x) => s + (x[0] || 0), 0)), backgroundColor: css('--s2') }] }, options: A.baseOpts({}) });
  }

  function exportXlsx() {
    const wb = XLSX.utils.book_new();
    const names = []; D.days.forEach(d => d.sys.forEach(s => { if (!names.includes(s[0])) names.push(s[0]); }));
    const cum = [['Day', 'Report date', ...names, 'Planned (recovery)', 'Overall actual', 'Gained', 'Labour', 'Equipment']].concat(D.days.map((d, i) => [d.date, d.rep, ...names.map(n => { const s = d.sys.find(x => x[0] === n); return s ? s[3] : null; }), d.overall.plan, d.overall.act, i ? d.overall.act - D.days[i - 1].overall.act : null, d.lab.reduce((s, x) => s + (x[0] || 0), 0), d.mac.reduce((s, x) => s + (x[0] || 0), 0)]));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cum), 'Cumulative');
    const sc = [['Day', 'Scope', 'Budget SAR', 'Weight', 'Planned', 'Actual']]; D.days.forEach(d => d.sys.forEach(s => sc.push([d.date, s[0], s[4], s[1], s[2], s[3]])));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sc), 'Scopes by day');
    const acts = [['Day', 'Kind', 'WBS / Activity ID', 'Activity', 'Planned start', 'Planned finish', 'Planned %', 'Actual start', 'Actual finish', 'Actual %', 'S.Var', 'F.Var', 'Estimate start', 'Estimate finish', 'Note']];
    reports().forEach(d => d.acts.forEach(a => acts.push([d.rep || d.date, { s: 'Section', g: 'Group', a: 'Activity' }[a[0]], ...a.slice(1)])));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(acts), 'Activities by report');
    const work = [['Day', 'Kind', 'Nos', 'Team / equipment', 'Group', 'Activity', 'Work description', 'Chainage', 'Qty', 'Unit', 'Start', 'Finish']];
    D.days.forEach(d => { d.lab.forEach(x => work.push([d.date, 'Labour', ...x])); d.mac.forEach(x => work.push([d.date, 'Equipment', ...x])); });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(work), 'Works by day');
    XLSX.writeFile(wb, `Ch-0-3.5-recovery-progress-${D.days[D.days.length - 1].date}.xlsx`);
  }

  // ---------------- import (owner) ----------------
  function renderImport() {
    const host = $('#chImport'); if (!host) return;
    host.innerHTML = `<label class="drop" id="chDrop"><input type="file" id="chFile" accept=".xlsx,.xlsm,.pptx" multiple><span class="drop-ic">🛣</span><span><b>Drop the day's files here</b> — the <b>Recovery</b> report (.xlsx), the <b>Production Tracking</b> report (.xlsx) and the <b>3.5KM Daily Dashboard</b> (.pptx). Several days at once is fine.</span><span class="muted small">The day is read from each file name (e.g. 19-Nov-2026, 19.11.2026 or 261119). A day already loaded is updated.</span></label>
      <div id="chStatus" class="muted small xer-status">${D ? `${D.days.length} days loaded (${esc(SRC)})${D.days.length ? ' · last ' + fd(D.days[D.days.length - 1].date) : ''}` : ''}</div>
      <div class="row-btns"><button class="btn danger" id="chClear">↺ Clear local imports</button></div>`;
    $('#chFile').onchange = e => importFiles([...e.target.files]);
    const dr = $('#chDrop');
    dr.ondragover = e => { e.preventDefault(); dr.classList.add('over'); }; dr.ondragleave = () => dr.classList.remove('over');
    dr.ondrop = e => { e.preventDefault(); dr.classList.remove('over'); importFiles([...e.dataTransfer.files]); };
    $('#chClear').onclick = async () => { for (const k of await kvKeys()) await kvDel(k); Object.keys(DECKS).forEach(k => delete DECKS[k]); if (window.PUBLISHER) PUBLISHER.changed(); D = null; await load(); $('#chStatus').textContent = 'Local imports cleared — showing the published days.'; };
  }
  async function importFiles(files) {
    const st = $('#chStatus'), msgs = [];
    let base = D ? JSON.parse(JSON.stringify(D)) : null;
    // workbooks first (they create the days), decks after
    files.sort((a, b) => /\.pptx$/i.test(a.name) - /\.pptx$/i.test(b.name));
    for (const f of files) {
      try {
        if (/\.pptx$/i.test(f.name)) {
          const date = fileDate(f.name); if (!date) throw new Error('no date in the file name (e.g. … - 261119.pptx)');
          let bytes = new Uint8Array(await f.arrayBuffer());
          if (window.JMEDIA && JMEDIA.scrubDeck) { try { bytes = new Uint8Array(JMEDIA.scrubDeck(bytes)); } catch (e) { } }
          await kvSet('deck:' + date, { name: f.name, bytes }); delete DECKS[date];
          base = merge(base, { date, deck: `data/ch035/${date}.pptx` });
          msgs.push(`✓ ${f.name} → Daily Dashboard of ${fd(date)} (${Math.round(bytes.length / 1024)} kB)`);
          continue;
        }
        const wb = XLSX.read(new Uint8Array(await f.arrayBuffer()), { type: 'array' });
        const res = parseWorkbook(XLSX, wb, f.name);
        base = merge(base, res);
        msgs.push(res.kind === 'rec' ? `✓ ${f.name} → Recovery of ${fd(res.date)}${res.rep && res.rep !== res.date ? ' (report date inside: ' + fd(res.rep) + ')' : ''}: planned ${pc(res.prog.overall.plan)}, actual ${pc(res.prog.overall.act)}, ${res.prog.sys.length} scopes`
          : `✓ ${f.name} → works of ${fd(res.date)}: ${res.works.lab.length} teams, ${res.works.mac.length} equipment${res.works.wnote ? ' — ' + res.works.wnote : ''}`);
      } catch (e) { msgs.push(`✗ ${f.name}: ${e.message}`); }
      st.innerHTML = msgs.map(esc).join('<br>');
    }
    if (base) { base.updated = new Date().toISOString().slice(0, 10); D = base; SRC = 'local import (not published yet)'; await kvSet('data', D); SEL = D.days[D.days.length - 1].date; render(); if (window.PUBLISHER) PUBLISHER.changed(); }
    st.innerHTML = msgs.map(esc).join('<br>') + '<br>' + (window.PUBLISHER ? 'Publish with the bar at the top to update the public link.' : '');
  }

  // for the publish bar
  async function localData() { const v = await kvGet('data'); return v ? JSON.stringify(v) : null; }
  async function localDecks() { const out = []; for (const k of await kvKeys()) if (String(k).startsWith('deck:')) { const v = await kvGet(k); if (v) out.push({ date: k.slice(5), name: v.name, bytes: v.bytes }); } return out; }

  window.CH035 = { load, render, localData, localDecks, parseWorkbook, merge, get data() { return D; } };
  const prev = A.onTab;
  A.onTab = n => { if (prev) prev(n); if (n === 'ch035') render(); };
  load();
})();
