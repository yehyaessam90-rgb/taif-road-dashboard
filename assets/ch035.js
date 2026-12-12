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
  // numbers are sometimes typed as text in the daily sheets ("10", "1,250")
  const num = (v, d = 5) => { if (typeof v === 'string' && /^\s*-?[\d,]+(\.\d+)?\s*$/.test(v)) v = +v.replace(/[,\s]/g, ''); return isNum(v) ? +v.toFixed(d) : null; };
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
    let rep = null, no = null, rem = null, fin = null;
    for (let r = 0; r < 14; r++) for (let c = 0; c < 20; c++) {
      const v = txt(cell(R, r, c)); if (!v) continue;
      if (/^report date/i.test(v)) for (let k = c + 1; k < c + 4 && !rep; k++) rep = dstr(cell(R, r, k));
      if (/^report no/i.test(v)) for (let k = c + 1; k < c + 4 && !no; k++) no = txt(cell(R, r, k));
      if (/^remaining day/i.test(v)) for (let k = c + 1; k < c + 4 && rem === null; k++) if (isNum(cell(R, r, k))) rem = cell(R, r, k);
      if (/completion date/i.test(v)) for (let k = c + 1; k < c + 4 && !fin; k++) fin = dstr(cell(R, r, k));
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
      sum.push([grp, item, /\/\//.test(item) ? 1 : 0, num(cell(R, r, 6)), num(cell(R, r, 7)), num(cell(R, r, 8)), num(cell(R, r, 10), 2), num(cell(R, r, 11), 2), dstr(cell(R, r, 12)), dstr(cell(R, r, 13)), num(cell(R, r, 14)), r + 1, null]);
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
    let sys = [], overall = null, wsum = null, kind = 'pt', wtot = null;
    if (W) {
      // Recovery: weights = budgeted amount of each scope; planned / actual = the scope's line in the Report
      // (the Weight% sheet's own % columns are typed and not updated every day — kept only for reference)
      kind = 'rec';
      const h = W.findIndex(row => row && /^scope$/i.test(txt(row[0]) || ''));
      const rows = [];
      for (let r = h + 1; h >= 0 && r < W.length; r++) {
        const row = W[r] || [], n = txt(row[0]);
        if (row.some(x => /^sum$/i.test(txt(x) || ''))) { const v = row.filter(isNum); wsum = { plan: num(v[0]), act: num(v[1]) }; break; }
        if (n && isNum(row[1])) rows.push({ n, amt: row[1], tp: num(row[3]), ta: num(row[4]), xr: r + 1 });
      }
      const tot = rows.reduce((s, x) => s + x.amt, 0) || 1;
      const heads = {}; sum.filter(x => x[2]).forEach(x => { heads[skey(x[0])] = x; });
      sys = rows.map(x => { const hd = heads[skey(x.n)]; return [x.n, num(x.amt / tot, 6), hd ? hd[4] : x.tp, hd ? hd[5] : x.ta, Math.round(x.amt), hd ? 1 : 0, x.xr, x.tp, x.ta]; });
      wtot = Math.round(tot);
      // the numbers behind each Report line: budget / earned from "Programme", planned units from "Distributed"
      const PG = sheet(XL, wb, /^programme$/i) || [], DS = sheet(XL, wb, /^distributed$/i) || [];
      const k1 = v => (txt(v) || '').toLowerCase(), agg = {};
      const add = (k, i, v) => { const a = agg[k] || (agg[k] = [0, 0, 0, 0, 0]); a[i] += v; };
      PG.forEach((row, i) => { if (i < 9 || !row || !txt(row[8]) || !isNum(row[16])) return; const a = k1(row[8]), b = a + '|' + k1(row[9]); [a, b].forEach(k => { add(k, 0, row[16]); add(k, 1, isNum(row[30]) ? row[30] : 0); add(k, 4, 1); }); });
      const dh = DS[0] || [], ci = re => dh.findIndex(h => re.test(txt(h) || ''));
      const cD = ci(/^date$/i), cU = ci(/daily units/i), cS = ci(/^system$/i), cB = ci(/^subsystem$/i);
      if (cD >= 0 && cU >= 0 && cS >= 0) DS.forEach((row, i) => { if (!i || !row || !isNum(row[cU]) || !txt(row[cS])) return; const a = k1(row[cS]), b = a + '|' + k1(row[cB]), d = dstr(row[cD]); [a, b].forEach(k => { add(k, 3, row[cU]); if (d && d <= rep) add(k, 2, row[cU]); }); });
      sum.forEach(x => { const g = agg[x[2] ? k1(x[0]) : k1(x[0]) + '|' + k1(x[1])]; if (g) x[12] = [Math.round(g[0]), Math.round(g[1]), +g[2].toFixed(2), +g[3].toFixed(2), g[4]]; });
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
    const prog = { rep, file: fileName || null, no, rem, fin, overall, sys, sum, acts, wsum, wtot };
    const out = { kind, date, rep, prog };
    // teams / equipment of the day: any workbook that carries the Production Tracking sheets (a combined
    // Recovery + Production Tracking file has both)
    if (kind === 'pt' || wb.SheetNames.some(n => /^production tracking/i.test(n.trim()))) out.works = works(XL, wb, date, fileName);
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

  // every day has the arrays the page reads (older saved copies may miss some)
  const norm = X => { if (!X || !Array.isArray(X.days)) return null; X.days = X.days.filter(d => d && d.date); X.days.forEach(d => { ['sys', 'sum', 'acts', 'lab', 'mac'].forEach(k => { if (!Array.isArray(d[k])) d[k] = []; }); if (d.wsrc === undefined) d.wsrc = null; }); return X; };
  async function load() {
    let pub = null, local = await kvGet('data');
    try { const r = await fetch('data/ch035.json', { cache: 'no-store' }); if (r.ok) pub = norm(await r.json()); } catch (e) { }
    // a copy saved in this browser by an earlier version of the page is dropped; a current one only
    // replaces the published days it is newer on, and adds the days the site does not have yet
    if (local && local.v !== 2) { await kvDel('data'); local = null; }
    local = norm(local);
    if (local && pub) {
      // merge day by day and field by field: a part only replaces the published one when it has content
      // (e.g. a copy saved before a fix, with no teams, must not hide the published teams)
      const newer = (local.updated || '') >= (pub.updated || '');
      const byDate = {}; pub.days.forEach(d => { byDate[d.date] = Object.assign({}, d); });
      local.days.forEach(L => {
        const Pd = byDate[L.date];
        if (!Pd) { byDate[L.date] = L; return; }
        if (newer && hasProg(L)) ['rep', 'file', 'no', 'rem', 'fin', 'overall', 'sys', 'sum', 'acts', 'wsum', 'wtot', 'src'].forEach(k => { if (L[k] !== undefined) Pd[k] = L[k]; });
        if ((L.lab.length || L.mac.length) && (newer || !(Pd.lab.length || Pd.mac.length))) ['lab', 'mac', 'wsrc', 'wnote', 'wfile'].forEach(k => { Pd[k] = L[k]; });
        if (L.deck) Pd.deck = L.deck;
      });
      const days = Object.values(byDate).sort((a, b) => a.date.localeCompare(b.date));
      if (JSON.stringify(days) === JSON.stringify(pub.days)) { await kvDel('data'); D = pub; SRC = 'published'; }
      else {
        D = Object.assign({}, pub, { days, updated: local.updated > pub.updated ? local.updated : pub.updated });
        SRC = 'published + local import (not published yet)';
        await kvSet('data', D);   // what the publish bar sends is this merged set, never the stale copy
      }
    } else if (local) { D = local; SRC = 'local import (not published yet)'; }
    else { D = pub; SRC = pub ? 'published' : ''; }
    LOADED = true;
    if (D && D.days.length && (!SEL || !D.days.some(d => d.date === SEL))) SEL = D.days[D.days.length - 1].date;
    renderImport(); render();
  }
  const hasProg = d => !!(d && d.overall && isFinite(d.overall.act));
  const PD = () => D.days.filter(hasProg);
  // the previous day that has figures
  const prevOf = date => { const L = PD().filter(d => d.date < date); return L.length ? L[L.length - 1] : null; };

  function render() {
    try { render0(); } catch (e) {
      console.error(e);
      const host = $('#chBody'); if (!host) return;
      host.innerHTML = `<div class="card empty"><h3>This page could not be drawn</h3><p class="muted">${esc(e.message)}</p>${SRC.includes('local') ? '<p><button class="btn" id="chFix">Clear the data saved in this browser and reload</button></p>' : ''}</div>`;
      if ($('#chFix')) $('#chFix').onclick = async () => { await kvDel('data'); location.reload(); };
    }
  }
  function render0() {
    const host = $('#chBody'); if (!host) return;
    if (!LOADED) { host.innerHTML = '<div class="card empty">Loading…</div>'; return; }
    if (!D || !D.days.length) { host.innerHTML = `<div class="card empty"><h3>No daily reports yet</h3><p class="muted">Import the Recovery report, the Production Tracking report and the Daily Dashboard from the Import tab.</p></div>`; return; }
    const days = D.days, sel = days.find(d => d.date === SEL) || days[days.length - 1];
    host.innerHTML = `
      <div class="card ch-top">
        <div class="ch-head"><div><h3>Ch 0+000 → 3+500 · Main Carriage — daily progress (Recovery)</h3>
          <div class="muted small">${days.length} days · ${fd(days[0].date)} → ${fd(days[days.length - 1].date)} · progress against the recovery plan · source: ${esc(SRC)}</div></div>
          <div class="seg" id="chView"><button data-v="day" class="${VIEW === 'day' ? 'on' : ''}">Day by day</button><button data-v="cum" class="${VIEW === 'cum' ? 'on' : ''}">Cumulative — all days</button></div></div>
        <div class="ch-days">${VIEW === 'day' ? `<button class="btn ghost" id="chPrev" title="Previous day">◀</button>` : ''}${days.map(d => `<button class="ch-day ${VIEW === 'day' && d.date === sel.date ? 'on' : ''} ${stale(d) ? 'stale' : ''}" data-ch-day="${d.date}" title="${stale(d) ? 'Recovery file not updated — report of ' + fd(d.rep) : ''}"><b>${fdw(d.date)}</b><span>${hasProg(d) ? pc(d.overall.act) : 'slides only'}${stale(d) ? ' *' : ''}</span></button>`).join('')}${VIEW === 'day' ? `<button class="btn ghost" id="chNext" title="Next day">▶</button>` : ''}</div>
        ${days.some(stale) ? '<div class="muted small" style="margin-top:6px">* the Recovery file in that day\'s folder carries another report date (not updated for that day)</div>' : ''}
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
    if (!hasProg(d)) return noProgHtml(d);
    const p = prevOf(d.date), o = d.overall || {}, po = p && p.overall;
    const inc = po ? o.act - po.act : null;
    const labN = d.lab.reduce((s, x) => s + (x[0] || 0), 0), macN = d.mac.reduce((s, x) => s + (x[0] || 0), 0);
    const spi = o.plan ? o.act / o.plan : null;
    const prevSys = {}; (p ? p.sys : []).forEach(s => { prevSys[skey(s[0])] = s; });
    const prevAct = {}; (p ? p.acts : []).forEach(a => { if (a[1]) prevAct[a[1] + '|' + a[2]] = a[8]; });
    const sysRows = d.sys.map(s => { const q = prevSys[skey(s[0])], dv = q ? (s[3] - q[3]) : null; return `<tr class="click" data-ch-x="scope:${esc(s[0])}" title="Click: how this scope's figures are calculated"><td><b>${esc(s[0])}</b></td><td class="n">${s[4] ? nf(s[4]) : ''}</td><td class="n">${pc(s[1], 1)}</td><td class="n">${pc(s[2], 1)}</td><td class="n">${pc(s[3], 1)}</td><td>${bar(s[3], s[2])}</td><td class="n">${pc(s[1] * s[3], 2)}</td><td class="n ${dcls(dv)}">${q && dv ? pcd(dv, 2) : ''}</td></tr>`; }).join('');
    const sumRows = d.sum.map((s, j) => `<tr class="click ${s[2] ? 'ch-grp' : ''}" data-ch-x="item:${j}" title="Click: how this line is calculated"><td>${s[2] ? `<b>${esc(s[1].replace(/\s*\/\/.*$/, ''))}</b>` : '&nbsp;&nbsp;' + esc(s[1])}</td><td class="n">${pc(s[4], 0)}</td><td class="n">${pc(s[5], 1)}</td><td>${bar(s[5], s[4])}</td><td class="n">${pc(s[3], 1)}</td><td class="n">${nf(s[6])}</td><td class="n">${nf(s[7])}</td><td>${fd(s[8])}</td><td class="${s[9] && s[8] && s[9] > s[8] ? 'neg' : ''}">${fd(s[9])}</td><td class="n">${s[10] === null ? '' : s[10].toFixed(2)}</td></tr>`).join('');
    const actRows = d.acts.map((a, j) => {
      if (a[0] === 's') return `<tr class="ch-sec click"><td colspan="13"><span class="tg">▾</span> ${esc(a[1])}</td></tr>`;
      const dv = a[1] && prevAct[a[1] + '|' + a[2]] !== undefined && a[8] !== null ? a[8] - prevAct[a[1] + '|' + a[2]] : null;
      if (a[0] === 'g') return `<tr class="ch-g"><td colspan="2"><b>${esc(a[1])}</b></td><td></td><td></td><td class="n">${pc(a[5], 0)}</td><td></td><td></td><td class="n"><b>${pc(a[8], 1)}</b></td><td>${bar(a[8], a[5])}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 1) : ''}</td><td></td><td></td><td></td></tr>`;
      return `<tr class="click" data-ch-x="actv:${j}"><td class="mono">${esc(a[1])}</td><td>${esc(a[2])}</td><td>${fd(a[3])}</td><td>${fd(a[4])}</td><td class="n">${pc(a[5], 0)}</td><td>${fd(a[6])}</td><td>${fd(a[7])}</td><td class="n">${pc(a[8], 1)}</td><td>${bar(a[8], a[5])}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 1) : ''}</td><td class="n ${a[9] < 0 ? 'neg' : ''}">${a[9] ?? ''}</td><td class="n ${a[10] !== null && a[10] < 0 ? 'neg' : ''}">${a[10] ?? ''}</td><td>${fd(a[12])}${a[13] ? ` <span class="muted small" title="${esc(a[13])}">ⓘ</span>` : ''}</td></tr>`;
    }).join('');
    const work = (rows, isMac) => (d.wnote && !isMac ? `<p class="ch-note ${d.wsrc === 'sheet' ? '' : 'warn'}">${esc(d.wnote)}</p>` : '') + (rows.length ? `<div class="table-wrap"><table class="tbl small"><thead><tr><th class="n">Nos</th><th>${isMac ? 'Equipment' : 'Team'}</th><th>Group</th><th>Activity</th><th>Work description</th><th>Chainage</th><th class="n">Qty</th><th>Unit</th><th>Time</th></tr></thead><tbody>${rows.map(x => `<tr><td class="n">${nf(x[0])}</td><td>${esc(x[1] || '')}</td><td><span class="chip">${esc(x[2] || '')}</span></td><td>${esc(x[3] || '')}</td><td class="desc">${esc(x[4] || '')}</td><td>${esc(x[5] || '')}</td><td class="n">${nf(x[6], 2)}</td><td>${esc(x[7] || '')}</td><td class="muted">${x[8] ? esc(x[8]) + '–' + esc(x[9] || '') : ''}</td></tr>`).join('')}</tbody></table></div>` : '');
    return `
      ${stale(d) ? `<p class="ch-note warn">The Recovery file in the ${fdw(d.date)} folder is the report of <b>${fdw(d.rep)}</b> — the progress figures below are as of ${fd(d.rep)}.</p>` : ''}
      <div class="kpis ch-kpis">
        <div class="kpi click" data-ch-x="act" title="How is this calculated?"><div class="lbl">Cumulative actual <i class="ch-i">ⓘ</i></div><div class="val">${pc(o.act)}</div><div class="muted small">weighted by budget, ${d.sys.length} scopes</div></div>
        <div class="kpi click" data-ch-x="plan" title="How is this calculated?"><div class="lbl">Planned (recovery plan) <i class="ch-i">ⓘ</i></div><div class="val">${pc(o.plan)}</div><div class="muted small">variance <b class="${o.act < o.plan ? 'neg' : 'pos'}">${pcd(o.act - o.plan)}</b></div></div>
        <div class="kpi click" data-ch-x="inc" title="How is this calculated?"><div class="lbl">Progress vs previous day <i class="ch-i">ⓘ</i></div><div class="val ${dcls(inc)}">${inc === null ? '—' : pcd(inc, 2)}</div><div class="muted small">${p ? 'since ' + fdw(p.date) : 'first day'}</div></div>
        <div class="kpi click" data-ch-x="spi" title="How is this calculated?"><div class="lbl">SPI <i class="ch-i">ⓘ</i></div><div class="val ${spi !== null && spi < .85 ? 'neg' : ''}">${spi === null ? '—' : spi.toFixed(2)}</div><div class="muted small">actual ÷ planned</div></div>
        <div class="kpi click" data-ch-x="res" title="Where do these numbers come from?"><div class="lbl">Manpower · equipment <i class="ch-i">ⓘ</i></div><div class="val">${d.wsrc === null ? '—' : nf(labN) + ' · ' + nf(macN)}</div><div class="muted small">${d.wsrc === null ? 'not entered' : d.lab.length + ' teams · ' + d.mac.length + ' equipment lines'}</div></div>
        <div class="kpi click" data-ch-x="rem" title="How is this calculated?"><div class="lbl">Days to contract completion <i class="ch-i">ⓘ</i></div><div class="val">${d.rem ?? '—'}</div><div class="muted small">as of ${fdw(d.rep || d.date)}</div></div>
      </div>
      ${deckCard(d)}
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Planned vs actual up to ${fd(d.date)}</h3></div><div class="chart-box"><canvas id="chCum"></canvas></div></div>
        <div class="card"><div class="card-h"><h3>Progress by scope · ${fd(d.rep || d.date)}</h3><span class="muted small">weight = share of the budgeted cost</span></div>
          <div class="table-wrap"><table class="tbl"><thead><tr><th>Scope</th><th class="n">Budget SAR</th><th class="n">Weight</th><th class="n">Planned</th><th class="n">Actual</th><th style="width:100px"></th><th class="n" title="weight × actual">Earned</th><th class="n">Δ day</th></tr></thead>
          <tbody>${sysRows}<tr class="tot"><td><b>Total</b></td><td class="n">${nf(d.sys.reduce((s, x) => s + (x[4] || 0), 0))}</td><td class="n">100%</td><td class="n">${pc(o.plan, 1)}</td><td class="n"><b>${pc(o.act)}</b></td><td>${bar(o.act, o.plan)}</td><td class="n"><b>${pc(o.act)}</b></td><td class="n ${dcls(inc)}">${inc ? pcd(inc, 2) : ''}</td></tr></tbody></table></div><p class="muted small" style="margin:8px 2px 0">Click any line to see where its numbers come from.</p></div>
      </div>
      <div class="card"><div class="card-h"><h3>Status by work item · ${fd(d.rep || d.date)}</h3><span class="muted small">Target / current = quantity per day needed / achieved</span></div>
        <div class="table-wrap"><table class="tbl"><thead><tr><th>Item</th><th class="n">Planned</th><th class="n">Actual</th><th style="width:110px"></th><th class="n">Remaining</th><th class="n">Target / day</th><th class="n">Current / day</th><th>Planned finish</th><th>Estimate finish</th><th class="n">SPI</th></tr></thead><tbody>${sumRows}</tbody></table></div></div>
      <div class="card"><div class="card-h"><h3>Works done on ${fdw(d.date)} — teams (${d.lab.length})</h3><span class="muted small">${nf(labN)} labour · from the Production Tracking report</span></div>${work(d.lab)}</div>
      <div class="card"><div class="card-h"><h3>Equipment on ${fdw(d.date)} (${d.mac.length})</h3><span class="muted small">${nf(macN)} units</span></div>${work(d.mac, true)}</div>
      <div class="card ch-acts"><div class="card-h"><h3>Activities · ${fd(d.rep || d.date)}</h3><input type="search" id="chActQ" placeholder="Search ID or activity…"></div>
        <div class="table-wrap"><table class="tbl small"><thead><tr><th>WBS / Activity ID</th><th>Activity</th><th>Planned start</th><th>Planned finish</th><th class="n">Planned</th><th>Actual start</th><th>Actual finish</th><th class="n">Actual</th><th style="width:90px"></th><th class="n" title="Actual % change since the previous day">Δ day</th><th class="n" title="Start variance (days)">S.Var</th><th class="n" title="Finish variance (days)">F.Var</th><th>Estimate finish</th></tr></thead><tbody>${actRows}</tbody></table></div></div>`;
  }
  const deckCard = d => `<div class="card ch-dash"><div class="card-h"><h3>Daily Dashboard · ${fdw(d.date)}</h3>
        <div class="ch-dash-bar">${d.deck ? `<div class="seg" id="chSlides"></div><button class="btn ghost" id="chSlPrev" title="Previous slide">◀</button><button class="btn ghost" id="chSlNext" title="Next slide">▶</button><button class="btn ghost" id="chFull" title="Full screen">⛶</button><a class="btn ghost" id="chDl" title="Download the PowerPoint">⬇ .pptx</a>` : ''}</div></div>
        <div class="ch-deck" id="chDeck">${d.deck ? '<div class="muted">Opening the presentation…</div>' : '<div class="muted">No Daily Dashboard for this day.</div>'}</div></div>`;
  // a day with only some of its files (e.g. the Dashboard but not yet the Recovery report)
  function noProgHtml(d) {
    const last = prevOf(d.date);
    return `<p class="ch-note warn"><b>${fdw(d.date)}:</b> ${d.deck ? 'only the Daily Dashboard is loaded for this day' : 'no progress report is loaded for this day'} — the <b>Recovery</b> report (…${d.date.slice(8, 10)}-${new Date(d.date + 'T00:00:00Z').toLocaleDateString('en-GB', { month: 'short', timeZone: 'UTC' })}-${d.date.slice(0, 4)}.xlsx - Recovery.xlsx) is needed for the progress figures${d.lab.length || d.mac.length ? '' : ', and the <b>Production Tracking</b> report for the teams / equipment'}. Upload it from Import → 7.${last ? ` The cumulative figures stay at ${fdw(last.date)} (${pc(last.overall.act)}) until then.` : ''}</p>
      ${deckCard(d)}
      ${d.lab.length || d.mac.length ? `<div class="card"><div class="card-h"><h3>Works done on ${fdw(d.date)} — teams (${d.lab.length})</h3></div><div class="table-wrap"><table class="tbl small"><thead><tr><th class="n">Nos</th><th>Team</th><th>Group</th><th>Activity</th><th>Work description</th><th>Chainage</th><th class="n">Qty</th><th>Unit</th></tr></thead><tbody>${d.lab.map(x => `<tr><td class="n">${nf(x[0])}</td><td>${esc(x[1] || '')}</td><td>${esc(x[2] || '')}</td><td>${esc(x[3] || '')}</td><td class="desc">${esc(x[4] || '')}</td><td>${esc(x[5] || '')}</td><td class="n">${nf(x[6], 2)}</td><td>${esc(x[7] || '')}</td></tr>`).join('')}</tbody></table></div></div>` : ''}`;
  }
  const bar = (a, p) => a === null || a === undefined ? '' : `<div class="pbar"><div class="t"><i style="width:${Math.min(100, a * 100)}%"></i>${p !== null && p !== undefined ? `<span class="pl" style="left:${Math.min(100, p * 100)}%"></span>` : ''}</div></div>`;

  // ---------------- "where does this number come from?" ----------------
  const sar = v => v === null || v === undefined ? '—' : Number(v).toLocaleString('en-US', { maximumFractionDigits: 0 });
  const box = (html) => `<div class="ch-formula">${html}</div>`;
  const tbl = (head, rows, foot) => `<div class="table-wrap"><table class="tbl small"><thead><tr>${head.map(h => `<th class="${h[1] ? 'n' : ''}">${h[0]}</th>`).join('')}</tr></thead><tbody>${rows.join('')}</tbody>${foot ? `<tfoot>${foot}</tfoot>` : ''}</table></div>`;
  const src = d => `<p class="muted small ch-src">Source file: <b>${esc(d.file || '—')}</b> · report date ${fd(d.rep || d.date)}${stale(d) ? ` (in the ${fd(d.date)} folder)` : ''}</p>`;
  const headOf = (d, name) => d.sum.find(x => x[2] && skey(x[0]) === skey(name));
  const subsOf = (d, grp) => d.sum.filter(x => !x[2] && skey(x[0]) === skey(grp));
  const FORM = {
    act: 'Report!I = SUMIFS(Programme!AE, Programme!I, &lt;system&gt;) ÷ SUMIFS(Programme!Q, Programme!I, &lt;system&gt;)',
    plan: 'Report!H = SUMIFS(Distributed[Daily Units], System = &lt;system&gt;, Date ≤ report date) ÷ SUMIFS(Distributed[Daily Units], System = &lt;system&gt;)',
    weight: 'Weight%!C = Weight%!B (scope budget = SUM of its Programme!Q rows) ÷ Weight%!I2 (total budget)'
  };
  function explain(key, d) {
    const p = prevOf(d.date), o = d.overall;
    const W = d.sys, wt = d.wtot || W.reduce((s, x) => s + (x[4] || 0), 0);
    if (key === 'act' || key === 'plan') {
      const isA = key === 'act';
      const rows = W.map(x => { const h = headOf(d, x[0]), c = h && h[12], v = isA ? x[3] : x[2];
        return `<tr class="click" data-ch-x="scope:${esc(x[0])}"><td><b>${esc(x[0])}</b><div class="muted small">Weight% row ${x[6] || '—'} · Report row ${h ? h[11] : '—'}</div></td><td class="n">${sar(x[4])}</td><td class="n">${pc(x[1], 2)}</td>
          ${isA ? `<td class="n">${c ? sar(c[1]) : '—'}</td><td class="n">${c ? sar(c[0]) : '—'}</td>` : `<td class="n">${c ? nf(c[2], 1) : '—'}</td><td class="n">${c ? nf(c[3], 1) : '—'}</td>`}
          <td class="n"><b>${pc(v, 2)}</b></td><td class="n">${pc(x[1] * v, 3)}</td></tr>`; });
      const foot = `<tr class="tot"><td><b>Total</b></td><td class="n">${sar(wt)}</td><td class="n">100%</td><td></td><td></td><td></td><td class="n"><b>${pc(isA ? o.act : o.plan, 2)}</b></td></tr>`;
      return { title: isA ? `Cumulative actual ${pc(o.act)} — how it is calculated` : `Planned ${pc(o.plan)} (recovery plan) — how it is calculated`, sub: `${fdw(d.date)} · Ch 0+000 → 3+500`,
        body: box(`<b>${isA ? 'Actual' : 'Planned'} = Σ ( Weight × ${isA ? 'Actual' : 'Planned'} % ) over the ${W.length} scopes</b><br>
            Weight = scope budget ÷ total budget (${sar(wt)} SAR) — <code>${FORM.weight}</code><br>
            ${isA ? `Actual % of a scope = <b>earned ÷ budget</b> of all its Programme activities — <code>${FORM.act}</code><br>(Programme!AE = the sum of the daily quantities × rates entered for each activity; Programme!Q = the activity's budget)`
                  : `Planned % of a scope = <b>units planned up to the report date ÷ all its units</b> in the recovery programme — <code>${FORM.plan}</code><br>(the Distributed sheet spreads every activity's units day by day between its recovery start and finish)`}`) +
          tbl([['Scope'], ['Budget SAR', 1], ['Weight', 1], ...(isA ? [['Earned SAR', 1], ['Budget in Programme', 1]] : [['Units to date', 1], ['Total units', 1]]), [isA ? 'Actual %' : 'Planned %', 1], ['Weight × %', 1]], rows, foot) +
          (isA && d.wsum ? `<p class="muted small">Note: the Weight% sheet also has its own typed "Actual" column (total ${pc(d.wsum.act)}); it is not updated every day, so the dashboard uses the Report sheet lines above, which are formulas.</p>` : '') +
          `<p class="muted small">Click a scope for its work items.</p>` + src(d) };
    }
    if (key === 'spi') {
      const rows = W.map(x => { const v = x[2] ? x[3] / x[2] : null; return `<tr class="click" data-ch-x="scope:${esc(x[0])}"><td>${esc(x[0])}</td><td class="n">${pc(x[3], 1)}</td><td class="n">${pc(x[2], 1)}</td><td class="n ${v !== null && v < .85 ? 'neg' : v !== null && v < 1 ? '' : 'pos'}"><b>${v === null ? '—' : v.toFixed(2)}</b></td></tr>`; });
      return { title: `SPI ${o.plan ? (o.act / o.plan).toFixed(2) : '—'} — how it is calculated`, sub: fdw(d.date),
        body: box(`<b>SPI = Actual ÷ Planned = ${pc(o.act)} ÷ ${pc(o.plan)} = ${o.plan ? (o.act / o.plan).toFixed(3) : '—'}</b><br>Same as the Report sheet column O ( = I ÷ H ). ≥ 1.00 on time · 0.85 – 0.99 delayed · &lt; 0.85 severely delayed.`) +
          tbl([['Scope'], ['Actual', 1], ['Planned', 1], ['SPI', 1]], rows) + src(d) };
    }
    if (key === 'inc') {
      if (!p) return { title: 'Progress vs previous day', body: '<p>This is the first day loaded — nothing to compare with.</p>' };
      const ps = {}; p.sys.forEach(x => { ps[skey(x[0])] = x; });
      const rows = W.map(x => { const q = ps[skey(x[0])], dv = q ? x[3] - q[3] : null; return `<tr><td>${esc(x[0])}</td><td class="n">${pc(x[1], 2)}</td><td class="n">${q ? pc(q[3], 2) : '—'}</td><td class="n">${pc(x[3], 2)}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 2) : ''}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv * x[1], 3) : ''}</td></tr>`; });
      const same = (p.rep || p.date) === (d.rep || d.date);
      return { title: `Progress vs previous day ${pcd(o.act - p.overall.act)}`, sub: `${fdw(p.date)} → ${fdw(d.date)}`,
        body: box(`<b>Change = Actual(${fd(d.date)}) − Actual(${fd(p.date)}) = ${pc(o.act)} − ${pc(p.overall.act)} = ${pcd(o.act - p.overall.act, 3)}</b><br>Each scope adds weight × (its change).`) +
          (same ? `<p class="ch-note warn">Both folders hold the same Recovery report (${fd(d.rep || d.date)}), so the change is zero.</p>` : '') +
          tbl([['Scope'], ['Weight', 1], [fd(p.date), 1], [fd(d.date), 1], ['Change', 1], ['Weight × change', 1]], rows) + src(d) };
    }
    if (key === 'res') {
      const grp = (rows) => { const g = {}; rows.forEach(x => { const k = x[3] || x[1] || '—'; (g[k] = g[k] || [0, 0]); g[k][0] += x[0] || 0; g[k][1]++; }); return Object.entries(g).sort((a, b) => b[1][0] - a[1][0]).map(([k, v]) => `<tr><td>${esc(k)}</td><td class="n">${v[1]}</td><td class="n"><b>${nf(v[0])}</b></td></tr>`); };
      const lab = d.lab.reduce((s, x) => s + (x[0] || 0), 0), mac = d.mac.reduce((s, x) => s + (x[0] || 0), 0);
      const where = d.wsrc === 'log' ? `sheet <b>Production Tracking Log</b>, the rows dated ${fd(d.date)} (column D "Nos of Labor" for teams, column T "Nos of Equipment" for equipment)` : d.wsrc ? 'the daily sheet <b>Production Tracking</b> (column C "Nos")' : 'nothing — no works were entered for this day';
      return { title: `Manpower ${nf(lab)} · equipment ${nf(mac)}`, sub: fdw(d.date),
        body: box(`<b>Manpower = Σ "Nos of Labor" of the ${d.lab.length} team lines = ${nf(lab)}</b><br><b>Equipment = Σ "Nos of Equipment" of the ${d.mac.length} equipment lines = ${nf(mac)}</b><br>Taken from ${where}.`) + (d.wnote ? `<p class="ch-note warn">${esc(d.wnote)}</p>` : '') +
          `<h4 class="dsec">Labour by activity</h4>` + tbl([['Activity'], ['Lines', 1], ['Labour', 1]], grp(d.lab)) + `<h4 class="dsec">Equipment by activity</h4>` + tbl([['Activity'], ['Lines', 1], ['Units', 1]], grp(d.mac)) +
          `<p class="muted small ch-src">Source file: <b>${esc(d.wfile || '—')}</b></p>` };
    }
    if (key === 'rem') return { title: `Days to contract completion: ${d.rem ?? '—'}`, sub: fdw(d.date),
      body: box(`<b>Remaining days = Construction completion date − Report date = ${fd(d.fin)} − ${fd(d.rep || d.date)} = ${d.rem ?? '—'} days</b><br>Report sheet cell F9 = F8 − O8 (contract completion 14 Oct 2028).`) + src(d) };
    if (key.startsWith('scope:')) {
      const n = key.slice(6), x = W.find(y => skey(y[0]) === skey(n)) || [n], h = headOf(d, n);
      if (!h) return { title: n, body: '<p>No Report line for this scope.</p>' };
      const c = h[12] || [];
      const subs = subsOf(d, h[0]).map(r => { const k = r[12] || []; return `<tr><td>${esc(r[1])}<div class="muted small">Report row ${r[11]} · ${k[4] || 0} activities</div></td><td class="n">${sar(k[0])}</td><td class="n">${sar(k[1])}</td><td class="n"><b>${pc(r[5], 1)}</b></td><td class="n">${nf(k[2], 1)} / ${nf(k[3], 1)}</td><td class="n"><b>${pc(r[4], 1)}</b></td><td class="n">${r[10] === null ? (r[4] ? (r[5] / r[4]).toFixed(2) : '—') : r[10].toFixed(2)}</td></tr>`; });
      return { title: `${esc(x[0])} — actual ${pc(x[3], 2)} · planned ${pc(x[2], 2)}`, sub: `${fdw(d.date)} · Report row ${h[11]} (${esc(h[1])})`,
        body: box(`<b>Weight</b> = ${sar(x[4])} ÷ ${sar(wt)} = <b>${pc(x[1], 3)}</b> <span class="muted">(Weight% row ${x[6] || '—'})</span><br>
            <b>Actual</b> = earned ÷ budget = ${sar(c[1])} ÷ ${sar(c[0])} = <b>${pc(x[3], 2)}</b> <span class="muted">(${c[4] || 0} Programme activities of "${esc(h[0])}")</span><br>
            <b>Planned</b> = units to ${fd(d.rep || d.date)} ÷ all units = ${nf(c[2], 1)} ÷ ${nf(c[3], 1)} = <b>${pc(x[2], 2)}</b> <span class="muted">(Distributed sheet)</span><br>
            <b>Contribution to the overall</b> = ${pc(x[1], 3)} × ${pc(x[3], 2)} = <b>${pc(x[1] * x[3], 3)}</b> actual · ${pc(x[1] * x[2], 3)} planned<br>
            <b>SPI</b> = ${pc(x[3], 1)} ÷ ${pc(x[2], 1)} = ${x[2] ? (x[3] / x[2]).toFixed(2) : '—'}`) +
          (x[7] !== undefined && x[7] !== null && Math.abs((x[8] ?? 0) - x[3]) > 0.0005 ? `<p class="muted small">The Weight% sheet's typed columns say planned ${pc(x[7], 1)} / actual ${pc(x[8], 1)} — not used (not updated daily).</p>` : '') +
          `<h4 class="dsec">Work items of ${esc(h[0])}</h4>` + tbl([['Item'], ['Budget SAR', 1], ['Earned SAR', 1], ['Actual', 1], ['Units to date / total', 1], ['Planned', 1], ['SPI', 1]], subs) + src(d) };
    }
    if (key.startsWith('item:')) {
      const r = d.sum[+key.slice(5)]; if (!r) return { title: '—', body: '' };
      const k = r[12] || [], nm = r[2] ? r[1].replace(/\s*\/\/.*$/, '') : `${r[0]} · ${r[1]}`;
      return { title: `${esc(nm)}`, sub: `${fdw(d.date)} · Report row ${r[11]}`,
        body: box(`<b>Planned ${pc(r[4], 2)}</b> = units planned to ${fd(d.rep || d.date)} ÷ all units = ${nf(k[2], 1)} ÷ ${nf(k[3], 1)} <span class="muted">(Report!H — Distributed sheet, ${r[2] ? 'System' : 'System + Subsystem'} "${esc(r[2] ? r[0] : r[0] + ' / ' + r[1])}")</span><br>
            <b>Actual ${pc(r[5], 2)}</b> = earned ÷ budget = ${sar(k[1])} ÷ ${sar(k[0])} SAR <span class="muted">(Report!I — Programme columns AE ÷ Q, ${k[4] || 0} activities)</span><br>
            <b>Remaining ${pc(r[3], 1)}</b> = Planned − Actual <span class="muted">(Report!G = H − I)</span><br>
            ${r[6] !== null ? `<b>Target / day ${nf(r[6])}</b> = all units ÷ (latest planned finish − earliest planned start + 1) <span class="muted">(Report!K)</span><br>` : ''}
            ${r[7] !== null ? `<b>Current / day ${nf(r[7])}</b> = units achieved ÷ (days from the first actual start to ${r[5] >= 1 ? 'the last actual finish' : 'the report date'} + 1) <span class="muted">(Report!L)</span><br>` : ''}
            <b>Planned finish ${fd(r[8])}</b> = latest planned finish of its activities <span class="muted">(Report!M)</span>${r[9] ? ` · <b>Estimate finish ${fd(r[9])}</b> <span class="muted">(Report!N)</span>` : ''}<br>
            <b>SPI</b> = Actual ÷ Planned = ${r[4] ? (r[5] / r[4]).toFixed(2) : '—'} <span class="muted">(Report!O)</span>`) + src(d) };
    }
    if (key.startsWith('actv:')) {
      const a = d.acts[+key.slice(5)]; if (!a) return { title: '—', body: '' };
      return { title: `${esc(a[1])} — ${esc(a[2])}`, sub: fdw(d.date),
        body: box(`<b>Planned ${pc(a[5], 1)}</b> = this activity's units planned up to ${fd(d.rep || d.date)} ÷ its total units in the Distributed sheet (recovery programme, ${fd(a[3])} → ${fd(a[4])})<br>
            <b>Actual ${pc(a[8], 1)}</b> = Programme column AA = sum of the daily quantities entered ÷ the activity's units<br>
            <b>S.Var ${a[9] ?? '—'}</b> = planned start − actual start (or − report date if not started and late)<br>
            <b>F.Var ${a[10] ?? '—'}</b> = planned finish − actual finish (or − report date if not finished and late) — negative = days late`) + src(d) };
    }
    // cumulative view
    const R = reports(), first = R[0], last = R[R.length - 1];
    if (key === 'c-act') return explain('act', last);
    if (key === 'c-gain' || key === 'c-rate') {
      const rows = R.map((x, i) => `<tr class="click" data-ch-open="${x.date}"><td>${fd(x.rep || x.date)}</td><td class="n">${pc(x.overall.plan, 2)}</td><td class="n"><b>${pc(x.overall.act, 2)}</b></td><td class="n ${dcls(i ? x.overall.act - R[i - 1].overall.act : 0)}">${i ? pcd(x.overall.act - R[i - 1].overall.act, 2) : ''}</td><td class="n">${i ? pcd(x.overall.plan - R[i - 1].overall.plan, 2) : ''}</td></tr>`);
      const span = Math.max(1, Math.round((Date.parse(last.rep || last.date) - Date.parse(first.rep || first.date)) / DAY)), gain = last.overall.act - first.overall.act, rate = gain / span;
      return { title: key === 'c-rate' ? 'Time to 100% at the current rate' : 'Gained in the period', sub: `${fd(first.rep || first.date)} → ${fd(last.rep || last.date)} · ${R.length} distinct Recovery reports`,
        body: box(`<b>Gained = ${pc(last.overall.act)} − ${pc(first.overall.act)} = ${pcd(gain)}</b> · planned moved ${pc(first.overall.plan, 1)} → ${pc(last.overall.plan, 1)} (${pcd(last.overall.plan - first.overall.plan)})<br>
            <b>Rate = ${pcd(gain)} ÷ ${span} calendar days = ${pcd(rate, 3)} per day</b><br>
            <b>Days to 100% = remaining ${pc(1 - last.overall.act)} ÷ rate = ${rate > 0 ? nf((1 - last.overall.act) / rate) : '—'} days</b><br>Days whose folder repeats an earlier report are counted once.`) +
          tbl([['Report date'], ['Planned', 1], ['Actual', 1], ['Actual Δ', 1], ['Planned Δ', 1]], rows) };
    }
    return null;
  }
  document.addEventListener('click', e => {
    const host = $('#chBody'), md = e.target.closest('.modal');
    const t = e.target.closest('[data-ch-x],[data-ch-open]');
    if (!t || !D || (!host || !host.contains(t)) && !md) return;
    if (t.dataset.chOpen) { SEL = t.dataset.chOpen; VIEW = 'day'; if (A.Details.close) A.Details.close(); else { const c = document.querySelector('#mClose'); c && c.click(); } render(); return; }
    let d = D.days.find(x => x.date === SEL) || D.days[D.days.length - 1];
    if (!hasProg(d)) d = prevOf(d.date) || PD()[PD().length - 1];
    const v = d && explain(t.dataset.chX, d);
    if (v) { e.stopPropagation(); A.Details.open(() => v); }
  });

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
  const reports = () => { const seen = new Set(); return PD().filter(d => { const k = d.rep || d.date; if (seen.has(k)) return false; seen.add(k); return true; }); };
  function cumHtml() {
    const days = PD(), names = [];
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
        <div class="kpi click" data-ch-x="c-act"><div class="lbl">Cumulative actual · ${fd(last.rep || last.date)} <i class="ch-i">ⓘ</i></div><div class="val">${pc(last.overall.act)}</div><div class="muted small">planned ${pc(last.overall.plan, 1)} · SPI ${last.overall.plan ? (last.overall.act / last.overall.plan).toFixed(2) : '—'}</div></div>
        <div class="kpi click" data-ch-x="c-gain"><div class="lbl">Gained in the period <i class="ch-i">ⓘ</i></div><div class="val ${dcls(gain)}">${pcd(gain)}</div><div class="muted small">${fd(first.rep || first.date)} (${pc(first.overall.act)}) → ${fd(last.rep || last.date)}</div></div>
        <div class="kpi click" data-ch-x="c-gain"><div class="lbl">Planned in the same period <i class="ch-i">ⓘ</i></div><div class="val">${pcd(last.overall.plan - first.overall.plan)}</div><div class="muted small">recovery plan ${pc(first.overall.plan, 1)} → ${pc(last.overall.plan, 1)}</div></div>
        <div class="kpi click" data-ch-x="c-rate"><div class="lbl">At this rate, 100% in <i class="ch-i">ⓘ</i></div><div class="val">${rate > 0 ? nf(need / rate) + ' d' : '—'}</div><div class="muted small">${R.length} distinct reports · ${pcd(rate, 3)} / day</div></div>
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
    if (!document.getElementById('chCum')) return;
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
    const days = PD();
    chart('chRes', { type: 'bar', data: { labels: days.map(d => fd(d.date)), datasets: [{ label: 'Labour', data: days.map(d => d.wsrc === null ? null : d.lab.reduce((s, x) => s + (x[0] || 0), 0)), backgroundColor: css('--s3') }, { label: 'Equipment', data: days.map(d => d.wsrc === null ? null : d.mac.reduce((s, x) => s + (x[0] || 0), 0)), backgroundColor: css('--s2') }] }, options: A.baseOpts({}) });
  }

  function exportXlsx() {
    const wb = XLSX.utils.book_new();
    const D = Object.assign({}, window.CH035.data, { days: PD() });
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
    if (base) { const miss = base.days.filter(d => !hasProg(d)).map(d => fd(d.date)); if (miss.length) msgs.push(`⚠ No Recovery report yet for ${miss.join(', ')} — the Dashboard is shown, but the progress figures need the "… - Recovery.xlsx" file of that day.`); }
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
