/* Risk & Issue files → data (shared by the Risk page import and the build script; runs in Node too).
   Files of each weekly cycle (folder "06_ Weekly Reports / Week NN"):
   - TR-01_DTR_Risk_Register_NN.xlsx             → risks          (sheet MASTER)
   - DTR-Issue_Log-NN.xlsx                       → issues         (sheet MASTER)
   - TR-01_DTR_Weekly_Risks_and_Issues_Report…   → key items      (sheet Weekly Risk Report — linked to P6)
   - …Supply_Chain_Status_Survey-NN….xlsx         → long-lead items (sheet Template)
   - TR-01_DTR_Lessons_Learnt_Register_NN.xlsx   → lessons        (sheet Capture LL)
   - DTR_Approvals_Permits_Register.xlsx         → permits        (sheet Register)
   Names of people are never read (only roles / entities). */
(function (root) {
  'use strict';
  const DAY = 864e5, X0 = Date.UTC(1899, 11, 30);
  const isNum = v => typeof v === 'number' && isFinite(v);
  const ds = v => isNum(v) && v > 20000 ? new Date(X0 + Math.round(v) * DAY).toISOString().slice(0, 10) : (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v) ? v.slice(0, 10) : null);
  const tx = v => { if (v === null || v === undefined) return null; const s = String(v).replace(/\r/g, '').replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim(); return s && s !== '-' && s !== '–' && !/^n\/?a$/i.test(s) ? s : null; };
  const nu = v => isNum(v) ? +v.toFixed(4) : (typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v.trim()) ? +v.trim() : null);
  const sheet = (XL, wb, re) => { const n = wb.SheetNames.find(s => re.test(s.trim())); if (!n || !wb.Sheets[n]['!ref']) return null; const rg = XL.utils.decode_range(wb.Sheets[n]['!ref']); rg.s.r = 0; rg.s.c = 0; if (rg.e.c > 60) rg.e.c = 60; return XL.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true, range: rg }); };
  const hdrRow = (R, col, re) => R.findIndex(r => r && re.test(String(r[col] || '').trim()));
  const BANDS = [[20, 'Very High'], [12, 'High'], [5, 'Medium'], [3, 'Low'], [1, 'Very Low']];
  const band = s => { if (!isNum(s) || !s) return null; const a = Math.abs(s); return (BANDS.find(b => a >= b[0]) || [0, null])[1]; };
  const DIMS = ['cost', 'time', 'scope', 'quality', 'hse', 'stake'];

  // week number of a file: "…_49.xlsx", "…- 49.xlsx", "…Survey-49_PO…" (TR-01, rev05.1, 06-Dec are not weeks)
  function fileWeek(name) {
    const s = String(name || '').replace(/TR-0\d/gi, ' ').replace(/rev\d+(\.\d+)?/gi, ' ').replace(/\d{1,2}[-\s](jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\w*/gi, ' ');
    const m = [...s.matchAll(/(?<![\d.])(\d{2})(?!\d)/g)].map(x => +x[1]).filter(n => n >= 1 && n <= 99);
    return m.length ? Math.max(...m) : null;
  }

  function detect(wb) {
    const n = wb.SheetNames.map(s => s.trim().toLowerCase());
    if (n.includes('master') && n.includes('monthly report')) return 'register';
    if (n.includes('master') && n.includes('issue summary')) return 'issues';
    if (n.includes('weekly risk report')) return 'key';
    if (n.includes('template') && n.some(s => /^lookups?$/.test(s))) return 'supply';
    if (n.includes('capture ll')) return 'lessons';
    if (n.includes('register') && n.includes('settings')) return 'permits';
    return null;
  }

  function register(XL, wb) {
    const R = sheet(XL, wb, /^master$/i) || [];
    const h = hdrRow(R, 0, /^risk id$/i);
    const out = [];
    for (let i = h + 1; h >= 0 && i < R.length; i++) {
      const r = R[i] || [], id = tx(r[0]);
      if (!id || !/^(RSK|OPP)/i.test(id) || !tx(r[2])) continue;
      const imp = {}, timp = {};
      DIMS.forEach((k, j) => { imp[k] = nu(r[11 + j]); timp[k] = nu(r[30 + j]); });
      const score = nu(r[17]), tscore = nu(r[36]);
      out.push({ id, type: tx(r[1]) || 'Threat', title: tx(r[2]), cause: tx(r[3]), event: tx(r[4]), impact: tx(r[5]), owner: tx(r[6]), entry: ds(r[7]), raisedBy: tx(r[8]),
        status: tx(r[9]) || 'Open', L: nu(r[10]), imp, score, rating: tx(r[18]) || band(score), prox: tx(r[19]), trend: tx(r[20]), strategy: tx(r[21]),
        planned: tx(r[22]), implemented: tx(r[23]), actOwner: tx(r[24]), actDate: ds(r[25]), revDate: ds(r[26]), actPct: nu(r[27]), actStatus: tx(r[28]),
        tL: nu(r[29]), timp, tscore, trating: tx(r[37]) || band(tscore), comm: tx(r[38]), esc: tx(r[39]) });
    }
    return out;
  }

  function issues(XL, wb) {
    const R = sheet(XL, wb, /^master$/i) || [];
    const h = hdrRow(R, 0, /^issue id$/i);
    const out = [];
    for (let i = h + 1; h >= 0 && i < R.length; i++) {
      const r = R[i] || [], id = tx(r[0]);
      if (!id || !/^ISU/i.test(id) || !tx(r[1])) continue;
      const imp = {}; DIMS.forEach((k, j) => { imp[k] = nu(r[10 + j]); });
      const prio = nu(r[16]);
      out.push({ id, title: tx(r[1]), desc: tx(r[2]), impact: tx(r[3]), cat: tx(r[4]), sub: tx(r[5]), entry: ds(r[6]), raisedBy: tx(r[7]), status: tx(r[8]) || 'Open',
        U: nu(r[9]), imp, prio, rating: tx(r[17]) || band(prio), planned: tx(r[18]), implemented: tx(r[19]), owner: tx(r[20]), planDate: ds(r[21]), resDate: ds(r[22]),
        resStatus: tx(r[23]), esc: tx(r[24]), escDate: ds(r[25]), risk: tx(r[26]), notes: tx(r[27]) });
    }
    return out;
  }

  function keyItems(XL, wb) {
    const R = sheet(XL, wb, /^weekly risk report$/i) || [];
    const title = tx((R[0] || [])[0]) || '';
    const wk = (/#\s*(\d+)/.exec(title) || [])[1];
    const from = ds((R[1] || [])[1]), to = ds((R[1] || [])[3]);
    const h = hdrRow(R, 0, /^serial/i);
    const out = [];
    for (let i = h + 1; h >= 0 && i < R.length; i++) {
      const r = R[i] || [], id = tx(r[2]);
      if (!id || !tx(r[4])) continue;
      out.push({ n: nu(r[0]), id, type: tx(r[3]), title: tx(r[4]), cat: tx(r[5]), prob: tx(r[6]) || (isNum(r[6]) ? Math.round(r[6] * 100) + '%' : null), raised: ds(r[7]), mgmt: tx(r[8]),
        area: tx(r[9]), weight: nu(r[10]), act: tx(r[11]), lateStart: ds(r[12]), fcStart: ds(r[13]), float: tx(r[14]), severity: tx(r[15]), planned: tx(r[16]), actStatus: tx(r[17]), owner: tx(r[18]),
        cea: tx(r[19]), ceaFS: ds(r[20]), ceaAS: ds(r[21]), dMin: nu(r[22]), dML: nu(r[23]), dMax: nu(r[24]), ceaFF: ds(r[25]), ceaAF: ds(r[26]), sea: tx(r[27]), seaDur: nu(r[28]),
        remain: nu(r[29]), mustStart: ds(r[30]), ceaStatus: tx(r[31]), confidence: tx(r[32]), trend: tx(r[33]), notes: tx(r[34]) });
    }
    return { week: wk ? +wk : null, from, to, items: out };
  }

  function supply(XL, wb) {
    const R = sheet(XL, wb, /^template$/i) || [];
    let date = null; for (let i = 0; i < 4; i++) (R[i] || []).forEach((v, j) => { if (/data date/i.test(String(v || ''))) for (let k = j + 1; k < j + 5 && !date; k++) date = ds((R[i] || [])[k]); });
    const h = hdrRow(R, 0, /^s\.?n$/i), head = (R[h] || []).map(v => tx(v));
    const out = [];
    for (let i = h + 1; h >= 0 && i < R.length; i++) {
      const r = R[i] || [];
      if (!tx(r[3])) continue;
      out.push({ n: nu(r[0]), proj: tx(r[1]), cat: tx(r[2]), item: tx(r[3]), vendor: tx(r[4]), origin: tx(r[5]), mode: tx(r[6]), port: tx(r[7]), unit: tx(r[8]),
        qty: nu(r[9]), onSite: nu(r[10]), runsOut: ds(r[11]), remaining: nu(r[12]), stage: tx(r[13]), dProc: nu(r[14]), dFab: nu(r[15]), dShip: nu(r[16]), lead: nu(r[17]),
        expected: ds(r[18]), delivered: ds(r[19]), activity: tx(r[20]), actId: tx(r[21]), needBL: ds(r[22]), needFC: ds(r[23]), float: tx(r[24]), variance: nu(r[25]), gap: tx(r[26]),
        mitigation: tx(r[27]), mitNote: tx(r[28]) });
    }
    return { date, head: head.slice(0, 29), items: out };
  }

  function lessons(XL, wb) {
    const R = sheet(XL, wb, /^capture ll$/i) || [];
    const h = hdrRow(R, 0, /^sn$/i);
    const out = [];
    for (let i = h + 1; h >= 0 && i < R.length; i++) {
      const r = R[i] || [];
      if (!tx(r[7])) continue;
      out.push({ n: nu(r[0]), date: ds(r[1]), by: tx(r[2]), entity: tx(r[3]), project: tx(r[4]), discipline: tx(r[5]), phase: tx(r[6]), title: tx(r[7]), desc: tx(r[8]), cause: tx(r[9]),
        impacts: [r[10], r[11], r[12], r[13]].map(tx).filter(Boolean), recommended: tx(r[14]), implemented: tx(r[15]), status: tx(r[16]), notes: tx(r[17]) });
    }
    return out;
  }

  function permits(XL, wb) {
    const R = sheet(XL, wb, /^register$/i) || [];
    const h = hdrRow(R, 0, /^ref no/i);
    const out = [];
    for (let i = h + 1; h >= 0 && i < R.length; i++) {
      const r = R[i] || [], ref = tx(r[0]);
      if (!ref || !tx(r[1])) continue;
      out.push({ ref, title: tx(r[1]), type: tx(r[2]), authority: tx(r[3]), no: tx(r[4]), from: nu(r[5]), to: nu(r[6]), resp: tx(r[7]), submitted: ds(r[8]), approved: ds(r[9]),
        effective: ds(r[10]), expiry: ds(r[11]), duration: nu(r[12]), status: tx(r[13]), remarks: tx(r[14]), next: tx(r[15]) });
    }
    return out;
  }

  // one workbook → { kind, week, payload }
  function parse(XL, wb, fileName) {
    const kind = detect(wb);
    if (!kind) throw new Error('Not a recognised risk file (register, issue log, weekly report, supply chain survey, lessons learnt or permits register)');
    const P = { register, issues, key: keyItems, supply, lessons, permits }[kind](XL, wb);
    let week = fileWeek(fileName);
    if (kind === 'key' && P.week) week = P.week;
    return { kind, week, file: fileName || null, payload: P };
  }

  // add a parsed file to the data set; the newest week becomes "current", every week leaves a compact snapshot
  function merge(D, res) {
    D = D || { v: 1, weeks: {}, history: {} };
    const w = res.week || (D.current && D.current.week) || 0;
    if (res.kind === 'lessons') { D.lessons = res.payload; D.lessonsFile = res.file; }
    else if (res.kind === 'permits') { D.permits = res.payload; D.permitsFile = res.file; }
    else {
      const W = D.weeks[w] || (D.weeks[w] = { week: w, files: {} });
      W.files[res.kind] = res.file;
      if (res.kind === 'register') W.risks = res.payload;
      if (res.kind === 'issues') W.issues = res.payload;
      if (res.kind === 'key') { W.key = res.payload.items; W.from = res.payload.from; W.to = res.payload.to; }
      if (res.kind === 'supply') { W.supply = res.payload.items; W.supplyDate = res.payload.date; }
    }
    // keep the full detail only for the two latest weeks (current + previous), compact snapshots for all
    const ws = Object.keys(D.weeks).map(Number).sort((a, b) => a - b);
    ws.forEach(k => {
      const W = D.weeks[k];
      const H = D.history[k] || (D.history[k] = { week: k });
      if (W.to) H.to = W.to;
      if (W.risks) H.r = W.risks.map(x => [x.id, x.status, x.score, x.type]);
      if (W.issues) H.i = W.issues.map(x => [x.id, x.status, x.prio]);
    });
    ws.slice(0, -2).forEach(k => { delete D.weeks[k]; });
    D.updated = new Date().toISOString().slice(0, 10);
    return D;
  }

  const API = { parse, merge, detect, fileWeek, band };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.RISKP = API;
})(typeof window !== 'undefined' ? window : globalThis);
