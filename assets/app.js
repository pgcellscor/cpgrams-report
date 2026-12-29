/* SCoR CPGRAMS Daily Report - local browser app */
(() => {
  const $ = (id) => document.getElementById(id);
  const state = {
    excelRows: [],
    excelMeta: {},
    subjectMap: new Map(),
    subjectAltMap: new Map(),
    subjectSources: [],
    previewRows: [],
    summary: null,
    cumulative: null,
    appeals: [],
  };

  const DEFAULT_UNITS = ['BZA','GNT','VSKP','GTL','TPTY Workshop','RYPS Workshop','CAO/C','PFA','PCCM','PCOM','PCPO','PCME','PCEE','PCE','PCSTE','PCMD','PCSC','HQ Vigilance'];
  const UNIT_ALIASES = {
    'VIJAYAWADA': 'BZA', 'BZA': 'BZA',
    'GUNTUR': 'GNT', 'GNT': 'GNT',
    'VISAKHAPATNAM': 'VSKP', 'WALTAIR': 'VSKP', 'VSKP': 'VSKP',
    'GUNTAKAL': 'GTL', 'GTL': 'GTL',
    'TIRUPATI WORKSHOP': 'TPTY Workshop', 'TPTY WORKSHOP': 'TPTY Workshop', 'TPTY': 'TPTY Workshop', 'WTPYS': 'TPTY Workshop', 'TPTY WS': 'TPTY Workshop',
    'RYPS': 'RYPS Workshop', 'RYPS WORKSHOP': 'RYPS Workshop', 'RAILWAY WORKSHOP': 'RYPS Workshop', 'WRYPS': 'RYPS Workshop',
    'CAO/C': 'CAO/C', 'CAO C': 'CAO/C', 'CONSTRUCTION': 'CAO/C', 'CAO/RSP': 'CAO/RSP',
    'PFA': 'PFA', 'ACCOUNTS': 'PFA',
    'PCCM': 'PCCM', 'COMMERCIAL': 'PCCM',
    'PCOM': 'PCOM', 'OPERATING': 'PCOM',
    'PCPO': 'PCPO', 'PERSONNEL': 'PCPO',
    'PCME': 'PCME', 'MECHANICAL': 'PCME',
    'PCEE': 'PCEE', 'ELECTRICAL': 'PCEE',
    'PCE': 'PCE', 'ENGINEERING': 'PCE',
    'PCSTE': 'PCSTE', 'S&T': 'PCSTE',
    'PCMD': 'PCMD', 'MEDICAL': 'PCMD',
    'PCSC': 'PCSC', 'RPF': 'PCSC', 'SECURITY': 'PCSC',
    'HQ VIGILANCE': 'HQ Vigilance', 'VIGILANCE': 'HQ Vigilance', 'CVC': 'HQ Vigilance',
    'CPRO': 'CPRO',
  };

  function setStatus(id, msg, type='') {
    const el = $(id);
    el.textContent = msg;
    el.className = 'status' + (type ? ' ' + type : '');
  }

  function todayISO() {
    const d = new Date();
    const off = d.getTimezoneOffset();
    return new Date(d.getTime() - off * 60000).toISOString().slice(0, 10);
  }

  function fmtDate(iso) {
    if (!iso) return '';
    const d = new Date(iso + 'T00:00:00');
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleDateString('en-GB', { day:'2-digit', month:'2-digit', year:'numeric' });
  }

  function normalizeKey(s) {
    return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  }

  function cleanText(v) {
    return String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  }

  function makeSubject(text) {
    return cleanText(String(text || ''))
      .replace(/^(Subject of Grievance|Subject|Brief History|Grievance|Complaint)\s*[:\-]\s*/i, '')
      .replace(/\s+/g, ' ')
      .trim();
  }
  function makeTwoLineSubject(text) { return makeSubject(text); }

  function parseNumber(v) {
    const n = Number(String(v ?? '').replace(/[^0-9.-]/g, ''));
    return Number.isFinite(n) ? n : 0;
  }

  function detectHeaderRow(rows) {
    // rows: array of arrays
    let bestIdx = 0, bestScore = -1;
    const want = ['registration','reg','case','reference','complainant','name','pending days','days','pending with','subject','brief','division','department','unit'];
    for (let i = 0; i < Math.min(rows.length, 15); i++) {
      const r = rows[i] || [];
      const joined = r.map(normalizeKey).join(' | ');
      let score = 0;
      for (const w of want) if (joined.includes(w)) score++;
      const nonEmpty = r.filter(x => cleanText(x)).length;
      score += Math.min(nonEmpty, 8) * 0.1;
      if (score > bestScore) { bestScore = score; bestIdx = i; }
    }
    return bestIdx;
  }

  function rowsFromSheet(ws) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
  }

  function objectRowsFromArrays(arrays) {
    if (!arrays.length) return [];
    const headerIdx = detectHeaderRow(arrays);
    const headers = (arrays[headerIdx] || []).map((h, i) => cleanText(h) || `col_${i+1}`);
    const out = [];
    for (let i = headerIdx + 1; i < arrays.length; i++) {
      const r = arrays[i] || [];
      if (r.every(c => !cleanText(c))) continue;
      const obj = {};
      headers.forEach((h, j) => { obj[h] = r[j] ?? ''; });
      obj.__rowNum = i + 1;
      out.push(obj);
    }
    return { headers, rows: out, headerIdx };
  }

  function findCol(headers, patterns, avoid=[]) {
    const norm = headers.map(h => ({ raw: h, k: normalizeKey(h) }));
    for (const p of patterns) {
      const hit = norm.find(h => p.test(h.k) && !avoid.some(a => a.test(h.k)));
      if (hit) return hit.raw;
    }
    return null;
  }

  async function readWorkbookFromFile(file) {
    const buf = await file.arrayBuffer();
    return XLSX.read(buf, { type: 'array', cellDates: false });
  }

  function normalizeUnit(rawUnit, rawPendingWith, trackedUnits) {
    const source = cleanText(rawUnit) || cleanText(rawPendingWith);
    const upper = source.toUpperCase();
    // check tracked units first
    for (const u of trackedUnits) {
      const uu = u.toUpperCase();
      if (upper === uu || upper.includes(uu) || uu.includes(upper) && upper.length > 2) return u;
    }
    for (const [alias, canon] of Object.entries(UNIT_ALIASES)) {
      if (upper === alias || upper.includes(alias)) return canon;
    }
    // try to extract token before space/slash from Pending With like "1. Visakhapatnam Division"
    const m = upper.match(/\b(BZA|GNT|VSKP|GTL|WTPYS|RYPS|WRYPS|CAO\/C|PFA|PCCM|PCOM|PCPO|PCME|PCEE|PCE|PCSTE|PCMD|PCSC)\b/);
    if (m) return normalizeUnit(m[1], '', trackedUnits);
    // fallback: last token-like segment
    const short = source.split(/[\-|,\/]/).map(s=>s.trim()).find(s => s.length <= 10 && /^[A-Za-z /]+$/.test(s));
    return short || source || 'Unassigned';
  }

  function parseExcelWorkbook(wb, fileName) {
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const arrays = rowsFromSheet(ws);
    const { headers, rows } = objectRowsFromArrays(arrays);

    const colReg = findCol(headers, [/registration|reg no|case no|reference no|reference number|grievance no|grievance reg/]);
    const colName = findCol(headers, [/complainant|name of complainant|applicant|employee name/], [/file name/]);
    const colDays = findCol(headers, [/pending days|days pending|pendency days|days/], [/date/]);
    const colPendingWith = findCol(headers, [/pending with|currently pending|office|pending at/]);
    let colUnit = findCol(headers, [/division|department|unit|pending unit/], [/pending with/]);
    const colSubject = findCol(headers, [/subject of grievance|subject/], [/brief history/]) || findCol(headers, [/brief history|grievance description|description|matter/]);
    const colStatus = findCol(headers, [/status/]);
    const colLink = findCol(headers, [/link|url|case link|grievance link|view/]);

    const mapped = [];
    for (const r of rows) {
      const reg = cleanText(r[colReg]);
      const name = cleanText(r[colName]);
      const days = parseNumber(r[colDays]);
      const pendingWith = cleanText(r[colPendingWith]);
      let unitRaw = cleanText(r[colUnit]);
      if (!unitRaw) {
        // fallback: scan row values for a known unit token (handles unlabeled columns like F in Age Wise Pendency Detail)
        for (const h of headers) {
          const v = cleanText(r[h]).toUpperCase();
          if (/^(BZA|GNT|VSKP|GTL|WTPYS|RYPS|WRYPS|TPTY WORKSHOP|TPTY|CAO\/C|PFA|PCCM|PCOM|PCPO|PCME|PCEE|PCE|PCSTE|PCMD|PCSC|HQ VIGILANCE)$/.test(v)) { unitRaw = cleanText(r[h]); break; }
        }
      }
      const subject = cleanText(r[colSubject]);
      const status = cleanText(r[colStatus]);
      const link = cleanText(r[colLink]);
      if (!reg && !name && !pendingWith) continue;
      mapped.push({ reg, name, days, pendingWith, unitRaw, subject, status, link, raw: r });
    }

    // try second sheet for appeal counts? ignore for now
    return { fileName, sheetName, headers, colReg, colName, colDays, colPendingWith, colUnit, colSubject, colStatus, rows: mapped };
  }

  function regVariants(reg) {
    const up = cleanText(reg).toUpperCase();
    const alnum = up.replace(/[^A-Z0-9]/g, '');
    const numNorm = alnum.replace(/(\d+)$/, (m) => String(Number(m)));
    return { up, alnum, numNorm };
  }

  function indexSubject(entry, reg) {
    const { up, alnum, numNorm } = regVariants(reg);
    for (const k of [alnum, numNorm]) {
      if (k && !state.subjectAltMap.has(k)) state.subjectAltMap.set(k, entry);
    }
    return up;
  }

  function addSubjectsFromRows(rows, headers, sourceName) {
    const colReg = findCol(headers, [/registration|reg no|case no|reference no|reference number|grievance no|docket/]);
    const colSubject = findCol(headers, [/subject of grievance|subject/], [/brief history/]) || findCol(headers, [/brief history|grievance subject|description|matter/]);
    const colBrief = findCol(headers, [/brief history|brief|remarks|details/], [/subject of grievance/]);
    const colName = findCol(headers, [/complainant|name of complainant|applicant|employee name/], [/file name/]);
    const colPendingWith = findCol(headers, [/pending with|pending unit|division|department|office/]);
    const colLink = findCol(headers, [/link|url|case link|grievance link|view/]);
    let added = 0;
    if (!colReg) return { added, colReg, colSubject, colPendingWith, colBrief, colName, colLink };
    for (const r of rows) {
      const reg = cleanText(r[colReg]).toUpperCase();
      if (!reg) continue;
      const rawSubject = cleanText(r[colSubject]);
      const rawBrief = cleanText(r[colBrief]);
      // Keep the full subject text (never truncated); fall back to brief history if subject is empty.
      const subject = makeSubject(rawSubject || rawBrief);
      const name = cleanText(r[colName]);
      const pendingWith = cleanText(r[colPendingWith]);
      const link = cleanText(r[colLink]);
      const existing = state.subjectMap.get(reg);
      if (!existing) {
        if (!subject && !name && !link) continue;
        const entry = { subject, brief: makeSubject(rawBrief || rawSubject), name, pendingWith, link, reg, source: sourceName };
        state.subjectMap.set(reg, entry);
        indexSubject(entry, reg);
        added++;
      } else {
        if (!existing.subject && subject) existing.subject = subject;
        if (!existing.brief && rawBrief) existing.brief = makeSubject(rawBrief);
        if (!existing.name && name) existing.name = name;
        if (!existing.pendingWith && pendingWith) existing.pendingWith = pendingWith;
        if (!existing.link && link) existing.link = link;
        indexSubject(existing, reg);
      }
    }
    return { added, colReg, colSubject, colPendingWith, colBrief, colName, colLink };
  }

  async function parseSubjectFile(file) {
    const wb = /\.csv$/i.test(file.name)
      ? XLSX.read(await file.text(), { type: 'string', raw: false })
      : await readWorkbookFromFile(file);
    let total = 0; const details = [];
    for (const sn of wb.SheetNames) {
      const ws = wb.Sheets[sn];
      const arrays = rowsFromSheet(ws);
      const { headers, rows } = objectRowsFromArrays(arrays);
      const res = addSubjectsFromRows(rows, headers, `${file.name} / ${sn}`);
      total += res.added;
      details.push(`${sn}: +${res.added}${res.colReg?` [reg=${res.colReg}]`:''}${res.colSubject?` [sub=${res.colSubject}]`:''}${res.colName?` [name=${res.colName}]`:''}`);
    }
    return { total, details };
  }

  function parseSheetUrl(url) {
    const m = String(url).trim().match(/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    if (!m) return null;
    const gidMatch = String(url).match(/[?&#]gid=([0-9]+)/);
    return { id: m[1], gid: gidMatch ? gidMatch[1] : '0' };
  }

  function sheetUrlToCsvExport(url) {
    const p = parseSheetUrl(url);
    if (!p) return null;
    return `https://docs.google.com/spreadsheets/d/${p.id}/export?format=csv&gid=${p.gid}`;
  }

  // JSONP via Google Visualization API works from file://, localhost, incognito and online
  // without CORS (as long as the sheet is shared publicly).
  function fetchGvizTable(id, gid, timeoutMs = 20000) {
    return new Promise((resolve, reject) => {
      const cbName = '__gvizCb_' + Math.random().toString(36).slice(2);
      const url = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(id)}/gviz/tq?tqx=responseHandler:${cbName}&gid=${encodeURIComponent(gid)}`;
      let done = false;
      const script = document.createElement('script');
      const cleanup = () => {
        try { delete window[cbName]; } catch (_) {}
        if (script.parentNode) script.parentNode.removeChild(script);
      };
      const timer = setTimeout(() => {
        if (done) return;
        done = true; cleanup();
        reject(new Error('Google Sheet fetch timed out. Check internet / sheet sharing.'));
      }, timeoutMs);
      window[cbName] = (data) => {
        if (done) return;
        done = true; clearTimeout(timer); cleanup();
        if (!data || data.status !== 'ok' || !data.table) {
          const err = (data && data.errors && data.errors[0] && (data.errors[0].detailed_message || data.errors[0].message)) || 'Sheet not accessible publicly';
          return reject(new Error(err + '. Share as "Anyone with the link" (Viewer).'));
        }
        const cols = (data.table.cols || []).map(c => c.label || c.id || '');
        const arrays = [cols];
        for (const row of (data.table.rows || [])) {
          arrays.push((row.c || []).map(c => c ? (c.f != null ? c.f : (c.v != null ? c.v : '')) : ''));
        }
        resolve({ headers: cols, arrays });
      };
      script.onerror = () => {
        if (done) return;
        done = true; clearTimeout(timer); cleanup();
        reject(new Error('Google Sheet JSONP blocked (network/incognito).'));
      };
      script.src = url;
      document.head.appendChild(script);
    });
  }

  async function fetchSheetCsv(url) {
    const p = parseSheetUrl(url);
    if (!p) throw new Error('Invalid Google Sheet URL');
    let lastErr = null;
    // 1) JSONP (no CORS issues in incognito / file:// / online)
    try {
      const { headers, arrays } = await fetchGvizTable(p.id, p.gid);
      const { headers: hdrs, rows } = objectRowsFromArrays(arrays);
      const r = addSubjectsFromRows(rows, hdrs, `Google Sheet ${p.id} / gid ${p.gid}`);
      if (!r.colReg || !r.colSubject) throw new Error(`Fetched but could not detect Reg/Subject columns (headers: ${hdrs.slice(0,8).join(', ')})`);
      return { exportUrl: url, ...r, headers: hdrs };
    } catch (e) { lastErr = e; }
    // 2) CSV fetch fallback
    const candidates = [
      `https://docs.google.com/spreadsheets/d/${p.id}/export?format=csv&gid=${p.gid}`,
      `https://docs.google.com/spreadsheets/d/${p.id}/gviz/tq?tqx=out:csv&gid=${p.gid}`,
      `https://docs.google.com/spreadsheets/d/${p.id}/pub?gid=${p.gid}&single=true&output=csv`,
    ];
    for (const exportUrl of candidates) {
      try {
        const res = await fetch(exportUrl, { mode: 'cors', credentials: 'omit', cache: 'no-store' });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const text = await res.text();
        const head = text.slice(0, 400).toLowerCase();
        if (head.includes('<!doctype html') || head.includes('<html') || head.includes('accounts.google.com') || head.includes('signin')) {
          throw new Error('Private/login-protected sheet (browser fetch blocked). Share it as "Anyone with the link" (Viewer).');
        }
        const wb = XLSX.read(text, { type: 'string' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const arrays = rowsFromSheet(ws);
        const { headers, rows } = objectRowsFromArrays(arrays);
        const r = addSubjectsFromRows(rows, headers, exportUrl);
        if (!r.colReg || !r.colSubject) throw new Error(`Fetched but could not detect Reg/Subject columns (headers: ${headers.slice(0,8).join(', ')})`);
        return { exportUrl, ...r, headers };
      } catch (e) { lastErr = e; }
    }
    throw lastErr || new Error('Failed to fetch sheet');
  }

  async function loadSubjectCsvTextDirect(name, text) {
    const wb = XLSX.read(text, {type:'string'});
    let total=0; const details=[];
    for (const sn of wb.SheetNames) {
      const ws = wb.Sheets[sn]; const arrays = rowsFromSheet(ws); const {headers,rows}=objectRowsFromArrays(arrays);
      const r = addSubjectsFromRows(rows, headers, `${name} / ${sn}`); total+=r.added; details.push(`${sn}: +${r.added} [reg=${r.colReg||'?'} subject=${r.colSubject||'?'}]`);
    }
    return {total,details};
  }

  function decodeBase64Utf8(b64) {
    const bin = atob(b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return new TextDecoder('utf-8').decode(bytes);
  }

  // Loads local CSV copies of the two subject sheets. Works over localhost AND file://
  // (embedded snapshots in assets/subjects.js or assets/data.js are used as fallback).
  async function loadLocalSubjectCsvs() {
    let total = 0; const details = [];
    const sources = [
      { name: 'subjects1.csv', embedded: () => window.SUB1?.value || (window.SAMPLE_S1_B64 ? decodeBase64Utf8(window.SAMPLE_S1_B64) : '') },
      { name: 'subjects2.csv', embedded: () => window.SUB2?.value || (window.SAMPLE_S2_B64 ? decodeBase64Utf8(window.SAMPLE_S2_B64) : '') },
    ];
    for (const src of sources) {
      let text = '';
      let via = 'file';
      try {
        const res = await fetch(src.name, { cache: 'no-store' });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        text = await res.text();
      } catch (_) {
        try { text = src.embedded() || ''; via = 'embedded snapshot'; } catch (_) { text = ''; }
      }
      if (text) {
        const r = await loadSubjectCsvTextDirect(src.name, text);
        total += r.total;
        details.push(`${src.name} (${via}): +${r.total}`);
      } else {
        details.push(`${src.name}: not loaded`);
      }
    }
    return { total, details };
  }

  // Google Apps Script ContentService JSONP bridge: works from file:// and localhost
  // without CORS, and reads private sheets under the owner's Gmail account.
  function callServiceJsonp(serviceUrl, timeoutMs = 25000) {
    return new Promise((resolve, reject) => {
      const cbName = '__cpgramsCb_' + Math.random().toString(36).slice(2);
      const url = serviceUrl.trim() + (serviceUrl.includes('?') ? '&' : '?') + 'callback=' + cbName;
      let done = false;
      const cleanup = () => {
        try { delete window[cbName]; } catch (_) {}
        if (script && script.parentNode) script.parentNode.removeChild(script);
      };
      const timer = setTimeout(() => {
        if (done) return;
        done = true;
        cleanup();
        reject(new Error('Service timed out. Check the Web App URL and deployment access.'));
      }, timeoutMs);
      window[cbName] = (data) => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        cleanup();
        if (!data || typeof data !== 'object') return reject(new Error('Invalid service response.'));
        resolve(data);
      };
      const script = document.createElement('script');
      script.src = url;
      script.async = true;
      script.onerror = () => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        cleanup();
        reject(new Error('Could not load service URL (network/blocked).'));
      };
      document.head.appendChild(script);
    });
  }

  function getTrackedUnits() {
    return $('unitsInput').value.split(',').map(s => cleanText(s)).filter(Boolean);
  }

  function getCumulative() {
    return state.cumulative || {
      period: `SCoR Formation to Till Date (As on ${fmtDate(todayISO())})`,
      received: 0, disposed: 0, dispPct: '0%', disposedDisplay: '0(0%)', avg: 0, pending: 0, d0_15: 0, dgt15: 0
    };
  }

  function setCumulative(c) {
    state.cumulative = { ...getCumulative(), ...c };
    renderCumulative();
  }

  function parseAppealsWorkbook(wb) {
    const out = [];
    for (const sn of wb.SheetNames) {
      const ws = wb.Sheets[sn];
      const arrays = rowsFromSheet(ws);
      // find rows that look like data: slno, division, total, replied, ... total pending
      for (let i = 0; i < arrays.length; i++) {
        const r = (arrays[i] || []).map(v => cleanText(v));
        if (r.every(c => !c)) continue;
        const joined = r.join(' ').toLowerCase();
        if (joined.includes('summary of pending') || joined.includes('pending as on date for') || joined.includes('sl.')) continue;
        // detect a data row: has a division/name and numeric columns
        const nums = r.map(v => parseNumber(v));
        const nonEmpty = r.filter(Boolean);
        if (nonEmpty.length < 3) continue;
        // common layout: [slno, blank, total, replied, >1yr,6m-1y,3-6m,2-3m,1-2m,16d-1m,15d&less,total]
        // or [slno, division, total, replied, ...]
        let sl = r[0];
        let div = r[1] || r[2];
        // handle case where division is in col1 and numbers follow
        if (/^\d+$/.test(r[0]) && r[1] && !/^\d+$/.test(r[1])) {
          div = r[1];
        } else if (!/^\d+$/.test(r[0]) && r[0] && !/^total$/i.test(r[0])) {
          // maybe division in first col
          if (/^[A-Za-z/& ]+$/.test(r[0]) && parseNumber(r[2]) + parseNumber(r[3]) > 0) { sl=''; div=r[0]; }
        }
        const isTotal = /^total$/i.test(r[0]) || /^total$/i.test(r[1]) || joined.startsWith('total');
        if (isTotal) {
          const vals = r.filter(x => x !== '' && /^-?\d+(\.\d+)?$/.test(String(x).replace(/,/g,'')));
          // last 10 numeric values expected
          const n = r.map(x => parseNumber(x));
          // pick from end
          const tail = n.filter((v,idx)=> r[idx] !== '');
          const row = { sl:'', division:'Total', totalCases:n[2]||n[1]||0, replied:n[3]||n[2]||0, gt1y:n[4]||0, m6_12:n[5]||0, m3_6:n[6]||0, m2_3:n[7]||0, m1_2:n[8]||0, d16_1m:n[9]||0, d15:n[10]||0, pending:n[11]||n[10]||0, isTotal:true };
          // better: map by position using known layout
          row.totalCases = parseNumber(r[2]); row.replied = parseNumber(r[3]); row.gt1y=parseNumber(r[4]); row.m6_12=parseNumber(r[5]); row.m3_6=parseNumber(r[6]); row.m2_3=parseNumber(r[7]); row.m1_2=parseNumber(r[8]); row.d16_1m=parseNumber(r[9]); row.d15=parseNumber(r[10]); row.pending=parseNumber(r[11]);
          out.push(row);
          continue;
        }
        const hasDiv = div && /[A-Za-z]/.test(div) && !/^(division|more than|pending as on date|total cases|replied)$/i.test(div);
        const hasNums = r.slice(2).some(x => /^-?\d+$/.test(x));
        if (!hasDiv || !hasNums) continue;
        const row = {
          sl: /^\d+$/.test(sl) ? sl : '',
          division: div,
          totalCases: parseNumber(r[2]),
          replied: parseNumber(r[3]),
          gt1y: parseNumber(r[4]),
          m6_12: parseNumber(r[5]),
          m3_6: parseNumber(r[6]),
          m2_3: parseNumber(r[7]),
          m1_2: parseNumber(r[8]),
          d16_1m: parseNumber(r[9]),
          d15: parseNumber(r[10]),
          pending: parseNumber(r[11]),
          isTotal: false
        };
        // skip empty zero rows
        const sum = row.totalCases+row.replied+row.pending+row.gt1y+row.m6_12+row.m3_6+row.m2_3+row.m1_2+row.d16_1m+row.d15;
        if (sum === 0 && !row.division) continue;
        if (sum === 0 && /^total$/i.test(row.division)) { row.isTotal=true; out.push(row); continue; }
        if (sum === 0) continue;
        out.push(row);
      }
      if (out.length) break;
    }
    // dedupe total rows
    const seenTotal = { seen:false };
    return out.filter(r => { if(r.isTotal){ if(seenTotal.seen) return false; seenTotal.seen=true; } return true; });
  }

  async function fetchAppealsCsv(url) {
    const p = parseSheetUrl(url);
    if (!p) throw new Error('Invalid Google Sheet URL');
    // 1) JSONP first (works online / incognito / file:// without CORS)
    try {
      const { arrays } = await fetchGvizTable(p.id, p.gid);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(arrays), 'Sheet1');
      const rows = parseAppealsWorkbook(wb);
      if (rows.length) return rows;
      throw new Error('No appeal rows found in sheet');
    } catch (e) { console.error('Appeals JSONP failed:', e); }
    // 2) CSV fetch fallback
    const candidates = [
      `https://docs.google.com/spreadsheets/d/${p.id}/export?format=csv&gid=${p.gid}`,
      `https://docs.google.com/spreadsheets/d/${p.id}/gviz/tq?tqx=out:csv&gid=${p.gid}`,
      `https://docs.google.com/spreadsheets/d/${p.id}/pub?gid=${p.gid}&single=true&output=csv`,
    ];
    let lastErr = null;
    for (const exportUrl of candidates) {
      try {
        const res = await fetch(exportUrl, { mode: 'cors', credentials: 'omit', cache: 'no-store' });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const text = await res.text();
        const head = text.slice(0, 400).toLowerCase();
        if (head.includes('<!doctype html') || head.includes('<html') || head.includes('accounts.google.com') || head.includes('signin')) {
          throw new Error('Private/login-protected sheet (browser fetch blocked). Download CSV and upload it.');
        }
        const wb = XLSX.read(text, { type: 'string' });
        return parseAppealsWorkbook(wb);
      } catch (e) { lastErr = e; }
    }
    throw lastErr || new Error('Failed to fetch appeals sheet');
  }

  function renderAppeals() {
    const tbody = $('appealsTable').querySelector('tbody');
    const rows = (state.appeals || []).filter(r => !r.isTotal).sort((a,b) => b.pending - a.pending || a.division.localeCompare(b.division));
    const total = (state.appeals || []).find(r => r.isTotal);
    let html = rows.map((r,i) => `<tr>
      <td>${i+1}</td>
      <td>${escapeHtml(r.division)}</td>
      <td>${r.pending}</td>
    </tr>`).join('');
    if (total) html += `<tr style="font-weight:700;background:#fff8e6;"><td></td><td>Total</td><td>${total.pending}</td></tr>`;
    tbody.innerHTML = html;
  }

  function parseCumulativeWorkbook(wb) {
    // Find best sheet/row containing age-wise pendency stats
    for (const sn of wb.SheetNames) {
      const ws = wb.Sheets[sn];
      const arrays = rowsFromSheet(ws);
      // try detect header row
      let headerIdx = -1, best = -1;
      for (let i = 0; i < Math.min(arrays.length, 20); i++) {
        const joined = (arrays[i] || []).map(normalizeKey).join(' | ');
        let score = 0;
        ['grievance received','disposed','average disposal','pending 0 15','pending 16 30','pending now','pending as of now','brought forward'].forEach(k => { if (joined.includes(k)) score++; });
        if (score > best) { best = score; headerIdx = i; }
      }
      if (best < 2 || headerIdx < 0) continue;
      const headers = (arrays[headerIdx] || []).map((h,i)=>cleanText(h) || `col_${i+1}`);
      // data row: next non-empty row
      let dataRow = null;
      for (let i = headerIdx + 1; i < arrays.length; i++) {
        const r = arrays[i] || [];
        if (r.some(c => cleanText(c))) { dataRow = r; break; }
      }
      if (!dataRow) continue;
      const obj = {};
      headers.forEach((h,j)=>obj[h]=dataRow[j] ?? '');
      const col = (pats) => { const h = findCol(headers, pats); return h ? obj[h] : ''; };
      const received = parseNumber(col([/grievance.*received|received/]));
      const disposedRaw = cleanText(col([/grievance.*disposed|disposed/]));
      // Handle values like "1482(90%)" directly (don't concat digits into 148290)
      const disposed = parseNumber(disposedRaw.split('(')[0].replace(/,/g,''));
      const pctMatch = disposedRaw.match(/\(([^)]+)\)/);
      const dispPct = pctMatch ? pctMatch[1].trim() : (received && disposed ? Math.round(disposed/received*100)+'%' : '');
      const disposedDisplay = disposedRaw || (disposed + (dispPct ? `(${dispPct})` : ''));
      const avg = parseNumber(col([/average disposal/]));
      const pending = parseNumber(col([/pending as of now|pending now|total pending/])) || parseNumber(col([/pending <= *30|pending 0 30/]));
      const d0_15 = parseNumber(col([/pending 0 *-? *15/]));
      const d16_30 = parseNumber(col([/pending 16 *-? *30/]));
      const d31_45 = parseNumber(col([/pending 31 *-? *45/]));
      const d46_60 = parseNumber(col([/pending 46 *-? *60/]));
      const d61_90 = parseNumber(col([/pending 61 *-? *90/]));
      const d91_180 = parseNumber(col([/pending 91 *-? *180/]));
      const d181_365 = parseNumber(col([/pending 181 *-? *365/]));
      const dgt365 = parseNumber(col([/pending.*more than.*year|> *365/]));
      const dgt15 = d16_30 + d31_45 + d46_60 + d61_90 + d91_180 + d181_365 + dgt365;
      // period/date from title rows
      let period = state.cumulative?.period || `SCoR Formation to Till Date (As on ${fmtDate(todayISO())})`;
      for (let i = 0; i < Math.min(arrays.length, 5); i++) {
        const line = (arrays[i]||[]).map(c=>cleanText(c)).filter(Boolean).join(' ');
        const dm = line.match(/Date\s*[:\-]?\s*(\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4})/i);
        if (dm) { period = `SCoR Formation to Till Date (As on ${dm[1].replace(/[.\-]/g,'/')})`; break; }
      }
      if (received || disposed || pending || d0_15 || dgt15) {
        return { period, received, disposed, dispPct, disposedDisplay, avg, pending: pending || (d0_15 + dgt15), d0_15, dgt15 };
      }
    }
    return null;
  }

  function renderCumulative() {
    const c = getCumulative();
    const el = $('cumPeriodLabel'); if (el) el.textContent = c.period || '';
    const disposedText = c.disposedDisplay || `${c.disposed}(${c.dispPct})`;
    const cards = [
      ['Received', c.received], ['Disposed', disposedText], ['Avg Disposal Days', c.avg],
      ['Pending as on Date', c.pending], ['0-15 Days', c.d0_15], ['> 15 Days', c.dgt15]
    ];
    $('cumCards').innerHTML = cards.map(([label,value]) => `<div class="card"><div class="label">${escapeHtml(label)}</div><div class="value">${escapeHtml(String(value))}</div></div>`).join('');
    $('cumTable').querySelector('tbody').innerHTML = `<tr>
      <td>${c.received}</td><td>${escapeHtml(disposedText)}</td><td>${c.avg}</td><td>${c.pending}</td><td>${c.d0_15}</td><td>${c.dgt15}</td>
    </tr>`;
  }

  function buildPreview() {
    const threshold = parseNumber($('threshold').value) || 15;
    const trackedUnits = getTrackedUnits();
    const linkTemplate = cleanText($('linkTemplate')?.value);
    const preview = state.excelRows.map((r, idx) => {
      const regKey = cleanText(r.reg).toUpperCase();
      let sub = state.subjectMap.get(regKey);
      if (!sub) {
        const { alnum, numNorm } = regVariants(regKey);
        sub = state.subjectAltMap.get(alnum) || state.subjectAltMap.get(numNorm);
      }
      const subject = makeSubject(cleanText(sub?.subject) || cleanText(sub?.brief) || cleanText(r.subject));
      const name = cleanText(r.name) || cleanText(sub?.name);
      const unit = normalizeUnit(r.unitRaw, r.pendingWith, trackedUnits);
      let link = cleanText(r.link) || cleanText(sub?.link);
      if (!link && linkTemplate && r.reg) link = linkTemplate.replace(/\{reg\}/g, encodeURIComponent(cleanText(r.reg)));
      return {
        sno: idx + 1,
        reg: r.reg,
        name,
        subject,
        days: r.days,
        pendingWith: r.pendingWith,
        unit,
        status: r.status,
        link,
        overThreshold: r.days > threshold,
        matchedSubject: !!(sub && cleanText(sub.subject)),
      };
    });

    const isClosed = (r) => {
      const s = cleanText(r.status).toUpperCase();
      return s.includes('CLOSED') || s === 'DISPOSED' || s === 'RESOLVED';
    };
    const filtered = preview
      .filter(r => r.days > threshold && !isClosed(r))
      .sort((a,b) => a.unit.localeCompare(b.unit) || b.days - a.days || a.reg.localeCompare(b.reg));
    state.previewRows = filtered;
    state.allRows = preview;

    const byUnit = new Map();
    for (const u of trackedUnits) byUnit.set(u, 0);
    for (const r of filtered) {
      const key = byUnit.has(r.unit) ? r.unit : (trackedUnits.find(u => u.toUpperCase()===r.unit.toUpperCase()) || r.unit);
      if (!byUnit.has(key)) byUnit.set(key, 0);
      byUnit.set(key, (byUnit.get(key) || 0) + 1);
    }

    // Order the grievance list exactly like the slide-1 "Grievance breakup" unit order,
    // then by pending days (highest first) within each unit.
    const breakupOrder = new Map([...byUnit.entries()].filter(([,v]) => v > 0).map(([u], i) => [u.toUpperCase(), i]));
    const unitRank = (u) => {
      const key = String(u || '').toUpperCase();
      return breakupOrder.has(key) ? breakupOrder.get(key) : Number.MAX_SAFE_INTEGER;
    };
    filtered.sort((a,b) => unitRank(a.unit) - unitRank(b.unit) || b.days - a.days || a.reg.localeCompare(b.reg));
    filtered.forEach((r, i) => r.reportSno = i + 1);

    const received = parseNumber($('metricReceived')?.value);
    const disposed = parseNumber($('metricDisposed')?.value);
    const avgDays = parseNumber($('metricAvgDays')?.value);
    const pendingTotal = parseNumber($('metricPendingTotal')?.value) || preview.length;
    const pendingLE15 = parseNumber($('metricPendingLE15')?.value) || preview.filter(r => r.days <= threshold).length;
    const pendingGT15 = filtered.length;
    const disposalPct = received ? Math.round((disposed / received) * 100) : null;

    state.summary = { threshold, trackedUnits, byUnit, received, disposed, avgDays, pendingTotal, pendingLE15, pendingGT15, disposalPct, reportDate: $('reportDate').value, title: $('reportTitle').value || 'CPGRAMS cases status SCoR', cumulative: getCumulative() };
    renderSummary();
    renderCumulative();
    renderTable();
    return state.summary;
  }

  function renderSummary() {
    const s = state.summary;
    if (!s) { $('summaryCards').innerHTML = ''; return; }
    const cards = [
      ['Pending as on date', s.pendingTotal, false],
      ['Pending <= ' + s.threshold + ' days', s.pendingLE15, false],
      ['Pending > ' + s.threshold + ' days', s.pendingGT15, true],
      ['Units with > ' + s.threshold + ' days', [...s.byUnit.values()].filter(v => v > 0).length, false],
    ];
    $('summaryCards').innerHTML = cards.map(([label,value,warn]) => `<div class="card ${warn?'warn':''}"><div class="label">${escapeHtml(label)}</div><div class="value">${escapeHtml(String(value))}</div></div>`).join('');
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  }

  function renderTable() {
    const tbody = $('previewTable').querySelector('tbody');
    const rows = state.previewRows;
    $('previewMeta').textContent = rows.length ? `${rows.length} case(s) pending > ${state.summary.threshold} days` : 'No preview yet.';
    tbody.innerHTML = rows.map(r => `<tr>
      <td>${r.reportSno}</td>
      <td>${r.link ? `<a href="${escapeHtml(r.link)}" target="_blank" rel="noopener">${escapeHtml(r.reg)}</a>` : escapeHtml(r.reg)}</td>
      <td>${escapeHtml(r.name)}</td>
      <td>${escapeHtml(r.subject || '')}${r.subject ? '' : ' <span class="pill">Subject missing</span>'}</td>
      <td>${escapeHtml(String(r.days))}</td>
      <td>${escapeHtml(r.pendingWith)}</td>
      <td><span class="pill">${escapeHtml(r.unit)}</span></td>
    </tr>`).join('');
  }

  function ensurePreview() {
    if (!state.excelRows.length) throw new Error('Upload the CPGRAMS Excel file first.');
    buildPreview();
    if (!state.previewRows.length) throw new Error(`No cases found above ${state.summary.threshold} days.`);
    return state.summary;
  }

  function fileSafeDate(iso) { return (iso || todayISO()).replace(/-/g,'.'); }

  // Shared slide model: PDF is rendered from the same slides as PPT (no layout differences)
  function hexRgb(hex) {
    const h = String(hex || '1F4E79').replace('#', '');
    return [parseInt(h.slice(0,2),16) || 0, parseInt(h.slice(2,4),16) || 0, parseInt(h.slice(4,6),16) || 0];
  }

  // Short department label from a "Pending With" value, e.g.
  // "1. Commercial Branch BZA Divn" -> "Commercial"
  function shortDeptFromPending(pendingWith) {
    const txt = String(pendingWith || '').toLowerCase();
    if (!txt) return '';
    const rules = [
      [/commercial|\bcomml\b/, 'Comml'],
      [/accounts|\baccts?\b/, 'Accounts'],
      [/engineering|\bengg\b/, 'Engg'],
      [/electrical|\belectr\b|\belec\b/, 'Electrical'],
      [/personnel|\bpers\b/, 'Personnel'],
      [/operating|\boptg\b|operations/, 'Operating'],
      [/mechanical|\bmech\b/, 'Mechanical'],
      [/security|\brpf\b|\bgrp\b/, 'Security'],
      [/carriage repair|\bcrs\b|\bcr shop\b/, 'CRS'],
      [/locomotive|\bloco\b|\blox\b/, 'Loco'],
      [/signal.{0,20}telecom|\bs&t\b|\bsig\b|\btelecom\b/, 'S&T'],
      [/stores|\bstore\b/, 'Stores'],
      [/vigilance/, 'Vigilance'],
      [/medical|\bhospital\b/, 'Medical'],
      [/safety/, 'Safety'],
      [/finance|budget/, 'Finance'],
      [/establishment|\bestt\b/, 'Estt'],
      [/administration|\badmin\b/, 'Admin'],
      [/construction|\bconstn\b/, 'Constn'],
      [/public relations/, 'PR'],
      [/provident fund|\bpf\b/, 'PF'],
      [/pension/, 'Pension'],
      [/legal|\blaw\b/, 'Law'],
      [/catering/, 'Catering'],
      [/ticket checking|\btte\b/, 'TTE'],
      [/running|trains?/, 'Trains'],
      [/civil|works\b/, 'Civil'],
    ];
    let best = '', bestPos = Infinity;
    for (const [re, code] of rules) {
      const m = re.exec(txt);
      if (m && m.index < bestPos) { bestPos = m.index; best = code; }
    }
    return best;
  }

  function unitWithDept(r) {
    const u = String(r.unit || '').trim();
    const dept = shortDeptFromPending(r.pendingWith);
    if (dept && u.toUpperCase().includes(dept.toUpperCase())) return u;
    if (u && dept) return `${u}\n(${dept})`;
    return u || (dept ? `(${dept})` : '');
  }

  function buildReportSlides(s, c) {
    const titleBlue = '1F497D';
    const slide1Blue = '335B94';
    const headBlue = '2F5496';
    const bodyBlue = '1F4E79';
    const red = 'FF0000';
    const white = 'FFFFFF';
    const black = '000000';
    const cell = (text, opts = {}) => ({
      fontSize: 16, bold: true, color: slide1Blue, fill: white,
      valign: 'middle', align: 'left', margin: [2, 2, 2, 2], text: String(text ?? ''), ...opts
    });
    const dateText = fmtDate(s.reportDate);
    const slides = [];

    // Slide 1 - Cumulative status + unit breakup (left) and appeals (right), matching the reference PPT
    const disposedText = c.disposedDisplay || `${c.disposed}(${c.dispPct})`;
    const leftRows = [
      [cell(`SCoR CPGRAMS Position\n${c.period}`, { align: 'center', colspan: 2 })],
      [cell('Grievance(s) Received'), cell(String(c.received ?? ''), { align: 'center' })],
      [cell('Grievance(s) Disposed'), cell(disposedText, { align: 'center' })],
      [cell('Average Disposal Time(Days)'), cell(String(c.avg ?? ''), { align: 'center' })],
      [cell('Pending as on today'), cell(String(s.pendingTotal || '0'), { align: 'center', color: red })],
      [cell('Pending < = 15 days'), cell(String(s.pendingLE15 || '0'), { align: 'center' })],
      [cell(`Unit/Div wise cases pending more than ${s.threshold} days`, { align: 'center', colspan: 2 })],
      [cell(`Pending more than ${s.threshold} days`, { color: red }), cell(String(s.pendingGT15 || '0'), { align: 'center', color: red })],
      [cell('Unit/Division', { align: 'center' }), cell(`> ${s.threshold} days`, { align: 'center' })],
    ];
    const unitEntries = [...s.byUnit.entries()].filter(([, cv]) => cv > 0);
    for (const [u, cv] of unitEntries) {
      leftRows.push([cell(u, { align: 'center', bold: false }), cell(String(cv), { align: 'center', bold: false })]);
    }
    if (!unitEntries.length) leftRows.push([cell('No data', { align: 'center', bold: false }), cell('0', { align: 'center', bold: false })]);
    const leftRowH = Array.from({ length: leftRows.length }, (_, i) => (i === 0 ? 0.614 : (i === 6 ? 0.313 : (i >= 9 ? 0.313 : 0.387))));
    const leftTotal = leftRowH.reduce((a, b) => a + b, 0);
    if (leftTotal > 6.8) {
      const scale = 6.8 / leftTotal;
      for (let i = 0; i < leftRowH.length; i++) leftRowH[i] = Math.max(0.20, leftRowH[i] * scale);
    }

    const appealsAll = state.appeals || [];
    const appealRows = appealsAll.filter(r => !r.isTotal).sort((a, b) => b.pending - a.pending || a.division.localeCompare(b.division));
    const appealTotal = (appealsAll.find(r => r.isTotal) || {}).pending ?? appealRows.reduce((a, r) => a + (Number(r.pending) || 0), 0);
    const rightRows = [
      [cell(`${appealTotal} Appeals position over SCOR`, { align: 'center', colspan: 3 })],
      [cell('S no', { align: 'center' }), cell('Div/Unit', { align: 'center' }), cell('Total Appeals', { align: 'center' })],
    ];
    for (let i = 0; i < appealRows.length; i++) {
      rightRows.push([
        cell(String(i + 1), { align: 'center', bold: false }),
        cell(appealRows[i].division, { align: 'center', bold: false }),
        cell(String(appealRows[i].pending), { align: 'center', bold: false }),
      ]);
    }
    if (!appealRows.length) rightRows.push([cell('', { align: 'center' }), cell('No data', { align: 'center', bold: false }), cell('0', { align: 'center', bold: false })]);
    rightRows.push([cell('', { align: 'center' }), cell('Total', { align: 'center' }), cell(String(appealTotal), { align: 'center' })]);
    const rightRowH = Array.from({ length: rightRows.length }, (_, i) => (i === 0 ? 0.588 : 0.30));
    const rightTotal = rightRowH.reduce((a, b) => a + b, 0);
    if (rightTotal > 5.9) {
      const scale = 5.9 / rightTotal;
      for (let i = 0; i < rightRowH.length; i++) rightRowH[i] = Math.max(0.20, rightRowH[i] * scale);
    }

    slides.push({
      texts: [
        { text: `${s.title} as on ${dateText}`, x: 2.855, y: -0.141, w: 7.623, h: 0.791, fontSize: 24, bold: true, color: titleBlue, align: 'center' },
      ],
      tables: [
        { x: 0.67, y: 0.437, w: 5.997, colW: [3.03, 2.967], rowH: leftRowH, fontSize: 16, border: black, rows: leftRows },
        { x: 7.894, y: 1.249, w: 4.166, colW: [0.671, 1.438, 2.057], rowH: rightRowH, fontSize: 16, border: black, rows: rightRows },
      ]
    });

    // Detail slides - 6 columns matching the reference PPT (Pending = Unit + short department),
    // dynamically packed up to 10 rows per slide so long subjects stay inside 16:9 margins.
    const detailColW = [0.539, 2.014, 1.706, 7.024, 0.819, 0.973];
    const detailX = 0.128, detailY = 0.584, detailW = 13.076;
    let measureDoc = null;
    try {
      measureDoc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'pt', format: [960, 540] });
      measureDoc.setFont('helvetica', 'bold'); measureDoc.setFontSize(12);
    } catch (_) {}
    const rowValues = (r) => [r.reportSno, r.reg || '', r.name || '', r.subject || '', r.days ?? '', unitWithDept(r)];
    const estRowPt = (vals) => {
      let lines = 1;
      vals.forEach((v, idx) => {
        let n = 1;
        const txt = String(v ?? '');
        if (measureDoc) n = measureDoc.splitTextToSize(txt, Math.max(12, detailColW[idx] * 72 - 6)).length;
        else {
          const cpl = Math.max(8, detailColW[idx] * 9);
          n = txt.split('\n').reduce((a, s) => a + Math.max(1, Math.ceil(s.length / cpl)), 0);
        }
        if (n > lines) lines = n;
      });
      return Math.max(0.442 * 72, lines * 15.5 + 7);
    };
    const rowHeights = state.previewRows.map(r => estRowPt(rowValues(r)));
    const headerPt = 0.266 * 72;
    const availPt = (7.5 - detailY - 0.18) * 72;
    let start = 0;
    while (start < state.previewRows.length) {
      let end = start + 1;
      let rowHPt = rowHeights[start];
      while (end < state.previewRows.length && (end - start) < 10) {
        const nextH = Math.max(rowHPt, rowHeights[end]);
        if (headerPt + (end - start + 1) * nextH > availPt) break;
        rowHPt = nextH;
        end++;
      }
      const chunk = state.previewRows.slice(start, end);
      const units = [...new Set(chunk.map(r => String(r.unit || '').trim()).filter(Boolean))];
      const unitLabel = units.length ? units.slice(0, 6).join(', ') + (units.length > 6 ? ', ...' : '') : '';
      const title = `Grievances > ${s.threshold} days` + (unitLabel ? `     ${unitLabel}` : '');
      const head = ['S.No', 'Reg No', "Complainant's", 'Brief History', 'Days', 'Pending']
        .map(t => cell(t, { fontSize: 14, color: headBlue, align: 'center', fontFace: 'Arial', margin: [1, 1, 1, 1] }));
      const body = chunk.map(r => {
        const v = rowValues(r);
        return [
          cell(v[0], { fontSize: 12, color: bodyBlue, align: 'center', fontFace: 'Arial' }),
          cell(v[1], { fontSize: 12, color: bodyBlue, align: 'left', fontFace: 'Arial' }),
          cell(v[2], { fontSize: 12, color: bodyBlue, align: 'left', fontFace: 'Arial' }),
          cell(v[3], { fontSize: 12, color: bodyBlue, align: 'just', fontFace: 'Arial' }),
          cell(v[4], { fontSize: 12, color: bodyBlue, align: 'center', fontFace: 'Arial' }),
          cell(v[5], { fontSize: 12, color: bodyBlue, align: 'center', fontFace: 'Arial' }),
        ];
      });
      slides.push({
        texts: [{ text: title, x: 0.208, y: 0.035, w: 13.076, h: 0.616, fontSize: 20, bold: true, color: titleBlue, align: 'left', underlineFirst: 'Grievances', fontFace: 'Arial' }],
        tables: [{
          x: detailX, y: detailY, w: detailW, colW: detailColW,
          rowH: [headerPt / 72, ...chunk.map(() => rowHPt / 72)],
          fontSize: 12, border: titleBlue, rows: [head, ...body]
        }]
      });
      start = end;
    }
    return slides;
  }

  function renderPPTSlides(slides, s) {
    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: 'WIDE_16x9', width: 13.333, height: 7.5 });
    pptx.layout = 'WIDE_16x9';
    pptx.author = 'SCoR CPGRAMS';
    pptx.title = `CPGRAMS ${s.reportDate}`;
    for (const def of slides) {
      const sl = pptx.addSlide();
      for (const t of def.texts) {
        const common = { x: t.x, y: t.y, w: t.w, h: t.h, fontSize: t.fontSize, bold: t.bold, color: t.color, align: t.align || 'left', fontFace: t.fontFace || 'Arial', margin: 0 };
        if (t.underlineFirst && t.text.startsWith(t.underlineFirst)) {
          sl.addText([
            { text: t.underlineFirst, options: { underline: true } },
            { text: t.text.slice(t.underlineFirst.length), options: {} }
          ], common);
        } else sl.addText(t.text, common);
      }
      for (const tb of def.tables) {
        sl.addTable(tb.rows.map(row => row.map(c => {
          const options = { ...c };
          delete options.text;
          options.fontFace = options.fontFace || 'Arial';
          return { text: c.text, options };
        })), {
          x: tb.x, y: tb.y, w: tb.w, colW: tb.colW, rowH: tb.rowH, fontSize: tb.fontSize || 12,
          fontFace: 'Arial', valign: 'middle', border: { pt: 1, color: tb.border || '1F497D' }, autoPage: false, margin: [2, 2, 2, 2]
        });
      }
    }
    return pptx.writeFile({ fileName: `CPGRAMS_${fileSafeDate(s.reportDate)}.pptx` });
  }

  function renderPDFSlides(slides, s) {
    const { jsPDF } = window.jspdf;
    const PT = 72;
    const pageW = 13.333 * PT;
    const pageH = 7.5 * PT;
    const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: [pageW, pageH] });
    slides.forEach((def, pageIdx) => {
      if (pageIdx > 0) doc.addPage([pageW, pageH], 'landscape');
      for (const t of def.texts) {
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(t.fontSize);
        doc.setTextColor(...hexRgb(t.color));
        const baseline = t.y * PT + t.fontSize * 0.88;
        if (t.align === 'center') doc.text(t.text, t.x * PT + t.w * PT / 2, baseline, { align: 'center' });
        else doc.text(t.text, t.x * PT, baseline);
        if (t.underlineFirst && t.text.startsWith(t.underlineFirst)) {
          const uw = doc.getTextWidth(t.underlineFirst);
          doc.setLineWidth(0.8);
          doc.line(t.x * PT, baseline + 2, t.x * PT + uw, baseline + 2);
        }
      }
      for (const tb of def.tables) {
        const xPt = tb.x * PT;
        const wPt = tb.w * PT;
        const rowHPt = (r) => Array.isArray(tb.rowH) ? (tb.rowH[r] || tb.rowH[0]) : (tb.rowH || 0.4);
        doc.autoTable({
          startY: tb.y * PT,
          margin: { left: xPt, right: pageW - xPt - wPt, top: 0, bottom: 0 },
          tableWidth: wPt,
          body: tb.rows.map(row => row.map(c => c.colspan ? { content: c.text, colSpan: c.colspan } : c.text)),
          theme: 'grid',
          styles: {
            font: 'helvetica', fontSize: tb.fontSize || 12, fontStyle: 'bold',
            cellPadding: [2, 2, 2, 2], lineColor: hexRgb(tb.border || '1F497D'), lineWidth: 1,
            valign: 'middle', overflow: 'linebreak', minCellHeight: rowHPt(0) * PT
          },
          columnStyles: Object.fromEntries(tb.colW.map((cw, i) => [i, { cellWidth: cw * PT }])),
          didParseCell: (data) => {
            const c = tb.rows[data.row.index] && tb.rows[data.row.index][data.column.index];
            if (!c) return;
            const st = data.cell.styles;
            st.fontSize = c.fontSize || tb.fontSize || 12;
            st.fontStyle = c.bold === false ? 'normal' : 'bold';
            st.textColor = hexRgb(c.color);
            st.fillColor = hexRgb(c.fill);
            st.halign = ['center', 'right', 'left', 'justify'].includes(c.align) ? c.align : 'left';
            st.valign = c.valign || 'middle';
            st.minCellHeight = rowHPt(data.row.index) * PT;
            if (c.margin) st.cellPadding = c.margin;
          }
        });
      }
    });
    doc.save(`CPGRAMS_${fileSafeDate(s.reportDate)}.pdf`);
  }
  async function generatePDF() {
    const s = ensurePreview();
    const c = s.cumulative || getCumulative();
    renderPDFSlides(buildReportSlides(s, c), s);
  }

  async function generatePPT() {
    const s = ensurePreview();
    const c = s.cumulative || getCumulative();
    return renderPPTSlides(buildReportSlides(s, c), s);
  }

  // Basic login gate (static/client-side; for hosted basic access)
  const LOGIN_USER = (window.CPGRAMS_CONFIG && window.CPGRAMS_CONFIG.loginUser) || 'scor';
  const LOGIN_PASS = (window.CPGRAMS_CONFIG && window.CPGRAMS_CONFIG.loginPass) || 'cpgrams';
  function showApp() { const gate=$('loginGate'), app=$('appRoot'); if (gate) gate.style.display='none'; if (app) app.style.display=''; }
  function showLogin() { const gate=$('loginGate'), app=$('appRoot'); if (gate) gate.style.display='flex'; if (app) app.style.display='none'; try { sessionStorage.removeItem('cpgrams_auth'); } catch(_){} }
  function isAuthed() { try { return sessionStorage.getItem('cpgrams_auth') === '1'; } catch (_) { return false; } }
  function setAuthed(v) { try { if (v) sessionStorage.setItem('cpgrams_auth','1'); else sessionStorage.removeItem('cpgrams_auth'); } catch (_) {} }
  const loginForm = $('loginForm');
  if (loginForm) {
    loginForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const u = cleanText($('loginUser')?.value);
      const p = String($('loginPass')?.value || '');
      if (u.toLowerCase() === String(LOGIN_USER).toLowerCase() && p === String(LOGIN_PASS)) {
        setAuthed(true);
        setStatus('loginStatus', 'Login successful.', 'ok');
        showApp();
      } else {
        setAuthed(false);
        setStatus('loginStatus', 'Invalid username or password.', 'err');
      }
    });
  }
  const logoutBtn = $('logoutBtn');
  if (logoutBtn) logoutBtn.addEventListener('click', () => { setAuthed(false); showLogin(); setStatus('loginStatus','Logged out.',''); });
  if (isAuthed()) showApp(); else showLogin();

  // Event wiring
  const SUBJECT_SHEET_URLS = (window.CPGRAMS_CONFIG?.subjectSheetUrls) || [
    'https://docs.google.com/spreadsheets/d/1Y1PGHmeGswfNLG9p_6axcUTjpQtLfY5stUFHkZqYTOk/edit?gid=2122155042#gid=2122155042',
    'https://docs.google.com/spreadsheets/d/11Xw-oYz1AhJgBW53imEtnEQt3nFOtjDy0QZjZnYYgXM/edit?gid=616951954#gid=616951954'
  ];
  const APPEALS_SHEET_URL = window.CPGRAMS_CONFIG?.appealsSheetUrl ||
    'https://docs.google.com/spreadsheets/d/1ubjo4dseO7P-4TvApxt-hSSpH8pTXECNTA5sKuqUYHw/edit?gid=21561701#gid=21561701';
  $('reportDate').value = todayISO();
  state.cumulative = getCumulative();
  if ($('pgSheetUrl')) $('pgSheetUrl').value = SUBJECT_SHEET_URLS[0] || '';
  if ($('sgSheetUrl')) $('sgSheetUrl').value = SUBJECT_SHEET_URLS[1] || '';
  // Backward compat if older HTML still has a single textarea
  if ($('sheetUrl')) $('sheetUrl').value = SUBJECT_SHEET_URLS.join('\n');
  const serviceInput = $('serviceUrl');
  if (serviceInput) {
    serviceInput.value = window.CPGRAMS_CONFIG?.serviceUrl ||
      (() => { try { return localStorage.getItem('cpgrams_service_url') || ''; } catch (_) { return ''; } })();
    serviceInput.addEventListener('change', () => {
      try { localStorage.setItem('cpgrams_service_url', cleanText(serviceInput.value)); } catch (_) {}
    });
  }
  function getServiceUrl() { return cleanText($('serviceUrl')?.value); }

  $('excelFile').addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    $('excelFileName').textContent = file.name;
    setStatus('excelStatus', 'Reading Excel...');
    try {
      const wb = await readWorkbookFromFile(file);
      const parsed = parseExcelWorkbook(wb, file.name);
      state.excelRows = parsed.rows;
      state.excelMeta = parsed;
      setStatus('excelStatus', `Loaded ${parsed.rows.length} rows from ${parsed.sheetName}. Columns: Reg=${parsed.colReg||'?'}, Name=${parsed.colName||'?'}, Days=${parsed.colDays||'?'}, Pending=${parsed.colPendingWith||'?'}, Unit=${parsed.colUnit||'?'}${parsed.colSubject?`, Subject=${parsed.colSubject}`:''}`, 'ok');
      buildPreview();
    } catch (err) {
      console.error(err);
      setStatus('excelStatus', 'Failed to read Excel: ' + err.message, 'err');
    }
  });

  async function loadFromService(silent) {
    const serviceUrl = getServiceUrl();
    if (!serviceUrl) return null;
    if (!silent) setStatus('sheetStatus', 'Loading sheets through your Google Apps Script bridge...');
    const data = await callServiceJsonp(serviceUrl);
    let total = 0; const details = [];
    const sheets = [['Sheet 1', data.sheet1], ['Sheet 2', data.sheet2]];
    for (const [label, text] of sheets) {
      if (!text) { details.push(`${label}: empty`); continue; }
      const r = await loadSubjectCsvTextDirect(label, text);
      total += r.total;
      details.push(`${label}: +${r.total} [reg=${(r.details[0]||'').match(/reg=([^\s\]]+)/)?.[1]||'?'}]`);
    }
    if (data.appeals) {
      const wb = XLSX.read(data.appeals, { type: 'string' });
      state.appeals = parseAppealsWorkbook(wb);
      renderAppeals();
      details.push(`Appeals: ${state.appeals.filter(r => !r.isTotal).length} rows`);
    }
    setStatus('sheetStatus', `Subjects loaded via bridge: ${total}. ${details.join(' | ')} Total subject map: ${state.subjectMap.size}.`, total > 0 ? 'ok' : 'err');
    if (state.excelRows.length) buildPreview();
    return { total, details };
  }

  function getSubjectSheetUrls() {
    const pg = cleanText($('pgSheetUrl')?.value);
    const sg = cleanText($('sgSheetUrl')?.value);
    const fromBoxes = [pg, sg].filter(Boolean);
    if (fromBoxes.length) return fromBoxes;
    const fromOld = ($('sheetUrl') ? $('sheetUrl').value : '').split(/\n+/).map(s => s.trim()).filter(Boolean);
    return fromOld.length ? fromOld : SUBJECT_SHEET_URLS;
  }

  async function loadSubjectSheetsOnline(silent) {
    if (silent === undefined) silent = false;
    const serviceUrl = getServiceUrl();
    if (serviceUrl) {
      try { return await loadFromService(silent); }
      catch (err) {
        console.error(err);
        setStatus('sheetStatus', `Bridge failed: ${err.message}. Local/CSV fallback remains available.`, 'err');
      }
    }
    const list = getSubjectSheetUrls();
    if (!silent) setStatus('sheetStatus', 'Fetching subjects from Google Sheets (PG/SG)...');
    let total = 0; const details = []; let fetchedSheets = 0;
    for (const url of list) {
      try {
        const r = await fetchSheetCsv(url);
        total += r.added;
        fetchedSheets++;
        const gid = (url.match(/gid=([0-9]+)/) || [])[1] || '0';
        details.push(`${r.added} new (gid ${gid}, reg=${r.colReg||'?'}, subject=${r.colSubject||'?'})`);
      } catch (err) {
        console.error(err);
        const gid = (url.match(/gid=([0-9]+)/) || [])[1] || '0';
        details.push(`gid ${gid} failed: ${err.message}`);
      }
    }
    const ok = fetchedSheets > 0;
    const msg = ok
      ? `Subjects refreshed from Google Sheets. ${total} new added (already-loaded entries kept). ${details.join(' | ')} Total subject map: ${state.subjectMap.size}.`
      : `No subjects fetched online. ${details.join(' | ')} Check sharing ("Anyone with the link" - Viewer) or upload CSV/Excel fallback.`;
    setStatus('sheetStatus', msg, ok ? 'ok' : 'err');
    if (state.excelRows.length) buildPreview();
    return { total: total, details: details, fetchedSheets };
  }

  if ($('fetchSheetBtn')) $('fetchSheetBtn').addEventListener('click', function() { loadSubjectSheetsOnline(false); });
  function openSheetCsvDownload(url) {
    const p = parseSheetUrl(url);
    if (!p) return setStatus('sheetStatus', 'Invalid sheet URL', 'err');
    const exportUrl = `https://docs.google.com/spreadsheets/d/${p.id}/export?format=csv&gid=${p.gid}`;
    window.open(exportUrl, '_blank');
    setStatus('sheetStatus', `Opened CSV download for gid ${p.gid}. Save it, then upload using "Or upload subject CSV/Excel files".`, 'ok');
  }
  if ($('dlSheet1')) $('dlSheet1').addEventListener('click', () => {
    const urls = getSubjectSheetUrls();
    openSheetCsvDownload(urls[0] || SUBJECT_SHEET_URLS[0]);
  });
  if ($('dlSheet2')) $('dlSheet2').addEventListener('click', () => {
    const urls = getSubjectSheetUrls();
    openSheetCsvDownload(urls[1] || SUBJECT_SHEET_URLS[1]);
  });
  if ($('sheetFile')) $('sheetFile').addEventListener('change', async (e) => {
    const files = [...(e.target.files || [])];
    if (!files.length) return;
    const label = $('sheetFileName'); if (label) label.textContent = files.length === 1 ? files[0].name : `${files.length} files selected`;
    setStatus('sheetStatus', 'Reading subject files...');
    try {
      let total = 0; const details = [];
      for (const f of files) { const r = await parseSubjectFile(f); total += r.total; details.push(`${f.name}: +${r.total}`); }
      setStatus('sheetStatus', `Loaded ${total} subjects. ${details.join(' | ')} Total subject map: ${state.subjectMap.size}.`, 'ok');
      if (state.excelRows.length) buildPreview();
    } catch (err) {
      console.error(err);
      setStatus('sheetStatus', 'Failed to read subject file: ' + err.message, 'err');
    }
  });
  if ($('loadLocalSubjects')) $('loadLocalSubjects').addEventListener('click', async () => {
    setStatus('sheetStatus', 'Loading local subjects1.csv / subjects2.csv ...');
    const { total, details } = await loadLocalSubjectCsvs();
    const ok = total > 0;
    setStatus('sheetStatus', `Local subject load: ${total}. ${details.join(' | ')} Total subject map: ${state.subjectMap.size}.`, ok ? 'ok' : 'err');
    if (state.excelRows.length) buildPreview();
  });
  // Startup loading is sequenced in the IIFE at the bottom of this file.
  $('cumFile').addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    $('cumFileName').textContent = file.name;
    setStatus('cumStatus', 'Reading cumulative Excel...');
    try {
      const wb = await readWorkbookFromFile(file);
      const cum = parseCumulativeWorkbook(wb);
      if (!cum) throw new Error('Could not detect cumulative/age-wise pendency values. Please check the Excel format.');
      setCumulative(cum);
      setStatus('cumStatus', `Loaded cumulative status: Received ${cum.received}, Disposed ${cum.disposed} (${cum.dispPct}), Pending ${cum.pending}, 0-15 ${cum.d0_15}, >15 ${cum.dgt15}.`, 'ok');
    } catch (err) {
      console.error(err);
      setStatus('cumStatus', 'Failed to read cumulative Excel: ' + err.message, 'err');
    }
  });

  $('appealsUrl').value = APPEALS_SHEET_URL;

  async function loadAppealsFromSheet(silent) {
    if (getServiceUrl() && state.appeals.length) return;
    const url = cleanText($('appealsUrl').value);
    if (!url) return setStatus('appealsStatus', 'Paste appeals Google Sheet URL.', 'err');
    if (!silent) setStatus('appealsStatus', 'Fetching appeals sheet...');
    try {
      state.appeals = await fetchAppealsCsv(url);
      renderAppeals();
      setStatus('appealsStatus', `Loaded ${state.appeals.filter(r=>!r.isTotal).length} division/department rows.`, 'ok');
    } catch (err) {
      console.error(err);
      setStatus('appealsStatus', `Could not fetch sheet (${err.message}). If blocked by CORS, use the bridge or download as CSV and upload it.`, 'err');
      if (!state.appeals.length) {
        try {
          const res = await fetch('appeals.csv', { cache: 'no-store' });
          if (res.ok) {
            const wb = XLSX.read(await res.text(), { type: 'string' });
            state.appeals = parseAppealsWorkbook(wb);
            renderAppeals();
            setStatus('appealsStatus', `Loaded ${state.appeals.filter(r=>!r.isTotal).length} division/department rows from local appeals.csv.`, 'ok');
          }
        } catch (_) {}
      }
    }
  }
  if ($('fetchAppealsBtn')) $('fetchAppealsBtn').addEventListener('click', () => loadAppealsFromSheet(false));
  loadAppealsFromSheet(true);
  $('appealsFile').addEventListener('change', async (e) => {
    const file = e.target.files?.[0]; if (!file) return;
    $('appealsFileName').textContent = file.name;
    setStatus('appealsStatus', 'Reading appeals file...');
    try {
      const wb = /\.csv$/i.test(file.name) ? XLSX.read(await file.text(), { type: 'string' }) : await readWorkbookFromFile(file);
      state.appeals = parseAppealsWorkbook(wb);
      renderAppeals();
      setStatus('appealsStatus', `Loaded ${state.appeals.filter(r=>!r.isTotal).length} division/department rows.`, 'ok');
    } catch (err) { console.error(err); setStatus('appealsStatus', 'Failed to read appeals file: ' + err.message, 'err'); }
  });

  $('previewBtn').addEventListener('click', () => {
    try { buildPreview(); setStatus('actionStatus', `Preview updated: ${state.previewRows.length} case(s) > ${state.summary.threshold} days.`, 'ok'); }
    catch (err) { setStatus('actionStatus', err.message, 'err'); }
  });
  $('pdfBtn').addEventListener('click', async () => {
    $('pdfBtn').disabled = true; setStatus('actionStatus', 'Generating PDF...');
    try { await generatePDF(); setStatus('actionStatus', 'PDF generated.', 'ok'); }
    catch (err) { console.error(err); setStatus('actionStatus', err.message, 'err'); }
    finally { $('pdfBtn').disabled = false; }
  });
  $('pptBtn').addEventListener('click', async () => {
    $('pptBtn').disabled = true; setStatus('actionStatus', 'Generating PPT...');
    try { await generatePPT(); setStatus('actionStatus', 'PPT generated.', 'ok'); }
    catch (err) { console.error(err); setStatus('actionStatus', err.message, 'err'); }
    finally { $('pptBtn').disabled = false; }
  });

  // Expose for automation/testing
  window.CPGRAMS = {
    state, parseExcelWorkbook, parseSubjectFile, addSubjectsFromRows, buildPreview, buildReportSlides, renderPDFSlides, renderPPTSlides, generatePDF, generatePPT, parseAppealsWorkbook, fetchAppealsCsv, fetchGvizTable, fetchSheetCsv, loadSubjectSheetsOnline, renderAppeals, setCumulative, getCumulative, callServiceJsonp, loadFromService, loadLocalSubjectCsvs, loadSubjectCsvTextDirect,
    async loadAppealsCsvText(name, text) {
      const wb = XLSX.read(text, {type:'string'});
      state.appeals = parseAppealsWorkbook(wb);
      renderAppeals();
      setStatus('appealsStatus', `Loaded ${state.appeals.filter(r=>!r.isTotal).length} division/department rows.`, 'ok');
      return state.appeals;
    },
    async loadExcelBase64(name, b64) {
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i=0;i<bin.length;i++) bytes[i]=bin.charCodeAt(i);
      const wb = XLSX.read(bytes, {type:'array', cellDates:false});
      const parsed = parseExcelWorkbook(wb, name);
      state.excelRows = parsed.rows; state.excelMeta = parsed;
      $('excelFileName').textContent = name;
      setStatus('excelStatus', `Loaded ${parsed.rows.length} rows from ${parsed.sheetName}. Columns: Reg=${parsed.colReg||'?'}, Name=${parsed.colName||'?'}, Days=${parsed.colDays||'?'}, Pending=${parsed.colPendingWith||'?'}, Unit=${parsed.colUnit||'?'}`, 'ok');
      buildPreview();
      return parsed;
    },
    async loadSubjectCsvText(name, text) {
      const wb = XLSX.read(text, {type:'string'});
      let total=0; const details=[];
      for (const sn of wb.SheetNames) {
        const ws = wb.Sheets[sn]; const arrays = rowsFromSheet(ws); const {headers,rows}=objectRowsFromArrays(arrays);
        const r = addSubjectsFromRows(rows, headers, `${name} / ${sn}`); total+=r.added; details.push(`${sn}: +${r.added}`);
      }
      setStatus('sheetStatus', `Loaded ${total} subjects. ${details.join(' | ')} Total: ${state.subjectMap.size}`, 'ok');
      if (state.excelRows.length) buildPreview();
      return {total,details};
    }
  };

  // Initial empty render
  state.summary = { threshold: 15, byUnit: new Map(), received:0, disposed:0, avgDays:0, pendingTotal:0, pendingLE15:0, pendingGT15:0, disposalPct:null, reportDate: todayISO(), title: $('reportTitle').value, cumulative: getCumulative() };
  renderSummary();
  renderCumulative();

  // Startup: Apps Script bridge (if set) â†’ direct fetch of the 2 sheets â†’ local CSV/embedded snapshot.
  (async () => {
    try {
      const online = await loadSubjectSheetsOnline(true);
      const local = await loadLocalSubjectCsvs();
      if (state.excelRows.length) buildPreview();
      if (online && (online.fetchedSheets > 0)) {
        setStatus('sheetStatus', `Subjects loaded online: ${online.total} new. ${local.total} from local snapshot. Total subject map: ${state.subjectMap.size}.`, 'ok');
      } else {
        setStatus('sheetStatus', `Online fetch unavailable. ${local.total} subjects loaded from local snapshot. Check internet/share settings, or upload CSV/Excel fallback.`, 'err');
      }
    } catch (_) {
      setStatus('sheetStatus', 'Subject map not loaded. Share both sheets as "Anyone with the link" (Viewer), then click Refresh Subjects.', 'err');
    }
  })();
})();

