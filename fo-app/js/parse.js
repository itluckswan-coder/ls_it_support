// ---- report parsers: input = array of text lines rebuilt from a PDF ----
const num = s => s == null ? null : parseFloat(String(s).replace(/,/g, ''));
const AMT = '-?[\\d,]+\\.\\d{2}';
const DATE = '\\d\\d\\/\\d\\d\\/\\d{4}';
const ROOM = '(?:[0-9]{3}|PHU\\d|[A-Z]{1,2}\\d{2,3})';

function detectType(lines) {
  const head = lines.slice(0, 12).join(' ');
  const t = [
    ['cashier', /Cashier Drop Report/i], ['daily', /Daily Income Report/i], ['trial', /Trial Balance Report/i],
    ['posting', /Hotel Posting Journal/i], ['inhouse', /Guest In House/i], ['folio', /Guest Folio Balance/i],
    ['mgmt', /Management Report/i], ['departure', /Expected Departure/i], ['arrival', /Expected Arrival/i],
    ['maid', /Maid Makeup Room Report/i], ['forecast', /Reservation Forecast/i],
    ['transfer', /Room\s*Tran?s?fer/i], ['cityledger', /City Ledger\s+Page/i]
  ].find(([, re]) => re.test(head));
  return t ? t[0] : null;
}

function firstMatch(lines, re) { for (const l of lines) { const m = l.match(re); if (m) return m; } return null; }

function parseCashier(lines) {
  const r = { tx: [], count: [], shift: null, date: null, audit: null };
  const sh = firstMatch(lines, /Shift\s*:\s*(Morning|Afternoon|Night)/i); r.shift = sh && sh[1];
  const d = firstMatch(lines, new RegExp('Report Date\\s*:\\s*(' + DATE + ')')); r.date = d && d[1];
  const a = firstMatch(lines, /Audit No\.\s*:\s*(\S+)/); r.audit = a && a[1];
  for (const l of lines) {
    let m = l.match(new RegExp('(?:Cash Count\\s+)?(\\d+)\\s+(\\d+)\\s*Baht\\s+(' + AMT + ')\\s*$'));
    if (m) { r.count.push({ qty: +m[1], note: +m[2], amt: num(m[3]) }); continue; }
    m = l.match(/Net Cash Drop\s*:\s*(-?[\d,]+\.\d{2})/); if (m) { r.net = num(m[1]); continue; }
    m = l.match(/Total Cash Count\s*:\s*(-?[\d,]+\.\d{2})/); if (m) { r.total = num(m[1]); continue; }
    m = l.match(/Over\s*\/\s*Short\s*:\s*(-?[\d,]+\.\d{2})/); if (m) { r.overShort = num(m[1]); continue; }
    m = l.match(new RegExp('(?:^|\\s)(\\d{3,4})\\s+([A-Za-z][A-Za-z .\\-/]*?)\\s+(' + AMT + ')\\s*$'));
    if (m) r.tx.push({ code: m[1], desc: m[2].trim(), amt: num(m[3]) });
  }
  return r;
}

function parseCodeTable(lines) { // lines like "300 Cash 495.00 ..." -> first amount
  const codes = {};
  for (const l of lines) {
    const m = l.match(new RegExp('^\\s*(\\d{3,4})\\s+([A-Za-z][^\\d]*?)\\s+(' + AMT + ')'));
    if (m && !(m[1] in codes)) codes[m[1]] = { desc: m[2].trim(), amt: num(m[3]) };
  }
  return codes;
}
function lineAmt(lines, re) { const m = firstMatch(lines, re); return m ? num(m[1]) : null; }

function parseDaily(lines) {
  const d = firstMatch(lines, new RegExp('Formula:\\s*(' + DATE + ')'));
  const totals = lines.filter(l => /^Total Summary/.test(l.trim())).map(l => num((l.match(new RegExp(AMT)) || [])[0]));
  return {
    date: d && d[1], codes: parseCodeTable(lines), revenue: totals[0] ?? null, payment: totals[1] ?? null,
    balApply: lineAmt(lines, /TODAY BALANCE by Deposit Apply\s+(-?[\d,]+\.\d{2})/),
    balLedger: lineAmt(lines, /TODAY BALANCE by Deposit Ledger\s+(-?[\d,]+\.\d{2})/),
    diffLedger: lineAmt(lines, /DIFF by Deposit Ledger\s+(-?[\d,]+\.\d{2})/)
  };
}

function parseTrial(lines) {
  const d = firstMatch(lines, new RegExp('Formula:\\s*(' + DATE + ')'));
  return {
    date: d && d[1], codes: parseCodeTable(lines),
    revenue: lineAmt(lines, /Total Revenue\s*:\s*(-?[\d,]+\.\d{2})/),
    payment: lineAmt(lines, /Total Summary\s*:\s*(-?[\d,]+\.\d{2})/),
    diffLedger: lineAmt(lines, /DIFF by Deposit Ledger\s+(-?[\d,]+\.\d{2})/),
    balApply: lineAmt(lines, /TODAY BALANCE by Deposit Apply\s+(-?[\d,]+\.\d{2})/),
    balLedger: lineAmt(lines, /TODAY BALANCE by Deposit Ledger\s+(-?[\d,]+\.\d{2})/),
    nextDay: lineAmt(lines, /TOTAL OTHERS POST ON NEXT DAY\s+(-?[\d,]+\.\d{2})/)
  };
}

function parsePosting(lines) {
  const d = firstMatch(lines, new RegExp('Post Date:\\s*(' + DATE + ')'));
  const rows = []; let code = null, desc = '';
  for (const l of lines) {
    const c = l.match(/^\s*(\d{3,4})\s+([A-Za-z][A-Za-z .\-/]*?)\s{1,}/);
    if (c && !/^\s*\d{3,4}\s+FL/.test(l)) { code = c[1]; desc = c[2].trim(); }
    const m = l.match(new RegExp('\\s(' + ROOM + ')\\s+((?:FL|RR|CI)[\\w#-]+)\\s.*?\\s([RTVBCJDP]|CP|POS)\\s+(' + AMT + ')\\s+(\\d\\d)-(\\d\\d)-(\\d{4})\\s+(\\d{1,2}:\\d\\d)'));
    if (m && code) {
      const name = l.slice(0, l.indexOf(' ' + m[1] + ' ')).replace(/^\s*\d{3,4}\s+[A-Za-z][A-Za-z .\-/]*?\s{2}/, '').trim();
      rows.push({ code, desc, room: m[1], folio: m[2], status: m[3], amt: num(m[4]), date: `${m[5]}/${m[6]}/${m[7]}`, time: m[8], name });
    }
  }
  return { date: d && d[1], rows, grand: lineAmt(lines, /Grand Total\s+(-?[\d,]+\.\d{2})/) };
}

function parseInhouse(lines) {
  const d = firstMatch(lines, new RegExp('Info Date:\\s*(' + DATE + ')'));
  const rooms = [];
  for (const l of lines) {
    const m = l.match(new RegExp('^\\s*(' + ROOM + ')\\s+([A-Z]+)\\/[A-Z]+\\s.*?(' + DATE + ')\\s+(' + DATE + ')'));
    if (m) rooms.push({ room: m[1], type: m[2], arr: m[3], dep: m[4] });
  }
  const t = firstMatch(lines, /Total Room\s+(\d+).*?([\d,]+\.\d{2})\s*$/);
  return { date: d && d[1], rooms, totalRooms: t ? +t[1] : null, total: t ? num(t[2]) : null };
}

function parseMgmt(lines) {
  const d = firstMatch(lines, new RegExp('information:\\s*(' + DATE + ')'));
  const occ = firstMatch(lines, /OCC\. WITH COMP&HU\s+(\d+)\s+\d+\s+[\d.]+\s+[\d,.]+\s+([\d,]+\.\d{2})/);
  const vac = firstMatch(lines, /^VACANT\s+(\d+)/);
  const tot = firstMatch(lines, /^TOTAL ROOM\s+(\d+)/);
  return { date: d && d[1], occ: occ ? +occ[1] : null, occRev: occ ? num(occ[2]) : null, vacant: vac ? +vac[1] : null, totalRooms: tot ? +tot[1] : null };
}

function parseDeparture(lines) {
  const d = firstMatch(lines, new RegExp('Dep\\. Date\\s*:\\s*(' + DATE + ')'));
  const rooms = [];
  for (const l of lines) { const m = l.match(new RegExp('^\\s*(' + ROOM + ')\\s+\\d+\\s+\\d+\\s+\\d+\\s+\\d+\\s')); if (m) rooms.push(m[1]); }
  const t = firstMatch(lines, /Total Room\s*:\s*(\d+)/);
  return { date: d && d[1], rooms, total: t ? +t[1] : null };
}

function parseArrival(lines) {
  const d = firstMatch(lines, new RegExp('Arr\\. Date\\s*:\\s*(' + DATE + ')'));
  const rows = [];
  for (const l of lines) {
    const m = l.match(new RegExp('^\\s*(?:(' + ROOM + ')\\s+)?(RR\\d+)\\s+(' + DATE + ')\\s+(?:(\\d{1,2}:\\d\\d)\\s+)?(' + DATE + ')\\s+([A-Z]{3,6})\\s'));
    if (m) rows.push({ room: m[1] || null, rr: m[2], time: m[4] || null, type: m[6] });
  }
  return { date: d && d[1], rows };
}

function parseMaid(lines) {
  const d = firstMatch(lines, new RegExp('Make Up Room Date\\s*:\\s*(' + DATE + ')'));
  const rows = [];
  for (const l of lines) {
    const m = l.match(new RegExp('^\\s*(\\d{1,2}:\\d\\d)\\s+(' + ROOM + ')\\s+([AVO][DC])\\s+([AVO][DC])\\s+(' + DATE + ')(.*)$'));
    if (m) rows.push({ time: m[1], room: m[2], from: m[3], to: m[4], inspected: /\S+\s+\S+.*\S/.test(m[6]) && (m[6].trim().split(/\s+/).length >= 3) });
  }
  return { date: d && d[1], rows };
}

const OTA = /Traveloka|Agoda|Booking\.com|Trip\.com|Ctrip|Expedia|Hotels\.com|Airbnb|AGODA BED/i;
function parseCity(lines) {
  const d = firstMatch(lines, new RegExp('Formula\\s*:\\s*(' + DATE + ')'));
  const rows = [];
  lines.forEach((l, i) => {
    const m = l.match(new RegExp('^\\s*(' + ROOM + ')\\s+(FL\\d+)\\s+(\\d{3,4})\\s+City Ledger\\s+(.*?)\\s+(' + AMT + ')\\s+(' + AMT + ')'));
    if (m) { const ctx = m[4] + ' ' + (lines[i + 1] || ''); const a = ctx.match(OTA); rows.push({ room: m[1], folio: m[2], amt: num(m[6]), agent: a ? a[0] : '', ota: !!a, text: m[4] }); }
  });
  return { date: d && d[1], rows, grand: lineAmt(lines, /Grand Total\s+(-?[\d,]+\.\d{2})/) };
}
function parseTransfer(lines) {
  const d = firstMatch(lines, new RegExp('From Date\\s*:\\s*(' + DATE + ')'));
  const rows = [];
  for (const l of lines) {
    const m = l.match(new RegExp('^\\s*(RMT\\d+)\\s+(' + DATE + ')\\s+(' + ROOM + ')\\s+([A-Z]+)\\s+(.*?)\\s+(' + AMT + ')\\s+(' + DATE + ')\\s+(' + DATE + ')\\s+(' + ROOM + ')\\s+([A-Z]+)\\s+(' + AMT + ')\\s*(.*)$'));
    if (m) rows.push({ doc: m[1], date: m[2], from: m[3], fromType: m[4], name: m[5].trim(), fromRate: num(m[6]), arr: m[7], dep: m[8], to: m[9], toType: m[10], toRate: num(m[11]), approved: m[12].trim().length > 0 });
  }
  const t = firstMatch(lines, /Total Transfer\s*:\s*(\d+)/);
  return { date: d && d[1], rows, total: t ? +t[1] : null };
}
function parseFolio(lines) {
  const bal = {};
  for (const l of lines) { const m = l.match(new RegExp('Balance for Room:\\s*(' + ROOM + ')\\s+(' + AMT + ')')); if (m) bal[m[1]] = num(m[2]); }
  return { balances: bal };
}

const PARSERS = { cashier: parseCashier, daily: parseDaily, trial: parseTrial, posting: parsePosting, inhouse: parseInhouse,
  mgmt: parseMgmt, departure: parseDeparture, arrival: parseArrival, maid: parseMaid, folio: parseFolio, forecast: () => ({}), cityledger: parseCity,
  transfer: parseTransfer };
function parseReport(lines) { const type = detectType(lines); return type ? { type, ...PARSERS[type](lines) } : null; }
if (typeof module !== 'undefined') module.exports = { parseReport, num };
