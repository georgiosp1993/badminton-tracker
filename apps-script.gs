/**
 * Badminton Club Tracker — Google Sheets Cloud Sync + Zero-Tap Muse API
 * Syncs DIRECTLY into Sheet1 (preserving all existing formulas & pre-27/11/26 history)
 * AND maintains Tracker Balances / Tracker Weekly Sheet companion tabs.
 *
 * How to update your existing Apps Script without changing your /exec URL:
 *   Save -> Deploy -> Manage deployments -> Edit (pencil) -> Version: New version -> Deploy
 *
 * Zero-tap Muse API endpoints (HTTP GET):
 *   - ?action=balances
 *   - ?action=log_session&date=YYYY-MM-DD&courts=2&cpc=10&spots=bron:1,sara:2,cath:3&payer=sara
 *   - ?action=log_payment&date=YYYY-MM-DD&pay_player=bron&pay_amount=9.50&pay_note=Bank+transfer
 */

const MAIN_SHEET_NAME = 'Sheet1';
const DATA_TAB = '_TrackerData';
const BALANCES_TAB = 'Tracker Balances';
const WEEKLY_TAB = 'Tracker Weekly Sheet';
const CHUNK_SIZE = 40000;
const OPENING_DATE = '2026-11-27';
const RECONCILE_MARKER = 'Synced 27/11/26';

// Target Sheet1 Balance (Col D) as of 27/11/26 (negative = owes, positive = in credit)
const OPENING_SHEET1_BALANCES = {
  bron: -10.30,
  carolyn: 22.82,
  cath: -12.30,
  eileen: 0.00,
  helen: 0.00,
  ingrid: 0.00,
  karen: -2.50,
  liz: -4.47,
  martin: -2.50,
  sara: 8.88,
  shauna: 0.37
};

const DEFAULT_STATE = {
  players: [
    { id: 'bron', name: 'Bron' },
    { id: 'carolyn', name: 'Carolyn' },
    { id: 'cath', name: 'Cath' },
    { id: 'eileen', name: 'Eileen' },
    { id: 'ingrid', name: 'Ingrid' },
    { id: 'karen', name: 'Karen' },
    { id: 'liz', name: 'Liz' },
    { id: 'martin', name: 'Martin' },
    { id: 'sara', name: 'Sara' },
    { id: 'shauna', name: 'Shauna' }
  ],
  sessions: [
    {
      id: 'historical_summary',
      date: OPENING_DATE,
      label: 'Opening (27 Nov)',
      courts: 1,
      costPerCourt: 10,
      totalCost: 32.07,
      customCharges: {
        bron: 10.30, carolyn: 0.00, cath: 12.30, eileen: 0.00,
        ingrid: 0.00, karen: 2.50, liz: 4.47, martin: 2.50,
        sara: 0.00, shauna: 0.00
      },
      attendance: {
        bron: 0, carolyn: 0, cath: 0, eileen: 0,
        ingrid: 0, karen: 0, liz: 0, martin: 0,
        sara: 0, shauna: 0
      }
    }
  ],
  payments: [
    { id: 'open_carolyn', date: 'Opening', playerId: 'carolyn', amount: 22.82, note: 'Opening credit (27 Nov)' },
    { id: 'open_sara', date: 'Opening', playerId: 'sara', amount: 8.88, note: 'Opening balance (27 Nov)' },
    { id: 'open_shauna', date: 'Opening', playerId: 'shauna', amount: 0.37, note: 'Opening credit (27 Nov)' }
  ]
};

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function cloneDefaultState() {
  return JSON.parse(JSON.stringify(DEFAULT_STATE));
}

function todayISO() {
  const d = new Date();
  const pad = n => String(n).padStart(2, '0');
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
}

function round2(n) {
  return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
}

function fmtGBP(n) {
  const val = round2(n || 0);
  const abs = Math.abs(val).toFixed(2);
  return val < 0 ? '-£' + abs : '£' + abs;
}

function makeId(prefix) {
  return prefix + '_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
}

function slugifyName(name) {
  return String(name).trim().toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '') || makeId('p');
}

function findOrCreatePlayer(state, rawName) {
  const clean = String(rawName || '').trim();
  if (!clean) return null;
  const q = clean.toLowerCase();
  const existing = state.players.find(p => p.id.toLowerCase() === q || p.name.toLowerCase() === q)
    || state.players.find(p => p.name.toLowerCase().indexOf(q) === 0);
  if (existing) return existing;

  const displayName = clean.charAt(0).toUpperCase() + clean.slice(1);
  let id = slugifyName(clean);
  if (state.players.some(p => p.id === id)) {
    id = id + '_' + Date.now().toString(36).slice(-3);
  }
  const player = { id: id, name: displayName };
  state.players.push(player);
  state.players.sort((a, b) => a.name.localeCompare(b.name));
  return player;
}

function getOrCreateSheet(ss, name, hideSheet) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (hideSheet) sheet.hideSheet();
  }
  return sheet;
}

function readStoredState(ss) {
  const sheet = ss.getSheetByName(DATA_TAB);
  if (!sheet) return null;
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;
  const values = sheet.getRange(1, 1, lastRow, 1).getValues();
  const raw = values.map(r => r[0] || '').join('');
  return raw ? JSON.parse(raw) : null;
}

function writeStoredState(ss, state) {
  const sheet = getOrCreateSheet(ss, DATA_TAB, true);
  const raw = JSON.stringify(state);
  const rows = [];
  for (let i = 0; i < raw.length; i += CHUNK_SIZE) {
    rows.push([raw.slice(i, i + CHUNK_SIZE)]);
  }
  sheet.clearContents();
  if (rows.length > 0) {
    sheet.getRange(1, 1, rows.length, 1).setValues(rows);
  }
  sheet.getRange(1, 2).setValue('Last synced: ' + new Date().toISOString());
}

function getSessionTotalSpots(s) {
  const att = s.attendance || {};
  return Object.keys(att).reduce((sum, k) => sum + (Number(att[k]) || 0), 0);
}

function getSessionTotalCost(s) {
  if (typeof s.totalCost === 'number' && !isNaN(s.totalCost)) return s.totalCost;
  return round2((Number(s.courts) || 0) * (Number(s.costPerCourt) || 0));
}

function getPlayerCharge(s, playerId) {
  if (s.customCharges && typeof s.customCharges[playerId] === 'number') {
    return s.customCharges[playerId];
  }
  const spots = Number((s.attendance || {})[playerId]) || 0;
  if (spots <= 0) return 0;
  const totalSpots = getSessionTotalSpots(s);
  return totalSpots > 0 ? (getSessionTotalCost(s) / totalSpots) * spots : 0;
}

function computeBalances(state) {
  const players = state.players || [];
  const sessions = state.sessions || [];
  const payments = state.payments || [];
  return players.map(p => {
    let spots = 0;
    let charged = 0;
    let paid = 0;
    sessions.forEach(s => {
      spots += Number((s.attendance || {})[p.id]) || 0;
      charged += getPlayerCharge(s, p.id);
    });
    payments.forEach(pay => {
      if (pay.playerId === p.id) paid += Number(pay.amount) || 0;
    });
    charged = round2(charged);
    paid = round2(paid);
    const balance = round2(charged - paid);
    const status = balance > 0.005 ? 'Owes' : (balance < -0.005 ? 'In Credit' : 'Settled');
    return { id: p.id, name: p.name, spots: spots, charged: charged, paid: paid, balance: balance, status: status };
  });
}

function formatBalancesSummary(balances) {
  const debtors = balances.filter(b => b.balance > 0.005).sort((a, b) => b.balance - a.balance);
  const creditors = balances.filter(b => b.balance < -0.005).sort((a, b) => a.balance - b.balance);
  const lines = ['🏸 Badminton Club Balances:'];
  if (debtors.length === 0) {
    lines.push('✅ Everyone is settled!');
  } else {
    debtors.forEach(b => lines.push('• ' + b.name + ': ' + fmtGBP(b.balance)));
    const total = round2(debtors.reduce((sum, b) => sum + b.balance, 0));
    lines.push('Total owed: ' + fmtGBP(total));
  }
  creditors.forEach(c => lines.push('In credit (' + c.name + '): ' + fmtGBP(Math.abs(c.balance))));
  return lines.join('\n');
}

// =========================================================================
// SHEET1 DIRECT SYNC (Reconciles 27/11/26 + writes post-27/11/26 weeks/payments)
// =========================================================================
function cellValueToISO(val, tz) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(val, tz || 'Europe/London', 'yyyy-MM-dd');
    }
    const pad = n => String(n).padStart(2, '0');
    return val.getFullYear() + '-' + pad(val.getMonth() + 1) + '-' + pad(val.getDate());
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (dmy) {
    let y = dmy[3];
    if (y.length === 2) y = '20' + y;
    return y + '-' + dmy[2].padStart(2, '0') + '-' + dmy[1].padStart(2, '0');
  }
  return null;
}

function getMainSheet(ss) {
  const byName = ss.getSheetByName(MAIN_SHEET_NAME);
  if (byName) return byName;
  const sheets = ss.getSheets ? ss.getSheets() : [];
  for (let i = 0; i < sheets.length; i++) {
    const n = sheets[i].getName();
    if (n !== DATA_TAB && n !== BALANCES_TAB && n !== WEEKLY_TAB) return sheets[i];
  }
  return null;
}

function parseSheet1Structure(sheet, tz) {
  const lastCol = Math.max(sheet.getLastColumn(), 5);
  const lastRow = Math.max(sheet.getLastRow(), 36);
  const colA = sheet.getRange(1, 1, lastRow, 1).getValues().map(r => String(r[0] || '').trim());
  const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  // Find Payment tracking header row (Row 25 in Sheet1)
  let payHeaderRow = -1;
  for (let r = 0; r < colA.length; r++) {
    if (colA[r].toLowerCase().indexOf('payment') !== -1) {
      payHeaderRow = r + 1;
      break;
    }
  }
  if (payHeaderRow === -1) payHeaderRow = 25;

  // Map player ids to Attendance rows (rows 10..payHeaderRow-1) & Payment rows (payHeaderRow+1..lastRow)
  const attRows = {};
  const payRows = {};
  for (let r = 10; r < payHeaderRow; r++) {
    const name = colA[r - 1];
    if (name) attRows[slugifyName(name)] = r;
  }
  for (let r = payHeaderRow + 1; r <= lastRow; r++) {
    const name = colA[r - 1];
    if (name) payRows[slugifyName(name)] = r;
  }

  // Map YYYY-MM-DD -> 1-based column index from Row 1 (starting at Col E = 5)
  const dateCols = {};
  const orderedDateCols = [];
  for (let c = 5; c <= lastCol; c++) {
    const iso = cellValueToISO(row1[c - 1], tz);
    if (iso) {
      dateCols[iso] = c;
      orderedDateCols.push({ date: iso, col: c });
    }
  }
  orderedDateCols.sort((a, b) => a.date.localeCompare(b.date));

  return { attRows: attRows, payRows: payRows, dateCols: dateCols, orderedDateCols: orderedDateCols, lastCol: lastCol };
}

function findDateColForEntry(info, isoDate, allowNearestFallback) {
  if (info.dateCols[isoDate]) return info.dateCols[isoDate];
  if (!allowNearestFallback) return null;
  // Find latest existing date column <= isoDate and > OPENING_DATE
  let best = null;
  for (let i = 0; i < info.orderedDateCols.length; i++) {
    const item = info.orderedDateCols[i];
    if (item.date > OPENING_DATE && item.date <= isoDate) best = item.col;
  }
  if (best) return best;
  // Otherwise first date column > OPENING_DATE
  for (let i = 0; i < info.orderedDateCols.length; i++) {
    if (info.orderedDateCols[i].date > OPENING_DATE) return info.orderedDateCols[i].col;
  }
  return null;
}

function syncToSheet1(ss, state) {
  const sheet = getMainSheet(ss);
  if (!sheet) return;
  const tz = ss.getSpreadsheetTimeZone ? ss.getSpreadsheetTimeZone() : 'Europe/London';
  const info = parseSheet1Structure(sheet, tz);
  if (info.orderedDateCols.length === 0) return;

  // 1. Clear all future tracker-managed columns (> OPENING_DATE) so edits & deletions stay exact
  const futureCols = info.orderedDateCols.filter(x => x.date > OPENING_DATE);
  const attRowNums = Object.keys(info.attRows).map(k => info.attRows[k]);
  const payRowNums = Object.keys(info.payRows).map(k => info.payRows[k]);

  futureCols.forEach(item => {
    sheet.getRange(3, item.col).clearContent();
    sheet.getRange(4, item.col).clearContent();
    attRowNums.forEach(r => sheet.getRange(r, item.col).clearContent());
    payRowNums.forEach(r => sheet.getRange(r, item.col).clearContent());
  });

  // 2. One-time reconciliation in OPENING_DATE (27/11/26) column so Sheet1 Col D matches 27/11/26 balances
  const recCol = info.dateCols[OPENING_DATE];
  if (recCol) {
    const marker = String(sheet.getRange(8, recCol).getValue() || '').trim();
    if (marker !== RECONCILE_MARKER) {
      // Clear any previous reconciliation attempts in that column's payment cells, flush, read Col D
      payRowNums.forEach(r => sheet.getRange(r, recCol).clearContent());
      if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.flush) SpreadsheetApp.flush();

      Object.keys(OPENING_SHEET1_BALANCES).forEach(pid => {
        const aRow = info.attRows[pid];
        const pRow = info.payRows[pid];
        if (!aRow || !pRow) return;
        const currentBal = Number(sheet.getRange(aRow, 4).getValue()) || 0;
        const targetBal = OPENING_SHEET1_BALANCES[pid];
        const adj = round2(targetBal - currentBal);
        if (Math.abs(adj) >= 0.01) {
          sheet.getRange(pRow, recCol).setValue(adj);
        }
      });
      sheet.getRange(8, recCol).setValue(RECONCILE_MARKER);
    }
  }

  // 3. Write all sessions after OPENING_DATE directly into Sheet1
  const sessions = (state.sessions || []).filter(s => s.id !== 'historical_summary' && s.date && s.date > OPENING_DATE);
  sessions.forEach(s => {
    const col = findDateColForEntry(info, s.date, true);
    if (!col) return;
    sheet.getRange(3, col).setValue(Number(s.courts) || 1);
    sheet.getRange(4, col).setValue(Number(s.costPerCourt) || 10);
    const att = s.attendance || {};
    Object.keys(att).forEach(pid => {
      const spots = Number(att[pid]) || 0;
      const r = info.attRows[pid];
      if (r && spots > 0) {
        sheet.getRange(r, col).setValue(spots);
      }
    });
  });

  // 4. Write all payments after OPENING_DATE directly into Sheet1 Payment tracking rows
  const payTotals = {}; // key: "col:pid" -> sum
  (state.payments || []).forEach(pay => {
    if (!pay.date || pay.date === 'Opening' || pay.date === 'Imported' || pay.date <= OPENING_DATE) return;
    const col = findDateColForEntry(info, pay.date, true);
    if (!col) return;
    const key = col + ':' + pay.playerId;
    payTotals[key] = round2((payTotals[key] || 0) + (Number(pay.amount) || 0));
  });

  Object.keys(payTotals).forEach(key => {
    const parts = key.split(':');
    const col = Number(parts[0]);
    const pid = parts[1];
    const r = info.payRows[pid];
    const amt = payTotals[key];
    if (r && Math.abs(amt) >= 0.01) {
      sheet.getRange(r, col).setValue(amt);
    }
  });
}

function updateReadableTabs(ss, state) {
  // Always sync directly into Sheet1 first
  syncToSheet1(ss, state);

  const players = state.players || [];
  const sessions = state.sessions || [];
  const payments = state.payments || [];
  const balances = computeBalances(state);

  // Companion Tab 1: Tracker Balances
  const balSheet = getOrCreateSheet(ss, BALANCES_TAB, false);
  const balRows = [['Player', 'Total Spots', 'Total Charged (£)', 'Total Paid (£)', 'Balance (£)', 'Status']];
  balances.forEach(b => {
    balRows.push([b.name, b.spots, b.charged, b.paid, b.balance, b.status]);
  });
  balSheet.clearContents();
  balSheet.getRange(1, 1, balRows.length, 6).setValues(balRows);
  balSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  if (balRows.length > 1) balSheet.getRange(2, 3, balRows.length - 1, 3).setNumberFormat('£#,##0.00');

  // Companion Tab 2: Tracker Weekly Sheet
  const wkSheet = getOrCreateSheet(ss, WEEKLY_TAB, false);
  const summary = sessions.find(s => s.id === 'historical_summary');
  const orderedSessions = (summary ? [summary] : []).concat(
    sessions.filter(s => s.id !== 'historical_summary').sort((a, b) => (a.date || '').localeCompare(b.date || ''))
  );
  const header = ['Player']
    .concat(orderedSessions.map(s => s.id === 'historical_summary' ? (s.label || 'Opening (27 Nov)') : s.date))
    .concat(['Total']);
  const costRow = ['Court Cost (£)']
    .concat(orderedSessions.map(s => getSessionTotalCost(s)))
    .concat([round2(orderedSessions.reduce((acc, s) => acc + getSessionTotalCost(s), 0))]);
  const wkRows = [header, costRow, ['ATTENDANCE (SPOTS)'].concat(new Array(header.length - 1).fill(''))];

  players.forEach(p => {
    let totalSpots = 0;
    const row = [p.name];
    orderedSessions.forEach(s => {
      const sp = Number((s.attendance || {})[p.id]) || 0;
      totalSpots += sp;
      row.push(sp > 0 ? sp : '');
    });
    row.push(totalSpots);
    wkRows.push(row);
  });

  wkRows.push(new Array(header.length).fill(''));
  wkRows.push(['PAYMENTS RECEIVED (£)'].concat(new Array(header.length - 1).fill('')));

  players.forEach(p => {
    let totalPaid = 0;
    const row = [p.name];
    orderedSessions.forEach(s => {
      const sum = round2(payments.filter(pay => {
        if (pay.playerId !== p.id) return false;
        if (s.id === 'historical_summary') return pay.sessionId === s.id || pay.date === 'Imported' || pay.date === 'Opening';
        return pay.sessionId ? pay.sessionId === s.id : pay.date === s.date;
      }).reduce((acc, pay) => acc + (Number(pay.amount) || 0), 0));
      row.push(sum !== 0 ? sum : '');
    });
    payments.forEach(pay => { if (pay.playerId === p.id) totalPaid += Number(pay.amount) || 0; });
    row.push(round2(totalPaid));
    wkRows.push(row);
  });

  wkSheet.clearContents();
  wkSheet.getRange(1, 1, wkRows.length, header.length).setValues(wkRows);
  wkSheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
}

function handleLogSession(ss, p) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const state = readStoredState(ss) || cloneDefaultState();
    const date = p.date && /^\d{4}-\d{2}-\d{2}$/.test(p.date) ? p.date : todayISO();
    const courts = Math.max(1, parseFloat(p.courts) || 1);
    const cpc = Math.max(0, parseFloat(p.cpc) || 10);
    const totalCost = round2(courts * cpc);
    const rawSpots = String(p.spots || '').trim();

    if (!rawSpots) {
      return jsonResponse({ ok: false, error: 'Missing spots parameter (e.g. spots=bron:1,sara:2)' });
    }

    const attendance = {};
    const readableAttendance = [];
    let totalSpots = 0;

    rawSpots.split(',').forEach(token => {
      const item = token.trim();
      if (!item) return;
      let rawPlayer = item;
      let count = 1;
      if (item.indexOf(':') !== -1) {
        const parts = item.split(':');
        rawPlayer = parts[0].trim();
        count = Math.max(1, parseFloat(parts[1]) || 1);
      } else {
        const m = item.match(/^(.+?)\s*(?:x|\*)\s*(\d+)$/i);
        if (m) {
          rawPlayer = m[1].trim();
          count = Math.max(1, parseInt(m[2], 10) || 1);
        }
      }
      const player = findOrCreatePlayer(state, rawPlayer);
      if (player) {
        attendance[player.id] = (attendance[player.id] || 0) + count;
        totalSpots += count;
        readableAttendance.push(player.name + (count > 1 ? ' x' + count : ''));
      }
    });

    if (totalSpots <= 0) {
      return jsonResponse({ ok: false, error: 'No valid players found in spots parameter' });
    }

    const payer = p.payer ? findOrCreatePlayer(state, p.payer) : null;
    const sessionId = makeId('wk');

    state.sessions.push({
      id: sessionId,
      date: date,
      courts: courts,
      costPerCourt: cpc,
      totalCost: totalCost,
      payerId: payer ? payer.id : null,
      attendance: attendance
    });

    if (payer && totalCost > 0) {
      state.payments.push({
        id: makeId('court'),
        date: date,
        playerId: payer.id,
        amount: totalCost,
        note: 'Court booking (' + courts + ' court' + (courts === 1 ? '' : 's') + ')',
        sessionId: sessionId
      });
    }

    if (p.paid) {
      String(p.paid).split(',').forEach(token => {
        const parts = token.split(':');
        if (parts.length < 2) return;
        const pl = findOrCreatePlayer(state, parts[0].trim());
        const amt = round2(parseFloat(String(parts[1]).replace(/£/g, '')));
        if (pl && !isNaN(amt) && amt !== 0) {
          state.payments.push({
            id: makeId('pay'),
            date: date,
            playerId: pl.id,
            amount: amt,
            note: 'Debt cleared',
            sessionId: sessionId
          });
        }
      });
    }

    writeStoredState(ss, state);
    updateReadableTabs(ss, state);
    const balances = computeBalances(state);

    return jsonResponse({
      ok: true,
      logged: {
        date: date,
        courts: courts,
        costPerCourt: cpc,
        totalCost: totalCost,
        totalSpots: totalSpots,
        costPerSpot: round2(totalCost / totalSpots),
        payer: payer ? payer.name : null,
        attendance: readableAttendance
      },
      balances: balances,
      summary: formatBalancesSummary(balances)
    });
  } finally {
    lock.releaseLock();
  }
}

function handleLogPayment(ss, p) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const state = readStoredState(ss) || cloneDefaultState();
    const date = p.date && /^\d{4}-\d{2}-\d{2}$/.test(p.date) ? p.date : todayISO();
    const rawPlayer = String(p.pay_player || '').trim();
    const amount = round2(parseFloat(String(p.pay_amount || '').replace(/£/g, '').trim()));
    const note = String(p.pay_note || '').trim() || 'Payment received';

    if (!rawPlayer || isNaN(amount) || amount === 0) {
      return jsonResponse({ ok: false, error: 'Missing valid pay_player or pay_amount' });
    }

    const player = findOrCreatePlayer(state, rawPlayer);
    state.payments.push({
      id: makeId('pay'),
      date: date,
      playerId: player.id,
      amount: amount,
      note: note
    });

    writeStoredState(ss, state);
    updateReadableTabs(ss, state);
    const balances = computeBalances(state);
    const playerBal = balances.find(b => b.id === player.id);

    return jsonResponse({
      ok: true,
      logged: {
        date: date,
        player: player.name,
        amount: amount,
        note: note,
        newBalance: playerBal ? playerBal.balance : 0
      },
      balances: balances,
      summary: formatBalancesSummary(balances)
    });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const p = (e && e.parameter) || {};
    const action = String(p.action || '').toLowerCase();

    if (action === 'log_session' || (!action && p.spots)) {
      return handleLogSession(ss, p);
    }
    if (action === 'log_payment' || (!action && p.pay_player && p.pay_amount)) {
      return handleLogPayment(ss, p);
    }
    if (action === 'balances') {
      const state = readStoredState(ss) || cloneDefaultState();
      const balances = computeBalances(state);
      return jsonResponse({ ok: true, balances: balances, summary: formatBalancesSummary(balances) });
    }

    const state = readStoredState(ss);
    return state ? jsonResponse({ ok: true, state: state }) : jsonResponse({ ok: true, empty: true });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!body.state || !Array.isArray(body.state.players)) {
      return jsonResponse({ ok: false, error: 'Missing valid state payload' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    writeStoredState(ss, body.state);
    updateReadableTabs(ss, body.state);
    return jsonResponse({ ok: true, updatedAt: new Date().toISOString() });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
