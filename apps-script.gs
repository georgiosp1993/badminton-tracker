/**
 * Badminton Club Tracker — Google Sheets Cloud Sync + Zero-Tap Muse API
 *
 * Attach to your EXISTING Google Sheet (Extensions -> Apps Script).
 * Updating an existing deployment without changing your /exec URL:
 *   Save -> Deploy -> Manage deployments -> Edit (pencil) -> Version: New version -> Deploy
 *
 * Never touches your existing tabs. Manages 3 dedicated tabs:
 *   - _TrackerData          (hidden JSON store synced with the web app)
 *   - Tracker Balances      (auto-updated live balances summary)
 *   - Tracker Weekly Sheet  (auto-updated attendance & payments matrix)
 *
 * Zero-tap Muse API endpoints (HTTP GET):
 *   - ?action=balances
 *   - ?action=log_session&date=YYYY-MM-DD&courts=2&cpc=10&spots=bron:1,sara:2,cath:3&payer=sara
 *   - ?action=log_payment&date=YYYY-MM-DD&pay_player=bron&pay_amount=9.50&pay_note=Bank+transfer
 */

const DATA_TAB = '_TrackerData';
const BALANCES_TAB = 'Tracker Balances';
const WEEKLY_TAB = 'Tracker Weekly Sheet';
const CHUNK_SIZE = 40000;

const DEFAULT_STATE = {
  players: [
    { id: 'bron', name: 'Bron' },
    { id: 'carolyn', name: 'Carolyn' },
    { id: 'cath', name: 'Cath' },
    { id: 'eileen', name: 'Eileen' },
    { id: 'helen', name: 'Helen' },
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
      date: '2026-10-12',
      label: 'Previous 66 Weeks',
      courts: 1,
      costPerCourt: 10,
      totalCost: 777.50,
      customCharges: {
        bron: 88.38, carolyn: 148.71, cath: 102.48, eileen: 35.67,
        helen: 0.00, ingrid: 59.81, karen: 74.29, liz: 29.91,
        martin: 25.33, sara: 106.21, shauna: 106.71
      },
      attendance: {
        bron: 36, carolyn: 62, cath: 42, eileen: 15,
        helen: 0, ingrid: 25, karen: 31, liz: 12,
        martin: 10, sara: 44, shauna: 45
      }
    }
  ],
  payments: [
    { id: 'init_bron', date: 'Imported', playerId: 'bron', amount: 78.88, note: 'Sheet Total Paid' },
    { id: 'init_carolyn', date: 'Imported', playerId: 'carolyn', amount: 145.36, note: 'Sheet Total Paid' },
    { id: 'init_cath', date: 'Imported', playerId: 'cath', amount: 86.03, note: 'Sheet Total Paid' },
    { id: 'init_eileen', date: 'Imported', playerId: 'eileen', amount: 28.67, note: 'Sheet Total Paid' },
    { id: 'init_helen', date: 'Imported', playerId: 'helen', amount: -2.67, note: 'Sheet Opening Balance' },
    { id: 'init_ingrid', date: 'Imported', playerId: 'ingrid', amount: 59.81, note: 'Sheet Total Paid' },
    { id: 'init_karen', date: 'Imported', playerId: 'karen', amount: 71.79, note: 'Sheet Total Paid' },
    { id: 'init_liz', date: 'Imported', playerId: 'liz', amount: 19.91, note: 'Sheet Total Paid' },
    { id: 'init_martin', date: 'Imported', playerId: 'martin', amount: 20.33, note: 'Sheet Total Paid' },
    { id: 'init_sara', date: 'Imported', playerId: 'sara', amount: 530.00, note: 'Sheet Total Paid (Court Bookings)' },
    { id: 'init_shauna', date: 'Imported', playerId: 'shauna', amount: 97.71, note: 'Sheet Total Paid' }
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

function updateReadableTabs(ss, state) {
  const players = state.players || [];
  const sessions = state.sessions || [];
  const payments = state.payments || [];
  const balances = computeBalances(state);

  // 1. Tracker Balances tab
  const balSheet = getOrCreateSheet(ss, BALANCES_TAB, false);
  const balRows = [['Player', 'Total Spots', 'Total Charged (£)', 'Total Paid (£)', 'Balance (£)', 'Status']];
  balances.forEach(b => {
    balRows.push([b.name, b.spots, b.charged, b.paid, b.balance, b.status]);
  });
  balSheet.clearContents();
  balSheet.getRange(1, 1, balRows.length, 6).setValues(balRows);
  balSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  if (balRows.length > 1) balSheet.getRange(2, 3, balRows.length - 1, 3).setNumberFormat('£#,##0.00');

  // 2. Tracker Weekly Sheet tab
  const wkSheet = getOrCreateSheet(ss, WEEKLY_TAB, false);
  const summary = sessions.find(s => s.id === 'historical_summary');
  const orderedSessions = (summary ? [summary] : []).concat(
    sessions.filter(s => s.id !== 'historical_summary').sort((a, b) => (a.date || '').localeCompare(b.date || ''))
  );
  const header = ['Player']
    .concat(orderedSessions.map(s => s.id === 'historical_summary' ? (s.label || 'Previous 66 Weeks') : s.date))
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
