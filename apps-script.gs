/**
 * Badminton Club Tracker — Google Sheets Cloud Sync Backend
 *
 * Attach this script directly to your EXISTING Google Sheet:
 *   Extensions -> Apps Script -> paste this file -> Deploy -> New deployment -> Web app
 *     - Execute as: Me
 *     - Who has access: Anyone
 *
 * It NEVER touches your existing tabs or formulas. It manages 3 dedicated tabs:
 *   - _TrackerData          (hidden JSON store for the web app)
 *   - Tracker Balances      (auto-updated live balances summary)
 *   - Tracker Weekly Sheet  (auto-updated attendance & payments matrix)
 */

const DATA_TAB = '_TrackerData';
const BALANCES_TAB = 'Tracker Balances';
const WEEKLY_TAB = 'Tracker Weekly Sheet';
const CHUNK_SIZE = 40000;

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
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
  if (!raw) return null;
  return JSON.parse(raw);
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

function round2(n) {
  return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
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
  if (totalSpots <= 0) return 0;
  return (getSessionTotalCost(s) / totalSpots) * spots;
}

function updateReadableTabs(ss, state) {
  const players = state.players || [];
  const sessions = state.sessions || [];
  const payments = state.payments || [];

  // 1. Tracker Balances tab
  const balSheet = getOrCreateSheet(ss, BALANCES_TAB, false);
  const balRows = [['Player', 'Total Spots', 'Total Charged (£)', 'Total Paid (£)', 'Balance (£)', 'Status']];

  players.forEach(p => {
    let spots = 0;
    let charged = 0;
    sessions.forEach(s => {
      spots += Number((s.attendance || {})[p.id]) || 0;
      charged += getPlayerCharge(s, p.id);
    });
    let paid = 0;
    payments.forEach(pay => {
      if (pay.playerId === p.id) paid += Number(pay.amount) || 0;
    });
    charged = round2(charged);
    paid = round2(paid);
    const balance = round2(charged - paid);
    const status = balance > 0.005 ? 'Owes' : (balance < -0.005 ? 'In Credit' : 'Settled');
    balRows.push([p.name, spots, charged, paid, balance, status]);
  });

  balSheet.clearContents();
  balSheet.getRange(1, 1, balRows.length, balRows[0].length).setValues(balRows);
  balSheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  if (balRows.length > 1) {
    balSheet.getRange(2, 3, balRows.length - 1, 3).setNumberFormat('£#,##0.00');
  }

  // 2. Tracker Weekly Sheet tab
  const wkSheet = getOrCreateSheet(ss, WEEKLY_TAB, false);
  const summary = sessions.find(s => s.id === 'historical_summary');
  const orderedSessions = [
    ...(summary ? [summary] : []),
    ...sessions.filter(s => s.id !== 'historical_summary').sort((a, b) => (a.date || '').localeCompare(b.date || ''))
  ];

  const header = ['Player'].concat(
    orderedSessions.map(s => s.id === 'historical_summary' ? (s.label || 'Previous 66 Weeks') : s.date)
  ).concat(['Total']);

  const costRow = ['Court Cost (£)'].concat(
    orderedSessions.map(s => getSessionTotalCost(s))
  ).concat([round2(orderedSessions.reduce((acc, s) => acc + getSessionTotalCost(s), 0))]);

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
        if (s.id === 'historical_summary') {
          return pay.sessionId === s.id || pay.date === 'Imported' || pay.date === 'Opening';
        }
        return pay.sessionId ? pay.sessionId === s.id : pay.date === s.date;
      }).reduce((acc, pay) => acc + (Number(pay.amount) || 0), 0));
      row.push(sum !== 0 ? sum : '');
    });
    payments.forEach(pay => {
      if (pay.playerId === p.id) totalPaid += Number(pay.amount) || 0;
    });
    row.push(round2(totalPaid));
    wkRows.push(row);
  });

  wkSheet.clearContents();
  wkSheet.getRange(1, 1, wkRows.length, header.length).setValues(wkRows);
  wkSheet.getRange(1, 1, 1, header.length).setFontWeight('bold');
}

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const state = readStoredState(ss);
    if (!state) {
      return jsonResponse({ ok: true, empty: true });
    }
    return jsonResponse({ ok: true, state: state });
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
