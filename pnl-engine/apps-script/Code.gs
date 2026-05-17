/**
 * TRAQ PnL Engine — Google Sheets Proxy
 *
 * Reads the P&L Data sheet and returns the same JSON the dashboard expects.
 *
 *   GET ?action=ping            → health check
 *   GET ?action=peek            → first 6 rows raw (for layout verification)
 *   GET ?action=fetch           → full P&L payload (default)
 *
 * Setup:
 *   1. Confirm CONFIG.sheetId / CONFIG.gid / CONFIG.period below.
 *   2. From the Apps Script editor, run `testFetch` once → it'll prompt for
 *      permission to access the spreadsheet. Approve it.
 *   3. Deploy → New deployment → Web app.
 *      Execute as:  Me
 *      Who has access: Anyone (or "Anyone with Google account")
 *   4. Copy the /exec URL and paste it into the dashboard's Cloud Sync panel.
 */

const CONFIG = {
  sheetId: '1EgXBPgwuSJPOcAk9tNtdaDSwYurkG_gAAhdb12wNTHU',  // your P&L workbook
  gid:     1023893960,                                       // tab gid from the URL (#gid=...)
  tabName: '',                                               // optional override; leave '' to resolve by gid
  period:  'April 2026',                                     // free-text label shown in the dashboard
  dispatchTab: 'Dispatch',                                   // tab containing per-trip records
};

/* ============================================================
 *  HTTP entry
 * ============================================================ */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'fetch';
  try {
    if (action === 'ping')          return json_({ ok: true, ts: new Date().toISOString() });
    if (action === 'peek')          return json_(peek_());
    if (action === 'peekDispatch')  return json_(peekDispatch_());
    if (action === 'fetch')         return json_(buildPayload_());
    return json_({ error: 'Unknown action: ' + action });
  } catch (err) {
    return json_({ error: String(err && err.message || err), stack: String(err && err.stack || '') });
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================================================
 *  Sheet resolution
 * ============================================================ */
function getSheet_() {
  if (!CONFIG.sheetId) throw new Error('CONFIG.sheetId is empty.');
  const ss = SpreadsheetApp.openById(CONFIG.sheetId);
  if (CONFIG.tabName) {
    const sh = ss.getSheetByName(CONFIG.tabName);
    if (!sh) throw new Error('Tab not found by name: ' + CONFIG.tabName);
    return sh;
  }
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === CONFIG.gid) return sheets[i];
  }
  throw new Error('No tab found with gid=' + CONFIG.gid +
    '. Available tabs: ' + sheets.map(function (s) { return s.getName() + '(' + s.getSheetId() + ')'; }).join(', '));
}

/* ============================================================
 *  Dispatch — per-trip records, grouped by vehicle
 * ============================================================ */
function loadDispatch_() {
  const ss = SpreadsheetApp.openById(CONFIG.sheetId);
  const sh = ss.getSheetByName(CONFIG.dispatchTab);
  if (!sh) { Logger.log('Dispatch tab not found: ' + CONFIG.dispatchTab); return { _byVehicle: {}, _diag: { ok: false, reason: 'tab_not_found' } }; }
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return { _byVehicle: {}, _diag: { ok: false, reason: 'empty' } };

  // Header lookup — tolerant to column reordering. Normalises whitespace + lowercases.
  const header = values[0].map(function (h) { return String(h || '').replace(/\s+/g, ' ').trim().toLowerCase(); });
  const find = function (parts) {
    for (var i = 0; i < header.length; i++) {
      var h = header[i];
      var ok = true;
      for (var j = 0; j < parts.length; j++) if (h.indexOf(parts[j]) < 0) { ok = false; break; }
      if (ok) return i;
    }
    return -1;
  };
  // Hard-coded column-letter fallbacks confirmed by the user:
  //   A = vehicle, G = from-location, H = to-location.
  // Header lookup runs first; falls back to the letter if header text doesn't match.
  const fallback = function (parts, letterIdx) {
    var i = find(parts);
    return i >= 0 ? i : letterIdx;
  };
  const C = {
    vehicle:      fallback(['vehicle'], 0),
    tripNo:       find(['trip', 'number']),
    driver:       find(['driver']),
    from:         fallback(['from', 'location'], 6),   // G
    to:           fallback(['to', 'location'],   7),   // H
    item:         find(['item']),
    startKm:      find(['start', 'km']),
    endKm:        find(['end', 'km']),
    totalKm:      find(['total', 'km']),
    startDate:    find(['trip', 'start', 'date/time']),
    endDate:      find(['trip', 'end', 'date/time']),
    duration:     find(['trip', 'duration']),
    loadingW:     find(['loading', 'weight']),
    unloadW:      find(['unloading', 'weight']),
    weightDiff:   find(['weight', 'diff']),
    rate:         find(['rate', 'per', 'tonne']),
    freight:      find(['freight', 'amount']),
    lr:           find(['lr', 'number']),
    status:       find(['trip', 'status']),
    consignor:    find(['consignor']),
    consignee:    find(['consignee']),
    remarks:      find(['remark']),
  };

  const byVehicle = {};
  var rowsSeen = 0, rowsAccepted = 0;
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var v = String(row[C.vehicle] || '').trim().toUpperCase();
    rowsSeen++;
    if (!v) continue;
    // Heuristic: keep anything that looks vaguely like a registration (starts with 2 letters then a digit).
    // This filters stray header-repeat rows or blank rows in the middle of the sheet.
    if (!/^[A-Z]{2}\d/.test(v) && v.indexOf('CG') !== 0) continue;
    rowsAccepted++;
    var trip = {
      tripNo:     C.tripNo     >= 0 ? String(row[C.tripNo] || '') : '',
      driver:     C.driver     >= 0 ? String(row[C.driver] || '') : '',
      from:       C.from       >= 0 ? String(row[C.from] || '') : '',
      to:         C.to         >= 0 ? String(row[C.to] || '') : '',
      item:       C.item       >= 0 ? String(row[C.item] || '') : '',
      startKm:    C.startKm    >= 0 ? n_(row[C.startKm]) : 0,
      endKm:      C.endKm      >= 0 ? n_(row[C.endKm]) : 0,
      totalKm:    C.totalKm    >= 0 ? n_(row[C.totalKm]) : 0,
      startDate:  C.startDate  >= 0 ? formatCell_(row[C.startDate]) : '',
      endDate:    C.endDate    >= 0 ? formatCell_(row[C.endDate]) : '',
      duration:   C.duration   >= 0 ? formatCell_(row[C.duration]) : '',
      loadingW:   C.loadingW   >= 0 ? n_(row[C.loadingW]) : 0,
      unloadW:    C.unloadW    >= 0 ? n_(row[C.unloadW]) : 0,
      weightDiff: C.weightDiff >= 0 ? n_(row[C.weightDiff]) : 0,
      rate:       C.rate       >= 0 ? n_(row[C.rate]) : 0,
      freight:    C.freight    >= 0 ? n_(row[C.freight]) : 0,
      lr:         C.lr         >= 0 ? String(row[C.lr] || '') : '',
      status:     C.status     >= 0 ? String(row[C.status] || '') : '',
      consignor:  C.consignor  >= 0 ? String(row[C.consignor] || '') : '',
      consignee:  C.consignee  >= 0 ? String(row[C.consignee] || '') : '',
      remarks:    C.remarks    >= 0 ? String(row[C.remarks] || '') : '',
    };
    (byVehicle[v] = byVehicle[v] || []).push(trip);
  }
  const totalTrips = Object.keys(byVehicle).reduce(function (s, k) { return s + byVehicle[k].length; }, 0);
  Logger.log('Dispatch: ' + rowsSeen + ' rows scanned, ' + rowsAccepted + ' accepted, ' + totalTrips + ' trips across ' + Object.keys(byVehicle).length + ' vehicles');
  return {
    _byVehicle: byVehicle,
    _diag: {
      ok: true,
      tab: CONFIG.dispatchTab,
      rowsSeen: rowsSeen,
      rowsAccepted: rowsAccepted,
      totalTrips: totalTrips,
      vehicleCount: Object.keys(byVehicle).length,
      vehicleCol: C.vehicle,
      headerSample: header.slice(0, 12),
      detectedColumns: C,
    },
  };
}

function formatCell_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    // Dates as ISO so the client can re-format. Drops timezone confusion.
    return Utilities.formatDate(v, Session.getScriptTimeZone() || 'Asia/Kolkata', 'yyyy-MM-dd HH:mm');
  }
  return String(v);
}

function peekDispatch_() {
  const ss = SpreadsheetApp.openById(CONFIG.sheetId);
  const sh = ss.getSheetByName(CONFIG.dispatchTab);
  if (!sh) return { error: 'Dispatch tab not found: ' + CONFIG.dispatchTab };
  const lastCol = sh.getLastColumn();
  const rowCount = Math.min(4, sh.getLastRow());
  return {
    tabName: sh.getName(),
    gid: sh.getSheetId(),
    rows: sh.getRange(1, 1, rowCount, lastCol).getValues(),
  };
}

/* ============================================================
 *  Peek: first 6 rows, raw — useful for verifying layout
 * ============================================================ */
function peek_() {
  const sh = getSheet_();
  const lastCol = sh.getLastColumn();
  const rowCount = Math.min(6, sh.getLastRow());
  const values = sh.getRange(1, 1, rowCount, lastCol).getValues();
  return {
    tabName: sh.getName(),
    gid: sh.getSheetId(),
    rows: values,
    detectedHeaderRow: detectHeaderRow_(values),
  };
}

/* ============================================================
 *  Header-row auto-detection
 *  Looks for the row whose first cell is "Vehicle No." (or similar).
 *  Returns the 0-based row index (so data starts at returned+1).
 * ============================================================ */
function detectHeaderRow_(values) {
  for (let i = 0; i < Math.min(values.length, 20); i++) {
    const cell = String(values[i][0] || '').trim().toLowerCase();
    if (cell.indexOf('vehicle') >= 0 && cell.indexOf('no') >= 0) return i;
  }
  return 3; // fallback to the known layout (header at row 4 → index 3)
}

/* ============================================================
 *  Build the dashboard payload
 * ============================================================ */
function buildPayload_() {
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) throw new Error('Sheet is empty.');

  const headerRow = detectHeaderRow_(values);
  const dataStart = headerRow + 1;

  // Summary block (only present when header is at row 4 / index 3)
  let summary = {};
  if (headerRow === 3 && values.length >= 2) {
    summary = {
      totalVehicles:    n_(values[1][0]),
      totalTrips:       n_(values[1][3]),
      totalBilling:     n_(values[1][6]),
      totalExpense:     n_(values[1][9]),
      operatingSurplus: n_(values[1][12]),
    };
  }

  const COL = {
    vehicle: 0, oem: 1, series: 2, trips: 3, seriesCode: 4, makeYear: 5,
    billing: 6, dieselQty: 7, diesel: 8, urea: 9, fastag: 10,
    driverAc: 11, cash: 12, phonePay: 13, tyre: 14, rto: 15, shortage: 16,
    totalExpense: 17, operatingProfit: 18, emi: 19, paper: 20, netEarnings: 21,
    rpl: 22, rpd: 23, gross: 24, kpiCoeff: 25, kpi: 26, newKpi: 27, kpi2: 28,
  };

  const dispatchResult = loadDispatch_();
  const dispatchByVehicle = dispatchResult._byVehicle || {};
  const dispatchDiag = dispatchResult._diag || {};
  const trucks = [];
  for (let i = dataStart; i < values.length; i++) {
    const r = values[i];
    if (!r) continue;
    const v = String(r[COL.vehicle] || '').trim();
    if (!v) continue;
    if (v.toLowerCase().indexOf('total') >= 0) continue;
    if (!/^[A-Z]{2}\d/i.test(v)) continue;

    const t = {
      vehicle: v,
      series:  String(r[COL.series] || ''),
      trips:           n_(r[COL.trips]),
      billing:         n_(r[COL.billing]),
      dieselQty:       n_(r[COL.dieselQty]),
      diesel:          n_(r[COL.diesel]),
      urea:            n_(r[COL.urea]),
      fastag:          n_(r[COL.fastag]),
      driverAc:        n_(r[COL.driverAc]),
      cash:            n_(r[COL.cash]),
      phonePay:        n_(r[COL.phonePay]),
      tyre:            n_(r[COL.tyre]),
      rto:             n_(r[COL.rto]),
      shortage:        n_(r[COL.shortage]),
      totalExpense:    n_(r[COL.totalExpense]),
      operatingProfit: n_(r[COL.operatingProfit]),
      emi:             n_(r[COL.emi]),
      paper:           n_(r[COL.paper]),
      netEarnings:     n_(r[COL.netEarnings]),
      rpl:             n_(r[COL.rpl]),
      rpd:             n_(r[COL.rpd]),
      kpi:             n_(r[COL.kpi]),
    };
    t.profitMargin   = t.billing > 0 ? (t.netEarnings / t.billing) * 100 : 0;
    t.opMargin       = t.billing > 0 ? (t.operatingProfit / t.billing) * 100 : 0;
    t.revPerTrip     = t.trips > 0 ? t.billing / t.trips : 0;
    t.expensePerTrip = t.trips > 0 ? t.totalExpense / t.trips : 0;
    t.tripList       = dispatchByVehicle[v.toUpperCase()] || dispatchByVehicle[v] || [];
    trucks.push(t);
  }
  trucks.sort(function (a, b) { return b.netEarnings - a.netEarnings; });

  const agg = trucks.reduce(function (a, t) {
    a.billing += t.billing;
    a.totalExpense += t.totalExpense;
    a.operatingProfit += t.operatingProfit;
    a.netEarnings += t.netEarnings;
    a.trips += t.trips;
    a.dieselQty += t.dieselQty;
    a.diesel += t.diesel;
    a.fastag += t.fastag;
    a.driverAc += t.driverAc;
    a.tyre += t.tyre;
    a.emi += t.emi;
    a.paper += t.paper;
    a.cash += t.cash;
    a.phonePay += t.phonePay;
    a.urea += t.urea;
    a.rto += t.rto;
    return a;
  }, { billing: 0, totalExpense: 0, operatingProfit: 0, netEarnings: 0, trips: 0,
       dieselQty: 0, diesel: 0, fastag: 0, driverAc: 0, tyre: 0, emi: 0, paper: 0,
       cash: 0, phonePay: 0, urea: 0, rto: 0 });

  agg.fleetSize         = trucks.length;
  agg.profitable        = trucks.filter(function (t) { return t.netEarnings > 0; }).length;
  agg.unprofitable      = trucks.filter(function (t) { return t.netEarnings < 0; }).length;
  agg.idle              = trucks.filter(function (t) { return t.trips === 0; }).length;
  agg.profitMargin      = agg.billing > 0 ? (agg.netEarnings / agg.billing) * 100 : 0;
  agg.opMargin          = agg.billing > 0 ? (agg.operatingProfit / agg.billing) * 100 : 0;
  agg.avgRevPerTruck    = trucks.length ? agg.billing / trucks.length : 0;
  agg.avgProfitPerTruck = trucks.length ? agg.netEarnings / trucks.length : 0;
  agg.avgTripsPerTruck  = trucks.length ? agg.trips / trucks.length : 0;

  const bySeries = {};
  trucks.forEach(function (t) {
    const s = t.series || 'OTHER';
    if (!bySeries[s]) bySeries[s] = { series: s, count: 0, billing: 0, expense: 0, netEarnings: 0, trips: 0 };
    bySeries[s].count += 1;
    bySeries[s].billing += t.billing;
    bySeries[s].expense += t.totalExpense;
    bySeries[s].netEarnings += t.netEarnings;
    bySeries[s].trips += t.trips;
  });
  const seriesArr = Object.keys(bySeries).map(function (k) { return bySeries[k]; })
    .sort(function (a, b) { return b.netEarnings - a.netEarnings; });

  const expenseBreakdown = [
    { name: 'Diesel',     value: agg.diesel },
    { name: 'Driver A/C', value: agg.driverAc },
    { name: 'Fastag',     value: agg.fastag },
    { name: 'Tyre',       value: agg.tyre },
    { name: 'Cash',       value: agg.cash },
    { name: 'Phone Pay',  value: agg.phonePay },
    { name: 'Urea',       value: agg.urea },
    { name: 'RTO',        value: agg.rto },
    { name: 'EMI',        value: agg.emi },
    { name: 'Paper',      value: agg.paper },
  ].filter(function (e) { return e.value > 0; })
   .sort(function (a, b) { return b.value - a.value; });

  return {
    meta: {
      source: 'Google Sheets (live)',
      sheet: sh.getName(),
      period: CONFIG.period,
      generatedAt: new Date().toISOString(),
      summaryFromFile: summary,
      sheetId: CONFIG.sheetId,
      headerRow: headerRow,
      dispatch: dispatchDiag,
    },
    totals: agg,
    expenseBreakdown: expenseBreakdown,
    seriesBreakdown: seriesArr,
    trucks: trucks,
  };
}

/* ============================================================
 *  Helpers
 * ============================================================ */
function n_(v) {
  if (v === null || v === undefined || v === '') return 0;
  const x = Number(v);
  return isFinite(x) ? x : 0;
}

/* ============================================================
 *  Run from the editor to grant permissions + sanity check
 * ============================================================ */
function testFetch() {
  const p = buildPayload_();
  Logger.log('Tab: ' + p.meta.sheet + '  (headerRow=' + p.meta.headerRow + ')');
  Logger.log('Trucks: ' + p.trucks.length);
  Logger.log('Billing: ' + p.totals.billing);
  Logger.log('Net: ' + p.totals.netEarnings);
  Logger.log('Profitable / Loss / Idle: ' +
    p.totals.profitable + ' / ' + p.totals.unprofitable + ' / ' + p.totals.idle);
}

function testPeek() {
  Logger.log(JSON.stringify(peek_(), null, 2));
}
