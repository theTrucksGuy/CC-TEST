const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const file = path.join(__dirname, 'PROFIT & LOSS DASHBOARD.xlsx');
const wb = XLSX.readFile(file, { cellDates: true });
const ws = wb.Sheets['P&L Data'];
const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });

// Summary row
const summary = {
  totalVehicles: Number(rows[1]?.[0]) || 0,
  totalTrips: Number(rows[1]?.[3]) || 0,
  totalBilling: Number(rows[1]?.[6]) || 0,
  totalExpense: Number(rows[1]?.[9]) || 0,
  operatingSurplus: Number(rows[1]?.[12]) || 0,
};

const COL = {
  vehicle: 0, oem: 1, series: 2, trips: 3, seriesCode: 4, makeYear: 5,
  billing: 6, dieselQty: 7, diesel: 8, urea: 9, fastag: 10,
  driverAc: 11, cash: 12, phonePay: 13, tyre: 14, rto: 15, shortage: 16,
  totalExpense: 17, operatingProfit: 18, emi: 19, paper: 20, netEarnings: 21,
  rpl: 22, rpd: 23, gross: 24, kpiCoeff: 25, kpi: 26, newKpi: 27, kpi2: 28,
};

const num = (v) => {
  if (v === null || v === undefined || v === '') return 0;
  const n = Number(v);
  return isFinite(n) ? n : 0;
};

const trucks = [];
for (let i = 4; i < rows.length; i++) {
  const r = rows[i];
  if (!r) continue;
  const vehicle = r[COL.vehicle];
  if (!vehicle || typeof vehicle !== 'string') continue;
  const v = vehicle.trim();
  if (!v || v.toLowerCase().includes('total')) continue;
  if (!/^[A-Z]{2}\d/i.test(v)) continue; // must look like a registration

  const truck = {
    vehicle: v,
    series: r[COL.series] || '',
    trips: num(r[COL.trips]),
    billing: num(r[COL.billing]),
    dieselQty: num(r[COL.dieselQty]),
    diesel: num(r[COL.diesel]),
    urea: num(r[COL.urea]),
    fastag: num(r[COL.fastag]),
    driverAc: num(r[COL.driverAc]),
    cash: num(r[COL.cash]),
    phonePay: num(r[COL.phonePay]),
    tyre: num(r[COL.tyre]),
    rto: num(r[COL.rto]),
    shortage: num(r[COL.shortage]),
    totalExpense: num(r[COL.totalExpense]),
    operatingProfit: num(r[COL.operatingProfit]),
    emi: num(r[COL.emi]),
    paper: num(r[COL.paper]),
    netEarnings: num(r[COL.netEarnings]),
    rpl: num(r[COL.rpl]),
    rpd: num(r[COL.rpd]),
    kpi: num(r[COL.kpi]),
  };
  // Derived
  truck.profitMargin = truck.billing > 0 ? (truck.netEarnings / truck.billing) * 100 : 0;
  truck.opMargin = truck.billing > 0 ? (truck.operatingProfit / truck.billing) * 100 : 0;
  truck.revPerTrip = truck.trips > 0 ? truck.billing / truck.trips : 0;
  truck.expensePerTrip = truck.trips > 0 ? truck.totalExpense / truck.trips : 0;
  truck.mileage = truck.dieselQty > 0 ? null : null; // no km column available
  trucks.push(truck);
}

// Sort by net earnings desc
trucks.sort((a, b) => b.netEarnings - a.netEarnings);

// Recompute aggregates from trucks
const agg = trucks.reduce((a, t) => {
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

agg.fleetSize = trucks.length;
agg.profitable = trucks.filter(t => t.netEarnings > 0).length;
agg.unprofitable = trucks.filter(t => t.netEarnings < 0).length;
agg.idle = trucks.filter(t => t.trips === 0).length;
agg.profitMargin = agg.billing > 0 ? (agg.netEarnings / agg.billing) * 100 : 0;
agg.opMargin = agg.billing > 0 ? (agg.operatingProfit / agg.billing) * 100 : 0;
agg.avgRevPerTruck = trucks.length ? agg.billing / trucks.length : 0;
agg.avgProfitPerTruck = trucks.length ? agg.netEarnings / trucks.length : 0;
agg.avgTripsPerTruck = trucks.length ? agg.trips / trucks.length : 0;

// Series rollup
const bySeries = {};
for (const t of trucks) {
  const s = t.series || 'OTHER';
  if (!bySeries[s]) bySeries[s] = { series: s, count: 0, billing: 0, expense: 0, netEarnings: 0, trips: 0 };
  bySeries[s].count += 1;
  bySeries[s].billing += t.billing;
  bySeries[s].expense += t.totalExpense;
  bySeries[s].netEarnings += t.netEarnings;
  bySeries[s].trips += t.trips;
}
const seriesArr = Object.values(bySeries).sort((a, b) => b.netEarnings - a.netEarnings);

// Expense breakdown for the whole fleet
const expenseBreakdown = [
  { name: 'Diesel', value: agg.diesel },
  { name: 'Driver A/C', value: agg.driverAc },
  { name: 'Fastag', value: agg.fastag },
  { name: 'Tyre', value: agg.tyre },
  { name: 'Cash', value: agg.cash },
  { name: 'Phone Pay', value: agg.phonePay },
  { name: 'Urea', value: agg.urea },
  { name: 'RTO', value: agg.rto },
  { name: 'EMI', value: agg.emi },
  { name: 'Paper', value: agg.paper },
].filter(e => e.value > 0).sort((a, b) => b.value - a.value);

const out = {
  meta: {
    source: 'PROFIT & LOSS DASHBOARD.xlsx',
    sheet: 'P&L Data',
    period: 'April 2026',
    generatedAt: new Date().toISOString(),
    summaryFromFile: summary,
  },
  totals: agg,
  expenseBreakdown,
  seriesBreakdown: seriesArr,
  trucks,
};

fs.writeFileSync(path.join(__dirname, 'pnl-data.json'), JSON.stringify(out, null, 2));
fs.writeFileSync(path.join(__dirname, 'data.js'), `window.PNL_DATA = ${JSON.stringify(out)};`);
console.log(`Wrote ${trucks.length} trucks.`);
console.log(`Billing  ₹${agg.billing.toLocaleString('en-IN')}`);
console.log(`Expense  ₹${agg.totalExpense.toLocaleString('en-IN')}`);
console.log(`Op Profit ₹${agg.operatingProfit.toLocaleString('en-IN')}`);
console.log(`Net      ₹${agg.netEarnings.toLocaleString('en-IN')}`);
console.log(`Profitable: ${agg.profitable}, Unprofitable: ${agg.unprofitable}, Idle: ${agg.idle}`);
console.log(`Series: ${seriesArr.map(s => s.series).join(', ')}`);
