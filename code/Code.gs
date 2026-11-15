// Daily Trucking Report - DEMO SAMPLE (fictional data). Run setup() once, then deploy as a web app.
var TZ = 'UTC', MAX_SHIPMENTS = 5, COMPANY = 'DEMO TRUCKING CO.';
var TYPES = ['Panel Van', '1 Ton', '3 Ton', '5 Ton', '7.5 Ton', '10 Ton', '40 FT'];
var REASONS = ['Repairs', 'Inspection', 'Permit pending', 'Others'];
var PERMS = {
  admin: ['dash', 'daily', 'avail', 'book', 'fuel', 'toll', 'block'],
  ops: ['avail', 'book', 'fuel', 'toll', 'block']
};
var ACT = {meta: '*', trips: 'book', avail: 'avail', book: 'book', fuel: 'fuel', toll: 'toll', block: 'block', dash: 'dash', daily: 'daily'};
var TABS = {
  Trucks: ['Truck', 'Type', 'Features', 'Active'], Drivers: ['Driver'], Coordinators: ['Coordinator', 'Active'],
  Customers: ['Customer'], Subcontractors: ['Subcontractor'], Users: ['PIN', 'Name', 'Role'],
  Bookings: ['ID', 'Entered at', 'Date', 'Start time', 'End time', 'Coordinator', 'Customer', 'Project or route', 'Source', 'Truck', 'Driver', 'Subcontractor', 'Subcontractor cost', 'Sales', 'Entered by', 'Trip ID'],
  DailyLog: ['ID', 'Entered at', 'Date', 'Truck', 'Distance km', 'Fuel', 'Entered by'],
  Tolls: ['ID', 'Entered at', 'Date', 'Time', 'Truck', 'Driver', 'Amount', 'Entered by'],
  Blocks: ['ID', 'Entered at', 'Start date', 'Start time', 'End date', 'End time', 'Truck', 'Reason', 'Details', 'Entered by']
};

function setup() {
  var ss = SpreadsheetApp.getActive(); ss.setSpreadsheetTimeZone(TZ);
  var seed = {
    Trucks: [['Truck 1', 'Panel Van', '', true], ['Truck 2', '1 Ton', '', true], ['Truck 3', '1 Ton', '', true], ['Truck 4', '3 Ton', '', true],
      ['Truck 5', '5 Ton', 'Refrigerated', true], ['Truck 6', '5 Ton', 'Tailgate', true], ['Truck 7', '5 Ton', '', true],
      ['Truck 8', '7.5 Ton', 'Tailgate', true], ['Truck 9', '10 Ton', 'Side curtain and tailgate', true], ['Truck 10', '40 FT', '', true]],
    Coordinators: [['Coordinator 1', true], ['Coordinator 2', true], ['Coordinator 3', true]],
    Drivers: [], Customers: [],
    Users: [[('00000' + Math.floor(Math.random() * 1e6)).slice(-6), 'Demo Admin', 'admin']]
  };
  for (var i = 1; i <= 10; i++) { seed.Drivers.push(['Driver ' + i]); seed.Customers.push(['Customer ' + i]); }
  for (var n in TABS) {
    var s = ss.getSheetByName(n), fresh = !s; if (!s) s = ss.insertSheet(n);
    if (fresh || s.getLastRow() === 0) {
      s.getRange(1, 1, 1, TABS[n].length).setValues([TABS[n]]).setFontWeight('bold'); s.setFrozenRows(1);
      TABS[n].forEach(function (h, k) { if (/date|time|entered at|^pin$|^id$|trip id/i.test(h)) s.getRange(1, k + 1, s.getMaxRows(), 1).setNumberFormat('@'); });
      if (seed[n] && seed[n].length) s.getRange(2, 1, seed[n].length, seed[n][0].length).setValues(seed[n]);
    }
  }
  ss.getSheetByName('Trucks').getRange('B2:B500').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES).build());
  var d = ss.getSheetByName('Sheet1'); if (d && ss.getSheets().length > 1) ss.deleteSheet(d);
  Logger.log('Setup done. Admin PIN: ' + ss.getSheetByName('Users').getRange('A2').getValue());
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Daily Trucking Report')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- helpers ----------
function rows(n) {
  var s = SpreadsheetApp.getActive().getSheetByName(n);
  if (!s) throw new Error('Missing tab ' + n + '. Run setup.');
  var v = s.getDataRange().getValues(), h = v.shift();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) { var o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o; });
}
function add(n, o) {
  SpreadsheetApp.getActive().getSheetByName(n).appendRow(TABS[n].map(function (k) { return o[k] === undefined ? '' : o[k]; }));
}
function clean(s) { return String(s == null ? '' : s).replace(/^[=+\-@\s]+/, '').trim(); }
function cap(s) { return clean(s).toLowerCase().replace(/(^|[\s(\-])([a-z])/g, function (m, a, b) { return a + b.toUpperCase(); }); }
function num(x) { if (x === '' || x == null) return 0; var n = parseFloat(x); if (isNaN(n) || n < 0) throw new Error('Enter a valid amount'); return n; }
function now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function uid() { return Utilities.getUuid().slice(0, 8); }
function chkD(s) { if (!/^\d{4}-\d\d-\d\d$/.test(s || '')) throw new Error('Enter a valid date'); return s; }
function chkT(s) { if (!/^\d\d:\d\d$/.test(s || '')) throw new Error('Enter a valid time'); return s; }
function tm(t) { var p = String(t).split(':'); return +p[0] * 60 + (+p[1] || 0); }
function ab(d, t) { var p = d.split('-'); return Date.UTC(+p[0], p[1] - 1, +p[2]) / 6e4 + tm(t); }
function active(r) { return String(r.Active).toUpperCase() !== 'FALSE'; }
function addList(tab, col, val) {
  if (!val) return;
  if (!rows(tab).some(function (r) { return r[col] === val; })) { var o = {}; o[col] = val; add(tab, o); }
}
function ownTruck(t) {
  if (!rows('Trucks').some(function (r) { return r.Truck === t && active(r); })) throw new Error('Choose a valid truck');
  return t;
}
function clash(truck, s, e) {
  if (rows('Bookings').some(function (b) { return b.Source === 'Own truck' && b.Truck === truck && ab(b.Date, b['Start time']) < e && ab(b.Date, b['End time']) > s; })) return 'booked';
  if (rows('Blocks').some(function (b) { return b.Truck === truck && ab(b['Start date'], b['Start time']) < e && ab(b['End date'], b['End time']) > s; })) return 'blocked';
  return '';
}

// ---------- auth + router ----------
function auth(pin) {
  var c = CacheService.getScriptCache(), bad = +c.get('bad') || 0; pin = String(pin || '').trim();
  if (bad >= 20) throw new Error('Too many wrong PINs. Wait 10 minutes.');
  var u = pin && rows('Users').filter(function (r) { return String(r.PIN).trim() === pin; })[0];
  if (!u) { c.put('bad', bad + 1, 600); throw new Error('Invalid PIN'); }
  u.Role = String(u.Role).toLowerCase().trim(); return u;
}
function api(pin, a, d) {
  d = d || {}; var u = auth(pin), p = PERMS[u.Role];
  if (!p) throw new Error('Your role has no access.');
  var need = ACT[a]; if (!need) throw new Error('Unknown action');
  if (need !== '*' && p.indexOf(need) < 0) throw new Error('Your role cannot use this screen.');
  var w = ['book', 'fuel', 'toll', 'block'].indexOf(a) >= 0, L = LockService.getScriptLock();
  if (w) L.waitLock(15000);
  try {
    switch (a) {
      case 'meta': return meta(u, p);
      case 'trips': return trips(d);
      case 'avail': return avail(d);
      case 'book': return book(d, u);
      case 'fuel': return fuel(d, u);
      case 'toll': return toll(d, u);
      case 'block': return block(d, u);
      case 'dash': return dash(d);
      case 'daily': return {date: d.date, rows: calc(chkD(d.date), d.date), company: COMPANY};
    }
  } finally { if (w) L.releaseLock(); }
}
function col(tab, k) { return rows(tab).map(function (r) { return r[k]; }); }
function meta(u, p) {
  return {name: u.Name, role: u.Role, perms: p, company: COMPANY, types: TYPES, reasons: REASONS, max: MAX_SHIPMENTS,
    trucks: rows('Trucks').filter(active).map(function (t) { return {truck: t.Truck, type: t.Type}; }),
    coords: rows('Coordinators').filter(active).map(function (r) { return r.Coordinator; }),
    drivers: col('Drivers', 'Driver'), customers: col('Customers', 'Customer'), subs: col('Subcontractors', 'Subcontractor')};
}

// ---------- entry actions ----------
function tripGroups(date, truck) {
  var g = {};
  rows('Bookings').filter(function (b) { return b.Date === date && b.Source === 'Own truck' && (!truck || b.Truck === truck); }).forEach(function (b) {
    var k = b['Trip ID'] || b.ID, t = g[k] = g[k] || {id: k, truck: b.Truck, s: b['Start time'], e: b['End time'], driver: b.Driver, n: 0, cust: [], proj: []};
    t.n++; t.cust.push(b.Customer); t.proj.push(b['Project or route']);
  });
  return Object.keys(g).map(function (k) { return g[k]; });
}
function trips(d) {
  return tripGroups(chkD(d.date), d.truck).map(function (t) {
    return {id: t.id, s: t.s, e: t.e, driver: t.driver, full: t.n >= MAX_SHIPMENTS,
      label: t.s + '-' + t.e + ' · ' + t.driver + ' · ' + t.n + ' shipment' + (t.n > 1 ? 's' : '') + (t.n >= MAX_SHIPMENTS ? ' (full)' : '')};
  });
}
function book(d, u) {
  var o = {ID: uid(), 'Entered at': now(), Date: chkD(d.date), Coordinator: clean(d.coord), Customer: cap(d.customer),
    'Project or route': clean(d.project), Source: d.source === 'Subcontractor' ? 'Subcontractor' : 'Own truck', Sales: num(d.sales), 'Entered by': u.Name};
  if (!o.Coordinator || !o.Customer || !o['Project or route']) throw new Error('Coordinator, customer and project or route are required.');
  if (o.Source === 'Subcontractor') {
    o.Truck = 'SUBCON'; o.Subcontractor = cap(d.sub); o['Subcontractor cost'] = num(d.subcost); o['Trip ID'] = o.ID;
    if (!o.Subcontractor) throw new Error('Subcontractor name is required.');
    addList('Subcontractors', 'Subcontractor', o.Subcontractor);
  } else {
    if (d.trip && d.trip !== 'new') {
      var t = rows('Bookings').filter(function (b) { return (b['Trip ID'] || b.ID) === d.trip; });
      if (!t.length) throw new Error('Trip not found.');
      if (t.length >= MAX_SHIPMENTS) throw new Error('This trip already has ' + MAX_SHIPMENTS + ' shipments.');
      o.Truck = t[0].Truck; o.Date = t[0].Date; o['Start time'] = t[0]['Start time']; o['End time'] = t[0]['End time']; o.Driver = t[0].Driver; o['Trip ID'] = d.trip;
    } else {
      o.Truck = ownTruck(d.truck); o['Start time'] = chkT(d.start); o['End time'] = chkT(d.end); o.Driver = cap(d.driver);
      if (!o.Driver) throw new Error('Driver is required.');
      if (tm(o['End time']) <= tm(o['Start time'])) throw new Error('End time must be later than start time. Jobs past midnight need two bookings.');
      var c = clash(o.Truck, ab(o.Date, o['Start time']), ab(o.Date, o['End time']));
      if (c) throw new Error('Truck is already ' + c + ' in that period. To add a shipment to an existing trip, use the Trip box.');
      o['Trip ID'] = o.ID;
    }
    addList('Drivers', 'Driver', o.Driver);
  }
  addList('Customers', 'Customer', o.Customer); add('Bookings', o); return 'Booking saved.';
}
function fuel(d, u) {
  add('DailyLog', {ID: uid(), 'Entered at': now(), Date: chkD(d.date), Truck: ownTruck(d.truck), 'Distance km': num(d.km), Fuel: num(d.fuel), 'Entered by': u.Name});
  return 'Fuel and distance saved.';
}
function toll(d, u) {
  var dr = cap(d.driver); addList('Drivers', 'Driver', dr);
  add('Tolls', {ID: uid(), 'Entered at': now(), Date: chkD(d.date), Time: chkT(d.time), Truck: ownTruck(d.truck), Driver: dr, Amount: num(d.amount), 'Entered by': u.Name});
  return 'Toll saved.';
}
function block(d, u) {
  var tr = ownTruck(d.truck), s = ab(chkD(d.sdate), chkT(d.stime)), e = ab(chkD(d.edate), chkT(d.etime)), r = clean(d.reason), det = clean(d.details);
  if (REASONS.indexOf(r) < 0) throw new Error('Choose a reason.');
  if (r === 'Others' && !det) throw new Error('Details are required for Others.');
  if (e <= s) throw new Error('The end must be later than the start.');
  var c = clash(tr, s, e); if (c) throw new Error('Truck is already ' + c + ' in that period.');
  add('Blocks', {ID: uid(), 'Entered at': now(), 'Start date': d.sdate, 'Start time': d.stime, 'End date': d.edate, 'End time': d.etime, Truck: tr, Reason: r, Details: det, 'Entered by': u.Name});
  return 'Block saved.';
}

// ---------- availability ----------
function avail(d) {
  var date = chkD(d.date), ds = ab(date, '00:00'), de = ds + 1440, T = rows('Trucks').filter(active).filter(function (t) { return !d.type || t.Type === d.type; });
  var tg = tripGroups(date), bl = rows('Blocks');
  return T.map(function (t) {
    var items = [];
    tg.filter(function (g) { return g.truck === t.Truck; }).forEach(function (g) {
      var uc = g.cust.filter(function (c, i) { return g.cust.indexOf(c) === i; });
      items.push({k: 'b', s: tm(g.s), e: tm(g.e), l: (g.n > 1 ? g.n + ' shipments: ' : '') + g.proj[0],
        tip: g.s + '-' + g.e + ' · ' + g.driver + ' · ' + uc.join(', ')});
    });
    bl.filter(function (b) { return b.Truck === t.Truck; }).forEach(function (b) {
      var s = ab(b['Start date'], b['Start time']), e = ab(b['End date'], b['End time']);
      if (s < de && e > ds) items.push({k: 'x', s: Math.max(s, ds) - ds, e: Math.min(e, de) - ds, l: b.Reason, tip: 'Blocked: ' + b.Reason + (b.Details ? ' (' + b.Details + ')' : '')});
    });
    return {truck: t.Truck, type: t.Type, items: items};
  });
}

// ---------- reports ----------
function calc(from, to) {
  var ty = {}, R = {};
  rows('Trucks').forEach(function (t) { ty[t.Truck] = t.Type; });
  function g(k) {
    return R[k] = R[k] || {truck: k, type: k === 'SUBCON' ? 'Subcontractor' : (ty[k] || ''), sales: 0, km: 0, fuel: 0, toll: 0, sub: 0, ship: 0, trips: {}, drivers: {}, coords: {}, times: {}, custs: {}};
  }
  rows('Trucks').filter(active).forEach(function (t) { g(t.Truck); }); g('SUBCON');
  function inr(x) { return x >= from && x <= to; }
  rows('Bookings').filter(function (b) { return inr(b.Date); }).forEach(function (b) {
    var r = g(b.Truck); r.sales += +b.Sales || 0; r.sub += +b['Subcontractor cost'] || 0; r.ship++; r.trips[b['Trip ID'] || b.ID] = 1;
    if (b.Driver) r.drivers[b.Driver] = 1; r.coords[b.Coordinator] = 1; if (b['Start time']) r.times[b['Start time'] + '-' + b['End time']] = 1;
    r.custs[b.Customer + ' / ' + b['Project or route']] = 1;
  });
  rows('DailyLog').filter(function (x) { return inr(x.Date); }).forEach(function (x) { var r = g(x.Truck); r.km += +x['Distance km'] || 0; r.fuel += +x.Fuel || 0; });
  rows('Tolls').filter(function (x) { return inr(x.Date); }).forEach(function (x) { g(x.Truck).toll += +x.Amount || 0; });
  return Object.keys(R).map(function (k) {
    var r = R[k]; r.ntrips = Object.keys(r.trips).length; delete r.trips;
    ['drivers', 'coords', 'times', 'custs'].forEach(function (f) { r[f] = Object.keys(r[f]).join('; '); });
    r.run = r.fuel + r.toll; r.exp = r.run + r.sub; r.net = r.sales - r.exp; r.cpk = (k !== 'SUBCON' && r.km > 0) ? r.run / r.km : null; return r;
  });
}
function top(map) { return Object.keys(map).map(function (k) { return {name: k, sales: map[k]}; }).sort(function (a, b) { return b.sales - a.sales; }).slice(0, 10); }
function dash(d) {
  var from = chkD(d.from), to = chkD(d.to), all = calc(from, to);
  var R = all.filter(function (r) { return r.ship || r.km || r.run || r.sub; }).sort(function (a, b) { return b.net - a.net; });
  var tot = {sales: 0, exp: 0, net: 0, trips: 0, ship: 0, km: 0, run: 0};
  var ty = {}, cu = {}, co = {};
  R.forEach(function (r) { tot.sales += r.sales; tot.exp += r.exp; tot.net += r.net; tot.trips += r.ntrips; tot.ship += r.ship; tot.km += r.km; tot.run += r.run; ty[r.type || 'Other'] = (ty[r.type || 'Other'] || 0) + r.sales; });
  tot.cpk = tot.km > 0 ? tot.run / tot.km : null;
  var bk = rows('Bookings'), M = {};
  bk.forEach(function (b) {
    if (b.Date >= from && b.Date <= to) { cu[b.Customer] = (cu[b.Customer] || 0) + (+b.Sales || 0); co[b.Coordinator] = (co[b.Coordinator] || 0) + (+b.Sales || 0); }
    var m = M[b.Date.slice(0, 7)] = M[b.Date.slice(0, 7)] || {month: b.Date.slice(0, 7), sales: 0, exp: 0}; m.sales += +b.Sales || 0; m.exp += +b['Subcontractor cost'] || 0;
  });
  rows('DailyLog').forEach(function (x) { var m = M[x.Date.slice(0, 7)] = M[x.Date.slice(0, 7)] || {month: x.Date.slice(0, 7), sales: 0, exp: 0}; m.exp += +x.Fuel || 0; });
  rows('Tolls').forEach(function (x) { var m = M[x.Date.slice(0, 7)] = M[x.Date.slice(0, 7)] || {month: x.Date.slice(0, 7), sales: 0, exp: 0}; m.exp += +x.Amount || 0; });
  var logged = {}; rows('DailyLog').filter(function (x) { return x.Date === to; }).forEach(function (x) { logged[x.Truck] = 1; });
  var warn = {}; bk.filter(function (b) { return b.Date === to && b.Source === 'Own truck' && !logged[b.Truck]; }).forEach(function (b) { warn[b.Truck] = 1; });
  return {tot: tot, trucks: R, types: top(ty), customers: top(cu), coords: top(co), warn: Object.keys(warn),
    months: Object.keys(M).sort().map(function (k) { return M[k]; })};
}
