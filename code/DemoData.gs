// DemoData.gs - fills the DEMO sheet with fictional sample data (all dates are relative to today).
// DEMO ONLY: loadDemoData() and clearDemoData() erase Bookings, DailyLog, Tolls and Blocks.
var DEMO_TABS = ['Bookings', 'DailyLog', 'Tolls', 'Blocks'];

function clearDemoData() {
  var ss = SpreadsheetApp.getActive();
  DEMO_TABS.forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, TABS[n].length).clearContent();
  });
}

function loadDemoData() {
  if (!rows('Users').some(function (u) { return /^demo/i.test(String(u.Name)); }))
    throw new Error('Safety stop: this does not look like the demo sheet. Add a user whose name starts with "Demo" to confirm.');
  clearDemoData();
  var seed = 7;
  function rnd() { seed |= 0; seed = seed + 0x6D2B79F5 | 0; var t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }
  function pick(a) { return a[Math.floor(rnd() * a.length)]; }
  function dstr(o) { return Utilities.formatDate(new Date(Date.now() + o * 864e5), TZ, 'yyyy-MM-dd'); }
  function r10(x) { return Math.round(x / 10) * 10; }
  var trucks = rows('Trucks').filter(active), n = 0, out = {Bookings: [], DailyLog: [], Tolls: [], Blocks: []};
  var base = {'Panel Van': 250, '1 Ton': 350, '3 Ton': 500, '5 Ton': 750, '7.5 Ton': 950, '10 Ton': 1200, '40 FT': 1800};
  var routes = ['Port to Warehouse', 'Depot to Retail Hub', 'Factory to Distribution Centre', 'City Delivery Run', 'Northern Route', 'Southern Route', 'Airport Cargo Run', 'Inter-city Transfer'];
  var coords = ['Coordinator 1', 'Coordinator 2', 'Coordinator 3'], subs = ['Subcontractor A', 'Subcontractor B', 'Subcontractor C'];
  function put(tab, o) { out[tab].push(TABS[tab].map(function (k) { return o[k] === undefined ? '' : o[k]; })); }
  function id(p) { n++; return p + ('0000' + n).slice(-4); }

  var blocks = [
    {t: 'Truck 4', sd: dstr(-2), st: '08:00', ed: dstr(1), et: '17:00', r: 'Repairs', d: 'Gearbox repair'},
    {t: 'Truck 9', sd: dstr(0), st: '13:00', ed: dstr(0), et: '17:00', r: 'Inspection', d: ''},
    {t: 'Truck 7', sd: dstr(3), st: '00:00', ed: dstr(3), et: '23:59', r: 'Permit pending', d: ''},
    {t: 'Truck 2', sd: dstr(-6), st: '09:00', ed: dstr(-6), et: '18:00', r: 'Others', d: 'Tyre replacement'}];
  blocks.forEach(function (b) {
    put('Blocks', {ID: id('K'), 'Entered at': dstr(-7) + ' 09:00', 'Start date': b.sd, 'Start time': b.st, 'End date': b.ed, 'End time': b.et, Truck: b.t, Reason: b.r, Details: b.d, 'Entered by': 'Demo Admin'});
  });
  function blocked(tr, date, s, e) {
    return blocks.some(function (b) { return b.t === tr && ab(b.sd, b.st) < ab(date, e) && ab(b.ed, b.et) > ab(date, s); });
  }

  for (var off = -13; off <= 2; off++) {
    var date = dstr(off), made = dstr(Math.min(off, 0)) + ' 08:00';
    trucks.forEach(function (t, ti) {
      if (rnd() > (off > 0 ? 0.35 : 0.7)) return;
      var driver = 'Driver ' + (((ti + off + 20) % 10) + 1), slots = rnd() < 0.3 ? [['06:00', '11:00'], ['13:00', '18:00']] : [['07:00', '17:00']], km = 0, fuel = 0;
      slots.forEach(function (sl) {
        if (blocked(t.Truck, date, sl[0], sl[1])) return;
        var tid = id('T'), r = rnd(), ships = r < 0.7 ? 1 : (r < 0.9 ? 2 : 3), proj = pick(routes);
        for (var k = 0; k < ships; k++)
          put('Bookings', {ID: id('B'), 'Entered at': made, Date: date, 'Start time': sl[0], 'End time': sl[1], Coordinator: pick(coords), Customer: 'Customer ' + (1 + Math.floor(rnd() * 10)),
            'Project or route': proj, Source: 'Own truck', Truck: t.Truck, Driver: driver, Sales: r10((base[t.Type] || 500) * (0.8 + rnd() * 0.5)), 'Entered by': 'Demo Admin', 'Trip ID': tid});
        var d = Math.round(80 + rnd() * 320); km += d; fuel += Math.round(d * (0.35 + 0.05 * TYPES.indexOf(t.Type)) * 100) / 100;
        if (off <= 0 && rnd() < 0.4)
          put('Tolls', {ID: id('L'), 'Entered at': made, Date: date, Time: ('0' + (parseInt(sl[0], 10) + 1)).slice(-2) + ':15', Truck: t.Truck, Driver: driver, Amount: 5 + Math.floor(rnd() * 35), 'Entered by': 'Demo Admin'});
      });
      // fuel and km are logged for past days; about a quarter of today's trucks are left out to show the dashboard warning
      if (km && (off < 0 || (off === 0 && rnd() > 0.25)))
        put('DailyLog', {ID: id('F'), 'Entered at': made, Date: date, Truck: t.Truck, 'Distance km': km, Fuel: Math.round(fuel * 100) / 100, 'Entered by': 'Demo Admin'});
    });
    if (rnd() < 0.6) for (var j = 0, c = 1 + Math.floor(rnd() * 2); j < c; j++) {
      var sales = r10(600 + rnd() * 900);
      var bid = id('B');
      put('Bookings', {ID: bid, 'Entered at': made, Date: date, Coordinator: pick(coords), Customer: 'Customer ' + (1 + Math.floor(rnd() * 10)), 'Project or route': pick(routes),
        Source: 'Subcontractor', Truck: 'SUBCON', Subcontractor: pick(subs), 'Subcontractor cost': r10(sales * (0.7 + rnd() * 0.1)), Sales: sales, 'Entered by': 'Demo Admin', 'Trip ID': bid});
    }
  }
  var ss = SpreadsheetApp.getActive();
  DEMO_TABS.forEach(function (tab) {
    var s = ss.getSheetByName(tab), m = out[tab].length; if (!m) return;
    if (s.getMaxRows() < m + 1) s.insertRowsAfter(s.getMaxRows(), m + 1 - s.getMaxRows());
    s.getRange(2, 1, m, TABS[tab].length).setValues(out[tab]);
  });
  subs.forEach(function (x) { addList('Subcontractors', 'Subcontractor', x); });
  Logger.log('Demo data loaded: ' + out.Bookings.length + ' bookings, ' + out.DailyLog.length + ' fuel/km rows, ' + out.Tolls.length + ' tolls, ' + out.Blocks.length + ' blocks.');
}
