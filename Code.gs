/**
 * Appointment Booking System for Google Sheets
 * Tracks bookings, flags double-bookings, builds a 6-day schedule,
 * prepares next-day reminders and reports revenue and no-shows.
 *
 * @OnlyCurrentDoc
 */

var SH = { SET: 'Settings', APP: 'Appointments', SCH: 'Schedule', LOG: 'Reminder Log', DASH: 'Dashboard' };
var OPEN_MIN = 9 * 60, CLOSE_MIN = 18 * 60, SLOT = 30;
var SERVICES = [['Haircut', 30, 35], ['Cut & Colour', 90, 110], ['Beard Trim', 30, 20], ['Styling', 60, 55]];
var STAFF = ['Mia', 'Leo'];
var HEAD = ['ID', 'Date', 'Start', 'End', 'Client', 'Email', 'Service', 'Staff', 'Price', 'Status', 'Note'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Appointments')
    .addItem('Build demo data', 'buildDemo')
    .addItem('Check conflicts and refresh', 'refreshAll')
    .addItem('Prepare reminders for tomorrow', 'prepareReminders')
    .addSeparator()
    .addItem('Run every morning (install trigger)', 'installDailyTrigger')
    .addToUi();
}

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function key_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function toMin_(s) { var p = String(s).split(':'); return Number(p[0]) * 60 + Number(p[1]); }
function fmt_(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2); }
function today_() { var d = new Date(); d.setHours(0, 0, 0, 0); return d; }
function addDays_(d, n) { var x = new Date(d.getTime()); x.setDate(x.getDate() + n); return x; }

function sheet_(name) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  return sh;
}

function buildDemo() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetLocale('en_US');
  ss.rename('Appointment Booking Demo');

  var set = sheet_(SH.SET);
  set.getRange('A1').setValue('Settings').setFontSize(14).setFontWeight('bold');
  set.getRange('A3:B5').setValues([['Business', 'Northside Hair Studio'], ['Opening hours', '09:00 - 18:00, Mon - Sat'], ['Slot length', '30 min']]);
  set.getRange('A7:C7').setValues([['Service', 'Duration (min)', 'Price']]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  set.getRange(8, 1, SERVICES.length, 3).setValues(SERVICES);
  set.getRange(8, 3, SERVICES.length, 1).setNumberFormat('$#,##0');
  set.getRange('E7').setValue('Staff').setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  set.getRange(8, 5, STAFF.length, 1).setValues(STAFF.map(function (s) { return [s]; }));
  set.autoResizeColumns(1, 5);

  var clients = ['Emma Carter', 'Daniel Brooks', 'Sofia Marino', 'Liam Chen', 'Olivia Novak', 'Marcus Hale', 'Hannah Weiss',
    'Noah Fischer', 'Chloe Martin', 'Ethan Wright', 'Isla Bennett', 'Lucas Meyer', 'Amelia Stone', 'Jack Turner', 'Grace Kim', 'Oscar Lind'];
  var seed = 7;
  function rnd(n) { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor(seed / 2147483648 * n); }

  var rows = [], today = today_(), id = 1;
  function add(day, staff, svc, start, status, client) {
    rows.push(['A-' + ('00' + id++).slice(-3), day, fmt_(start), fmt_(start + svc[1]), client,
      client.toLowerCase().replace(' ', '.') + '@example.com', svc[0], staff, svc[2], status, '']);
  }
  for (var off = -21; off <= 6; off++) {
    var day = addDays_(today, off);
    if (day.getDay() === 0 && off !== 1) continue; // closed on Sundays (tomorrow is kept for the demo)
    var n = 2 + rnd(3), taken = [];
    for (var k = 0; k < n; k++) {
      var staff = STAFF[rnd(STAFF.length)], svc = SERVICES[rnd(SERVICES.length)];
      var start = OPEN_MIN + rnd((CLOSE_MIN - OPEN_MIN - svc[1]) / SLOT + 1) * SLOT;
      var clash = taken.some(function (t) { return t[0] === staff && start < t[2] && t[1] < start + svc[1]; });
      if (clash) continue;
      taken.push([staff, start, start + svc[1]]);
      var status = 'Booked';
      if (off < 0) { var r = rnd(100); status = r < 12 ? 'No-show' : (r < 20 ? 'Cancelled' : 'Completed'); }
      add(day, staff, svc, start, status, clients[rnd(clients.length)]);
    }
  }
  // One deliberate double-booking so the conflict check has something to find.
  var d2 = addDays_(today, 2).getDay() === 0 ? addDays_(today, 3) : addDays_(today, 2);
  add(d2, 'Mia', SERVICES[1], 10 * 60, 'Booked', 'Hannah Weiss');
  add(d2, 'Mia', SERVICES[0], 10 * 60 + 30, 'Booked', 'Jack Turner');

  rows.sort(function (a, b) { return a[1] - b[1] || toMin_(a[2]) - toMin_(b[2]); });
  var app = sheet_(SH.APP);
  app.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  app.getRange(2, 3, rows.length, 2).setNumberFormat('@');
  app.getRange(2, 1, rows.length, HEAD.length).setValues(rows);
  app.getRange(2, 2, rows.length, 1).setNumberFormat('ddd, mmm d');
  app.getRange(2, 9, rows.length, 1).setNumberFormat('$#,##0');
  app.setFrozenRows(1);

  var log = sheet_(SH.LOG);
  log.getRange(1, 1, 1, 6).setValues([['Prepared on', 'Appointment', 'Client', 'To', 'Subject', 'Message']])
    .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  log.setFrozenRows(1);

  var first = ss.getSheetByName('Sheet1');
  if (first) ss.deleteSheet(first);
  refreshAll();
  ss.setActiveSheet(ss.getSheetByName(SH.DASH));
  ss.moveActiveSheet(1);
}

function readApps_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.APP);
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues().map(function (r, i) {
    return { row: i + 2, id: r[0], date: r[1], day: key_(r[1]), start: toMin_(r[2]), end: toMin_(r[3]), client: r[4],
      email: r[5], service: r[6], staff: r[7], price: Number(r[8]) || 0, status: r[9] };
  });
}

function refreshAll() {
  var apps = readApps_();
  checkConflicts_(apps);
  buildSchedule_(apps);
  buildDashboard_(apps);
}

function checkConflicts_(apps) {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.APP);
  var colours = { 'Completed': '#e6f4ea', 'No-show': '#fde9d9', 'Cancelled': '#eeeeee', 'Booked': '#ffffff', 'Confirmed': '#e8f0fe' };
  var active = apps.filter(function (a) { return a.status === 'Booked' || a.status === 'Confirmed'; });
  var count = 0;
  apps.forEach(function (a) {
    a.conflict = '';
    if (a.status === 'Booked' || a.status === 'Confirmed') {
      active.forEach(function (b) {
        if (b.id !== a.id && b.day === a.day && b.staff === a.staff && a.start < b.end && b.start < a.end) a.conflict = b.id;
      });
    }
    if (a.conflict) count++;
  });
  if (!apps.length) return 0;
  sh.getRange(2, 11, apps.length, 1).setValues(apps.map(function (a) { return [a.conflict ? 'Double-booked with ' + a.conflict : '']; }));
  sh.getRange(2, 1, apps.length, HEAD.length).setBackgrounds(apps.map(function (a) {
    var c = a.conflict ? '#f4c7c3' : (colours[a.status] || '#ffffff');
    return HEAD.map(function () { return c; });
  }));
  sh.autoResizeColumns(1, HEAD.length);
  return count;
}

function buildSchedule_(apps) {
  var sh = sheet_(SH.SCH), days = [], d = today_();
  while (days.length < 6) { if (d.getDay() !== 0) days.push(d); d = addDays_(d, 1); }
  var slots = [];
  for (var m = OPEN_MIN; m < CLOSE_MIN; m += SLOT) slots.push(m);
  var text = slots.map(function () { return days.map(function () { return ''; }); });
  var bg = slots.map(function () { return days.map(function () { return '#ffffff'; }); });
  var tint = { Mia: '#d2e3fc', Leo: '#d9ead3' };
  apps.forEach(function (a) {
    if (a.status === 'Cancelled') return;
    var c = days.map(key_).indexOf(a.day);
    if (c < 0) return;
    slots.forEach(function (s, r) {
      if (s < a.start || s >= a.end) return;
      if (s === a.start) text[r][c] += (text[r][c] ? '\n' : '') + a.client + ' - ' + a.service + ' (' + a.staff + ')';
      if (bg[r][c] === '#f4c7c3') return;
      bg[r][c] = a.conflict ? '#f4c7c3' : (bg[r][c] === '#ffffff' || bg[r][c] === tint[a.staff] ? tint[a.staff] : '#e1d5f5');
    });
  });
  sh.getRange('A1').setValue('Schedule - next 6 open days').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('Blue = Mia, green = Leo, purple = both busy, red = double-booked').setFontColor('#666666');
  sh.getRange(4, 1, 1, 7).setValues([['Time'].concat(days.map(function (x) { return Utilities.formatDate(x, tz_(), 'EEE d MMM'); }))])
    .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff').setHorizontalAlignment('center');
  sh.getRange(5, 1, slots.length, 1).setNumberFormat('@').setValues(slots.map(function (s) { return [fmt_(s)]; })).setFontWeight('bold');
  sh.getRange(5, 2, slots.length, 6).setValues(text).setBackgrounds(bg).setWrap(true).setVerticalAlignment('top').setFontSize(9)
    .setBorder(true, true, true, true, true, true, '#dddddd', SpreadsheetApp.BorderStyle.SOLID);
  sh.setColumnWidth(1, 60);
  sh.setColumnWidths(2, 6, 190);
  sh.setFrozenRows(4);
}

function buildDashboard_(apps) {
  var sh = sheet_(SH.DASH), today = today_(), t0 = key_(today), t7 = key_(addDays_(today, 7)), p30 = key_(addDays_(today, -30));
  var upcoming = apps.filter(function (a) { return a.day >= t0 && a.day < t7 && a.status !== 'Cancelled'; });
  var past = apps.filter(function (a) { return a.day < t0 && a.day >= p30; });
  var done = past.filter(function (a) { return a.status === 'Completed'; });
  var noShow = past.filter(function (a) { return a.status === 'No-show'; });
  var sum = function (list) { return list.reduce(function (s, a) { return s + a.price; }, 0); };
  var attended = done.length + noShow.length;
  var conflicts = apps.filter(function (a) { return a.conflict; }).length;

  sh.getRange('A1').setValue('Appointments overview').setFontSize(14).setFontWeight('bold');
  sh.getRange('A3:B9').setValues([
    ['Appointments in the next 7 days', upcoming.length],
    ['Booked revenue, next 7 days', sum(upcoming)],
    ['Completed appointments, last 30 days', done.length],
    ['Revenue, last 30 days', sum(done)],
    ['No-shows, last 30 days', noShow.length],
    ['No-show rate', attended ? noShow.length / attended : 0],
    ['Double-bookings to fix', conflicts]]);
  sh.getRange('B4').setNumberFormat('$#,##0');
  sh.getRange('B6').setNumberFormat('$#,##0');
  sh.getRange('B8').setNumberFormat('0.0%');
  sh.getRange('A3:A9').setFontWeight('bold');
  sh.getRange('B3:B9').setHorizontalAlignment('right');
  if (conflicts) sh.getRange('A9:B9').setBackground('#f4c7c3');

  sh.getRange('A11:C11').setValues([['Service (last 30 days, completed)', 'Appointments', 'Revenue']])
    .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  var bySvc = SERVICES.map(function (s) {
    var l = done.filter(function (a) { return a.service === s[0]; });
    return [s[0], l.length, sum(l)];
  });
  sh.getRange(12, 1, bySvc.length, 3).setValues(bySvc);
  sh.getRange(12, 3, bySvc.length, 1).setNumberFormat('$#,##0');

  var names = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  var byDay = names.map(function (nm, i) {
    return [nm, past.filter(function (a) { return a.date.getDay() === i + 1 && a.status !== 'Cancelled'; }).length];
  });
  sh.getRange('A18:B18').setValues([['Weekday (last 30 days)', 'Appointments']]).setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
  sh.getRange(19, 1, 6, 2).setValues(byDay);
  sh.setColumnWidth(1, 290);
  sh.setColumnWidth(2, 110);
  sh.setColumnWidth(3, 90);
  sh.insertChart(sh.newChart().setChartType(Charts.ChartType.COLUMN).addRange(sh.getRange('A18:B24')).setNumHeaders(1)
    .setOption('title', 'Appointments by weekday, last 30 days').setOption('legend', { position: 'none' })
    .setOption('colors', ['#1f3a5f']).setOption('width', 560).setOption('height', 330).setPosition(2, 5, 0, 0).build());
}

/** Writes tomorrow's reminder emails into the Reminder Log. The demo sends nothing. */
function prepareReminders() {
  var ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(SH.LOG), tomorrow = addDays_(today_(), 1), tk = key_(tomorrow);
  var list = readApps_().filter(function (a) { return a.day === tk && (a.status === 'Booked' || a.status === 'Confirmed'); });
  var nice = Utilities.formatDate(tomorrow, tz_(), 'EEEE, MMMM d'), stamp = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
  var rows = list.map(function (a) {
    return [stamp, a.id, a.client, a.email, 'Reminder: your ' + a.service + ' tomorrow at ' + fmt_(a.start),
      'Hi ' + a.client.split(' ')[0] + ', this is a reminder of your ' + a.service + ' with ' + a.staff + ' on ' + nice + ' at ' + fmt_(a.start) +
      '. If you need to change it, just reply to this email. See you then - Northside Hair Studio'];
  });
  if (rows.length) {
    log.getRange(log.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
    log.autoResizeColumns(1, 5);
    log.setColumnWidth(6, 620);
  }
  ss.toast(rows.length + ' reminder(s) prepared for ' + nice + '. Nothing was sent.', 'Appointments', 8);
  return rows.length;
}

function morningRun() { refreshAll(); prepareReminders(); }

function installDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'morningRun') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('morningRun').timeBased().everyDays(1).atHour(8).create();
  SpreadsheetApp.getActive().toast('The schedule and reminders will refresh every morning at 8.', 'Appointments', 6);
}
