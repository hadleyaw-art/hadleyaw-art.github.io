/**
 * Cake & Steak Beauty · trial photos
 * Back end for the trial photo page: lives inside the "Cake & Steak trial" Google Sheet.
 * Keeps the tester list, saves every photo to Google Drive (by tester, close-up and week),
 * keeps each tester's first photos as their guide, and emails the weekly reminders.
 */

const PAGE_URL = 'https://hadleyaw-art.github.io/';   // the trial photo page; filled in once it is online

const TAB = { testers: 'Testers', photos: 'Photos', settings: 'Settings', refs: 'Guide photos' };
const TESTER_HEAD = ['Name', 'Email', 'Product', 'Start date', 'Status', 'Code', 'Photo link', 'Sets done', 'Last photos', 'Next photos', 'Calendar invite'];
const PHOTO_HEAD = ['Received', 'Name', 'Code', 'Set #', 'Set', 'Photo', 'Open', 'Turn', 'Chin', 'Tilt', 'Brightness', 'Sharpness', 'Phone'];
const REF_HEAD = ['Code', 'Name', 'Photo', 'From set', 'Guide file', 'Measurements'];
const SETTING_ROWS = [
  ['Trial weeks', 12],
  ['Reminder hour (0-23)', 10],
  ['Your email for missed-photo alerts', ''],
  ['Web app address', ''],
  ['Photo page address', PAGE_URL],
  ['Photos folder', '']
];
const SHOTS = ['front', 'left', 'right'];
const SHOT_LABEL = { front: 'Straight on', left: 'Turned left', right: 'Turned right' };

// ---------------------------------------------------------------- menu

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Trial')
    .addItem('1. Set up this sheet', 'setup')
    .addItem('2. Make tester links', 'makeLinks')
    .addSeparator()
    .addItem('Email me a sample reminder', 'sampleReminder')
    .addItem('Send calendar invites (phone alerts)', 'sendInvites')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const t = tab_(TAB.testers, TESTER_HEAD);
  tab_(TAB.photos, PHOTO_HEAD);
  const r = tab_(TAB.refs, REF_HEAD);
  r.getRange(1, 1).setNote("Each tester's first accepted photos, used as their see-through guide. Delete a tester's rows here to retake their guide photos.");
  const s = tab_(TAB.settings, ['Setting', 'Value']);
  SETTING_ROWS.forEach(function (row) { if (findSettingRow_(s, row[0]) < 0) s.appendRow(row); });
  if (!setting_('Your email for missed-photo alerts')) setSetting_('Your email for missed-photo alerts', Session.getActiveUser().getEmail() || '');
  if (!setting_('Photo page address') || setting_('Photo page address') === 'PHOTO_PAGE_ADDRESS') setSetting_('Photo page address', PAGE_URL);

  // dropdowns + formats on the tester list
  const rows = Math.max(100, t.getMaxRows() - 1);
  t.getRange(2, 3, rows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Serum', 'Gloss', 'Both'], true).build());
  t.getRange(2, 5, rows, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Active', 'Dropped'], true).build());
  t.getRange(2, 4, rows, 1).setNumberFormat('ddd mmm d, yyyy');
  t.getRange(2, 9, rows, 2).setNumberFormat('ddd mmm d');

  // photo folder
  let folderUrl = setting_('Photos folder');
  if (!folderUrl) {
    const f = DriveApp.createFolder('Cake & Steak trial photos');
    setSetting_('Photos folder', f.getUrl());
  }

  // daily reminder check, in the sheet's own time zone
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'dailyCheck') ScriptApp.deleteTrigger(tr); });
  const hour = Math.max(0, Math.min(23, Number(setting_('Reminder hour (0-23)')) || 10));
  ScriptApp.newTrigger('dailyCheck').timeBased().atHour(hour).everyDays(1).inTimezone(ss.getSpreadsheetTimeZone()).create();

  ss.setActiveSheet(t);
  SpreadsheetApp.getUi().alert('Set up ✓',
    'Photos folder, tabs and the daily reminder (' + hour + ':00, ' + ss.getSpreadsheetTimeZone() + ') are ready.\n\nNext: Deploy the web app, then Trial > 2. Make tester links.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function makeLinks() {
  const ui = SpreadsheetApp.getUi();
  let api = setting_('Web app address');
  if (!/\/exec$/.test(String(api))) {
    const r = ui.prompt('Paste your web app address', 'In Apps Script: Deploy > Manage deployments > copy the Web app URL (it ends in /exec).', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    api = r.getResponseText().trim();
    if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(api)) { ui.alert('That address should start with https://script.google.com and end with /exec.'); return; }
    setSetting_('Web app address', api);
  }
  const page = setting_('Photo page address');
  if (!/^https:\/\//.test(String(page))) { ui.alert('The photo page address is missing in Settings.'); return; }
  const sh = sheet_(TAB.testers), data = sh.getDataRange().getValues();
  let made = 0, missing = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0] && !row[1]) continue;
    if (!row[0] || !row[1] || !row[2] || !(row[3] instanceof Date)) { missing.push(row[0] || ('row ' + (i + 1))); continue; }
    let code = String(row[5] || '');
    if (!code) { code = newCode_(data); sh.getRange(i + 1, 6).setValue(code); data[i][5] = code; }
    if (!row[4]) sh.getRange(i + 1, 5).setValue('Active');
    sh.getRange(i + 1, 7).setValue(linkFor_(code));
    sh.getRange(i + 1, 10).setValue(nextDate_(row[3]));
    made++;
  }
  ui.alert('Tester links',
    made + ' tester link' + (made === 1 ? '' : 's') + ' ready.' + (missing.length ? '\n\nNeeds a name, email, product and start date: ' + missing.join(', ') : '') +
    '\n\nNothing has been emailed. Reminders go out on each tester\'s photo days.', ui.ButtonSet.OK);
}

function sampleReminder() {
  const to = setting_('Your email for missed-photo alerts') || Session.getActiveUser().getEmail();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const t = testers_().filter(function (x) { return x.code; })[0] ||
    { name: 'Sample Tester', product: 'Both', code: 'SAMPLE', start: new Date() };
  const s = computeSet_(t.start, weeks_(), new Date(), tz);
  const set = s.state === 'open' ? s : { set: 1, label: 'Week 1 of ' + weeks_(), until: 'Saturday', dayInWeek: 0 };
  const mail = reminderMail_(t, set, 'first');
  MailApp.sendEmail({ to: to, subject: '[Sample] ' + mail.subject, htmlBody: mail.html, body: mail.text });
  SpreadsheetApp.getUi().alert('Sample sent to ' + to + '.');
}

function sendInvites() {
  const ui = SpreadsheetApp.getUi();
  const sh = sheet_(TAB.testers), data = sh.getDataRange().getValues();
  const todo = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (r[1] && r[5] && r[3] instanceof Date && String(r[4]).toLowerCase() !== 'dropped' && !r[10]) todo.push(i);
  }
  if (!todo.length) { ui.alert('Every active tester with a link already has a calendar invite.'); return; }
  const ok = ui.alert('Send calendar invites?', 'This emails a repeating calendar invite (noon on each photo day, with their photo link) to ' + todo.length + ' tester' + (todo.length === 1 ? '' : 's') + '. Their phone alerts them if they accept it.', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const name = 'Cake & Steak trial';
  const cal = CalendarApp.getCalendarsByName(name)[0] || CalendarApp.createCalendar(name);
  const weeks = weeks_();
  todo.forEach(function (i) {
    const r = data[i];
    const start = new Date(r[3].getTime() + 12 * 3600000);   // noon on their start day
    const end = new Date(start.getTime() + 15 * 60000);
    cal.createEventSeries('Cake & Steak trial photos', start, end,
      CalendarApp.newRecurrence().addWeeklyRule().times(weeks + 1),
      { guests: String(r[1]), sendInvites: true,
        description: 'About 2 minutes, at midday, facing a window, indoor lights off, clean bare face.\n\nYour photo link: ' + linkFor_(r[5]) });
    sh.getRange(i + 1, 11).setValue(new Date());
  });
  ui.alert('Calendar invites sent to ' + todo.length + ' tester' + (todo.length === 1 ? '' : 's') + '.');
}

// ---------------------------------------------------------------- web app

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.action === 'config') return json_(getConfig_(String(p.t || '')));
    return json_({ ok: true, app: 'Cake & Steak trial photos' });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'photo') return json_(savePhoto_(d));
    return json_({ ok: false, error: 'bad_action' });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}

function getConfig_(code) {
  const t = findTester_(code);
  if (!t) return { ok: false, error: 'not_found' };
  if (String(t.status).toLowerCase() === 'dropped') return { ok: true, state: 'closed' };
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const s = computeSet_(t.start, weeks_(), new Date(), tz);
  if (s.state !== 'open') return { ok: true, state: s.state, opens: s.opens || '', name: t.name };
  return {
    ok: true, state: 'open', name: t.name, product: String(t.product || 'Both').toLowerCase(),
    session: s.set, label: s.label, done: shotsDone_(code, s.set), refs: refsFor_(code),
    next: s.next, until: s.until
  };
}

function savePhoto_(d) {
  const t = findTester_(String(d.t || ''));
  if (!t) return { ok: false, error: 'not_found' };
  if (SHOTS.indexOf(d.shot) < 0 || !d.image) return { ok: false, error: 'bad_photo' };
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const weeks = weeks_();
  const s = computeSet_(t.start, weeks, new Date(), tz);
  // the set the photo belongs to: the open one, or the one that closed at midnight while they were taking it
  let set = Number(d.session);
  const days = s.days;
  if (!(set >= 0 && set <= weeks && days >= set * 7 && days <= set * 7 + 7)) {
    if (s.state !== 'open') return { ok: false, error: 'closed' };
    set = s.set;
  }
  const label = set === 0 ? 'Before photos' : 'Week ' + set + ' of ' + weeks;
  const tag = set === 0 ? 'W00 Before' : 'W' + (set < 10 ? '0' : '') + set;

  // files first (no lock needed)
  const root = DriveApp.getFolderById(folderId_(setting_('Photos folder')));
  const tf = sub_(root, t.name + ' (' + t.code + ')');
  const full = sub_(tf, 'Full photos').createFile(blob_(d.image, tag + ' ' + SHOT_LABEL[d.shot] + '.jpg'));
  (d.zones || []).forEach(function (z) {
    if (z && z.b64 && z.label) sub_(tf, String(z.label).replace(/[\\/]/g, '-')).createFile(blob_(z.b64, tag + '.jpg'));
  });
  let guideId = null;
  const m = d.m || {};

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (d.thumb && !hasRef_(t.code, d.shot)) {
      guideId = sub_(tf, '_Guide photos').createFile(blob_(d.thumb, SHOT_LABEL[d.shot] + ' guide.jpg')).getId();
      sheet_(TAB.refs).appendRow([t.code, t.name, d.shot, set, guideId, JSON.stringify(m)]);
    }
    sheet_(TAB.photos).appendRow([new Date(), t.name, t.code, set, label, SHOT_LABEL[d.shot],
      '=HYPERLINK("' + full.getUrl() + '","Open")', m.yaw, m.pitch, m.roll, m.luma, m.sharp, String(d.ua || '').slice(0, 120)]);
    SpreadsheetApp.flush();
    const sh = sheet_(TAB.testers);
    sh.getRange(t.row, 8).setValue(setsDone_(t.code));
    sh.getRange(t.row, 9).setValue(new Date());
    sh.getRange(t.row, 10).setValue(nextDate_(t.start));
  } finally { lock.releaseLock(); }
  return { ok: true, ref: !!guideId };
}

// ---------------------------------------------------------------- daily reminders

function dailyCheck() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const weeks = weeks_(), late = [];
  testers_().forEach(function (t) {
    if (!t.email || !t.code || String(t.status).toLowerCase() === 'dropped') return;
    const s = computeSet_(t.start, weeks, new Date(), tz);
    if (s.state !== 'open') return;
    if (shotsDone_(t.code, s.set).length >= SHOTS.length) return;
    let kind = null;
    if (s.dayInWeek === 0) kind = 'first';
    else if (s.dayInWeek === 1) kind = 'nudge';
    else if (s.dayInWeek === 5) kind = 'last';
    if (kind) {
      const mail = reminderMail_(t, s, kind);
      MailApp.sendEmail({ to: t.email, subject: mail.subject, htmlBody: mail.html, body: mail.text });
    }
    if (s.dayInWeek === 3) late.push(t.name + ': ' + s.label + ' (open until ' + s.until + ')');
  });
  const me = setting_('Your email for missed-photo alerts');
  if (late.length && me) {
    MailApp.sendEmail({ to: me, subject: 'Trial: ' + late.length + ' tester' + (late.length === 1 ? '' : 's') + ' behind on photos',
      body: 'Still missing this week\'s photos (3 days in):\n\n' + late.join('\n') + '\n\nThey get a last reminder in 2 days.' });
  }
}

function reminderMail_(t, s, kind) {
  const first = String(t.name).split(' ')[0];
  const prod = { serum: 'trial serum', gloss: 'trial gloss', both: 'trial serum and gloss' }[String(t.product || 'both').toLowerCase()] || 'trial product';
  const how = 'Midday, facing a window, indoor lights off, clean bare face. About 2 minutes, and the camera guides you.';
  let subject, lines;
  if (kind === 'first' && s.set === 0) {
    subject = 'Your before photos for the Cake & Steak trial';
    lines = ['Hi ' + first + ',', 'Today is the day for your before photos. Please take them before you use your ' + prod + ' for the first time.', how];
  } else if (kind === 'first') {
    subject = 'Photo day: week ' + s.set + ' of your Cake & Steak trial';
    lines = ['Hi ' + first + ',', 'It\'s photo day.', how];
  } else if (kind === 'nudge') {
    subject = 'Reminder: your ' + (s.set === 0 ? 'before' : 'week ' + s.set) + ' trial photos';
    lines = ['Hi ' + first + ',', 'Your ' + (s.set === 0 ? 'before' : 'week ' + s.set) + ' photos are still waiting. They\'re open until ' + s.until + '.', how];
  } else {
    subject = 'Last day tomorrow: your ' + (s.set === 0 ? 'before' : 'week ' + s.set) + ' trial photos';
    lines = ['Hi ' + first + ',', 'Your ' + (s.set === 0 ? 'before' : 'week ' + s.set) + ' photos close tomorrow (' + s.until + '). Every week counts toward your results.', how];
  }
  const link = linkFor_(t.code);
  const esc = function (x) { return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  const html = '<div style="font:16px/1.5 Arial,sans-serif;color:#2a1a12;max-width:520px">' +
    lines.map(function (l) { return '<p style="margin:0 0 14px">' + esc(l) + '</p>'; }).join('') +
    '<p style="margin:22px 0"><a href="' + esc(link) + '" style="background:#2a1a12;color:#f6eadb;text-decoration:none;padding:14px 22px;border-radius:10px;font-weight:bold;display:inline-block">Take my photos</a></p>' +
    '<p style="margin:0 0 14px">Thank you!</p></div>';
  const text = lines.join('\n\n') + '\n\nTake my photos: ' + link + '\n\nThank you!';
  return { subject: subject, html: html, text: text };
}

// ---------------------------------------------------------------- helpers

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function tab_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) { sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  return sh;
}
function findSettingRow_(sh, key) {
  const v = sh.getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === key) return i + 1;
  return -1;
}
function setting_(key) {
  const sh = sheet_(TAB.settings); if (!sh) return '';
  const r = findSettingRow_(sh, key); return r > 0 ? sh.getRange(r, 2).getValue() : '';
}
function setSetting_(key, val) {
  const sh = sheet_(TAB.settings); const r = findSettingRow_(sh, key);
  if (r > 0) sh.getRange(r, 2).setValue(val); else sh.appendRow([key, val]);
}
function weeks_() { return Math.max(1, Math.round(Number(setting_('Trial weeks')) || 12)); }
function folderId_(url) { const m = String(url).match(/[-\w]{25,}/); if (!m) throw new Error('Photos folder missing: run Trial > 1. Set up'); return m[0]; }
function sub_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function blob_(b64, name) { return Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', name); }
function b64url_(s) { return Utilities.base64EncodeWebSafe(s).replace(/=+$/, ''); }
function linkFor_(code) { const page = String(setting_('Photo page address')); return page + (page.indexOf('?') < 0 ? '?' : '&') + 'k=' + b64url_(setting_('Web app address')) + '&t=' + code; }
function newCode_(data) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const used = {}; data.forEach(function (r) { used[r[5]] = 1; });
  let c; do { c = ''; for (let i = 0; i < 8; i++) c += chars.charAt(Math.floor(Math.random() * chars.length)); } while (used[c]);
  return c;
}
function testers_() {
  const v = sheet_(TAB.testers).getDataRange().getValues(), out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0] || !(r[3] instanceof Date)) continue;
    out.push({ row: i + 1, name: String(r[0]).trim(), email: String(r[1]).trim(), product: r[2], start: r[3], status: r[4], code: String(r[5] || '') });
  }
  return out;
}
function findTester_(code) { if (!code) return null; return testers_().filter(function (t) { return t.code === code; })[0] || null; }
function dayNum_(d, tz) { const s = Utilities.formatDate(d, tz, 'yyyy-MM-dd').split('-'); return Math.round(Date.UTC(+s[0], +s[1] - 1, +s[2]) / 86400000); }
function fmt_(start, addDays, tz) { const d = new Date(start.getTime() + addDays * 86400000 + 12 * 3600000); return Utilities.formatDate(d, tz, 'EEEE, MMMM d'); }
function computeSet_(start, weeks, now, tz) {
  const days = dayNum_(now, tz) - dayNum_(start, tz);
  if (days < 0) return { state: 'notyet', opens: fmt_(start, 0, tz), days: days };
  const set = Math.floor(days / 7);
  if (set > weeks) return { state: 'finished', days: days };
  return { state: 'open', set: set, days: days, dayInWeek: days % 7,
    label: set === 0 ? 'Before photos' : 'Week ' + set + ' of ' + weeks,
    until: fmt_(start, set * 7 + 6, tz), next: set < weeks ? fmt_(start, (set + 1) * 7, tz) : '' };
}
function nextDate_(start) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const days = dayNum_(new Date(), tz) - dayNum_(start, tz);
  if (days < 0) return start;
  const set = Math.floor(days / 7) + 1;
  return set > weeks_() ? '' : new Date(start.getTime() + set * 7 * 86400000);
}
function photoRows_() { const sh = sheet_(TAB.photos); return sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues(); }
function shotsDone_(code, set) {
  const seen = {};
  photoRows_().forEach(function (r) { if (r[2] === code && Number(r[3]) === set) { for (const k in SHOT_LABEL) if (SHOT_LABEL[k] === r[5]) seen[k] = 1; } });
  return SHOTS.filter(function (s) { return seen[s]; });
}
function setsDone_(code) {
  const by = {};
  photoRows_().forEach(function (r) { if (r[2] === code) { by[r[3]] = by[r[3]] || {}; by[r[3]][r[5]] = 1; } });
  return Object.keys(by).filter(function (k) { return Object.keys(by[k]).length >= SHOTS.length; }).length;
}
function hasRef_(code, shot) {
  const sh = sheet_(TAB.refs); if (sh.getLastRow() < 2) return false;
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().some(function (r) { return r[0] === code && r[2] === shot; });
}
function refsFor_(code) {
  const sh = sheet_(TAB.refs), out = {};
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function (r) {
    if (r[0] !== code || out[r[2]]) return;
    try {
      const bytes = DriveApp.getFileById(r[4]).getBlob().getBytes();
      out[r[2]] = { m: JSON.parse(r[5]), thumb: 'data:image/jpeg;base64,' + Utilities.base64Encode(bytes) };
    } catch (e) { /* guide photo removed: the tester sets a new one */ }
  });
  return out;
}
