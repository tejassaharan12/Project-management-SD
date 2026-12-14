/**
 * Standup attendance tracker for Google Meet, cluster by cluster. Google Sheet only.
 *
 * Tabs you use:
 *   Clusters    each cluster's Meet link and standup time (edit here to change a time or add a cluster)
 *   Roster      who belongs to which cluster
 * Hidden tab:
 *   Log         raw daily results (no need to open it)
 *
 * Reporting is by email: every week REPORT_TO gets one email with each cluster's misses and exact dates.
 *
 * The script must be installed by the Google account that ORGANIZES the standup meetings.
 */

const SETTINGS = {
  MIN_MINUTES_PRESENT: 3,      // in the call less than this = missed
  CHECK_AFTER_MINUTES: 60,     // attendance is checked this long after each standup starts
  WORK_DAYS: [1, 2, 3, 4, 5],  // 1 = Mon ... 7 = Sun
  TRACK_FROM: '2026-12-07',    // ignore anything before this date (test calls)
  REPORT_TO: ['operations.manager@storydigital.in'], // who gets the weekly report email
  REPORT_CC: ['tejas.saharan@storydigital.in'],      // copied on the report ([] for nobody)
  REPORT_DAY: 'FRIDAY',        // the week's report is sent on this day...
  REPORT_HOUR: 18,             // ...around this hour (after the last standup of the week)
  ADMIN_EMAIL: 'tejas.saharan@storydigital.in', // gets an email if a check fails
};

/* ================= NO NEED TO EDIT BELOW HERE ================= */

const TAB = { CLUSTERS: 'Clusters', ROSTER: 'Roster', LOG: 'Log' };
const HEADERS = {
  Clusters: ['Cluster', 'Meet link or code', 'Standup time (24h, e.g. 10:30)', 'Active (Y/N)'],
  Roster: ['Name', 'Email', 'Cluster', 'Meet display name(s), comma separated', 'Active (Y/N)'],
  Log: ['Date', 'Cluster', 'Name', 'Status', 'Joined at', 'Minutes late', 'Minutes in call', 'Note'],
};
const STARTER_CLUSTERS = [['Mcnroe', 'jha-iuhd-cmp', '14:15', 'Y']];
const OLD_TABS = ['Attendance', 'This Week', 'History', 'Setup Check', 'Leave']; // made by earlier versions

/* ----------------------------------------------------------------- menu */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Standup')
    .addItem('Check setup', 'checkSetup')
    .addItem('Preview this week\'s report (email to me)', 'previewReport')
    .addItem('Send this week\'s report now', 'sendReportNow')
    .addItem('Re-check last 7 days', 'recheckLast7Days')
    .addSeparator()
    .addItem('Install / reset', 'setup')
    .addToUi();
}

/* ---------------------------------------------------------------- setup */

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS[name]);
      sh.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });

  const cl = ss.getSheetByName(TAB.CLUSTERS);
  cl.getRange('B:C').setNumberFormat('@'); // keep "10:30" as text, not a date
  if (cl.getLastRow() < 2) cl.getRange(2, 1, STARTER_CLUSTERS.length, 4).setValues(STARTER_CLUSTERS);

  // Remove tabs earlier versions created, and hide the raw log.
  OLD_TABS.forEach(n => { const s = ss.getSheetByName(n); if (s && ss.getSheets().length > 1) ss.deleteSheet(s); });
  ss.getSheets().filter(s => /^Report - /.test(s.getName())).forEach(s => ss.deleteSheet(s));
  ss.getSheetByName(TAB.LOG).hideSheet();

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runScheduledChecks').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('sendWeeklyReport').timeBased().everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay[SETTINGS.REPORT_DAY]).atHour(SETTINGS.REPORT_HOUR).create();

  ss.getSheetByName(TAB.CLUSTERS).activate();
  ss.toast('Ready. Weekly report goes out every ' + SETTINGS.REPORT_DAY.toLowerCase() + ' around ' + SETTINGS.REPORT_HOUR + ':00.', 'Standup', 10);
}

/* ------------------------------------------------------------- clusters */

function clusters_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.CLUSTERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => r[0].trim() && r[3].trim().toUpperCase() !== 'N')
    .map(r => ({ name: r[0].trim(), raw: r[1].trim(), code: meetCode_(r[1]), rawTime: r[2].trim(), time: parseTime_(r[2]) }));
}

function meetCode_(v) {
  const m = String(v || '').toLowerCase().match(/[a-z]{3}-[a-z]{4}-[a-z]{3}/);
  return m ? m[0] : '';
}

/** "10:30", "9:05", "14:15:00", "2:15 PM" -> "HH:MM" (24h). '' if unreadable. */
function parseTime_(v) {
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm)?$/i);
  if (!m) return '';
  let h = Number(m[1]);
  const min = Number(m[2]);
  if (m[3]) { const pm = m[3].toLowerCase() === 'pm'; if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12; }
  if (h > 23 || min > 59) return '';
  return ('0' + h).slice(-2) + ':' + ('0' + min).slice(-2);
}

/* ---------------------------------------------------------- setup check */

/** Tests everything and shows the result in a pop-up. */
function checkSetup() {
  const lines = [];
  const ok = s => lines.push('✅ ' + s), bad = s => lines.push('❌ ' + s), warn = s => lines.push('⚠️ ' + s);

  lines.push('Running as ' + Session.getEffectiveUser().getEmail() + ' (must organize the standup meetings)');

  const probe = meetFetch_('conferenceRecords', { pageSize: 1 });
  if (probe.code !== 200) { bad('Google Meet API: ' + explainMeetError_(probe.code, probe.text)); return showCheck_(lines); }
  ok('Google Meet API connected');

  let roster = [];
  try { roster = roster_(); } catch (e) { bad(e.message); }
  const list = clusters_();
  if (!list.length) bad('No active clusters in the Clusters tab');

  const known = {};
  list.forEach(c => {
    known[norm_(c.name)] = true;
    const people = roster.filter(p => p.cluster === norm_(c.name));
    const active = people.filter(p => p.active).length;
    const problems = [];
    if (!c.code) problems.push('Meet link "' + c.raw + '" has no meeting code');
    if (!c.time) problems.push('time "' + c.rawTime + '" is not a 24h time like 10:30');
    if (!active) problems.push('nobody in Roster with this cluster name and Active = Y');
    if (problems.length) return bad(c.name + ': ' + problems.join('; '));

    let records;
    try {
      records = meetList_('conferenceRecords', {
        filter: 'space.meeting_code = "' + c.code + '" AND start_time >= "' + new Date(Date.now() - 14 * 86400000).toISOString() + '"',
      }, 'conferenceRecords');
    } catch (e) { return bad(c.name + ': ' + e.message); }

    const head = c.name + ': ' + active + ' people, standup at ' + c.time + ', checked around ' + addMinutes_(c.time, SETTINGS.CHECK_AFTER_MINUTES);
    if (!records.length) return warn(head + '. No calls on this link in the last 14 days are visible (nobody joined yet, or this account is not the organizer).');

    records.sort((a, b) => new Date(b.startTime) - new Date(a.startTime));
    let att = {};
    for (let i = 0; i < records.length && !Object.keys(att).length; i++) att = attendeesFromRecords_([records[i]]);
    const names = {};
    people.forEach(p => p.aliases.forEach(a => { names[a] = true; }));
    const unknown = Object.keys(att).filter(k => !names[k]).map(k => att[k].name);
    if (unknown.length) warn(head + '. In the latest call but not on Roster: ' + unknown.join(', ') +
      '. If any is a team member, add that exact name to their "Meet display name(s)" cell, or they will count as missed.');
    else ok(head);
  });

  const orphan = {};
  roster.filter(p => p.active && !known[p.cluster]).forEach(p => { const k = p.clusterRaw || '(blank)'; orphan[k] = (orphan[k] || 0) + 1; });
  Object.keys(orphan).forEach(k => warn('Roster has ' + orphan[k] + ' people in cluster "' + k + '", which is not an active row in Clusters. They are not tracked.'));

  const badTo = SETTINGS.REPORT_TO.filter(e => !/^\S+@\S+\.\S+$/.test(e) || /^operations\.manager@/.test(e));
  if (!SETTINGS.REPORT_TO.length || badTo.length) bad('Set the operations manager\'s email in REPORT_TO at the top of Code.gs');
  else ok('Weekly report goes to ' + SETTINGS.REPORT_TO.join(', ') + ' every ' + SETTINGS.REPORT_DAY.toLowerCase() + ' around ' + SETTINGS.REPORT_HOUR + ':00');

  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  const want = ['runScheduledChecks', 'sendWeeklyReport'];
  if (want.some(h => handlers.indexOf(h) === -1)) bad('Schedule missing. Run Standup > Install / reset.');
  else if (handlers.some(h => want.indexOf(h) === -1)) warn('Old schedules found. Run Standup > Install / reset to remove them.');
  else ok('Checks run every hour; report is scheduled');

  showCheck_(lines);
}

function showCheck_(lines) {
  console.log(lines.join('\n'));
  try { SpreadsheetApp.getUi().alert('Standup setup check', lines.join('\n\n'), SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { /* run from the editor: see the execution log */ }
}

/* --------------------------------------------------------------- checks */

/** Hourly: checks each cluster once a day, CHECK_AFTER_MINUTES after its standup time. */
function runScheduledChecks() {
  const date = today_();
  if (!isWorkDay_(date)) return;
  const props = PropertiesService.getScriptProperties();
  const errors = [];
  let changed = false;

  clusters_().forEach(c => {
    const key = 'done_' + date + '_' + norm_(c.name);
    if (props.getProperty(key) || !c.code || !c.time) return;
    if (new Date() < new Date(standupStart_(date, c.time).getTime() + SETTINGS.CHECK_AFTER_MINUTES * 60000)) return;
    try { checkClusterDate_(c, date); props.setProperty(key, '1'); changed = true; }
    catch (e) { errors.push(c.name + ': ' + e.message); }
  });

  if (errors.length && !props.getProperty('err_' + date)) {
    props.setProperty('err_' + date, '1'); // at most one alert per day
    MailApp.sendEmail(SETTINGS.ADMIN_EMAIL || Session.getEffectiveUser().getEmail(), 'Standup tracker error',
      'Attendance check failed on ' + date + ':\n\n' + errors.join('\n\n') +
      '\n\nOpen the sheet and run Standup > Check setup.\n' + SpreadsheetApp.getActive().getUrl());
  }
  cleanupProps_(props);
}

/** Checks today for every cluster whose standup has started (used right before a report goes out). */
function checkTodayIfStarted_() {
  const date = today_();
  if (!isWorkDay_(date)) return;
  clusters_().forEach(c => {
    if (!c.code || !c.time || new Date() < standupStart_(date, c.time)) return;
    try { checkClusterDate_(c, date); } catch (e) { console.log('Could not check ' + c.name + ': ' + e.message); }
  });
}

function recheckLast7Days() {
  const errors = [];
  for (let i = 7; i >= 0; i--) {
    const d = shiftDate_(today_(), -i);
    if (!isWorkDay_(d)) continue;
    clusters_().forEach(c => {
      if (!c.code || !c.time) return;
      if (i === 0 && new Date() < standupStart_(d, c.time)) return; // today's standup not started yet
      try { checkClusterDate_(c, d); } catch (e) { errors.push(d + ' ' + c.name + ': ' + e.message); }
    });
  }
  if (errors.length) throw new Error(errors.join('\n'));
  SpreadsheetApp.getActive().toast('Last 7 days re-checked.', 'Standup', 8);
}

function checkClusterDate_(c, dateStr) {
  const tz = Session.getScriptTimeZone();
  const dayStart = new Date(dateStr + 'T00:00:00' + tzOffset_(dateStr));
  const dayEnd = new Date(dayStart.getTime() + 86400000);
  const standupStart = standupStart_(dateStr, c.time);

  const people = roster_().filter(p => p.cluster === norm_(c.name));
  if (!people.some(p => p.active)) throw new Error('No active people in Roster for cluster ' + c.name);

  const records = meetList_('conferenceRecords', {
    filter: 'space.meeting_code = "' + c.code + '"' +
      ' AND start_time >= "' + dayStart.toISOString() + '" AND start_time < "' + dayEnd.toISOString() + '"',
  }, 'conferenceRecords');
  if (!records.length) {
    return writeLog_(dateStr, c.name, [[dateStr, c.name, '(everyone)', 'No meeting', '', '', '', 'No standup on this link']]);
  }

  const att = attendeesFromRecords_(records);
  matchFirstNames_(people, att);
  const known = {};
  const rows = [];
  people.forEach(p => {
    p.aliases.forEach(a => { known[a] = true; });
    if (!p.active) return;
    const hits = p.aliases.map(a => att[a]).filter(Boolean);
    const earliest = hits.length ? new Date(Math.min.apply(null, hits.map(h => h.earliest.getTime()))) : null;
    const minutes = hits.reduce((s, h) => s + h.minutes, 0);
    const status = earliest && minutes >= SETTINGS.MIN_MINUTES_PRESENT ? 'Present' : 'Absent';
    rows.push([dateStr, c.name, p.name, status,
      earliest ? Utilities.formatDate(earliest, tz, 'HH:mm') : '',
      earliest ? Math.max(0, Math.round((earliest - standupStart) / 60000)) : '',
      earliest ? minutes : '',
      earliest && status === 'Absent' ? 'Only stayed ' + minutes + ' min' : '']);
  });
  Object.keys(att).filter(k => !known[k]).forEach(k => {
    rows.push([dateStr, c.name, att[k].name, 'Unmatched', Utilities.formatDate(att[k].earliest, tz, 'HH:mm'), '', att[k].minutes, 'Not on Roster']);
  });
  writeLog_(dateStr, c.name, rows);
}

function attendeesFromRecords_(records) {
  const out = {};
  records.forEach(rec => {
    meetList_(rec.name + '/participants', { pageSize: 250 }, 'participants').forEach(p => {
      const who = p.signedinUser || p.anonymousUser || p.phoneUser || {};
      const name = who.displayName || '(unknown)';
      const sessions = meetList_(p.name + '/participantSessions', { pageSize: 250 }, 'participantSessions');
      const minutes = sessions.reduce((s, x) =>
        s + ((x.endTime ? new Date(x.endTime) : new Date()) - new Date(x.startTime)) / 60000, 0);
      const key = norm_(name);
      const earliest = new Date(p.earliestStartTime);
      if (!out[key]) out[key] = { name: name, earliest: earliest, minutes: 0 };
      if (earliest < out[key].earliest) out[key].earliest = earliest;
      out[key].minutes += Math.round(minutes);
    });
  });
  return out;
}

/* -------------------------------------------------------- weekly email */

/** Scheduled weekly: emails the current week's report to REPORT_TO. */
function sendWeeklyReport() {
  checkTodayIfStarted_();
  const report = buildReport_(mondayOf_(today_()));
  if (!report) return; // no standups this week (e.g. holiday week): nothing to send
  MailApp.sendEmail({
    to: SETTINGS.REPORT_TO.join(','), cc: SETTINGS.REPORT_CC.join(','),
    subject: report.subject, htmlBody: report.html, attachments: [report.csv],
  });
}

/** Menu: same email, sent only to you, so you can check it first. */
function previewReport() {
  checkTodayIfStarted_();
  const report = buildReport_(mondayOf_(today_()));
  if (!report) return SpreadsheetApp.getActive().toast('No standups recorded this week yet.', 'Standup', 8);
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: '[Preview] ' + report.subject, htmlBody: report.html, attachments: [report.csv] });
  SpreadsheetApp.getActive().toast('Preview sent to ' + Session.getEffectiveUser().getEmail(), 'Standup', 8);
}

/** Menu: send this week's report to the manager right away. */
function sendReportNow() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Send this week\'s report now?', 'It goes to ' + SETTINGS.REPORT_TO.join(', ') + '.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  sendWeeklyReport();
  SpreadsheetApp.getActive().toast('Report sent.', 'Standup', 8);
}

/** Builds the email for the week starting on `monday`. Returns null if no standups were held. */
function buildReport_(monday) {
  const friday = shiftDate_(monday, 4);
  const log = readLog_().filter(r => r.date >= monday && r.date <= shiftDate_(monday, 6) && r.date >= SETTINGS.TRACK_FROM &&
    (r.status === 'Present' || r.status === 'Absent'));
  if (!log.length) return null;

  const order = clusters_().map(c => norm_(c.name));
  const codes = {};
  clusters_().forEach(c => { codes[norm_(c.name)] = c; });
  const byCluster = {};
  log.forEach(r => {
    const c = byCluster[r.cluster] || (byCluster[r.cluster] = { name: r.clusterRaw, days: {}, people: {} });
    const d = c.days[r.date] || (c.days[r.date] = { present: 0, total: 0 });
    d.total++;
    if (r.status === 'Present') d.present++;
    const p = c.people[r.name] || (c.people[r.name] = { name: r.name, missed: [] });
    if (r.status === 'Absent') {
      p.missed.push(prettyDate_(r.date, 'EEE d MMM') + (r.raw[4] ? ' (left after ' + (r.raw[6] || 0) + ' min)' : ''));
    }
  });
  const keys = Object.keys(byCluster).sort((a, b) => (order.indexOf(a) + 1 || 99) - (order.indexOf(b) + 1 || 99) || a.localeCompare(b));

  const range = prettyDate_(monday, 'EEE d MMM') + ' to ' + prettyDate_(friday, 'EEE d MMM yyyy');
  const td = 'style="border:1px solid #e0e0e0;padding:6px 10px;vertical-align:top"';
  const th = 'style="border:1px solid #e0e0e0;padding:6px 10px;background:#f5f5f5;text-align:left"';
  let html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222">' +
    '<h2 style="margin:0 0 4px">Standup attendance</h2><div style="color:#666;margin-bottom:16px">' + range + '</div>';

  const summary = [];
  keys.forEach(k => {
    const c = byCluster[k];
    const days = Object.keys(c.days).sort();
    const held = days.length;
    const people = Object.keys(c.people).map(n => c.people[n]);
    const missers = people.filter(p => p.missed.length).sort((a, b) => b.missed.length - a.missed.length || a.name.localeCompare(b.name));
    const full = people.filter(p => !p.missed.length).map(p => p.name).sort();
    const repeat = missers.filter(p => p.missed.length >= 2).length;
    summary.push(c.name + ': ' + missers.length + ' of ' + people.length + ' missed at least one standup' + (repeat ? ', ' + repeat + ' missed 2 or more' : ''));

    const cfg = codes[k];
    html += '<h3 style="margin:24px 0 4px">' + c.name + '</h3>' +
      '<div style="color:#666;margin-bottom:8px">' + held + ' standup' + (held === 1 ? '' : 's') + ' held' +
      (cfg ? ' at ' + cfg.time + ' on meet.google.com/' + cfg.code : '') + '. ' +
      'People who joined each day: ' + days.map(d => prettyDate_(d, 'EEE d') + ': ' + c.days[d].present + ' of ' + c.days[d].total).join(', ') + '</div>';

    if (missers.length) {
      html += '<table style="border-collapse:collapse;margin-bottom:8px"><tr><th ' + th + '>Name</th><th ' + th + '>Missed</th><th ' + th + '>Dates missed</th></tr>' +
        missers.map(p => '<tr' + (p.missed.length >= 2 ? ' style="background:#fdecea"' : '') + '><td ' + td + '>' + p.name + '</td>' +
          '<td ' + td + '><b>' + p.missed.length + ' of ' + held + '</b></td><td ' + td + '>' + p.missed.join('<br>') + '</td></tr>').join('') +
        '</table>';
    } else {
      html += '<p>Everyone attended every standup.</p>';
    }
    if (full.length && missers.length) html += '<div style="color:#666">Attended every standup: ' + full.join(', ') + '</div>';
  });

  html += '<p style="color:#888;font-size:12px;margin-top:28px">Highlighted rows missed 2 or more standups. ' +
    'Joining for less than ' + SETTINGS.MIN_MINUTES_PRESENT + ' minutes counts as missed. ' +
    'Source: Google Meet attendance records. Every person\'s daily record is attached as a CSV.</p></div>';
  html = html.replace('<div style="color:#666;margin-bottom:16px">' + range + '</div>',
    '<div style="color:#666;margin-bottom:8px">' + range + '</div><ul style="margin:0 0 8px;padding-left:18px">' +
    summary.map(x => '<li>' + x + '</li>').join('') + '</ul>');

  const csvRows = [['Date', 'Cluster', 'Name', 'Status', 'Joined at', 'Minutes in call']].concat(
    log.slice().sort((a, b) => a.date.localeCompare(b.date) || a.clusterRaw.localeCompare(b.clusterRaw) || a.name.localeCompare(b.name))
      .map(r => [r.date, r.clusterRaw, r.name, r.status === 'Present' ? 'Joined' : 'Missed', r.raw[4] ? fmtTime_(r.raw[4]) : '', r.raw[6] === '' ? '' : r.raw[6]]));
  const csv = Utilities.newBlob(csvRows.map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\n'),
    'text/csv', 'standup-attendance-' + monday + '-to-' + friday + '.csv');

  return { subject: 'Standup attendance, ' + range, html: html, csv: csv };
}

/** "Raju" in Meet -> Raju Prajapati, when he is the only Raju in that cluster and nobody else claims the name. */
function matchFirstNames_(people, att) {
  const claimed = {};
  people.forEach(p => p.aliases.forEach(a => { claimed[a] = true; }));
  const byFirst = {};
  people.forEach(p => { const f = norm_(p.name).split(' ')[0]; (byFirst[f] = byFirst[f] || []).push(p); });
  Object.keys(att).forEach(k => {
    if (claimed[k] || k.indexOf(' ') !== -1 || !byFirst[k] || byFirst[k].length !== 1) return;
    byFirst[k][0].aliases.push(k);
  });
}

/* ------------------------------------------------------------- Meet API */

function meetFetch_(path, params) {
  const qs = Object.keys(params || {}).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  const res = UrlFetchApp.fetch('https://meet.googleapis.com/v2/' + path + (qs ? '?' + qs : ''), {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });
  return { code: res.getResponseCode(), text: res.getContentText() };
}

function meetList_(path, params, key) {
  const items = [];
  let pageToken = '';
  do {
    const r = meetFetch_(path, Object.assign({}, params, pageToken ? { pageToken: pageToken } : {}));
    if (r.code !== 200) throw new Error(explainMeetError_(r.code, r.text));
    const body = JSON.parse(r.text || '{}');
    (body[key] || []).forEach(x => items.push(x));
    pageToken = body.nextPageToken || '';
  } while (pageToken);
  return items;
}

function explainMeetError_(code, text) {
  const t = String(text);
  if (/SERVICE_DISABLED|has not been used in project|is disabled/i.test(t)) {
    return 'The Google Meet REST API is off in the Cloud project linked to this script. Enable it, or link the right project in Apps Script > Project Settings.';
  }
  if (/ACCESS_TOKEN_SCOPE_INSUFFICIENT|insufficient authentication scopes/i.test(t)) {
    return 'Missing Meet permission. Replace appsscript.json, then run Install / reset and approve.';
  }
  if (code === 401) return 'Sign-in expired. Run Install / reset and approve again.';
  if (code === 403) return 'Access refused. The script must be installed by the meeting organizer. ' + t.slice(0, 200);
  if (code === 400) return 'Google rejected the request. Check the Meet link in Clusters. ' + t.slice(0, 200);
  return 'Meet API error ' + code + ': ' + t.slice(0, 200);
}

/* -------------------------------------------------------------- helpers */

function roster_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.ROSTER);
  if (!sh || sh.getLastRow() < 2) throw new Error('Roster tab is empty. Add your team first.');
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Roster.length).getValues()
    .filter(r => String(r[0]).trim() || String(r[1]).trim())
    .map(r => {
      const fromEmail = nameFromEmail_(r[1]); // abhishek.arora@... -> Abhishek Arora
      const name = String(r[0]).trim() || fromEmail;
      const aliases = String(r[3] || '').split(',').map(norm_).filter(Boolean);
      aliases.push(norm_(name));
      if (fromEmail) aliases.push(norm_(fromEmail));
      return {
        name: name, cluster: norm_(r[2]), clusterRaw: String(r[2]).trim(),
        active: String(r[4]).trim().toUpperCase() !== 'N',
        aliases: aliases.filter((a, i) => aliases.indexOf(a) === i),
      };
    });
}

function readLog_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Log.length).getValues()
    .map(r => ({ date: dateCell_(r[0]), cluster: norm_(r[1]), clusterRaw: String(r[1]).trim(), name: String(r[2]),
      status: String(r[3]) === 'Late' ? 'Present' : String(r[3]), raw: r }));
}

/** Replaces existing rows for this date + cluster, so re-running a day is safe. */
function writeLog_(dateStr, cluster, rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LOG);
  const n = HEADERS.Log.length;
  const keep = readLog_().filter(r => !(r.date === dateStr && r.cluster === norm_(cluster)))
    .map(r => { r.raw[0] = r.date; return r.raw; });
  const all = keep.concat(rows).sort((a, b) => String(a[0]).localeCompare(String(b[0])) || String(a[1]).localeCompare(String(b[1])));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, n).clearContent();
  if (all.length) {
    sh.getRange(2, 1, all.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, all.length, n).setValues(all);
  }
}

function cleanupProps_(props) {
  const cutoff = shiftDate_(today_(), -14);
  Object.keys(props.getProperties()).forEach(k => {
    const m = k.match(/^(done|err)_(\d{4}-\d{2}-\d{2})/);
    if (m && m[2] < cutoff) props.deleteProperty(k);
  });
}

function tzOffset_(dateStr) { return Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), Session.getScriptTimeZone(), 'XXX'); }
function standupStart_(dateStr, hhmm) { return new Date(dateStr + 'T' + hhmm + ':00' + tzOffset_(dateStr)); }
function isWorkDay_(dateStr) { return SETTINGS.WORK_DAYS.indexOf(new Date(dateStr + 'T12:00:00Z').getUTCDay() || 7) !== -1; }
function mondayOf_(dateStr) { return shiftDate_(dateStr, 1 - (new Date(dateStr + 'T12:00:00Z').getUTCDay() || 7)); }
function addMinutes_(hhmm, mins) {
  const p = hhmm.split(':').map(Number), t = (p[0] * 60 + p[1] + mins) % 1440;
  return ('0' + Math.floor(t / 60)).slice(-2) + ':' + ('0' + (t % 60)).slice(-2);
}
function dateCell_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v).trim(); }
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function shiftDate_(dateStr, days) {
  const d = new Date(dateStr + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}
function nameFromEmail_(email) {
  const local = String(email || '').trim().split('@')[0];
  if (!local) return '';
  return local.split(/[._-]+/).filter(Boolean).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' ');
}
function prettyDate_(dateStr, fmt) { return Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), 'UTC', fmt); }
/** Log "Joined at" may come back as text "10:42" or as a time value. */
function fmtTime_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm') : String(v); }
function norm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
