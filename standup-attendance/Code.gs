/**
 * Standup attendance tracker for Google Meet, cluster by cluster.
 * Everything is managed in this Google Sheet. No Slack, no emails (except an error alert).
 *
 *   Clusters   each cluster's Meet link and standup time. Edit here to change times or add clusters.
 *   Roster     who belongs to which cluster
 *   Leave      approved leave (those days count as Excused, not Absent)
 *   Log        one row per person per standup (filled automatically)
 *   This Week  who missed standups this week, per cluster, most missed first (updates after every check)
 *   History    every finished week, saved each Monday morning
 *
 * The script must be installed by the Google account that ORGANIZES the standup meetings.
 */

/* ===================== SETTINGS (rarely need changing) ===================== */

const SETTINGS = {
  LATE_GRACE_MINUTES: 5,       // joined later than start + this = Late
  MIN_MINUTES_PRESENT: 3,      // stayed less than this = Absent
  CHECK_AFTER_MINUTES: 60,     // attendance is checked this long after each standup starts
  WORK_DAYS: [1, 2, 3, 4, 5],  // 1 = Mon ... 7 = Sun
  FLAG_ABSENCES_PER_WEEK: 2,   // highlighted red in This Week / History
  ADMIN_EMAIL: 'tejas.saharan@storydigital.in', // only gets an email if a check fails
};

/* ================= NO NEED TO EDIT BELOW HERE ================= */

const TAB = {
  CLUSTERS: 'Clusters', ROSTER: 'Roster', LEAVE: 'Leave', LOG: 'Log',
  WEEK: 'This Week', HISTORY: 'History', CHECK: 'Setup Check',
};
const HEADERS = {
  Clusters: ['Cluster', 'Meet link or code', 'Standup time (24h, e.g. 10:30)', 'Active (Y/N)'],
  Roster: ['Name', 'Email', 'Cluster', 'Meet display name(s), comma separated', 'Active (Y/N)'],
  Leave: ['Date (yyyy-mm-dd)', 'Name', 'Reason'],
  Log: ['Date', 'Cluster', 'Name', 'Status', 'Joined at', 'Minutes late', 'Minutes in call', 'Note'],
  History: ['Week of (Mon)', 'Cluster', 'Name', 'Days missed', 'Days late', 'Standups held', 'Missed on'],
};
const STARTER_CLUSTERS = [['Mcnroe', 'jha-iuhd-cmp', '14:15', 'Y']];
const WEEK_HEADER = ['Cluster', 'Name', 'Days missed', 'Days late', 'Standups held', 'Missed on'];
const RED = '#fbd5d5', YELLOW = '#fff0c2', WHITE = '#ffffff', GREEN = '#d9f2d9';

/* ----------------------------------------------------------------- menu */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Standup')
    .addItem('Check setup', 'checkSetup')
    .addSeparator()
    .addItem("Check today's standups now", 'checkTodayNow')
    .addItem('Re-check a past date…', 'recheckDatePrompt')
    .addItem('Re-check last 7 days', 'recheckLast7Days')
    .addItem('Refresh This Week', 'refreshThisWeekMenu')
    .addSeparator()
    .addItem('Install / reset (tabs + schedule)', 'setup')
    .addToUi();
}

/* ---------------------------------------------------------------- setup */

/** Creates missing tabs and the schedule. Safe to run again: it never deletes your data. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS[name]);
      sh.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });

  // Clusters tab: keep times/codes as plain text so Sheets does not turn "10:30" into a date.
  const cl = ss.getSheetByName(TAB.CLUSTERS);
  cl.getRange('B:C').setNumberFormat('@');
  if (cl.getLastRow() < 2) cl.getRange(2, 1, STARTER_CLUSTERS.length, 4).setValues(STARTER_CLUSTERS);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  const problems = [];
  try { ScriptApp.newTrigger('runScheduledChecks').timeBased().everyHours(1).create(); }
  catch (e) { problems.push('Hourly check: ' + e.message); }
  try {
    ScriptApp.newTrigger('closeWeek').timeBased().everyWeeks(1)
      .onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).create();
  } catch (e) { problems.push('Monday history save: ' + e.message); }
  if (problems.length) throw new Error('Setup could not finish:\n' + problems.join('\n'));

  refreshThisWeek_();
  ss.toast('Ready. Set each cluster\'s link and time in the Clusters tab, then Standup > Check setup.', 'Standup', 10);
}

/* ------------------------------------------------------------- clusters */

/** Active clusters from the Clusters tab. */
function clusters_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.CLUSTERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => r[0].trim() && r[3].trim().toUpperCase() !== 'N')
    .map(r => ({ name: r[0].trim(), raw: r[1].trim(), code: meetCode_(r[1]), rawTime: r[2].trim(), time: parseTime_(r[2]) }));
}

/** Accepts a full Meet link or just the code. */
function meetCode_(v) {
  const m = String(v || '').toLowerCase().match(/[a-z]{3}-[a-z]{4}-[a-z]{3}/);
  return m ? m[0] : '';
}

/** "10:30", "10:30:00", "9:05", "2:15 PM" -> "HH:MM" (24h). Returns '' if unreadable. */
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

/** Tests every connection and writes PASS / FAIL / WARN lines to the "Setup Check" tab. */
function checkSetup() {
  const out = [];
  const add = (status, item, detail) => { out.push([status, item, detail || '']); console.log(status + ' | ' + item + ' | ' + (detail || '')); };
  const ss = SpreadsheetApp.getActive();

  add('INFO', 'Running as', Session.getEffectiveUser().getEmail() + ' (must be the organizer of each standup meeting)');
  add('INFO', 'Time zone', Session.getScriptTimeZone() + ' (change it in appsscript.json if wrong)');

  // 1. Tabs
  Object.keys(HEADERS).forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return add('FAIL', 'Tab "' + name + '"', 'Missing. Run Standup > Install / reset.');
    const got = sh.getRange(1, 1, 1, HEADERS[name].length).getValues()[0].map(norm_);
    if (got.join('|') !== HEADERS[name].map(norm_).join('|')) {
      return add('FAIL', 'Tab "' + name + '"', 'Columns do not match. Expected: ' + HEADERS[name].join(' | ') +
        '. Rename or delete this tab, run Install / reset, and copy your data back.');
    }
    add('PASS', 'Tab "' + name + '"', 'Columns OK');
  });

  // 2. Meet API
  const probe = meetFetch_('conferenceRecords', { pageSize: 1 });
  if (probe.code === 200) add('PASS', 'Google Meet API', 'Connected. Cloud project is linked and the API is on.');
  else { add('FAIL', 'Google Meet API', explainMeetError_(probe.code, probe.text)); return finishCheck_(out); }

  // 3. Clusters
  const list = clusters_();
  if (!list.length) add('FAIL', 'Clusters', 'No active clusters in the Clusters tab.');
  let roster = [];
  try { roster = roster_(); } catch (e) { add('FAIL', 'Roster', e.message); }

  const known = {};
  list.forEach(c => {
    known[norm_(c.name)] = true;
    const label = 'Cluster "' + c.name + '"';
    if (!c.code) add('FAIL', label + ': Meet link', '"' + c.raw + '" has no Meet code. Paste the standup link, e.g. meet.google.com/abc-defg-hij');
    else add('PASS', label + ': Meet link', c.code);
    if (!c.time) add('FAIL', label + ': standup time', '"' + c.rawTime + '" is not a time. Use 24h, e.g. 10:30');
    else add('PASS', label + ': standup time', c.time + '. Attendance is checked from about ' + addMinutes_(c.time, SETTINGS.CHECK_AFTER_MINUTES) + '.');

    const people = roster.filter(p => p.cluster === norm_(c.name));
    const active = people.filter(p => p.active);
    if (!active.length) add('FAIL', label + ': roster', 'Nobody in Roster with Cluster = "' + c.name + '" and Active = Y.');
    else add('PASS', label + ': roster', active.length + ' active people');
    if (!c.code) return;

    let records;
    try {
      records = meetList_('conferenceRecords', {
        filter: 'space.meeting_code = "' + c.code + '" AND start_time >= "' + new Date(Date.now() - 14 * 86400000).toISOString() + '"',
      }, 'conferenceRecords');
    } catch (e) { return add('FAIL', label + ': meeting history', e.message); }
    if (!records.length) {
      return add('WARN', label + ': meeting history', 'No calls on this link in the last 14 days are visible to ' +
        Session.getEffectiveUser().getEmail() + '. Either nobody has joined it yet, or this account is not the organizer.');
    }
    records.sort((a, b) => new Date(b.startTime) - new Date(a.startTime));
    add('PASS', label + ': meeting history', records.length + ' call(s) in the last 14 days. Latest: ' +
      Utilities.formatDate(new Date(records[0].startTime), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));

    let att = {}, used = null;
    for (let i = 0; i < records.length && !used; i++) {
      att = attendeesFromRecords_([records[i]]);
      if (Object.keys(att).length) used = records[i];
    }
    if (!used) return add('WARN', label + ': latest call', 'Google has no participant list for these calls yet. Run Check setup again later.');
    const names = {};
    people.forEach(p => p.aliases.forEach(a => { names[a] = true; }));
    const unknown = Object.keys(att).filter(k => !names[k]).map(k => att[k].name);
    add(unknown.length ? 'WARN' : 'PASS', label + ': names in latest call',
      unknown.length ? 'Not on Roster: ' + unknown.join(', ') + '. If any is a team member, add that name to their "Meet display name(s)".'
        : 'Everyone in the latest call matched the Roster.');
  });

  // Roster rows pointing at a cluster that is not in the Clusters tab (usually a typo)
  const orphan = {};
  roster.filter(p => p.active && !known[p.cluster]).forEach(p => { orphan[p.clusterRaw || '(blank)'] = (orphan[p.clusterRaw || '(blank)'] || 0) + 1; });
  Object.keys(orphan).forEach(k => add('WARN', 'Roster cluster "' + k + '"', orphan[k] + ' active people are in a cluster that is not in the Clusters tab (or it is set to N). They are not tracked.'));

  // 4. Schedule
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  [['runScheduledChecks', 'Checks every hour, after each standup'], ['closeWeek', 'Saves last week to History every Monday morning']].forEach(([fn, what]) => {
    add(handlers.indexOf(fn) === -1 ? 'FAIL' : 'PASS', 'Schedule: ' + fn, handlers.indexOf(fn) === -1 ? 'Not scheduled. Run Standup > Install / reset.' : what);
  });
  const extra = handlers.filter(h => h !== 'runScheduledChecks' && h !== 'closeWeek');
  if (extra.length) add('WARN', 'Schedule: old triggers', 'Found ' + extra.join(', ') + '. Run Install / reset to remove them.');

  finishCheck_(out);
}

function finishCheck_(rows) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TAB.CHECK) || ss.insertSheet(TAB.CHECK);
  sh.clear();
  sh.getRange(1, 1).setValue('Setup check, ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')).setFontWeight('bold');
  sh.getRange(2, 1, 1, 3).setValues([['Result', 'Item', 'Detail']]).setFontWeight('bold');
  sh.getRange(3, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
  const colors = { PASS: GREEN, FAIL: RED, WARN: YELLOW, INFO: WHITE };
  sh.getRange(3, 1, rows.length, 1).setBackgrounds(rows.map(r => [colors[r[0]] || WHITE]));
  sh.setColumnWidth(1, 70); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 700);
  sh.getRange(3, 3, rows.length, 1).setWrap(true);
  sh.activate();
  const fails = rows.filter(r => r[0] === 'FAIL').length;
  ss.toast(fails ? fails + ' problem(s) found. See the Setup Check tab.' : 'All good.', 'Standup setup check', 10);
}

/* --------------------------------------------------------------- checks */

/**
 * Runs every hour. For each cluster, once its standup started CHECK_AFTER_MINUTES ago,
 * it checks attendance once for the day. Changing a time in the Clusters tab just works.
 */
function runScheduledChecks() {
  const date = today_();
  if (!isWorkDay_(date)) return;
  const props = PropertiesService.getScriptProperties();
  const now = new Date();
  const errors = [];
  let changed = false;

  clusters_().forEach(c => {
    const doneKey = 'done_' + date + '_' + norm_(c.name);
    if (props.getProperty(doneKey) || !c.code || !c.time) return;
    if (now < new Date(standupStart_(date, c.time).getTime() + SETTINGS.CHECK_AFTER_MINUTES * 60000)) return;
    try { checkClusterDate_(c, date); props.setProperty(doneKey, '1'); changed = true; }
    catch (e) { errors.push(c.name + ': ' + e.message); }
  });

  if (changed) refreshThisWeek_();
  if (errors.length && !props.getProperty('err_' + date)) {
    props.setProperty('err_' + date, '1'); // at most one alert email per day
    MailApp.sendEmail(SETTINGS.ADMIN_EMAIL || Session.getEffectiveUser().getEmail(), 'Standup tracker error',
      'Attendance check failed on ' + date + ':\n\n' + errors.join('\n\n') +
      '\n\nOpen the sheet and run Standup > Check setup.\n' + SpreadsheetApp.getActive().getUrl());
  }
}

/** Menu: check today right away for every cluster whose standup has started. */
function checkTodayNow() {
  const date = today_();
  const now = new Date();
  const done = [], skipped = [];
  clusters_().forEach(c => {
    if (!c.code || !c.time) return skipped.push(c.name + ' (fix its link/time)');
    if (now < standupStart_(date, c.time)) return skipped.push(c.name + ' (starts at ' + c.time + ')');
    checkClusterDate_(c, date);
    done.push(c.name);
  });
  refreshThisWeek_();
  SpreadsheetApp.getActive().toast((done.length ? 'Checked: ' + done.join(', ') + '. ' : '') +
    (skipped.length ? 'Skipped: ' + skipped.join(', ') : ''), 'Standup', 10);
}

function recheckLast7Days() {
  for (let i = 7; i >= 0; i--) runForDate_(shiftDate_(today_(), -i));
  refreshThisWeek_();
  SpreadsheetApp.getActive().toast('Last 7 days re-checked. See the Log and This Week tabs.', 'Standup', 8);
}

function recheckDatePrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Re-check a date', 'Date (yyyy-mm-dd). Meet keeps records for about 30 days.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const d = r.getResponseText().trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return ui.alert('Please use the format yyyy-mm-dd, e.g. 2026-12-03');
  runForDate_(d);
  refreshThisWeek_();
  SpreadsheetApp.getActive().toast(d + ' re-checked. See the Log tab.', 'Standup', 8);
}

/** Checks every active cluster for one date. Errors are collected and shown together. */
function runForDate_(dateStr) {
  if (!isWorkDay_(dateStr)) return;
  const errors = [];
  clusters_().forEach(c => {
    if (!c.code || !c.time) return errors.push(c.name + ': fix its Meet link / time in the Clusters tab');
    try { checkClusterDate_(c, dateStr); } catch (e) { errors.push(c.name + ': ' + e.message); }
  });
  if (errors.length) throw new Error('Check failed for ' + dateStr + ':\n' + errors.join('\n'));
}

function checkClusterDate_(c, dateStr) {
  const tz = Session.getScriptTimeZone();
  const off = tzOffset_(dateStr);
  const dayStart = new Date(dateStr + 'T00:00:00' + off);
  const dayEnd = new Date(dayStart.getTime() + 86400000);
  const standupStart = standupStart_(dateStr, c.time);
  const lateAfter = new Date(standupStart.getTime() + SETTINGS.LATE_GRACE_MINUTES * 60000);

  const people = roster_().filter(p => p.cluster === norm_(c.name));
  if (!people.some(p => p.active)) throw new Error('No active people in Roster for cluster ' + c.name);

  const records = meetList_('conferenceRecords', {
    filter: 'space.meeting_code = "' + c.code + '"' +
      ' AND start_time >= "' + dayStart.toISOString() + '"' +
      ' AND start_time < "' + dayEnd.toISOString() + '"',
  }, 'conferenceRecords');

  if (!records.length) {
    return writeLog_(dateStr, c.name, [[dateStr, c.name, '(everyone)', 'No meeting', '', '', '', 'No standup found on this link']]);
  }

  const att = attendeesFromRecords_(records);
  const onLeave = leaveFor_(dateStr);
  const known = {};
  const rows = [];

  people.forEach(p => {
    p.aliases.forEach(a => { known[a] = true; });
    if (!p.active) return; // inactive = recognised but not tracked (e.g. the organizer)

    const hits = p.aliases.map(a => att[a]).filter(Boolean);
    const earliest = hits.length ? new Date(Math.min.apply(null, hits.map(h => h.earliest.getTime()))) : null;
    const minutes = hits.reduce((s, h) => s + h.minutes, 0);

    let status, note = '';
    if (onLeave[norm_(p.name)]) { status = 'Excused'; note = onLeave[norm_(p.name)]; }
    else if (!earliest) status = 'Absent';
    else if (minutes < SETTINGS.MIN_MINUTES_PRESENT) { status = 'Absent'; note = 'Only stayed ' + minutes + ' min'; }
    else if (earliest > lateAfter) status = 'Late';
    else status = 'Present';

    rows.push([dateStr, c.name, p.name, status,
      earliest ? Utilities.formatDate(earliest, tz, 'HH:mm') : '',
      status === 'Late' ? Math.round((earliest - standupStart) / 60000) : '',
      earliest ? minutes : '', note]);
  });

  Object.keys(att).filter(k => !known[k]).forEach(k => {
    rows.push([dateStr, c.name, att[k].name, 'Unmatched', Utilities.formatDate(att[k].earliest, tz, 'HH:mm'), '',
      att[k].minutes, 'Not on Roster. If this is a team member, add this name to their "Meet display name(s)".']);
  });

  writeLog_(dateStr, c.name, rows);
}

/** Attendees across one or more calls, keyed by normalized display name. */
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

/* ------------------------------------------------- This Week and History */

/** Per cluster: who missed / was late between two dates, most missed first. */
function summarize_(from, to) {
  const log = readLog_().filter(r => r.date >= from && r.date <= to);
  const byCluster = {};
  log.forEach(r => {
    if (r.status === 'Unmatched') return;
    const c = byCluster[r.cluster] || (byCluster[r.cluster] = { cluster: r.clusterRaw, days: {}, people: {} });
    if (r.status === 'No meeting') return;
    c.days[r.date] = true;
    const p = c.people[r.name] || (c.people[r.name] = { name: r.name, missed: 0, late: 0, dates: [] });
    if (r.status === 'Absent') { p.missed++; p.dates.push(r.date); }
    if (r.status === 'Late') p.late++;
  });
  return Object.keys(byCluster).sort().map(k => {
    const c = byCluster[k];
    const people = Object.keys(c.people).map(n => c.people[n])
      .sort((a, b) => b.missed - a.missed || b.late - a.late || a.name.localeCompare(b.name));
    return { cluster: c.cluster, held: Object.keys(c.days).length, people: people };
  });
}

function refreshThisWeekMenu() {
  refreshThisWeek_();
  SpreadsheetApp.getActive().getSheetByName(TAB.WEEK).activate();
}

/** Rewrites the This Week tab: Monday to today, every cluster, most missed first. */
function refreshThisWeek_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TAB.WEEK) || ss.insertSheet(TAB.WEEK);
  const to = today_();
  const from = mondayOf_(to);
  const summary = summarize_(from, to);

  if (sh.getFilter()) sh.getFilter().remove();
  sh.clear();
  sh.getRange(1, 1).setValue('This week: ' + prettyDate_(from, 'EEE d MMM') + ' to ' + prettyDate_(to, 'EEE d MMM') +
    '   (updated ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'd MMM, HH:mm') + ')').setFontWeight('bold');
  sh.getRange(2, 1).setValue('Most missed at the top of each cluster. Red = missed ' + SETTINGS.FLAG_ABSENCES_PER_WEEK +
    '+ standups, yellow = missed 1 or was late. Daily detail is in the Log tab.').setFontColor('#666666');
  sh.getRange(4, 1, 1, WEEK_HEADER.length).setValues([WEEK_HEADER]).setFontWeight('bold');
  sh.setFrozenRows(4);

  const rows = [], colors = [];
  summary.forEach(c => c.people.forEach(p => {
    rows.push([c.cluster, p.name, p.missed, p.late, c.held, p.dates.map(d => prettyDate_(d, 'EEE d')).join(', ')]);
    const color = p.missed >= SETTINGS.FLAG_ABSENCES_PER_WEEK ? RED : (p.missed || p.late) ? YELLOW : WHITE;
    colors.push(WEEK_HEADER.map(() => color));
  }));
  if (rows.length) {
    sh.getRange(5, 1, rows.length, WEEK_HEADER.length).setValues(rows).setBackgrounds(colors);
    sh.getRange(4, 1, rows.length + 1, WEEK_HEADER.length).createFilter(); // filter by cluster from the header
  } else {
    sh.getRange(5, 1).setValue('No standups checked yet this week.');
  }
  sh.setColumnWidth(1, 120); sh.setColumnWidth(2, 200); sh.setColumnWidth(6, 260);
}

/** Runs every Monday morning: saves last week's summary to History, then starts a fresh This Week. */
function closeWeek() {
  const lastMonday = shiftDate_(mondayOf_(today_()), -7);
  saveWeekToHistory_(lastMonday);
  refreshThisWeek_();

  // Housekeeping: forget "already checked" markers older than two weeks.
  const props = PropertiesService.getScriptProperties();
  const cutoff = shiftDate_(today_(), -14);
  Object.keys(props.getProperties()).forEach(k => {
    const m = k.match(/^(done|err)_(\d{4}-\d{2}-\d{2})/);
    if (m && m[2] < cutoff) props.deleteProperty(k);
  });
}

function saveWeekToHistory_(monday) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.HISTORY);
  const summary = summarize_(monday, shiftDate_(monday, 6));
  const n = HEADERS.History.length;

  // Replace that week if it was saved before, keep everything else.
  const keep = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, n).getValues().map(r => { r[0] = dateCell_(r[0]); return r; }).filter(r => r[0] !== monday)
    : [];
  const fresh = [];
  summary.forEach(c => c.people.filter(p => p.missed || p.late).forEach(p => {
    fresh.push([monday, c.cluster, p.name, p.missed, p.late, c.held, p.dates.map(d => prettyDate_(d, 'EEE d')).join(', ')]);
  }));
  const all = fresh.concat(keep); // newest week on top
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, n).clearContent().setBackground(WHITE);
  if (all.length) {
    sh.getRange(2, 1, all.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, all.length, n).setValues(all)
      .setBackgrounds(all.map(r => HEADERS.History.map(() => r[3] >= SETTINGS.FLAG_ABSENCES_PER_WEEK ? RED : WHITE)));
  }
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

/** Turns a Meet API error into a plain instruction. */
function explainMeetError_(code, text) {
  const t = String(text);
  const proj = (t.match(/project[s]?[ /](\d{6,})/) || [])[1];
  if (/SERVICE_DISABLED|has not been used in project|is disabled/i.test(t)) {
    return 'The Google Meet REST API is OFF in the Cloud project this script uses' + (proj ? ' (project number ' + proj + ')' : '') +
      '. Enable it there, or in Apps Script > Project Settings > Google Cloud Platform (GCP) Project, switch to the project where you enabled it.';
  }
  if (/ACCESS_TOKEN_SCOPE_INSUFFICIENT|insufficient authentication scopes/i.test(t)) {
    return 'The script does not have Meet permission. Replace appsscript.json with the one provided, then run Install / reset and approve.';
  }
  if (code === 401) return 'Sign-in expired. Run Standup > Install / reset and approve the permissions again.';
  if (code === 403) return 'Google refused access (403). The script must be installed by the meeting organizer. Raw error: ' + t.slice(0, 300);
  if (code === 400) return 'Google rejected the request (400). Check the Meet link in the Clusters tab. Raw error: ' + t.slice(0, 300);
  return 'Meet API error ' + code + ': ' + t.slice(0, 300);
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
        name: name,
        cluster: norm_(r[2]),
        clusterRaw: String(r[2]).trim(),
        active: String(r[4]).trim().toUpperCase() !== 'N',
        aliases: aliases.filter((a, i) => aliases.indexOf(a) === i),
      };
    });
}

function leaveFor_(dateStr) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LEAVE);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
    if (dateCell_(r[0]) === dateStr && r[1]) out[norm_(r[1])] = 'On leave' + (r[2] ? ': ' + r[2] : '');
  });
  return out;
}

function readLog_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Log.length).getValues()
    .map(r => ({ date: dateCell_(r[0]), cluster: norm_(r[1]), clusterRaw: String(r[1]).trim(), name: String(r[2]), status: String(r[3]), raw: r }));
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

function tzOffset_(dateStr) { return Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), Session.getScriptTimeZone(), 'XXX'); }
function standupStart_(dateStr, hhmm) { return new Date(dateStr + 'T' + hhmm + ':00' + tzOffset_(dateStr)); }
function isWorkDay_(dateStr) {
  const wd = new Date(dateStr + 'T12:00:00Z').getUTCDay() || 7;
  return SETTINGS.WORK_DAYS.indexOf(wd) !== -1;
}
function mondayOf_(dateStr) { return shiftDate_(dateStr, 1 - (new Date(dateStr + 'T12:00:00Z').getUTCDay() || 7)); }
function addMinutes_(hhmm, mins) {
  const p = hhmm.split(':').map(Number);
  const t = (p[0] * 60 + p[1] + mins) % 1440;
  return ('0' + Math.floor(t / 60)).slice(-2) + ':' + ('0' + (t % 60)).slice(-2);
}
function dateCell_(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v).trim();
}
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function shiftDate_(dateStr, days) {
  const d = new Date(dateStr + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}
function prettyDate_(dateStr, fmt) { return Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), 'UTC', fmt); }
function nameFromEmail_(email) {
  const local = String(email || '').trim().split('@')[0];
  if (!local) return '';
  return local.split(/[._-]+/).filter(Boolean).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' ');
}
function norm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
