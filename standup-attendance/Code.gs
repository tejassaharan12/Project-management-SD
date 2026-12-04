/**
 * Standup attendance tracker for Google Meet, cluster by cluster.
 *
 * Every weekday: checks who joined each cluster's standup and logs
 * Present / Late / Absent / Excused per person (Log tab).
 * Every week: emails each cluster's report to that cluster's recipients.
 *
 * Use the "Standup" menu in the sheet. Start with "Check setup".
 * The script must be installed by the Google account that ORGANIZES the standups.
 */

/* ===================== EDIT THIS PART ===================== */

const CLUSTERS = {
  Mcnroe: {
    MEETING_CODE: 'jha-iuhd-cmp',                 // from the Meet link: meet.google.com/abc-defg-hij
    STANDUP_TIME: '14:15',                        // 24h, in the time zone set in appsscript.json
    REPORT_RECIPIENTS: ['tejas.saharan@storydigital.in'],  // weekly email. Set to [] to turn it off
  },
  // When the pilot works, add the next cluster here, e.g.
  // ClusterB: { MEETING_CODE: 'xxx-xxxx-xxx', STANDUP_TIME: '10:30', REPORT_RECIPIENTS: ['...'] },
};

const SETTINGS = {
  LATE_GRACE_MINUTES: 5,       // joined later than start + this = Late
  MIN_MINUTES_PRESENT: 3,      // stayed less than this = Absent
  DAILY_CHECK_HOUR: 15,        // when the daily check runs (after every standup has ended)
  WORK_DAYS: [1, 2, 3, 4, 5],  // 1 = Mon ... 7 = Sun
  REPORT_WEEKDAY: 'FRIDAY',
  REPORT_HOUR: 18,
  FLAG_ABSENCES_PER_WEEK: 2,   // highlight people with this many absences or more
  SLACK_DAILY: true,           // post "who didn't join today" after each daily check
  SLACK_WEEKLY: true,          // post the cluster-wise weekly summary on REPORT_WEEKDAY
  ADMIN_EMAIL: 'tejas.saharan@storydigital.in',// gets an email if a daily check fails. Blank = the script owner
};

/* ================ NO NEED TO EDIT BELOW HERE ================ */

const TAB = { ROSTER: 'Roster', LEAVE: 'Leave', LOG: 'Log', CHECK: 'Setup Check' };
const HEADERS = {
  Roster: ['Name', 'Email', 'Cluster', 'Meet display name(s), comma separated', 'Active (Y/N)'],
  Leave: ['Date (yyyy-mm-dd)', 'Name', 'Reason'],
  Log: ['Date', 'Cluster', 'Name', 'Status', 'Joined at', 'Minutes late', 'Minutes in call', 'Note'],
};
const PLACEHOLDER_CODE = 'abc-defg-hij';
const PLACEHOLDER_EMAIL = 'manager@yourcompany.com';

/* ----------------------------------------------------------------- menu */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Standup')
    .addItem('Check setup', 'checkSetup')
    .addSeparator()
    .addItem("Run today's check now", 'runDailyCheck')
    .addItem('Re-check a past date…', 'recheckDatePrompt')
    .addItem('Re-check last 7 days', 'recheckLast7Days')
    .addItem('Send weekly report now', 'sendWeeklyReport')
    .addItem('Set Slack webhook…', 'setSlackWebhookPrompt')
    .addItem('Send test Slack message', 'testSlack')
    .addSeparator()
    .addItem('Install / reset (tabs + schedule)', 'setup')
    .addToUi();
}

/* ---------------------------------------------------------------- setup */

/** Creates the tabs and the daily + weekly schedule. Safe to run again. */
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

  // Removes every old trigger in this project, including any from an earlier script.
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  const problems = [];
  try {
    ScriptApp.newTrigger('runDailyCheck').timeBased().everyDays(1).atHour(SETTINGS.DAILY_CHECK_HOUR).create();
  } catch (e) { problems.push('Daily check schedule: ' + e.message); }
  try {
    ScriptApp.newTrigger('sendWeeklyReport').timeBased().everyWeeks(1)
      .onWeekDay(ScriptApp.WeekDay[SETTINGS.REPORT_WEEKDAY]).atHour(SETTINGS.REPORT_HOUR).create();
  } catch (e) { problems.push('Weekly report schedule: ' + e.message); }

  if (problems.length) throw new Error('Setup could not finish:\n' + problems.join('\n'));
  ss.toast('Tabs and schedule are ready. Next: fill in Roster, then Standup > Check setup.', 'Standup', 10);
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
    const got = sh.getRange(1, 1, 1, HEADERS[name].length).getValues()[0].map(v => norm_(v));
    const want = HEADERS[name].map(norm_);
    if (got.join('|') !== want.join('|')) {
      return add('FAIL', 'Tab "' + name + '"', 'Columns do not match (likely left over from the old script). ' +
        'Rename or delete this tab, run Install / reset, and copy your data back. Expected: ' + HEADERS[name].join(' | '));
    }
    add('PASS', 'Tab "' + name + '"', 'Columns OK');
  });

  // 2. Meet API connection
  const probe = meetFetch_('conferenceRecords', { pageSize: 1 });
  if (probe.code === 200) add('PASS', 'Google Meet API', 'Connected. Cloud project is linked and the API is on.');
  else {
    add('FAIL', 'Google Meet API', explainMeetError_(probe.code, probe.text));
    return finishCheck_(out);
  }

  // 3. Each cluster
  let roster = [];
  try { roster = roster_(); } catch (e) { add('FAIL', 'Roster', e.message); }

  Object.keys(CLUSTERS).forEach(c => {
    const cfg = CLUSTERS[c];
    const label = 'Cluster "' + c + '"';

    if (!/^[a-z]{3}-[a-z]{4}-[a-z]{3}$/.test(cfg.MEETING_CODE) || cfg.MEETING_CODE === PLACEHOLDER_CODE) {
      add('FAIL', label + ': meeting code', '"' + cfg.MEETING_CODE + '" is not a real Meet code. Copy the xxx-xxxx-xxx part of the standup link.');
    } else add('PASS', label + ': meeting code', cfg.MEETING_CODE);

    if (!/^\d{1,2}:\d{2}$/.test(cfg.STANDUP_TIME)) add('FAIL', label + ': standup time', 'Use HH:MM, e.g. 10:00');
    else add('PASS', label + ': standup time', cfg.STANDUP_TIME);

    const mails = cfg.REPORT_RECIPIENTS || [];
    const badMail = mails.filter(e => e === PLACEHOLDER_EMAIL || !/^\S+@\S+\.\S+$/.test(e));
    if (badMail.length) add('FAIL', label + ': report email', 'Not a real address: ' + badMail.join(', '));
    else if (mails.length) add('PASS', label + ': report email', mails.join(', '));
    else add('INFO', label + ': report email', 'Off (REPORT_RECIPIENTS is empty)');


    const people = roster.filter(p => p.cluster === norm_(c));
    const active = people.filter(p => p.active);
    if (!active.length) add('FAIL', label + ': roster', 'Nobody in Roster with Cluster = "' + c + '" and Active = Y.');
    else add('PASS', label + ': roster', active.length + ' active people: ' + active.map(p => p.name).join(', '));

    // Can we actually see this meeting's attendance?
    if (cfg.MEETING_CODE === PLACEHOLDER_CODE) return;
    const since = new Date(Date.now() - 14 * 86400000);
    let records;
    try {
      records = meetList_('conferenceRecords', {
        filter: 'space.meeting_code = "' + cfg.MEETING_CODE + '" AND start_time >= "' + since.toISOString() + '"',
      }, 'conferenceRecords');
    } catch (e) { return add('FAIL', label + ': meeting history', e.message); }

    if (!records.length) {
      return add('WARN', label + ': meeting history', 'No calls on this link in the last 14 days are visible to ' +
        Session.getEffectiveUser().getEmail() + '. Either the code is wrong, nobody has joined it yet, ' +
        'or this account is not the organizer. Attendance can only be read by the organizer.');
    }
    records.sort((a, b) => new Date(b.startTime) - new Date(a.startTime));
    add('PASS', label + ': meeting history', records.length + ' call(s) in the last 14 days. Latest: ' +
      Utilities.formatDate(new Date(records[0].startTime), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));

    // Dry run on the latest call that has participant data: who would match the roster, who would not.
    let att = {}, used = null;
    for (let i = 0; i < records.length && !used; i++) {
      att = attendeesFromRecords_([records[i]]);
      if (Object.keys(att).length) used = records[i];
    }
    if (!used) {
      return add('WARN', label + ': latest call', 'Google has no participant list for these calls yet. ' +
        'This usually fills in within a few minutes of a call ending. Run Check setup again later.');
    }
    add('INFO', label + ': call used for dry run', Utilities.formatDate(new Date(used.startTime), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') +
      '. People in it: ' + Object.keys(att).map(k => att[k].name + ' (' + att[k].minutes + ' min)').join(', '));
    const known = {};
    people.forEach(p => p.aliases.forEach(a => { known[a] = p; }));
    const matched = active.filter(p => p.aliases.some(a => att[a])).map(p => p.name);
    const missing = active.filter(p => !p.aliases.some(a => att[a])).map(p => p.name);
    const unknown = Object.keys(att).filter(k => !known[k]).map(k => att[k].name);
    add('INFO', label + ': latest call, matched', matched.join(', ') || '(none)');
    add('INFO', label + ': latest call, not seen', missing.join(', ') || '(none)');
    add(unknown.length ? 'WARN' : 'PASS', label + ': latest call, unknown names',
      unknown.length ? unknown.join(', ') + '. If any of these is a team member, add the name to their "Meet display name(s)" column.' : 'Every participant matched the roster.');
  });

  // 4. Slack
  if (slackUrl_()) add('PASS', 'Slack', 'Webhook saved. Daily post: ' + (SETTINGS.SLACK_DAILY ? 'on' : 'off') +
    ', weekly post: ' + (SETTINGS.SLACK_WEEKLY ? 'on' : 'off') + '. Use Send test Slack message to confirm.');
  else add('WARN', 'Slack', 'No webhook saved. Use Standup > Set Slack webhook…');

  // 5. Schedule
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  ['runDailyCheck', 'sendWeeklyReport'].forEach(fn => {
    if (handlers.indexOf(fn) === -1) add('FAIL', 'Schedule: ' + fn, 'Not scheduled. Run Standup > Install / reset.');
    else add('PASS', 'Schedule: ' + fn, fn === 'runDailyCheck'
      ? 'Daily around ' + SETTINGS.DAILY_CHECK_HOUR + ':00'
      : SETTINGS.REPORT_WEEKDAY + ' around ' + SETTINGS.REPORT_HOUR + ':00');
  });
  const extra = handlers.filter(h => h !== 'runDailyCheck' && h !== 'sendWeeklyReport');
  if (extra.length) add('WARN', 'Schedule: old triggers', 'Found ' + extra.join(', ') + ' (probably the old script). Run Install / reset to remove them.');

  finishCheck_(out);
}

function finishCheck_(rows) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TAB.CHECK) || ss.insertSheet(TAB.CHECK);
  sh.clear();
  sh.getRange(1, 1).setValue('Setup check, ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')).setFontWeight('bold');
  sh.getRange(2, 1, 1, 3).setValues([['Result', 'Item', 'Detail']]).setFontWeight('bold');
  sh.getRange(3, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
  const colors = { PASS: '#d9f2d9', FAIL: '#fbd5d5', WARN: '#fff0c2', INFO: '#ffffff' };
  sh.getRange(3, 1, rows.length, 1).setBackgrounds(rows.map(r => [colors[r[0]] || '#ffffff']));
  sh.setColumnWidth(1, 70); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 700);
  sh.getRange(3, 3, rows.length, 1).setWrap(true);
  sh.activate();
  const fails = rows.filter(r => r[0] === 'FAIL').length;
  ss.toast(fails ? fails + ' problem(s) found. See the Setup Check tab.' : 'All good.', 'Standup setup check', 10);
}

/* ---------------------------------------------------------- daily check */

function runDailyCheck() {
  const date = today_();
  runForDate_(date);
  if (SETTINGS.SLACK_DAILY && slackUrl_()) postDailySlack_(date);
}

/** Slack: who didn't join today, one short message per cluster. Skips days with no standup. */
function postDailySlack_(dateStr) {
  const log = readLog_().filter(r => r.date === dateStr);
  Object.keys(CLUSTERS).forEach(c => {
    const rows = log.filter(r => r.cluster === norm_(c));
    if (!rows.length || rows.some(r => r.status === 'No meeting')) return;
    const tracked = rows.filter(r => ['Present', 'Late', 'Absent', 'Excused'].indexOf(r.status) !== -1);
    const missed = tracked.filter(r => r.status === 'Absent').map(r => r.name).sort();
    const day = prettyDate_(dateStr, 'EEE d MMM');
    postSlack_(slackUrl_(), missed.length
      ? '*' + c + ' standup, ' + day + '*\n:x: Didn\'t join (' + missed.length + ' of ' + tracked.length + '):\n' + missed.map(n => '• ' + n).join('\n')
      : '*' + c + ' standup, ' + day + '*\n:white_check_mark: Everyone joined.');
  });
}

function recheckLast7Days() {
  for (let i = 7; i >= 0; i--) runForDate_(shiftDate_(today_(), -i), true);
  SpreadsheetApp.getActive().toast('Last 7 days re-checked. See the Log tab.', 'Standup', 8);
}

function recheckDatePrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Re-check a date', 'Date (yyyy-mm-dd). Meet keeps records for about 30 days.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const d = r.getResponseText().trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return ui.alert('Please use the format yyyy-mm-dd, e.g. 2026-12-03');
  runForDate_(d);
  SpreadsheetApp.getActive().toast(d + ' re-checked. See the Log tab.', 'Standup', 8);
}

function runForDate_(dateStr, quiet) {
  const errors = [];
  Object.keys(CLUSTERS).forEach(c => {
    try { checkClusterDate_(c, dateStr); } catch (e) { errors.push(c + ': ' + e.message); }
  });
  if (!errors.length) return;
  const msg = 'Standup attendance check failed for ' + dateStr + ':\n\n' + errors.join('\n\n') +
    '\n\nOpen the sheet and run Standup > Check setup.\n' + SpreadsheetApp.getActive().getUrl();
  if (!quiet) MailApp.sendEmail(SETTINGS.ADMIN_EMAIL || Session.getEffectiveUser().getEmail(), 'Standup tracker error', msg);
  throw new Error(msg);
}

function checkClusterDate_(cluster, dateStr) {
  const cfg = CLUSTERS[cluster];
  const tz = Session.getScriptTimeZone();
  const off = Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), tz, 'XXX');
  const weekday = Number(Utilities.formatDate(new Date(dateStr + 'T12:00:00' + off), tz, 'u'));
  if (SETTINGS.WORK_DAYS.indexOf(weekday) === -1) return;

  const dayStart = new Date(dateStr + 'T00:00:00' + off);
  const dayEnd = new Date(dayStart.getTime() + 86400000);
  const standupStart = new Date(dateStr + 'T' + pad_(cfg.STANDUP_TIME) + ':00' + off);
  const lateAfter = new Date(standupStart.getTime() + SETTINGS.LATE_GRACE_MINUTES * 60000);

  const people = roster_().filter(p => p.cluster === norm_(cluster));
  if (!people.some(p => p.active)) throw new Error('No active people in Roster for cluster ' + cluster);

  const records = meetList_('conferenceRecords', {
    filter: 'space.meeting_code = "' + cfg.MEETING_CODE + '"' +
      ' AND start_time >= "' + dayStart.toISOString() + '"' +
      ' AND start_time < "' + dayEnd.toISOString() + '"',
  }, 'conferenceRecords');

  const rows = [];
  if (!records.length) {
    rows.push([dateStr, cluster, '(everyone)', 'No meeting', '', '', '', 'No standup found on this link today']);
    return writeLog_(dateStr, cluster, rows);
  }

  const att = attendeesFromRecords_(records);
  const onLeave = leaveFor_(dateStr);
  const known = {};

  people.forEach(p => {
    p.aliases.forEach(a => { known[a] = true; });
    if (!p.active) return; // inactive = known name, not tracked (e.g. the organizer)

    const hits = p.aliases.map(a => att[a]).filter(Boolean);
    const earliest = hits.length ? new Date(Math.min.apply(null, hits.map(h => h.earliest.getTime()))) : null;
    const minutes = hits.reduce((s, h) => s + h.minutes, 0);

    let status, note = '';
    if (onLeave[norm_(p.name)]) { status = 'Excused'; note = onLeave[norm_(p.name)]; }
    else if (!earliest) status = 'Absent';
    else if (minutes < SETTINGS.MIN_MINUTES_PRESENT) { status = 'Absent'; note = 'Only stayed ' + minutes + ' min'; }
    else if (earliest > lateAfter) status = 'Late';
    else status = 'Present';

    rows.push([dateStr, cluster, p.name, status,
      earliest ? Utilities.formatDate(earliest, tz, 'HH:mm') : '',
      status === 'Late' ? Math.round((earliest - standupStart) / 60000) : '',
      earliest ? minutes : '', note]);
  });

  Object.keys(att).filter(k => !known[k]).forEach(k => {
    rows.push([dateStr, cluster, att[k].name, 'Unmatched', Utilities.formatDate(att[k].earliest, tz, 'HH:mm'), '',
      att[k].minutes, 'Not on Roster. If this is a team member, add this name to their "Meet display name(s)".']);
  });

  writeLog_(dateStr, cluster, rows);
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

/* -------------------------------------------------------- weekly report */

function sendWeeklyReport() {
  const to = today_();
  const from = shiftDate_(to, -6);
  const log = readLog_().filter(r => r.date >= from && r.date <= to);
  const parts = Object.keys(CLUSTERS).map(c => reportCluster_(c, log.filter(r => r.cluster === norm_(c)), from, to));

  if (SETTINGS.SLACK_WEEKLY && slackUrl_()) {
    const blocks = parts.map(p => {
      if (!p.held) return '*' + p.cluster + '*: no standups this week.';
      // Most days missed first, then A to Z. One person per line.
      const missed = p.list.filter(s => s.Absent)
        .sort((a, b) => b.Absent - a.Absent || a.name.localeCompare(b.name))
        .map(s => '• ' + s.name + ': ' + s.Absent + ' of ' + p.held);
      return '*' + p.cluster + '* (' + p.held + ' standup' + (p.held === 1 ? '' : 's') + ')\n' +
        (missed.length ? missed.length + ' of ' + p.list.length + ' people missed:\n' + missed.join('\n') : 'Everyone attended :white_check_mark:');
    });
    const days = log.filter(r => r.status !== 'No meeting').map(r => r.date).sort();
    const first = days.length ? days[0] : from, last = days.length ? days[days.length - 1] : to;
    postSlack_(slackUrl_(), ':calendar: *Weekly standup attendance, ' + prettyDate_(first, 'd MMM') + (last !== first ? ' to ' + prettyDate_(last, 'd MMM') : '') + '*\n' +
      blocks.join('\n\n'));
  }
}

function reportCluster_(cluster, log, from, to) {
  const cfg = CLUSTERS[cluster];
  const days = {};
  const stats = {};
  log.forEach(r => {
    if (r.status === 'No meeting' || r.status === 'Unmatched') return;
    days[r.date] = true;
    const s = stats[r.name] || (stats[r.name] = { name: r.name, Present: 0, Late: 0, Absent: 0, Excused: 0, missed: [] });
    if (s[r.status] !== undefined) s[r.status]++;
    if (r.status === 'Absent') s.missed.push(r.date.slice(5));
  });
  const held = Object.keys(days).length;
  const list = Object.keys(stats).map(k => stats[k]).map(s => {
    const expected = held - s.Excused;
    s.pct = expected > 0 ? Math.round(100 * (s.Present + s.Late) / expected) : 100;
    return s;
  }).sort((a, b) => b.Absent - a.Absent || b.Late - a.Late || a.name.localeCompare(b.name));
  const flagged = list.filter(s => s.Absent >= SETTINGS.FLAG_ABSENCES_PER_WEEK);
  const header = ['Name', 'Present', 'Late', 'Absent', 'Excused', 'Attendance %', 'Absent on'];
  const title = cluster + ' standup attendance, ' + from + ' to ' + to;

  // Sheet tab per cluster
  const ss = SpreadsheetApp.getActive();
  const tabName = 'Report - ' + cluster;
  const sh = ss.getSheetByName(tabName) || ss.insertSheet(tabName);
  sh.clear();
  sh.getRange(1, 1).setValue(title + ' (' + held + ' standups held)').setFontWeight('bold');
  sh.getRange(3, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (list.length) {
    sh.getRange(4, 1, list.length, header.length).setValues(list.map(s =>
      [s.name, s.Present, s.Late, s.Absent, s.Excused, s.pct, s.missed.join(', ')]));
    sh.getRange(4, 1, list.length, header.length).setBackgrounds(list.map(s =>
      header.map(() => s.Absent >= SETTINGS.FLAG_ABSENCES_PER_WEEK ? '#fbd5d5' : '#ffffff')));
  }

  // Email
  const td = 'style="border:1px solid #ddd;padding:6px 10px"';
  const html =
    '<p><b>' + title + '</b><br>Standups held: <b>' + held + '</b></p>' +
    (flagged.length
      ? '<p><b>Needs follow-up (' + SETTINGS.FLAG_ABSENCES_PER_WEEK + '+ absences):</b> ' + flagged.map(s => s.name).join(', ') + '</p>'
      : '<p>Nobody reached the absence threshold this week.</p>') +
    '<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px">' +
    '<tr>' + header.map(h => '<th ' + td + '>' + h + '</th>').join('') + '</tr>' +
    list.map(s => '<tr' + (s.Absent >= SETTINGS.FLAG_ABSENCES_PER_WEEK ? ' style="background:#fbd5d5"' : '') + '>' +
      [s.name, s.Present, s.Late, s.Absent, s.Excused, s.pct + '%', s.missed.join(', ')]
        .map(v => '<td ' + td + '>' + v + '</td>').join('') + '</tr>').join('') +
    '</table><p><a href="' + ss.getUrl() + '">Open the attendance sheet</a></p>';

  if (cfg.REPORT_RECIPIENTS && cfg.REPORT_RECIPIENTS.length) {
    MailApp.sendEmail({
      to: cfg.REPORT_RECIPIENTS.join(','),
      subject: title + (flagged.length ? ' (' + flagged.length + ' flagged)' : ''),
      htmlBody: html,
    });
  }

  return { cluster: cluster, held: held, list: list };
}

function postSlack_(url, text) {
  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ text: text }),
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Slack rejected the message (' + res.getResponseCode() + ': ' + res.getContentText() +
      '). Save a new webhook with Standup > Set Slack webhook….');
  }
}

/** The webhook is saved in the script's settings (not in the code), so pasting new code never loses it. */
function slackUrl_() {
  const saved = PropertiesService.getScriptProperties().getProperty('SLACK_WEBHOOK_URL');
  if (saved) return saved;
  const legacy = Object.keys(CLUSTERS).map(c => CLUSTERS[c].SLACK_WEBHOOK_URL).filter(Boolean)[0];
  return legacy || '';
}

function setSlackWebhookPrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Slack webhook', 'Paste the webhook link (starts with https://hooks.slack.com/services/).\nLeave empty to turn Slack off.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const url = r.getResponseText().trim();
  const props = PropertiesService.getScriptProperties();
  if (!url) { props.deleteProperty('SLACK_WEBHOOK_URL'); return ui.alert('Slack turned off.'); }
  if (!/^https:\/\/hooks\.slack\.com\//.test(url)) return ui.alert('That does not look like a Slack webhook. It should start with https://hooks.slack.com/services/');
  props.setProperty('SLACK_WEBHOOK_URL', url);
  ui.alert('Saved. Now use Standup > Send test Slack message.');
}

function testSlack() {
  const url = slackUrl_();
  if (!url) return SpreadsheetApp.getActive().toast('No webhook saved. Use Standup > Set Slack webhook… first.', 'Slack', 8);
  postSlack_(url, ':wave: Standup tracker test. Daily and weekly attendance posts will arrive here.');
  SpreadsheetApp.getActive().toast('Test message sent.', 'Slack', 5);
}

function prettyDate_(dateStr, fmt) {
  return Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), 'UTC', fmt);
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
      '. Either enable it in that project, or in Apps Script > Project Settings > Google Cloud Platform (GCP) Project, ' +
      'switch to the project number where you enabled it. If that section says "Default", it is not linked yet.';
  }
  if (/ACCESS_TOKEN_SCOPE_INSUFFICIENT|insufficient authentication scopes/i.test(t)) {
    return 'The script does not have Meet permission. Replace appsscript.json with the one provided, ' +
      'then run Install / reset again and approve the new permission.';
  }
  if (code === 401) return 'Sign-in expired. Run Install / reset from the menu and approve the permissions again.';
  if (code === 403) return 'Google refused access (403). This account cannot read this meeting. ' +
    'The script must be installed by the meeting organizer. Raw error: ' + t.slice(0, 300);
  if (code === 400) return 'Google rejected the request (400). Check the meeting code. Raw error: ' + t.slice(0, 300);
  return 'Meet API error ' + code + ': ' + t.slice(0, 300);
}

/* -------------------------------------------------------------- helpers */

function roster_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.ROSTER);
  if (!sh || sh.getLastRow() < 2) throw new Error('Roster tab is empty. Add your team first.');
  return sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Roster.length).getValues()
    .filter(r => String(r[0]).trim() || String(r[1]).trim())
    .map(r => {
      const fromEmail = nameFromEmail_(r[1]);           // abhishek.arora@... -> Abhishek Arora
      const name = String(r[0]).trim() || fromEmail;
      const aliases = String(r[3] || '').split(',').map(norm_).filter(Boolean);
      aliases.push(norm_(name));
      if (fromEmail) aliases.push(norm_(fromEmail));
      return {
        name: name,
        cluster: norm_(r[2]),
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
    .map(r => ({ date: dateCell_(r[0]), cluster: norm_(r[1]), name: String(r[2]), status: String(r[3]), raw: r }));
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

function dateCell_(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v).trim();
}
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function shiftDate_(dateStr, days) {
  const d = new Date(dateStr + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}
function pad_(hhmm) { const p = String(hhmm).split(':'); return ('0' + p[0]).slice(-2) + ':' + p[1]; }
function nameFromEmail_(email) {
  const local = String(email || '').trim().split('@')[0];
  if (!local) return '';
  return local.split(/[._-]+/).filter(Boolean).map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' ');
}
function norm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
