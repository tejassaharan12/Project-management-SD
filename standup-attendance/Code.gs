/**
 * Standup attendance tracker for Google Meet.
 *
 * Daily: pulls who joined the standup (Google Meet REST API), compares it to the
 * Roster tab, and logs Present / Late / Absent / Excused per person.
 * Weekly: emails a summary (and optionally posts to Slack) of who missed calls.
 *
 * Must be installed by the Google account that OWNS the standup meeting
 * (the calendar event organizer). See README.md for setup.
 */

const CONFIG = {
  MEETING_CODE: 'abc-defg-hij',        // from the Meet link: meet.google.com/abc-defg-hij
  STANDUP_TIME: '10:00',               // 24h, in the script time zone (appsscript.json)
  LATE_GRACE_MINUTES: 5,               // joined after STANDUP_TIME + this = Late
  MIN_MINUTES_PRESENT: 3,              // in the call less than this = counted Absent
  DAILY_CHECK_HOUR: 12,                // hour the daily check runs (after the standup ends)
  WORK_DAYS: [1, 2, 3, 4, 5],          // 1 = Mon ... 7 = Sun
  REPORT_DAY: ScriptApp.WeekDay.FRIDAY,
  REPORT_HOUR: 18,
  REPORT_RECIPIENTS: ['manager@yourcompany.com'],
  SLACK_WEBHOOK_URL: '',               // optional Slack incoming webhook
  FLAG_ABSENCES_PER_WEEK: 2,           // highlight people with this many absences or more
};

const TAB = { ROSTER: 'Roster', LEAVE: 'Leave', LOG: 'Log', REPORT: 'Weekly Report' };
const LOG_HEADER = ['Date', 'Name', 'Status', 'Joined at', 'Minutes late', 'Minutes in call', 'Note'];

/* ---------------------------------------------------------------- setup */

function setup() {
  const ss = SpreadsheetApp.getActive();
  ensureTab_(ss, TAB.ROSTER, ['Name', 'Email', 'Meet display name(s), comma separated', 'Active (Y/N)']);
  ensureTab_(ss, TAB.LEAVE, ['Date (yyyy-mm-dd)', 'Name', 'Reason']);
  ensureTab_(ss, TAB.LOG, LOG_HEADER);
  ensureTab_(ss, TAB.REPORT, ['Run sendWeeklyReport() to fill this tab']);

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runDailyCheck').timeBased().everyDays(1).atHour(CONFIG.DAILY_CHECK_HOUR).create();
  ScriptApp.newTrigger('sendWeeklyReport').timeBased().onWeekDay(CONFIG.REPORT_DAY).atHour(CONFIG.REPORT_HOUR).create();
}

function ensureTab_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(header);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------------------------------------------------------- daily check */

function runDailyCheck() {
  checkDate(today_());
}

/** Re-check the last N days (Meet keeps conference records for ~30 days). */
function backfill(days) {
  days = days || 7;
  for (let i = days; i >= 0; i--) checkDate(shiftDate_(today_(), -i));
}

function checkDate(dateStr) {
  const tz = Session.getScriptTimeZone();
  const off = Utilities.formatDate(new Date(dateStr + 'T12:00:00Z'), tz, 'XXX');
  const weekday = Number(Utilities.formatDate(new Date(dateStr + 'T12:00:00' + off), tz, 'u'));
  if (CONFIG.WORK_DAYS.indexOf(weekday) === -1) return;

  const dayStart = new Date(dateStr + 'T00:00:00' + off);
  const dayEnd = new Date(dayStart.getTime() + 24 * 3600 * 1000);
  const standupStart = new Date(dateStr + 'T' + CONFIG.STANDUP_TIME + ':00' + off);

  const attendees = fetchAttendees_(dayStart, dayEnd); // normName -> {name, earliest, minutes}
  const rows = [];

  if (attendees === null) {
    rows.push([dateStr, '(everyone)', 'No meeting', '', '', '', 'No standup found for this day']);
  } else {
    const onLeave = leaveFor_(dateStr);
    const matched = {};
    roster_().forEach(p => {
      const hit = p.aliases.map(a => attendees[a]).filter(Boolean);
      p.aliases.forEach(a => { if (attendees[a]) matched[a] = true; });
      const earliest = hit.length ? new Date(Math.min.apply(null, hit.map(h => h.earliest.getTime()))) : null;
      const minutes = hit.reduce((s, h) => s + h.minutes, 0);

      let status, note = '';
      if (onLeave[norm_(p.name)]) { status = 'Excused'; note = onLeave[norm_(p.name)]; }
      else if (!earliest) status = 'Absent';
      else if (minutes < CONFIG.MIN_MINUTES_PRESENT) { status = 'Absent'; note = 'Dropped in for ' + minutes + ' min'; }
      else if (earliest > new Date(standupStart.getTime() + CONFIG.LATE_GRACE_MINUTES * 60000)) status = 'Late';
      else status = 'Present';

      const late = earliest ? Math.max(0, Math.round((earliest - standupStart) / 60000)) : '';
      rows.push([dateStr, p.name, status,
        earliest ? Utilities.formatDate(earliest, tz, 'HH:mm') : '',
        status === 'Late' ? late : '', earliest ? minutes : '', note]);
    });

    // Participants we could not map to anyone on the Roster: add their name as an alias.
    Object.keys(attendees).filter(k => !matched[k]).forEach(k => {
      rows.push([dateStr, attendees[k].name, 'Unmatched', Utilities.formatDate(attendees[k].earliest, tz, 'HH:mm'),
        '', attendees[k].minutes, 'Not on Roster. Add this name as an alias if it is a team member.']);
    });
  }
  writeLog_(dateStr, rows);
}

/** Returns attendees keyed by normalized display name, or null if no meeting happened. */
function fetchAttendees_(dayStart, dayEnd) {
  const filter = 'space.meeting_code = "' + CONFIG.MEETING_CODE + '"' +
    ' AND start_time >= "' + dayStart.toISOString() + '"' +
    ' AND start_time < "' + dayEnd.toISOString() + '"';
  const records = meetList_('conferenceRecords', { filter: filter }, 'conferenceRecords');
  if (!records.length) return null;

  const out = {};
  records.forEach(rec => {
    meetList_(rec.name + '/participants', { pageSize: 250 }, 'participants').forEach(p => {
      const who = p.signedinUser || p.anonymousUser || p.phoneUser || {};
      const name = who.displayName || '(unknown)';
      const sessions = meetList_(p.name + '/participantSessions', { pageSize: 250 }, 'participantSessions');
      const minutes = sessions.reduce((s, x) => {
        const end = x.endTime ? new Date(x.endTime) : new Date();
        return s + (end - new Date(x.startTime)) / 60000;
      }, 0);
      const key = norm_(name);
      const earliest = new Date(p.earliestStartTime);
      if (!out[key]) out[key] = { name: name, earliest: earliest, minutes: 0 };
      if (earliest < out[key].earliest) out[key].earliest = earliest;
      out[key].minutes += Math.round(minutes);
    });
  });
  return out;
}

function meetList_(path, params, key) {
  const items = [];
  let pageToken = '';
  do {
    const q = Object.assign({}, params, pageToken ? { pageToken: pageToken } : {});
    const qs = Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&');
    const res = UrlFetchApp.fetch('https://meet.googleapis.com/v2/' + path + '?' + qs, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) {
      throw new Error('Meet API ' + res.getResponseCode() + ' on ' + path + ': ' + res.getContentText());
    }
    const body = JSON.parse(res.getContentText() || '{}');
    (body[key] || []).forEach(x => items.push(x));
    pageToken = body.nextPageToken || '';
  } while (pageToken);
  return items;
}

/* -------------------------------------------------------- weekly report */

function sendWeeklyReport() {
  const to = today_();
  const from = shiftDate_(to, -6);
  const log = readLog_().filter(r => r.date >= from && r.date <= to);

  const meetingDays = {};
  const stats = {};
  log.forEach(r => {
    if (r.status === 'No meeting' || r.status === 'Unmatched') return;
    meetingDays[r.date] = true;
    const s = stats[r.name] || (stats[r.name] = { name: r.name, Present: 0, Late: 0, Absent: 0, Excused: 0, absentDates: [] });
    s[r.status]++;
    if (r.status === 'Absent') s.absentDates.push(r.date.slice(5));
  });

  const held = Object.keys(meetingDays).length;
  const list = Object.keys(stats).map(k => stats[k]).map(s => {
    const expected = held - s.Excused;
    s.pct = expected > 0 ? Math.round(100 * (s.Present + s.Late) / expected) : 100;
    return s;
  }).sort((a, b) => b.Absent - a.Absent || b.Late - a.Late || a.name.localeCompare(b.name));

  // Sheet tab
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.REPORT);
  sh.clear();
  const header = ['Name', 'Present', 'Late', 'Absent', 'Excused', 'Attendance %', 'Absent on'];
  sh.getRange(1, 1).setValue('Standup attendance ' + from + ' to ' + to + ' (' + held + ' standups held)').setFontWeight('bold');
  sh.getRange(3, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (list.length) {
    sh.getRange(4, 1, list.length, header.length).setValues(list.map(s =>
      [s.name, s.Present, s.Late, s.Absent, s.Excused, s.pct, s.absentDates.join(', ')]));
  }

  const flagged = list.filter(s => s.Absent >= CONFIG.FLAG_ABSENCES_PER_WEEK);

  // Email
  const cell = 'style="border:1px solid #ddd;padding:6px 10px"';
  const html =
    '<p>Standup attendance, <b>' + from + ' to ' + to + '</b>. Standups held: <b>' + held + '</b>.</p>' +
    (flagged.length
      ? '<p><b>Needs follow-up (' + CONFIG.FLAG_ABSENCES_PER_WEEK + '+ absences):</b> ' + flagged.map(s => s.name).join(', ') + '</p>'
      : '<p>Nobody hit the absence threshold this week.</p>') +
    '<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px">' +
    '<tr>' + header.map(h => '<th ' + cell + '>' + h + '</th>').join('') + '</tr>' +
    list.map(s => '<tr' + (s.Absent >= CONFIG.FLAG_ABSENCES_PER_WEEK ? ' style="background:#fde2e2"' : '') + '>' +
      [s.name, s.Present, s.Late, s.Absent, s.Excused, s.pct + '%', s.absentDates.join(', ')]
        .map(v => '<td ' + cell + '>' + v + '</td>').join('') + '</tr>').join('') +
    '</table><p><a href="' + SpreadsheetApp.getActive().getUrl() + '">Open the attendance sheet</a></p>';

  MailApp.sendEmail({
    to: CONFIG.REPORT_RECIPIENTS.join(','),
    subject: 'Standup attendance ' + from + ' to ' + to + (flagged.length ? ' (' + flagged.length + ' flagged)' : ''),
    htmlBody: html,
  });

  // Slack (optional)
  if (CONFIG.SLACK_WEBHOOK_URL) {
    const lines = list.filter(s => s.Absent > 0 || s.Late > 0)
      .map(s => '• ' + s.name + ': ' + s.Absent + ' absent, ' + s.Late + ' late' +
        (s.absentDates.length ? ' (missed ' + s.absentDates.join(', ') + ')' : ''));
    UrlFetchApp.fetch(CONFIG.SLACK_WEBHOOK_URL, {
      method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ text: '*Standup attendance ' + from + ' to ' + to + '* (' + held + ' held)\n' +
        (lines.length ? lines.join('\n') : 'Full attendance all week.') }),
    });
  }
}

/* -------------------------------------------------------------- helpers */

function roster_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.ROSTER);
  if (sh.getLastRow() < 2) throw new Error('Roster tab is empty. Add your team first.');
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(r => String(r[0]).trim() && String(r[3]).trim().toUpperCase() !== 'N')
    .map(r => {
      const aliases = String(r[2] || '').split(',').map(norm_).filter(Boolean);
      aliases.push(norm_(r[0]));
      return { name: String(r[0]).trim(), aliases: aliases.filter((a, i) => aliases.indexOf(a) === i) };
    });
}

function leaveFor_(dateStr) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LEAVE);
  const out = {};
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
    if (dateCell_(r[0]) === dateStr && r[1]) out[norm_(r[1])] = 'On leave' + (r[2] ? ': ' + r[2] : '');
  });
  return out;
}

function readLog_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LOG);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, LOG_HEADER.length).getValues()
    .map(r => ({ date: dateCell_(r[0]), name: String(r[1]), status: String(r[2]), raw: r }));
}

/** Replaces any existing rows for dateStr, so re-running a day is safe. */
function writeLog_(dateStr, rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LOG);
  const keep = readLog_().filter(r => r.date !== dateStr).map(r => { r.raw[0] = r.date; return r.raw; });
  const all = keep.concat(rows).sort((a, b) => String(a[0]).localeCompare(String(b[0])));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, LOG_HEADER.length).clearContent();
  if (all.length) {
    const range = sh.getRange(2, 1, all.length, LOG_HEADER.length);
    sh.getRange(2, 1, all.length, 1).setNumberFormat('@'); // keep dates as plain yyyy-mm-dd text
    range.setValues(all);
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
function norm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
