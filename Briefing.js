/**
 * NAJI Briefing.gs  (separate file; Code.gs stays unchanged)
 * 1) Calendar alerts: Telegram ping ~30 min before each event
 * 2) Morning report: ~7:00 AM schedule + emails waiting + tech trends
 * Needs from Code.gs: sendTelegram(text), getSheet()
 * Run setupAlerts() once.
 */

const BRIEF_TIMEZONE = 'Asia/Manila';
const ALERT_BEFORE_MIN = 30;       // ping when an event is this close
const CALENDAR_CHECK_MIN = 5;      // allowed: 1, 5, 10, 15, 30
const MORNING_HOUR = 7;            // runs around 7:00 (can drift up to 15 min)
const TREND_COUNT = 5;
const WAITING_MAX_AGE_DAYS = 7;
const WAITING_MAX_SHOWN = 8;

/* ---------- one-time setup ---------- */
function setupAlerts() {
  ['checkCalendarAlerts', 'morningReport'].forEach(fn => {
    ScriptApp.getProjectTriggers()
      .filter(t => t.getHandlerFunction() === fn)
      .forEach(t => ScriptApp.deleteTrigger(t));
  });
  ScriptApp.newTrigger('checkCalendarAlerts').timeBased().everyMinutes(CALENDAR_CHECK_MIN).create();
  ScriptApp.newTrigger('morningReport').timeBased().everyDays(1)
    .atHour(MORNING_HOUR).nearMinute(0).inTimezone(BRIEF_TIMEZONE).create();
  console.log('Done. Calendar check every ' + CALENDAR_CHECK_MIN + ' min, morning report ~' + MORNING_HOUR + ':00.');
}

/* ---------- 1) calendar alerts ---------- */
function checkCalendarAlerts() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const now = new Date();
    const until = new Date(now.getTime() + ALERT_BEFORE_MIN * 60000);
    const events = CalendarApp.getDefaultCalendar().getEvents(now, until);
    const props = PropertiesService.getScriptProperties();

    events.forEach(ev => {
      if (ev.isAllDayEvent()) return;
      if (ev.getMyStatus() === CalendarApp.GuestStatus.NO) return;
      const start = ev.getStartTime();
      if (start <= now) return;                       // already started
      const key = 'alerted_' + ev.getId() + '_' + start.getTime();
      if (props.getProperty(key)) return;             // already pinged
      const mins = Math.max(1, Math.round((start - now) / 60000));
      const loc = ev.getLocation();
      const sent = sendTelegram(
        '⏰ In ' + mins + ' min: ' + ev.getTitle() + '\n' +
        Utilities.formatDate(start, BRIEF_TIMEZONE, 'h:mm a') +
        (loc ? '\n📍 ' + loc : '')
      );
      if (sent) props.setProperty(key, String(start.getTime()));
    });
    cleanOldAlertKeys_(props, now);
  } finally {
    lock.releaseLock();
  }
}

function cleanOldAlertKeys_(props, now) {
  const all = props.getProperties();
  Object.keys(all).forEach(k => {
    if (k.indexOf('alerted_') === 0 && Number(all[k]) < now.getTime() - 86400000) {
      props.deleteProperty(k);
    }
  });
}

/* ---------- 2) morning report ---------- */
function morningReport() {
  const parts = [];
  const today = Utilities.formatDate(new Date(), BRIEF_TIMEZONE, 'EEEE, MMM d');
  parts.push('☀️ Good morning! ' + today);
  parts.push(section_('📅 Today', safe_(todayScheduleLines_)));
  parts.push(section_('✉️ Waiting for your reply', safe_(waitingEmailLines_)));
  parts.push(section_('🔥 Hacker News', safe_(hnLines_)));
  parts.push(section_('⭐ New on GitHub (this week)', safe_(githubLines_)));
  const text = parts.join('\n\n');
  // Telegram limit is 4096 chars
  sendTelegram(text.length > 4000 ? text.slice(0, 3990) + '\n...' : text);
}

function section_(title, lines) {
  return title + '\n' + (lines.length ? lines.join('\n') : 'Nothing');
}

// A failure in one section should not kill the whole report.
function safe_(fn) {
  try { return fn(); }
  catch (e) { console.error(fn.name, e); return ['(unavailable right now)']; }
}

function todayScheduleLines_() {
  const now = new Date();
  const day = Utilities.formatDate(now, BRIEF_TIMEZONE, 'yyyy-MM-dd');
  const start = Utilities.parseDate(day + ' 00:00', BRIEF_TIMEZONE, 'yyyy-MM-dd HH:mm');
  const end = new Date(start.getTime() + 86400000);
  const events = CalendarApp.getDefaultCalendar().getEvents(start, end)
    .filter(ev => ev.getMyStatus() !== CalendarApp.GuestStatus.NO);
  return events.map(ev => ev.isAllDayEvent()
    ? '• All day: ' + ev.getTitle()
    : '• ' + Utilities.formatDate(ev.getStartTime(), BRIEF_TIMEZONE, 'h:mm a') + ' ' + ev.getTitle());
}

function waitingEmailLines_() {
  const sheet = getSheet();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const rows = sheet.getRange(2, 1, last - 1, 12).getValues();
  const cutoff = Date.now() - WAITING_MAX_AGE_DAYS * 86400000;
  const isYes = v => v === true || ['true', 'yes'].indexOf(String(v).trim().toLowerCase()) !== -1;
  const order = { high: 0, medium: 1, low: 2 };
  const waiting = rows.filter(r => {
    const t = r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime();
    return isYes(r[3]) && !isYes(r[11]) && (isNaN(t) || t >= cutoff);
  }).sort((a, b) => (order[String(a[4]).toLowerCase()] ?? 3) - (order[String(b[4]).toLowerCase()] ?? 3));

  const lines = waiting.slice(0, WAITING_MAX_SHOWN).map(r =>
    '• [' + String(r[4] || '?').toLowerCase() + '] ' + String(r[2]).slice(0, 60) + ' — ' + String(r[1]).replace(/<.*>/, '').trim().slice(0, 30));
  if (waiting.length > WAITING_MAX_SHOWN) lines.push('+ ' + (waiting.length - WAITING_MAX_SHOWN) + ' more in your dashboard');
  return lines;
}

function hnLines_() {
  const url = 'https://hn.algolia.com/api/v1/search?tags=front_page&hitsPerPage=' + TREND_COUNT;
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('HN ' + res.getResponseCode());
  return (JSON.parse(res.getContentText()).hits || []).slice(0, TREND_COUNT).map(h =>
    '• ' + h.title + ' (' + (h.points || 0) + ' pts)\n  ' +
    (h.url || 'https://news.ycombinator.com/item?id=' + h.objectID));
}

function githubLines_() {
  // GitHub has no official "trending" API. Proxy: repos created in the last 7 days, most stars.
  const since = Utilities.formatDate(new Date(Date.now() - 7 * 86400000), 'UTC', 'yyyy-MM-dd');
  const url = 'https://api.github.com/search/repositories?q=' + encodeURIComponent('created:>' + since) +
    '&sort=stars&order=desc&per_page=' + TREND_COUNT;
  const headers = { Accept: 'application/vnd.github+json', 'User-Agent': 'NAJI-assistant' };
  const token = PropertiesService.getScriptProperties().getProperty('github_token'); // optional
  if (token) headers.Authorization = 'Bearer ' + token.trim();
  const res = UrlFetchApp.fetch(url, { headers: headers, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('GitHub ' + res.getResponseCode());
  return (JSON.parse(res.getContentText()).items || []).slice(0, TREND_COUNT).map(r =>
    '• ' + r.full_name + ' ★' + r.stargazers_count +
    (r.language ? ' [' + r.language + ']' : '') +
    (r.description ? '\n  ' + String(r.description).slice(0, 100) : '') + '\n  ' + r.html_url);
}
