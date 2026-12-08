/**
 * NAJI Replied.gs (new file, Code.gs stays unchanged)
 * Marks an email as Done automatically once you replied to it in Gmail.
 * Run setupAutoDone() once. Needs getSheet() from Code.gs.
 */
const REPLIED_CHECK_MINUTES = 10;   // allowed: 1, 5, 10, 15, 30
const REPLIED_MAX_ROWS = 40;        // newest open rows checked per run

function setupAutoDone() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'markRepliedEmails')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('markRepliedEmails').timeBased().everyMinutes(REPLIED_CHECK_MINUTES).create();
  markRepliedEmails();   // also run once now
}

function markRepliedEmails() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const sheet = getSheet();
    const last = sheet.getLastRow();
    if (last < 2) return;
    const me = Session.getEffectiveUser().getEmail().toLowerCase();
    const rows = sheet.getRange(2, 1, last - 1, 12).getValues();
    const isYes = v => v === true || ['true', 'yes'].indexOf(String(v).trim().toLowerCase()) !== -1;

    // open rows that need a reply, newest first
    const open = [];
    for (let i = rows.length - 1; i >= 0 && open.length < REPLIED_MAX_ROWS; i--) {
      if (isYes(rows[i][3]) && !isYes(rows[i][11]) && rows[i][10]) open.push(i);
    }

    const threadCache = {};
    let marked = 0;
    open.forEach(i => {
      try {
        const id = String(rows[i][10]).trim();
        let msg = null, thread = null;
        try { msg = GmailApp.getMessageById(id); thread = msg.getThread(); }
        catch (e1) {
          // saved ID may be a conversation ID instead of a message ID
          try { thread = GmailApp.getThreadById(id); } catch (e2) { thread = null; }
        }
        if (!thread) {
          // email no longer exists in Gmail (deleted), so nothing is left to reply to
          sheet.getRange(i + 2, 12).setValue(true);
          marked++;
          return;
        }
        const tid = thread.getId();
        if (!(tid in threadCache)) threadCache[tid] = thread.getMessages();
        const msgTime = msg ? msg.getDate().getTime() : new Date(rows[i][0]).getTime();
        const replied = threadCache[tid].some(m =>
          !m.isDraft() &&
          m.getDate().getTime() > msgTime &&
          m.getFrom().toLowerCase().indexOf(me) !== -1);
        if (replied) {
          sheet.getRange(i + 2, 12).setValue(true);   // column L = done
          marked++;
        }
      } catch (e) {
        console.error('row ' + (i + 2), e);
      }
    });
    if (marked) console.log('Auto-marked done: ' + marked);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- troubleshooting: run once, then read the log ---------- */
function diagnoseReplied() {
  const me = Session.getEffectiveUser().getEmail();
  console.log('Script runs as: ' + me);
  const sheet = getSheet();
  if (sheet.getLastRow() < 2) return;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 12).getValues();
  const isYes = v => v === true || ['true', 'yes'].indexOf(String(v).trim().toLowerCase()) !== -1;
  rows.forEach((r, i) => {
    if (!(isYes(r[3]) && !isYes(r[11]))) return;
    try {
      const msg = GmailApp.getMessageById(String(r[10]).trim());
      console.log('Row ' + (i + 2) + ' | ' + r[2] + ' | message sent ' + msg.getDate());
      msg.getThread().getMessages().forEach(m =>
        console.log('   - ' + m.getDate() + ' | from: ' + m.getFrom() + (m.isDraft() ? ' (draft)' : '')));
    } catch (e) { console.log('Row ' + (i + 2) + ' error: ' + e); }
  });
}
