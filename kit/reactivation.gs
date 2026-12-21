/**
 * EMBER — Reactivation Wave (free, runs in the CLIENT's Google account)
 *
 * Wakes up old leads, unclosed quotes and past customers with a short, human 3-email sequence
 * sent from the client's own Gmail. Stops automatically for anyone who replies or opts out.
 *
 * Setup
 *  - Tab "Revive" with columns: Name, Email, LastService (optional), Segment (quote / customer / lead).
 *    Ember adds: Step, LastSent, Result.
 *  - Fill CONFIG, run setup() once, approve.
 *  - Sends at most DAILY_CAP emails per day (stay well under Gmail limits; warm accounts only).
 */

const RV = {
  BUSINESS: 'Your Business Name',
  OWNER_NAME: 'Alex',
  OWNER_EMAIL: 'owner@yourbusiness.com',
  BOOKING_URL: 'https://calendar.app.google/your-link',
  OFFER: 'a free 15-minute check-in',          // the reason to come back now
  SHEET: 'Revive',
  DAILY_CAP: 60,
  GAP_DAYS: [0, 3, 7],                          // step 1 now, step 2 after 3 days, step 3 after 7
};

function setup() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runWave').timeBased().everyDays(1).atHour(10).create();
  const sh = SpreadsheetApp.getActive().getSheetByName(RV.SHEET);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  ['Step', 'LastSent', 'Result'].forEach(c => {
    if (head.indexOf(c) === -1) sh.getRange(1, sh.getLastColumn() + 1).setValue(c);
  });
}

function msg_(step, first, seg, last) {
  const hook = seg === 'quote' ? `the quote we put together for you${last ? ' (' + last + ')' : ''}`
             : seg === 'customer' ? `your last visit${last ? ' for ' + last : ''}`
             : 'your inquiry a while back';
  const s = [
    [`${first}, quick question`, `Hi ${first},\n\nI was going through ${hook} and wanted to check in. ` +
      `Is this still something you're thinking about?\n\nIf it helps, we're offering ${RV.OFFER} this month. ` +
      `You can grab a time here: ${RV.BOOKING_URL}\n\n${RV.OWNER_NAME}\n${RV.BUSINESS}`],
    [`Re: ${first}, quick question`, `Hi ${first},\n\nFloating this back up in case it got buried. ` +
      `A one-word reply ("yes" or "not now") is perfect.\n\n${RV.OWNER_NAME}`],
    [`Closing the loop, ${first}`, `Hi ${first},\n\nI'll stop reaching out after this one. If anything changes, ` +
      `you can always book here: ${RV.BOOKING_URL}\n\nThanks either way,\n${RV.OWNER_NAME}\n\n` +
      `(Reply "stop" and you won't hear from us again.)`],
  ];
  return s[step];
}

function runWave() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RV.SHEET);
  const data = sh.getDataRange().getValues();
  const head = data[0].map(String);
  const ix = n => head.findIndex(h => h.toLowerCase().indexOf(n.toLowerCase()) === 0);
  const c = { name: ix('Name'), email: ix('Email'), last: ix('LastService'), seg: ix('Segment'),
              step: ix('Step'), sent: ix('LastSent'), res: ix('Result') };
  let sent = 0, replies = [];

  for (let r = 1; r < data.length && sent < RV.DAILY_CAP; r++) {
    const row = data[r];
    const email = String(row[c.email] || '').trim();
    const step = Number(row[c.step] || 0);
    if (!email || row[c.res] || step >= 3) continue;

    if (step > 0) {
      const reply = GmailApp.search(`from:${email} newer_than:30d`, 0, 1)[0];
      if (reply) {
        const txt = reply.getMessages().pop().getPlainBody().toLowerCase();
        const res = /\b(stop|unsubscribe|remove)\b/.test(txt) ? 'Opted out' : 'Replied';
        sh.getRange(r + 1, c.res + 1).setValue(res);
        if (res === 'Replied') replies.push(`${row[c.name]} <${email}>`);
        continue;
      }
      const days = (Date.now() - new Date(row[c.sent]).getTime()) / 864e5;
      if (days < RV.GAP_DAYS[step]) continue;
    }

    const first = String(row[c.name] || '').trim().split(' ')[0] || 'there';
    const [subj, body] = msg_(step, first, String(row[c.seg] || 'lead').toLowerCase(), c.last > -1 ? row[c.last] : '');
    GmailApp.sendEmail(email, subj, body, { name: `${RV.OWNER_NAME} at ${RV.BUSINESS}` });
    sh.getRange(r + 1, c.step + 1).setValue(step + 1);
    sh.getRange(r + 1, c.sent + 1).setValue(new Date());
    sent++;
  }

  if (replies.length) {
    GmailApp.sendEmail(RV.OWNER_EMAIL, `Ember: ${replies.length} old lead(s) replied — call them today`,
      replies.join('\n') + '\n\nThey are marked "Replied" in the Revive sheet.');
  }
}
