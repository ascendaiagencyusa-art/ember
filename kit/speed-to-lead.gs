/**
 * EMBER — Speed-to-Lead (free, runs in the CLIENT's Google account)
 *
 * What it does
 *  1. A new lead submits the client's Google Form (or a row is added to the "Leads" sheet).
 *  2. Within ~60 seconds the lead gets a personal email from the client's Gmail with a booking link.
 *  3. The owner gets an alert with the lead's details.
 *  4. If the lead hasn't booked, follow-ups go out on day 1 and day 3, then it stops.
 *
 * Setup (10 minutes, in the client's Google account)
 *  - Create a Google Calendar "Appointment schedule" (free) and paste its link in CONFIG.BOOKING_URL.
 *  - Link the Google Form to a Sheet. Rename that tab to "Leads".
 *    Columns needed (any order): Name, Email, Phone, Service, plus Ember adds: Status, LastTouch, Touches.
 *  - Extensions > Apps Script > paste this file > run setup() once > approve.
 *  - Mark a lead as booked by typing "Booked" in its Status cell (or connect bookings, see README).
 */

const CONFIG = {
  BUSINESS: 'Your Business Name',
  OWNER_NAME: 'Alex',
  OWNER_EMAIL: 'owner@yourbusiness.com',
  BOOKING_URL: 'https://calendar.app.google/your-link',
  SHEET: 'Leads',
  FOLLOWUP_DAYS: [1, 3],      // days after first touch
  QUIET_HOURS: [21, 8],       // don't send follow-ups between 9pm and 8am
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onLead').forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger('followUps').timeBased().everyHours(1).create();
  ensureCols_();
}

function ensureCols_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  ['Status', 'LastTouch', 'Touches'].forEach(c => {
    if (head.indexOf(c) === -1) sh.getRange(1, sh.getLastColumn() + 1).setValue(c);
  });
}

function cols_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const f = n => head.findIndex(h => h.toLowerCase().indexOf(n.toLowerCase()) === 0);
  return { name: f('Name'), email: f('Email'), phone: f('Phone'), service: f('Service'),
           status: f('Status'), last: f('LastTouch'), touches: f('Touches') };
}

function onLead(e) {
  ensureCols_();
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET);
  const row = e && e.range ? e.range.getRow() : sh.getLastRow();
  touch_(sh, row, 0);
}

function touch_(sh, row, n) {
  const c = cols_(sh);
  const v = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0];
  const first = String(v[c.name] || '').trim().split(' ')[0] || 'there';
  const email = String(v[c.email] || '').trim();
  const service = c.service > -1 ? String(v[c.service] || '').trim() : '';
  if (!email) return;

  const subjects = [
    `${first}, got your request — pick a time here`,
    `Quick follow-up from ${CONFIG.BUSINESS}`,
    `Should I close your request, ${first}?`,
  ];
  const bodies = [
    `Hi ${first},\n\nThanks for reaching out to ${CONFIG.BUSINESS}${service ? ' about ' + service : ''}. ` +
    `I wanted to get back to you right away.\n\nYou can grab a time that works for you here:\n${CONFIG.BOOKING_URL}\n\n` +
    `Or just reply to this email with a couple of times and I'll lock it in.\n\n${CONFIG.OWNER_NAME}\n${CONFIG.BUSINESS}`,
    `Hi ${first},\n\nJust making sure my last email didn't get buried. Happy to help${service ? ' with ' + service : ''}.\n\n` +
    `Book here in 30 seconds: ${CONFIG.BOOKING_URL}\n\n${CONFIG.OWNER_NAME}`,
    `Hi ${first},\n\nI haven't heard back, so I'll assume the timing isn't right and close this out. ` +
    `If you still want help, reply "yes" or book here: ${CONFIG.BOOKING_URL}\n\n${CONFIG.OWNER_NAME}`,
  ];

  GmailApp.sendEmail(email, subjects[n], bodies[n], { name: `${CONFIG.OWNER_NAME} at ${CONFIG.BUSINESS}` });
  if (n === 0) {
    GmailApp.sendEmail(CONFIG.OWNER_EMAIL, `New lead: ${first} ${service ? '(' + service + ')' : ''}`,
      `Ember replied to this lead within seconds.\n\n` + v.join('\n'));
  }
  sh.getRange(row, c.status + 1).setValue(n === 2 ? 'Closed (no reply)' : 'Contacted');
  sh.getRange(row, c.last + 1).setValue(new Date());
  sh.getRange(row, c.touches + 1).setValue(n + 1);
}

function followUps() {
  const h = new Date().getHours();
  if (h >= CONFIG.QUIET_HOURS[0] || h < CONFIG.QUIET_HOURS[1]) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET);
  const c = cols_(sh);
  const data = sh.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    const status = String(data[r][c.status] || '');
    const touches = Number(data[r][c.touches] || 0);
    const last = data[r][c.last];
    if (!last || status !== 'Contacted' || touches > CONFIG.FOLLOWUP_DAYS.length) continue;
    if (repliedSince_(String(data[r][c.email]), last)) {
      sh.getRange(r + 1, c.status + 1).setValue('Replied — owner to handle');
      continue;
    }
    const days = (Date.now() - new Date(last).getTime()) / 864e5;
    const gap = CONFIG.FOLLOWUP_DAYS[touches - 1] - (touches > 1 ? CONFIG.FOLLOWUP_DAYS[touches - 2] : 0);
    if (days >= gap) touch_(sh, r + 1, touches);
  }
}

function repliedSince_(email, since) {
  if (!email) return false;
  const d = Utilities.formatDate(new Date(since), 'UTC', 'yyyy/MM/dd');
  return GmailApp.search(`from:${email} after:${d}`, 0, 1).length > 0;
}
