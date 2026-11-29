/**
 * Grid Indigo – discovery call bookings → Delivery Hub (BT-17G, Google Apps Script, free).
 *
 * Every 15 minutes it reads the next 60 days (and the last 2 days) of the calendar that receives the
 * "Book a discovery call" appointments and tells the Hub who booked which slot. The Hub marks the matching
 * prospect (same email) as "call booked", or clears a cancelled booking. Calls already marked held are never changed.
 *
 * Script Properties (Project Settings > Script Properties):
 *   HUB_SYNC_URL    = https://<hub address>/api/discovery-sync
 *   HUB_INTAKE_SECRET = same value as PROSPECT_INTAKE_SECRET in Netlify
 *   CALENDAR_ID     = optional; blank = your main calendar
 * Setup: paste this file in a new Apps Script project (script.google.com, signed in as the calendar owner), Save,
 * set the properties, choose "setup" and click Run (approve permissions). Nothing here is secret.
 */

const OWN_DOMAINS = ['gridindigo.com', 'gridindigosystems@gmail.com'];

function setup() {
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncBookings').timeBased().everyMinutes(15).create();
  syncBookings();
}

function syncBookings() {
  const props = PropertiesService.getScriptProperties();
  const url = props.getProperty('HUB_SYNC_URL');
  const secret = props.getProperty('HUB_INTAKE_SECRET');
  if (!url || !secret) throw new Error('Set HUB_SYNC_URL and HUB_INTAKE_SECRET in Script Properties.');
  const cal = props.getProperty('CALENDAR_ID') ? CalendarApp.getCalendarById(props.getProperty('CALENDAR_ID')) : CalendarApp.getDefaultCalendar();
  const now = new Date();
  const from = new Date(now.getTime() - 2 * 86400000);
  const to = new Date(now.getTime() + 60 * 86400000);
  const seen = JSON.parse(props.getProperty('SEEN') || '{}'); // eventId -> "email|start"
  const current = {};
  const bookings = [];

  cal.getEvents(from, to).forEach((ev) => {
    const guests = ev.getGuestList().map((g) => g.getEmail().toLowerCase()).filter((m) => !OWN_DOMAINS.some((d) => m === d || m.endsWith('@' + d)));
    if (!guests.length) return;
    const start = ev.getStartTime().toISOString();
    current[ev.getId()] = guests[0] + '|' + start;
    if (seen[ev.getId()] !== current[ev.getId()]) bookings.push({ email: guests[0], start: start, cancelled: false });
  });
  // Events that disappeared (cancelled or deleted) before they happened.
  Object.keys(seen).forEach((id) => {
    if (current[id]) return;
    const [email, start] = seen[id].split('|');
    if (new Date(start) > now) bookings.push({ email: email, start: start, cancelled: true });
  });

  if (bookings.length) {
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-intake-secret': secret },
      payload: JSON.stringify({ bookings: bookings.slice(0, 200) }),
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) {
      console.error('Hub sync: ' + res.getResponseCode() + ' ' + res.getContentText());
      return; // try again next run
    }
    console.log(res.getContentText());
  }
  props.setProperty('SEEN', JSON.stringify(current));
}
