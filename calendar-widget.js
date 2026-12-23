// Calendar widget for Scriptable: a small (2x2) Home Screen widget
// showing today's day and date and your next events, in your Outlook colours,
// using the app's light Cloud look. On bank holidays and key church days it names the day under the date.
// First time: run this script once inside the Scriptable app to sign in.

const CLIENT_ID = 'c0a5e853-c137-4a35-9a1e-73887e85ce21';
const TENANT_ID = '5a0985df-7a8d-4ab8-a3c0-3e279e79695e';
const APP_URL = 'https://hasschris.github.io/calendar/';
const SCOPE = 'offline_access User.Read Calendars.Read MailboxSettings.Read';
const KEY = 'stmarys-calendar-refresh-token';
const AUTH = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0`;

// Outlook's 25 category colours, in the same softer shades the app uses.
const PRESET = {
  preset0:'#e5484d', preset1:'#f2853c', preset2:'#a8714a', preset3:'#f5c84c', preset4:'#43b05c',
  preset5:'#19a7a0', preset6:'#8f9a3c', preset7:'#4f9de0', preset8:'#7b5cd6', preset9:'#c2417f',
  preset10:'#7d8ea3', preset11:'#52606f', preset12:'#9aa1a9', preset13:'#6b7178', preset14:'#3a3f45',
  preset15:'#b4363c', preset16:'#d4692a', preset17:'#7a5235', preset18:'#c9a22a', preset19:'#2f8a46',
  preset20:'#137f7a', preset21:'#6b7430', preset22:'#2f62b8', preset23:'#5b3fa8', preset24:'#962f63'
};
const NOCOL = '#8a99b0';
const DAYS = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const PRE = /^\s*\d{1,2}(?:[.:]\d{2})?\s?(?:am|pm)\.?\s*/i;

const fm = FileManager.local();
const cachePath = fm.joinPath(fm.documentsDirectory(), 'calendar-widget-cache.json');
const pad = n => String(n).padStart(2, '0');
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const t12 = h => { const m = Math.round(h * 60), hh = Math.floor(m / 60) % 24, mm = m % 60; return (hh % 12 || 12) + (mm ? '.' + pad(mm) : '') + (hh < 12 ? 'am' : 'pm'); };
const wait = ms => new Promise(r => { const t = new Timer(); t.timeInterval = ms; t.schedule(r); });

function form(obj) { return Object.entries(obj).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join('&'); }
async function post(url, obj) {
  const r = new Request(url); r.method = 'POST';
  r.headers = { 'Content-Type': 'application/x-www-form-urlencoded' };
  r.body = form(obj);
  return r.loadJSON();
}

async function signIn() {
  const d = await post(`${AUTH}/devicecode`, { client_id: CLIENT_ID, scope: SCOPE });
  if (!d.user_code) throw new Error(d.error_description || 'Microsoft didn’t give a sign-in code.');
  Pasteboard.copy(d.user_code);
  const a = new Alert();
  a.title = 'Sign in to Microsoft';
  a.message = `Your code is ${d.user_code}. It’s already copied.\n\nTap Open, paste the code, sign in with your St Mary’s account, then come back to Scriptable.`;
  a.addAction('Open'); a.addCancelAction('Cancel');
  if (await a.presentAlert() === -1) throw new Error('Sign-in cancelled.');
  Safari.open(d.verification_uri);
  const b = new Alert();
  b.title = 'Finished signing in?';
  b.message = 'Tap Done once Microsoft says you’re signed in.';
  b.addAction('Done'); b.addCancelAction('Cancel');
  if (await b.presentAlert() === -1) throw new Error('Sign-in cancelled.');
  for (let i = 0; i < 20; i++) {
    const t = await post(`${AUTH}/token`, { grant_type: 'urn:ietf:params:oauth:grant-type:device_code', client_id: CLIENT_ID, device_code: d.device_code });
    if (t.access_token) { Keychain.set(KEY, t.refresh_token); return t.access_token; }
    if (t.error !== 'authorization_pending' && t.error !== 'slow_down') throw new Error(t.error_description || t.error);
    await wait((d.interval || 5) * 1000);
  }
  throw new Error('Sign-in took too long. Please run the script again.');
}

async function accessToken() {
  if (!Keychain.contains(KEY)) {
    if (config.runsInWidget) return null;
    return signIn();
  }
  const t = await post(`${AUTH}/token`, { grant_type: 'refresh_token', client_id: CLIENT_ID, scope: SCOPE, refresh_token: Keychain.get(KEY) });
  if (t.access_token) { if (t.refresh_token) Keychain.set(KEY, t.refresh_token); return t.access_token; }
  if (/invalid_grant|interaction_required/.test(t.error || '')) { Keychain.remove(KEY); if (!config.runsInWidget) return signIn(); return null; }
  throw new Error(t.error_description || 'Couldn’t reach Microsoft.');
}

async function graph(path, tok) {
  const r = new Request('https://graph.microsoft.com/v1.0' + path);
  r.headers = { Authorization: 'Bearer ' + tok, Prefer: 'outlook.timezone="Europe/London"' };
  return r.loadJSON();
}

async function loadData() {
  const tok = await accessToken();
  if (!tok) return { needsSignIn: true };
  const now = new Date();
  const from = ymd(now), to = ymd(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 2));
  const [ev, cats] = await Promise.all([
    graph(`/me/calendarView?startDateTime=${from}T00:00:00&endDateTime=${to}T00:00:00&$select=subject,start,end,isAllDay,categories,isCancelled&$orderby=start/dateTime&$top=60`, tok),
    graph('/me/outlook/masterCategories', tok)
  ]);
  if (ev.error) throw new Error(ev.error.message);
  const colours = {};
  for (const c of cats.value || []) colours[c.displayName.toLowerCase()] = PRESET[c.color] || NOCOL;
  const events = (ev.value || []).filter(e => !e.isCancelled).map(e => {
    const [sd, st] = e.start.dateTime.split('T'), [ed, et] = e.end.dateTime.split('T');
    const h = t => { const [a, b] = t.split(':').map(Number); return a + b / 60; };
    const col = (e.categories || []).map(c => colours[c.toLowerCase()]).find(Boolean) || NOCOL;
    return { title: (e.subject || '(No title)').replace(/\*\*/g, '').replace(PRE, '').trim() || '(No title)', date: sd, endDate: ed, s: e.isAllDay ? 0 : h(st), e: e.isAllDay ? 24 : (ed !== sd ? 24 : h(et)), allDay: !!e.isAllDay, col };
  });
  const data = { at: Date.now(), events };
  fm.writeString(cachePath, JSON.stringify(data));
  return data;
}

// Bank holidays (government list for England and Wales, saved on the phone) and church days (worked out from Easter).
const bhPath = fm.joinPath(fm.documentsDirectory(), 'calendar-widget-bankholidays.json');
async function bankHolidays() {
  let saved = fm.fileExists(bhPath) ? JSON.parse(fm.readString(bhPath)) : { at: 0, days: {} };
  if (Date.now() - saved.at > 7 * 864e5) {
    try {
      const d = await new Request('https://www.gov.uk/bank-holidays.json').loadJSON(), days = {};
      for (const x of d['england-and-wales'].events) days[x.date] = x.title.replace(/'/g, '’');
      saved = { at: Date.now(), days }; fm.writeString(bhPath, JSON.stringify(saved));
    } catch (e) {}
  }
  return saved.days;
}
function churchDay(d) {
  const y = d.getFullYear(), add = (x, n) => new Date(x.getFullYear(), x.getMonth(), x.getDate() + n);
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, dd = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - dd - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const ea = new Date(y, Math.floor((h + l - 7 * m + 114) / 31) - 1, ((h + l - 7 * m + 114) % 31) + 1);
  const xmas = new Date(y, 11, 25), n8 = new Date(y, 10, 8), list = [
    [add(ea, -46), 'Ash Wednesday'], [add(ea, -21), 'Mothering Sunday'], [add(ea, -7), 'Palm Sunday'], [add(ea, -3), 'Maundy Thursday'],
    [add(ea, -2), 'Good Friday'], [ea, 'Easter Day'], [add(ea, 49), 'Pentecost'], [add(xmas, -(xmas.getDay() || 7) - 21), 'Advent Sunday'],
    [add(n8, (7 - n8.getDay()) % 7), 'Remembrance Sunday'], [new Date(y, 11, 24), 'Christmas Eve'], [xmas, 'Christmas Day']];
  const hit = list.find(([x]) => ymd(x) === ymd(d));
  return hit ? hit[1] : '';
}

function build(data, note, sp) {
  const w = new ListWidget();
  const g = new LinearGradient();
  g.colors = [new Color('#ffffff'), new Color('#f2f5f9')]; g.locations = [0, 1];
  w.backgroundGradient = g;
  w.setPadding(14, 15, 14, 15);
  w.url = APP_URL;
  w.refreshAfterDate = new Date(Date.now() + 15 * 60 * 1000);

  const now = new Date(), td = ymd(now);
  const head = w.addStack(); head.centerAlignContent();
  const num = head.addText(String(now.getDate()));
  num.font = Font.lightSystemFont(sp && sp.name ? 34 : 32); num.textColor = new Color('#14213d'); num.minimumScaleFactor = .8;
  head.addSpacer(8);
  const col = head.addStack(); col.layoutVertically();
  const day = col.addText(DAYS[now.getDay()]);
  day.font = Font.boldSystemFont(14); day.textColor = new Color('#2f6fed'); day.lineLimit = 1; day.minimumScaleFactor = .7;
  const mon = col.addText(MONTHS[now.getMonth()]);
  mon.font = Font.mediumSystemFont(12); mon.textColor = new Color('#667085'); mon.lineLimit = 1;
  if (sp && sp.name) {
    const s = col.addText(sp.name);
    s.font = Font.boldSystemFont(11); s.textColor = new Color(sp.church ? '#6a4cc9' : '#2f8a46'); s.lineLimit = 1; s.minimumScaleFactor = .7;
  }
  w.addSpacer(); // spare room goes here, so the layout always fits with even edges

  if (data.needsSignIn) {
    const t = w.addText('Open Scriptable and run this script once to sign in.');
    t.font = Font.systemFont(12); t.textColor = new Color('#667085');
    w.addSpacer();
    return w;
  }

  const nowH = now.getHours() + now.getMinutes() / 60;
  const today = data.events.filter(e => (e.allDay ? e.date <= td && td < e.endDate : e.date === td) && (e.allDay || e.e > nowH));
  let list = today, label = 'Today';
  if (!list.length) {
    const tm = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1), tms = ymd(tm);
    list = data.events.filter(e => e.allDay ? e.date <= tms && tms < e.endDate : e.date === tms);
    if (list.length) label = 'Tomorrow';
  }
  // One line says which day this is and how many more events there are, leaving two events room to breathe.
  const max = 2, line = w.addStack(); line.centerAlignContent();
  const l = line.addText(note ? `${label}, ${note}` : label);
  l.font = Font.semiboldSystemFont(11); l.textColor = new Color('#667085'); l.lineLimit = 1;
  line.addSpacer();
  if (list.length > max) { const m = line.addText(`${list.length - max} more`); m.font = Font.mediumSystemFont(11); m.textColor = new Color('#667085'); m.lineLimit = 1; }
  w.addSpacer(5);
  if (!list.length) {
    const t = w.addText('Nothing else booked');
    t.font = Font.systemFont(13); t.textColor = new Color('#14213d');
    w.addSpacer();
  }
  list.slice(0, max).forEach((e, i) => {
    if (i) w.addSpacer(7);
    const row = w.addStack(); row.centerAlignContent();
    const bar = row.addStack(); bar.size = new Size(4, 26); bar.cornerRadius = 2; bar.backgroundColor = new Color(e.col);
    row.addSpacer(7);
    const txt = row.addStack(); txt.layoutVertically();
    const time = txt.addText(e.allDay ? 'All day' : t12(e.s));
    time.font = Font.semiboldSystemFont(10); time.textColor = new Color('#2f6fed'); time.lineLimit = 1;
    const title = txt.addText(e.title);
    title.font = Font.semiboldSystemFont(12); title.textColor = new Color('#14213d'); title.lineLimit = 1; title.minimumScaleFactor = .85;
  });
  if (list.length === 1) w.addSpacer();
  return w;
}

let data, note = '';
try { data = await loadData(); }
catch (e) {
  if (fm.fileExists(cachePath)) { data = JSON.parse(fm.readString(cachePath)); note = 'offline'; }
  else if (!config.runsInWidget) { const a = new Alert(); a.title = 'Calendar widget'; a.message = e.message; a.addAction('OK'); await a.presentAlert(); data = { events: [] }; }
  else data = { events: [] };
}
const today = new Date(), church = churchDay(today);
let bh = '';
try { bh = (await bankHolidays())[ymd(today)] || ''; } catch (e) {}
const widget = build(data, note, { name: church || bh, church: !!church });
if (config.runsInWidget) Script.setWidget(widget);
else await widget.presentSmall();
Script.complete();
