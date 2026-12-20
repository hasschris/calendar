// Calendar widget for Scriptable: a small (2x2) Home Screen widget
// showing today's day and date and your next events, in your Outlook colours.
// First time: run this script once inside the Scriptable app to sign in.

const CLIENT_ID = 'c0a5e853-c137-4a35-9a1e-73887e85ce21';
const TENANT_ID = '5a0985df-7a8d-4ab8-a3c0-3e279e79695e';
const APP_URL = 'https://hasschris.github.io/calendar/';
const SCOPE = 'offline_access User.Read Calendars.Read MailboxSettings.Read';
const KEY = 'stmarys-calendar-refresh-token';
const AUTH = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0`;

const PRESET = {
  preset0:'#e74856', preset1:'#f7630c', preset2:'#a5663e', preset3:'#f2c80f', preset4:'#13a10e',
  preset5:'#00b7c3', preset6:'#8d9a3a', preset7:'#4f6bed', preset8:'#8764b8', preset9:'#c239b3',
  preset10:'#69797e', preset11:'#4c5a66', preset12:'#8a8886', preset13:'#5d5a58', preset14:'#323130',
  preset15:'#a4262c', preset16:'#ca5010', preset17:'#8e562e', preset18:'#c19c00', preset19:'#0b6a0b',
  preset20:'#038387', preset21:'#5c6b2a', preset22:'#2b3f9b', preset23:'#5c2e91', preset24:'#9e1e69'
};
const NOCOL = '#3a6ea5';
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

function build(data, note) {
  const w = new ListWidget();
  const g = new LinearGradient();
  g.colors = [new Color('#123461'), new Color('#0a2540')]; g.locations = [0, 1];
  w.backgroundGradient = g;
  w.setPadding(13, 14, 12, 14);
  w.url = APP_URL;
  w.refreshAfterDate = new Date(Date.now() + 15 * 60 * 1000);

  const now = new Date(), td = ymd(now);
  const head = w.addStack(); head.centerAlignContent();
  const num = head.addText(String(now.getDate()));
  num.font = Font.lightSystemFont(36); num.textColor = Color.white(); num.minimumScaleFactor = .8;
  head.addSpacer(8);
  const col = head.addStack(); col.layoutVertically();
  const day = col.addText(DAYS[now.getDay()]);
  day.font = Font.boldSystemFont(14); day.textColor = new Color('#ff8fab'); day.lineLimit = 1; day.minimumScaleFactor = .7;
  const mon = col.addText(MONTHS[now.getMonth()]);
  mon.font = Font.mediumSystemFont(12); mon.textColor = new Color('#b9c9db'); mon.lineLimit = 1;
  w.addSpacer(8);

  if (data.needsSignIn) {
    const t = w.addText('Open Scriptable and run this script once to sign in.');
    t.font = Font.systemFont(12); t.textColor = new Color('#b9c9db');
    w.addSpacer();
    return w;
  }

  const nowH = now.getHours() + now.getMinutes() / 60;
  const today = data.events.filter(e => (e.allDay ? e.date <= td && td < e.endDate : e.date === td) && (e.allDay || e.e > nowH));
  let list = today, label = '';
  if (!list.length) {
    const tm = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1), tms = ymd(tm);
    list = data.events.filter(e => e.allDay ? e.date <= tms && tms < e.endDate : e.date === tms);
    label = list.length ? 'Tomorrow' : '';
  }
  if (label) { const l = w.addText(label); l.font = Font.semiboldSystemFont(11); l.textColor = new Color('#8fd3ff'); w.addSpacer(3); }
  if (!list.length) {
    const t = w.addText('Nothing else today');
    t.font = Font.systemFont(13); t.textColor = new Color('#b9c9db');
  }
  for (const e of list.slice(0, 3)) {
    const row = w.addStack(); row.centerAlignContent();
    const bar = row.addStack(); bar.size = new Size(4, 26); bar.cornerRadius = 2; bar.backgroundColor = new Color(e.col);
    row.addSpacer(6);
    const txt = row.addStack(); txt.layoutVertically();
    const time = txt.addText(e.allDay ? 'All day' : t12(e.s));
    time.font = Font.semiboldSystemFont(10); time.textColor = new Color('#8fd3ff');
    const title = txt.addText(e.title);
    title.font = Font.semiboldSystemFont(12); title.textColor = Color.white(); title.lineLimit = 1;
    w.addSpacer(4);
  }
  if (list.length > 3) { const m = w.addText(`${list.length - 3} more`); m.font = Font.systemFont(10); m.textColor = new Color('#b9c9db'); }
  w.addSpacer();
  if (note) { const n = w.addText(note); n.font = Font.systemFont(9); n.textColor = new Color('#b9c9db'); }
  return w;
}

let data, note = '';
try { data = await loadData(); }
catch (e) {
  if (fm.fileExists(cachePath)) { data = JSON.parse(fm.readString(cachePath)); note = 'Offline, showing saved events'; }
  else if (!config.runsInWidget) { const a = new Alert(); a.title = 'Calendar widget'; a.message = e.message; a.addAction('OK'); await a.presentAlert(); data = { events: [] }; }
  else data = { events: [] };
}
const widget = build(data, note);
if (config.runsInWidget) Script.setWidget(widget);
else await widget.presentSmall();
Script.complete();
