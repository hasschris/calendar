/* Calendar: a week-at-a-glance web app for a Microsoft 365 Outlook calendar.
   Everything is stored in Outlook itself, so the iPhone and Mac always see the same thing. */
(() => {
'use strict';

/* ================= Settings ================= */
const CLIENT_ID = 'c0a5e853-c137-4a35-9a1e-73887e85ce21';
const TENANT_ID = '5a0985df-7a8d-4ab8-a3c0-3e279e79695e';
const SCOPES = ['User.Read', 'Calendars.ReadWrite', 'MailboxSettings.ReadWrite'];
const TZ = 'Europe/London';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const HOME = { lat: 51.531, lon: -0.652 };   // Burnham, for weather and address suggestions
const H = 48;             // pixels per hour
const MORNING = 8;        // day and week views open at 8am
const POLL = 30 * 1000;   // check Outlook for changes every 30 seconds while open

const CATDEF = [
  { name: 'Services and worship', preset: 'preset8' },
  { name: 'Pastoral and groups', preset: 'preset7' },
  { name: 'Home and family', preset: 'preset1' },
  { name: 'Deliveries', preset: 'preset3' },
  { name: 'Rest and time off', preset: 'preset4' },
  { name: 'Red category', label: 'Reminders', preset: 'preset0' }
];
// Outlook's 25 category colours, shown in softer shades that suit the app.
// Outlook shows its own version of the same colour, so purple is purple everywhere.
const SHADES = [
  ['preset0', 'Red', '#e5484d'], ['preset1', 'Orange', '#f2853c'], ['preset2', 'Brown', '#a8714a'],
  ['preset3', 'Yellow', '#f5c84c'], ['preset4', 'Green', '#43b05c'], ['preset5', 'Teal', '#19a7a0'],
  ['preset6', 'Olive', '#8f9a3c'], ['preset7', 'Blue', '#4f9de0'], ['preset8', 'Purple', '#7b5cd6'],
  ['preset9', 'Cranberry', '#c2417f'], ['preset10', 'Steel', '#7d8ea3'], ['preset11', 'Dark steel', '#52606f'],
  ['preset12', 'Grey', '#9aa1a9'], ['preset13', 'Dark grey', '#6b7178'], ['preset14', 'Black', '#3a3f45'],
  ['preset15', 'Dark red', '#b4363c'], ['preset16', 'Dark orange', '#d4692a'], ['preset17', 'Dark brown', '#7a5235'],
  ['preset18', 'Dark yellow', '#c9a22a'], ['preset19', 'Dark green', '#2f8a46'], ['preset20', 'Dark teal', '#137f7a'],
  ['preset21', 'Dark olive', '#6b7430'], ['preset22', 'Dark blue', '#2f62b8'], ['preset23', 'Dark purple', '#5b3fa8'],
  ['preset24', 'Dark cranberry', '#962f63']
];
const SHADE = Object.fromEntries(SHADES.map(s => [s[0], s[2]]));
const NOCOL = '#8a99b0';

/* ================= Helpers ================= */
const $ = id => document.getElementById(id);
const WDN = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
const GDAY = ['sunday','monday','tuesday','wednesday','thursday','friday','saturday'];
const MON = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const NTH = ['first','second','third','fourth','last'];
const pad = n => String(n).padStart(2, '0');
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const fromYmd = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const addD = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
const today0 = () => { const n = new Date(); return new Date(n.getFullYear(), n.getMonth(), n.getDate()); };
const weekStart = d => addD(d, -((d.getDay() + 6) % 7));
const longDate = d => `${WDN[d.getDay()]} ${d.getDate()} ${MON[d.getMonth()]}`;
const shortDate = d => `${WDN[d.getDay()].slice(0,3)} ${d.getDate()} ${MON[d.getMonth()].slice(0,3)} ${d.getFullYear()}`;
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt = h => { const m = Math.round(h * 60); return pad(Math.floor(m / 60) % 24) + ':' + pad(m % 60); };
const toH = v => { const [a, b] = v.split(':').map(Number); return a + b / 60; };
const PRE = /^\s*\d{1,2}(?:[.:]\d{2})?\s?(?:am|pm)\.?\s*/i;
const t12 = h => { const m = Math.round(h * 60), hh = Math.floor(m / 60) % 24, mm = m % 60; return (hh % 12 || 12) + (mm ? '.' + pad(mm) : '') + (hh < 12 ? 'am' : 'pm'); };
const clean = t => String(t || '').replace(/\*\*/g, '').trim() || '(No title)';
const shown = e => e.allDay || PRE.test(clean(e.subject)) ? clean(e.subject) : `${t12(e.s)}. ${clean(e.subject)}`;
const withTime = (base, s) => `${t12(s)}. ${base.replace(PRE, '').trim()}`;
const isBand = e => e.e - e.s >= 6;
const ordinal = n => n + (n % 10 === 1 && n !== 11 ? 'st' : n % 10 === 2 && n !== 12 ? 'nd' : n % 10 === 3 && n !== 13 ? 'rd' : 'th');
const nthOf = d => NTH[Math.min(Math.floor((d.getDate() - 1) / 7), 4)];
const catLabel = n => (CATDEF.find(c => c.name.toLowerCase() === n.toLowerCase())?.label) || n;
const inMaster = n => master.has(String(n).toLowerCase());
const safeUrl = u => { try { const x = new URL(u); return /^(https?|mailto|tel):$/.test(x.protocol) ? x.href : ''; } catch (e) { return ''; } };
const fixUrl = u => { u = u.trim(); if (!u) return ''; if (!/^[a-z]+:/i.test(u)) u = 'https://' + u; return safeUrl(u); };
const mapsUrl = a => 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(a);
const local = { get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } }, set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} } };
function textOn(hex) {
  const v = [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16) / 255).map(c => c <= .03928 ? c / 12.92 : ((c + .055) / 1.055) ** 2.4);
  const L = .2126 * v[0] + .7152 * v[1] + .0722 * v[2];
  return (1.05 / (L + .05)) >= ((L + .05) / .067) ? '#ffffff' : '#0a2540';
}

/* ================= State ================= */
let pca = null, account = null;
const evMap = new Map();
const loaded = new Set();
const master = new Map();
const masters = new Map();       // series id -> series event, for describing repeats
let view = local.get('cal-view', 'week');
if (!['day','week','list','month'].includes(view)) view = 'week';
let anchor = today0();
let cur = null, editing = null, pick = null, scrollMorning = true;
let queue = local.get('cal-queue', []);
let flushing = false, polling = 0, lastSync = 0;
let search = { at: 0, list: [], loading: null };
let weather = local.get('cal-wx', { at: 0, days: {} });
let viewEditor = null, formEditor = null, notesTimer = 0, notesDirty = false;

/* ================= Messages ================= */
let toastT = 0;
function toast(msg, opt = {}) {
  const t = $('toast'), b = $('toast-b');
  $('toast-t').textContent = msg; t.hidden = false;
  b.hidden = !opt.action; b.textContent = opt.action || '';
  b.onclick = opt.action ? () => { t.hidden = true; opt.fn(); } : null;
  clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; }, opt.ms || (opt.action ? 6500 : 3400));
}
function ask(title, text, buttons) {
  return new Promise(res => {
    $('ask-h').textContent = title; $('ask-p').textContent = text;
    $('ask-btns').innerHTML = buttons.map((b, i) => `<button data-i="${i}" class="${b.cls || ''}">${esc(b.label)}</button>`).join('');
    $('ask').hidden = false;
    $('ask-btns').onclick = ev => { const x = ev.target.closest('button'); if (!x) return; $('ask').hidden = true; res(buttons[+x.dataset.i].key); };
    $('ask-btns').querySelector('button').focus();
  });
}

/* ================= Sign in and Outlook ================= */
class Offline extends Error { constructor() { super('You’re offline.'); this.offline = true; } }
class GErr extends Error { constructor(m, s) { super(m); this.status = s; } }
async function initAuth() {
  pca = new msal.PublicClientApplication({
    auth: { clientId: CLIENT_ID, authority: `https://login.microsoftonline.com/${TENANT_ID}`, redirectUri: location.origin + location.pathname.replace(/index\.html$/, ''), navigateToLoginRequestUrl: false },
    cache: { cacheLocation: 'localStorage' }
  });
  await pca.initialize();
  let r = null;
  try { r = await pca.handleRedirectPromise(); } catch (e) { if (navigator.onLine) throw e; }
  account = (r && r.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
}
async function token() {
  if (!navigator.onLine) throw new Offline();
  try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken; }
  catch (e) {
    if (!navigator.onLine || /network|post_request_failed|endpoints_resolution|timed_out/i.test((e.errorCode || '') + e.message)) throw new Offline();
    if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|no_tokens_found|consent_required/i.test(e.errorCode || '')) {
      await pca.acquireTokenRedirect({ scopes: SCOPES, account });
      return new Promise(() => {});
    }
    throw e;
  }
}
async function graph(path, opts = {}) {
  const t = await token();
  let res;
  try {
    res = await fetch(path.startsWith('http') ? path : GRAPH + path, {
      method: opts.method || 'GET',
      headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json', Prefer: `outlook.timezone="${TZ}", outlook.body-content-type="html"` },
      body: opts.body ? JSON.stringify(opts.body) : undefined
    });
  } catch (e) { throw new Offline(); }
  if (res.status === 204) return null;
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new GErr(data?.error?.message || `Outlook replied with an error (${res.status}).`, res.status);
  return data;
}

/* ================= Categories ================= */
async function loadCategories() {
  try {
    const d = await graph('/me/outlook/masterCategories');
    master.clear();
    for (const c of d.value || []) master.set(c.displayName.toLowerCase(), { id: c.id, name: c.displayName, color: c.color });
    for (const c of CATDEF) if (!master.has(c.name.toLowerCase())) {
      const made = await graph('/me/outlook/masterCategories', { method: 'POST', body: { displayName: c.name, color: c.preset } });
      master.set(made.displayName.toLowerCase(), { id: made.id, name: made.displayName, color: made.color });
    }
    // One-time update: earlier versions made Pastoral teal and Deliveries steel.
    if (!local.get('cal-cat-v2', false)) {
      for (const [n, from, to] of [['pastoral and groups', 'preset5', 'preset7'], ['deliveries', 'preset10', 'preset3']]) {
        const m = master.get(n);
        if (m && m.color === from && m.id) { await graph(`/me/outlook/masterCategories/${encodeURIComponent(m.id)}`, { method: 'PATCH', body: { color: to } }); m.color = to; }
      }
      local.set('cal-cat-v2', true);
    }
    local.set('cal-master', [...master.values()]);
  } catch (e) { if (!e.offline) toast('Couldn’t load your colour categories: ' + e.message); }
}
const shade = p => SHADE[p] || NOCOL;
function colourOf(e) {
  for (const n of e.cats || []) { const c = master.get(n.toLowerCase()); if (c && SHADE[c.color]) return SHADE[c.color]; }
  return NOCOL;
}
// The categories to offer: yours first in a fixed order, then any others by name.
// Outlook's spare starter categories ("Blue category" and so on) stay hidden unless an event uses one.
function catList() {
  const spare = /^(orange|yellow|green|blue|purple) category$/i;
  const used = new Set();
  for (const e of [...evMap.values(), ...search.list]) for (const c of e.cats || []) used.add(c.toLowerCase());
  const order = n => { const i = CATDEF.findIndex(c => c.name.toLowerCase() === n.toLowerCase()); return i < 0 ? 99 : i; };
  return [...master.values()]
    .filter(c => !spare.test(c.name) || used.has(c.name.toLowerCase()))
    .map(c => ({ id: c.id, name: c.name, label: catLabel(c.name), preset: c.color, hex: shade(c.color) }))
    .sort((a, b) => order(a.name) - order(b.name) || a.label.localeCompare(b.label));
}
function catChoices(sel) { return catList().map(c => ({ ...c, on: sel.some(x => x.toLowerCase() === c.name.toLowerCase()) })); }

/* ================= Notes: tidy Outlook's HTML and split out website and Teams details ================= */
const KEEP = new Set(['P','BR','B','STRONG','I','EM','U','UL','OL','LI','H1','H2','H3','H4','A','BLOCKQUOTE','DIV']);
const DROP = new Set(['SCRIPT','STYLE','HEAD','TITLE','META','LINK','IMG','SVG','IFRAME','OBJECT','EMBED','BUTTON','INPUT','SELECT','TEXTAREA','NOSCRIPT','TEMPLATE','VIDEO','AUDIO','CANVAS','FORM']);
const BLOCKISH = new Set(['TABLE','TBODY','THEAD','TR','TD','TH','SECTION','ARTICLE','HEADER','FOOTER','CENTER','PRE','ADDRESS','FIGURE','MAIN','ASIDE','NAV','H5','H6','DL','DT','DD','HR']);
function walk(src, dst) {
  for (const n of src.childNodes) {
    if (n.nodeType === 3) { dst.appendChild(document.createTextNode(n.nodeValue)); continue; }
    if (n.nodeType !== 1) continue;
    const tag = n.tagName.toUpperCase();
    if (DROP.has(tag)) continue;
    if (KEEP.has(tag)) {
      const el = document.createElement(tag === 'H1' || tag === 'H2' || tag === 'H4' ? 'H3' : tag === 'STRONG' ? 'B' : tag === 'EM' ? 'I' : tag);
      if (tag === 'A') { const u = safeUrl(n.getAttribute('href') || ''); if (u) { el.setAttribute('href', u); el.setAttribute('target', '_blank'); el.setAttribute('rel', 'noopener'); } }
      walk(n, el); dst.appendChild(el);
    } else if (BLOCKISH.has(tag)) {
      if (tag === 'HR') { dst.appendChild(document.createElement('BR')); continue; }
      const el = document.createElement('DIV'); walk(n, el); dst.appendChild(el);
    } else walk(n, dst);
  }
}
function sanitizeEl(html) {
  const doc = new DOMParser().parseFromString(html || '', 'text/html');
  const out = document.createElement('div'); walk(doc.body, out);
  let box = out;
  while (box.children.length === 1 && box.firstElementChild.tagName === 'DIV' && ![...box.childNodes].some(n => n.nodeType === 3 && n.nodeValue.trim())) box = box.firstElementChild;
  return box;
}
const sanitize = html => sanitizeEl(html).innerHTML;
function isBlank(html) { const d = document.createElement('div'); d.innerHTML = html; return !d.textContent.replace(/\u00a0/g, ' ').trim(); }
function splitBody(html, joinUrl) {
  const box = sanitizeEl(html);
  let web = '', teams = '';
  const first = [...box.children].find(c => c.textContent.trim());
  if (first && /^website:/i.test(first.textContent.trim())) { const a = first.querySelector('a'); web = a ? a.getAttribute('href') : first.textContent.replace(/^website:/i, '').trim(); first.remove(); }
  if (joinUrl || box.querySelector('a[href*="teams.microsoft.com"]')) {
    const kids = [...box.childNodes];
    let idx = kids.findIndex(n => n.nodeType === 1 && (/_{12,}/.test(n.textContent) || /Microsoft Teams/i.test(n.textContent)));
    if (idx < 0) idx = kids.findIndex(n => n.nodeType === 1 && n.querySelector && n.querySelector('a[href*="teams.microsoft.com"]'));
    if (idx >= 0) { const t = document.createElement('div'); kids.slice(idx).forEach(n => t.appendChild(n)); teams = t.innerHTML; }
  }
  const notes = box.innerHTML;
  return { web, notes: isBlank(notes) ? '' : notes, teams };
}
function joinBody(web, notes, teams) {
  const u = safeUrl(web);
  return (u ? `<p>Website: <a href="${esc(u)}">${esc(u)}</a></p>` : '') + (notes && !isBlank(notes) ? notes : '') + (teams || '');
}

/* ================= Events ================= */
function hm(t) { const [a, b] = t.split(':').map(Number); return a + b / 60; }
function norm(g) {
  const [sd, st] = g.start.dateTime.split('T');
  const [ed, et] = g.end.dateTime.split('T');
  const allDay = !!g.isAllDay;
  const s = allDay ? 0 : hm(st);
  let e = allDay ? 24 : hm(et);
  if (!allDay && ed !== sd) e = 24;
  const join = g.onlineMeeting?.joinUrl || '';
  const parts = splitBody(g.body?.content || '', join);
  const L = g.location || {};
  return {
    id: g.id, subject: g.subject || '', date: sd, endDate: allDay ? ed : sd, s, e: Math.max(e, s + 0.25), allDay,
    cats: g.categories || [], loc: L.displayName || '', web: parts.web, notes: parts.notes, teamsHtml: parts.teams,
    online: !!g.isOnlineMeeting, join, confId: g.onlineMeeting?.conferenceId || '',
    type: g.type || 'singleInstance', seriesId: g.seriesMasterId || (g.type === 'seriesMaster' ? g.id : ''),
    recurrence: g.recurrence || null, isOrganizer: g.isOrganizer !== false,
    attendees: (g.attendees || []).length, link: g.webLink || ''
  };
}
const SEL = 'subject,start,end,isAllDay,categories,location,body,type,seriesMasterId,isOrganizer,attendees,isCancelled,webLink,isOnlineMeeting,onlineMeeting';
const onDate = ds => [...evMap.values()]
  .filter(e => e.allDay ? (e.date <= ds && ds < e.endDate) : e.date === ds)
  .sort((a, b) => a.s - b.s || b.e - a.e);
const pendingIds = () => new Set(queue.map(o => o.id || o.tmp));

async function fetchRange(from, to, sel = SEL) {
  let url = `/me/calendarView?startDateTime=${from}T00:00:00&endDateTime=${to}T00:00:00&$select=${sel}&$orderby=start/dateTime&$top=200`;
  const out = [];
  while (url) { const d = await graph(url); out.push(...(d.value || [])); url = d['@odata.nextLink'] || null; }
  return out.filter(g => !g.isCancelled).map(norm);
}
function neededWeeks() {
  if (view === 'month') { const gs = weekStart(new Date(anchor.getFullYear(), anchor.getMonth(), 1)); return Array.from({ length: 7 }, (_, i) => ymd(addD(gs, 7 * i))); }
  const ws = weekStart(anchor); return [-1, 0, 1].map(i => ymd(addD(ws, 7 * i)));
}
let fetching = null;
async function ensure(force) {
  if (fetching) await fetching;
  const weeks = neededWeeks();
  const missing = (force ? weeks : weeks.filter(w => !loaded.has(w))).sort();
  if (!missing.length) return;
  const from = missing[0], to = ymd(addD(fromYmd(missing[missing.length - 1]), 7));
  fetching = (async () => {
    try {
      const list = await fetchRange(from, to);
      const keep = pendingIds();
      for (const [id, e] of evMap) if (e.date >= from && e.date < to && !keep.has(id) && !String(id).startsWith('tmp-')) evMap.delete(id);
      for (const e of list) if (!keep.has(e.id)) evMap.set(e.id, e);
      autoColour(list);
      for (let d = fromYmd(from); ymd(d) < to; d = addD(d, 7)) loaded.add(ymd(d));
      lastSync = Date.now(); saveCache(); render(); syncUI();
    } catch (e) {
      if (!e.offline) toast(e.message); syncUI();
    }
  })();
  await fetching; fetching = null;
}
function saveCache() {
  const lo = ymd(addD(today0(), -60)), hi = ymd(addD(today0(), 200));
  local.set('cal-cache', [...evMap.values()].filter(e => e.date >= lo && e.date <= hi));
}
function loadCache() {
  for (const e of local.get('cal-cache', [])) evMap.set(e.id, e);
  for (const c of local.get('cal-master', [])) master.set(c.name.toLowerCase(), c);
}

/* ================= Offline-safe changes =================
   Every change is shown straight away, saved in a queue on this device,
   and sent to Outlook as soon as there is a connection. */
function saveQueue() { local.set('cal-queue', queue); syncUI(); }
function applyBody(e, b) {
  if ('subject' in b) e.subject = b.subject;
  if ('isAllDay' in b) e.allDay = b.isAllDay;
  if (b.start) { const [d, t] = b.start.dateTime.split('T'); e.date = d; e.s = e.allDay ? 0 : hm(t); }
  if (b.end) { const [d, t] = b.end.dateTime.split('T'); e.endDate = e.allDay ? d : e.date; e.e = e.allDay ? 24 : (d !== e.date ? 24 : hm(t)); }
  if (b.categories) e.cats = b.categories;
  if (b.location) e.loc = b.location.displayName || '';
  if (b.body) { const p = splitBody(b.body.content, e.join); e.web = p.web; e.notes = p.notes; e.teamsHtml = p.teams || e.teamsHtml; }
  return e;
}
function change(op) {
  if (op.op === 'patch') {
    const c = queue.find(x => x.op === 'create' && x.tmp === op.id);
    if (c) { Object.assign(c.body, op.body); saveQueue(); flush(); return; }
    const p = queue.find(x => x.op === 'patch' && x.id === op.id);
    if (p) { Object.assign(p.body, op.body); saveQueue(); flush(); return; }
  }
  if (op.op === 'del') {
    const ci = queue.findIndex(x => x.op === 'create' && x.tmp === op.id);
    if (ci >= 0) { queue.splice(ci, 1); queue = queue.filter(x => x.id !== op.id); saveQueue(); return; }
    queue = queue.filter(x => !(x.op === 'patch' && x.id === op.id));
  }
  queue.push(op); saveQueue(); flush();
}
async function flush() {
  if (flushing || !queue.length || !navigator.onLine) { syncUI(); return; }
  flushing = true; syncUI();
  let refetch = false;
  while (queue.length) {
    const o = queue[0];
    try {
      if (o.op === 'create') {
        const g = await graph('/me/events', { method: 'POST', body: o.body });
        evMap.delete(o.tmp);
        const e = norm(g); evMap.set(e.id, e); madeIds.set(o.tmp, e.id);
        for (const x of queue) if (x.id === o.tmp) x.id = e.id;
        if (cur && cur.id === o.tmp) cur = e;
        if (o.body.recurrence) refetch = true;
        if (o.body.isOnlineMeeting) waitForTeams(e.id);
      } else if (o.op === 'patch') {
        const g = await graph(`/me/events/${encodeURIComponent(o.id)}`, { method: 'PATCH', body: o.body });
        if (g) { const e = norm(g); if (e.type !== 'seriesMaster') evMap.set(e.id, e); if (cur && cur.id === e.id) cur = e; }
        if (o.series) refetch = true;
      } else if (o.op === 'del') {
        try { await graph(`/me/events/${encodeURIComponent(o.id)}`, { method: 'DELETE' }); }
        catch (e) { if (e.status !== 404) throw e; }
        if (o.series) refetch = true;
      }
      queue.shift(); saveQueue();
    } catch (e) {
      if (e.offline) break;
      queue.shift(); saveQueue(); refetch = true;
      toast('Outlook didn’t accept a change: ' + e.message, { ms: 7000 });
    }
  }
  flushing = false; saveCache(); render(); syncUI();
  if (refetch) { search.at = 0; ensure(true); }
}
function syncUI() {
  const n = queue.length;
  $('dot').hidden = !n && navigator.onLine;
  const t = !navigator.onLine ? (n ? `You’re offline. ${n === 1 ? '1 change' : n + ' changes'} will sync when you’re back online.` : 'You’re offline. Showing your saved calendar.')
    : n ? (flushing ? 'Saving to Outlook…' : `${n === 1 ? '1 change' : n + ' changes'} waiting to sync.`)
    : lastSync ? `Up to date with Outlook at ${fmt(new Date(lastSync).getHours() + new Date(lastSync).getMinutes() / 60)}.` : 'Connecting to Outlook…';
  $('sync-text').textContent = t;
}

/* ================= Weather (Open-Meteo, free, no account) ================= */
async function loadWeather() {
  if (Date.now() - weather.at < 60 * 60 * 1000 || !navigator.onLine) return;
  try {
    const r = await fetch(`https://api.open-meteo.com/v1/forecast?latitude=${HOME.lat}&longitude=${HOME.lon}&daily=weather_code,temperature_2m_max,temperature_2m_min&timezone=Europe%2FLondon&forecast_days=16`);
    const d = await r.json();
    const days = {};
    d.daily.time.forEach((t, i) => { days[t] = { c: d.daily.weather_code[i], hi: Math.round(d.daily.temperature_2m_max[i]), lo: Math.round(d.daily.temperature_2m_min[i]) }; });
    weather = { at: Date.now(), days }; local.set('cal-wx', weather); render(); drawDrawer();
  } catch (e) {}
}
function wxKind(c) { return c === 0 ? 'sun' : c <= 2 ? 'part' : c === 3 ? 'cloud' : c <= 48 ? 'fog' : c <= 57 ? 'drizzle' : c <= 67 ? 'rain' : c <= 77 ? 'snow' : c <= 82 ? 'rain' : c <= 86 ? 'snow' : 'storm'; }
const WXNAME = { sun: 'Sunny', part: 'Sunny spells', cloud: 'Cloudy', fog: 'Foggy', drizzle: 'Drizzle', rain: 'Rain', snow: 'Snow', storm: 'Thunderstorms' };
function wxIcon(k) {
  const cloud = '<path d="M7 18h10a4 4 0 0 0 .6-7.95A5.5 5.5 0 0 0 7.1 9.6 4.2 4.2 0 0 0 7 18z" class="cl"/>';
  const sun = '<circle cx="12" cy="12" r="4" class="su"/><path d="M12 3v2M12 19v2M3 12h2M19 12h2M5.6 5.6l1.4 1.4M17 17l1.4 1.4M5.6 18.4 7 17M17 7l1.4-1.4" class="su"/>';
  const icons = {
    sun,
    part: '<circle cx="9" cy="8" r="3" class="su"/><path d="M9 2.5v1.2M3.5 8h1.2M5 4l.9.9M13 4l-.9.9" class="su"/><path d="M9 19h8.5a3.5 3.5 0 0 0 .5-6.96A4.8 4.8 0 0 0 9.2 11 3.9 3.9 0 0 0 9 19z" class="cl"/>',
    cloud,
    fog: '<path d="M4 10h16M6 14h12M5 18h14" class="cl"/>',
    drizzle: '<path d="M7 14h10a3.5 3.5 0 0 0 .5-6.96A5 5 0 0 0 7.1 6.6 3.7 3.7 0 0 0 7 14z" class="cl"/><path d="M9 17v1.5M13 17v1.5M11 20v1" class="ra"/>',
    rain: '<path d="M7 14h10a3.5 3.5 0 0 0 .5-6.96A5 5 0 0 0 7.1 6.6 3.7 3.7 0 0 0 7 14z" class="cl"/><path d="M8.5 17l-1 3M12.5 17l-1 3M16.5 17l-1 3" class="ra"/>',
    snow: '<path d="M7 14h10a3.5 3.5 0 0 0 .5-6.96A5 5 0 0 0 7.1 6.6 3.7 3.7 0 0 0 7 14z" class="cl"/><path d="M9 18h.01M12 20h.01M15 18h.01" class="sn" stroke-width="3"/>',
    storm: '<path d="M7 14h10a3.5 3.5 0 0 0 .5-6.96A5 5 0 0 0 7.1 6.6 3.7 3.7 0 0 0 7 14z" class="cl"/><path d="M12.5 14.5 10 18.5h3l-2 3.5" class="su"/>'
  };
  return `<svg viewBox="0 0 24 24" aria-hidden="true">${icons[k] || cloud}</svg>`;
}
function wxSmall(ds) { const w = weather.days[ds]; return w ? `<span class="wx" title="${WXNAME[wxKind(w.c)]}">${wxIcon(wxKind(w.c))}<span>${w.hi}°</span></span>` : ''; }

/* ================= Bank holidays and church days =================
   Bank holidays come from the government's England and Wales list (kept on this device for offline use).
   Church days are worked out from the date of Easter, so they never need updating. */
let specialOn = local.get('cal-special', true);
let bankHols = local.get('cal-bh', { at: 0, days: {} });
async function loadBankHols() {
  if (Date.now() - bankHols.at < 7 * 864e5 && Object.keys(bankHols.days).length) return;
  try {
    const res = await fetch('https://www.gov.uk/bank-holidays.json'); if (!res.ok) return;
    const d = await res.json(), days = {};
    for (const x of d['england-and-wales'].events) days[x.date] = x.title.replace(/'/g, '’');
    bankHols = { at: Date.now(), days }; local.set('cal-bh', bankHols); render();
  } catch (e) {}
}
function easter(y) {
  const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const mo = Math.floor((h + l - 7 * m + 114) / 31), dy = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(y, mo - 1, dy);
}
const churchCache = {};
function churchDays(y) {
  if (churchCache[y]) return churchCache[y];
  const e = easter(y), m = {}, put = (d, n) => { m[ymd(d)] = n; };
  put(addD(e, -46), 'Ash Wednesday'); put(addD(e, -21), 'Mothering Sunday'); put(addD(e, -7), 'Palm Sunday');
  put(addD(e, -3), 'Maundy Thursday'); put(addD(e, -2), 'Good Friday'); put(e, 'Easter Day'); put(addD(e, 49), 'Pentecost');
  const xmas = new Date(y, 11, 25), n8 = new Date(y, 10, 8);
  put(addD(xmas, -(xmas.getDay() || 7) - 21), 'Advent Sunday');
  put(addD(n8, (7 - n8.getDay()) % 7), 'Remembrance Sunday');
  put(new Date(y, 11, 24), 'Christmas Eve'); put(xmas, 'Christmas Day');
  return churchCache[y] = m;
}
// Harvest: 26 September in 2027, then the first Sunday in October. Only a suggestion until a Harvest event is booked.
function harvestDate(y) {
  if (y < 2027) return null;
  if (y === 2027) return new Date(2027, 8, 26);
  const o = new Date(y, 9, 1); return addD(o, (7 - o.getDay()) % 7);
}
const harvestSeen = {};
function harvestBooked(y) {
  const re = /harvest/i, a = `${y}-09-01`, b = `${y}-11-01`;
  if ([...evMap.values(), ...search.list].some(e => re.test(e.subject || '') && e.date >= a && e.date < b)) return true;
  if (harvestSeen[y] === undefined && navigator.onLine) {
    harvestSeen[y] = 'checking';
    fetchRange(a, b).then(l => { harvestSeen[y] = l.some(e => re.test(e.subject || '')); if (harvestSeen[y]) render(); }).catch(() => { harvestSeen[y] = 'unknown'; setTimeout(() => { delete harvestSeen[y]; }, 60000); });
  }
  return harvestSeen[y] === true;
}
const SHORT = { 'Advent Sunday': 'Advent', 'Christmas Eve': 'Christmas Eve', 'Christmas Day': 'Christmas', 'Ash Wednesday': 'Ash Wed', 'Mothering Sunday': 'Mothering Sun', 'Palm Sunday': 'Palm Sun', 'Maundy Thursday': 'Maundy Thu', 'Good Friday': 'Good Fri', 'Easter Day': 'Easter', 'Pentecost': 'Pentecost', 'Remembrance Sunday': 'Remembrance', 'Harvest (suggested)': 'Harvest?' };
function special(ds) {
  if (!specialOn) return null;
  const y = +ds.slice(0, 4), ch = churchDays(y)[ds] || '', bh = bankHols.days[ds] || '', hd = harvestDate(y);
  const hv = !ch && !!hd && ymd(hd) === ds && !harvestBooked(y);
  if (!ch && !bh && !hv) return null;
  const name = ch || (hv ? 'Harvest (suggested)' : bh);
  return { name, short: SHORT[name] || 'Bank hol', bh: !!bh, bhName: bh, cls: ch ? 'ch' : hv ? 'hv' : 'bh',
    title: hv ? 'Suggested date for Harvest. Add your Harvest event when the date is agreed.' : bh && ch && bh !== ch ? `${ch}, ${bh}` : bh ? `${name}, bank holiday` : name };
}
const spTag = (sp, full) => sp ? `<em class="sp ${sp.cls}" title="${esc(sp.title)}">${esc(full ? sp.name : sp.short)}</em>` : '';

/* ================= Drawing ================= */
function hours() { return '<div class="hrs">' + Array.from({ length: 24 }, (_, i) => `<div>${pad(i)}</div>`).join('') + '</div>'; }
function colHTML(ds, big) {
  const strip = big ? 27 : 15, step = big ? 26 : 10;
  const day = onDate(ds).filter(e => !e.allDay), bands = day.filter(isBand), rest = day.filter(e => !isBand(e));
  let out = '';
  for (const b of bands) {
    const c = colourOf(b);
    out += `<button class="band" data-id="${esc(b.id)}" style="top:${b.s * H}px;height:${(b.e - b.s) * H}px;--c:${c};--t:${textOn(c)}" aria-label="${esc(shown(b))}"><span>${esc(shown(b))}</span></button>`;
  }
  const placed = [];
  for (const e of rest) {
    let lv = 0;
    for (const p of placed) if (p.e > e.s && p.s < e.e) lv = Math.max(lv, p.lv + 1);
    placed.push({ s: e.s, e: e.e, lv });
    const ov = bands.some(b => b.s < e.e && b.e > e.s), c = colourOf(e);
    const end = big ? `<small>until ${fmt(e.e)}</small>` : '';
    out += `<button class="ev" data-id="${esc(e.id)}" style="top:${e.s * H}px;height:${Math.max((e.e - e.s) * H, 24)}px;left:${Math.min(lv * step, big ? 120 : 24)}px;right:${ov ? strip : 0}px;background:${c};color:${textOn(c)}"><span class="tt">${esc(shown(e))}</span>${end}<i class="rz" aria-hidden="true"></i></button>`;
  }
  const isT = ds === ymd(today0());
  if (isT) { const n = new Date(); out += `<div class="now" style="top:${(n.getHours() + n.getMinutes() / 60) * H}px"></div>`; }
  const sp = special(ds);
  return `<div class="col${isT ? ' tod' : ''}${sp && sp.bh ? ' bh' : ''}" data-date="${ds}">${out}</div>`;
}
const adBtn = (e, ds) => { const c = colourOf(e), n = dayDiff(fromYmd(e.date), fromYmd(e.endDate)); return `<button class="ad" data-id="${esc(e.id)}" style="background:${c};color:${textOn(c)}">${esc(shown(e))}${n > 1 ? `<small>Day ${dayDiff(fromYmd(e.date), fromYmd(ds)) + 1} of ${n}</small>` : ''}</button>`; };

// All-day events laid out as bars across a week (ws = its Monday). Overlapping bars go in separate rows (lanes).
// at/to are day positions 0 to 6; before/after say whether the event carries on outside this week.
function weekBars(ws, multiOnly) {
  const from = ymd(ws), end = ymd(addD(ws, 7)), lanes = [];
  return [...evMap.values()]
    .filter(e => e.allDay && e.date < end && e.endDate > from && (!multiOnly || dayDiff(fromYmd(e.date), fromYmd(e.endDate)) > 1))
    .sort((a, b) => a.date.localeCompare(b.date) || b.endDate.localeCompare(a.endDate) || String(a.id).localeCompare(String(b.id)))
    .map(e => {
      const at = Math.max(0, dayDiff(ws, fromYmd(e.date))), to = Math.min(6, dayDiff(ws, fromYmd(e.endDate)) - 1);
      let lane = lanes.findIndex(last => last < at); if (lane < 0) lane = lanes.length;
      lanes[lane] = to;
      return { e, at, to, lane, before: e.date < from, after: e.endDate > end };
    });
}
const barEnds = b => `${b.before ? ' from' : ''}${b.after ? ' on' : ''}`;
const barLabel = e => `${esc(shown(e))}, ${esc(rangeText(fromYmd(e.date), addD(fromYmd(e.endDate), -1)))}`;
function drawWeek() {
  const ws = weekStart(anchor), td = ymd(today0());
  $('days').innerHTML = '<span></span>' + Array.from({ length: 7 }, (_, i) => { const d = addD(ws, i), ds = ymd(d); const sp = special(ds); return `<button data-day="${ds}" class="${ds === td ? 'today' : ''}${sp && sp.bh ? ' bh' : ''}" aria-label="Open ${longDate(d)}${sp ? ', ' + esc(sp.title) : ''}">${WDN[d.getDay()].slice(0,3)}<b>${d.getDate()}</b>${wxSmall(ds)}${spTag(sp, innerWidth >= 700)}</button>`; }).join('');
  const bars = weekBars(ws, false);
  $('alld').hidden = !bars.length;
  $('alld').innerHTML = `<span style="grid-row:1/span ${Math.max(2, ...bars.map(b => b.lane + 1))}">all day</span>` + bars.map(b => { const c = colourOf(b.e); return `<button class="ad${barEnds(b)}" data-id="${esc(b.e.id)}" style="grid-column:${b.at + 2}/${b.to + 3};grid-row:${b.lane + 1};background:${c};color:${textOn(c)}" aria-label="${barLabel(b.e)}">${esc(shown(b.e))}</button>`; }).join('');
  $('grid').innerHTML = hours() + Array.from({ length: 7 }, (_, i) => colHTML(ymd(addD(ws, i)), false)).join('');
}
function drawDay() {
  const ds = ymd(anchor), all = onDate(ds).filter(e => e.allDay), w = weather.days[ds];
  const wx = w ? `<div class="wxline">${wxIcon(wxKind(w.c))}<span>${WXNAME[wxKind(w.c)]}, ${w.hi}° high, ${w.lo}° low</span></div>` : '';
  const sp = special(ds);
  const spl = sp ? `<div class="spline ${sp.cls}">${esc(sp.title)}</div>` : '';
  $('dayhead').innerHTML = spl + wx + all.map(e => adBtn(e, ds)).join('');
  $('dayhead').hidden = !spl && !wx && !all.length;
  $('dayv').innerHTML = hours() + colHTML(ds, true);
}
function drawList() {
  const ws = weekStart(anchor), td = ymd(today0());
  $('list').innerHTML = Array.from({ length: 7 }, (_, i) => {
    const d = addD(ws, i), ds = ymd(d), day = onDate(ds);
    const rows = day.length ? day.map(e => `<button class="li" data-id="${esc(e.id)}"><i style="background:${colourOf(e)}"></i><span>${e.allDay ? 'All day' : fmt(e.s) + '<small>to ' + fmt(e.e) + '</small>'}</span><strong>${esc(shown(e))}</strong></button>`).join('') : '<p class="empty">Nothing booked</p>';
    return `<div class="day"><h2 class="${ds === td ? 'tod' : ''}">${longDate(d)}${wxSmall(ds)}${spTag(special(ds), true)}</h2>${rows}</div>`;
  }).join('');
}
function drawMonth() {
  const first = new Date(anchor.getFullYear(), anchor.getMonth(), 1), gs = weekStart(first);
  const dim = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
  const cells = Math.ceil(((first.getDay() + 6) % 7 + dim) / 7) * 7, td = ymd(today0());
  // Fill the screen: the header's height sets how tall each week row can be, and taller boxes show more events.
  const hh = document.querySelector('header').getBoundingClientRect().height;
  document.documentElement.style.setProperty('--hh', hh + 'px');
  const cellH = Math.max(92, (innerHeight - hh - 12) / (cells / 7));
  const nameLine = innerWidth >= 1000 ? 11 : 21, ROW = 17;
  let h = '';
  for (let w = 0; w < cells; w += 7) {
    const mon = addD(gs, w), sps = Array.from({ length: 7 }, (_, i) => special(ymd(addD(mon, i))));
    let bars = weekBars(mon, true);
    // Bars start below any bank holiday or church day names on the days they cover, so nothing is hidden.
    const nameH = bars.some(b => sps.some((s, i) => s && i >= b.at && i <= b.to)) ? nameLine + 3 : 0;
    const most = Math.max(1, Math.floor((cellH - 41 - nameH) / ROW) - 1);
    const tooMany = bars.filter(b => b.lane >= most); bars = bars.filter(b => b.lane < most);
    const barIds = new Set([...bars, ...tooMany].map(b => b.e.id));
    h += '<div class="mw">';
    for (let i = 0; i < 7; i++) {
      const d = addD(mon, i), ds = ymd(d), inM = d.getMonth() === first.getMonth(), sp = sps[i];
      const day = onDate(ds).filter(e => !barIds.has(e.id)), here = b => b.at <= i && i <= b.to;
      const lanes = Math.max(0, ...bars.filter(here).map(b => b.lane + 1)), extra = tooMany.filter(here).length;
      const top = lanes ? nameH : sp ? nameLine + 3 : 0;
      const room = Math.max(0, Math.floor((cellH - 41 - top) / ROW) - lanes);
      const show = day.length + extra > room || extra ? Math.max(0, Math.min(day.length, room - 1)) : day.length;
      const evs = day.slice(0, show).map(e => { const c = colourOf(e); return `<span class="mb" style="background:${c};color:${textOn(c)}">${esc(shown(e))}</span>`; }).join('');
      const left = day.length - show + extra, name = spTag(sp, innerWidth >= 700);
      const gap = lanes ? (nameH ? `<span class="msp" style="height:${nameH - 2}px">${name}</span>` : '') + `<span class="msp" style="height:${lanes * ROW - 2}px"></span>` : name;
      h += `<button class="mc${inM ? '' : ' out'}${ds === td ? ' today' : ''}${sp && sp.bh ? ' bh' : ''}" data-day="${ds}" aria-label="${longDate(d)}${sp ? ', ' + esc(sp.title) : ''}"><b>${d.getDate()}</b>${wxSmall(ds)}${gap}${evs}${left ? `<span class="more">${left} more</span>` : ''}</button>`;
    }
    h += bars.map(b => { const c = colourOf(b.e); return `<button class="mspan${barEnds(b)}" data-id="${esc(b.e.id)}" style="--a:${b.at};--n:${b.to - b.at + 1};top:${38 + nameH + b.lane * ROW}px;background:${c};color:${textOn(c)}" aria-label="${barLabel(b.e)}">${esc(shown(b.e))}</button>`; }).join('') + '</div>';
  }
  $('month').innerHTML = h;
}
function setTitle() {
  const yr = d => d.getFullYear() !== today0().getFullYear() ? ' ' + d.getFullYear() : '';
  let t;
  if (view === 'day') t = `${WDN[anchor.getDay()].slice(0,3)} ${anchor.getDate()} ${MON[anchor.getMonth()].slice(0,3)}${yr(anchor)}`;
  else if (view === 'month') t = `${MON[anchor.getMonth()]}${yr(anchor)}`;
  else { const a = weekStart(anchor), b = addD(a, 6); t = a.getMonth() === b.getMonth() ? `${a.getDate()} to ${b.getDate()} ${MON[b.getMonth()].slice(0,3)}` : `${a.getDate()} ${MON[a.getMonth()].slice(0,3)} to ${b.getDate()} ${MON[b.getMonth()].slice(0,3)}`; }
  $('title').textContent = t;
  $('todayNum').textContent = today0().getDate();
}
function render() {
  $('grid').hidden = view !== 'week'; $('days').hidden = view !== 'week'; if (view !== 'week') $('alld').hidden = true;
  $('dayv').hidden = view !== 'day'; if (view !== 'day') $('dayhead').hidden = true;
  $('list').hidden = view !== 'list';
  $('month').hidden = view !== 'month'; $('mhead').hidden = view !== 'month';
  if (view === 'week') drawWeek(); else if (view === 'day') drawDay(); else if (view === 'list') drawList(); else drawMonth();
  setTitle();
  if (scrollMorning) { scrollMorning = false; userScrolled = false; morningView = view; requestAnimationFrame(toMorning); }
  else if (!userScrolled && morningView === view) requestAnimationFrame(toMorning);
}
let userScrolled = true, morningView = '';
function toMorning() {
  if (view !== 'week' && view !== 'day') { scrollTo(0, 0); return; }
  const g = $(view === 'week' ? 'grid' : 'dayv');
  const top = g.getBoundingClientRect().top + scrollY + 8 - document.querySelector('header').getBoundingClientRect().height + MORNING * H;
  scrollTo(0, Math.max(0, top));
}
function go() { render(); ensure(); }
function setView(v) { view = v; scrollMorning = true; local.set('cal-view', v); closeDrawer(); go(); }
function goToday() { anchor = today0(); scrollMorning = true; go(); }
function shift(n) {
  if (view === 'day') anchor = addD(anchor, n);
  else if (view === 'month') anchor = new Date(anchor.getFullYear(), anchor.getMonth() + n, 1);
  else anchor = addD(anchor, 7 * n);
  go();
  const v = $('views'); v.classList.remove('sl', 'sr'); void v.offsetWidth; v.classList.add(n > 0 ? 'sl' : 'sr');
}

/* ================= Mini month (used in the form and the menu) ================= */
function miniMonth(box, state, onPick) {
  const draw = () => {
    const first = new Date(state.m.getFullYear(), state.m.getMonth(), 1), gs = weekStart(first);
    const dim = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
    const cells = Math.ceil(((first.getDay() + 6) % 7 + dim) / 7) * 7, td = ymd(today0()), ps = state.sel ? ymd(state.sel) : '';
    let g = ['M','T','W','T','F','S','S'].map(x => `<span>${x}</span>`).join('');
    const fs = state.from ? ymd(state.from) : '';
    for (let i = 0; i < cells; i++) { const d = addD(gs, i), ds = ymd(d); g += `<button type="button" data-pick="${ds}" class="${d.getMonth() !== first.getMonth() ? 'out ' : ''}${ds === td ? 'tod ' : ''}${fs && ps && fs <= ds && ds < ps ? 'rng' : ''}" aria-pressed="${ds === ps}" aria-label="${longDate(d)}">${d.getDate()}</button>`; }
    box.innerHTML = `<div class="mini-top"><button type="button" data-mv="-1" aria-label="Previous month"><svg viewBox="0 0 24 24"><path d="M15 5l-7 7 7 7"/></svg></button><b>${MON[first.getMonth()]} ${first.getFullYear()}</b><button type="button" data-mv="1" aria-label="Next month"><svg viewBox="0 0 24 24"><path d="M9 5l7 7-7 7"/></svg></button></div><div class="mini-grid">${g}</div>`;
  };
  box.onclick = ev => {
    const mv = ev.target.closest('[data-mv]'); if (mv) { state.m = new Date(state.m.getFullYear(), state.m.getMonth() + Number(mv.dataset.mv), 1); draw(); return; }
    const p = ev.target.closest('[data-pick]'); if (p) { state.sel = fromYmd(p.dataset.pick); draw(); onPick(state.sel); }
  };
  draw();
  return draw;
}

/* ================= Categories manager ================= */
const CHEV = '<svg viewBox="0 0 24 24"><path d="M9 5l7 7-7 7"/></svg>';
function drawCatsMenu() {
  $('dr-cats').innerHTML = catList().map(c => `<button class="catrow" data-catname="${esc(c.name)}"><i style="background:${c.hex}"></i><span>${esc(c.label)}</span>${CHEV}</button>`).join('');
}
let catEdit = null;
function drawColGrid() {
  $('c-cols').innerHTML = SHADES.map(([p, n, h]) => `<button type="button" class="sw" data-preset="${p}" aria-pressed="${p === catEdit.color}" aria-label="${n}" title="${n}" style="background:${h};color:${textOn(h)}">${TICK}</button>`).join('');
  const s = SHADES.find(x => x[0] === catEdit.color); $('c-colname').textContent = s ? s[1] : '';
}
function openCat(name) {
  closeDrawer(); saveNotesNow(); cur = null; editing = null;
  const c = name ? catList().find(x => x.name === name) : null;
  catEdit = { orig: c, color: c ? c.preset : 'preset7' };
  show('s-cat');
  $('c-h').textContent = c ? 'Edit category' : 'New category';
  $('c-name').value = c ? c.label : '';
  const fixed = c && c.name.toLowerCase() === 'red category';
  $('c-name').readOnly = !!fixed;
  $('c-hint').textContent = fixed ? 'Reminders is Outlook’s Red category, so its name stays the same.' : c ? 'Changes go straight to Outlook, so they show on your iPhone, Mac and in Outlook.' : 'Your new category is added to Outlook, so it shows everywhere.';
  $('c-del').hidden = !c || fixed;
  $('c-words').value = c ? (rules[c.name] || []).join(', ') : '';
  $('c-warn').hidden = true; $('c-save').disabled = false;
  drawColGrid(); openSheet();
  if (!c) $('c-name').focus();
}
const catKey = e => (e.type === 'occurrence' || e.type === 'exception') && e.seriesId ? e.seriesId : e.id;
async function eventsUsing(name) {
  await loadSearch();
  const lc = name.toLowerCase(), seen = new Map();
  for (const e of [...search.list, ...evMap.values()]) if ((e.cats || []).some(c => c.toLowerCase() === lc)) seen.set(catKey(e), e);
  return [...seen.values()];
}
async function moveEvents(from, to) {
  const list = await eventsUsing(from), lc = from.toLowerCase();
  for (const e of list) {
    const cats = [...(to ? [to] : []), ...e.cats.filter(c => c.toLowerCase() !== lc && (!to || c.toLowerCase() !== to.toLowerCase()))];
    const series = catKey(e) !== e.id;
    for (const x of [...evMap.values(), ...search.list]) if (catKey(x) === catKey(e)) x.cats = cats;
    change({ op: 'patch', id: catKey(e), body: { categories: cats }, series });
  }
  return list.length;
}
/* ================= Colour rules =================
   Events with no colour get one from words in their title, saved to Outlook.
   The rules themselves are kept in Outlook too (in a small settings event on 1 January 2000),
   so the iPhone and the Mac always use the same rules. */
const DEFAULT_RULES = {
  'Services and worship': ['The 9', 'The 11', 'Service', 'Mass', 'Communion', 'Eucharist', 'Baptism', 'Wedding', 'Funeral', 'Carol service', 'Carols by Candlelight', 'Harvest'],
  'Pastoral and groups': ['Small Group', 'Visit', 'Pastoral', 'Meet'],
  'Home and family': ['Keith', 'Mum'],
  'Deliveries': ['Deliveries', 'Uber', 'Just Eat'],
  'Rest and time off': ['Time Off', 'Sabbath', 'Day off', 'Holiday', 'Annual leave']
};
const SETTINGS_TITLE = 'Calendar app settings';
let rules = local.get('cal-rules', null) || DEFAULT_RULES;
let rulesId = local.get('cal-rules-id', '');
const noColour = new Set(local.get('cal-nocolour', []));
const autoDone = new Set(); // keys coloured in this session, so a series is only sent once
const enc = o => btoa(unescape(encodeURIComponent(JSON.stringify(o))));
const dec = s => JSON.parse(decodeURIComponent(escape(atob(s))));
async function loadRules() {
  try {
    const d = await graph('/me/calendarView?startDateTime=2000-01-01T00:00:00&endDateTime=2000-01-02T00:00:00&$select=subject,body&$top=20');
    const ev = (d.value || []).find(x => x.subject === SETTINGS_TITLE);
    if (!ev) return;
    const m = (ev.body?.content || '').replace(/<[^>]+>/g, '').match(/CALAPP:([A-Za-z0-9+\/=]+)/);
    if (m) { rules = dec(m[1]).rules || rules; rulesId = ev.id; local.set('cal-rules', rules); local.set('cal-rules-id', rulesId); }
  } catch (e) {}
}
async function saveRules() {
  local.set('cal-rules', rules);
  const content = `Please leave this event in place. It keeps the colour rules for your Calendar app, so your iPhone and Mac stay in step.\n\nCALAPP:${enc({ rules })}`;
  if (rulesId) {
    try { await graph(`/me/events/${encodeURIComponent(rulesId)}`, { method: 'PATCH', body: { body: { contentType: 'text', content } } }); return; }
    catch (e) { if (e.status !== 404) throw e; }
  }
  const g = await graph('/me/events', { method: 'POST', body: {
    subject: SETTINGS_TITLE, isAllDay: true, showAs: 'free', isReminderOn: false,
    start: { dateTime: '2000-01-01T00:00:00', timeZone: TZ }, end: { dateTime: '2000-01-02T00:00:00', timeZone: TZ },
    body: { contentType: 'text', content }
  } });
  rulesId = g.id; local.set('cal-rules-id', rulesId);
}
const kwRe = k => new RegExp('(^|[^a-z0-9])' + k.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '($|[^a-z0-9])', 'i');
function ruleFor(subject) {
  const t = clean(subject).toLowerCase();
  for (const c of catList()) for (const w of rules[c.name] || []) if (w.trim() && kwRe(w.trim()).test(t)) return c.name;
  return '';
}
function autoColour(list) {
  if (!master.size) return 0;
  let n = 0;
  for (const e of list) {
    if (!e || String(e.id).startsWith('tmp-') || e.subject === SETTINGS_TITLE || (e.cats || []).some(inMaster)) continue;
    const k = catKey(e); if (autoDone.has(k) || noColour.has(k)) continue;
    const cat = ruleFor(e.subject); if (!cat) continue;
    autoDone.add(k); n++;
    const cats = [cat, ...(e.cats || [])];
    for (const x of [...evMap.values(), ...search.list]) if (catKey(x) === k) x.cats = cats;
    change({ op: 'patch', id: k, body: { categories: cats }, series: k !== e.id });
  }
  if (n) { render(); saveCache(); }
  return n;
}
async function sweep(manual) {
  if (!navigator.onLine) { if (manual) toast('You need to be online to do this.'); return; }
  if (manual) { closeDrawer(); toast('Checking your events from the past year and the year ahead…'); }
  search.at = 0; await loadSearch();
  const n = autoColour([...search.list, ...evMap.values()]);
  local.set('cal-sweep1', true);
  if (n || manual) toast(n ? `Colouring ${n === 1 ? '1 event or series' : n + ' events and series'} in Outlook.` : 'Everything that matches your rules already has a colour.', { ms: 5000 });
}
const parseWords = s => [...new Set(s.split(',').map(w => w.trim()).filter(Boolean))];

async function saveCat() {
  const w = $('c-warn'), fail = m => { w.textContent = m; w.hidden = false; };
  if (!navigator.onLine) return fail('You need to be online to change categories.');
  const o = catEdit.orig, name = $('c-name').value.trim();
  if (!name) return fail('Please give the category a name.');
  const clash = master.get(name.toLowerCase());
  const renaming = o && !$('c-name').readOnly && name !== o.label;
  if ((!o || renaming) && clash && (!o || clash.name !== o.name)) return fail('You already have a category with that name.');
  $('c-save').disabled = true;
  try {
    const words = parseWords($('c-words').value);
    let key = o ? o.name : '';
    if (!o) {
      const made = await graph('/me/outlook/masterCategories', { method: 'POST', body: { displayName: name, color: catEdit.color } });
      master.set(made.displayName.toLowerCase(), { id: made.id, name: made.displayName, color: made.color });
      key = made.displayName;
      toast(`Added “${name}”.`);
    } else if (renaming) {
      const ok = await ask(`Rename to “${name}”?`, 'Outlook can’t rename a category, so the app will make a new one and move your events across from the past year and the year ahead.', [{ key: 'y', label: 'Rename', cls: 'main' }, { key: '', label: 'Cancel' }]);
      if (!ok) { $('c-save').disabled = false; return; }
      const made = await graph('/me/outlook/masterCategories', { method: 'POST', body: { displayName: name, color: catEdit.color } });
      master.set(made.displayName.toLowerCase(), { id: made.id, name: made.displayName, color: made.color });
      const n = await moveEvents(o.name, made.displayName);
      await graph(`/me/outlook/masterCategories/${encodeURIComponent(o.id)}`, { method: 'DELETE' });
      master.delete(o.name.toLowerCase());
      delete rules[o.name]; key = made.displayName;
      toast(`Renamed. ${n === 1 ? '1 event' : n + ' events'} moved across.`);
    } else if (catEdit.color !== o.preset) {
      await graph(`/me/outlook/masterCategories/${encodeURIComponent(o.id)}`, { method: 'PATCH', body: { color: catEdit.color } });
      master.get(o.name.toLowerCase()).color = catEdit.color;
      toast('Colour changed everywhere.');
    }
    const before = JSON.stringify(rules[key] || []);
    if (words.length) rules[key] = words; else delete rules[key];
    const rulesChanged = before !== JSON.stringify(rules[key] || []) || renaming;
    local.set('cal-master', [...master.values()]);
    closeSheet(); render(); saveCache();
    if (rulesChanged) {
      await saveRules();
      const n = autoColour([...search.list, ...evMap.values()]);
      if (!o || renaming || catEdit.color === o.preset) toast(n ? `Rules saved. Colouring ${n === 1 ? '1 matching event' : n + ' matching events'}.` : 'Rules saved.');
    }
  } catch (err) { $('c-save').disabled = false; fail(err.offline ? 'You need to be online to change categories.' : 'Outlook didn’t accept that: ' + err.message); }
}
async function deleteCat() {
  const o = catEdit.orig; if (!o) return;
  if (!navigator.onLine) { $('c-warn').textContent = 'You need to be online to delete a category.'; $('c-warn').hidden = false; return; }
  $('c-warn').textContent = 'Checking which events use it…'; $('c-warn').hidden = false;
  const list = await eventsUsing(o.name); $('c-warn').hidden = true;
  const n = list.length, others = catList().filter(c => c.name !== o.name);
  let key = await ask(`Delete “${o.label}”?`, n ? `${n === 1 ? '1 event uses' : n + ' events use'} it in the past year and the year ahead. They’ll keep all their details but lose this colour unless you move them first.` : 'No events in the past year or the year ahead use it.',
    n ? [{ key: 'move', label: 'Move them to another category', cls: 'main' }, { key: 'del', label: 'Delete and leave them without a colour', cls: 'bad' }, { key: '', label: 'Cancel' }]
      : [{ key: 'del', label: 'Delete', cls: 'bad' }, { key: '', label: 'Cancel', cls: 'main' }]);
  if (!key) return;
  let target = '';
  if (key === 'move') {
    target = await ask('Move them to…', `Choose the category for the events that use “${o.label}”.`, [...others.map(c => ({ key: c.name, label: c.label })), { key: '', label: 'Cancel' }]);
    if (!target) return;
  }
  try {
    if (key === 'move') await moveEvents(o.name, target);
    else for (const x of [...evMap.values(), ...search.list]) x.cats = (x.cats || []).filter(c => c.toLowerCase() !== o.name.toLowerCase());
    await graph(`/me/outlook/masterCategories/${encodeURIComponent(o.id)}`, { method: 'DELETE' });
    master.delete(o.name.toLowerCase()); local.set('cal-master', [...master.values()]);
    if (rules[o.name]) { delete rules[o.name]; saveRules().catch(() => {}); }
    closeSheet(); render(); saveCache();
    toast(key === 'move' ? `Deleted. ${n === 1 ? '1 event' : n + ' events'} moved to ${catLabel(target)}.` : `Deleted “${o.label}”.`);
  } catch (err) { toast('Outlook didn’t accept that: ' + err.message); }
}

/* ================= Menu ================= */
let drState = { m: today0(), sel: null }, drDraw = null;
function drawDrawer() {
  const t = today0(), w = weather.days[ymd(t)];
  $('dr-date').textContent = longDate(t);
  { const sp = special(ymd(t)); if (sp) $('dr-date').insertAdjacentHTML('beforeend', `<span class="dr-sp ${sp.cls}">${esc(sp.name)}</span>`); }
  $('sp-on').checked = specialOn;
  $('dr-wx').innerHTML = w ? `${wxIcon(wxKind(w.c))}<span>${WXNAME[wxKind(w.c)]} in Burnham, ${w.hi}° high, ${w.lo}° low</span>` : '';
  for (const b of document.querySelectorAll('.dr-views button')) b.setAttribute('aria-pressed', b.dataset.view === view);
  drawCatsMenu(); syncUI();
}
function openDrawer() {
  drawDrawer(); drState = { m: new Date(anchor.getFullYear(), anchor.getMonth(), 1), sel: anchor };
  drDraw = miniMonth($('dr-mini'), drState, d => { anchor = d; if (view === 'month') view = 'day'; scrollMorning = true; closeDrawer(); go(); });
  $('drawer').hidden = false; $('menu').setAttribute('aria-expanded', 'true');
}
function closeDrawer() { $('drawer').hidden = true; $('menu').setAttribute('aria-expanded', 'false'); }

/* ================= Notes editor ================= */
const TB = [
  ['h', '<b style="font-size:17px">H</b>', 'Heading'], ['p', '<span style="font-size:15px">Aa</span>', 'Body text'], ['|'],
  ['bold', '<b>B</b>', 'Bold'], ['italic', '<i style="font-family:Georgia,serif">I</i>', 'Italic'], ['underline', '<u>U</u>', 'Underline'], ['|'],
  ['insertUnorderedList', '<svg viewBox="0 0 24 24"><path d="M9 6h11M9 12h11M9 18h11"/><circle cx="4.5" cy="6" r="1"/><circle cx="4.5" cy="12" r="1"/><circle cx="4.5" cy="18" r="1"/></svg>', 'Bullet points'],
  ['insertOrderedList', '<svg viewBox="0 0 24 24"><path d="M10 6h10M10 12h10M10 18h10"/><path d="M4 5h1.5v4M4 9h3M4 14.5a1.5 1.5 0 1 1 2.6 1L4 18.5h3" stroke-width="1.6"/></svg>', 'Numbered points'],
  ['check', '<svg viewBox="0 0 24 24"><rect x="4" y="4" width="16" height="16" rx="3"/><path d="M8 12.5l3 3 5-6"/></svg>', 'Tick box'], ['|'],
  ['outdent', '<svg viewBox="0 0 24 24"><path d="M11 6h9M11 12h9M11 18h9M7 9l-3 3 3 3"/></svg>', 'Indent less'],
  ['indent', '<svg viewBox="0 0 24 24"><path d="M11 6h9M11 12h9M11 18h9M4 9l3 3-3 3"/></svg>', 'Indent more']
];
function makeEditor(box, onChange) {
  box.innerHTML = `<div class="tb">${TB.map(b => b[0] === '|' ? '<span class="sep"></span>' : `<button type="button" data-cmd="${b[0]}" aria-label="${b[2]}" title="${b[2]}">${b[1]}</button>`).join('')}</div><div class="ed" contenteditable="true" data-ph="Add notes, lists or tick boxes"></div>`;
  const ed = box.querySelector('.ed');
  const blockOf = n => { while (n && n !== ed) { if (n.nodeType === 1 && /^(P|DIV|LI|H3|BLOCKQUOTE)$/.test(n.tagName)) return n; n = n.parentNode; } return null; };
  const curBlock = () => { const s = getSelection(); return s.rangeCount ? blockOf(s.getRangeAt(0).startContainer) : null; };
  box.querySelector('.tb').addEventListener('pointerdown', ev => {
    const b = ev.target.closest('[data-cmd]'); if (!b) return;
    ev.preventDefault();
    if (!ed.contains(getSelection().anchorNode)) { ed.focus(); const r = document.createRange(); r.selectNodeContents(ed); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
    const c = b.dataset.cmd;
    if (c === 'h') document.execCommand('formatBlock', false, 'h3');
    else if (c === 'p') document.execCommand('formatBlock', false, 'p');
    else if (c === 'check') {
      let bl = curBlock();
      if (!bl) { document.execCommand('formatBlock', false, 'p'); bl = curBlock(); }
      if (bl) {
        const t = bl.firstChild && bl.firstChild.nodeType === 3 ? bl.firstChild : null;
        if (t && /^[☐☑]\s?/.test(t.nodeValue)) t.nodeValue = t.nodeValue.replace(/^[☐☑]\s?/, '');
        else bl.insertBefore(document.createTextNode('☐ '), bl.firstChild);
      }
    } else document.execCommand(c, false, null);
    onChange();
  });
  ed.addEventListener('input', ev => {
    if (ev.inputType === 'insertParagraph') {
      const bl = curBlock(), prev = bl && bl.previousElementSibling;
      if (bl && prev && /^[☐☑]/.test(prev.textContent) && !/^[☐☑]/.test(bl.textContent)) {
        if (/^[☐☑]\s*$/.test(prev.textContent)) prev.textContent = '';
        else { bl.insertBefore(document.createTextNode('☐ '), bl.firstChild); const r = document.createRange(); r.setStart(bl.firstChild, 2); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
      }
    }
    onChange();
  });
  ed.addEventListener('click', ev => {
    const bl = blockOf(ev.target); if (!bl) return;
    const t = bl.firstChild && bl.firstChild.nodeType === 3 ? bl.firstChild : null;
    if (t && /^[☐☑]/.test(t.nodeValue) && ev.clientX - bl.getBoundingClientRect().left < 28) {
      t.nodeValue = (t.nodeValue[0] === '☐' ? '☑' : '☐') + t.nodeValue.slice(1); onChange();
    }
  });
  ed.addEventListener('paste', ev => {
    const h = ev.clipboardData.getData('text/html'), p = ev.clipboardData.getData('text/plain');
    ev.preventDefault();
    if (h) document.execCommand('insertHTML', false, sanitize(h)); else document.execCommand('insertText', false, p);
  });
  try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) {}
  return { get: () => sanitize(ed.innerHTML), set: h => { ed.innerHTML = h || ''; }, el: ed };
}

/* ================= Event sheet ================= */
function show(part) { for (const p of ['s-view','s-form','s-search','s-cat']) $(p).hidden = p !== part; }
function openSheet() { const was = $('sheet').hidden; $('sheet').hidden = false; if (was) document.querySelector('.panel').scrollTop = 0; }
function closeSheet() { saveNotesNow(); $('sheet').hidden = true; cur = null; editing = null; }
const TICK = '<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>';
function catName(sel) { const c = catChoices(sel).find(x => x.on); return c ? c.label : 'No colour'; }
function catOpts(e) {
  const none = !e.cats.some(inMaster);
  return catChoices(e.cats).map(c => `<button type="button" class="sw" data-cat="${esc(c.name)}" aria-pressed="${c.on}" aria-label="${esc(c.label)}" title="${esc(c.label)}" style="background:${c.hex};color:${textOn(c.hex)}">${TICK}</button>`).join('')
    + `<button type="button" class="sw none" data-cat="" aria-pressed="${none}" aria-label="No colour" title="No colour">${TICK}</button><p class="swname">${esc(catName(e.cats))}</p>`;
}
function describeRep(r) {
  if (!r) return '';
  const p = r.pattern, n = p.interval || 1, days = (p.daysOfWeek || []).map(d => WDN[GDAY.indexOf(d)]);
  const list = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1];
  let t;
  if (p.type === 'daily') t = n === 1 ? 'Every day' : `Every ${n} days`;
  else if (p.type === 'weekly') t = (days.length === 5 && !days.includes('Saturday') && !days.includes('Sunday') && n === 1) ? 'Every weekday' : `${n === 1 ? 'Every week' : n === 2 ? 'Every fortnight' : `Every ${n} weeks`} on ${list(days)}`;
  else if (p.type === 'absoluteMonthly') t = `${n === 1 ? 'Every month' : `Every ${n} months`} on the ${ordinal(p.dayOfMonth)}`;
  else if (p.type === 'relativeMonthly') t = `${n === 1 ? 'Every month' : `Every ${n} months`} on the ${p.index} ${list(days)}`;
  else if (p.type === 'absoluteYearly') t = `Every year on ${p.dayOfMonth} ${MON[p.month - 1]}`;
  else if (p.type === 'relativeYearly') t = `Every year on the ${p.index} ${list(days)} of ${MON[p.month - 1]}`;
  else t = 'Repeats';
  const rg = r.range || {};
  if (rg.type === 'endDate' && rg.endDate) t += `, until ${shortDate(fromYmd(rg.endDate))}`;
  if (rg.type === 'numbered') t += `, ${rg.numberOfOccurrences} times`;
  return t;
}
async function repLine(e) {
  const el = $('s-rep');
  if (e.type === 'singleInstance' || !e.seriesId) { el.hidden = true; return; }
  el.hidden = false; el.textContent = 'Repeating event';
  let m = masters.get(e.seriesId);
  if (!m) { try { m = await graph(`/me/events/${encodeURIComponent(e.seriesId)}?$select=recurrence`); masters.set(e.seriesId, m); } catch (err) { return; } }
  if (cur === e && m.recurrence) el.textContent = describeRep(m.recurrence);
}
function inviteText(e) {
  const d = fromYmd(e.date);
  return `${clean(e.subject).replace(PRE, '')}\n${longDate(d)} ${d.getFullYear()}${e.allDay ? '' : `, ${t12(e.s)} to ${t12(e.e)}`}\n\nJoin on Microsoft Teams:\n${e.join}${e.confId ? `\n\nMeeting ID: ${e.confId}` : ''}`;
}
function fillTeams(e) {
  $('s-teams').hidden = !e.online;
  $('s-teams-wait').hidden = !!e.join;
  for (const id of ['s-join','s-share','s-copy']) $(id).hidden = !e.join;
  if (e.join) $('s-join').href = e.join;
  $('s-teamsnote').hidden = !e.teamsHtml;
}
const whenAllDay = (e, d) => { const last = addD(fromYmd(e.endDate), -1); return last > d ? `${rangeText(d, last)}, all day` : `${longDate(d)} ${d.getFullYear()}, all day`; };
function openEvent(id) {
  const e = evMap.get(id) || search.list.find(x => x.id === id); if (!e) return;
  saveNotesNow();
  cur = e; show('s-view');
  const d = fromYmd(e.date);
  $('s-col').style.background = colourOf(e);
  $('s-h').textContent = shown(e);
  $('s-when').textContent = e.allDay ? whenAllDay(e, d) : `${longDate(d)} ${d.getFullYear()}, ${t12(e.s)} to ${t12(e.e)}`;
  repLine(e);
  fillTeams(e);
  $('s-addr').hidden = !e.loc; if (e.loc) { $('s-addr').href = mapsUrl(e.loc); $('s-addr').querySelector('span').textContent = e.loc; }
  const w = safeUrl(e.web); $('s-web').hidden = !w; if (w) { $('s-web').href = w; $('s-web').querySelector('span').textContent = w.replace(/^https?:\/\/(www\.)?/, '').replace(/\/$/, ''); }
  $('s-cats').innerHTML = catOpts(e);
  viewEditor.set(e.notes); notesDirty = false; $('s-saved').textContent = '';
  openSheet();
}
function setCategory(e, name) {
  const k = catKey(e), series = k !== e.id;
  const cats = name ? [name, ...e.cats.filter(c => !inMaster(c))] : e.cats.filter(c => !inMaster(c));
  for (const x of [...evMap.values(), ...search.list]) if (catKey(x) === k) x.cats = cats;
  e.cats = cats;
  if (!name) noColour.add(k); else noColour.delete(k);
  local.set('cal-nocolour', [...noColour]);
  $('s-cats').innerHTML = catOpts(e); $('s-col').style.background = colourOf(e); render();
  change({ op: 'patch', id: k, body: { categories: cats }, series });
  if (series) toast('Colour saved for every date in this series.');
}
function notesChanged() { notesDirty = true; $('s-saved').textContent = 'Saving…'; clearTimeout(notesTimer); notesTimer = setTimeout(saveNotesNow, 1200); }
function saveNotesNow() {
  clearTimeout(notesTimer);
  if (!notesDirty || !cur) return;
  notesDirty = false;
  const e = cur, notes = viewEditor.get();
  e.notes = isBlank(notes) ? '' : notes;
  change({ op: 'patch', id: e.id, body: { body: { contentType: 'html', content: joinBody(e.web, e.notes, e.teamsHtml) } } });
  $('s-saved').textContent = navigator.onLine ? 'Saved' : 'Saved on this device';
}

async function editFlow(e) {
  if (e.type === 'occurrence' || e.type === 'exception') {
    const k = await ask('Edit a repeating event', 'Change just this one, or every event in the series?', [{ key: 'one', label: 'Just this one', cls: 'main' }, { key: 'all', label: 'All events in the series' }, { key: '', label: 'Cancel' }]);
    if (!k) return;
    if (k === 'all') {
      try { const m = norm(await graph(`/me/events/${encodeURIComponent(e.seriesId)}?$select=${SEL},recurrence`)); openForm(m, null, null, true); }
      catch (err) { toast(err.offline ? 'You need to be online to change a whole series.' : err.message); }
      return;
    }
  }
  openForm(e);
}
async function deleteFlow(e) {
  let key = 'one';
  if (e.type === 'occurrence' || e.type === 'exception') {
    key = await ask('Delete a repeating event', 'Delete just this one, or every event in the series?', [{ key: 'one', label: 'Just this one', cls: 'bad' }, { key: 'all', label: 'All events in the series', cls: 'bad' }, { key: '', label: 'Cancel' }]);
    if (!key) return;
  } else {
    const extra = e.attendees && e.isOrganizer ? ' Everyone invited will be sent a cancellation.' : !e.isOrganizer ? ' It’s an invitation from someone else, so this only removes it from your calendar.' : '';
    const ok = await ask('Delete this event?', `“${shown(e)}” will be deleted from Outlook on all your devices.${extra}`, [{ key: 'y', label: 'Delete', cls: 'bad' }, { key: '', label: 'Cancel', cls: 'main' }]);
    if (!ok) return;
  }
  if (key === 'all') {
    for (const [id, x] of evMap) if (x.seriesId === e.seriesId) evMap.delete(id);
    change({ op: 'del', id: e.seriesId, series: true });
  } else { evMap.delete(e.id); change({ op: 'del', id: e.id }); }
  notesDirty = false; closeSheet(); render(); saveCache(); search.at = 0;
  toast(navigator.onLine ? 'Deleted from Outlook.' : 'Deleted. Outlook will update when you’re back online.');
}
function waitForTeams(id, tries = 0) {
  setTimeout(async () => {
    try {
      const g = await graph(`/me/events/${encodeURIComponent(id)}?$select=${SEL}`);
      const e = norm(g);
      if (!e.join && tries < 6) return waitForTeams(id, tries + 1);
      evMap.set(e.id, e); saveCache();
      if (cur && cur.id === id) { cur = e; fillTeams(e); viewEditor.set(e.notes); }
    } catch (err) { if (tries < 6) waitForTeams(id, tries + 1); }
  }, 1500 + tries * 1000);
}
async function shareInvite() {
  const e = cur; if (!e || !e.join) return;
  const text = inviteText(e);
  if (navigator.share) { try { await navigator.share({ title: clean(e.subject).replace(PRE, ''), text }); return; } catch (err) { if (err.name === 'AbortError') return; } }
  try { await navigator.clipboard.writeText(text); toast('Invitation copied. Paste it into an email or message.'); } catch (err) { toast('Couldn’t copy. Press and hold the Join button to copy the link.'); }
}

/* ================= Repeat options ================= */
let rep = { dows: [], mode: 'date' };
function repOptions(d) {
  const dn = WDN[d.getDay()];
  return [
    ['none', 'Doesn’t repeat'], ['daily', 'Every day'], ['weekdays', 'Every weekday (Mon to Fri)'],
    ['weekly', `Every week on ${dn}`], ['fortnightly', `Every fortnight on ${dn}`],
    ['monthly', `Every month on the ${ordinal(d.getDate())}`], ['monthlyNth', `Every month on the ${nthOf(d)} ${dn}`],
    ['yearly', `Every year on ${d.getDate()} ${MON[d.getMonth()]}`], ['custom', 'Custom…']
  ];
}
function drawRep() {
  const d = pick || today0(), sel = $('f-rep').value || 'none';
  $('f-rep').innerHTML = repOptions(d).map(([k, l]) => `<option value="${k}"${k === sel ? ' selected' : ''}>${esc(l)}</option>`).join('');
  const c = $('f-rep').value === 'custom', unit = $('f-unit').value;
  $('f-custom').hidden = !c; $('f-ends').hidden = $('f-rep').value === 'none';
  if (!rep.touched) rep.dows = [GDAY[d.getDay()]];
  $('f-dows').hidden = !(c && unit === 'week');
  $('f-dows').innerHTML = [1,2,3,4,5,6,0].map(i => `<button type="button" data-dow="${GDAY[i]}" aria-pressed="${rep.dows.includes(GDAY[i])}" aria-label="${WDN[i]}">${WDN[i].slice(0,1)}</button>`).join('');
  $('f-mopts').hidden = !(c && unit === 'month');
  $('f-mopts').innerHTML = `<label><input type="radio" name="f-mm" value="date"${rep.mode === 'date' ? ' checked' : ''}> On the ${ordinal(d.getDate())}</label><label><input type="radio" name="f-mm" value="nth"${rep.mode === 'nth' ? ' checked' : ''}> On the ${nthOf(d)} ${WDN[d.getDay()]}</label>`;
  $('f-untilbox').hidden = $('f-endtype').value !== 'date';
  $('f-countbox').hidden = $('f-endtype').value !== 'count';
}
function buildRecurrence(d) {
  const k = $('f-rep').value; if (k === 'none') return null;
  const dow = GDAY[d.getDay()], base = { interval: 1, firstDayOfWeek: 'monday' };
  let p;
  if (k === 'daily') p = { type: 'daily', interval: 1 };
  else if (k === 'weekdays') p = { ...base, type: 'weekly', daysOfWeek: ['monday','tuesday','wednesday','thursday','friday'] };
  else if (k === 'weekly') p = { ...base, type: 'weekly', daysOfWeek: [dow] };
  else if (k === 'fortnightly') p = { ...base, type: 'weekly', interval: 2, daysOfWeek: [dow] };
  else if (k === 'monthly') p = { type: 'absoluteMonthly', interval: 1, dayOfMonth: d.getDate() };
  else if (k === 'monthlyNth') p = { type: 'relativeMonthly', interval: 1, daysOfWeek: [dow], index: nthOf(d) };
  else if (k === 'yearly') p = { type: 'absoluteYearly', interval: 1, dayOfMonth: d.getDate(), month: d.getMonth() + 1 };
  else {
    const n = Math.max(1, Math.min(99, parseInt($('f-int').value, 10) || 1)), u = $('f-unit').value;
    if (u === 'day') p = { type: 'daily', interval: n };
    else if (u === 'week') p = { ...base, type: 'weekly', interval: n, daysOfWeek: rep.dows.length ? rep.dows : [dow] };
    else if (u === 'month') p = rep.mode === 'nth' ? { type: 'relativeMonthly', interval: n, daysOfWeek: [dow], index: nthOf(d) } : { type: 'absoluteMonthly', interval: n, dayOfMonth: d.getDate() };
    else p = { type: 'absoluteYearly', interval: n, dayOfMonth: d.getDate(), month: d.getMonth() + 1 };
  }
  const range = { type: 'noEnd', startDate: ymd(d) };
  const et = $('f-endtype').value;
  if (et === 'date') { const u = parseDate($('f-until').value); if (!u || u < d) throw new Error('Please type a last date after the start date, such as 31/7/27.'); range.type = 'endDate'; range.endDate = ymd(u); }
  if (et === 'count') { range.type = 'numbered'; range.numberOfOccurrences = Math.max(1, parseInt($('f-count').value, 10) || 1); }
  return { pattern: p, range };
}
function loadRecurrence(r, d) {
  rep = { dows: [], mode: 'date' };
  $('f-int').value = 1; $('f-unit').value = 'week'; $('f-endtype').value = 'never'; $('f-until').value = ''; $('f-count').value = 10;
  if (!r) { $('f-rep').value = 'none'; return; }
  const p = r.pattern, n = p.interval || 1, days = p.daysOfWeek || [], dow = GDAY[d.getDay()];
  let k = 'custom';
  if (p.type === 'daily' && n === 1) k = 'daily';
  else if (p.type === 'weekly' && n === 1 && days.length === 5 && !days.includes('saturday') && !days.includes('sunday')) k = 'weekdays';
  else if (p.type === 'weekly' && days.length === 1 && days[0] === dow && (n === 1 || n === 2)) k = n === 1 ? 'weekly' : 'fortnightly';
  else if (p.type === 'absoluteMonthly' && n === 1 && p.dayOfMonth === d.getDate()) k = 'monthly';
  else if (p.type === 'relativeMonthly' && n === 1) k = 'monthlyNth';
  else if (p.type === 'absoluteYearly' && n === 1) k = 'yearly';
  if (k === 'custom') {
    $('f-int').value = n;
    $('f-unit').value = p.type === 'daily' ? 'day' : p.type === 'weekly' ? 'week' : /Monthly/.test(p.type) ? 'month' : 'year';
    rep.dows = days.slice(); rep.touched = true; rep.mode = p.type === 'relativeMonthly' ? 'nth' : 'date';
  }
  $('f-rep').innerHTML = repOptions(d).map(([kk, l]) => `<option value="${kk}">${esc(l)}</option>`).join('');
  $('f-rep').value = k;
  const rg = r.range || {};
  if (rg.type === 'endDate') { $('f-endtype').value = 'date'; $('f-until').value = shortDate(fromYmd(rg.endDate)); }
  if (rg.type === 'numbered') { $('f-endtype').value = 'count'; $('f-count').value = rg.numberOfOccurrences; }
}

/* ================= Address suggestions (Photon, OpenStreetMap) ================= */
let suggT = 0, suggReq = 0;
function addrLine(p) {
  const a = [p.name, [p.housenumber, p.street].filter(Boolean).join(' '), p.city || p.town || p.village, p.postcode].filter(Boolean);
  return [...new Set(a)].join(', ');
}
function suggest() {
  clearTimeout(suggT);
  const q = $('f-loc').value.trim();
  if (q.length < 3 || !navigator.onLine) { $('f-sugg').hidden = true; return; }
  suggT = setTimeout(async () => {
    const my = ++suggReq;
    try {
      const r = await fetch(`https://photon.komoot.io/api/?q=${encodeURIComponent(q)}&lat=${HOME.lat}&lon=${HOME.lon}&limit=5&lang=en`);
      const d = await r.json(); if (my !== suggReq) return;
      const items = (d.features || []).map(f => f.properties).filter(p => p.name || p.street);
      if (!items.length) { $('f-sugg').hidden = true; return; }
      $('f-sugg').innerHTML = items.map(p => { const full = addrLine(p); const sub = full.split(', ').slice(1).join(', '); return `<button type="button" data-addr="${esc(full)}"><b>${esc(p.name || [p.housenumber, p.street].filter(Boolean).join(' '))}</b><span>${esc(sub)}</span></button>`; }).join('') + '<p>Suggestions from OpenStreetMap</p>';
      $('f-sugg').hidden = false;
    } catch (e) { $('f-sugg').hidden = true; }
  }, 300);
}

/* ================= Form ================= */
let formState = { m: today0(), sel: null }, formMini = null;
// Last day for all-day events that run over several days.
let lastState = { m: today0(), sel: null, from: null }, lastMini = null, lastPick = null, span = 0;
const dayDiff = (a, b) => Math.round((fromYmd(ymd(b)) - fromYmd(ymd(a))) / 864e5);
function rangeText(a, b) {
  const sd = x => `${WDN[x.getDay()].slice(0, 3)} ${x.getDate()} ${MON[x.getMonth()].slice(0, 3)}`, n = dayDiff(a, b) + 1;
  return n <= 1 ? `${longDate(a)} ${a.getFullYear()}, one day` : `${sd(a)} to ${sd(b)}${a.getFullYear() !== b.getFullYear() ? ' ' + b.getFullYear() : ''} (${n} days)`;
}
function setLast(d, fromTyping) {
  const h = $('f-lasthint');
  lastPick = d;
  if (d && pick && d < pick) { h.textContent = 'The last day can’t be before the first day.'; h.className = 'hint bad'; }
  else if (d) { span = pick ? dayDiff(pick, d) : 0; h.textContent = pick ? rangeText(pick, d) : ''; h.className = 'hint'; }
  else { h.textContent = $('f-last').value.trim() ? 'I can’t read that date. Try 15/1, 15 Jan or Friday.' : ''; h.className = 'hint bad'; }
  if (d) { lastState.m = new Date(d.getFullYear(), d.getMonth(), 1); lastState.sel = d; if (!fromTyping) $('f-last').value = shortDate(d); }
  lastState.from = pick;
  lastMini && lastMini();
}
function parseDate(str) {
  const s = str.trim().toLowerCase().replace(/,/g, ' ').replace(/\s+/g, ' ');
  if (!s) return null;
  const t = today0();
  if (s === 'today') return t;
  if (s === 'tomorrow' || s === 'tmrw') return addD(t, 1);
  if (s === 'yesterday') return addD(t, -1);
  const WD = ['sun','mon','tue','wed','thu','fri','sat'], MO = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
  let m = s.match(/^(next )?(sun|mon|tue|wed|thu|fri|sat)[a-z]*$/);
  if (m) { let diff = (WD.indexOf(m[2]) - t.getDay() + 7) % 7; if (m[1]) diff += 7; return addD(t, diff); }
  const x = s.replace(/^(sun|mon|tue|wed|thu|fri|sat)[a-z]*\.? (?=\d)/, '');
  const build = (d, mo, y) => {
    if (mo < 0 || mo > 11 || d < 1) return null;
    const yr = y ? (+y < 100 ? 2000 + (+y) : +y) : t.getFullYear();
    let dt = new Date(yr, mo, d); if (dt.getMonth() !== mo) return null;
    if (!y && dt < addD(t, -60)) { dt = new Date(yr + 1, mo, d); if (dt.getMonth() !== mo) return null; }
    return dt;
  };
  m = x.match(/^(\d{1,2})[\/.\-](\d{1,2})(?:[\/.\-](\d{2}|\d{4}))?$/);
  if (m) return build(+m[1], +m[2] - 1, m[3]);
  m = x.match(/^(\d{1,2})(?:st|nd|rd|th)? ([a-z]+)\.?(?: (\d{2}|\d{4}))?$/);
  if (m) return build(+m[1], MO.indexOf(m[2].slice(0, 3)), m[3]);
  m = x.match(/^([a-z]+)\.? (\d{1,2})(?:st|nd|rd|th)?(?: (\d{2}|\d{4}))?$/);
  if (m) return build(+m[2], MO.indexOf(m[1].slice(0, 3)), m[3]);
  return null;
}
function setPick(d, fromTyping) {
  pick = d;
  const h = $('f-hint');
  if (d) { h.textContent = `${longDate(d)} ${d.getFullYear()}`; h.className = 'hint'; formState.m = new Date(d.getFullYear(), d.getMonth(), 1); formState.sel = d; if (!fromTyping) $('f-date').value = shortDate(d); }
  else { h.textContent = $('f-date').value.trim() ? 'I can’t read that date. Try 27/12, 27 Dec, Sunday or tomorrow.' : ''; h.className = 'hint bad'; formState.sel = null; }
  formMini && formMini(); drawRep();
  if (d && lastMini) setLast(addD(d, span), false);
}
function updPreview() {
  const base = $('f-title').value.replace(PRE, '').trim(), st = $('f-start').value, ad = $('f-allday').checked;
  $('f-preview').innerHTML = !base ? 'The start time is added to the title for you.' : ad ? `Shows as <b>${esc(base)}</b>` : st ? `Shows as <b>${esc(withTime(base, toH(st)))}</b>` : '';
  $('f-times').hidden = ad;
  $('f-lastbox').hidden = !ad;
  $('f-date').previousElementSibling.textContent = ad ? 'First day' : 'Date';
}
function formCats(sel) {
  const none = !sel.some(inMaster);
  return catChoices(sel).map(c => `<label class="sw" title="${esc(c.label)}" style="background:${c.hex};color:${textOn(c.hex)}"><input type="radio" name="f-cat" value="${esc(c.name)}" aria-label="${esc(c.label)}"${c.on ? ' checked' : ''}>${TICK}</label>`).join('')
    + `<label class="sw none" title="No colour"><input type="radio" name="f-cat" value="" aria-label="No colour"${none ? ' checked' : ''}>${TICK}</label><p class="swname" id="f-catname">${esc(catName(sel))}</p>`;
}
function openForm(e, date, hour, series, dup) {
  saveNotesNow();
  editing = e && !dup ? { ev: e, series: !!series } : null;
  show('s-form');
  $('f-warn').hidden = true;
  $('f-h').textContent = dup ? 'Duplicate event' : series ? 'Edit the whole series' : e ? 'Edit event' : 'New event';
  $('f-save').textContent = dup ? 'Add copy' : e ? 'Save changes' : 'Add event'; $('f-save').disabled = false;
  $('f-title').value = e ? clean(e.subject).replace(PRE, '') : '';
  $('f-loc').value = e ? e.loc : ''; $('f-sugg').hidden = true;
  $('f-web').value = e ? e.web : '';
  $('f-allday').checked = e ? e.allDay : false;
  $('f-teams').checked = e && !dup ? e.online : false;
  $('f-teamsbox').hidden = !!(e && !dup && e.online);
  const st = e ? (e.allDay ? 9 : e.s) : Math.min(Math.max(hour ?? 9, 0), 23);
  $('f-start').value = fmt(st);
  $('f-end').value = fmt(e && !e.allDay ? Math.min(e.e, 23 + 55 / 60) : Math.min(st + 1, 23 + 55 / 60));
  $('f-date').value = '';
  const d = e ? fromYmd(e.date) : date;
  formState = { m: new Date(d.getFullYear(), d.getMonth(), 1), sel: d };
  formMini = miniMonth($('f-mini'), formState, x => setPick(x, false));
  $('f-repbox').hidden = !!(e && !dup && !series && e.type !== 'singleInstance');
  loadRecurrence(series ? e.recurrence : null, d);
  lastMini = null;
  span = e && e.allDay ? Math.max(0, dayDiff(fromYmd(e.date), fromYmd(e.endDate)) - 1) : 0;
  setPick(d, false);
  $('f-last').value = '';
  lastState = { m: new Date(d.getFullYear(), d.getMonth(), 1), sel: addD(d, span), from: d };
  lastMini = miniMonth($('f-lastmini'), lastState, x => setLast(x, false));
  setLast(addD(d, span), false);
  $('f-cats').innerHTML = formCats(e ? e.cats : [CATDEF[0].name]);
  formEditor.set(e ? e.notes : '');
  const notes = [];
  if (dup) notes.push(e.online ? 'This is a copy. Pick the new date, then tap Add copy. Turn on Teams if the copy needs its own meeting link.' : 'This is a copy. Pick the new date, then tap Add copy.');
  else if (e && !series && e.type !== 'singleInstance') notes.push('Changes apply to this date only.');
  if (series) notes.push('Changes apply to every event in the series.');
  if (e && !dup && e.attendees && e.isOrganizer) notes.push('Saving will send an update to everyone invited.');
  if (e && !dup && !e.isOrganizer) notes.push('This is someone else’s invitation, so Outlook may not let you change everything.');
  $('f-note').textContent = notes.join(' '); $('f-note').hidden = !notes.length;
  updPreview(); openSheet();
  if (!e) $('f-title').focus();
}
function submitForm(ev) {
  ev.preventDefault();
  const w = $('f-warn'), fail = m => { w.textContent = m; w.hidden = false; };
  const base = $('f-title').value.replace(PRE, '').trim(), ad = $('f-allday').checked;
  if (!base) return fail('Please give the event a title.');
  if (!pick) return fail('Please choose or type a date.');
  if (ad && !lastPick) return fail('Please choose or type the last day.');
  if (ad && lastPick < pick) return fail('The last day can’t be before the first day.');
  let s = 0, e = 0;
  if (!ad) {
    if (!$('f-start').value || !$('f-end').value) return fail('Please set a start and end time.');
    s = toH($('f-start').value); e = toH($('f-end').value);
    if (!(e > s)) return fail('The end time needs to be after the start time.');
  }
  const webIn = $('f-web').value.trim(), web = fixUrl(webIn);
  if (webIn && !web) return fail('That website address doesn’t look right.');
  const teams = $('f-teams').checked && !(editing && editing.ev.online);
  if (teams && !navigator.onLine) return fail('You need to be online to set up a Teams meeting.');
  let recurrence = null;
  try { recurrence = $('f-repbox').hidden ? undefined : buildRecurrence(pick); } catch (err) { return fail(err.message); }
  const chosen = (document.querySelector('input[name="f-cat"]:checked') || {}).value || '';
  const old = editing ? editing.ev : null;
  const keep = old ? old.cats.filter(c => !inMaster(c)) : [];
  if (old && !chosen) { noColour.add(catKey(old)); local.set('cal-nocolour', [...noColour]); }
  const date = ymd(pick), notes = formEditor.get();
  const body = {
    subject: ad ? base : withTime(base, s),
    isAllDay: ad,
    start: { dateTime: ad ? `${date}T00:00:00` : `${date}T${fmt(s)}:00`, timeZone: TZ },
    end: { dateTime: ad ? `${ymd(addD(lastPick, 1))}T00:00:00` : `${date}T${fmt(e)}:00`, timeZone: TZ },
    categories: chosen ? [chosen, ...keep] : keep,
    location: { displayName: $('f-loc').value.trim() },
    body: { contentType: 'html', content: joinBody(web, notes, old ? old.teamsHtml : '') }
  };
  const makesSeries = !!(old && !editing.series && old.type === 'singleInstance' && recurrence);
  if (recurrence !== undefined && (!old || editing.series || makesSeries)) body.recurrence = recurrence;
  if (teams) { body.isOnlineMeeting = true; body.onlineMeetingProvider = 'teamsForBusiness'; }
  if (old) {
    if (editing.series) { change({ op: 'patch', id: old.id, body, series: true }); }
    else { applyBody(old, body); change({ op: 'patch', id: old.id, body, series: makesSeries }); }
  } else {
    const tmp = 'tmp-' + Date.now();
    const local1 = applyBody({ id: tmp, subject: '', date, endDate: date, s: 0, e: 1, allDay: false, cats: [], loc: '', web: '', notes: '', teamsHtml: '', online: teams, join: '', type: 'singleInstance', seriesId: '', isOrganizer: true, attendees: 0, link: '' }, body);
    evMap.set(tmp, local1);
    change({ op: 'create', tmp, body });
    if (teams) { anchor = fromYmd(date); render(); openEvent(tmp); toast('Setting up your Teams meeting…'); return; }
  }
  notesDirty = false; closeSheet(); anchor = fromYmd(date); render(); saveCache(); search.at = 0;
  toast(!navigator.onLine ? 'Saved on this device. It will go to Outlook when you’re back online.' : old ? 'Saved to Outlook.' : 'Added to Outlook.');
}
function duplicateFlow(e) {
  // Uses this date's details, never the series' Teams link or repeat pattern.
  openForm(e, null, null, false, true);
}

/* ================= Search ================= */
async function loadSearch() {
  if (search.loading) return search.loading;
  if (Date.now() - search.at < 10 * 60 * 1000 && search.list.length) return;
  search.loading = fetchRange(ymd(addD(today0(), -365)), ymd(addD(today0(), 366)))
    .then(l => { search.list = l; search.at = Date.now(); })
    .catch(e => { if (e.offline && !search.list.length) search.list = [...evMap.values()]; })
    .finally(() => { search.loading = null; });
  return search.loading;
}
function openSearch() { closeDrawer(); saveNotesNow(); cur = null; editing = null; show('s-search'); openSheet(); $('q').focus(); runSearch(); loadSearch().then(runSearch); }
function runSearch() {
  const q = $('q').value.trim().toLowerCase();
  if (search.loading && !search.list.length) { $('q-count').textContent = 'Searching your calendar…'; return; }
  if (!q) { $('q-count').textContent = navigator.onLine ? 'Searches the past year and the year ahead.' : 'You’re offline, so this searches the events saved on this device.'; $('q-res').innerHTML = ''; return; }
  const td = ymd(today0()), strip = h => { const d = document.createElement('div'); d.innerHTML = h || ''; return d.textContent; };
  const hits = search.list.filter(e => [e.subject, e.loc, strip(e.notes), e.web].join(' ').toLowerCase().includes(q));
  const up = hits.filter(e => e.date >= td).sort((a, b) => a.date.localeCompare(b.date) || a.s - b.s);
  const past = hits.filter(e => e.date < td).sort((a, b) => b.date.localeCompare(a.date) || b.s - a.s);
  $('q-count').textContent = hits.length ? (hits.length === 1 ? '1 event found' : hits.length + ' events found') : 'Nothing found.';
  const mark = t => { const i = t.toLowerCase().indexOf(q); return i < 0 ? esc(t) : esc(t.slice(0, i)) + '<mark>' + esc(t.slice(i, i + q.length)) + '</mark>' + esc(t.slice(i + q.length)); };
  const row = e => `<button type="button" class="qr" data-q="${esc(e.id)}"><i style="background:${colourOf(e)}"></i><b>${mark(shown(e))}</b><span>${shortDate(fromYmd(e.date))}${e.allDay ? (e.endDate > ymd(addD(fromYmd(e.date), 1)) ? ' to ' + shortDate(addD(fromYmd(e.endDate), -1)) : '') + ', all day' : ', ' + t12(e.s) + ' to ' + t12(e.e)}</span></button>`;
  $('q-res').innerHTML = (up.length ? '<h3>Coming up</h3>' + up.slice(0, 100).map(row).join('') : '') + (past.length ? '<h3>Earlier</h3>' + past.slice(0, 100).map(row).join('') : '');
}

/* ================= Drag to move or resize ================= */
let drag = null, suppressClick = 0;
const madeIds = new Map(); // new event's temporary id -> its Outlook id
function dragStart(el, x, y, resize) {
  const e = evMap.get(el.dataset.id); if (!e || e.allDay) return null;
  const col = el.closest('.col'), r = col.getBoundingClientRect();
  return { e, el, col, resize, x0: x, y0: y, grab: (y - r.top) / H - e.s, s: e.s, e2: e.e, date: col.dataset.date, active: false };
}
function dragActivate(copy) {
  drag.active = true;
  if (copy && !drag.resize) {
    // Option-drag on the Mac: leave the event where it is and drag a copy.
    drag.copy = true;
    const c = drag.el.cloneNode(true); c.removeAttribute('data-id'); c.classList.add('copying');
    drag.col.appendChild(c); drag.el = c;
  }
  drag.el.classList.add('drag');
  const t = document.createElement('span'); t.className = 'dragtime'; drag.el.appendChild(t); drag.tip = t;
  if (navigator.vibrate) navigator.vibrate(10);
  dragUpdateTip();
}
function dragUpdateTip() { drag.tip.textContent = `${drag.copy ? 'Copy: ' : ''}${t12(drag.s)} to ${t12(drag.e2)}`; }
function dragMove(x, y) {
  if (!drag.active) return;
  const snap = v => Math.round(v * 4) / 4;
  if (drag.resize) {
    const r = drag.col.getBoundingClientRect();
    drag.e2 = Math.min(24, Math.max(drag.s + 0.25, snap((y - r.top) / H)));
    drag.el.style.height = (drag.e2 - drag.s) * H + 'px';
  } else {
    drag.el.style.pointerEvents = 'none';
    const under = document.elementFromPoint(x, y); drag.el.style.pointerEvents = '';
    const col = under && under.closest('.col');
    if (col && col !== drag.col) { col.appendChild(drag.el); drag.col = col; drag.date = col.dataset.date; }
    const r = drag.col.getBoundingClientRect(), dur = drag.e.e - drag.e.s;
    drag.s = Math.min(24 - dur, Math.max(0, snap((y - r.top) / H - drag.grab)));
    drag.e2 = drag.s + dur;
    drag.el.style.top = drag.s * H + 'px';
  }
  dragUpdateTip();
}
async function dragEnd() {
  const d = drag; drag = null;
  if (!d || !d.active) return;
  suppressClick = Date.now();
  const e = d.e;
  if (d.copy) return dropCopy(d);
  if (d.date === e.date && d.s === e.s && d.e2 === e.e) { render(); return; }
  if (e.attendees && e.isOrganizer) {
    const ok = await ask('Move this meeting?', 'Everyone invited will be sent the new time.', [{ key: 'y', label: 'Move it', cls: 'main' }, { key: '', label: 'Cancel' }]);
    if (!ok) { render(); return; }
  }
  const before = { date: e.date, s: e.s, e: e.e, subject: e.subject };
  const body = {
    start: { dateTime: `${d.date}T${fmt(d.s)}:00`, timeZone: TZ },
    end: { dateTime: `${d.date}T${fmt(Math.min(d.e2, 23 + 59 / 60))}:00`, timeZone: TZ }
  };
  if (PRE.test(clean(e.subject)) && d.s !== e.s) body.subject = withTime(clean(e.subject), d.s);
  applyBody(e, body); e.e = d.e2; render(); saveCache();
  change({ op: 'patch', id: e.id, body });
  toast(`Moved to ${WDN[fromYmd(d.date).getDay()].slice(0,3)} ${fromYmd(d.date).getDate()} ${MON[fromYmd(d.date).getMonth()].slice(0,3)}, ${t12(d.s)} to ${t12(d.e2)}.`, {
    action: 'Undo', fn: () => {
      const b = { start: { dateTime: `${before.date}T${fmt(before.s)}:00`, timeZone: TZ }, end: { dateTime: `${before.date}T${fmt(Math.min(before.e, 23 + 59 / 60))}:00`, timeZone: TZ }, subject: before.subject };
      applyBody(e, b); e.e = before.e; render(); saveCache(); change({ op: 'patch', id: e.id, body: b });
    }
  });
}

function dropCopy(d) {
  const e = d.e, date = d.date, end = Math.min(d.e2, 23 + 59 / 60);
  const base = clean(e.subject).replace(PRE, '').trim();
  const body = {
    subject: PRE.test(clean(e.subject)) ? withTime(base, d.s) : clean(e.subject),
    isAllDay: false,
    start: { dateTime: `${date}T${fmt(d.s)}:00`, timeZone: TZ },
    end: { dateTime: `${date}T${fmt(end)}:00`, timeZone: TZ },
    categories: [...(e.cats || [])],
    location: { displayName: e.loc || '' },
    body: { contentType: 'html', content: joinBody(e.web, e.notes, '') }
  };
  const tmp = 'tmp-' + Date.now();
  const made = applyBody({ id: tmp, subject: '', date, endDate: date, s: 0, e: 1, allDay: false, cats: [], loc: '', web: '', notes: '', teamsHtml: '', online: false, join: '', type: 'singleInstance', seriesId: '', isOrganizer: true, attendees: 0, link: '' }, body);
  made.e = d.e2;
  evMap.set(tmp, made); render(); saveCache(); search.at = 0;
  change({ op: 'create', tmp, body });
  const dd = fromYmd(date);
  toast(`Copied to ${WDN[dd.getDay()].slice(0,3)} ${dd.getDate()} ${MON[dd.getMonth()].slice(0,3)}, ${t12(d.s)} to ${t12(d.e2)}.`, {
    action: 'Undo', fn: () => {
      const id = madeIds.get(tmp) || tmp;
      evMap.delete(id); evMap.delete(tmp); render(); saveCache();
      change({ op: 'del', id });
    }
  });
}

/* ================= Wiring ================= */
function wire() {
  $('menu').addEventListener('click', openDrawer);
  $('drawer').addEventListener('click', ev => { if (ev.target === $('drawer')) closeDrawer(); });
  for (const b of document.querySelectorAll('.dr-views button')) b.addEventListener('click', () => setView(b.dataset.view));
  $('dr-search').addEventListener('click', openSearch);
  $('cat-add').addEventListener('click', () => openCat(null));
  $('cat-sweep').addEventListener('click', () => sweep(true));
  $('sp-on').addEventListener('change', () => { specialOn = $('sp-on').checked; local.set('cal-special', specialOn); render(); });
  $('dr-cats').addEventListener('click', ev => { const b = ev.target.closest('[data-catname]'); if (b) openCat(b.dataset.catname); });
  $('c-cols').addEventListener('click', ev => { const b = ev.target.closest('[data-preset]'); if (!b) return; catEdit.color = b.dataset.preset; drawColGrid(); });
  $('c-save').addEventListener('click', saveCat);
  $('c-del').addEventListener('click', deleteCat);
  $('c-cancel').addEventListener('click', closeSheet);
  $('prev').addEventListener('click', () => shift(-1));
  $('next').addEventListener('click', () => shift(1));
  $('today').addEventListener('click', goToday);
  $('new').addEventListener('click', () => {
    const ws = weekStart(anchor), t = today0();
    const d = view === 'day' ? anchor : (t >= ws && t < addD(ws, 7)) || view === 'month' ? t : ws;
    openForm(null, d, new Date().getHours() + 1);
  });
  $('refresh').addEventListener('click', () => { closeDrawer(); weather.at = 0; loadWeather(); loadCategories().then(render); flush(); ensure(true); search.at = 0; toast('Refreshing from Outlook…'); });
  $('logout').addEventListener('click', async () => {
    if (queue.length) { const ok = await ask('Sign out?', `${queue.length} change${queue.length === 1 ? ' hasn’t' : 's haven’t'} reached Outlook yet and will be lost.`, [{ key: 'y', label: 'Sign out anyway', cls: 'bad' }, { key: '', label: 'Stay signed in', cls: 'main' }]); if (!ok) return; }
    for (const k of ['cal-cache','cal-queue','cal-master']) localStorage.removeItem(k);
    pca.logoutRedirect({ account });
  });

  document.addEventListener('click', ev => {
    if (Date.now() - suppressClick < 450) { ev.preventDefault(); ev.stopPropagation(); return; }
    if (ev.target.closest('.sheet,.drawer-wrap,.ask,.toast')) return;
    const hit = ev.target.closest('[data-id]');
    if (hit) { openEvent(hit.dataset.id); return; }
    const dh = ev.target.closest('[data-day]');
    if (dh) { anchor = fromYmd(dh.dataset.day); setView('day'); return; }
    const col = ev.target.closest('.col');
    if (col) { const y = ev.clientY - col.getBoundingClientRect().top; openForm(null, fromYmd(col.dataset.date), Math.floor(y / H)); }
  }, true);

  // Touch: swipe sideways to move on; press and hold an event to drag it.
  const v = $('views'); let x0 = 0, y0 = 0, t0 = 0, hold = 0;
  v.addEventListener('touchstart', ev => {
    const p = ev.touches[0]; x0 = p.clientX; y0 = p.clientY; t0 = Date.now();
    const el = ev.target.closest('.ev,.band');
    if (el && ev.touches.length === 1) {
      const d = dragStart(el, x0, y0, !!ev.target.closest('.rz'));
      if (d) { drag = d; hold = setTimeout(() => { if (drag === d) dragActivate(); }, 380); }
    }
  }, { passive: true });
  v.addEventListener('touchmove', ev => {
    if (!drag) return;
    const p = ev.touches[0];
    if (!drag.active) { if (Math.hypot(p.clientX - x0, p.clientY - y0) > 8) { clearTimeout(hold); drag = null; } return; }
    ev.preventDefault(); dragMove(p.clientX, p.clientY);
  }, { passive: false });
  v.addEventListener('touchend', ev => {
    clearTimeout(hold);
    if (drag) { const was = drag.active; dragEnd(); if (was) return; }
    const p = ev.changedTouches[0], dx = p.clientX - x0, dy = p.clientY - y0;
    if (Math.abs(dx) > 50 && Math.abs(dx) > 1.5 * Math.abs(dy) && Date.now() - t0 < 800) shift(dx < 0 ? 1 : -1);
  }, { passive: true });
  v.addEventListener('touchcancel', () => { clearTimeout(hold); if (drag && drag.active) dragEnd(); drag = null; });

  // Mouse (Mac): drag an event to move it, or its bottom edge to change its length.
  v.addEventListener('mousedown', ev => {
    if (ev.button !== 0) return;
    const el = ev.target.closest('.ev,.band'); if (!el) return;
    drag = dragStart(el, ev.clientX, ev.clientY, !!ev.target.closest('.rz'));
  });
  addEventListener('mousemove', ev => {
    if (!drag) return;
    if (!drag.active && Math.hypot(ev.clientX - drag.x0, ev.clientY - drag.y0) > 4) dragActivate(ev.altKey);
    if (drag.active) { ev.preventDefault(); dragMove(ev.clientX, ev.clientY); }
  });
  addEventListener('mouseup', () => { if (drag) { if (drag.active) dragEnd(); else drag = null; } });

  for (const t of ['wheel','touchmove','keydown']) addEventListener(t, () => { userScrolled = true; }, { passive: true });
  // Trackpad: two-finger sideways swipe.
  let acc = 0, lock = false, idle = 0;
  v.addEventListener('wheel', e => {
    if (Math.abs(e.deltaX) <= Math.abs(e.deltaY)) return;
    acc += e.deltaX; clearTimeout(idle); idle = setTimeout(() => { acc = 0; }, 220);
    if (!lock && Math.abs(acc) > 90) { shift(acc > 0 ? 1 : -1); lock = true; acc = 0; setTimeout(() => { lock = false; }, 650); }
  }, { passive: true });
  document.addEventListener('keydown', ev => {
    if (!$('ask').hidden) return;
    if (!$('drawer').hidden && ev.key === 'Escape') { closeDrawer(); return; }
    if (!$('sheet').hidden) { if (ev.key === 'Escape') closeSheet(); return; }
    if (ev.target.closest('input,select,[contenteditable]')) return;
    if (ev.key === 'ArrowLeft') shift(-1);
    if (ev.key === 'ArrowRight') shift(1);
    if (ev.key === 't') goToday();
    if (ev.key === 'n') $('new').click();
    if (ev.key === '/') { ev.preventDefault(); openSearch(); }
  });

  // Event sheet
  $('s-cats').addEventListener('click', ev => { const b = ev.target.closest('.sw'); if (b && cur) setCategory(cur, b.dataset.cat); });
  $('s-del').addEventListener('click', () => cur && deleteFlow(cur));
  $('s-edit').addEventListener('click', () => cur && editFlow(cur));
  $('s-dup').addEventListener('click', () => cur && duplicateFlow(cur));
  $('s-done').addEventListener('click', closeSheet);
  $('s-share').addEventListener('click', shareInvite);
  $('s-copy').addEventListener('click', async () => { try { await navigator.clipboard.writeText(cur.join); toast('Teams link copied.'); } catch (e) { toast('Couldn’t copy the link.'); } });
  $('sheet').addEventListener('click', ev => { if (ev.target === $('sheet')) closeSheet(); });
  viewEditor = makeEditor($('s-notes'), notesChanged);
  formEditor = makeEditor($('f-notes'), () => {});

  // Search
  $('q-close').addEventListener('click', closeSheet);
  $('q').addEventListener('input', runSearch);
  $('q-res').addEventListener('click', ev => {
    const b = ev.target.closest('[data-q]'); if (!b) return;
    const e = search.list.find(x => x.id === b.dataset.q); if (!e) return;
    if (!evMap.has(e.id)) evMap.set(e.id, e);
    anchor = fromYmd(e.date); view = 'day'; local.set('cal-view', view); scrollMorning = true; go(); openEvent(e.id);
  });

  // Form
  $('f-date').addEventListener('input', () => setPick(parseDate($('f-date').value), true));
  $('f-date').addEventListener('change', () => { if (pick) $('f-date').value = shortDate(pick); });
  for (const id of ['f-title','f-start']) $(id).addEventListener('input', updPreview);
  $('f-start').addEventListener('change', () => {
    const s = toH($('f-start').value || '09:00'), e = toH($('f-end').value || '10:00');
    if (!(e > s)) $('f-end').value = fmt(Math.min(s + 1, 23 + 55 / 60));
  });
  $('f-allday').addEventListener('change', updPreview);
  $('f-last').addEventListener('input', () => setLast(parseDate($('f-last').value), true));
  $('f-last').addEventListener('change', () => { if (lastPick) $('f-last').value = shortDate(lastPick); });
  for (const id of ['f-rep','f-unit','f-endtype']) $(id).addEventListener('change', drawRep);
  $('f-dows').addEventListener('click', ev => { const b = ev.target.closest('[data-dow]'); if (!b) return; const d = b.dataset.dow; rep.touched = true; rep.dows = rep.dows.includes(d) ? rep.dows.filter(x => x !== d) : [...rep.dows, d]; drawRep(); });
  $('f-mopts').addEventListener('change', ev => { rep.mode = ev.target.value; });
  $('f-cats').addEventListener('change', ev => { const v = ev.target.value; $('f-catname').textContent = v ? catLabel(v) : 'No colour'; });
  $('f-loc').addEventListener('input', suggest);
  $('f-loc').addEventListener('blur', () => setTimeout(() => { $('f-sugg').hidden = true; }, 200));
  $('f-sugg').addEventListener('pointerdown', ev => { const b = ev.target.closest('[data-addr]'); if (!b) return; ev.preventDefault(); $('f-loc').value = b.dataset.addr; $('f-sugg').hidden = true; });
  $('f-cancel').addEventListener('click', () => { notesDirty = false; closeSheet(); });
  $('s-form').addEventListener('submit', submitForm);

  // Keeping in step with Outlook
  let rsz = 0; addEventListener('resize', () => { clearTimeout(rsz); rsz = setTimeout(() => { if (view === 'month') drawMonth(); }, 150); });
  addEventListener('online', () => { syncUI(); flush(); ensure(true); toast('Back online. Syncing with Outlook.'); });
  addEventListener('offline', () => { syncUI(); toast('You’re offline. Changes will sync when you’re back online.'); });
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') { flush(); ensure(true); loadWeather(); } });
  setInterval(() => { if (document.visibilityState === 'visible' && navigator.onLine && !drag) { flush(); ensure(true); } }, POLL);
  setInterval(() => { if ($('sheet').hidden && !drag && document.visibilityState === 'visible') render(); }, 60 * 1000);
}

/* ================= Start ================= */
async function start() {
  try { if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {}); } catch (e) {}
  try { await initAuth(); }
  catch (e) { $('signin').hidden = false; $('login-err').textContent = 'Sign-in problem: ' + (e.message || e); $('login-err').hidden = false; return; }
  if (!account) {
    $('signin').hidden = false;
    $('login').addEventListener('click', () => {
      if (!navigator.onLine) { $('login-err').textContent = 'You need to be online to sign in the first time.'; $('login-err').hidden = false; return; }
      pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account' }).catch(e => { $('login-err').textContent = e.message; $('login-err').hidden = false; });
    });
    return;
  }
  $('app').hidden = false;
  $('who').textContent = 'Signed in as ' + (account.username || account.name || '');
  $('ver').textContent = 'App version: 23 December (spanning bars)';
  loadCache(); wire(); render(); syncUI();
  loadWeather();
  loadBankHols();
  await loadCategories(); await loadRules();
  if (!local.get('cal-rules-h1', false)) {
    const S = 'Services and worship';
    if (rulesId && rules[S] && !rules[S].some(w => /^harvest$/i.test(w))) { rules[S].push('Harvest'); saveRules().catch(() => {}); }
    local.set('cal-rules-h1', true);
  }
  render();
  flush(); ensure();
  if (!local.get('cal-sweep1', false)) sweep(false);
}
start();
})();
