/* MESco CRM Web — rozszerzenie CRM (Power Apps) o analizy i dashboard na żywo.
   Dane: SharePoint CRM System POC przez Microsoft Graph (logowanie M365 / MSAL). */
(() => {
'use strict';
const CFG = window.CRM_CONFIG;
const G = 'https://graph.microsoft.com/v1.0';

/* ================= ikony (Lucide, jak w Power Apps) ================= */
const I = {
  HR:"<path d='M16 2v2'/><path d='M17.915 22a6 6 0 0 0-12 0'/><path d='M8 2v2'/><circle cx='12' cy='12' r='4'/><rect x='3' y='4' width='18' height='18' rx='2'/>",
  FIRMY:"<path d='M6 22V4a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v18Z'/><path d='M6 12H4a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2h2'/><path d='M18 9h2a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2h-2'/><path d='M10 6h4'/><path d='M10 10h4'/><path d='M10 14h4'/><path d='M10 18h4'/>",
  KONTAKTY:"<path d='M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2'/><circle cx='9' cy='7' r='4'/><path d='M22 21v-2a4 4 0 0 0-3-3.87'/><path d='M16 3.13a4 4 0 0 1 0 7.75'/>",
  KALENDARZ:"<rect width='18' height='18' x='3' y='4' rx='2'/><path d='M16 2v4'/><path d='M8 2v4'/><path d='M3 10h18'/>",
  CENNIK:"<path d='M4 10h12'/><path d='M4 14h9'/><path d='M19 6a7.7 7.7 0 0 0-5.2-2A7.9 7.9 0 0 0 6 12c0 4.4 3.5 8 7.8 8 2 0 3.8-.8 5.2-2'/>",
  SZKOLENIA:"<path d='M21.42 10.922a1 1 0 0 0-.019-1.838L12.83 5.18a2 2 0 0 0-1.66 0L2.6 9.08a1 1 0 0 0 0 1.832l8.57 3.908a2 2 0 0 0 1.66 0z'/><path d='M22 10v6'/><path d='M6 12.5V16a6 3 0 0 0 12 0v-3.5'/>",
  OPPSY:"<polyline points='22 7 13.5 15.5 8.5 10.5 2 17'/><polyline points='16 7 22 7 22 13'/>",
  TECSY:"<path d='M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z'/><path d='m9 12 2 2 4-4'/>",
  PROSPECTING:"<circle cx='12' cy='12' r='10'/><circle cx='12' cy='12' r='6'/><circle cx='12' cy='12' r='2'/>",
  SUPPORTY:"<path d='M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z'/>",
  ZADANIA:"<path d='m3 17 2 2 4-4'/><path d='m3 7 2 2 4-4'/><path d='M13 6h8'/><path d='M13 12h8'/><path d='M13 18h8'/>",
  MARKETING:"<path d='m3 11 18-5v12L3 14v-3z'/><path d='M11.6 16.8a3 3 0 1 1-5.8-1.6'/>",
  DASHBOARD:"<rect width='7' height='9' x='3' y='3' rx='1'/><rect width='7' height='5' x='14' y='3' rx='1'/><rect width='7' height='9' x='14' y='12' rx='1'/><rect width='7' height='5' x='3' y='16' rx='1'/>",
  ADMIN:"<path d='M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z'/><line x1='4' x2='4' y1='22' y2='15'/>",
  USTAWIENIA:"<path d='M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z'/><circle cx='12' cy='12' r='3'/>",
  DEMO:"<path d='M2.586 17.414A2 2 0 0 0 2 18.828V21a1 1 0 0 0 1 1h3a1 1 0 0 0 1-1v-1a1 1 0 0 1 1-1h1a1 1 0 0 0 1-1v-1a1 1 0 0 1 1-1h.172a2 2 0 0 0 1.414-.586l.814-.814a6.5 6.5 0 1 0-4-4z'/><circle cx='16.5' cy='7.5' r='.5' fill='currentColor'/>",
  clock:"<circle cx='12' cy='12' r='10'/><polyline points='12 6 12 12 16 14'/>",
  activity:"<path d='M22 12h-4l-3 9L9 3l-3 9H2'/>",
  bars:"<line x1='12' x2='12' y1='20' y2='10'/><line x1='18' x2='18' y1='20' y2='4'/><line x1='6' x2='6' y1='20' y2='16'/>",
  list:"<path d='M3 12h.01'/><path d='M3 18h.01'/><path d='M3 6h.01'/><path d='M8 12h13'/><path d='M8 18h13'/><path d='M8 6h13'/>",
  phone:"<path d='M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z'/>",
  users:"<path d='M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2'/><circle cx='9' cy='7' r='4'/><path d='M22 21v-2a4 4 0 0 0-3-3.87'/><path d='M16 3.13a4 4 0 0 1 0 7.75'/>",
  box:"<path d='M11 21.73a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16V8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73z'/><path d='M12 22V12'/><path d='m3.3 7 7.703 4.734a2 2 0 0 0 1.994 0L20.7 7'/><path d='m7.5 4.27 9 5.15'/>",
  target:"<circle cx='12' cy='12' r='10'/><circle cx='12' cy='12' r='6'/><circle cx='12' cy='12' r='2'/>",
  note:"<path d='M16 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2V8Z'/><path d='M15 3v4a2 2 0 0 0 2 2h4'/>",
  sort:"<path d='m3 16 4 4 4-4'/><path d='M7 20V4'/><path d='m21 8-4-4-4 4'/><path d='M17 4v16'/>",
  ext:"<path d='M15 3h6v6'/><path d='M10 14 21 3'/><path d='M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6'/>",
  refresh:"<path d='M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8'/><path d='M21 3v5h-5'/><path d='M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16'/><path d='M8 16H3v5'/>",
  x:"<path d='M18 6 6 18'/><path d='m6 6 12 12'/>",
  chevL:"<path d='m15 18-6-6 6-6'/>",
  chevR:"<path d='m9 18 6-6-6-6'/>",
  alert:"<path d='m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3'/><path d='M12 9v4'/><path d='M12 17h.01'/>",
  euro:"<path d='M4 10h12'/><path d='M4 14h9'/><path d='M19 6a7.7 7.7 0 0 0-5.2-2A7.9 7.9 0 0 0 6 12c0 4.4 3.5 8 7.8 8 2 0 3.8-.8 5.2-2'/>",
  check:"<path d='M20 6 9 17l-5-5'/>",
  tag:"<path d='M12.586 2.586A2 2 0 0 0 11.172 2H4a2 2 0 0 0-2 2v7.172a2 2 0 0 0 .586 1.414l8.704 8.704a2.426 2.426 0 0 0 3.42 0l6.58-6.58a2.426 2.426 0 0 0 0-3.42z'/><circle cx='7.5' cy='7.5' r='.5' fill='currentColor'/>",
  edit:"<path d='M21.174 6.812a1 1 0 0 0-3.986-3.987L3.842 16.174a2 2 0 0 0-.5.83l-1.321 4.352a.5.5 0 0 0 .623.622l4.353-1.32a2 2 0 0 0 .83-.497z'/><path d='m15 5 4 4'/>",
};
const svg = (k, color, sw = 2) => `<svg viewBox="0 0 24 24" fill="none" stroke="${color || 'currentColor'}" stroke-width="${sw}" stroke-linecap="round" stroke-linejoin="round">${I[k] || ''}</svg>`;

/* ================= narzędzia ================= */
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt = n => n == null || isNaN(n) ? '—' : Math.round(n).toLocaleString('pl-PL');
const eur = n => fmt(n) + ' €';
const fmtK = n => n >= 1e6 ? (n/1e6).toLocaleString('pl-PL',{maximumFractionDigits:2})+' mln' : n >= 1e4 ? Math.round(n/1e3).toLocaleString('pl-PL')+' tys.' : fmt(n);
const sum = (a, f) => a.reduce((s, x) => s + (+f(x) || 0), 0);
const num = v => { if (v == null || v === '') return null; const n = typeof v === 'number' ? v : parseFloat(String(v).replace(/\s/g,'').replace(',','.')); return isNaN(n) ? null : n; };
const toD = s => { if (!s) return null; const d = new Date(s); return isNaN(d) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate()); };
const ds = d => d ? `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}` : '';
const dpl = d => d ? `${String(d.getDate()).padStart(2,'0')}.${String(d.getMonth()+1).padStart(2,'0')}.${d.getFullYear()}` : '—';
const TODAY = (() => { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); })();
const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
const daysTo = d => d ? Math.round((d - TODAY) / 864e5) : null;
const initials = s => String(s || '?').split(/\s+/).filter(Boolean).map(w => w[0]).join('').slice(0, 2).toUpperCase();
const lc = s => String(s || '').toLowerCase().trim();
// rok obrotowy Ansys XI–X: Q1 = lis–sty
const fyQ = d => { if (!d) return null; const m = d.getMonth()+1, y = d.getFullYear(); const fy = m >= 11 ? y+1 : y; const q = (m >= 11 || m === 1) ? 1 : m <= 4 ? 2 : m <= 7 ? 3 : 4; return { fy, q, key: fy*10+q, label: `Q${q}-FY${String(fy).slice(2)}` }; };
const fyBase = () => TODAY.getMonth()+1 >= 11 ? TODAY.getFullYear() : TODAY.getFullYear()-1; // jak w Power Apps: b
const qBounds = (b, q) => [[new Date(b,10,1), new Date(b+1,0,31)], [new Date(b+1,1,1), new Date(b+1,3,30)], [new Date(b+1,4,1), new Date(b+1,6,31)], [new Date(b+1,7,1), new Date(b+1,9,31)]][q-1];
const qRange = (fy, q) => { const [a, b] = qBounds(fy-1, q); const mn = ['sty','lut','mar','kwi','maj','cze','lip','sie','wrz','paź','lis','gru']; return `${mn[a.getMonth()]} ${a.getFullYear()} – ${mn[b.getMonth()]} ${b.getFullYear()}`; };
// Święta ustawowe PL (jak w support_ekran.yaml: Analiza inżynierów) — algorytm Gaussa na Wielkanoc
const easterSunday = y => { const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25),
  g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7,
  m = Math.floor((a + 11 * h + 22 * l) / 451), month = Math.floor((h + l - 7 * m + 114) / 31), day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(y, month - 1, day); };
const polishHolidays = (y1, y2) => { const s = new Set();
  for (let y = y1; y <= y2; y++) { const wn = easterSunday(y);
    [new Date(y,0,1), new Date(y,0,6), wn, addDays(wn,1), new Date(y,4,1), new Date(y,4,3), addDays(wn,49), addDays(wn,60),
      new Date(y,7,15), new Date(y,10,1), new Date(y,10,11), y >= 2025 ? new Date(y,11,24) : new Date(y,11,25), new Date(y,11,25), new Date(y,11,26)
    ].forEach(d => s.add(+d)); }
  return s; };
const isBizDay = (d, hol) => { const w = d.getDay(); return w !== 0 && w !== 6 && !hol.has(+d); };
const bizDays = (from, to, hol) => { if (!from || !to || from > to) return 0; let n = 0; for (let d = from; d <= to; d = addDays(d, 1)) if (isBizDay(d, hol)) n++; return n; };
const toast = (msg, kind = '') => { const t = $('#toast'); t.textContent = msg; t.className = 'on ' + kind; clearTimeout(t._h); t._h = setTimeout(() => t.className = '', 2600); };
const tip = $('#tip');
const showTip = (e, html) => { tip.innerHTML = html; tip.style.display = 'block'; tip.style.left = Math.min(e.clientX+14, innerWidth - tip.offsetWidth - 8) + 'px'; tip.style.top = Math.min(e.clientY+14, innerHeight - tip.offsetHeight - 8) + 'px'; };
const hideTip = () => tip.style.display = 'none';
const loader = (msg) => { const l = $('#loader'); if (msg === false) l.classList.add('hide'); else { l.classList.remove('hide'); $('#loadMsg').textContent = msg; } };

/* ================= auth + Graph ================= */
const MOCK = window.CRM_MOCK || null;
let msal, account;
async function token() {
  const req = { scopes: CFG.scopes, account };
  try { return (await msal.acquireTokenSilent(req)).accessToken; }
  catch (e) { await msal.acquireTokenRedirect(req); throw e; }
}
async function gfetch(url, opt = {}) {
  const t = await token();
  const r = await fetch(url.startsWith('http') ? url : G + url, { ...opt, headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json', ...(opt.headers || {}) } });
  if (!r.ok) { const tx = await r.text(); throw new Error(`Graph ${r.status}: ${tx.slice(0, 300)}`); }
  return r.status === 204 ? null : r.json();
}
let SITE = null; const LIST = {};
async function initSite() {
  if (MOCK) return;
  SITE = (await gfetch(`/sites/${CFG.siteHost}:${CFG.sitePath}?$select=id`)).id;
  let url = `/sites/${SITE}/lists?$select=id,displayName,name,system&$top=500`;
  while (url) { const j = await gfetch(url); j.value.forEach(l => { LIST[l.displayName] = l.id; LIST['@' + l.name] = l.id; }); url = j['@odata.nextLink']; }
}
async function items(list, fields) {
  if (MOCK) return (MOCK.lists[list] || []).map(f => ({ ...f }));
  const id = LIST[list]; if (!id) { console.warn('Brak listy', list); return []; }
  let url = `/sites/${SITE}/lists/${id}/items?$expand=fields($select=${fields.join(',')})&$top=999`;
  const out = [];
  while (url) { const j = await gfetch(url); j.value.forEach(it => out.push({ ...it.fields, id: +it.id })); url = j['@odata.nextLink']; }
  return out;
}
async function patchItem(list, id, fields) {
  if (MOCK) { const it = MOCK.lists[list].find(x => x.id === id); Object.assign(it, fields); return; }
  await gfetch(`/sites/${SITE}/lists/${LIST[list]}/items/${id}/fields`, { method: 'PATCH', body: JSON.stringify(fields) });
}
async function createItem(list, fields) {
  if (MOCK) { const id = Math.max(0, ...MOCK.lists[list].map(x => x.id)) + 1; MOCK.lists[list].push({ ...fields, id }); return { id }; }
  const r = await gfetch(`/sites/${SITE}/lists/${LIST[list]}/items`, { method: 'POST', body: JSON.stringify({ fields }) });
  return { id: +r.id };
}
async function deleteItem(list, id) {
  if (MOCK) { const arr = MOCK.lists[list]; const i = arr.findIndex(x => x.id === id); if (i >= 0) arr.splice(i, 1); return; }
  await gfetch(`/sites/${SITE}/lists/${LIST[list]}/items/${id}`, { method: 'DELETE' });
}
// pliki w domyślnej bibliotece dokumentów witryny (np. Panel/klienci.json, Panel/prasowka.json)
async function getGraphFile(path) {
  if (MOCK) return (MOCK.files && path in MOCK.files) ? MOCK.files[path] : null;
  try { return await gfetch(`/sites/${SITE}/drive/root:/${path}:/content`); }
  catch (e) { if (/^Graph 404/.test(e.message)) return null; throw e; }
}
async function putGraphFile(path, obj) {
  if (MOCK) { MOCK.files = MOCK.files || {}; MOCK.files[path] = obj; return; }
  await gfetch(`/sites/${SITE}/drive/root:/${path}:/content`, { method: 'PUT', body: JSON.stringify(obj) });
}
const isoNoon = d => d ? new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12).toISOString() : null;

/* ================= dane ================= */
const STAGES = ['Pierwszy kontakt','Discovery','Oferta','Spotkanie techniczne','Demo/Benchmark','Decyzja','Rewizja oferty','Wdrożenie/Realizacja'];
const STAGE_SHORT = ['Pierwszy kontakt','Discovery','Oferta','Spotk. tech.','Demo/Benchmark','Decyzja','Rewizja oferty','Wdrożenie'];
// [pole, etykieta, max] — jak w Power Apps: 0 → częściowo (8) → pełna
const MEDDIC = [['meddicM','Metric',15],['meddicE','Economic Buyer',25],['meddicDc','Decision Criteria',15],['meddicDp','Decision Process',15],['meddicI','Identify Pain',15],['meddicC','Champion',15]];
const medColor = v => v >= 70 ? ['#16A34A','#E6F6EE','c-ok'] : v >= 40 ? ['#D97706','#FEF3E2','c-amb'] : ['#DC2626','#FEE2E2','c-red'];
const DB = { loaded: null };
const ME = { name: '', mail: '', staff: false };
const F = {
  // Ulica/Miasto/Kodpocztowy/Oddzia_x0142_/DataNDA/SupportDay/Uwagi — nazwy wewnętrzne odgadnięte wg wzorca innych pól (bez spacji, polskie znaki jak _x0142_); zweryfikuj przy pierwszym teście lokalnym z prawdziwym SharePoint (patrz F w architekturze).
  Companies: ['CompaniesGUID','Nazwa','Pe_x0142_nanazwa','Status','Status1','Bran_x017c_a','Creator','TECSh','PreSalesh','SupportDay','WartoscTECS','MarzaTECS','SzkoleniaGratis','SzkolenieGratis','Utworzoneprzez_x002f_OpiekunLookupId','NumerAnsys','VAT','Ulica','Miasto','Kodpocztowy','Oddzia_x0142_','DataNDA','Uwagi'],
  Notes: ['Firma','Osoba','TypeLookupId','Rodzaj1','Totatka','Data','Follow_up','FollowUpStatus','Creator','Telefon','LiczbaPolaczen','Opps_ID','IdentyfikatorCompanies','IdentyfikatorContact','Etap','EtapProspecting','DodajFollowUp','Created'],
  Opps: ['Nazwaszansysprzeda_x017c_y','Firma','Status1','Etap1','Etap','Warto_x015b__x0107_wEUR','Spodziewanezamkni_x0119_cie','ClosedDate','Dataotwarcia','Rodzajbiznesu','TypBiznesu','IdentyfikatorCompanies','OPPSGUID','Creator','OpiekunOppsaLookupId',
    'meddicM','meddicE','meddicDc','meddicDp','meddicI','meddicC','FTDate','TerminDR','DISCH','DISB','DISP','OFP','OFSF','OFDate','QuoteNumber','QuoteNumberLink','TMFU','TMEB','OFDP','TMDC','TMM','DBDE','DBDate','DSM','DEB','RTL','RWH','RCR','WRDL','WROF','WRO','LinkSalesForce','DR_Odrzucony','Konkurencja','BrakDofinansowania','Zamkni_x0119_tyOppsNotes','Notatki'],
  Oferty: ['IdentyfikatorOpps','Suma','ProductID','Liczba_licencji','Paidup','TECS','Lease','Lease_Days','AEC','ALH','Rabat','PaidUP0','LeaseDays','AECYN','ALHYN'],
  Opps_TECS: ['Numer_klienta','Nazwaszansysprzeda_x017c_y_TECS','Pocz_x0105_tek_TECS','Koniec_TECS','OpiekunLookupId','Warto_x015b__x0107_','FirmaID','Etap1','TP','IdentyfikatorCompanies','TECSGUID','Demo','DemoOffice','DemoAdmLookupId','Data_Follow_Up','TECScreator'],
  Oferty_TECS: ['ProducID','Cena_TECS','Liczba_licencji','SUMA','Rabat','IdentyfikatorTECS','TP','TPValue','Demo','FirmaIDofertaTECS','Pocz_x0105_tek_TECS','Koniec_TECS'],
  Cennik_CRM: ['Title','field_2','field_3'],
  // Osoba/Creator/Opis/Status/SupportDay/Firma/TicketID/Zlecil — jak w pozostałych listach: zweryfikuj przy pierwszym teście lokalnym.
  // Data_x0020_zako_x0144_czenia = "Data zakończenia" wg ekranu support_ekran.yaml — nazwa zakodowana wg wzorca (spacja/polskie znaki), niepewna, zweryfikuj.
  Support: ['Data','Czas','IdentyfikatorCompanies','StatusTicket','MailSubject','Dla_sprzeda_x017c_y','Osoba','Creator','Opis','Status','SupportDay','Firma','TicketID','Zlecil','Data_x0020_zako_x0144_czenia'],
  UczestnicySzkolen: ['GUIDFirmy','DataSzkolenia','WartoscDarmowegoSzkolenia','NazwaSzkolenia','ImieNazwisko'],
  // Szkolenia_1 z yaml to ten sam SharePoint "Szkolenia" (osobna nazwa źródła danych tylko w Power Apps) — pola szkoleń klientów
  // (GUIDFirmy/WartoscDarmowegoSzkolenia) i inżynierów (Prowadz_x0105_cy1 itd.) żyją na jednej liście; zweryfikuj przy pierwszym teście
  Szkolenia: ['GUIDFirmy','DataSzkolenia','WartoscDarmowegoSzkolenia','Prowadz_x0105_cy1','Liczba_x0020_dni','GorzinyPrzygotowan','NazwaFirmy','NazwaSzkolenia'],
  // Lista nieużywana dotąd w appce web — nazwy pól wg ekranu Power Apps (EkraWidokuFirmy), zweryfikuj przed pierwszym zapisem
  StanPosiadania: ['IdentyfikatorCompanies','NazwaLicencji','LiczbaLicencji','KoniecTECS'],
  // Nieobecności (urlopy/L4) do analizy obciążenia inżynierów wg support_ekran.yaml — lista i pola niezweryfikowane, tylko do odczytu
  HRsecond: ['Pracownik1','PierwszyDzien','OstatniDzien','Urlop','L4','Opieka','Okolicznosciowy','LiczbaDni','Godziny'],
  // ⚠️ nazwy pól zgadywane wg support_ekran.yaml: Status = tak → były pracownik (czas liczony do DataKoncaPracy), Dzial = dział/zespół (MES/CFD/EM/OP/MESex)
  HRMain: ['Pracownik1','Status','DataKoncaPracy','Dzial'],
  KursyWalut: ['Waluta','Kurs'],
  activities: ['Notes_types'],
  MEScoStaff: ['Imi_x0119_iNazwisko','Email','SupportName'],
  MarketingKontakty: ['Imie','Nazwisko','Email','Telefon','Firma','Zrodlo','GUIDWebinar','GUIDKontaktu','Obecny','KonwertLead','FollowUp'],
  Contacts: ['Email','ContactGUID','IdentyfikatorCompanies','FirmaID','Imi_x0119_','Nazwisko','Stanowisko','Telefon'],
  Webinary: ['Tytul','GUIDWebinar','DataWebinaru','Status','GrupaDocelowa'],
  Leady: ['Firma','Imi_x0119_inazwisko','Data','ZrodloLookupId','OpiekunLookupId','OstatniaDataFollowUp','FollowUp','JakTrafil','Efekt','Status','Wartosc','Komentarz'],
  Source: ['Title'],
  // Stan zadań panelu handlowca (jeden wiersz na użytkownika) — zobacz stan-zadan-sharepoint.md. Lista opcjonalna: dopóki nie istnieje, items() zwraca [] z ostrzeżeniem w konsoli.
  PanelHandlowca: ['Email','Rep','Json','Updated'],
};
async function loadAll() {
  loader('Pobieram dane z SharePoint…');
  const names = Object.keys(F);
  const res = {};
  let done = 0;
  await Promise.all(names.map(async n => { res[n] = await items(n, F[n]); loader(`Pobieram dane z SharePoint… ${++done}/${names.length}`); }));
  // użytkownicy (kolumny Osoba)
  let users = [];
  try { users = MOCK ? (MOCK.users || []) : await (async () => { const id = LIST['@users'] || LIST['User Information List']; if (!id) return []; LIST['__users'] = id; return items('__users', ['Title','EMail']); })(); } catch (e) { console.warn(e); }
  build(res, users);
  DB.loaded = new Date();
}
const USERS = {};
function build(R, users) {
  users.forEach(u => USERS[u.id] = u.Title);
  const uname = id => id ? (USERS[+id] || '') : '';
  ME.staff = R.MEScoStaff.some(s => lc(s.Email) === lc(ME.mail));
  DB.kurs = num((R.KursyWalut.find(k => k.Waluta === 'EUR') || {}).Kurs) || 4.3;
  const act = {}; R.activities.forEach(a => act[a.id] = a.Notes_types);
  DB.rodzaje = R.activities.map(a => ({ id: a.id, name: a.Notes_types })).filter(a => a.name);
  // firmy
  DB.comp = R.Companies.map(c => ({
    id: c.id, guid: lc(c.CompaniesGUID), guidRaw: c.CompaniesGUID || '', name: (c.Nazwa || c.Pe_x0142_nanazwa || '').trim() || '(bez nazwy)',
    pelna: (c.Pe_x0142_nanazwa || '').trim(),
    status: c.Status || '', status1: c.Status1 || '', ac: [].concat(c.Bran_x017c_a || []).includes('Academic'), branza: [].concat(c.Bran_x017c_a || []).filter(b => b !== 'Academic').join(', '), creator: c.Creator || '',
    tecsh: num(c.TECSh) || 0, presh: num(c.PreSalesh) || 0, suppDay: num(c.SupportDay) || 0, wartTECS: num(c.WartoscTECS) || 0, marza: num(c.MarzaTECS) || 0,
    szkA: num(c.SzkoleniaGratis) || 0, szkB: num(c.SzkolenieGratis) || 0, opiekun: uname(c.Utworzoneprzez_x002f_OpiekunLookupId) || c.Creator || '',
    numerAnsys: c.NumerAnsys || '', nip: (c.VAT || '').trim(), ulica: (c.Ulica || '').trim(), miasto: (c.Miasto || '').trim(), kod: (c.Kodpocztowy || '').trim(),
    oddzial: !!c.Oddzia_x0142_, nda: toD(c.DataNDA), uwagi: (c.Uwagi || '').trim(),
  }));
  DB.compBy = {}; DB.comp.forEach(c => { if (c.guid) DB.compBy[c.guid] = c; });
  const cname = (guid, fb) => { const c = DB.compBy[lc(guid)]; return c ? c.name : (fb || '').trim() || '(brak firmy)'; };
  const cac = guid => { const c = DB.compBy[lc(guid)]; return c ? c.ac : false; };
  // notatki
  DB.notes = R.Notes.map(n => ({
    id: n.id, firma: (n.Firma || '').trim(), guid: lc(n.IdentyfikatorCompanies), osoba: n.Osoba || '', rodzaj: act[n.TypeLookupId] || n.Rodzaj1 || '', typeId: n.TypeLookupId,
    text: n.Totatka || '', data: toD(n.Data || n.Created), fu: toD(n.Follow_up), fuDone: !!n.FollowUpStatus, creator: n.Creator || '', tel: (n.Telefon || '').trim(),
    calls: num(n.LiczbaPolaczen) || 0, opps: lc(n.Opps_ID), contact: n.IdentyfikatorContact || '', etap: n.Etap || '', etapP: n.EtapProspecting || '', raw: n,
  }));
  const notesBy = {}; DB.notes.forEach(n => { if (n.opps) (notesBy[n.opps] = notesBy[n.opps] || []).push(n); });
  const nInfo = g => { const a = notesBy[g] || []; let last = null; a.forEach(n => { if (n.data && (!last || n.data > last)) last = n.data; }); return { n: a.length, last }; };
  // oferty sprzedaży
  DB.offers = {}; R.Oferty.forEach(o => { const g = lc(o.IdentyfikatorOpps); if (g) (DB.offers[g] = DB.offers[g] || []).push(o); });
  const offBy = {}; R.Oferty.forEach(o => { const g = lc(o.IdentyfikatorOpps); if (!g) return; const x = offBy[g] = offBy[g] || { n: 0, s: 0 }; x.n++; x.s += num(o.Suma) || 0; });
  // szanse sprzedaży
  const mkSale = o => {
    const g = lc(o.OPPSGUID), ni = nInfo(g), of = offBy[g] || { n: 0, s: 0 };
    const close = toD(o.Spodziewanezamkni_x0119_cie), closedWin = toD(o.ClosedDate);
    const st = o.Status1 || 'Aktywny';
    const x = { id: o.id, guid: g, name: o.Nazwaszansysprzeda_x017c_y || '', compGuid: lc(o.IdentyfikatorCompanies), comp: cname(o.IdentyfikatorCompanies, o.Firma), ac: cac(o.IdentyfikatorCompanies),
      status1: st, stage: o.Etap1 || o.Etap || '', eur: num(o.Warto_x015b__x0107_wEUR) || 0, close, closedWin, openD: toD(o.Dataotwarcia), rodz: o.Rodzajbiznesu || '', typ: o.TypBiznesu || '',
      creator: o.Creator || '', owner: uname(o.OpiekunOppsaLookupId) || o.Creator || '', nOffers: of.n, offerSum: of.s, nNotes: ni.n, lastNote: ni.last, raw: o };
    x.med = MEDDIC.map(m => num(o[m[0]]) || 0); x.meddic = x.med.reduce((a, b) => a + b, 0);
    x.grp = st === 'Zamknięty wygrany' ? 'won' : st === 'Zamknięty przegrany' ? 'lost' : 'open';
    x.value = x.eur; x.fq = fyQ(x.grp === 'open' ? close : (closedWin || close)); x.days = daysTo(close);
    x.idle = x.lastNote ? Math.round((TODAY - x.lastNote) / 864e5) : (x.openD ? Math.round((TODAY - x.openD) / 864e5) : null);
    x.flags = [];
    if (x.grp === 'open') {
      if (!close) x.flags.push(['Brak daty zamknięcia', 'c-amb']); else if (x.days < 0) x.flags.push(['Po terminie', 'c-red']);
      if (['Oferta','Rewizja oferty','Decyzja'].includes(x.stage) && !x.nOffers) x.flags.push(['Bez oferty', 'c-red']);
      if (STAGES.indexOf(x.stage) >= 5 && x.meddic < 40) x.flags.push([`MEDDIC ${x.meddic}%`, 'c-amb']);
      if (!x.nNotes) x.flags.push(['Bez notatek', 'c-amb']); else if (x.idle > 60) x.flags.push([`Brak notatki ${x.idle} dni`, 'c-amb']);
    }
    // marża / premie wg Power Apps
    const mz = { 'New Business': .35, 'B2TECS': .35, 'New Logo': .45 }[x.rodz] || 0;
    const mzP = { 'New Business': .35, 'B2TECS': .35, 'New Logo': .35 }[x.rodz] || 0;
    const st2 = x.rodz === 'New Logo' ? .05 : .025;
    x.marza = x.eur * mz; x.premQ = x.eur * mzP * st2 * .4; x.premR = x.eur * mzP * st2 * .6;
    return x;
  };
  DB.mkSale = mkSale; DB.sales = R.Opps.map(mkSale);
  // cennik
  const price = {}; R.Cennik_CRM.forEach(c => { if (c.Title) price[lc(c.Title)] = [num(c.field_2), num(c.field_3)]; });
  // pozycje ofert TECS
  DB.tecsLines = R.Oferty_TECS.map(l => ({ id: l.id, g: lc(l.IdentyfikatorTECS), prod: l.ProducID || '', qty: num(l.Liczba_licencji), price: num(l.Cena_TECS), sum: num(l.SUMA), disc: num(l.Rabat),
    tp: !!l.TP, tpValue: num(l.TPValue) || 0, demo: !!l.Demo, firma: (l.FirmaIDofertaTECS || '').trim(), start: toD(l.Pocz_x0105_tek_TECS), end: toD(l.Koniec_TECS) }));
  const linesBy = {}; DB.tecsLines.forEach(l => { if (l.g) (linesBy[l.g] = linesBy[l.g] || []).push(l); });
  // TECS
  const DONE = ['Zamówione','Wystawiona faktura','Rezygnacja z TECS'];
  DB.tecs = R.Opps_TECS.map(o => {
    const g = lc(o.TECSGUID), ls = linesBy[g] || [], ni = nInfo(g);
    const has = ls.some(l => l.sum != null), offerSum = sum(ls, l => l.sum);
    const x = { id: o.id, guid: g, compGuid: lc(o.IdentyfikatorCompanies), comp: cname(o.IdentyfikatorCompanies, o.FirmaID), ac: cac(o.IdentyfikatorCompanies),
      owner: uname(o.OpiekunLookupId) || o.TECScreator || '(brak)', stage: o.Etap1 || '', start: toD(o.Pocz_x0105_tek_TECS), end: toD(o.Koniec_TECS),
      wart: num(o.Warto_x015b__x0107_), offerSum: has ? offerSum : null, nOffers: ls.length, nNotes: ni.n, lastNote: ni.last, tp: !!o.TP, name: o.Nazwaszansysprzeda_x017c_y_TECS || '',
      raw: o, demoFlag: !!o.Demo, demoOffice: !!o.DemoOffice, demoAdm: uname(o.DemoAdmLookupId), follow: toD(o.Data_Follow_Up), nrAnsys: o.Numer_klienta || '', lines: ls };
    x.value = (x.offerSum != null && x.offerSum > 0) ? x.offerSum : (x.wart || 0);
    x.valSrc = (x.offerSum != null && x.offerSum > 0) ? 'oferta' : 'pole';
    x.grp = x.stage === 'Demo' ? 'demo' : x.tp ? 'tp' : ['Przygotowanie oferty','Oferta wysłana'].includes(x.stage) ? 'open' : ['Zamówione','Wystawiona faktura'].includes(x.stage) ? 'won' : x.stage === 'Rezygnacja z TECS' ? 'lost' : 'other';
    x.fq = fyQ(x.end); x.days = daysTo(x.end);
    const active = x.grp === 'open' || (x.grp === 'tp' && !DONE.includes(x.stage));
    x.priceIssues = [];
    if (active && x.days != null && x.days >= 0) ls.forEach(l => {
      const p = price[lc(l.prod)]; const ref = p ? (x.tp ? p[1] : p[0]) : null;
      if (!p) x.priceIssues.push({ ...l, ref, kind: 'brak w cenniku' });
      else if (!l.price) x.priceIssues.push({ ...l, ref, kind: 'brak ceny w ofercie' });
      else if (ref != null && Math.abs(l.price - ref) > .5) x.priceIssues.push({ ...l, ref, diff: l.price - ref, kind: l.price < ref ? 'niższa niż cennik' : 'wyższa niż cennik' });
    });
    x.flags = [];
    if (active) {
      if (x.days != null && x.days < 0) x.flags.push(['Po terminie', 'c-red']);
      if (!x.nOffers) x.flags.push(['Bez oferty', 'c-red']);
      if (!x.nNotes) x.flags.push([x.days != null && x.days <= 90 ? 'Bez notatek — pilne' : 'Bez notatek', x.days != null && x.days <= 90 ? 'c-red' : 'c-amb']);
      if (x.stage === 'Przygotowanie oferty' && x.days != null && x.days >= 0 && x.days <= 90) x.flags.push(['Oferta do wysłania', 'c-amb']);
      if (x.priceIssues.some(p => p.diff != null)) x.flags.push(['Cena ≠ cennik', 'c-amb']);
    }
    return x;
  });
  // support na firmę
  const now = TODAY, mk = d => d.getFullYear()*12 + d.getMonth(), nowM = mk(now);
  DB.sup = {};
  R.Support.forEach(s => { const g = lc(s.IdentyfikatorCompanies), d = toD(s.Data); if (!g || !d) return;
    const x = DB.sup[g] = DB.sup[g] || { n: 0, n90: 0, n365: 0, h365: 0, last: null, m: Array(12).fill(0), open: 0, subj: [] };
    if (['W toku','Oczekuje na odpowiedź','Przydzielony'].includes(s.StatusTicket)) x.open++;
    if (s.MailSubject) x.subj.push([d, s.MailSubject]);
    if (s.Dla_sprzeda_x017c_y && (now - d) / 864e5 <= 365) { x.pre365 = (x.pre365 || 0) + 1; if (!x.preLast || d > x.preLast) x.preLast = d; }
    const age = (now - d) / 864e5; x.n++; if (age <= 90) x.n90++; if (age <= 365) { x.n365++; x.h365 += num(s.Czas) || 0; }
    if (!x.last || d > x.last) x.last = d; const mi = 11 - (nowM - mk(d)); if (mi >= 0 && mi < 12) x.m[mi]++; });
  DB.supMonths = Array.from({ length: 12 }, (_, i) => { const d = new Date(now.getFullYear(), now.getMonth() - 11 + i, 1); return ['sty','lut','mar','kwi','maj','cze','lip','sie','wrz','paź','lis','gru'][d.getMonth()] + ' ' + String(d.getFullYear()).slice(2); });
  // darmowe szkolenia (12 mies.) na firmę, PLN
  DB.szk = {}; const yAgo = addDays(TODAY, -365);
  [['A', R.UczestnicySzkolen], ['B', R.Szkolenia]].forEach(([k, arr]) => arr.forEach(s => { const g = lc(s.GUIDFirmy), d = toD(s.DataSzkolenia); if (!g || !d || d > TODAY || d < yAgo) return;
    const x = DB.szk[g] = DB.szk[g] || { A: 0, B: 0, n: 0, last: null }; x[k] += num(s.WartoscDarmowegoSzkolenia) || 0; x.n++; if (!x.last || d > x.last) x.last = d; }));
  // listy surowe do okien Supporty / Szkolenia / Stan posiadania (karta firmy) i do modułu Supporty
  // TYMCZASOWA DIAGNOSTYKA: Support.Creator wychodzi puste na produkcyjnych danych — loguję surowe pole pierwszego zgłoszenia,
  // żeby sprawdzić w konsoli (F12), jak faktycznie nazywa się w SharePoint kolumna "opiekun w MESco" (TODO: usunąć po ustaleniu).
  if (R.Support && R.Support.length) console.log('[diag] Support — surowe pola pierwszego zgłoszenia:', R.Support[0]);
  DB.supAll = R.Support.map(s => { const g = lc(s.IdentyfikatorCompanies), d = toD(s.Data);
    return { id: s.id, guid: g, firma: cname(s.IdentyfikatorCompanies, s.Firma), data: d, dataZakon: toD(s.Data_x0020_zako_x0144_czenia),
      czas: num(s.Czas) || 0, osoba: s.Osoba || '', creator: s.Creator || '', zlecil: s.Zlecil || '', opis: s.Opis || '', closed: !!s.Status,
      presales: !!s.Dla_sprzeda_x017c_y, supportDay: !!s.SupportDay, ticketId: s.TicketID || s.id, subject: s.MailSubject || '', statusTicket: s.StatusTicket || '',
      typ: s.SupportDay ? 'Support Day' : s.Dla_sprzeda_x017c_y ? 'PreSales' : 'TECS' }; });
  DB.supList = {}; DB.supAll.forEach(s => { if (s.guid) (DB.supList[s.guid] = DB.supList[s.guid] || []).push(s); });
  DB.szkList = {}; R.UczestnicySzkolen.forEach(s => { const g = lc(s.GUIDFirmy), d = toD(s.DataSzkolenia); if (!g) return;
    (DB.szkList[g] = DB.szkList[g] || []).push({ id: s.id, data: d, nazwa: s.NazwaSzkolenia || '(bez nazwy)', osoba: s.ImieNazwisko || '' }); });
  DB.stanPos = {}; (R.StanPosiadania || []).forEach(s => { const g = lc(s.IdentyfikatorCompanies); if (!g) return;
    (DB.stanPos[g] = DB.stanPos[g] || []).push({ id: s.id, nazwa: s.NazwaLicencji || '', liczba: num(s.LiczbaLicencji) || 0, koniec: toD(s.KoniecTECS) }); });
  // licencje z aktywnym TECS do okna "Stan posiadania" — z już wczytanych Oferty_TECS/Opps_TECS, bez nowych pól SharePoint
  const tecsCompBy = {}; DB.tecs.forEach(o => { tecsCompBy[o.guid] = { compGuid: o.compGuid, name: o.name, closed: DONE.includes(o.stage) }; });
  DB.licTecs = {}; DB.tecsLines.forEach(l => { const t = tecsCompBy[l.g]; if (!t || !t.compGuid) return;
    (DB.licTecs[t.compGuid] = DB.licTecs[t.compGuid] || []).push({ prod: l.prod, qty: l.qty, end: l.end, tp: l.tp, demo: l.demo, closed: t.closed, oppName: t.name }); });
  // Analiza inżynierów (moduł Supporty): nieobecności, szkolenia prowadzone, lista inżynierów — listy/pola niezweryfikowane (patrz F)
  DB.hrAbs = (R.HRsecond || []).map(h => ({ person: h.Pracownik1 || '', from: toD(h.PierwszyDzien), to: toD(h.OstatniDzien), days: num(h.LiczbaDni), hours: num(h.Godziny),
    kind: h.Urlop ? 'Urlop' : h.L4 ? 'L4' : h.Opieka ? 'Opieka' : h.Okolicznosciowy ? 'Okolicznościowy' : '' })).filter(h => h.person && h.from && h.to && h.kind);
  DB.szkTrain = (R.Szkolenia || []).map(s => ({ person: s.Prowadz_x0105_cy1 || '', data: toD(s.DataSzkolenia), dni: num(s.Liczba_x0020_dni) || 0, godzPrzyg: num(s.GorzinyPrzygotowan) || 0,
    firma: s.NazwaFirmy || '', nazwa: s.NazwaSzkolenia || '' })).filter(s => s.person && s.data);
  DB.staffSupport = [...new Set(R.MEScoStaff.map(s => s.SupportName).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  // podział na zespoły (Dzial: MES/CFD/EM/OP/MESex) i byli pracownicy (Status=tak, czas liczony do DataKoncaPracy) — lista niezweryfikowana, patrz F
  DB.hrMain = (R.HRMain || []).map(h => ({ person: h.Pracownik1 || '', left: !!h.Status, endDate: toD(h.DataKoncaPracy), dzial: h.Dzial || '' })).filter(h => h.person);
  // listy pomocnicze
  DB.owners = [...new Set(DB.tecs.map(o => o.owner).concat(DB.sales.map(o => o.owner)).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  // marketing: kontakty CRM po e-mailu, webinary, zapisy
  DB.contacts = R.Contacts.map(c => ({ id: c.id, guid: c.ContactGUID || '', mail: lc(c.Email), compGuid: lc(c.IdentyfikatorCompanies), firma: c.FirmaID || '', name: ((c.Imi_x0119_ || '') + ' ' + (c.Nazwisko || '')).trim(), stan: c.Stanowisko || '', tel: (c.Telefon || '').trim() }));
  DB.contactByMail = {}; DB.contactByGuid = {}; DB.contacts.forEach(c => { if (c.mail) DB.contactByMail[c.mail] = c; if (c.guid) DB.contactByGuid[lc(c.guid)] = c; });
  DB.webinars = R.Webinary.map(w => ({ id: w.id, guid: lc(w.GUIDWebinar), title: (w.Tytul || '').trim() || '(bez tytułu)', date: toD(w.DataWebinaru), status: w.Status || '', grupa: w.GrupaDocelowa || '' }));
  DB.webBy = {}; DB.webinars.forEach(w => DB.webBy[w.guid] = w);
  DB.mkt = R.MarketingKontakty.map(m => { const mail = lc(m.Email), c = (m.GUIDKontaktu && DB.contactByGuid[lc(m.GUIDKontaktu)]) || DB.contactByMail[mail] || null;
    return { id: m.id, mail, name: ((m.Imie || '') + ' ' + (m.Nazwisko || '')).replace(/\s+/g, ' ').trim(), tel: m.Telefon || '', firmaTxt: (m.Firma || '').trim(), zrodlo: (m.Zrodlo || '').trim(), web: DB.webBy[lc(m.GUIDWebinar)] || { guid: lc(m.GUIDWebinar), title: '(nieznane wydarzenie)', date: null },
      obecny: m.Obecny === 'Tak' ? true : m.Obecny === 'Nie' ? false : null, guidK: m.GUIDKontaktu || '', contact: c, lead: !!m.KonwertLead }; });
  // leady
  const src = {}; (R.Source || []).forEach(x => src[x.id] = x.Title || '');
  const notesByName = {}; DB.notes.forEach(n => { if (n.firma && n.data) (notesByName[lc(n.firma)] = notesByName[lc(n.firma)] || []).push(n.data); });
  DB.leads = (R.Leady || []).map(l => { const data = toD(l.Data), fu = toD(l.OstatniaDataFollowUp), firma = (l.Firma || '').trim();
    const nd = (notesByName[lc(firma)] || []).filter(d => !data || d >= data);
    const last = [data, fu, ...nd].filter(Boolean).sort((a, b) => b - a)[0] || null;
    return { id: l.id, firma, osoba: (l.Imi_x0119_inazwisko || '').trim(), data, fu, status: l.Status || '', efekt: l.Efekt || '', jak: l.JakTrafil || '', zrodlo: src[+l.ZrodloLookupId] || '',
      owner: uname(l.OpiekunLookupId), wart: num(l.Wartosc), last, idle: last ? Math.round((TODAY - last) / 864e5) : null, raw: l }; });
  // notatki per firma (guid i nazwa) — do oceny zaangażowania
  DB.cNotes = {}; DB.notes.forEach(n => { [n.guid, 'n:' + lc(n.firma)].forEach(k => { if (k && k !== 'n:') (DB.cNotes[k] = DB.cNotes[k] || []).push(n); }); });
  // ostatni kontakt (dowolna notatka) per firma
  DB.lastByComp = {}; DB.notes.forEach(n => { if (!n.data) return; [n.guid, 'n:' + lc(n.firma)].forEach(k => { if (k && k !== 'n:' && (!DB.lastByComp[k] || n.data > DB.lastByComp[k])) DB.lastByComp[k] = n.data; }); });
  DB.quarters = [...new Map(DB.tecs.concat(DB.sales).filter(o => o.fq).map(o => [o.fq.key, o.fq])).values()].sort((a, b) => a.key - b.key);
  // stan zadań panelu handlowca — jeden wiersz na użytkownika (patrz stan-zadan-sharepoint.md)
  DB.panelRaw = R.PanelHandlowca || []; // wszystkie wiersze, do których mamy dostęp (kierownik widzi wszystkie, handlowiec tylko swój — uprawnienia listy)
  const prow = DB.panelRaw.find(p => lc(p.Email) === lc(ME.mail));
  DB.panelRowId = prow ? prow.id : null;
  try { DB.panelState = (prow && prow.Json) ? JSON.parse(prow.Json) : { items: {} }; } catch (e) { DB.panelState = { items: {} }; }
  if (!DB.panelState.items) DB.panelState.items = {};
}

/* ================= stan + routing ================= */
const ST = { mod: 'dashboard', tab: 'todo', sort: {}, g: { owner: '', comp: '', q: '', seg: 'all' },
  todo: { plus7: false, desc: false }, plan: { who: 'me', ciche: 14, showAllTasks: false }, sp: { who: 'me', seg: 'klient', dni: 365 }, akt: { od: new Date(TODAY.getFullYear(), TODAY.getMonth(), 1), do: TODAY, h: '', r: '', f: '' },
  rs: { tryb: 'szanse', od: null, do: null, desc: true, h: '', f: '', r: '', t: '', s: '', to: '', te: '', tf: '', pf: '', pl: '', onlyTP: false },
  hg: { pre: false, all: false, st: '', op: '' }, mk: { q: '', crm: '', min: 1, att: '', web: '' }, df: { all: false, op: '', st: '', f: '', lim: 60 }, sstage: '',
  lf: { q: '', owner: '', status: '' },
  sv: { typ: '', who: 'all', f: '', op: '', od: new Date(TODAY.getFullYear(), 0, 1), do: new Date(TODAY.getFullYear(), 11, 31), del: null },
  svr: { tab: 'obc', status: 'all', typ: 'all', op: '', f: '', zlec: '', od: new Date(TODAY.getFullYear(), 0, 1), do: new Date(TODAY.getFullYear(), 11, 31) },
  svi: { od: new Date(TODAY.getFullYear(), 0, 1), do: TODAY, typ: 'all', inz: '', sort: 'Godz', grupa: '', byli: false },
  svt: { rok: TODAY.getFullYear(), grupa: '', byli: false }, pact: { dni: 90 }, mkl: { who: 'me' } };
try { const s = JSON.parse(localStorage.getItem('mescocrm') || '{}'); if (s.g) Object.assign(ST.g, s.g); if (s.pact) Object.assign(ST.pact, s.pact); } catch (e) {}
const save = () => { try { localStorage.setItem('mescocrm', JSON.stringify({ g: ST.g, pact: ST.pact })); } catch (e) {} };
const MODS = {
  dashboard: { name: 'Dashboard', icon: 'DASHBOARD', tabs: [['todo','To-Do','clock'],['plan','Plan na tydzień','KALENDARZ'],['mklienci','Moi klienci','FIRMY'],['zespol','Zespół','users'],['pdemo','Kody demo — moi klienci','DEMO'],['spotk','Bez spotkań 12 mies.','users'],['akt','Aktywności','activity'],['sprz','Raport sprzedaży','OPPSY'],['godz','Godziny TECS / PreSales','bars'],['firmy','Bilans firm','FIRMY']] },
  tecs: { name: 'TECS — odnowienia', icon: 'TECSY', g: true, tabs: [['przeglad','Przegląd','DASHBOARD'],['otwarte','Do zamknięcia','clock'],['zamkniete','Zamknięte','check'],['ceny','Kontrola cen','euro'],['tp','TP','tag'],['bez-oferty','Bez oferty','alert'],['bez-notatek','Bez notatek','note']] },
  oppsy: { name: 'Szanse sprzedaży', icon: 'OPPSY', g: true, tabs: [['s-przeglad','Przegląd','DASHBOARD'],['s-otwarte','W toku','clock'],['s-zamkniete','Wygrane / przegrane','check'],['s-alerty','Alerty','alert']] },
  firmy: { name: 'Firmy', icon: 'FIRMY', g: true, noQ: true, tabs: [['lista','Lista firm','FIRMY'],['klienci','Wykorzystanie TECS','SUPPORTY']] },
  marketing: { name: 'Marketing — webinary i wydarzenia', icon: 'MARKETING', tabs: [['m-osoby','Uczestnicy','users'],['m-firmy','Firmy','FIRMY'],['m-web','Wydarzenia','KALENDARZ']] },
  demo: { name: 'Kody demo', icon: 'DEMO', g: true, noQ: true, tabs: [['demo-akt','Aktywne i kończące się','clock'],['demo-all','Wszystkie demo','list'],['demo-konw','Konwersja','OPPSY']] },
  supporty: { name: 'Supporty', icon: 'SUPPORTY', noQ: true, tabs: [['sv-przeglad','Przegląd','DASHBOARD'],['sv-statystyki','Statystyki','bars'],['sv-inzynierowie','Analiza inżynierów','users']] },
};
const NAV = [['HR',null],['FIRMY','firmy'],['KONTAKTY',null],['KALENDARZ',null],['CENNIK',null],['SZKOLENIA',null],['OPPSY','oppsy'],['TECSY','tecs'],['DEMO','demo'],['PROSPECTING',null],['SUPPORTY','supporty'],['ZADANIA',null],['MARKETING','marketing'],['DASHBOARD','dashboard'],['ADMIN',null],['USTAWIENIA',null]];
function fromHash() { const [m, t, id] = location.hash.slice(1).split('/').map(decodeURIComponent);
  if (m === 'oppsy' && t === 'opp' && id) { ST.mod = m; ST.tab = 'opp'; ST.oppId = +id; return; }
  if (m === 'firmy' && t === 'karta' && id) { ST.mod = m; ST.tab = 'karta'; ST.firmId = +id; return; }
  if (m === 'oppsy' && t === 's-otwarte') ST.sstage = id || '';
  if (MODS[m]) { ST.mod = m; ST.tab = MODS[m].tabs.some(x => x[0] === t) ? t : MODS[m].tabs[0][0]; } }
window.addEventListener('hashchange', () => { fromHash(); render(); });
const go = (m, t, x) => { location.hash = m + '/' + (t || MODS[m].tabs[0][0]) + (x ? '/' + encodeURIComponent(x) : ''); };
// powrót: poprzedni ekran aplikacji (jak Back() w Power Apps), a gdy go nie ma — lista szans
let navDepth = 0; window.addEventListener('hashchange', () => { navDepth++; window.scrollTo(0, 0); });
const goBack = fb => { if (navDepth > 0) { navDepth -= 2; history.back(); } else fb(); };

/* ================= tabela, wykres ================= */
function table(id, cols, rows, def, opts = {}) {
  if (!rows.length) return `<div class="empty">${opts.empty || 'Brak pozycji dla wybranych filtrów'}</div>`;
  const s = ST.sort[id] || def || { k: 0, asc: true }; const c = cols[s.k] || cols[0]; const get = c.v || (r => r[c.key]);
  const sorted = [...rows].sort((a, b) => { let x = get(a), y = get(b); if (x instanceof Date) x = +x; if (y instanceof Date) y = +y; if (x == null || x === '') return 1; if (y == null || y === '') return -1; const r = typeof x === 'string' ? x.localeCompare(y, 'pl') : x - y; return s.asc ? r : -r; });
  const lim = opts.limit || 500, shown = sorted.slice(0, lim);
  return `<div class="tbl-wrap"><table data-t="${id}"><thead><tr>${cols.map((c, i) => `<th data-i="${i}" class="${c.num ? 'num' : ''} ${i === s.k ? 'sorted' + (s.asc ? ' asc' : '') : ''}">${c.h}</th>`).join('')}</tr></thead><tbody>${
    shown.map(r => `<tr>${cols.map(c => `<td class="${c.num ? 'num' : ''}">${c.f ? c.f(r) : esc((c.v || (x => x[c.key]))(r))}</td>`).join('')}</tr>`).join('')}</tbody></table></div>${sorted.length > lim ? `<div class="desc" style="margin-top:6px">Pokazano ${lim} z ${sorted.length}.</div>` : ''}`;
}
document.addEventListener('click', e => { const th = e.target.closest('th[data-i]'); if (!th) return; const id = th.closest('table').dataset.t, i = +th.dataset.i; const cur = ST.sort[id]; ST.sort[id] = { k: i, asc: cur && cur.k === i ? !cur.asc : false }; render(); });
const kpi = (lab, val, sub, icon, c = '#5B6CDB', bg = '#EEF0FC') => `<div class="kpi">${icon ? `<div class="kic" style="background:${bg}">${svg(icon, c)}</div>` : ''}<div><div class="lab">${lab}</div><div class="val">${val}</div>${sub ? `<div class="s">${sub}</div>` : ''}</div></div>`;
const ptitle = (icon, c, bg, title, sub, right = '') => `<div class="ptitle"><div class="ic" style="background:${bg}">${svg(icon, c)}</div><div><h2>${title}</h2>${sub ? `<div class="sub">${sub}</div>` : ''}</div><div class="right">${right}</div></div>`;
const chips = flags => flags.map(f => `<span class="chip ${f[1]}">${esc(f[0])}</span>`).join('');
const daysCell = d => d == null ? '—' : d < 0 ? `<span class="chip c-red">${-d} dni po</span>` : d <= 90 ? `<span class="chip c-amb">${d} dni</span>` : d + ' dni';
const SPU = 'https://' + CFG.siteHost + CFG.sitePath + '/Lists/';
const tecsLink = o => `<a class="lnk" href="${SPU}Opps_TECS/DispForm.aspx?ID=${o.id}" target="_blank" rel="noopener">#${o.id}</a>`;
const saleLink = o => `<a class="lnk" href="${SPU}Szanse%20Sprzeday/DispForm.aspx?ID=${o.id}" target="_blank" rel="noopener">#${o.id}</a>`;
const compLink = (name, guid) => { const c = DB.compBy[lc(guid)]; return c ? `<a class="lnk" href="#firmy/karta/${c.id}" title="Karta firmy">${esc(name)}</a>` : esc(name); };
const copyText = (txt, label) => { if (!txt) return; (navigator.clipboard ? navigator.clipboard.writeText(txt) : Promise.reject()).then(() => toast((label || 'Skopiowano') + ': ' + txt, 'ok')).catch(() => toast(label || txt, '')); };
const stageChip = s => `<span class="chip ${['Zamówione','Wystawiona faktura','Zamknięty wygrany'].includes(s) ? 'c-ok' : ['Rezygnacja z TECS','Zamknięty przegrany'].includes(s) ? 'c-red' : s === 'Demo' ? 'c-vio' : 'c-br'}">${esc(s || '—')}</span>`;

function qChart(list, colors = { won: '#16A34A', open: '#5B6CDB', lost: '#DC2626' }) {
  const ser = [['won','Wygrane',colors.won],['open','Do zamknięcia',colors.open],['lost','Przegrane',colors.lost]];
  const qs = DB.quarters.filter(q => list.some(o => o.fq && o.fq.key === q.key && ['won','open','lost'].includes(o.grp)));
  if (!qs.length) return '<div class="empty">Brak danych</div>';
  const data = qs.map(q => { const o = { q }; ser.forEach(s => { const it = list.filter(x => x.fq && x.fq.key === q.key && x.grp === s[0]); o[s[0]] = sum(it, x => x.value); o[s[0]+'N'] = it.length; }); o.tot = o.won + o.open + o.lost; return o; });
  const max = Math.max(...data.map(d => d.tot), 1), W = Math.max(600, qs.length * 64), H = 250, pl = 58, pb = 38, pt = 8, iw = W - pl - 10, ih = H - pb - pt, bw = Math.min(34, iw / qs.length * .6);
  const nice = v => { const p = Math.pow(10, Math.floor(Math.log10(v))); const n = v / p; return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10) * p; };
  const top = nice(max), y = v => pt + ih - v / top * ih, cur = fyQ(TODAY);
  let g = [0,.25,.5,.75,1].map(t => `<line x1="${pl}" x2="${W-10}" y1="${y(t*top)}" y2="${y(t*top)}" stroke="#EEF0F3"/><text x="${pl-6}" y="${y(t*top)+4}" text-anchor="end">${fmtK(t*top)}</text>`).join('');
  data.forEach((d, i) => { const cx = pl + iw * (i + .5) / qs.length, x = cx - bw/2; let acc = 0; const segs = ser.filter(s => d[s[0]] > 0);
    segs.forEach((s, j) => { const v = d[s[0]], y0 = y(acc), h = Math.max(0, y0 - y(acc + v) - (j < segs.length - 1 ? 2 : 0)), r = Math.min(4, h);
      g += j === segs.length - 1 ? `<path d="M${x},${y0} V${y0-h+r} Q${x},${y0-h} ${x+r},${y0-h} H${x+bw-r} Q${x+bw},${y0-h} ${x+bw},${y0-h+r} V${y0} Z" fill="${s[2]}"/>` : `<rect x="${x}" y="${y0-h}" width="${bw}" height="${h}" fill="${s[2]}"/>`; acc += v; });
    const isC = cur && d.q.key === cur.key;
    g += `<text x="${cx}" y="${H-pb+15}" text-anchor="middle" style="${isC ? 'font-weight:700;fill:#1F2937' : ''}">${d.q.label}</text>${isC ? `<text x="${cx}" y="${H-pb+29}" text-anchor="middle" style="font-size:10px">bieżący</text>` : ''}<rect class="qhit" data-i="${i}" x="${cx - iw/qs.length/2}" y="${pt}" width="${iw/qs.length}" height="${ih}" fill="transparent" style="cursor:pointer"/>`; });
  setTimeout(() => document.querySelectorAll('.qhit').forEach(r => { const d = data[+r.dataset.i];
    r.onmousemove = e => showTip(e, `<b>${d.q.label} · ${qRange(d.q.fy, d.q.q)}</b>${ser.map(s => `<div class="r"><span>${s[1]} (${d[s[0]+'N']})</span><span>${fmt(d[s[0]])}</span></div>`).join('')}<div class="r" style="border-top:1px solid #E5E7EB;margin-top:3px;padding-top:3px"><span>Razem</span><span>${fmt(d.tot)}</span></div>`);
    r.onmouseleave = hideTip; r.onclick = () => { ST.g.q = String(d.q.key); save(); hideTip(); render(); }; }), 0);
  return `<div class="legend">${ser.map(s => `<span><i style="background:${s[2]}"></i>${s[1]}</span>`).join('')}</div><div style="overflow-x:auto"><svg width="${W}" height="${H}" role="img" aria-label="Wartość wg kwartału FY">${g}</svg></div>`;
}

/* ================= powłoka ================= */
function renderNav() {
  $('#navItems').innerHTML = NAV.map(([n, m]) => `<a class="nav ${m === ST.mod ? 'on' : ''} ${m ? '' : 'ext'}" ${m ? `href="#${m}"` : (CFG.powerAppsUrl ? `href="${CFG.powerAppsUrl}" target="_blank" rel="noopener"` : '')} title="${m ? n : n + ' — w aplikacji Power Apps'}"><div class="pill"></div>${svg(n, null, 1.9)}<span>${n === 'DEMO' ? 'KODY DEMO' : n}</span></a>`).join('');
}
function gFilters(mod) {
  const M = MODS[mod]; if (!M.g || ST.tab === 'opp' || ST.tab === 'lista' || ST.tab === 'karta') return '';
  const comps = [...new Set(DB.tecs.map(o => o.comp).concat(DB.sales.map(o => o.comp)))].sort((a, b) => a.localeCompare(b, 'pl'));
  const cq = fyQ(TODAY);
  return `<div class="filters">
    <select id="gOwner"><option value="">Wszyscy opiekunowie</option>${DB.owners.map(o => `<option ${o === ST.g.owner ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
    <input type="search" id="gComp" list="gCompL" placeholder="Firma…" value="${esc(ST.g.comp)}"><datalist id="gCompL">${comps.map(c => `<option value="${esc(c)}">`).join('')}</datalist>
    ${M.noQ ? '' : `<select id="gQ"><option value="">Wszystkie kwartały FY</option><option value="future" ${ST.g.q === 'future' ? 'selected' : ''}>Od bieżącego kwartału</option>${DB.quarters.map(q => `<option value="${q.key}" ${String(q.key) === ST.g.q ? 'selected' : ''}>${q.label}${cq && q.key === cq.key ? ' (bieżący)' : ''} · ${qRange(q.fy, q.q)}</option>`).join('')}</select>`}
    <div class="seg" id="gSeg">${[['all','Wszystkie'],['com','Komercyjne'],['ac','Academic']].map(([k, l]) => `<button data-v="${k}" class="${ST.g.seg === k ? 'on' : ''}">${l}</button>`).join('')}</div>
    <button class="btn gray" id="gReset">Wyczyść filtry</button>
    <span class="sub" style="margin-left:auto;font-size:11.5px;color:#6B7280">Dane: ${DB.loaded ? DB.loaded.toLocaleTimeString('pl-PL', { hour: '2-digit', minute: '2-digit' }) : ''}</span>
    <button class="btn" id="gReload">${svg('refresh')} Odśwież</button></div>`;
}
function bindG() {
  const o = $('#gOwner'); if (!o) return;
  o.onchange = () => { ST.g.owner = o.value; save(); render(); };
  $('#gComp').onchange = e => { ST.g.comp = e.target.value.trim(); save(); render(); };
  if ($('#gQ')) $('#gQ').onchange = e => { ST.g.q = e.target.value; save(); render(); };
  document.querySelectorAll('#gSeg button').forEach(b => b.onclick = () => { ST.g.seg = b.dataset.v; save(); render(); });
  $('#gReset').onclick = () => { ST.g = { owner: '', comp: '', q: '', seg: 'all' }; ST.sstage = ''; save(); render(); };
  $('#gReload').onclick = reload;
}
const gf = (arr, ignoreQ) => arr.filter(o => (!ST.g.owner || o.owner === ST.g.owner) && (!ST.g.comp || lc(o.comp).includes(lc(ST.g.comp)))
  && (ST.g.seg === 'all' || (ST.g.seg === 'ac' ? o.ac : !o.ac))
  && (ignoreQ || !ST.g.q || (ST.g.q === 'future' ? (o.fq && o.fq.key >= fyQ(TODAY).key) : (o.fq && String(o.fq.key) === ST.g.q))));
async function reload() { try { await loadAll(); loader(false); render(); toast('Dane odświeżone', 'ok'); } catch (e) { loader(false); toast('Błąd: ' + e.message, 'err'); } }

function render() {
  hideTip(); renderNav();
  const M = MODS[ST.mod];
  const counts = tabCounts();
  $('#hdr').innerHTML = `<div class="ic">${svg(M.icon, '#5B6CDB')}</div><div><h1>${M.name}</h1><div class="sub">${esc(ME.name)}</div></div>
    <div class="tabs">${M.tabs.map(([k, l, ic]) => `<button class="tab ${ST.tab === k ? 'on' : ''}" data-t="${k}">${svg(ic)}${l}${counts[k] != null ? `<span class="n ${counts[k + '!'] ? 'al' : ''}">${counts[k]}</span>` : ''}</button>`).join('')}</div>${gFilters(ST.mod)}`;
  document.querySelectorAll('.tab').forEach(b => b.onclick = () => go(ST.mod, b.dataset.t));
  bindG();
  const V = VIEWS[ST.tab]; $('#view').innerHTML = V ? V() : '';
  if (V && V.after) V.after();
  (AFTER[ST.tab] || (() => {}))();
  document.querySelectorAll('[data-gocomp]').forEach(a => a.onclick = e => { e.preventDefault(); ST.g.comp = a.dataset.gocomp; save(); go(a.dataset.mod || 'tecs', a.dataset.tab); });
}
function tabCounts() {
  const c = {};
  if (ST.mod === 'dashboard') { const t = todoList(); c.todo = t.length; c['todo!'] = t.some(n => n.fu < TODAY); const P = planData(); c.plan = P.total; c['plan!'] = P.pilne > 0; const Q = spData(); c.spotk = Q.bez.length; c['spotk!'] = Q.bez.some(x => x.tecs); const PD = pdData().D.filter(d => d.st !== 'done'); c.pdemo = PD.length; c['pdemo!'] = PD.some(d => d.st === 'end7'); }
  if (ST.mod === 'tecs') { const L = gf(DB.tecs).filter(o => !['demo','tp'].includes(o.grp)); c.otwarte = L.filter(o => o.grp === 'open').length; c['bez-oferty'] = L.filter(o => o.grp === 'open' && !o.nOffers).length; c['bez-oferty!'] = 1;
    c['bez-notatek'] = L.filter(o => o.grp === 'open' && !o.nNotes && o.days != null && o.days <= 90).length; c['bez-notatek!'] = 1; c.ceny = L.reduce((a, o) => a + o.priceIssues.filter(p => p.diff != null).length, 0); c['ceny!'] = 1; c.tp = gf(DB.tecs).filter(o => o.grp === 'tp').length; }
  if (ST.mod === 'oppsy') { const S = gf(DB.sales); c['s-otwarte'] = S.filter(o => o.grp === 'open').length; c['s-alerty'] = S.filter(o => o.grp === 'open' && o.flags.some(f => f[1] === 'c-red')).length; c['s-alerty!'] = 1; }
  if (ST.mod === 'firmy') { c.lista = DB.comp.filter(x => !/^mesco\b/i.test(x.name)).length; c.klienci = clients().filter(x => x.alert).length; c['klienci!'] = 1; }
  if (ST.mod === 'marketing') { const P = mktPeople(); c['m-osoby'] = P.length; c['m-web'] = DB.webinars.filter(w => DB.mkt.some(m => m.web === w)).length; }
  if (ST.mod === 'demo') { c['demo-akt'] = demos().filter(d => d.active).length; c['demo-all'] = demos().length; }
  return c;
}

/* ================= DASHBOARD (jak w Power Apps) ================= */
const VIEWS = {}, AFTER = {};
const todoList = () => { const lim = ST.todo.plus7 ? addDays(TODAY, 7) : TODAY; return DB.notes.filter(n => !n.fuDone && n.fu && n.fu <= lim && n.creator === ME.name).sort((a, b) => ST.todo.desc ? b.fu - a.fu : a.fu - b.fu); };
VIEWS.todo = () => {
  const L = todoList(), zal = L.filter(n => n.fu < TODAY).length, dzis = L.filter(n => +n.fu === +TODAY).length;
  const card = n => { const dd = Math.round((TODAY - n.fu) / 864e5);
    const fuChip = dd > 0 ? `<span class="chip c-red">zaległy ${dd} dni</span>` : dd === 0 ? `<span class="chip c-amb">follow-up dziś</span>` : `<span class="chip c-blue">za ${-dd} dni</span>`;
    return `<div class="fu"><div class="top"><span class="firma lnk" title="Karta firmy">${compLink(n.firma, n.guid)}</span>${fuChip}<button class="btn ok" data-done="${n.id}" title="Oznacz follow-up jako zrobiony">✓ Zrobione</button></div>
      <div><span class="chip c-br">${esc(n.rodzaj || 'notatka')}</span> <span style="font-size:12px;color:#374151">dla: ${esc(n.osoba || '—')}</span></div>
      <div class="txt" title="${esc(n.text)}">${esc(n.text || '—')}</div>
      <div class="bot"><span class="info">Wpis z ${dpl(n.data)} · follow-up ${dpl(n.fu)} · połączeń: ${n.calls}</span>
      ${ME.staff ? `<button class="btn" data-note="${n.id}">${svg('note')} Dodaj notatkę</button>${n.tel ? `<a class="btn" href="tel:${esc(n.tel.replace(/\s/g, ''))}" data-call="${n.id}">${svg('phone')} Zadzwoń</a><a class="btn pri" href="tel:${esc(n.tel.replace(/\s/g, ''))}" data-calln="${n.id}">${svg('phone')} Zadzwoń + notatka</a>` : ''}` : ''}</div></div>`; };
  return `<div class="card panel">${ptitle('clock', '#D97706', '#FEF3E2', 'Twoje follow-upy', `${L.length} do zrobienia`, `<span class="chip c-red">Zaległe: ${zal}</span><span class="chip c-amb">Na dziś: ${dzis}</span>
    <div class="seg" id="tdSeg"><button class="${!ST.todo.plus7 ? 'on' : ''}" data-v="0">Do dziś</button><button class="${ST.todo.plus7 ? 'on' : ''}" data-v="1">+ najbliższe 7 dni</button></div>
    <button class="btn" id="tdSort">${svg('sort')} ${ST.todo.desc ? 'Najnowsze najpierw' : 'Najstarsze najpierw'}</button>`)}
    ${L.length ? `<div class="fu-grid">${L.map(card).join('')}</div>` : `<div class="empty">Brak zaległych follow-upów – wszystko zrobione 🎉</div>`}</div>
  ${todoExtra()}`;
};
/* --- To-Do: TECS ≤90 dni, szanse bez ruchu >90 dni, uśpieni klienci --- */
function todoX() {
  const who = ME.name, od = addDays(TODAY, -365), mineO = o => o.owner === who;
  const tecs = DB.tecs.filter(o => o.grp === 'open' && mineO(o) && o.end && o.days <= 90).sort((a, b) => a.days - b.days);
  const openS = DB.sales.filter(o => o.grp === 'open' && mineO(o));
  openS.forEach(o => { const d = [o.lastNote, DB.lastByComp[o.compGuid]].filter(Boolean).sort((a, b) => b - a)[0] || o.openD; o.mv = d ? Math.round((TODAY - d) / 864e5) : null; });
  const idle = openS.filter(o => o.mv != null && o.mv > 90);
  const meets = (c) => { const seen = new Set(); return (DB.cNotes[c.guid] || []).concat(DB.cNotes['n:' + lc(c.name)] || []).filter(n => !seen.has(n.id) && seen.add(n.id) && n.data && n.data >= od && isMeet(n)); };
  const offers = g => DB.sales.filter(o => o.compGuid === g && o.nOffers && ((o.openD && o.openD >= od) || o.grp === 'open'));
  const act = c => { const s = DB.sup[c.guid] || {}, z = DB.szk[c.guid] || {}, m = meets(c);
    return { sup: s.n365 || 0, supLast: s.last, szk: z.n || 0, szkLast: z.last, of: offers(c.guid).length, meet: m.length, meetLast: m.map(n => n.data).sort((a, b) => b - a)[0] || null, pre: s.pre365 || 0, preLast: s.preLast,
      opps: DB.sales.filter(o => o.compGuid === c.guid && o.grp === 'open') }; };
  const activeT = g => DB.tecs.filter(o => o.compGuid === g && o.grp !== 'demo' && o.stage !== 'Rezygnacja z TECS' && o.start && o.end && o.start <= TODAY && o.end >= TODAY);
  const myComp = DB.comp.filter(c => c.guid && !/^mesco\b/i.test(c.name) && (c.opiekun === who || DB.tecs.some(o => o.compGuid === c.guid && o.owner === who && o.end && o.end >= TODAY)));
  const withT = [], noT = [];
  myComp.forEach(c => { const T = activeT(c.guid); const a = act(c);
    if (T.length) { a.T = T; a.val = sum(T, o => o.value); a.end = new Date(Math.min(...T.map(o => +o.end))); a.miss = ['sup', 'szk', 'of', 'meet'].filter(k => !a[k]).length; withT.push({ c, a }); }
    else if (c.status1 === 'Klient') { a.miss = (a.opps.length ? 0 : 1) + (a.meet ? 0 : 1) + (a.pre ? 0 : 1); noT.push({ c, a }); } });
  return { who, tecs, idle, openN: openS.length, withT, noT };
}
const lastD = (n, d) => n ? `<b>${n}</b><div style="font-size:11px;color:#9CA3AF">${d ? dpl(d) : ''}</div>` : '<span class="chip c-red">brak</span>';
function todoExtra() {
  const X = todoX(), S = ST.todo, tryb = S.tryb || 'all';
  const lastC = d => d ? `${dpl(d)} <span style="color:#9CA3AF">(${Math.round((TODAY - d) / 864e5)} dni temu)</span>` : '<span class="chip c-amb">brak</span>';
  const tcC = [{ h: 'TECS', key: 'comp', f: o => `${compLink(o.comp, o.compGuid)}<div style="font-size:11px;color:#9CA3AF">${tecsLink(o)} ${esc(o.name)}</div>` }, { h: 'Etap', key: 'stage', f: o => stageChip(o.stage) },
    { h: 'Koniec TECS', key: 'days', f: o => dueCell(o.end, o.days, o.days >= 0 && o.days <= 7) }, { h: 'Wartość', key: 'value', num: 1, f: o => eur(o.value) }, { h: 'Oferty', key: 'nOffers', num: 1 },
    { h: 'Ostatni kontakt', v: o => o.lastNote, f: o => lastC(o.lastNote) }, { h: 'Co zrobić', v: o => o.flags.length, f: o => chips(o.flags) || '<span style="color:#9CA3AF">wyślij / domknij odnowienie</span>' }, { h: '', f: o => actBtns('tecs', o.id) }];
  const idC = [{ h: 'Szansa', key: 'name', f: o => `${oppLink(o)}<div style="font-size:11px;color:#9CA3AF">${esc(o.comp)}</div>` }, { h: 'Etap', v: o => STAGES.indexOf(o.stage), f: o => `<span class="chip c-br">${esc(o.stage || '—')}</span>` },
    { h: 'Wartość', key: 'eur', num: 1, f: o => eur(o.eur) }, { h: 'Bez ruchu', key: 'mv', num: 1, f: o => `<span class="chip c-red">${o.mv} dni</span>` }, { h: 'Zamknięcie', key: 'days', f: o => o.close ? dueCell(o.close, o.days, false) : '<span class="chip c-amb">brak daty</span>' },
    { h: 'TechPool', v: o => tpChip(o, true), f: o => tpChip(o) }, { h: '', f: o => actBtns('opp', o.id) }];
  const wT = tryb === 'all' ? X.withT.filter(x => x.a.miss === 4) : X.withT.filter(x => x.a.miss > 0);
  const nT = tryb === 'all' ? X.noT.filter(x => x.a.miss === 3) : X.noT.filter(x => x.a.miss > 0);
  const firmaC = { h: 'Klient', v: x => x.c.name, f: x => `${compLink(x.c.name, x.c.guid)}${x.c.ac ? ' <span class="chip c-mut">Academic</span>' : ''}` };
  const wC = [firmaC, { h: 'TECS', v: x => x.a.val, num: 1, f: x => `${vK(x.a.val)}<div style="font-size:11px;color:#9CA3AF">koniec ${dpl(x.a.end)}</div>` },
    { h: 'Support', v: x => x.a.sup, num: 1, f: x => lastD(x.a.sup, x.a.supLast) }, { h: 'Szkolenia', v: x => x.a.szk, num: 1, f: x => lastD(x.a.szk, x.a.szkLast) },
    { h: 'Oferty (szanse)', v: x => x.a.of, num: 1, f: x => x.a.of ? `<b>${x.a.of}</b>` : '<span class="chip c-red">brak</span>' }, { h: 'Spotkania', v: x => x.a.meet, num: 1, f: x => lastD(x.a.meet, x.a.meetLast) },
    { h: 'Braki', v: x => x.a.miss, num: 1, f: x => `<span class="chip ${x.a.miss >= 3 ? 'c-red' : 'c-amb'}">${x.a.miss} z 4</span>` }, { h: '', f: x => ME.staff ? `<button class="btn" data-tdc="${x.c.id}" title="Dodaj notatkę">${svg('note')}</button>` : '' }];
  const nC = [firmaC, { h: 'Otwarte szanse', v: x => x.a.opps.length, num: 1, f: x => x.a.opps.length ? `<b>${x.a.opps.length}</b> · ${vK(sum(x.a.opps, o => o.eur))}` : '<span class="chip c-red">brak</span>' },
    { h: 'Spotkania', v: x => x.a.meet, num: 1, f: x => lastD(x.a.meet, x.a.meetLast) }, { h: 'PreSales (Support)', v: x => x.a.pre, num: 1, f: x => lastD(x.a.pre, x.a.preLast) },
    { h: 'Support', v: x => x.a.sup, num: 1, f: x => x.a.sup ? x.a.sup : '<span style="color:#9CA3AF">0</span>' },
    { h: 'Ostatni kontakt', v: x => DB.lastByComp[x.c.guid] || DB.lastByComp['n:' + lc(x.c.name)] || null, f: x => lastC(DB.lastByComp[x.c.guid] || DB.lastByComp['n:' + lc(x.c.name)] || null) },
    { h: 'Braki', v: x => x.a.miss, num: 1, f: x => `<span class="chip ${x.a.miss >= 3 ? 'c-red' : 'c-amb'}">${x.a.miss} z 3</span>` }, { h: '', f: x => ME.staff ? `<button class="btn" data-tdc="${x.c.id}" title="Dodaj notatkę">${svg('note')}</button>` : '' }];
  const sec = (icon, c, bg, t, sub, body, right = '') => `<div class="card panel">${ptitle(icon, c, bg, t, sub, right)}${body}</div>`;
  const seg = `<div class="seg" id="tdTryb"><button data-v="all" class="${tryb === 'all' ? 'on' : ''}">Brak wszystkiego</button><button data-v="any" class="${tryb === 'any' ? 'on' : ''}">Brak czegokolwiek</button></div>`;
  return `${sec('TECSY', '#0D9488', '#E0F5F3', 'TECSy kończące się w ciągu 90 dni', `${X.tecs.length} pozycji · ${eur(sum(X.tecs, o => o.value))} · ${X.tecs.filter(o => o.days < 0).length} po terminie (jak w Planie na tydzień)`, table('td2', tcC, X.tecs, { k: 2, asc: true }, { empty: 'Brak TECS kończących się w ciągu 90 dni' }))}
  ${sec('OPPSY', '#DC2626', '#FEE2E2', 'Szanse bez ruchu ponad 90 dni', `${X.idle.length} z ${X.openN} otwartych · ${eur(sum(X.idle, o => o.eur))} · ruch = notatka do szansy lub firmy (gdy brak — data otwarcia)`, table('td3', idC, X.idle, { k: 3, asc: false }, { empty: 'Każda szansa miała ruch w ostatnich 90 dniach' }))}
  ${sec('users', '#7C3AED', '#F1EAFE', 'Klienci z TECS bez aktywności (12 mies.)', `${wT.length} z ${X.withT.length} klientów z aktywnym TECS · sprawdzane: support, szkolenia, oferty w szansach, spotkania online / F2F`, table('td4', wC, wT, { k: 1, asc: false }, { empty: 'Każdy klient z TECS ma aktywność w tym okresie' }), seg)}
  ${sec('FIRMY', '#D97706', '#FEF3E2', 'Klienci bez TECS bez aktywności (12 mies.)', `${nT.length} z ${X.noT.length} klientów (Status: Klient) bez aktywnego TECS · sprawdzane: otwarte szanse, spotkania online / F2F, PreSales w Support (pole „Dla sprzedaży”)`, table('td5', nC, nT, { k: 5, asc: true }, { empty: 'Brak klientów bez TECS w tym zestawieniu' }))}`;
}
AFTER.todo = () => {
  document.querySelectorAll('#tdTryb button').forEach(b => b.onclick = () => { ST.todo.tryb = b.dataset.v; render(); });
  document.querySelectorAll('[data-pnote]').forEach(b => b.onclick = () => { const [k, id] = b.dataset.pnote.split('|');
    if (k === 'opp') { const x = DB.sales.find(o => o.id === +id); noteModal(oppNoteSrc(x)); }
    else { const o = DB.tecs.find(t => t.id === +id); noteModal({ firma: o.comp, guid: o.compGuid, osoba: '', tel: '', contact: '', etap: o.stage, etapP: '', opps: o.guid, oppName: o.name || 'TECS', raw: { IdentyfikatorCompanies: o.raw.IdentyfikatorCompanies || '', Opps_ID: o.raw.TECSGUID || '' } }); } });
  document.querySelectorAll('[data-tdc]').forEach(b => b.onclick = () => { const c = DB.comp.find(x => x.id === +b.dataset.tdc);
    noteModal({ firma: c.name, guid: c.guid, osoba: '', tel: '', contact: '', etap: '', etapP: '', opps: '', oppName: '', raw: { IdentyfikatorCompanies: c.guidRaw || '', Opps_ID: '' } }); });
  document.querySelectorAll('#tdSeg button').forEach(b => b.onclick = () => { ST.todo.plus7 = b.dataset.v === '1'; render(); });
  $('#tdSort').onclick = () => { ST.todo.desc = !ST.todo.desc; render(); };
  document.querySelectorAll('[data-done]').forEach(b => b.onclick = async () => { const n = DB.notes.find(x => x.id === +b.dataset.done); b.disabled = true;
    try { await patchItem('Notes', n.id, { FollowUpStatus: true }); n.fuDone = true; toast('Follow-up oznaczony jako zrobiony', 'ok'); render(); } catch (e) { b.disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); } });
  document.querySelectorAll('[data-note]').forEach(b => b.onclick = () => noteModal(DB.notes.find(x => x.id === +b.dataset.note)));
  const call = async (id) => { const n = DB.notes.find(x => x.id === id); const v = Math.min(n.calls + 1, 100); try { await patchItem('Notes', n.id, { LiczbaPolaczen: String(v) }); n.calls = v; } catch (e) { toast('Nie zapisano licznika połączeń', 'err'); } return n; };
  document.querySelectorAll('[data-call]').forEach(a => a.addEventListener('click', () => call(+a.dataset.call).then(() => render())));
  document.querySelectorAll('[data-calln]').forEach(a => a.addEventListener('click', () => call(+a.dataset.calln).then(n => noteModal(n))));
};

/* --- Plan na tydzień: zadania wyliczone z danych --- */
const weekEnd = () => addDays(TODAY, (7 - TODAY.getDay()) % 7); // najbliższa niedziela
function planData(whoOverride) {
  const P = ST.plan, who = whoOverride !== undefined ? whoOverride : (P.who === 'me' ? ME.name : P.who);
  const mine = o => !who || o.owner === who;
  const opps = DB.sales.filter(o => o.grp === 'open' && mine(o) && o.close && o.days <= 30).sort((a, b) => a.days - b.days);
  const tecs = DB.tecs.filter(o => o.grp === 'open' && mine(o) && o.end && o.days <= 90).sort((a, b) => a.days - b.days);
  const fu = DB.notes.filter(n => !n.fuDone && n.fu && n.fu < TODAY && (!who || n.creator === who)).sort((a, b) => a.fu - b.fu);
  // „bez odpowiedzi”: oferta wysłana, a od ostatniego kontaktu (notatki lub daty oferty) minęło ≥ N dni
  const since = (last, sent) => { const d = [last, sent].filter(Boolean).sort((a, b) => b - a)[0]; return d ? Math.round((TODAY - d) / 864e5) : null; };
  const offS = DB.sales.filter(o => o.grp === 'open' && mine(o) && (o.raw.OFP || (['Oferta','Rewizja oferty','Decyzja'].includes(o.stage) && o.nOffers)))
    .map(o => ({ kind: 'opp', o, sent: toD(o.raw.OFDate), cisza: since(o.lastNote, toD(o.raw.OFDate)) }));
  const offT = DB.tecs.filter(o => o.stage === 'Oferta wysłana' && mine(o) && !(o.days != null && o.days < -60))
    .map(o => ({ kind: 'tecs', o, sent: null, cisza: since(o.lastNote, null) }));
  const offers = offS.concat(offT).filter(x => x.cisza == null || x.cisza >= P.ciche).sort((a, b) => (b.cisza ?? 9999) - (a.cisza ?? 9999));
  const we = weekEnd(), inWeek = d => d && d >= TODAY && d <= we;
  const pilne = opps.filter(o => o.days < 0).length + tecs.filter(o => o.days < 0).length + fu.length;
  // „Do zrobienia” — szybkie listy
  const openS = DB.sales.filter(o => o.grp === 'open' && mine(o));
  openS.forEach(o => { const d = [o.lastNote, DB.lastByComp[o.compGuid]].filter(Boolean).sort((a, b) => b - a)[0] || o.openD; o.mv = d ? Math.round((TODAY - d) / 864e5) : null; });
  const stale = openS.filter(o => o.mv != null && o.mv > 30);
  const overdue = openS.filter(o => o.close && o.days < 0);
  const kl = DB.comp.filter(c => c.status1 === 'Klient' && (!who || c.opiekun === who)).map(c => { const d = [DB.lastByComp[c.guid], DB.lastByComp['n:' + lc(c.name)]].filter(Boolean).sort((a, b) => b - a)[0] || null;
    return { c, last: d, ago: d ? Math.round((TODAY - d) / 864e5) : null }; });
  const zan = kl.filter(x => x.ago == null || x.ago > 90);
  const leadsOpen = DB.leads.filter(l => ['Nowy','Otwarty'].includes(l.status) && (!who || l.owner === who));
  const leadsCold = leadsOpen.filter(l => l.idle == null || l.idle > 14);
  const tecsFu = DB.tecs.filter(o => o.follow && o.follow < TODAY && !['Zamówione','Wystawiona faktura','Rezygnacja z TECS'].includes(o.stage) && mine(o));
  return { who, opps, tecs, fu, offers, we, inWeek, pilne, total: opps.length + tecs.length + fu.length + offers.length,
    openS, stale, overdue, kl, zan, leadsOpen, leadsCold, tecsFu, tpl: tpData(who) };
}
const dueCell = (d, days, inWeek) => !d ? '<span class="chip c-amb">brak daty</span>' : `<span style="white-space:nowrap">${dpl(d)}</span> ${days < 0 ? `<span class="chip c-red">${-days} dni po</span>` : days === 0 ? '<span class="chip c-red">dziś</span>' : inWeek ? `<span class="chip c-amb">ten tydzień</span>` : `<span class="chip c-mut">za ${days} dni</span>`}`;
// czy firma szansy ma TechPool i czy oferta szansy zawiera produkty z TP
const tpChip = (o, raw) => { const t = tpOf(o.compGuid); if (!t.T.length) return raw ? 0 : '<span style="color:#9CA3AF">—</span>'; const m = oppProds(o).filter(p => t.prods[normP(p)]);
  return raw ? (m.length ? 2 : 1) : m.length ? `<span class="chip c-ok" title="Produkty z TP w ofercie: ${esc(m.join(', '))}">TP ✓ ${m.length} w ofercie</span>` : `<span class="chip c-vio" title="Produkty w TP: ${esc(Object.values(t.prods).map(p => p.name).join(', '))}">TP · brak w ofercie</span>`; };
const actBtns = (kind, id) => ME.staff ? `<button class="btn" data-pnote="${kind}|${id}" title="Dodaj notatkę">${svg('note')}</button>` : '';
VIEWS.plan = () => {
  const P = planData(), S = ST.plan;
  const lastC = d => d ? `${dpl(d)} <span style="color:#9CA3AF">(${Math.round((TODAY - d) / 864e5)} dni temu)</span>` : '<span class="chip c-amb">brak</span>';
  const opC = [{ h: 'Szansa', key: 'name', f: o => `${oppLink(o)}<div style="font-size:11px;color:#9CA3AF">${esc(o.comp)}</div>` }, { h: 'Etap', v: o => STAGES.indexOf(o.stage), f: o => `<span class="chip c-br">${esc(o.stage || '—')}</span>` },
    { h: 'Zamknięcie', key: 'days', f: o => dueCell(o.close, o.days, P.inWeek(o.close)) }, { h: 'Wartość', key: 'eur', num: 1, f: o => eur(o.eur) }, { h: 'MEDDIC', key: 'meddic', num: 1, f: medChip }, { h: 'TechPool', v: o => tpChip(o, true), f: o => tpChip(o) },
    { h: 'Ostatni kontakt', v: o => o.lastNote, f: o => lastC(o.lastNote) }, { h: 'Co zrobić', v: o => o.flags.length, f: o => chips(o.flags) || (o.days < 0 ? '' : '<span style="color:#9CA3AF">potwierdź termin / decyzję</span>') }, { h: '', f: o => actBtns('opp', o.id) }];
  if (!P.who) opC.splice(2, 0, { h: 'Opiekun', key: 'owner' });
  const tcC = [{ h: 'TECS', key: 'comp', f: o => `${compLink(o.comp, o.compGuid)}<div style="font-size:11px;color:#9CA3AF">${tecsLink(o)} ${esc(o.name)}</div>` }, { h: 'Etap', key: 'stage', f: o => stageChip(o.stage) },
    { h: 'Koniec TECS', key: 'days', f: o => dueCell(o.end, o.days, P.inWeek(o.end)) }, { h: 'Wartość', key: 'value', num: 1, f: o => eur(o.value) }, { h: 'Oferty', key: 'nOffers', num: 1 },
    { h: 'Ostatni kontakt', v: o => o.lastNote, f: o => lastC(o.lastNote) }, { h: 'Co zrobić', v: o => o.flags.length, f: o => chips(o.flags) || '<span style="color:#9CA3AF">wyślij / domknij odnowienie</span>' }, { h: '', f: o => actBtns('tecs', o.id) }];
  if (!P.who) tcC.splice(2, 0, { h: 'Opiekun', key: 'owner' });
  const fuC = [{ h: 'Follow-up', key: 'fu', f: n => `${dpl(n.fu)} <span class="chip c-red">${Math.round((TODAY - n.fu) / 864e5)} dni po</span>` }, { h: 'Firma', key: 'firma', f: n => compLink(n.firma, n.guid) }, { h: 'Osoba', key: 'osoba' },
    { h: 'Rodzaj', key: 'rodzaj', f: n => `<span class="chip c-br">${esc(n.rodzaj || '—')}</span>` }, { h: 'Notatka', key: 'text', f: n => `<span title="${esc(n.text)}" style="color:#6B7280">${esc(String(n.text).replace(/\n/g, ' ').slice(0, 110))}</span>` },
    { h: '', f: n => ME.staff ? `<span style="white-space:nowrap"><button class="btn ok" data-pdone="${n.id}" title="Oznacz jako zrobiony">✓</button> <button class="btn" data-pfu="${n.id}" title="Notatka + kolejny follow-up">${svg('note')}</button></span>` : '' }];
  if (!P.who) fuC.splice(1, 0, { h: 'Kto', key: 'creator' });
  const ofC = [{ h: 'Co', v: x => x.kind, f: x => x.kind === 'opp' ? '<span class="chip c-br">Szansa</span>' : '<span class="chip c-vio">TECS</span>' },
    { h: 'Szansa / firma', v: x => x.o.comp, f: x => x.kind === 'opp' ? `${oppLink(x.o)}<div style="font-size:11px;color:#9CA3AF">${esc(x.o.comp)}</div>` : `${compLink(x.o.comp, x.o.compGuid)}<div style="font-size:11px;color:#9CA3AF">${tecsLink(x.o)} ${esc(x.o.name)}</div>` },
    { h: 'Etap', v: x => x.o.stage, f: x => stageChip(x.o.stage) }, { h: 'Wartość', v: x => x.o.value, num: 1, f: x => eur(x.o.value) }, { h: 'Oferta wysłana', v: x => x.sent, f: x => x.sent ? dpl(x.sent) : '<span style="color:#9CA3AF">—</span>' },
    { h: 'Ostatni kontakt', v: x => x.o.lastNote, f: x => lastC(x.o.lastNote) }, { h: 'Cisza', v: x => x.cisza ?? 9999, num: 1, f: x => x.cisza == null ? '<span class="chip c-red">brak kontaktu</span>' : `<span class="chip ${x.cisza >= 30 ? 'c-red' : 'c-amb'}">${x.cisza} dni</span>` }, { h: '', f: x => actBtns(x.kind, x.o.id) }];
  if (!P.who) ofC.splice(2, 0, { h: 'Opiekun', v: x => x.o.owner, f: x => esc(x.o.owner) });
  const sec = (icon, c, bg, t, sub, body) => `<div class="card panel">${ptitle(icon, c, bg, t, sub)}${body}</div>`;
  const owners = DB.owners;
  return `<div class="card panel">${ptitle('KALENDARZ', '#5B6CDB', '#EEF0FC', 'Plan na tydzień', `${dpl(TODAY)} – ${dpl(P.we)} · zadania wyliczone automatycznie z szans, TECS i notatek`,
    `<select id="plWho"><option value="me" ${S.who === 'me' ? 'selected' : ''}>Moje (${esc(ME.name)})</option><option value="" ${S.who === '' ? 'selected' : ''}>Cały zespół</option>${owners.filter(o => o !== ME.name).map(o => `<option ${S.who === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`)}
    <div class="kpis">${kpi('Oppsy do zamknięcia ≤30 dni', P.opps.length, `${eur(sum(P.opps, o => o.eur))} · ${P.opps.filter(o => o.days < 0).length} po terminie`, 'OPPSY', '#5B6CDB', '#EEF0FC')}
      ${kpi('TECSy do zrobienia (≤3 mies.)', P.tecs.length, `${eur(sum(P.tecs, o => o.value))} · ${P.tecs.filter(o => o.days < 0).length} po terminie`, 'TECSY', '#0D9488', '#E0F5F3')}
      ${kpi('Zaległe follow-upy', P.fu.length, P.fu.length ? 'najstarszy z ' + dpl(P.fu[0].fu) : 'wszystko zrobione', 'clock', '#DC2626', '#FEE2E2')}
      ${kpi('Oferty bez odpowiedzi', P.offers.length, `cisza ≥ ${S.ciche} dni`, 'box', '#D97706', '#FEF3E2')}</div></div>
  ${doZrobienia(P)}
  ${aktywnoscSection(P.who)}
  ${wynikiKwartalneSection(P.who)}
  ${tpSection(P)}
  ${supSection(P)}
  ${sec('OPPSY', '#5B6CDB', '#EEF0FC', 'Szanse sprzedaży — zamknięcie w ciągu 30 dni', 'Status1 = Aktywny, Spodziewane zamknięcie ≤ dziś + 30 dni (także te po terminie)', table('pl1', opC, P.opps, { k: P.who ? 2 : 3, asc: true }, { empty: 'Brak szans z zamknięciem w najbliższych 30 dniach' }))}
  ${sec('TECSY', '#0D9488', '#E0F5F3', 'TECSy do zrobienia — koniec w ciągu 3 miesięcy', 'Etap: Przygotowanie oferty / Oferta wysłana, Koniec TECS ≤ dziś + 90 dni', table('pl2', tcC, P.tecs, { k: P.who ? 2 : 3, asc: true }, { empty: 'Brak TECS do odnowienia w najbliższych 3 miesiącach' }))}
  ${sec('clock', '#DC2626', '#FEE2E2', 'Zaległe follow-upy', 'Follow-up przed dzisiejszą datą, nieoznaczony jako zrobiony', table('pl3', fuC, P.fu, { k: 0, asc: true }, { empty: 'Brak zaległych follow-upów 🎉' }))}
  ${sec('box', '#D97706', '#FEF3E2', 'Wysłane oferty bez odpowiedzi', `Szanse z „oferta wysłana” (OFP) lub na etapie Oferta/Rewizja/Decyzja z ofertą + TECS „Oferta wysłana”, bez notatki od ≥ <select id="plCisza" style="height:24px;font-size:11.5px">${[7, 14, 21, 30].map(d => `<option ${S.ciche === d ? 'selected' : ''}>${d}</option>`).join('')}</select> dni`, table('pl4', ofC, P.offers, { k: P.who ? 6 : 7, asc: false }, { empty: 'Brak ofert czekających na odpowiedź' }))}`;
};
/* --- „Do zrobienia”: jedna lista zadań z priorytetem i stanem (Zrobione / Za tydzień / Nie dotyczy) --- */
const vK = v => v ? fmtK(v) + ' €' : '<span style="color:#9CA3AF">–</span>';
const vb = v => Math.min(25, (v || 0) / 20000); // dodatek do priorytetu za wartość (EUR), maks. 25 pkt
function buildTasks(P) {
  const T = [];
  const add = (id, pri, color, kind, nameHtml, descHtml, action) => T.push({ id, pri, color, kind, nameHtml, descHtml, action });
  P.tpl.filter(x => x.days != null && x.days >= 0 && x.days <= 90 && !x.opps.length).forEach(x => add(`tp-${x.g}`,
    (x.days <= 30 ? 85 : 60) + vb(x.tpVal), 'c-red', 'TechPool', `${compLink(x.comp, x.g)} <span class="chip c-vio">TP</span>`,
    `TechPool kończy się ${dpl(x.end)} (za ${x.days} dni), brak otwartej szansy`,
    'Sprawdź zużycie licencji z puli, umów przegląd i otwórz szansę NB przed końcem puli.'));
  P.tecs.forEach(o => add(`renew-${o.id}`, (o.days <= 14 ? 80 : 55) + vb(o.value), 'c-blue', 'Odnowienie TECS',
    `${compLink(o.comp, o.compGuid)} <span style="font-size:11px;color:#9CA3AF">${tecsLink(o)}</span>`,
    `${o.days >= 0 ? `TECS kończy się ${dpl(o.end)} (za ${o.days} dni)` : `TECS miał zakończyć się ${dpl(o.end)} (${-o.days} dni temu)`}, etap: ${esc(o.stage)}`,
    o.stage === 'Przygotowanie oferty' ? 'Wyślij ofertę odnowienia i zaktualizuj etap w CRM.' : 'Dopytaj o decyzję i zamówienie; zaktualizuj etap w CRM.'));
  P.leadsCold.forEach(l => { const junk = /śmieć|stracon|konkurenc/i.test(l.efekt || '');
    add(`lead-${l.id}`, (junk ? 30 : 70) + Math.min(15, (l.idle || 0) / 4) + vb(l.wart), junk ? 'c-mut' : 'c-amb', 'Lead',
      `<a class="lnk" href="${SPU}Leady/DispForm.aspx?ID=${l.id}" target="_blank" rel="noopener">${esc(l.firma || '(bez firmy)')}</a>`,
      `Lead (${esc(l.zrodlo || l.jak || '—')}) bez reakcji od ${l.idle ?? '?'} dni, status: ${esc(l.status)}`,
      junk ? `Lead oznaczony jako „${esc(l.efekt)}” – zamknij go w CRM.` : 'Skontaktuj się i wpisz follow-up albo zamknij lead.'); });
  P.tecsFu.forEach(o => add(`tecsfu-${o.id}`, 65 + vb(o.value), 'c-amb', 'Follow-up TECS',
    `${compLink(o.comp, o.compGuid)} <span style="font-size:11px;color:#9CA3AF">${tecsLink(o)}</span>`,
    `Follow-up TECS z ${dpl(o.follow)} zaległy, etap: ${esc(o.stage)}`, 'Zadzwoń lub napisz i ustaw nową datę follow-upu.'));
  const overdueComp = new Set(P.overdue.map(o => o.compGuid));
  P.overdue.forEach(o => add(`overdue-${o.id}`, 50 + vb(o.eur), 'c-red', 'Szansa po terminie',
    `${oppLink(o)}<div style="font-size:11px;color:#9CA3AF">${esc(o.comp)}</div>`,
    `Data zamknięcia minęła ${dpl(o.close)}, etap: ${esc(o.stage)}`, 'Zamknij szansę albo przesuń datę zamknięcia na realną.'));
  P.stale.filter(o => !overdueComp.has(o.compGuid)).forEach(o => add(`stale-${o.id}`, 40 + Math.min(10, (o.mv || 0) / 10) + vb(o.eur), 'c-amb', 'Szansa bez ruchu',
    `${oppLink(o)}<div style="font-size:11px;color:#9CA3AF">${esc(o.comp)}</div>`,
    `Szansa bez ruchu od ${o.mv} dni, etap: ${esc(o.stage)}`, 'Ustal następny krok z klientem i dodaj notatkę.'));
  P.zan.slice().sort((a, b) => (b.ago ?? 1e9) - (a.ago ?? 1e9)).slice(0, 5).forEach(x => add(`negl-${x.c.guid}`,
    25 + (x.ago == null ? 5 : Math.min(10, x.ago / 60)), 'c-mut', 'Klient bez kontaktu', compLink(x.c.name, x.c.guid),
    x.ago == null ? 'Klient bez żadnej notatki w CRM' : `Klient bez kontaktu od ${x.ago} dni`, 'Krótki telefon lub mail: co słychać, jakie plany, licencje.'));
  if (P.fu.length) add('fu', 35 + Math.min(20, P.fu.length), 'c-red', 'Follow-upy', `<a class="lnk" href="#dashboard/todo">Zaległe follow-upy</a>`,
    `${P.fu.length} zaległych follow-upów w notatkach`, 'Przejrzyj notatki z datą follow-up w przeszłości: odhacz zrobione albo zaplanuj kontakt.');
  return T;
}
// widoczność zadania wg zapisanego stanu (done/later/nd) — patrz stan-zadan-sharepoint.md
function taskVisibility(id, items = DB.panelState.items) {
  const s = items[id];
  if (!s) return { show: true };
  if (s.st === 'nd') return { show: false };
  if (s.st === 'later') return { show: !(s.until && TODAY <= toD(s.until + 'T12:00')) };
  if (s.st === 'done') { const days = Math.round((TODAY - new Date(s.at)) / 864e5);
    return days >= 3 ? { show: true, warn: `Oznaczone jako zrobione ${dpl(new Date(s.at))}, ale CRM nadal to pokazuje – zaktualizuj wpis.` } : { show: false }; }
  return { show: true };
}
function setTaskState(id, st) { DB.panelState.items[id] = { st, at: new Date().toISOString(), ...(st === 'later' ? { until: ds(addDays(TODAY, 7)) } : {}) }; schedulePanelSave(); }
function schedulePanelSave() { clearTimeout(window.__panelSaveT); window.__panelSaveT = setTimeout(savePanelState, 500); }
async function savePanelState() {
  const cutoff = addDays(TODAY, -120);
  Object.keys(DB.panelState.items).forEach(id => { if (new Date(DB.panelState.items[id].at) < cutoff) delete DB.panelState.items[id]; });
  const fields = { Email: ME.mail, Rep: ME.name, Json: JSON.stringify(DB.panelState), Updated: new Date().toISOString() };
  try { if (DB.panelRowId) await patchItem('PanelHandlowca', DB.panelRowId, fields); else { const r = await createItem('PanelHandlowca', fields); DB.panelRowId = r.id; } }
  catch (e) { toast('Nie zapisano stanu zadań — sprawdź, czy lista PanelHandlowca istnieje w SharePoint: ' + e.message, 'err'); }
}
function doZrobienia(P) {
  const mine = P.who === ME.name, btn = ME.staff && mine;
  const all = buildTasks(P).map(t => ({ ...t, vis: taskVisibility(t.id) })).filter(t => t.vis.show).sort((a, b) => b.pri - a.pri);
  const states = Object.values(DB.panelState.items);
  const laterOrDone = states.filter(s => s.st === 'later' || s.st === 'done').length;
  const doneWeek = states.filter(s => s.st === 'done' && (TODAY - new Date(s.at)) / 864e5 <= 7).length;
  const shown = ST.plan.showAllTasks ? all : all.slice(0, 10);
  const row = t => `<div class="fu">
    <div class="top"><span class="firma">${t.nameHtml}</span><span class="chip ${t.color}">${esc(t.kind)}</span>${btn ? `<button class="btn ok" data-tdone="${t.id}" title="Zrobione">✓ Zrobione</button>` : ''}</div>
    <div class="txt">${t.descHtml}</div>
    ${t.vis.warn ? `<div class="bot"><span class="info" style="color:#DC2626">⚠ ${esc(t.vis.warn)}</span></div>` : ''}
    <div class="bot"><span class="info">Co zrobić: ${esc(t.action)}</span>${btn ? `<button class="btn" data-tlater="${t.id}">Za tydzień</button><button class="btn gray" data-tnd="${t.id}">Nie dotyczy</button>` : ''}</div></div>`;
  const who = P.who ? '' : ' (cały zespół)';
  return `<div class="card panel"><div class="dz-h"><h2>Do zrobienia${who}</h2></div>
    ${all.length ? `<div class="fu-grid">${shown.map(row).join('')}</div>` : '<div class="empty">Brak zadań — wszystko zrobione 🎉</div>'}
    <div class="desc" style="margin:10px 2px 4px;display:flex;align-items:center;gap:10px;flex-wrap:wrap">
      <span>${all.length} otwartych · ${laterOrDone} odłożonych lub zrobionych · zrobione w 7 dni: ${doneWeek}</span>
      ${all.length > 10 ? `<button class="btn gray" id="dzMore">${ST.plan.showAllTasks ? 'Pokaż mniej' : `Pokaż wszystkie (${all.length})`}</button>` : ''}
      ${btn ? `<button class="btn gray" id="dzReset" style="margin-left:auto">Przywróć odłożone i „nie dotyczy”</button>` : ''}
    </div></div>`;
}
/* --- Moja aktywność (z porównaniem do średniej zespołu) --- */
const ST_ACT_PERIODS = [[30, '30 dni'], [90, '90 dni'], [180, '180 dni'], [365, '12 mies.']];
function activitySummary(who, days) {
  const od = addDays(TODAY, -days), team = DB.owners.length || 1;
  const notes = DB.notes.filter(n => n.data && n.data >= od && n.creator);
  const mine = who ? notes.filter(n => n.creator === who) : notes;
  const online = n => lc(n.rodzaj).startsWith('spotkanie online'), f2f = n => lc(n.rodzaj).startsWith('spotkanie f2f'), demo = n => lc(n.rodzaj).startsWith('demo');
  const meetDemo = n => isMeet(n) || demo(n);
  const opps = DB.sales.filter(o => o.openD && o.openD >= od && (!who || o.owner === who));
  const oppsAll = DB.sales.filter(o => o.openD && o.openD >= od);
  const won = DB.sales.filter(o => o.grp === 'won' && o.closedWin && o.closedWin >= od && (!who || o.owner === who));
  const wonAll = DB.sales.filter(o => o.grp === 'won' && o.closedWin && o.closedWin >= od);
  const lost = DB.sales.filter(o => o.grp === 'lost' && o.closedWin && o.closedWin >= od && (!who || o.owner === who));
  // brak pola z datą utworzenia kontaktu/firmy w SharePoint (patrz F) — zamiast "nowe kontakty i firmy" ze specyfikacji liczymy nowe leady
  const leads = DB.leads.filter(l => l.data && l.data >= od && (!who || l.owner === who));
  const leadsAll = DB.leads.filter(l => l.data && l.data >= od);
  return { n: mine.length, perWeek: (mine.length / (days / 7)).toLocaleString('pl-PL', { maximumFractionDigits: 1 }), avgN: Math.round(notes.length / team),
    online: mine.filter(online).length, f2f: mine.filter(f2f).length, demo: mine.filter(demo).length, meetTotal: mine.filter(meetDemo).length, avgMeet: Math.round(notes.filter(meetDemo).length / team),
    opps: opps.length, oppsVal: sum(opps, o => o.eur), avgOpps: Math.round(oppsAll.length / team),
    won: sum(won, o => o.eur), wonN: won.length, lostN: lost.length, avgWon: Math.round(sum(wonAll, o => o.eur) / team),
    leads: leads.length, avgLeads: Math.round(leadsAll.length / team) };
}
function aktywnoscSection(who) {
  const days = ST.pact.dni, A = activitySummary(who, days), title = who ? 'Moja aktywność' : 'Aktywność zespołu';
  const seg = ST_ACT_PERIODS.map(([d, l]) => `<button class="${days === d ? 'on' : ''}" data-actp="${d}">${l}</button>`).join('');
  return `<div class="card panel">${ptitle('activity', '#2F6FD6', '#E8F0FD', title, `ostatnie ${days} dni`, `<div class="seg">${seg}</div>`)}
    <div class="kpis" style="grid-template-columns:repeat(5,1fr)">
      ${kpi('Aktywności w CRM', A.n, `${A.perWeek} / tydzień · średnia zespołu: ${A.avgN}`, 'list', '#2F6FD6', '#E8F0FD')}
      ${kpi('Spotkania i dema', A.meetTotal, `online ${A.online} · F2F ${A.f2f} · demo ${A.demo} · średnia zespołu: ${A.avgMeet}`, 'DASHBOARD', '#7C3AED', '#F1EAFE')}
      ${kpi('Nowe szanse', A.opps, `${eur(A.oppsVal)} · średnia zespołu: ${A.avgOpps}`, 'OPPSY', '#5B6CDB', '#EEF0FC')}
      ${kpi('Wygrane', eur(A.won), `${A.wonN} wygr. / ${A.lostN} przegr. · średnia zespołu: ${eur(A.avgWon)}`, 'check', '#16A34A', '#E6F6EE')}
      ${kpi('Nowe leady', A.leads, `średnia zespołu: ${A.avgLeads}`, 'phone', '#0D9488', '#E0F5F3')}
    </div></div>`;
}
/* --- Wyniki kwartalne (handlowca i zespołu) --- */
function qResults(who) {
  const cur = fyQ(TODAY), b = fyBase(), [, qEnd] = qBounds(b, cur.q);
  const prevQ = cur.q === 1 ? 4 : cur.q - 1, prevFy = cur.q === 1 ? cur.fy - 1 : cur.fy, prevKey = prevFy * 10 + prevQ;
  const nextQ = cur.q === 4 ? 1 : cur.q + 1, nextFy = cur.q === 4 ? cur.fy + 1 : cur.fy, nextKey = nextFy * 10 + nextQ;
  const NB = r => r === 'New Business' || r === 'New Logo', mine = o => !who || o.owner === who;
  const pick = all => ({ all, mine: all.filter(mine) });
  const closedNB = pick(DB.sales.filter(o => o.grp === 'won' && NB(o.rodz) && o.fq && o.fq.key === cur.key));
  const closedNBPrev = DB.sales.filter(o => o.grp === 'won' && NB(o.rodz) && o.fq && o.fq.key === prevKey && mine(o));
  const closedTECS = pick(DB.tecs.filter(o => o.grp === 'won' && o.fq && o.fq.key === cur.key));
  const closedTECSPrev = DB.tecs.filter(o => o.grp === 'won' && o.fq && o.fq.key === prevKey && mine(o));
  const openNB = pick(DB.sales.filter(o => o.grp === 'open' && NB(o.rodz) && o.close && o.close <= qEnd));
  const openTECS = pick(DB.tecs.filter(o => o.grp === 'open' && o.fq && o.fq.key === cur.key));
  const pipeNB = pick(DB.sales.filter(o => o.grp === 'open' && NB(o.rodz) && o.close && fyQ(o.close) && fyQ(o.close).key === nextKey));
  const pipeTECS = pick(DB.tecs.filter(o => o.grp === 'open' && o.fq && o.fq.key === nextKey));
  return { cur, nextLabel: `Q${nextQ}-FY${String(nextFy).slice(2)}`, closedNB, closedNBPrev, closedTECS, closedTECSPrev, openNB, openTECS, pipeNB, pipeTECS };
}
function wynikiKwartalneSection(who) {
  const R = qResults(who), title = who ? `Moje wyniki kwartalne · ${R.cur.label}` : `Wyniki kwartalne zespołu · ${R.cur.label}`;
  const nbBrk = L => `${L.filter(o => o.rodz === 'New Business').length} NB · ${L.filter(o => o.rodz === 'New Logo').length} New Logo`;
  const team = (all, val) => who ? ` · zespół: ${eur(sum(all, val))}` : '';
  return `<div class="card panel">${ptitle('euro', '#16A34A', '#E6F6EE', title, 'Rok obrotowy Ansys XI–X — jak w Raporcie sprzedaży; TECS i „otwarte w kwartale” liczone wg daty końca (brak daty startu w danych)')}
    <div class="kpis" style="grid-template-columns:repeat(5,1fr)">
      ${kpi(`Zamknięte NB · ${R.cur.label}`, eur(sum(R.closedNB.mine, o => o.eur)), `${R.closedNB.mine.length} szans · ${nbBrk(R.closedNB.mine)} · poprz. kwartał: ${eur(sum(R.closedNBPrev, o => o.eur))}${team(R.closedNB.all, o => o.eur)}`, 'OPPSY', '#16A34A', '#E6F6EE')}
      ${kpi(`Zamknięte TECS · ${R.cur.label}`, eur(sum(R.closedTECS.mine, o => o.value)), `${R.closedTECS.mine.length} zamówień · poprz. kwartał: ${eur(sum(R.closedTECSPrev, o => o.value))}${team(R.closedTECS.all, o => o.value)}`, 'TECSY', '#0D9488', '#E0F5F3')}
      ${kpi(`Otwarte NB do zamknięcia w ${R.cur.label}`, eur(sum(R.openNB.mine, o => o.eur)), `${R.openNB.mine.length} szans · ${nbBrk(R.openNB.mine)} · po terminie: ${R.openNB.mine.filter(o => o.days < 0).length}${team(R.openNB.all, o => o.eur)}`, 'clock', '#5B6CDB', '#EEF0FC')}
      ${kpi(`Otwarte TECS w ${R.cur.label}`, eur(sum(R.openTECS.mine, o => o.value)), `${R.openTECS.mine.length} pozycji z końcem w kwartale${team(R.openTECS.all, o => o.value)}`, 'TECSY', '#7C3AED', '#F1EAFE')}
      ${kpi(`Pipeline NB · ${R.nextLabel}`, eur(sum(R.pipeNB.mine, o => o.eur)), `${R.pipeNB.mine.length} szans · ${nbBrk(R.pipeNB.mine)} · TECS: ${eur(sum(R.pipeTECS.mine, o => o.value))}${team(R.pipeNB.all, o => o.eur)}`, 'box', '#D97706', '#FEF3E2')}
    </div></div>`;
}
/* --- TechPool, zaangażowanie klienta, ocena konwersji --- */
const normP = p => lc(p).replace(/^ansys\s+/, '').replace(/\s+/g, ' ');
const oppProds = o => [...new Set((DB.offers[o.guid] || []).map(f => f.ProductID).filter(Boolean))];
function tpOf(g) { // aktywne TechPoole firmy (Opps_TECS z TP = true)
  const T = DB.tecs.filter(o => o.tp && o.compGuid === g && o.stage !== 'Rezygnacja z TECS' && o.end && o.days >= -30);
  const prods = {}; T.forEach(o => o.lines.filter(l => l.tp || o.tp).forEach(l => { if (l.prod) { const k = normP(l.prod); const x = prods[k] = prods[k] || { name: l.prod, val: 0 }; x.val += l.tpValue || 0; } }));
  return { T, prods, keys: Object.keys(prods) };
}
const kindOf = n => { const r = lc(n.rodzaj); return /^spotkanie/.test(r) ? 'meet' : /^(mail|linkedin)/.test(r) ? 'mail' : /^(telefon|sms)/.test(r) ? 'tel' : 'inne'; };
function engage(g, name, extra = {}) {
  const s = DB.sup[g] || { n90: 0, n365: 0, h365: 0, last: null, m: Array(12).fill(0), open: 0, subj: [] };
  const od = addDays(TODAY, -90), seen = new Set();
  const ns = (DB.cNotes[g] || []).concat(DB.cNotes['n:' + lc(name)] || []).filter(n => !seen.has(n.id) && seen.add(n.id) && n.data && n.data >= od);
  const k = { meet: 0, mail: 0, tel: 0, inne: 0 }; ns.forEach(n => k[kindOf(n)]++);
  const supAgo = s.last ? Math.round((TODAY - s.last) / 864e5) : null;
  const pts = { sup: s.n365 >= 12 ? 25 : s.n365 >= 6 ? 18 : s.n365 >= 2 ? 10 : s.n365 >= 1 ? 5 : 0, rec: supAgo != null && supAgo <= 60 ? 10 : 0,
    meet: Math.min(2, k.meet) * 10, kont: Math.min(15, (k.tel + k.mail) * 3), opp: extra.opp ? 10 : 0, match: extra.match ? 20 : 0 };
  const score = Math.min(100, Object.values(pts).reduce((a, b) => a + b, 0));
  return { s, k, n90: ns.length, supAgo, pts, score, lab: score >= 60 ? ['wysokie', 'c-ok'] : score >= 35 ? ['średnie', 'c-amb'] : ['niskie', 'c-red'] };
}
const scoreCell = e => `<div title="Support 12 mies.: ${e.pts.sup} · świeży support: ${e.pts.rec} · spotkania: ${e.pts.meet} · telefony/maile: ${e.pts.kont} · otwarta szansa: ${e.pts.opp} · produkt w ofercie: ${e.pts.match}" style="white-space:nowrap"><b>${e.score}</b> <span class="sbar"><i style="width:${e.score}%;background:${e.score >= 60 ? '#16A34A' : e.score >= 35 ? '#D97706' : '#DC2626'}"></i></span> <span class="chip ${e.lab[1]}">${e.lab[0]}</span></div>`;
const kontCell = e => `<span class="kont" title="ostatnie 90 dni: spotkania / telefony+SMS / maile+LinkedIn / inne"><span>🤝 ${e.k.meet}</span><span>📞 ${e.k.tel}</span><span>✉️ ${e.k.mail}</span>${e.k.inne ? `<span style="color:#9CA3AF">+${e.k.inne}</span>` : ''}</span>`;
const supCell = e => `${e.s.n365} zgł. · ${fmt(e.s.h365)} h${e.s.open ? ` <span class="chip c-amb">${e.s.open} otw.</span>` : ''}<div style="font-size:11px;color:#9CA3AF">${e.supAgo == null ? 'brak zgłoszeń' : 'ostatnie ' + e.supAgo + ' dni temu'}</div>`;
const pChips = (arr, cls = 'c-mut') => arr.length ? arr.map(p => `<span class="chip ${cls}">${esc(String(p).replace(/^Ansys /, ''))}</span>`).join('') : '<span style="color:#9CA3AF">—</span>';
function tpData(who) {
  const mine = o => !who || o.owner === who;
  const by = {}; DB.tecs.filter(o => o.tp && o.stage !== 'Rezygnacja z TECS' && o.end && o.days >= -30 && o.compGuid).forEach(o => (by[o.compGuid] = by[o.compGuid] || []).push(o));
  return Object.entries(by).filter(([g, T]) => T.some(mine) || DB.sales.some(o => o.compGuid === g && o.grp === 'open' && mine(o))).map(([g, T]) => {
    const tp = tpOf(g), opps = DB.sales.filter(o => o.compGuid === g && o.grp === 'open');
    const hit = []; opps.forEach(o => oppProds(o).forEach(p => { if (tp.prods[normP(p)]) hit.push({ o, p }); }));
    const e = engage(g, T[0].comp, { opp: opps.length > 0, match: hit.length > 0 });
    const end = new Date(Math.max(...T.map(o => +o.end)));
    return { g, comp: T[0].comp, T, tp, opps, hit, e, end, days: daysTo(end), tpVal: sum(Object.values(tp.prods), x => x.val), owner: [...new Set(T.map(o => o.owner))].join(', ') };
  });
}
function tpSection(P) {
  const L = P.tpl, hit = L.filter(x => x.hit.length);
  const cols = [{ h: 'Firma', key: 'comp', f: x => `${compLink(x.comp, x.g)} <span class="chip c-vio">TP</span><div style="font-size:11px;color:#9CA3AF">${x.T.map(o => tecsLink(o) + ' ' + esc(o.stage)).join(' · ')}</div>` },
    { h: 'Koniec TP', key: 'days', f: x => dueCell(x.end, x.days, P.inWeek(x.end)) },
    { h: 'Produkty w TP', v: x => x.tp.keys.length, f: x => `<div class="pch">${pChips(Object.values(x.tp.prods).map(p => p.name))}</div>` }, { h: 'Wartość TP', key: 'tpVal', num: 1, f: x => vK(x.tpVal) },
    { h: 'Otwarte szanse', v: x => sum(x.opps, o => o.eur), num: 1, f: x => x.opps.length ? x.opps.map(o => `<div><a class="lnk" href="#oppsy/opp/${o.id}">${esc(o.stage || 'szansa')}</a> ${vK(o.eur)}</div>`).join('') : '<span class="chip c-amb">brak szansy</span>' },
    { h: 'Produkt z TP w ofercie', v: x => x.hit.length, f: x => x.hit.length ? `<div class="pch">${pChips([...new Set(x.hit.map(h => h.p))], 'c-ok')}</div>` : (x.opps.length ? '<span class="chip c-red">oferta bez produktów z TP</span>' : '<span style="color:#9CA3AF">—</span>') },
    { h: 'Support 12 mies.', v: x => x.e.s.n365, num: 1, f: x => supCell(x.e) }, { h: 'Kontakt 90 dni', v: x => x.e.n90, f: x => kontCell(x.e) },
    { h: 'Ocena konwersji', v: x => x.e.score, num: 1, f: x => scoreCell(x.e) }, { h: '', f: x => actBtns('tecs', x.T[0].id) }];
  if (!P.who) cols.splice(1, 0, { h: 'Opiekun', key: 'owner' });
  return `<div class="card panel">${ptitle('tag', '#7C3AED', '#F1EAFE', 'TechPool → nowa sprzedaż', `TP = Opps_TECS z TP = true (bez rezygnacji, koniec ≥ dziś − 30 dni) · ${L.length} firm · ${hit.length} z ofertą na produkt z TP · ocena: support 12 mies. (do 25) + świeży support ≤60 dni (10) + spotkania 90 dni (do 20) + telefony/maile 90 dni (do 15) + otwarta szansa (10) + produkt z TP w ofercie (20)`)}
    ${table('tp1', cols, L, { k: P.who ? 8 : 9, asc: false }, { empty: 'Brak klientów z aktywnym TechPoolem' })}</div>`;
}
function supSection(P) {
  const K = clients().filter(c => !/^mesco\b/i.test(c.comp) && (!P.who || c.owners.includes(P.who))).map(c => ({ ...c, e: engage(c.guid, c.comp) }));
  const cols = [{ h: 'Klient', key: 'comp', f: c => `${compLink(c.comp, c.guid)}${c.tp ? ' <span class="chip c-vio">TP</span>' : ''}` }, { h: 'TECS', key: 'val', num: 1, f: c => `${vK(c.val)}<div style="font-size:11px;color:#9CA3AF">koniec za ${c.next} dni</div>` },
    { h: 'Zgłoszenia 90 dni', v: c => c.s.n90, num: 1, f: c => c.s.n90 || '<span class="chip c-red">0</span>' }, { h: 'Zgłoszenia 12 mies.', v: c => c.s.n365, num: 1 }, { h: 'Godziny 12 mies.', v: c => c.s.h365, num: 1, f: c => fmt(c.s.h365) },
    { h: 'h / 10 tys. TECS', key: 'h10', num: 1, f: c => c.h10 == null ? '—' : c.h10.toFixed(1).replace('.', ',') }, { h: 'Otwarte', v: c => c.s.open || 0, num: 1, f: c => c.s.open ? `<span class="chip c-amb">${c.s.open}</span>` : '0' },
    { h: 'Ostatnie zgłoszenie', key: 'ago', num: 1, f: c => c.s.last ? `${dpl(c.s.last)} <span style="color:#9CA3AF">(${c.ago} d)</span><div style="font-size:11px;color:#6B7280" title="${esc((c.s.subj || []).sort((a, b) => b[0] - a[0]).slice(0, 3).map(x => x[1]).join('\n'))}">${esc(((c.s.subj || []).sort((a, b) => b[0] - a[0])[0] || ['', ''])[1].slice(0, 50))}</div>` : '<span class="chip c-red">nigdy</span>' },
    { h: `Trend ${DB.supMonths[0]} → ${DB.supMonths[11]}`, v: c => c.s.n365, f: c => spark(c.s.m) }];
  const zero = K.filter(c => !c.s.n90);
  return `<div class="card panel">${ptitle('SUPPORTY', '#0D9488', '#E0F5F3', 'Zużycie wsparcia technicznego — klienci z aktywnym TECS', `${K.length} klientów · ${fmt(sum(K, c => c.s.n365))} zgłoszeń i ${fmt(sum(K, c => c.s.h365))} h w 12 mies. · ${zero.length} bez zgłoszenia od 90 dni · źródło: lista Support (po IdentyfikatorCompanies)`)}
    ${table('sup1', cols, K, { k: 3, asc: false }, { empty: 'Brak klientów z aktywnym TECS' })}</div>`;
}
AFTER.plan = () => {
  $('#plWho').onchange = e => { ST.plan.who = e.target.value; render(); };
  $('#plCisza').onchange = e => { ST.plan.ciche = +e.target.value; render(); };
  document.querySelectorAll('[data-pdone]').forEach(b => b.onclick = async () => { const n = DB.notes.find(x => x.id === +b.dataset.pdone); b.disabled = true;
    try { await patchItem('Notes', n.id, { FollowUpStatus: true }); n.fuDone = true; toast('Follow-up oznaczony jako zrobiony', 'ok'); render(); } catch (e) { b.disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); } });
  document.querySelectorAll('[data-pfu]').forEach(b => b.onclick = () => noteModal(DB.notes.find(x => x.id === +b.dataset.pfu)));
  document.querySelectorAll('[data-pnote]').forEach(b => b.onclick = () => { const [k, id] = b.dataset.pnote.split('|');
    if (k === 'opp') { const x = DB.sales.find(o => o.id === +id); noteModal(oppNoteSrc(x)); }
    else { const o = DB.tecs.find(t => t.id === +id); noteModal({ firma: o.comp, guid: o.compGuid, osoba: '', tel: '', contact: '', etap: o.stage, etapP: '', opps: o.guid, oppName: o.name || 'TECS', raw: { IdentyfikatorCompanies: o.raw.IdentyfikatorCompanies || '', Opps_ID: o.raw.TECSGUID || '' } }); } });
  document.querySelectorAll('[data-tdone]').forEach(b => b.onclick = () => { setTaskState(b.dataset.tdone, 'done'); render(); });
  document.querySelectorAll('[data-tlater]').forEach(b => b.onclick = () => { setTaskState(b.dataset.tlater, 'later'); render(); });
  document.querySelectorAll('[data-tnd]').forEach(b => b.onclick = () => { setTaskState(b.dataset.tnd, 'nd'); render(); });
  if ($('#dzMore')) $('#dzMore').onclick = () => { ST.plan.showAllTasks = !ST.plan.showAllTasks; render(); };
  if ($('#dzReset')) $('#dzReset').onclick = () => { Object.keys(DB.panelState.items).forEach(id => { if (DB.panelState.items[id].st !== 'done') delete DB.panelState.items[id]; }); schedulePanelSave(); render(); };
  document.querySelectorAll('[data-actp]').forEach(b => b.onclick = () => { ST.pact.dni = +b.dataset.actp; save(); render(); });
};

/* --- Zespół: tabela KPI per handlowiec (widok kierownika/zespołu) --- */
VIEWS.zespol = () => {
  const owners = DB.owners;
  const rows = owners.map(owner => {
    const P = planData(owner), R = qResults(owner), A = activitySummary(owner, 90);
    const prow = DB.panelRaw.find(p => lc(p.Rep) === lc(owner));
    let items = {};
    if (prow && prow.Json) { try { items = JSON.parse(prow.Json).items || {}; } catch (e) {} }
    const tasks = buildTasks(P).map(t => taskVisibility(t.id, items));
    const states = Object.values(items);
    return { owner, R,
      open: tasks.filter(t => t.show).length, wrocily: tasks.filter(t => t.show && t.warn).length,
      done7: states.filter(s => s.st === 'done' && (TODAY - new Date(s.at)) / 864e5 <= 7).length,
      nd: states.filter(s => s.st === 'nd').length,
      akt: A.n, meet: A.meetTotal, lastSeen: prow && prow.Updated ? toD(prow.Updated.slice(0, 10) + 'T12:00') : null, hasPanel: !!prow };
  });
  // widzimy stan zadań kogoś innego tylko wtedy, gdy mamy do tego uprawnienia w SharePoint (patrz stan-zadan-sharepoint.md) — wtedy dopiero ma sens pokazywać te kolumny
  const seeOthers = rows.some(r => r.hasPanel && r.owner !== ME.name);
  const cols = [
    { h: 'Handlowiec', key: 'owner', f: r => `<a class="lnk" data-gorep="${esc(r.owner)}">${esc(r.owner)}${r.owner === ME.name ? ' <span class="chip c-br">Ty</span>' : ''}</a>` },
    { h: 'NB zamknięte', v: r => sum(r.R.closedNB.mine, o => o.eur), num: 1, f: r => eur(sum(r.R.closedNB.mine, o => o.eur)) },
    { h: 'TECS zamknięte', v: r => sum(r.R.closedTECS.mine, o => o.value), num: 1, f: r => eur(sum(r.R.closedTECS.mine, o => o.value)) },
    { h: 'NB otwarte w kw.', v: r => sum(r.R.openNB.mine, o => o.eur), num: 1, f: r => eur(sum(r.R.openNB.mine, o => o.eur)) },
    { h: 'Po terminie', v: r => r.R.openNB.mine.filter(o => o.days < 0).length, num: 1 },
    { h: 'Pipeline nast. kw.', v: r => sum(r.R.pipeNB.mine, o => o.eur), num: 1, f: r => eur(sum(r.R.pipeNB.mine, o => o.eur)) },
    { h: 'Aktywności (90d)', key: 'akt', num: 1 }, { h: 'Spotkania (90d)', key: 'meet', num: 1 },
  ];
  if (seeOthers) cols.push({ h: 'Zadania otwarte', key: 'open', num: 1 }, { h: 'Zrobione 7 dni', key: 'done7', num: 1 },
    { h: 'Wróciły', key: 'wrocily', num: 1, f: r => r.wrocily ? `<span class="chip c-red">${r.wrocily}</span>` : '0' }, { h: 'Nie dotyczy', key: 'nd', num: 1 },
    { h: 'Aktywność w panelu', v: r => r.lastSeen ? +r.lastSeen : -1, f: r => r.lastSeen ? dpl(r.lastSeen) : '<span class="chip c-amb">jeszcze nie otwierał</span>' });
  const R0 = qResults('');
  return `<div class="card panel">${ptitle('users', '#5B6CDB', '#EEF0FC', 'Zespół', `Wyniki kwartalne i aktywność · ${R0.cur.label}${seeOthers ? '' : ' · stan zadań innych osób niewidoczny (brak uprawnień do ich wiersza w PanelHandlowca)'}`)}
    <div class="kpis" style="grid-template-columns:repeat(4,1fr)">
      ${kpi(`Zamknięte NB · ${R0.cur.label}`, eur(sum(R0.closedNB.mine, o => o.eur)), `${R0.closedNB.mine.length} szans`, 'OPPSY', '#16A34A', '#E6F6EE')}
      ${kpi(`Otwarte NB · ${R0.cur.label}`, eur(sum(R0.openNB.mine, o => o.eur)), `${R0.openNB.mine.filter(o => o.days < 0).length} po terminie`, 'clock', '#5B6CDB', '#EEF0FC')}
      ${kpi(`Pipeline · ${R0.nextLabel}`, eur(sum(R0.pipeNB.mine, o => o.eur)), `${R0.pipeNB.mine.length} szans`, 'box', '#D97706', '#FEF3E2')}
      ${kpi('Handlowców', owners.length, '', 'users', '#7C3AED', '#F1EAFE')}</div>
    ${table('zesp', cols, rows, { k: 1, asc: false })}</div>`;
};
AFTER.zespol = () => { document.querySelectorAll('[data-gorep]').forEach(a => a.onclick = e => { e.preventDefault(); ST.plan.who = a.dataset.gorep; go('dashboard', 'plan'); }); };

/* --- Kody demo — moi klienci: oś czasu + zaangażowanie (jak TechPool) --- */
function pdData() {
  const S = ST.pd = ST.pd || { who: 'me', okres: 90 }, who = S.who === 'me' ? ME.name : S.who, od = addDays(TODAY, -S.okres);
  const D = demos(true).filter(d => d.start && d.end && d.end >= od && (!who || d.owner === who || d.demoAdm === who || (DB.compBy[d.compGuid] || {}).opiekun === who));
  return { S, who, od, D: D.map(d => { const opps = DB.sales.filter(o => o.compGuid === d.compGuid && o.grp === 'open'); const dp = new Set(d.prods.map(normP));
    const hit = []; opps.forEach(o => oppProds(o).forEach(p => { if (dp.has(normP(p))) hit.push({ o, p }); }));
    return { ...d, opps, hit, e: engage(d.compGuid, d.comp, { opp: opps.length > 0, match: hit.length > 0 }), st: d.planned ? 'plan' : d.active ? (d.ending ? 'end7' : 'act') : 'done' }; }) };
}
function gantt(D, od) {
  if (!D.length) return '';
  const C = { plan: '#7C3AED', act: '#0D9488', end7: '#D97706', done: '#9CA3AF' };
  const a = new Date(Math.min(+od, ...D.map(d => +d.start))), b = new Date(Math.min(+addDays(TODAY, 150), Math.max(+addDays(TODAY, 30), ...D.map(d => +d.end))));
  const L = 230, W = 1100, R = 12, rh = 24, top = 26, H = top + D.length * rh + 8, span = (b - a) || 1, x = d => L + (Math.min(Math.max(+d, +a), +b) - a) / span * (W - L - R);
  const ticks = []; for (let m = new Date(a.getFullYear(), a.getMonth() + 1, 1); m <= b; m = new Date(m.getFullYear(), m.getMonth() + 1, 1)) ticks.push(m);
  const mn = ['sty','lut','mar','kwi','maj','cze','lip','sie','wrz','paź','lis','gru'];
  const rows = [...D].sort((p, q) => p.start - q.start).map((d, i) => { const y = top + i * rh, x1 = x(d.start), x2 = Math.max(x(d.end), x1 + 3);
    const lab = `${d.comp}${d.prods.length ? ' · ' + d.prods.map(p => p.replace(/^Ansys /, '')).join(', ') : ''}`;
    return `<g><text x="6" y="${y + 15}" class="gl">${esc(lab.length > 34 ? lab.slice(0, 33) + '…' : lab)}</text><rect x="${L}" y="${y + 2}" width="${W - L - R}" height="${rh - 4}" fill="${i % 2 ? '#F9FAFB' : '#fff'}"/>
      <rect x="${x1}" y="${y + 5}" width="${x2 - x1}" height="${rh - 10}" rx="4" fill="${C[d.st]}"><title>${esc(lab)}\n${dpl(d.start)} – ${dpl(d.end)} (${d.len} dni)\nOcena: ${d.e.score}</title></rect>
      <text x="${x2 + 60 > W ? x1 - 4 : x2 + 4}" y="${y + 15}" class="gs" text-anchor="${x2 + 60 > W ? 'end' : 'start'}">${d.st === 'done' ? (d.next ? '✓ ' + d.nextKind : '') : d.days + ' d'}</text></g>`; }).join('');
  const tx = x(TODAY);
  return `<div class="gantt"><svg viewBox="0 0 ${W} ${H}" width="100%" style="min-width:820px">${ticks.map(m => `<line x1="${x(m)}" x2="${x(m)}" y1="${top - 4}" y2="${H}" stroke="#E5E7EB"/><text x="${x(m) + 3}" y="14" class="gs">${mn[m.getMonth()]} ${String(m.getFullYear()).slice(2)}</text>`).join('')}
    ${rows}<line x1="${tx}" x2="${tx}" y1="${top - 8}" y2="${H}" stroke="#DC2626" stroke-width="1.5" stroke-dasharray="4 3"/><text x="${tx + 3}" y="${H - 2}" class="gs" style="fill:#DC2626">dziś</text></svg>
    <div class="glegend">${[['plan', 'zaplanowane'], ['act', 'aktywne'], ['end7', 'kończy się ≤7 dni'], ['done', 'zakończone']].map(([k, l]) => `<span><i style="background:${C[k]}"></i>${l}</span>`).join('')}</div></div>`;
}
VIEWS.pdemo = () => {
  const Q = pdData(), S = Q.S, D = Q.D, act = D.filter(d => d.st !== 'done'), done = D.filter(d => d.st === 'done');
  const cols = [{ h: 'Firma', key: 'comp', f: d => `${compLink(d.comp, d.compGuid)}<div style="font-size:11px;color:#9CA3AF">${tecsLink(d)} · kody: ${esc(d.demoAdm || '—')}</div>` }, { h: 'Produkty demo', v: d => d.prods.join(', '), f: d => `<div class="pch">${pChips(d.prods)}</div>` },
    { h: 'Okres', key: 'start', f: d => `<span class="mono">${ds(d.start)} → ${ds(d.end)}</span>` },
    { h: 'Status', v: d => d.days ?? -9999, num: 1, f: d => d.st === 'plan' ? `<span class="chip c-vio">od ${dpl(d.start)}</span>` : d.st === 'done' ? `<span class="chip c-mut">zakończone ${-d.days} d temu</span>` : `<span class="chip ${d.st === 'end7' ? 'c-amb' : 'c-blue'}">zostało ${d.days} d</span>` },
    { h: 'Co dalej', v: d => d.next ? 1 : 0, f: d => d.next ? `<span class="chip c-ok">${d.nextKind} #${d.next.id}</span>` : (d.st === 'done' ? '<span class="chip c-amb">brak szansy</span>' : '<span style="color:#9CA3AF">w trakcie</span>') },
    { h: 'Produkt z demo w ofercie', v: d => d.hit.length, f: d => d.hit.length ? `<div class="pch">${pChips([...new Set(d.hit.map(h => h.p))], 'c-ok')}</div>` : (d.opps.length ? '<span class="chip c-red">oferta bez produktów z demo</span>' : '<span style="color:#9CA3AF">brak otwartej szansy</span>') },
    { h: 'Support 12 mies.', v: d => d.e.s.n365, num: 1, f: d => supCell(d.e) }, { h: 'Kontakt 90 dni', v: d => d.e.n90, f: d => kontCell(d.e) }, { h: 'Ocena konwersji', v: d => d.e.score, num: 1, f: d => scoreCell(d.e) },
    { h: '', f: d => actBtns('tecs', d.id) }];
  const owners = [...new Set(DB.comp.map(c => c.opiekun).concat(DB.owners).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  return `<div class="card panel">${ptitle('DEMO', '#0D9488', '#E0F5F3', 'Kody demo — moi klienci', 'Opps_TECS z Etap1 = Demo dla firm, których jesteś opiekunem, lub dem, które prowadzisz / wydałeś · ocena konwersji jak dla TechPool',
    `<select id="pdOk">${[[30, '30 dni wstecz'], [90, '90 dni wstecz'], [180, '6 mies. wstecz'], [365, '12 mies. wstecz']].map(([d, l]) => `<option value="${d}" ${S.okres === d ? 'selected' : ''}>${l}</option>`).join('')}</select>
     <select id="pdWho"><option value="me" ${S.who === 'me' ? 'selected' : ''}>Moi klienci (${esc(ME.name)})</option><option value="" ${S.who === '' ? 'selected' : ''}>Wszyscy</option>${owners.filter(o => o !== ME.name).map(o => `<option ${S.who === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`)}
    <div class="kpis">${kpi('Aktywne i zaplanowane', act.length, act.filter(d => d.st === 'end7').length + ' kończy się w ciągu 7 dni', 'DEMO', '#0D9488', '#E0F5F3')}
      ${kpi('Zakończone w okresie', done.length, done.filter(d => d.next).length + ' z kolejną szansą / TECS', 'check', '#5B6CDB', '#EEF0FC')}
      ${kpi('Produkt z demo w ofercie', D.filter(d => d.hit.length).length, 'otwarta szansa zawiera produkt testowany w demo', 'OPPSY', '#16A34A', '#E6F6EE')}
      ${kpi('Wysoka ocena konwersji', D.filter(d => d.e.score >= 60).length, D.filter(d => d.e.score < 35).length + ' z niską oceną', 'tag', '#7C3AED', '#F1EAFE')}</div>
    ${gantt(D, Q.od) || '<div class="empty">Brak dem w wybranym okresie</div>'}</div>
  <div class="card panel">${ptitle('list', '#5B6CDB', '#EEF0FC', 'Dema — zaangażowanie i ocena konwersji', `${D.length} pozycji`)}${table('pd1', cols, D, { k: 8, asc: false }, { empty: 'Brak dem w wybranym okresie' })}</div>`;
};
AFTER.pdemo = () => {
  $('#pdOk').onchange = e => { ST.pd.okres = +e.target.value; render(); };
  $('#pdWho').onchange = e => { ST.pd.who = e.target.value; render(); };
  document.querySelectorAll('[data-pnote]').forEach(b => b.onclick = () => { const o = DB.tecs.find(t => t.id === +b.dataset.pnote.split('|')[1]);
    noteModal({ firma: o.comp, guid: o.compGuid, osoba: '', tel: '', contact: '', etap: o.stage, etapP: '', opps: o.guid, oppName: o.name || 'Demo', raw: { IdentyfikatorCompanies: o.raw.IdentyfikatorCompanies || '', Opps_ID: o.raw.TECSGUID || '' } }); });
};

/* --- Klienci bez spotkania online / F2F w ostatnim roku --- */
const isMeet = n => /^spotkanie/i.test(n.rodzaj || '');
function spData() {
  const S = ST.sp, who = S.who === 'me' ? ME.name : S.who, od = addDays(TODAY, -S.dni);
  const byG = {}, byN = {}; DB.notes.forEach(n => { if (n.guid) (byG[n.guid] = byG[n.guid] || []).push(n); else if (n.firma) (byN[lc(n.firma)] = byN[lc(n.firma)] || []).push(n); });
  const L = DB.comp.filter(c => {
    const tecs = DB.tecs.filter(o => o.compGuid === c.guid && o.grp !== 'demo' && o.stage !== 'Rezygnacja z TECS' && o.start && o.end && o.start <= TODAY && o.end >= TODAY);
    c._tecs = tecs; c._opps = DB.sales.filter(o => o.compGuid === c.guid && o.grp === 'open');
    const segOk = S.seg === 'klient' ? c.status1 === 'Klient' : S.seg === 'tecs' ? tecs.length > 0 : c.status1 !== 'Prospect';
    return segOk && (!who || c.opiekun === who);
  }).map(c => {
    const ns = (byG[c.guid] || []).concat(byN[lc(c.name)] || []).filter(n => n.data).sort((a, b) => b.data - a.data);
    const meets = ns.filter(isMeet), lastM = meets[0] || null, last = ns[0] || null;
    return { c, tecs: c._tecs, tecsVal: sum(c._tecs, o => o.value), tecsEnd: c._tecs.length ? new Date(Math.min(...c._tecs.map(o => +o.end))) : null, opps: c._opps, oppsVal: sum(c._opps, o => o.eur),
      lastM, lastMd: lastM ? lastM.data : null, last, meet12: meets.filter(n => n.data >= od).length, nMeets: meets.length, nF2F: meets.filter(n => /f2f/i.test(n.rodzaj)).length };
  });
  const bez = L.filter(x => !x.meet12);
  return { L, bez, od, who };
}
VIEWS.spotk = () => {
  const Q = spData(), S = ST.sp, B = Q.bez;
  const ago = d => d ? Math.round((TODAY - d) / 864e5) : null;
  const cols = [{ h: 'Firma', v: x => x.c.name, f: x => `${compLink(x.c.name, x.c.guid)}${x.c.ac ? ' <span class="chip c-mut">Academic</span>' : ''}<div style="font-size:11px;color:#9CA3AF">${esc(x.c.status1)}</div>` },
    { h: 'Opiekun', v: x => x.c.opiekun, f: x => esc(x.c.opiekun || '—') },
    { h: 'Ostatnie spotkanie', v: x => x.lastMd || new Date(0), f: x => x.lastM ? `${dpl(x.lastMd)} <span class="chip c-red">${ago(x.lastMd)} dni temu</span><div style="font-size:11px;color:#9CA3AF">${esc(x.lastM.rodzaj)}${x.lastM.osoba ? ' · ' + esc(x.lastM.osoba) : ''}</div>` : '<span class="chip c-red">nigdy (brak w CRM)</span>' },
    { h: 'Spotkania łącznie', key: 'nMeets', num: 1, f: x => x.nMeets ? `${x.nMeets} <span style="color:#9CA3AF">(${x.nF2F} F2F · ${x.nMeets - x.nF2F} online)</span>` : '0' },
    { h: 'Aktywny TECS', key: 'tecsVal', num: 1, f: x => x.tecs.length ? `${eur(x.tecsVal)}<div style="font-size:11px;color:#9CA3AF">do ${dpl(x.tecsEnd)}</div>` : '<span style="color:#9CA3AF">—</span>' },
    { h: 'Otwarte szanse', key: 'oppsVal', num: 1, f: x => x.opps.length ? `${eur(x.oppsVal)} <span style="color:#9CA3AF">(${x.opps.length})</span>` : '<span style="color:#9CA3AF">—</span>' },
    { h: '', f: x => ME.staff ? `<button class="btn" data-spn="${x.c.id}" title="Dodaj notatkę / umów spotkanie">${svg('note')}</button>` : '' }];
  if (Q.who) cols.splice(1, 1);
  const segs = [['klient', 'Status: Klient'], ['tecs', 'Z aktywnym TECS'], ['all', 'Wszyscy poza Prospect']];
  return `<div class="card panel">${ptitle('users', '#DC2626', '#FEE2E2', 'Klienci bez spotkania online ani F2F', `Liczą się wyłącznie notatki „spotkanie online” i „spotkanie F2F” (telefony, maile, wysyłki itp. pomijane) · brak spotkania od ${dpl(Q.od)}`,
    `<div class="seg" id="spSeg">${segs.map(([k, l]) => `<button data-v="${k}" class="${S.seg === k ? 'on' : ''}">${l}</button>`).join('')}</div>
     <select id="spDni">${[[180, '6 mies.'], [365, '12 mies.'], [730, '24 mies.']].map(([d, l]) => `<option value="${d}" ${S.dni === d ? 'selected' : ''}>${l}</option>`).join('')}</select>
     <select id="spWho"><option value="me" ${S.who === 'me' ? 'selected' : ''}>Moi klienci (${esc(ME.name)})</option><option value="" ${S.who === '' ? 'selected' : ''}>Wszyscy opiekunowie</option>${[...new Set(DB.comp.map(c => c.opiekun).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl')).filter(o => o !== ME.name).map(o => `<option ${S.who === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`)}
    <div class="kpis">${kpi('Klienci w zestawieniu', Q.L.length, `${Q.L.length - B.length} ze spotkaniem w okresie`, 'FIRMY', '#0D9488', '#E0F5F3')}
      ${kpi('Bez spotkania', B.length, Q.L.length ? Math.round(B.length / Q.L.length * 100) + '% klientów' : '', 'alert', '#DC2626', '#FEE2E2')}
      ${kpi('…w tym z aktywnym TECS', B.filter(x => x.tecs.length).length, eur(sum(B, x => x.tecsVal)) + ' TECS bez spotkania', 'TECSY', '#7C3AED', '#F1EAFE')}
      ${kpi('Nigdy nie było spotkania', B.filter(x => !x.nMeets).length, 'brak notatki spotkanie online / F2F w CRM', 'x', '#D97706', '#FEF3E2')}</div>
    ${table('spt', cols, B, { k: Q.who ? 3 : 4, asc: false }, { empty: 'Każdy klient miał spotkanie w tym okresie 🎉' })}</div>`;
};
AFTER.spotk = () => {
  document.querySelectorAll('#spSeg button').forEach(b => b.onclick = () => { ST.sp.seg = b.dataset.v; render(); });
  $('#spDni').onchange = e => { ST.sp.dni = +e.target.value; render(); };
  $('#spWho').onchange = e => { ST.sp.who = e.target.value; render(); };
  document.querySelectorAll('[data-spn]').forEach(b => b.onclick = () => { const c = DB.comp.find(x => x.id === +b.dataset.spn);
    noteModal({ firma: c.name, guid: c.guid, osoba: '', tel: '', contact: '', etap: '', etapP: '', opps: '', oppName: '', raw: { IdentyfikatorCompanies: c.guidRaw || '', Opps_ID: '' } }); });
};
/* --- Moi klienci + prasówka --- */
const isWysylka = n => /wysy[łl]k/i.test(n.rodzaj || '');
function aktywniKlienciList(who) {
  const od12 = addDays(TODAY, -365);
  const byG = {}, byN = {}; DB.notes.forEach(n => { if (n.guid) (byG[n.guid] = byG[n.guid] || []).push(n); else if (n.firma) (byN[lc(n.firma)] = byN[lc(n.firma)] || []).push(n); });
  const base = DB.comp.filter(c => ['Klient','GSS','Bez TECS'].includes(c.status1) && c.name !== 'MESco' && (!who || c.opiekun === who));
  return base.map(c => {
    const tecs12 = DB.tecs.filter(o => o.compGuid === c.guid && !o.tp && ['Zamówione','Wystawiona faktura'].includes(o.stage) && o.start && o.start >= od12);
    const tecsVal = sum(tecs12, o => o.value), tecsEnd = tecs12.length ? new Date(Math.max(...tecs12.map(o => +o.end))) : null;
    const nbWon = DB.sales.filter(o => o.compGuid === c.guid && o.grp === 'won' && ['New Business','New Logo'].includes(o.rodz) && o.closedWin && o.closedWin >= od12);
    const nbWonVal = sum(nbWon, o => o.eur);
    const nbOpen = DB.sales.filter(o => o.compGuid === c.guid && o.grp === 'open' && ['New Business','New Logo'].includes(o.rodz));
    const nbOpenVal = sum(nbOpen, o => o.eur);
    const ns = (byG[c.guid] || []).concat(byN[lc(c.name)] || []).filter(n => n.data).sort((a, b) => b.data - a.data);
    return { c, tecsVal, tecsEnd, nbWon, nbWonVal, nbOpen, nbOpenVal, lastInd: ns.find(n => !isWysylka(n)) || null, lastMass: ns.find(isWysylka) || null };
  }).filter(x => x.tecsVal > 0 || x.nbWonVal > 0).sort((a, b) => (b.tecsVal + b.nbWonVal) - (a.tecsVal + a.nbWonVal));
}
// prasówka: plik zewnętrzny (Panel/prasowka.json), zbierany przez osobnego agenta — ta apka go tylko czyta
let PRASOWKA = null, prasowkaState = 'idle', lastKlienciGen = null;
function loadPrasowka() {
  if (prasowkaState !== 'idle') return;
  prasowkaState = 'loading';
  getGraphFile('Panel/prasowka.json').then(j => {
    if (j == null) { prasowkaState = 'missing'; } else { PRASOWKA = {}; Object.keys(j).forEach(k => PRASOWKA[lc(k)] = j[k]); prasowkaState = 'loaded'; }
    render();
  }).catch(() => { prasowkaState = 'missing'; render(); });
}
VIEWS.mklienci = () => {
  loadPrasowka();
  const S = ST.mkl, who = S.who === 'me' ? ME.name : S.who;
  const L = aktywniKlienciList(who);
  const owners = [...new Set(DB.comp.map(c => c.opiekun).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const contactCell = x => {
    const d = x.lastInd ? x.lastInd.data : null, days = d ? Math.round((TODAY - d) / 864e5) : null;
    const color = d == null ? 'c-red' : days <= 30 ? 'c-ok' : days <= 90 ? 'c-amb' : 'c-red';
    const chip = `<span class="chip ${color}">${d ? `${dpl(d)} · ${days} dni temu` : 'brak'}</span>`;
    const detail = x.lastInd ? `<div style="font-size:11px;color:#9CA3AF">${esc(x.lastInd.rodzaj || '')}${x.lastInd.creator ? ' · ' + esc(x.lastInd.creator) : ''}${x.lastInd.osoba ? ' → ' + esc(x.lastInd.osoba) : ''}${x.lastInd.text ? '<br>' + esc(x.lastInd.text.slice(0, 140)) : ''}</div>`
      : `<div style="font-size:11px;color:#9CA3AF">W CRM nie ma żadnej indywidualnej notatki – tylko wysyłki</div>`;
    const mass = x.lastMass ? `<div style="font-size:11px;color:#9CA3AF">Ostatnia wysyłka: ${dpl(x.lastMass.data)} (${esc((x.lastMass.text || '').slice(0, 50))})</div>` : '';
    return chip + detail + mass;
  };
  const prasowkaCell = x => {
    if (prasowkaState === 'idle' || prasowkaState === 'loading') return '<span style="color:#9CA3AF">Wczytywanie…</span>';
    if (prasowkaState === 'missing') return '<span style="color:#9CA3AF">Prasówka jeszcze nie zebrana.</span>';
    const p = PRASOWKA[x.c.guid];
    if (!p) return '<span style="color:#9CA3AF">Brak świeżych informacji w publicznych źródłach.</span>';
    const news = (p.newsy || []).map(n => `<div style="margin-bottom:4px"><span style="color:#9CA3AF">${esc(n.data || '')}${n.zrodlo ? ' · ' + esc(n.zrodlo) : ''}</span>${n.data && n.data < '2026-01-01' ? ' <span class="chip c-mut">starsza informacja</span>' : ''}<br>${n.link ? `<a class="lnk" href="${esc(n.link)}" target="_blank" rel="noopener">${esc(n.tytul || '(bez tytułu)')}</a>` : esc(n.tytul || '')}${n.streszczenie ? `<div style="font-size:11px;color:#6B7280">${esc(n.streszczenie)}</div>` : ''}</div>`).join('');
    const rek = (p.rekrutacje || []).length ? `<div style="font-size:11px"><b>Rekrutacje:</b> ${p.rekrutacje.map(esc).join('; ')}</div>` : '';
    const watek = p.watekDoRozmowy ? `<div style="font-size:11px;color:#5B6CDB"><b>Wątek do rozmowy:</b> ${esc(p.watekDoRozmowy)}</div>` : '';
    return (news || rek || watek) ? news + rek + watek : '<span style="color:#9CA3AF">Brak świeżych informacji w publicznych źródłach.</span>';
  };
  const cols = [
    { h: 'Klient', v: x => x.c.name, f: x => `${compLink(x.c.name, x.c.guid)}<div style="font-size:11px;color:#9CA3AF">${[x.c.miasto, x.c.branza, x.c.status1 !== 'Klient' ? x.c.status1 : ''].filter(Boolean).join(' · ')}</div>` },
    { h: 'TECS 12 mies.', key: 'tecsVal', num: 1, f: x => x.tecsVal ? `<b>${eur(x.tecsVal)}</b><div style="font-size:11px;color:#9CA3AF">${x.tecsEnd >= TODAY ? 'do ' + dpl(x.tecsEnd) : `<span style="color:#DC2626">skończył się ${dpl(x.tecsEnd)}</span>`}</div>` : '<span style="color:#9CA3AF">—</span>' },
    { h: 'NB wygrane 12 mies.', key: 'nbWonVal', num: 1, f: x => `${x.nbWonVal ? `<b>${eur(x.nbWonVal)}</b>` : '<span style="color:#9CA3AF">—</span>'}${x.nbWon.length || x.nbOpen.length ? `<div style="font-size:11px;color:#9CA3AF">${x.nbWon.length} szans${x.nbOpen.length ? ' · otwarte ' + eur(x.nbOpenVal) : ''}</div>` : ''}` },
    { h: 'Ostatni kontakt', v: x => x.lastInd ? x.lastInd.data : new Date(0), f: contactCell },
    { h: 'Prasówka', f: prasowkaCell },
  ];
  return `<div class="card panel">${ptitle('FIRMY', '#0D9488', '#E0F5F3', 'Moi klienci', `Aktywni klienci (TECS zamówiony lub NB wygrane w ostatnich 12 mies.) · ${L.length} firm`,
    `<select id="mklWho"><option value="me" ${S.who === 'me' ? 'selected' : ''}>Moi klienci (${esc(ME.name)})</option><option value="" ${S.who === '' ? 'selected' : ''}>Wszyscy</option>${owners.filter(o => o !== ME.name).map(o => `<option ${S.who === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
     ${ME.staff ? `<button class="btn" id="mklGen" title="Zapisuje pełną listę aktywnych klientów firmy do Panel/klienci.json — wejście dla osobnego zbierania prasówki">${svg('refresh')} Odśwież listę klientów (do prasówki)</button>` : ''}
     ${lastKlienciGen ? `<span style="font-size:11px;color:#9CA3AF">zapisano ${lastKlienciGen.toLocaleTimeString('pl-PL')}</span>` : ''}`)}
    <div class="kpis" style="grid-template-columns:repeat(3,1fr)">${kpi('Aktywni klienci', L.length)}${kpi('TECS 12 mies.', eur(sum(L, x => x.tecsVal)))}${kpi('NB wygrane 12 mies.', eur(sum(L, x => x.nbWonVal)))}</div>
    ${table('mkl', cols, L, { k: 3, asc: true }, { empty: 'Brak aktywnych klientów dla wybranego filtra' })}
    <div class="desc" style="margin-top:8px">„Ostatni kontakt” pomija masowe wysyłki (MESsenger, mailingi do wielu firm tego samego dnia) — pokazane osobno jako „Ostatnia wysyłka”. Kolor: zielony do 30 dni, żółty do 90, czerwony powyżej 90 dni albo brak kontaktu. „Wątek do rozmowy” to sugestia, nie informacja ze źródła.</div></div>`;
};
AFTER.mklienci = () => {
  $('#mklWho').onchange = e => { ST.mkl.who = e.target.value; render(); };
  const btn = $('#mklGen'); if (btn) btn.onclick = async () => {
    btn.disabled = true; btn.textContent = 'Zapisywanie…';
    try {
      const clients = aktywniKlienciList(null).map(x => ({ guid: x.c.guid, nazwa: x.c.name, opiekun: x.c.opiekun, miasto: x.c.miasto, branza: x.c.branza }));
      await putGraphFile('Panel/klienci.json', { generatedAt: new Date().toISOString(), generatedBy: ME.name, clients });
      lastKlienciGen = new Date(); toast(`Zapisano listę klientów do prasówki (${clients.length})`);
    } catch (e) { toast('Nie udało się zapisać: ' + e.message); }
    render();
  };
};
/* --- modal notatki po follow-upie --- */
function noteModal(src) {
  const st = { rodzaj: '', dni: 0, contactGuid: '', q: '' };
  const rodz = DB.rodzaje;
  const contacts = src.guid ? DB.contacts.filter(k => k.compGuid === lc(src.guid)).sort((a, b) => (a.name || '').localeCompare(b.name || '', 'pl')) : [];
  const hasPanel = contacts.length > 0;
  const cinit = n => (n || '').trim().split(/\s+/).map(w => w[0]).filter(Boolean).slice(0, 2).join('').toUpperCase();
  const m = $('#modal'); m.hidden = false;
  let check = () => {};
  const renderList = () => {
    const q = lc(st.q);
    const filtered = contacts.filter(k => !q || lc(k.name).includes(q));
    $('#mCList').innerHTML = filtered.length ? filtered.map(k => `<div class="citem ${st.contactGuid === k.guid ? 'sel' : ''}" data-c="${esc(k.guid)}"><div class="av">${esc(cinit(k.name))}</div><div class="cinfo"><div class="cname">${esc(k.name || k.mail || '—')}</div><div class="csub">${esc(k.stan || k.tel || k.mail || '')}</div></div></div>`).join('') : '<div class="empty" style="padding:10px 0">Brak osób</div>';
    $('#mCList').querySelectorAll('[data-c]').forEach(el => el.onclick = () => {
      const g = el.dataset.c, k = contacts.find(c => c.guid === g);
      st.contactGuid = g; $('#mOsoba').value = k ? (k.name || k.mail || '') : '';
      renderList(); check();
    });
  };
  const draw = () => {
    const quick = [['Telefon', 'telefon'], ['Oferta', 'oferta'], ['Demo', 'demo']];
    const sideHtml = hasPanel ? `<div class="mside"><div class="tt">Osoby z firmy</div>
        <input type="search" id="mCQ" placeholder="Szukaj osoby…" value="${esc(st.q)}">
        <div class="clist" id="mCList"></div></div>` : '';
    m.innerHTML = `<div class="mbox ${hasPanel ? 'wide' : ''}"><div class="mh"><div class="ic" style="width:36px;height:36px;border-radius:8px;background:#FEF3E2;display:flex;align-items:center;justify-content:center">${svg('note', '#D97706')}</div>
      <div style="flex:1"><div style="font-weight:600;font-size:15px">${esc(src.firma || 'Notatka')}</div><div class="sub" style="font-size:11.5px;color:#6B7280">${src.id ? 'Nowa notatka po follow-upie' : (src.oppName ? 'Nowa notatka do szansy ' + esc(src.oppName) : 'Nowa notatka')} · ${esc(src.osoba || '—')}${src.tel ? ' · ' + esc(src.tel) : ''}</div></div>
      <button class="btn gray" id="mClose" title="Zamknij">${svg('x')}</button></div>
      <div class="mbody" style="margin-top:12px"><div class="mmain">
      <div class="fgrid" style="margin-top:0"><label>Data wydarzenia<input type="date" id="mData" value="${ds(TODAY)}"></label>
      <label>Osoba<input type="text" id="mOsoba" value="${esc(src.osoba)}" placeholder="${hasPanel ? 'wybierz z listy albo wpisz' : ''}"></label>
      <label>Rodzaj kontaktu *<select id="mRodz"><option value="">Wybierz rodzaj</option>${rodz.map(r => `<option value="${r.id}" ${lc(r.name).startsWith(st.rodzaj) && st.rodzaj ? 'selected' : ''}>${esc(r.name)}</option>`).join('')}</select></label></div>
      <label class="fl" style="margin-top:12px">Notatka *<textarea id="mTxt" rows="6" placeholder="Co ustaliliście?"></textarea></label>
      <div class="sec">KOLEJNY FOLLOW-UP</div>
      <div class="fgrid" style="margin-top:6px"><label style="flex-direction:row;align-items:center;gap:8px"><input type="checkbox" id="mFu" ${st.dni ? 'checked' : ''}> ustaw follow-up</label>
      <label>Data follow-upu<input type="date" id="mFuD" value="${st.dni ? ds(addDays(TODAY, st.dni)) : ''}"></label>
      <label style="flex-direction:row;align-items:center;gap:8px;${src.id ? '' : 'visibility:hidden'}"><input type="checkbox" id="mClosePrev" ${src.id ? 'checked' : ''}> poprzedni follow-up: oznacz jako zrobiony</label></div>
      <div class="desc" style="margin-top:12px">Szybki wybór: rodzaj kontaktu + termin kolejnego follow-upu</div>
      ${quick.map(([l, k]) => `<div class="qrow"><b>${l}</b>${[[7,'7 dni'],[14,'14 dni'],[21,'21 dni'],[28,'28 dni'],[56,'2 miesiące']].map(([d, t]) => `<button class="btn ${st.rodzaj === k && st.dni === d ? 'sel' : ''}" data-q="${k}|${d}">${t}</button>`).join('')}</div>`).join('')}
      <div class="mfoot"><span id="mMiss" style="font-size:12.5px"></span><span style="flex:1"></span><button class="btn gray" id="mCancel" style="height:38px;width:110px;justify-content:center">Anuluj</button><button class="btn pri" id="mSave" style="height:38px;padding:0 20px">Zapisz notatkę</button></div></div>${sideHtml}</div></div>`;
    const txt = m.querySelector('#mTxt'); if (draw._txt) txt.value = draw._txt;
    if (hasPanel) renderList();
    check = () => { const miss = []; if (!$('#mRodz').value) miss.push('rodzaj'); if (!txt.value.trim()) miss.push('notatka'); if ($('#mFu').checked && !$('#mFuD').value) miss.push('data follow-upu');
      $('#mMiss').textContent = miss.length ? 'Uzupełnij: ' + miss.join(', ') : 'Gotowe do zapisu'; $('#mMiss').style.color = miss.length ? '#D97706' : '#16A34A'; $('#mSave').disabled = !!miss.length; };
    m.querySelectorAll('input,select,textarea').forEach(el => el.oninput = el.onchange = check); check();
    $('#mOsoba').oninput = () => { st.contactGuid = ''; if (hasPanel) renderList(); check(); };
    if (hasPanel) $('#mCQ').oninput = () => { st.q = $('#mCQ').value; renderList(); };
    m.querySelectorAll('[data-q]').forEach(b => b.onclick = () => { const [k, d] = b.dataset.q.split('|'); st.rodzaj = k; st.dni = +d; draw._txt = txt.value; draw(); });
    $('#mClose').onclick = $('#mCancel').onclick = () => { m.hidden = true; m.innerHTML = ''; };
    $('#mSave').onclick = async () => {
      const r = rodz.find(x => String(x.id) === $('#mRodz').value), fuOn = $('#mFu').checked, fuD = fuOn ? toD($('#mFuD').value + 'T12:00:00') : null, d = toD($('#mData').value + 'T12:00:00') || TODAY;
      const f = { Firma: src.firma, IdentyfikatorCompanies: src.raw.IdentyfikatorCompanies || '', IdentyfikatorContact: st.contactGuid || src.contact || '', Opps_ID: src.raw.Opps_ID || '', Etap: src.etap, EtapProspecting: src.etapP, Telefon: src.tel,
        Osoba: $('#mOsoba').value, TypeLookupId: String(r.id), Rodzaj1: r.name, Data: isoNoon(d), Totatka: txt.value, DodajFollowUp: fuOn, FollowUpStatus: false, Creator: ME.name };
      if (fuD) f.Follow_up = isoNoon(fuD);
      Object.keys(f).forEach(k => (f[k] === '' || f[k] == null) && delete f[k]);
      $('#mSave').disabled = true;
      try {
        const res = await createItem('Notes', f);
        DB.notes.push({ id: res.id, firma: src.firma, guid: src.guid, osoba: f.Osoba, rodzaj: r.name, typeId: r.id, text: f.Totatka, data: d, fu: fuD, fuDone: false, creator: ME.name, tel: src.tel, calls: 0, opps: src.opps, contact: f.IdentyfikatorContact || '', etap: src.etap, etapP: src.etapP, raw: f });
        if ($('#mClosePrev').checked && src.id) { await patchItem('Notes', src.id, { FollowUpStatus: true }); src.fuDone = true; }
        m.hidden = true; m.innerHTML = ''; toast('Notatka zapisana' + (fuD ? ' – follow-up ' + dpl(fuD) : ''), 'ok'); render();
      } catch (e) { $('#mSave').disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); }
    };
  };
  draw();
}
/* --- Aktywności --- */
const AKT_K = [['Wszystkie', null, 'list', '#5B6CDB', '#EEF0FC'], ['Telefony', 'telefon', 'phone', '#2F6FD6', '#E8F0FD'], ['Online', 'spotkanie online', 'DASHBOARD', '#7C3AED', '#F1EAFE'], ['Spotkania F2F', 'spotkanie f2f', 'users', '#16A34A', '#E6F6EE'], ['Oferty', 'oferta', 'box', '#D97706', '#FEF3E2'], ['Demo', 'demo', 'target', '#0D9488', '#E0F5F3']];
const aktBase = () => DB.notes.filter(n => n.data && n.data >= ST.akt.od && n.data <= ST.akt.do);
VIEWS.akt = () => {
  const base = aktBase(), A = ST.akt;
  const L = base.filter(n => (!A.h || n.creator === A.h) && (!A.r || n.rodzaj === A.r) && (!A.f || n.firma === A.f));
  const uniq = k => [...new Set(base.map(n => n[k]).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const b = fyBase(), isR = (o, d) => +A.od === +o && +A.do === +d;
  const pm = new Date(TODAY.getFullYear(), TODAY.getMonth() - 1, 1), pmE = new Date(TODAY.getFullYear(), TODAY.getMonth(), 0);
  const quick = [['Ten mies.', new Date(TODAY.getFullYear(), TODAY.getMonth(), 1), TODAY], ['Poprz. mies.', pm, pmE], ...[1,2,3,4].map(q => ['Q' + q, ...qBounds(b, q)]), ['Rok FY', new Date(b, 10, 1), new Date(b+1, 9, 31)]];
  const cnt = p => p == null ? L.length : L.filter(n => lc(n.rodzaj).startsWith(p)).length;
  const groups = [...new Set(L.map(n => n.creator))].map(c => { const x = L.filter(n => n.creator === c); return { c, n: x.length, r: AKT_K.slice(1).map(k => x.filter(n => lc(n.rodzaj).startsWith(k[1])).length) }; }).sort((a, b) => b.n - a.n);
  const cols = [{ h: 'Data', key: 'data', f: n => dpl(n.data) }, { h: 'Handlowiec', key: 'creator' }, { h: 'Rodzaj', key: 'rodzaj', f: n => `<span class="chip c-br">${esc(n.rodzaj || '—')}</span>` },
    { h: 'Firma', key: 'firma', f: n => compLink(n.firma, n.guid) }, { h: 'Notatka', key: 'text', f: n => `<span title="${esc(n.text)}" style="color:#6B7280">${esc(String(n.text).replace(/\n/g, ' ').slice(0, 140))}</span>` }];
  return `<div class="card panel">${ptitle('activity', '#2F6FD6', '#E8F0FD', 'Aktywności', `${dpl(A.od)} – ${dpl(A.do)} · ${L.length} wpisów`)}
    <div class="filters" style="border:0;padding:0;margin-bottom:10px">
    <select id="aH"><option value="">Handlowiec</option>${uniq('creator').map(x => `<option ${x === A.h ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>
    <select id="aR"><option value="">Rodzaj</option>${uniq('rodzaj').map(x => `<option ${x === A.r ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>
    <input type="search" id="aF" list="aFL" placeholder="Firma" value="${esc(A.f)}"><datalist id="aFL">${uniq('firma').map(x => `<option value="${esc(x)}">`).join('')}</datalist>
    <input type="date" id="aOd" value="${ds(A.od)}"><input type="date" id="aDo" value="${ds(A.do)}">
    ${quick.map(([l, o, d], i) => `<button class="btn ${isR(o, d) ? 'sel' : 'gray'}" data-qa="${i}" title="${l.startsWith('Q') ? 'Kwartał fiskalny ' + l + ' (rok XI–X)' : ''}">${l}</button>`).join('')}</div>
    <div class="kpis" style="grid-template-columns:repeat(6,1fr)">${AKT_K.map(k => kpi(k[0], cnt(k[1]), '', k[2], k[3], k[4])).join('')}</div>
    <div class="grid2" style="grid-template-columns:7fr 3fr"><div>${table('akt', cols, L, { k: 0, asc: false }, { empty: 'Brak aktywności dla wybranych filtrów' })}</div>
    <div style="background:#F8F9FB;border-radius:12px;padding:12px"><div style="font-weight:600;margin-bottom:8px">Podsumowanie wg handlowca</div>
    ${groups.map(g => `<div style="background:#fff;border:1px solid #E5E7EB;border-radius:8px;padding:8px 10px;margin-bottom:6px;display:flex;gap:10px;align-items:center"><div class="av" style="width:32px;height:32px;flex-basis:32px">${initials(g.c)}</div>
      <div style="flex:1"><div style="display:flex;justify-content:space-between"><b style="font-size:13px">${esc(g.c || '—')}</b><b style="color:#5B6CDB;font-size:15px">${g.n}</b></div><div style="font-size:11px;color:#6B7280">Tel ${g.r[0]} · Online ${g.r[1]} · F2F ${g.r[2]} · Oferty ${g.r[3]} · Demo ${g.r[4]}</div></div></div>`).join('') || '<div class="empty">—</div>'}</div></div></div>`;
};
AFTER.akt = () => {
  const A = ST.akt; $('#aH').onchange = e => { A.h = e.target.value; render(); }; $('#aR').onchange = e => { A.r = e.target.value; render(); }; $('#aF').onchange = e => { A.f = e.target.value; render(); };
  $('#aOd').onchange = e => { A.od = toD(e.target.value + 'T12:00') || A.od; render(); }; $('#aDo').onchange = e => { A.do = toD(e.target.value + 'T12:00') || A.do; render(); };
  const b = fyBase(), pm = new Date(TODAY.getFullYear(), TODAY.getMonth() - 1, 1), pmE = new Date(TODAY.getFullYear(), TODAY.getMonth(), 0);
  const q = [[new Date(TODAY.getFullYear(), TODAY.getMonth(), 1), TODAY], [pm, pmE], ...[1,2,3,4].map(i => qBounds(b, i)), [new Date(b, 10, 1), new Date(b+1, 9, 31)]];
  document.querySelectorAll('[data-qa]').forEach(x => x.onclick = () => { [A.od, A.do] = q[+x.dataset.qa]; render(); });
};
/* --- Raport sprzedaży --- */
VIEWS.sprz = () => {
  const R = ST.rs, b = fyBase();
  const inR = d => (!R.od || (d && d >= R.od)) && (!R.do || (d && d <= R.do));
  const qBtns = R.tryb === 'tp' ? '' : `<input type="date" id="rOd" value="${ds(R.od)}"><input type="date" id="rDo" value="${ds(R.do)}">${[1,2,3,4].map(q => { const [o, d] = qBounds(b, q); return `<button class="btn ${R.od && +R.od === +o && +R.do === +d ? 'sel' : 'gray'}" data-rq="${q}">Q${q}</button>`; }).join('')}<button class="btn ${!R.od && !R.do ? 'sel' : 'gray'}" data-rq="0">Wszystko</button><button class="btn" id="rSort">${svg('sort')} ${R.desc ? 'Najnowsze najpierw' : 'Najstarsze najpierw'}</button>`;
  const head = ptitle('OPPSY', '#16A34A', '#E6F6EE', 'Raport sprzedaży', { tecs: 'TECSy wg końca okresu', tp: 'Licencje w TECS / Tech Pool' }[R.tryb] || 'Szanse wg daty zamknięcia',
    `<div class="seg" id="rTryb">${[['szanse','Szanse'],['tecs','TECSy'],['tp','Licencje Tech Pool']].map(([k, l]) => `<button class="${R.tryb === k ? 'on' : ''}" data-v="${k}">${l}</button>`).join('')}</div>${qBtns}`);
  const sel = (id, ph, vals, cur) => `<select id="${id}"><option value="">${ph}</option>${vals.map(v => `<option ${v === cur ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>`;
  const uniq = (a, f) => [...new Set(a.map(f).filter(Boolean))].sort((x, y) => x.localeCompare(y, 'pl'));
  if (R.tryb === 'szanse') {
    const base = DB.sales.filter(o => (!R.od && !R.do) || inR(o.closedWin));
    const L = base.filter(o => (!R.h || o.creator === R.h) && (!R.f || o.comp === R.f) && (!R.r || o.rodz === R.r) && (!R.t || o.typ === R.t) && (!R.s || o.status1 === R.s));
    const cols = [{ h: 'Firma', key: 'comp', f: o => `${saleLink(o)} <b>${esc(o.comp)}</b>` }, { h: 'Rodzaj', key: 'rodz' }, { h: 'Typ', key: 'typ' }, { h: 'Wartość', key: 'eur', num: 1, f: o => `<b>${eur(o.eur)}</b>` }, { h: 'Marża MESco', key: 'marza', num: 1, f: o => `<span style="color:#5B6CDB">${eur(o.marza)}</span>` },
      { h: 'Premia Q', key: 'premQ', num: 1, f: o => eur(o.premQ) }, { h: 'Premia R', key: 'premR', num: 1, f: o => eur(o.premR) }, { h: 'Zamknięcie', key: 'closedWin', f: o => dpl(o.closedWin) },
      { h: 'Status', key: 'status1', f: o => `<b style="color:${o.status1 === 'Zamknięty wygrany' ? '#16A34A' : o.status1 === 'Zamknięty przegrany' ? '#DC2626' : '#5B6CDB'}">${esc(o.status1)}</b>` }, { h: 'Handlowiec', key: 'creator' },
      { h: '', v: () => 0, f: o => `<button class="btn" data-ts="${o.id}" title="Oś czasu szansy">${svg('clock')}</button>` }];
    return `<div class="card panel">${head}<div class="filters" style="border:0;padding:0;margin-bottom:10px">${sel('rH', 'Handlowiec', uniq(base, o => o.creator), R.h)}${sel('rF', 'Firma', uniq(base, o => o.comp), R.f)}${sel('rR', 'Rodzaj biznesu', uniq(base, o => o.rodz), R.r)}${sel('rT', 'Typ biznesu', uniq(base, o => o.typ), R.t)}${sel('rS', 'Status', uniq(base, o => o.status1), R.s)}</div>
      <div class="kpis" style="grid-template-columns:repeat(5,1fr)">${kpi('Liczba szans', L.length)}${kpi('Wartość', `<span style="color:#16A34A">${eur(sum(L, o => o.eur))}</span>`)}${kpi('Marża MESco', `<span style="color:#5B6CDB">${eur(sum(L, o => o.marza))}</span>`)}${kpi('Do premii Q', `<span style="color:#D97706">${eur(sum(L, o => o.premQ))}</span>`)}${kpi('Do premii R', `<span style="color:#7C3AED">${eur(sum(L, o => o.premR))}</span>`)}</div>
      ${table('rsz', cols, L, { k: 7, asc: !R.desc })}</div>`;
  }
  if (R.tryb === 'tecs') {
    const base = DB.tecs.filter(o => inR(o.end));
    const L = base.filter(o => (!R.to || o.owner === R.to) && (!R.te || o.stage === R.te) && (!R.tf || o.comp === R.tf));
    const W = o => o.wart || 0;
    const cols = [{ h: 'Firma', key: 'comp', f: o => `${tecsLink(o)} <b title="${esc(o.name)}">${esc(o.comp)}</b>` }, { h: 'Początek', key: 'start', f: o => dpl(o.start) }, { h: 'Koniec', key: 'end', f: o => dpl(o.end) }, { h: 'Wartość', v: W, num: 1, f: o => `<b>${eur(W(o))}</b>` },
      { h: 'NTA 67%', v: W, num: 1, f: o => `<span style="color:#5B6CDB">${eur(W(o) * .67)}</span>` }, { h: 'NTM 33%', v: W, num: 1, f: o => eur(W(o) * .33) }, { h: 'Etap', key: 'stage', f: o => stageChip(o.stage) }, { h: 'Opiekun', key: 'owner' }];
    return `<div class="card panel">${head}<div class="filters" style="border:0;padding:0;margin-bottom:10px">${sel('rTo', 'Opiekun', uniq(base, o => o.owner), R.to)}${sel('rTe', 'Etap', uniq(base, o => o.stage), R.te)}${sel('rTf', 'Firma', uniq(base, o => o.comp), R.tf)}</div>
      <div class="kpis" style="grid-template-columns:repeat(4,1fr)">${kpi('Liczba TECSów', L.length)}${kpi('Wartość TECS', `<span style="color:#16A34A">${eur(sum(L, W))}</span>`)}${kpi('Wartość NTA (67%)', `<span style="color:#5B6CDB">${eur(sum(L, W) * .67)}</span>`)}${kpi('Wartość NTM (33%)', `<span style="color:#D97706">${eur(sum(L, W) * .33)}</span>`)}</div>
      ${table('rte', cols, L, { k: 2, asc: !R.desc })}</div>`;
  }
  const L = DB.tecsLines.filter(l => (!R.pf || l.firma === R.pf) && (!R.pl || l.prod === R.pl) && (!R.onlyTP || l.tp));
  const cols = [{ h: 'Firma', key: 'firma', f: l => `<b>${esc(l.firma)}</b>` }, { h: 'Licencja / produkt', key: 'prod' }, { h: 'Początek', key: 'start', f: l => dpl(l.start) }, { h: 'Koniec', key: 'end', f: l => dpl(l.end) },
    { h: 'Tech Pool', v: l => l.tp ? 1 : 0, f: l => l.tp ? '<span class="chip c-vio">Tech Pool</span>' : '' }, { h: 'Wartość TP', key: 'tpValue', num: 1, f: l => `<b>${eur(l.tpValue)}</b>` }];
  return `<div class="card panel">${head}<div class="filters" style="border:0;padding:0;margin-bottom:10px">${sel('rPf', 'Firma', uniq(DB.tecsLines, l => l.firma), R.pf)}${sel('rPl', 'Licencja', uniq(DB.tecsLines, l => l.prod), R.pl)}
    <div class="seg" id="rTP"><button class="${!R.onlyTP ? 'on' : ''}" data-v="0">Wszystkie</button><button class="${R.onlyTP ? 'on' : ''}" data-v="1">Tylko Tech Pool</button></div></div>
    <div class="kpis" style="grid-template-columns:1fr 1fr">${kpi('Pozycji licencji', L.length)}${kpi('Wartość Tech Pool', `<span style="color:#16A34A">${eur(sum(L, l => l.tpValue))}</span>`)}</div>${table('rtp', cols, L, { k: 0, asc: true })}</div>`;
};
AFTER.sprz = () => {
  const R = ST.rs, on = (id, k) => { const el = $('#' + id); if (el) el.onchange = e => { R[k] = e.target.value; render(); }; };
  document.querySelectorAll('#rTryb button').forEach(b => b.onclick = () => { R.tryb = b.dataset.v; render(); });
  [['rH','h'],['rF','f'],['rR','r'],['rT','t'],['rS','s'],['rTo','to'],['rTe','te'],['rTf','tf'],['rPf','pf'],['rPl','pl']].forEach(([i, k]) => on(i, k));
  if ($('#rOd')) { $('#rOd').onchange = e => { R.od = toD(e.target.value + 'T12:00'); render(); }; $('#rDo').onchange = e => { R.do = toD(e.target.value + 'T12:00'); render(); }; }
  document.querySelectorAll('[data-rq]').forEach(b => b.onclick = () => { const q = +b.dataset.rq; if (!q) { R.od = R.do = null; } else [R.od, R.do] = qBounds(fyBase(), q); render(); });
  if ($('#rSort')) $('#rSort').onclick = () => { R.desc = !R.desc; delete ST.sort.rsz; delete ST.sort.rte; render(); };
  document.querySelectorAll('#rTP button').forEach(b => b.onclick = () => { R.onlyTP = b.dataset.v === '1'; render(); });
  document.querySelectorAll('[data-ts]').forEach(b => b.onclick = () => oppTimelineModal(+b.dataset.ts));
};
/* --- Oś czasu szansy (otwarcie → zamknięcie, ścieżka etapów z notatek, interakcje) --- */
function oppTimelineModal(id) {
  const x = DB.sales.find(o => o.id === id); if (!x) return;
  const notes = DB.notes.filter(n => n.opps === x.guid).sort((a, b) => (a.data || 0) - (b.data || 0));
  const open = x.openD, stop = x.closedWin || null, end = stop || TODAY;
  const days = open ? Math.round((end - open) / 864e5) : null;
  const path = []; notes.forEach(n => { if (n.etap && (!path.length || path[path.length - 1].etap !== n.etap)) path.push({ etap: n.etap, data: n.data }); });
  const counts = {}; notes.forEach(n => { const k = n.rodzaj || 'inne'; counts[k] = (counts[k] || 0) + 1; });
  const countsArr = Object.entries(counts).sort((a, b) => b[1] - a[1]);
  const { close } = openModal(`${mHead('clock', '#16A34A', '#E6F6EE', 'Oś czasu szansy', esc(x.comp + ' — ' + x.name))}
    <div class="kpis" style="grid-template-columns:repeat(3,1fr)">${kpi('Otwarcie', open ? dpl(open) : '—')}${kpi(stop ? 'Zamknięcie' : 'Otwarta od', stop ? dpl(stop) : (open ? Math.round((TODAY - open) / 864e5) + ' dni temu' : '—'))}${kpi('Czas cyklu', days != null ? days + ' dni' : '—')}</div>
    <div style="margin:14px 0"><div style="font-weight:600;font-size:12.5px;margin-bottom:6px">Ścieżka etapów (wg notatek)</div>
      ${path.length ? `<div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center">${path.map((p, i) => `${i ? '<span style="color:#9CA3AF">→</span>' : ''}<span class="chip c-br" title="${dpl(p.data)}">${esc(p.etap)}</span>`).join('')}</div>` : '<div class="empty">Brak zapisanych etapów w notatkach</div>'}
      <div class="desc" style="margin-top:6px">Przybliżona ścieżka na podstawie pola „Etap” w notatkach — nie jest to pełny log zmian etapu.</div></div>
    <div style="margin-bottom:14px"><div style="font-weight:600;font-size:12.5px;margin-bottom:6px">Interakcje (${notes.length})</div>
      ${countsArr.length ? `<div style="display:flex;flex-wrap:wrap;gap:6px">${countsArr.map(([r, n]) => `<span class="chip c-mut">${esc(r)}: <b>${n}</b></span>`).join('')}</div>` : '<div class="empty">Brak notatek</div>'}</div>
    <div class="mfoot"><a class="btn" id="tlGoto" href="#oppsy/opp/${x.id}">${svg('ext')} Otwórz pełną kartę szansy</a><span style="flex:1"></span><button class="btn pri" data-close style="height:36px;padding:0 20px">Zamknij</button></div>`, 560);
  $('#tlGoto').onclick = close;
}
/* --- Godziny --- */
VIEWS.godz = () => {
  const H = ST.hg, base = DB.comp;
  const L = base.filter(c => (H.pre ? c.presh : c.tecsh) > 0 && (H.all ? (c.name !== 'MESco' && (!H.op || c.creator === H.op)) : c.creator === ME.name) && (!H.st || c.status1 === H.st))
    .map(c => ({ ...c, godz: H.pre ? c.presh : c.tecsh })).sort((a, b) => b.godz - a.godz);
  const max = Math.max(1, ...L.map(c => c.godz)), color = H.pre ? '#7C3AED' : '#5B6CDB';
  const uniq = f => [...new Set(base.map(f).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  return `<div class="card panel">${ptitle('bars', '#7C3AED', '#F1EAFE', 'Zużycie godzin', `${H.pre ? 'PreSales' : 'TECS'} · razem ${fmt(sum(L, c => c.godz))} h · ${L.length} firm`,
    `<div class="seg" id="hP"><button class="${!H.pre ? 'on' : ''}" data-v="0">TECS</button><button class="${H.pre ? 'on' : ''}" data-v="1">PreSales</button></div>
     <div class="seg" id="hW"><button class="${!H.all ? 'on' : ''}" data-v="0">Moje</button><button class="${H.all ? 'on' : ''}" data-v="1">Wszystkie</button></div>
     <select id="hSt"><option value="">Status klienta</option>${uniq(c => c.status1).map(s => `<option ${s === H.st ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>
     ${H.all ? `<select id="hOp"><option value="">Opiekun</option>${uniq(c => c.creator).map(s => `<option ${s === H.op ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>` : ''}`)}
    ${L.length ? L.map(c => `<div class="hrow" title="TECS: ${c.tecsh} h · PreSales: ${c.presh} h"><div class="n">${compLink(c.name, c.guid)}</div><div class="track"><div style="width:${Math.max(.6, c.godz / max * 100)}%;background:${color}"></div></div><b style="font-size:12.5px">${c.godz.toLocaleString('pl-PL')} h</b></div>`).join('') : '<div class="empty">Brak godzin dla wybranych filtrów</div>'}</div>`;
};
AFTER.godz = () => { const H = ST.hg; document.querySelectorAll('#hP button').forEach(b => b.onclick = () => { H.pre = b.dataset.v === '1'; render(); }); document.querySelectorAll('#hW button').forEach(b => b.onclick = () => { H.all = b.dataset.v === '1'; render(); });
  $('#hSt').onchange = e => { H.st = e.target.value; render(); }; if ($('#hOp')) $('#hOp').onchange = e => { H.op = e.target.value; render(); }; };
/* --- Bilans firm --- */
const zuzycie = c => c.marza > 0 ? Math.round((c.wartTECS + c.szkA + c.szkB) / c.marza * 100) : 0;
VIEWS.firmy = () => {
  const D = ST.df, base = D.op ? DB.comp.filter(c => c.creator === D.op) : D.all ? DB.comp.filter(c => c.name !== 'MESco') : DB.comp.filter(c => c.creator === ME.name);
  const L = base.filter(c => (!D.st || c.status1 === D.st) && (!D.f || c.name === D.f)).sort((a, b) => a.name.localeCompare(b.name, 'pl'));
  const uniq = f => [...new Set(DB.comp.map(f).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const salesBy = {}; DB.sales.forEach(s => { (salesBy[s.compGuid] = salesBy[s.compGuid] || []).push(s); });
  const notesBy = {}; DB.notes.forEach(n => { if (n.guid) (notesBy[n.guid] = notesBy[n.guid] || []).push(n); });
  const tile = (lab, val, sub, c) => `<div class="kpi strip" style="--c:${c};flex-direction:column;align-items:flex-start;gap:0;padding-left:16px"><div class="lab">${lab}</div><div class="val" style="color:${c};font-size:16px">${val}</div><div class="s">${sub}</div></div>`;
  const card = c => { const ss = salesBy[c.guid] || [], ns = notesBy[c.guid] || [], z = zuzycie(c), bil = c.marza - c.szkA - c.szkB - c.wartTECS;
    const g = st => ss.filter(s => s.status1 === st), cn = p => ns.filter(n => lc(n.rodzaj).startsWith(p)).length;
    return `<div class="bil"><div class="h"><div class="av" title="${esc(c.opiekun)}">${initials(c.opiekun)}</div><div style="flex:1;min-width:260px"><div><span style="font-size:14px">${compLink(c.name, c.guid)}</span> ${c.status1 ? `<span class="chip c-mut">${esc(c.status1)}</span>` : ''}</div>
      <div style="font-size:12px;color:#6B7280">TECS: ${c.tecsh} h · PreSales: ${c.presh} h</div><div style="font-size:12px;color:#374151;margin-top:2px">Aktywności: 📞 ${cn('telefon')}  🖥 ${cn('spotkanie online')}  🤝 ${cn('spotkanie f2f')}  🖱 ${cn('demo')}  💰 ${cn('oferta')}</div></div>
      <div style="width:250px"><div style="text-align:right;font-weight:600;font-size:12.5px;color:${bil < 0 ? '#DC2626' : '#16A34A'}">Poziom zużycia TECSu: ${z} %</div><div class="track" style="margin-top:6px"><div style="width:${Math.max(2, Math.min(z, 100))}%;background:${z > 100 ? '#DC2626' : z > 75 ? '#D97706' : '#16A34A'}"></div></div></div>
      ${ME.staff ? `<button class="btn" data-przelicz="${c.id}">${svg('refresh')} Przelicz</button>` : ''}<a class="btn" href="#firmy/karta/${c.id}">${svg('FIRMY')} Karta firmy</a></div>
      <div class="tiles">${tile('Aktywne oppsy', eur(sum(g('Aktywny'), s => s.eur)), g('Aktywny').length + ' szt.', '#5B6CDB')}${tile('Wygrane oppsy', eur(sum(g('Zamknięty wygrany'), s => s.eur)), g('Zamknięty wygrany').length + ' szt.', '#16A34A')}
      ${tile('Przegrane oppsy', eur(sum(g('Zamknięty przegrany'), s => s.eur)), g('Zamknięty przegrany').length + ' szt.', '#DC2626')}${tile('Koszt TECSu', eur(c.wartTECS), `(TECS + PreSales) × ${CFG.stawkaGodzinowa} €`, '#DC2626')}
      ${tile('Szkolenia gratis', eur(c.szkA + c.szkB), 'ostatnie 12 mies.', '#DC2626')}${tile('Marża MESco za TECS', eur(c.marza), '33% aktywnych TECS', '#16A34A')}${tile('Bilans', eur(bil), bil < 0 ? 'strata' : 'zysk', bil < 0 ? '#DC2626' : '#16A34A')}</div></div>`; };
  return `<div class="card panel">${ptitle('FIRMY', '#0D9488', '#E0F5F3', 'Bilans firm', `${L.length} firm · koszty TECS i szkoleń vs marża MESco`,
    `<div class="seg" id="fW"><button class="${!D.all ? 'on' : ''}" data-v="0">Moje</button><button class="${D.all ? 'on' : ''}" data-v="1">Wszystkie</button></div>
     <select id="fOp"><option value="">Opiekun</option>${uniq(c => c.creator).map(s => `<option ${s === D.op ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>
     <select id="fSt"><option value="">Status</option>${uniq(c => c.status1).map(s => `<option ${s === D.st ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>
     <input type="search" id="fF" list="fFL" placeholder="Firma" value="${esc(D.f)}"><datalist id="fFL">${uniq(c => c.name).map(s => `<option value="${esc(s)}">`).join('')}</datalist>`)}
    ${L.length ? L.slice(0, D.lim).map(card).join('') + (L.length > D.lim ? `<div style="text-align:center"><button class="btn" id="fMore">Pokaż więcej (${L.length - D.lim})</button></div>` : '') : '<div class="empty">Brak firm dla wybranych filtrów</div>'}</div>`;
};
AFTER.firmy = () => {
  const D = ST.df; document.querySelectorAll('#fW button').forEach(b => b.onclick = () => { D.all = b.dataset.v === '1'; D.lim = 60; render(); });
  $('#fOp').onchange = e => { D.op = e.target.value; render(); }; $('#fSt').onchange = e => { D.st = e.target.value; render(); }; $('#fF').onchange = e => { D.f = e.target.value; render(); };
  if ($('#fMore')) $('#fMore').onclick = () => { D.lim += 60; render(); };
  document.querySelectorAll('[data-przelicz]').forEach(b => b.onclick = async () => {
    const c = DB.comp.find(x => x.id === +b.dataset.przelicz); b.disabled = true;
    const szk = DB.szk[c.guid] || { A: 0, B: 0 };
    const marzaSuma = sum(DB.tecs.filter(t => t.compGuid === c.guid && t.end && t.end >= TODAY), t => t.wart);
    const v = { WartoscTECS: (c.tecsh + c.presh) * CFG.stawkaGodzinowa, MarzaTECS: marzaSuma * .33, SzkoleniaGratis: DB.kurs > 0 ? szk.A / DB.kurs : 0, SzkolenieGratis: DB.kurs > 0 ? szk.B / DB.kurs : 0 };
    try { await patchItem('Companies', c.id, Object.fromEntries(Object.entries(v).map(([k, x]) => [k, String(Math.round(x * 100) / 100)])));
      c.wartTECS = v.WartoscTECS; c.marza = v.MarzaTECS; c.szkA = v.SzkoleniaGratis; c.szkB = v.SzkolenieGratis; toast('Przeliczono bilans firmy ' + c.name, 'ok'); render(); }
    catch (e) { b.disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); }
  });
};

/* ================= TECS ================= */
const tCols = () => [{ h: 'Szansa', key: 'id', f: tecsLink }, { h: 'Firma', key: 'comp', f: o => `<span data-gocomp="${esc(o.comp)}" data-mod="tecs" data-tab="otwarte" class="lnk" style="font-weight:500">${esc(o.comp)}</span>` }, { h: 'Opiekun', key: 'owner' }, { h: 'Etap', key: 'stage', f: o => stageChip(o.stage) },
  { h: 'Koniec TECS', key: 'end', f: o => `<span style="white-space:nowrap">${dpl(o.end)} <span style="color:#9CA3AF">${o.fq ? o.fq.label : ''}</span></span>` },
  { h: 'Wartość', key: 'value', num: 1, f: o => fmt(o.value) + (o.valSrc === 'pole' && o.value ? ' <span title="z pola Wartość — brak sumy oferty" style="color:#9CA3AF">*</span>' : '') }];
const tL = () => gf(DB.tecs).filter(o => !['demo','tp'].includes(o.grp));
VIEWS.przeglad = () => {
  const L = tL(), op = L.filter(o => o.grp === 'open'), won = L.filter(o => o.grp === 'won'), lost = L.filter(o => o.grp === 'lost'), late = op.filter(o => o.days != null && o.days < 0), q90 = op.filter(o => o.days != null && o.days >= 0 && o.days <= 90);
  const cl = won.length + lost.length, owners = [...new Set(L.map(o => o.owner))];
  const orows = owners.map(w => { const x = L.filter(o => o.owner === w), o1 = x.filter(o => o.grp === 'open'), w1 = x.filter(o => o.grp === 'won'), l1 = x.filter(o => o.grp === 'lost');
    return { w, n: o1.length, v: sum(o1, o => o.value), wv: sum(w1, o => o.value), wn: w1.length, lv: sum(l1, o => o.value), ln: l1.length, rate: (w1.length + l1.length) ? w1.length / (w1.length + l1.length) : null,
      noOff: o1.filter(o => !o.nOffers).length, noN: o1.filter(o => !o.nNotes && o.days != null && o.days <= 90).length, late: o1.filter(o => o.days != null && o.days < 0).length }; }).filter(r => r.n + r.wn + r.ln);
  const mx = Math.max(1, ...orows.map(r => r.v)), al = (n, c = 'c-red') => n ? `<span class="chip ${c}">${n}</span>` : '0';
  const ocols = [{ h: 'Opiekun', key: 'w' }, { h: 'Otwarte', key: 'n', num: 1 }, { h: 'Wartość otwartych', key: 'v', num: 1, f: r => `${fmt(r.v)} <span class="bar" style="width:${Math.round(r.v / mx * 80)}px"></span>` }, { h: 'Wygrane', key: 'wv', num: 1, f: r => `${fmt(r.wv)} <span style="color:#9CA3AF">(${r.wn})</span>` },
    { h: 'Przegrane', key: 'lv', num: 1, f: r => `${fmt(r.lv)} <span style="color:#9CA3AF">(${r.ln})</span>` }, { h: 'Win rate', key: 'rate', num: 1, f: r => r.rate == null ? '—' : Math.round(r.rate * 100) + '%' }, { h: 'Po terminie', key: 'late', num: 1, f: r => al(r.late) }, { h: 'Bez oferty', key: 'noOff', num: 1, f: r => al(r.noOff) }, { h: 'Bez notatek ≤3 mies.', key: 'noN', num: 1, f: r => al(r.noN, 'c-amb') }];
  const comps = [...new Set(op.map(o => o.comp))].map(c => { const x = op.filter(o => o.comp === c); return { c, n: x.length, v: sum(x, o => o.value), next: Math.min(...x.map(o => o.days ?? 9999)), fl: x.reduce((a, o) => a + o.flags.filter(f => f[1] === 'c-red').length, 0) }; });
  return `<div class="card panel"><div class="kpis">${kpi('Do zamknięcia', fmt(sum(op, o => o.value)), `${op.length} szans · ${q90.length} kończy się ≤90 dni`, 'clock')}${kpi('Wygrane', fmt(sum(won, o => o.value)), `${won.length} (Zamówione + Faktura)`, 'check', '#16A34A', '#E6F6EE')}
    ${kpi('Przegrane (Rezygnacja)', fmt(sum(lost, o => o.value)), `${lost.length} szans`, 'x', '#DC2626', '#FEE2E2')}${kpi('Win rate', cl ? Math.round(won.length / cl * 100) + '%' : '—', 'liczbowo', 'target', '#0D9488', '#E0F5F3')}${kpi('Po terminie, wciąż otwarte', late.length, fmt(sum(late, o => o.value)) + ' wartości', 'alert', '#D97706', '#FEF3E2')}</div>
    ${ptitle('bars', '#5B6CDB', '#EEF0FC', 'Wartość TECS wg kwartału FY Ansys', 'Kwartał wg Koniec_TECS. Kliknij słupek, żeby filtrować. Bez TP i Demo.')}${qChart(gf(DB.tecs, true).filter(o => !['demo','tp'].includes(o.grp)))}</div>
    <div class="grid2"><div class="card panel">${ptitle('users', '#5B6CDB', '#EEF0FC', 'Opiekunowie', '')}${table('town', ocols, orows, { k: 2, asc: false })}</div>
    <div class="card panel">${ptitle('FIRMY', '#0D9488', '#E0F5F3', 'Firmy z otwartymi TECS', 'Kliknij firmę, żeby zobaczyć jej szanse')}${table('tcmp', [{ h: 'Firma', key: 'c', f: r => `<span class="lnk" data-gocomp="${esc(r.c)}" data-mod="tecs" data-tab="otwarte">${esc(r.c)}</span>` }, { h: 'Szanse', key: 'n', num: 1 }, { h: 'Wartość', key: 'v', num: 1, f: r => fmt(r.v) }, { h: 'Najbliższy koniec', key: 'next', num: 1, f: r => r.next === 9999 ? '—' : daysCell(r.next) }, { h: 'Alerty', key: 'fl', num: 1, f: r => al(r.fl) }], comps, { k: 2, asc: false })}</div></div>`;
};
VIEWS.otwarte = () => { const op = tL().filter(o => o.grp === 'open'), by = s => op.filter(o => o.stage === s);
  return `<div class="card panel"><div class="kpis">${kpi('Przygotowanie oferty', fmt(sum(by('Przygotowanie oferty'), o => o.value)), by('Przygotowanie oferty').length + ' szans', 'note')}${kpi('Oferta wysłana', fmt(sum(by('Oferta wysłana'), o => o.value)), by('Oferta wysłana').length + ' szans', 'box', '#D97706', '#FEF3E2')}
    ${kpi('Oferta do wysłania', op.filter(o => o.flags.some(f => f[0] === 'Oferta do wysłania')).length, 'Przygotowanie oferty, ≤90 dni do końca', 'clock', '#D97706', '#FEF3E2')}${kpi('Po terminie', op.filter(o => o.days != null && o.days < 0).length, 'koniec minął, etap otwarty', 'alert', '#DC2626', '#FEE2E2')}</div>
    ${ptitle('clock', '#5B6CDB', '#EEF0FC', 'Szanse TECS do zamknięcia', 'Etapy: Przygotowanie oferty, Oferta wysłana · * wartość z pola Wartość (brak sumy w ofercie)')}
    ${table('topen', [...tCols(), { h: 'Do końca', key: 'days', num: 1, f: o => daysCell(o.days) }, { h: 'Oferty', key: 'nOffers', num: 1 }, { h: 'Notatki', key: 'nNotes', num: 1, f: o => o.nNotes ? `${o.nNotes} <span style="color:#9CA3AF">${dpl(o.lastNote)}</span>` : '0' }, { h: 'Alerty', v: o => o.flags.length, f: o => chips(o.flags) }], op, { k: 6, asc: true })}</div>`; };
VIEWS.zamkniete = () => { const L = tL(), won = L.filter(o => o.grp === 'won'), lost = L.filter(o => o.grp === 'lost'), z = won.filter(o => o.stage === 'Zamówione'), f = won.filter(o => o.stage === 'Wystawiona faktura');
  const cols = [...tCols(), { h: 'Początek', key: 'start', f: o => dpl(o.start) }];
  return `<div class="card panel"><div class="kpis">${kpi('Zamówione', fmt(sum(z, o => o.value)), z.length + ' — czeka na fakturę', 'box', '#16A34A', '#E6F6EE')}${kpi('Wystawiona faktura', fmt(sum(f, o => o.value)), f.length + ' szans', 'check', '#16A34A', '#E6F6EE')}${kpi('Rezygnacja z TECS', fmt(sum(lost, o => o.value)), lost.length + ' szans', 'x', '#DC2626', '#FEE2E2')}</div>
    ${ptitle('x', '#DC2626', '#FEE2E2', 'Przegrane — Rezygnacja z TECS', '')}${table('tlost', cols, lost, { k: 4, asc: false })}</div><div class="card panel">${ptitle('check', '#16A34A', '#E6F6EE', 'Wygrane — Zamówione i Wystawiona faktura', '')}${table('twon', cols, won, { k: 4, asc: false })}</div>`; };
const priceCols = refLab => [{ h: 'Szansa', v: r => r.o.id, f: r => tecsLink(r.o) }, { h: 'Firma', v: r => r.o.comp }, { h: 'Opiekun', v: r => r.o.owner }, { h: 'Koniec TECS', v: r => r.o.end, f: r => dpl(r.o.end) }, { h: 'Produkt', key: 'prod' }, { h: 'Szt.', key: 'qty', num: 1 },
  { h: 'Cena w ofercie', key: 'price', num: 1, f: r => fmt(r.price) }, { h: refLab, key: 'ref', num: 1, f: r => fmt(r.ref) },
  { h: 'Różnica', key: 'diff', num: 1, f: r => r.diff == null ? `<span class="chip c-mut">${esc(r.kind)}</span>` : `<span class="chip ${r.diff < 0 ? 'c-amb' : 'c-blue'}">${r.diff > 0 ? '+' : ''}${fmt(r.diff)} (${r.ref ? (r.diff / r.ref * 100).toFixed(1).replace('.', ',') : '—'}%)</span>` }, { h: 'Rabat', key: 'disc', num: 1, f: r => r.disc ? r.disc + '%' : '—' }];
VIEWS.ceny = () => { const rows = []; tL().forEach(o => o.priceIssues.forEach(p => rows.push({ o, ...p }))); const diff = rows.filter(r => r.diff != null), rest = rows.filter(r => r.diff == null);
  return `<div class="card panel"><div class="kpis">${kpi('Pozycje z inną ceną', diff.length, `w ${new Set(diff.map(r => r.o.id)).size} szansach · ${fmt(sum(diff, r => r.diff * (r.qty || 1)))} różnicy`, 'euro', '#D97706', '#FEF3E2')}${kpi('Bez ceny w ofercie', rest.filter(r => r.kind === 'brak ceny w ofercie').length, 'Cena_TECS pusta lub 0', 'alert')}${kpi('Produkt spoza cennika', rest.filter(r => r.kind === 'brak w cenniku').length, 'nazwa nie pasuje do Cennik_CRM', 'tag')}</div>
    ${ptitle('euro', '#D97706', '#FEF3E2', 'Ceny niezgodne z bieżącym cennikiem', 'Otwarte TECS z końcem w przyszłości (bez TP). Cena_TECS przed rabatem vs TECS Fee.')}${table('pdiff', priceCols('TECS Fee'), diff, { k: 8, asc: true })}</div>
    <div class="card panel">${ptitle('alert', '#6B7280', '#F3F4F6', 'Pozycje bez ceny lub spoza cennika', '')}${table('prest', priceCols('TECS Fee'), rest, { k: 3, asc: true })}</div>`; };
VIEWS.tp = () => { const DONE = ['Zamówione','Wystawiona faktura','Rezygnacja z TECS'], x = gf(DB.tecs).filter(o => o.grp === 'tp'), act = x.filter(o => !DONE.includes(o.stage));
  x.forEach(o => { o._link = DB.tecs.find(p => p.compGuid === o.compGuid && p.id !== o.id && !['tp','demo'].includes(p.grp) && p.end && o.end && Math.abs(p.end - o.end) <= 62 * 864e5) || null; });
  const rows = []; x.forEach(o => o.priceIssues.forEach(p => rows.push({ o, ...p })));
  return `<div class="card panel"><div class="kpis">${kpi('Szanse TP', x.length, 'osobna kategoria — nie są odnawiane', 'tag', '#7C3AED', '#F1EAFE')}${kpi('W toku', act.length, fmt(sum(act, o => o.value)) + ' wartości', 'clock')}${kpi('Bez powiązanej szansy', x.filter(o => !o._link).length, 'ta sama firma, koniec ±2 mies.', 'alert', '#D97706', '#FEF3E2')}</div>
    ${ptitle('tag', '#7C3AED', '#F1EAFE', 'Szanse TP (TP = tak)', 'Nie wchodzą do lejka odnowień. Powiązanie dopasowane automatycznie — docelowo kolumna z ID powiązanej szansy.')}
    ${table('tp', [...tCols(), { h: 'Do końca', key: 'days', num: 1, f: o => DONE.includes(o.stage) ? '—' : daysCell(o.days) }, { h: 'Powiązana szansa', v: o => o._link ? o._link.id : null, f: o => o._link ? `${tecsLink(o._link)} ${stageChip(o._link.stage)}` : '<span class="chip c-amb">nie znaleziono</span>' }, { h: 'Oferty', key: 'nOffers', num: 1 }, { h: 'Notatki', key: 'nNotes', num: 1 }, { h: 'Alerty', v: o => o.flags.length, f: o => chips(o.flags) }], x, { k: 4, asc: true })}</div>
    <div class="card panel">${ptitle('euro', '#7C3AED', '#F1EAFE', 'Ceny TP vs cennik (Annual Lease)', 'TP w toku z końcem w przyszłości')}${table('tpc', priceCols('Annual Lease'), rows, { k: 3, asc: true })}</div>`; };
VIEWS['bez-oferty'] = () => { const x = tL().filter(o => o.grp === 'open' && !o.nOffers);
  return `<div class="card panel"><div class="kpis">${kpi('Otwarte TECS bez oferty', x.length, fmt(sum(x, o => o.value)) + ' wg pola Wartość', 'alert', '#DC2626', '#FEE2E2')}${kpi('Kończące się ≤90 dni', x.filter(o => o.days != null && o.days >= 0 && o.days <= 90).length, '', 'clock', '#D97706', '#FEF3E2')}${kpi('Po terminie', x.filter(o => o.days != null && o.days < 0).length, '', 'x', '#DC2626', '#FEE2E2')}</div>
    ${ptitle('alert', '#DC2626', '#FEE2E2', 'TECS bez żadnej pozycji w Oferty_TECS', 'Powiązanie: Oferty_TECS.IdentyfikatorTECS = Opps_TECS.TECSGUID')}${table('nooff', [...tCols(), { h: 'Do końca', key: 'days', num: 1, f: o => daysCell(o.days) }, { h: 'Notatki', key: 'nNotes', num: 1 }, { h: 'Alerty', v: o => o.flags.length, f: o => chips(o.flags) }], x, { k: 6, asc: true })}</div>`; };
VIEWS['bez-notatek'] = () => { const x = tL().filter(o => o.grp === 'open' && !o.nNotes), crit = x.filter(o => o.days != null && o.days <= 90);
  const cols = [...tCols(), { h: 'Do końca', key: 'days', num: 1, f: o => daysCell(o.days) }, { h: 'Follow-up', key: 'follow', f: o => dpl(o.follow) }, { h: 'Oferty', key: 'nOffers', num: 1 }];
  return `<div class="card panel"><div class="kpis">${kpi('Otwarte TECS bez notatek', x.length, '', 'note')}${kpi('Pilne: ≤3 miesiące lub po terminie', crit.length, 'kontakt w pierwszej kolejności', 'alert', '#DC2626', '#FEE2E2')}</div>
    ${ptitle('alert', '#DC2626', '#FEE2E2', 'Pilne — koniec ≤90 dni lub już minął', 'Powiązanie: Notes.Opps_ID = Opps_TECS.TECSGUID')}${table('nn1', cols, crit, { k: 6, asc: true })}</div><div class="card panel">${ptitle('note', '#5B6CDB', '#EEF0FC', 'Pozostałe bez notatek', '')}${table('nn2', cols, x.filter(o => !crit.includes(o)), { k: 6, asc: true })}</div>`; };

/* ================= SZANSE SPRZEDAŻY ================= */
const oppLink = o => `<a class="lnk" href="#oppsy/opp/${o.id}" title="Otwórz szczegóły szansy">${esc(o.name || '#' + o.id)}</a>`;
const medChip = o => `<span class="chip ${medColor(o.meddic)[2]}" title="MEDDIC: ${MEDDIC.map((m, i) => m[1] + ' ' + o.med[i] + '/' + m[2]).join(', ')}">${o.meddic}%</span>`;
const sCols = () => [{ h: 'Szansa', key: 'name', f: o => `${oppLink(o)}<div style="font-size:11px;color:#9CA3AF">#${o.id}</div>` }, { h: 'Firma', key: 'comp', f: o => `<span class="lnk" style="font-weight:500" data-gocomp="${esc(o.comp)}" data-mod="oppsy" data-tab="s-otwarte">${esc(o.comp)}</span>` }, { h: 'Opiekun', key: 'owner' },
  { h: 'Etap', v: o => STAGES.indexOf(o.stage), f: o => `<span class="chip ${o.grp === 'won' ? 'c-ok' : o.grp === 'lost' ? 'c-red' : 'c-br'}">${esc(o.stage || '—')}</span>` }, { h: 'Rodzaj', key: 'rodz' },
  { h: 'Spodziewane zamknięcie', v: o => o.close, f: o => o.close ? `<span style="white-space:nowrap">${dpl(o.close)} <span style="color:#9CA3AF">${o.fq ? o.fq.label : ''}</span></span>` : '<span class="chip c-amb">brak</span>' },
  { h: 'Wartość EUR', key: 'eur', num: 1, f: o => fmt(o.eur) }, { h: 'Suma ofert', key: 'offerSum', num: 1, f: o => o.nOffers ? `${fmt(o.offerSum)} <span style="color:#9CA3AF">(${o.nOffers})</span>` : '<span style="color:#9CA3AF">—</span>' },
  { h: 'Notatki', key: 'nNotes', num: 1, f: o => o.nNotes ? `${o.nNotes} <span style="color:#9CA3AF">${dpl(o.lastNote)}</span>` : '0' }, { h: 'MEDDIC', key: 'meddic', num: 1, f: medChip }];
VIEWS['s-przeglad'] = () => {
  const S = gf(DB.sales), op = S.filter(o => o.grp === 'open'), won = S.filter(o => o.grp === 'won'), lost = S.filter(o => o.grp === 'lost'), cl = won.length + lost.length;
  const fr = STAGES.map(s => { const x = op.filter(o => o.stage === s); return { s, n: x.length, v: sum(x, o => o.value), noOff: x.filter(o => o.flags.some(f => f[0] === 'Bez oferty')).length, noN: x.filter(o => !o.nNotes).length, med: x.length ? Math.round(sum(x, o => o.meddic) / x.length) : null }; });
  const mx = Math.max(1, ...fr.map(r => r.v));
  const owners = [...new Set(S.map(o => o.owner))].map(w => { const x = S.filter(o => o.owner === w), o1 = x.filter(o => o.grp === 'open'), w1 = x.filter(o => o.grp === 'won'), l1 = x.filter(o => o.grp === 'lost');
    return { w, n: o1.length, v: sum(o1, o => o.value), wv: sum(w1, o => o.value), wn: w1.length, ln: l1.length, rate: (w1.length + l1.length) ? w1.length / (w1.length + l1.length) : null, late: o1.filter(o => o.days != null && o.days < 0).length, noOff: o1.filter(o => o.flags.some(f => f[0] === 'Bez oferty')).length, idle: o1.filter(o => o.flags.some(f => /notat/.test(f[0]))).length }; });
  const al = (n, c = 'c-red') => n ? `<span class="chip ${c}">${n}</span>` : '0';
  const rz = [...new Set(op.map(o => o.rodz || '—'))].map(r => { const x = op.filter(o => (o.rodz || '—') === r); return { r, n: x.length, v: sum(x, o => o.value), m: sum(x, o => o.marza) }; });
  return `<div class="card panel"><div class="kpis">${kpi('W toku (Aktywny)', eur(sum(op, o => o.value)), op.length + ' szans', 'clock')}${kpi('Zamknięty wygrany', eur(sum(won, o => o.value)), won.length + ' szans', 'check', '#16A34A', '#E6F6EE')}${kpi('Zamknięty przegrany', eur(sum(lost, o => o.value)), lost.length + ' szans', 'x', '#DC2626', '#FEE2E2')}
    ${kpi('Win rate', cl ? Math.round(won.length / cl * 100) + '%' : '—', cl ? 'wartościowo ' + Math.round(sum(won, o => o.value) / Math.max(1, sum(won, o => o.value) + sum(lost, o => o.value)) * 100) + '%' : '', 'target', '#0D9488', '#E0F5F3')}${kpi('Po terminie zamknięcia', op.filter(o => o.days != null && o.days < 0).length, op.filter(o => !o.close).length + ' bez daty', 'alert', '#D97706', '#FEF3E2')}${kpi('Etap oferty bez oferty', op.filter(o => o.flags.some(f => f[0] === 'Bez oferty')).length, 'Oferta / Rewizja / Decyzja', 'box', '#DC2626', '#FEE2E2')}${kpi('Średni MEDDIC w toku', op.length ? Math.round(sum(op, o => o.meddic) / op.length) + '%' : '—', op.filter(o => o.meddic < 40).length + ' szans poniżej 40%', 'target', '#7C3AED', '#F1EAFE')}</div>
    <div class="grid2"><div>${ptitle('OPPSY', '#5B6CDB', '#EEF0FC', 'Lejek w toku wg etapu (Etap1)', 'Status1 = Aktywny. Kliknij etap, żeby zobaczyć listę.')}
    <table><thead><tr><th>Etap</th><th class="num">Szanse</th><th>Wartość EUR</th><th class="num">Bez oferty</th><th class="num">Bez notatek</th><th class="num">Śr. MEDDIC</th></tr></thead><tbody>${fr.map(r => `<tr data-stage="${esc(r.s)}" style="cursor:pointer"><td>${esc(r.s)}</td><td class="num">${r.n}</td><td class="num" style="text-align:left"><span class="bar" style="width:${Math.round(r.v / mx * 200)}px"></span> ${fmt(r.v)}</td><td class="num">${al(r.noOff)}</td><td class="num">${al(r.noN, 'c-amb')}</td><td class="num">${r.med == null ? '—' : `<span class="chip ${medColor(r.med)[2]}">${r.med}%</span>`}</td></tr>`).join('')}</tbody></table></div>
    <div>${ptitle('euro', '#16A34A', '#E6F6EE', 'Rodzaj biznesu — w toku', 'z marżą MESco wg Twoich stawek')}${table('srz', [{ h: 'Rodzaj', key: 'r' }, { h: 'Szanse', key: 'n', num: 1 }, { h: 'Wartość EUR', key: 'v', num: 1, f: r => fmt(r.v) }, { h: 'Marża MESco', key: 'm', num: 1, f: r => fmt(r.m) }], rz, { k: 2, asc: false })}</div></div></div>
    <div class="card panel">${ptitle('bars', '#5B6CDB', '#EEF0FC', 'Wartość EUR wg kwartału FY Ansys', 'W toku wg Spodziewanego zamknięcia, zamknięte wg daty zamknięcia (ClosedDateWin). Kliknij słupek, żeby filtrować.')}${qChart(gf(DB.sales, true))}</div>
    <div class="card panel">${ptitle('users', '#5B6CDB', '#EEF0FC', 'Opiekunowie', '')}${table('sown', [{ h: 'Opiekun', key: 'w' }, { h: 'W toku', key: 'n', num: 1 }, { h: 'Wartość w toku', key: 'v', num: 1, f: r => eur(r.v) }, { h: 'Wygrane', key: 'wv', num: 1, f: r => `${eur(r.wv)} <span style="color:#9CA3AF">(${r.wn})</span>` }, { h: 'Win rate', key: 'rate', num: 1, f: r => r.rate == null ? '—' : Math.round(r.rate * 100) + '%' }, { h: 'Po terminie', key: 'late', num: 1, f: r => al(r.late) }, { h: 'Bez oferty', key: 'noOff', num: 1, f: r => al(r.noOff) }, { h: 'Bez notatek / >60 dni', key: 'idle', num: 1, f: r => al(r.idle, 'c-amb') }], owners, { k: 2, asc: false })}</div>`;
};
AFTER['s-przeglad'] = () => document.querySelectorAll('tr[data-stage]').forEach(tr => tr.onclick = () => go('oppsy', 's-otwarte', tr.dataset.stage));
VIEWS['s-otwarte'] = () => { let op = gf(DB.sales).filter(o => o.grp === 'open'); const all = op; if (ST.sstage) op = op.filter(o => o.stage === ST.sstage);
  const si = STAGES.indexOf(ST.sstage);
  return `${ST.sstage ? `<div class="card backbar">${backBtn('stgBack', 'Wróć do przeglądu')}<div><div class="bt">Etap: ${esc(ST.sstage)}</div><div class="bs">${op.length} szans w toku · ${eur(sum(op, o => o.value))}</div></div>
    <div class="steps mini">${STAGES.map((s, i) => `<span class="${i === si ? 'cur' : i < si ? 'done' : ''}">${i < si ? '✓' : i + 1}. ${esc(STAGE_SHORT[i])}</span>`).join('')}</div></div>` : ''}<div class="card panel">${ptitle('clock', '#5B6CDB', '#EEF0FC', 'Szanse sprzedaży w toku', 'Status1 = Aktywny', `<div class="seg" id="sStg" style="flex-wrap:wrap"><button class="${!ST.sstage ? 'on' : ''}" data-v="">Wszystkie</button>${STAGES.map(s => `<button class="${ST.sstage === s ? 'on' : ''}" data-v="${esc(s)}">${esc(s)} (${all.filter(o => o.stage === s).length})</button>`).join('')}</div>`)}
    <div class="kpis">${kpi('Szanse', op.length, '', 'list')}${kpi('Wartość EUR', eur(sum(op, o => o.value)), '', 'euro', '#16A34A', '#E6F6EE')}${kpi('Marża MESco', eur(sum(op, o => o.marza)), '', 'euro')}${kpi('Suma ofert', fmt(sum(op, o => o.offerSum)), op.filter(o => o.nOffers).length + ' z ofertą', 'box', '#D97706', '#FEF3E2')}</div>
    ${table('sopen', [...sCols(), { h: 'Do zamknięcia', key: 'days', num: 1, f: o => o.days == null ? '—' : o.days < 0 ? `<span class="chip c-red">${-o.days} dni po</span>` : o.days + ' dni' }, { h: 'Alerty', v: o => o.flags.length, f: o => chips(o.flags) }], op, { k: 5, asc: true })}</div>`; };
AFTER['s-otwarte'] = () => { document.querySelectorAll('#sStg button').forEach(b => b.onclick = () => { history.replaceState(null, '', '#oppsy/s-otwarte' + (b.dataset.v ? '/' + encodeURIComponent(b.dataset.v) : '')); ST.sstage = b.dataset.v; render(); });
  const bk = $('#stgBack'); if (bk) bk.onclick = () => goBack(() => go('oppsy', 's-przeglad')); };
VIEWS['s-zamkniete'] = () => { const S = gf(DB.sales), won = S.filter(o => o.grp === 'won'), lost = S.filter(o => o.grp === 'lost');
  const cols = [...sCols(), { h: 'Data zamknięcia', key: 'closedWin', f: o => dpl(o.closedWin) }];
  return `<div class="card panel"><div class="kpis">${kpi('Zamknięty wygrany', eur(sum(won, o => o.value)), won.length + ' szans', 'check', '#16A34A', '#E6F6EE')}${kpi('Marża MESco z wygranych', eur(sum(won, o => o.marza)), '', 'euro')}${kpi('Premia Q + R', eur(sum(won, o => o.premQ + o.premR)), '', 'target', '#7C3AED', '#F1EAFE')}${kpi('Zamknięty przegrany', eur(sum(lost, o => o.value)), lost.length + ' szans', 'x', '#DC2626', '#FEE2E2')}</div>
    ${ptitle('check', '#16A34A', '#E6F6EE', 'Wygrane — Status1 = Zamknięty wygrany', '')}${table('swon', cols, won, { k: 10, asc: false })}</div><div class="card panel">${ptitle('x', '#DC2626', '#FEE2E2', 'Przegrane — Status1 = Zamknięty przegrany', '')}${table('slost', cols, lost, { k: 10, asc: false })}</div>`; };
VIEWS['s-alerty'] = () => { const op = gf(DB.sales).filter(o => o.grp === 'open'), late = op.filter(o => o.days != null && o.days < 0), noOff = op.filter(o => o.flags.some(f => f[0] === 'Bez oferty')), idle = op.filter(o => o.flags.some(f => /notat/.test(f[0]))), noD = op.filter(o => !o.close);
  const cols = [...sCols(), { h: 'Alerty', v: o => o.flags.length, f: o => chips(o.flags) }], colsI = [...sCols(), { h: 'Dni ciszy', key: 'idle', num: 1 }, { h: 'Alerty', v: o => o.flags.length, f: o => chips(o.flags) }];
  return `<div class="card panel"><div class="kpis">${kpi('Po terminie zamknięcia', late.length, eur(sum(late, o => o.value)), 'alert', '#DC2626', '#FEE2E2')}${kpi('Etap oferty bez oferty', noOff.length, eur(sum(noOff, o => o.value)), 'box', '#DC2626', '#FEE2E2')}${kpi('Bez notatek lub >60 dni ciszy', idle.length, '', 'note', '#D97706', '#FEF3E2')}${kpi('Bez daty zamknięcia', noD.length, '', 'KALENDARZ', '#D97706', '#FEF3E2')}</div>
    ${ptitle('box', '#DC2626', '#FEE2E2', 'Na etapie Oferta / Rewizja / Decyzja bez oferty', 'Powiązanie: Oferty.IdentyfikatorOpps = OPPSGUID')}${table('sa1', cols, noOff, { k: 6, asc: false })}</div>
    <div class="card panel">${ptitle('alert', '#DC2626', '#FEE2E2', 'Po spodziewanej dacie zamknięcia', '')}${table('sa2', cols, late, { k: 5, asc: true })}</div>
    <div class="card panel">${ptitle('note', '#D97706', '#FEF3E2', 'Bez notatek lub ostatnia notatka starsza niż 60 dni', 'Powiązanie: Notes.Opps_ID = OPPSGUID')}${table('sa3', colsI, idle, { k: 10, asc: false })}</div>`; };

/* ================= SZCZEGÓŁY SZANSY (jak DetailScreen w Power Apps) ================= */
const backBtn = (id, t = 'Wróć') => `<button class="backb" id="${id}" title="${t}">${svg('chevL', '#374151')}</button>`;
const STF = [
  [['FTDate','Data spotkania','date'], ['TerminDR','Termin DR z SF','date']],
  [['DISCH','Champion','text'], ['DISB','Budżet (EUR)','num'], ['DISP','Pain','area',2]],
  [['OFP','Czy oferta została wysłana?','bool'], ['OFSF','Czy zrobiłeś quote w SF?','bool'], ['QuoteNumber','Numer quota','text'], ['OFDate','Data spotkania','date'], ['QuoteNumberLink','Link do quota','url',2]],
  [['TMFU','Data follow-up','date'], ['TMEB','Economic Buyer – Eb','text'], ['OFDP','Proces decyzji – Dp','area'], ['TMDC','Kryteria – Dc','area'], ['TMM','Metryki – M','area',2]],
  [['DBDE','Czy będzie Demo/Benchmark?','bool'], ['DBDate','Data demo / benchmarku','date']],
  [['DSM','Spotkanie podsumowujące','date'], ['DEB','Potwierdzenie Eb','area',2]],
  [['RTL','Czy potrzebne są szkolenia?','area',2], ['RWH','Czy potrzebny jest sprzęt?','area',2], ['RCR','Czy będzie zmiana konfiguracji?','area',2]],
  [['WRDL','Data deadline','date'], ['WROF','Czy jest Order Form od klienta?','bool'], ['WRO','Zamówienie od klienta','area',2]],
];
const oppNoteSrc = x => ({ firma: x.comp, guid: x.compGuid, osoba: x.raw.DISCH || '', tel: '', contact: '', etap: x.stage, etapP: '', opps: x.guid, oppName: x.name, raw: { IdentyfikatorCompanies: x.raw.IdentyfikatorCompanies || '', Opps_ID: x.raw.OPPSGUID || '' } });
const urlOf = v => !v ? '' : typeof v === 'string' ? v : (v.Url || v.url || '');
const curSale = () => DB.sales.find(o => o.id === ST.oppId);
async function saveSale(x, fields, msg) {
  await patchItem('Opps', x.id, fields);
  Object.assign(x.raw, fields);
  const nx = DB.mkSale(x.raw); nx.nNotes = x.nNotes; nx.lastNote = x.lastNote;
  DB.sales[DB.sales.indexOf(x)] = nx;
  if (msg) toast(msg, 'ok');
  return nx;
}
function openModal(html, w = 700) { const m = $('#modal'); m.hidden = false; m.innerHTML = `<div class="mbox" style="width:${w}px">${html}</div>`;
  const close = () => { m.hidden = true; m.innerHTML = ''; }; m.querySelectorAll('[data-close]').forEach(b => b.onclick = close); return { m, close }; }
const mHead = (icon, c, bg, t, sub) => `<div class="mh"><div style="width:36px;height:36px;border-radius:8px;background:${bg};display:flex;align-items:center;justify-content:center">${svg(icon, c)}</div>
  <div style="flex:1"><div style="font-weight:600;font-size:15px">${t}</div><div style="font-size:11.5px;color:#6B7280">${sub}</div></div><button class="btn gray" data-close title="Zamknij">${svg('x')}</button></div>`;

VIEWS.opp = () => {
  const x = curSale();
  if (!x) return `<div class="card panel"><div class="empty">Nie znaleziono szansy #${esc(ST.oppId)} — mogła zostać usunięta.<br><br><button class="btn" id="dsBack0">Wróć do listy</button></div></div>`;
  const r = x.raw, si = STAGES.indexOf(x.stage);
  if (!ST.ds || ST.ds.id !== x.id) ST.ds = { id: x.id, tab: Math.max(0, si) };
  const tab = ST.ds.tab, mc = medColor(x.meddic);
  const notes = DB.notes.filter(n => n.opps === x.guid).sort((a, b) => (b.data || 0) - (a.data || 0));
  const stCol = { 'Aktywny': ['#5B6CDB', '#EEF0FC'], 'Zamknięty wygrany': ['#16A34A', '#E6F6EE'], 'Zamknięty przegrany': ['#DC2626', '#FEE2E2'] }[x.status1] || ['#6B7280', '#F3F4F6'];
  const sub = [x.rodz || '—', x.typ || '—', r.QuoteNumber ? 'Quote: ' + r.QuoteNumber : '', r.DISCH ? 'Champion: ' + r.DISCH : ''].filter(Boolean).map(esc).join('  ·  ');
  const sbtn = (st, l, c, bg, act) => `<button class="sbtn" data-st="${st}" style="--c:${c};--bg:${bg}" ${x.status1 === st ? 'data-on' : ''}>${x.status1 === st ? '✓ ' : ''}${l}</button>`;
  const field = ([k, l, t, span]) => { const v = r[k];
    const inp = t === 'date' ? `<input type="date" data-f="${k}" data-t="date" value="${ds(toD(v))}">`
      : t === 'bool' ? `<button class="sw ${v ? 'on' : ''}" data-f="${k}" data-t="bool" type="button"><i></i><span>${v ? 'Tak' : 'Nie'}</span></button>`
      : t === 'area' ? `<textarea data-f="${k}" data-t="text" rows="${span ? 5 : 4}">${esc(v || '')}</textarea>`
      : t === 'url' ? (urlOf(v) ? `<a class="lnk" href="${esc(urlOf(v))}" target="_blank" rel="noopener" style="line-height:34px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(urlOf(v))}</a>` : `<span style="line-height:34px;color:#9CA3AF">brak — link dodasz w SharePoint („Edytuj w SharePoint”)</span>`)
      : `<input type="text" data-f="${k}" data-t="${t}" value="${esc(v ?? '')}">`;
    return `<label class="${span ? 'span2' : ''}">${l}${inp}</label>`; };
  return `<div class="det">
  <div class="card dhead">${backBtn('dsBack')}
    <div class="dt"><div class="t" title="${esc(x.comp + ' — ' + x.name)}">${compLink(x.comp, x.compGuid)}  —  ${esc(x.name)}</div><div class="s">${sub}</div>
      <div class="pills"><span class="pill" style="background:#F3F4F6;color:#374151">Etap: ${esc(x.stage || '—')}</span><span class="pill" style="background:${stCol[1]};color:${stCol[0]}">${esc(x.status1)}</span><span class="pill" style="background:#E6F6EE;color:#16A34A">${eur(x.eur)}</span>${x.flags.map(f => `<span class="pill chip ${f[1]}">${esc(f[0])}</span>`).join('')}</div></div>
    <div class="dr"><div class="sbtns">${sbtn('Aktywny', 'Aktywny', '#5B6CDB', '#EEF0FC')}${sbtn('Zamknięty wygrany', 'Wygrany', '#16A34A', '#E6F6EE')}${sbtn('Zamknięty przegrany', 'Przegrany', '#DC2626', '#FEE2E2')}</div>
      <div class="own"><div class="av">${initials(x.owner)}</div><div><div style="font-size:10.5px;color:#9CA3AF">Opiekun</div><div style="font-weight:600;font-size:12.5px">${esc(x.owner || '—')}</div></div><span style="flex:1"></span>
      <button class="btn" id="dsFirma" title="Wszystkie szanse tej firmy">Firma</button>${urlOf(r.LinkSalesForce) ? `<a class="btn" href="${esc(urlOf(r.LinkSalesForce))}" target="_blank" rel="noopener">SalesForce</a>` : ''}</div></div></div>
  <div class="card steps">${STAGES.map((s, i) => `<button data-stg="${i}" class="${i === si ? 'cur' : i < si ? 'done' : ''}" title="${esc(s)}">${i < si ? '✓' : i + 1 + '.'}  ${esc(STAGE_SHORT[i])}</button>`).join('')}</div>
  <div class="dgrid"><div>
    <div class="dk"><div class="card kc"><div class="kic" style="background:#E6F6EE">${svg('OPPSY', '#16A34A')}</div><div><div class="lab">Wartość oppsa</div><div class="val">${eur(x.eur)}</div>${x.nOffers && Math.round(x.offerSum) !== Math.round(x.eur) ? `<div class="s" style="color:#D97706">suma pozycji ofert: ${eur(x.offerSum)}</div>` : ''}</div></div>
      <div class="card kc"><div class="kic" style="background:#F1EAFE">${svg('target', '#7C3AED')}</div><div style="flex:1"><div class="lab">MEDDIC score</div><div class="val">${x.meddic} %</div><div class="track" style="height:6px"><div style="width:${Math.min(100, x.meddic)}%;background:${mc[0]}"></div></div></div></div></div>
    <div class="card dc"><div class="sec" style="margin:0 0 8px">MEDDIC — kliknij, aby zmienić ocenę (0 → częściowo → pełna)</div>
      <div class="med">${MEDDIC.map((m, i) => { const v = x.med[i], c = v >= m[2] ? 'full' : v > 0 ? 'half' : 'zero'; return `<button data-med="${i}" class="${c}"><b>${m[1]}</b>${v} / ${m[2]}</button>`; }).join('')}</div></div>
    <div class="card dc">${ptitle('note', '#5B6CDB', '#EEF0FC', `Notatki (${notes.length})`, '', `<button class="btn pri" id="dsNote">+ Dodaj notatkę</button>`)}
      <div class="dnotes">${notes.length ? notes.map(n => `<div class="dn" data-n="${n.id}"><div><div class="h">${dpl(n.data)}  ·  ${esc(n.osoba || '—')}  ·  ${esc(n.rodzaj)}</div><div class="x">${esc(String(n.text).replace(/\n/g, ' '))}</div></div>
        ${n.fu ? `<span class="chip ${n.fuDone ? 'c-mut' : n.fu < TODAY ? 'c-red' : 'c-amb'}">FollUp ${dpl(n.fu).slice(0, 5)}${n.fuDone ? ' ✓' : ''}</span>` : ''}${svg('chevR', '#9CA3AF')}</div>`).join('') : '<div class="empty" style="padding:20px">Brak notatek</div>'}</div></div>
  </div><div class="card dc etc">
    ${ptitle('list', '#0D9488', '#E0F5F3', 'Dane etapu: ' + esc(STAGES[tab]))}
    <div class="etabs">${STAGES.map((s, i) => `<button data-et="${i}" class="${i === tab ? 'on' : ''}" title="${esc(s)}">${i === si ? '● ' : ''}${esc(['Kontakt','Discovery','Oferta','Spotk. tech.','Demo','Decyzja','Rewizja','Wdrożenie'][i])}</button>`).join('')}</div>
    <div class="fgrid ef">${STF[tab].map(field).join('')}</div>
    <div class="efoot"><span class="desc" style="margin:0">Zapisuje tylko pola widocznej zakładki. Kropka ● oznacza bieżący etap.</span><button class="btn pri" id="dsSaveEt" style="height:34px;padding:0 20px">Zapisz etap</button></div>
  </div></div>
  <div class="card dact"><button class="btn" id="dsOf">${svg('box')} Produkty i ceny (${x.nOffers})</button><button class="btn" id="dsRecalc">${svg('euro')} Przelicz wartość</button>
    <a class="btn" href="${SPU}Szanse%20Sprzeday/EditForm.aspx?ID=${x.id}" target="_blank" rel="noopener">${svg('ext')} Edytuj w SharePoint (załączniki, opiekun)</a><button class="btn pri" id="dsNote2">${svg('note')} Dodaj notatkę</button></div></div>`;
};
AFTER.opp = () => {
  const back = () => goBack(() => go('oppsy', 's-otwarte'));
  if ($('#dsBack0')) { $('#dsBack0').onclick = back; return; }
  let x = curSale(); const r = x.raw;
  $('#dsBack').onclick = back;
  const run = async (btn, fn) => { if (btn) btn.disabled = true; try { x = await fn(); render(); } catch (e) { if (btn) btn.disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); } };
  $('#dsFirma').onclick = () => { ST.g.comp = x.comp; save(); go('oppsy', 's-otwarte'); };
  // etapy
  document.querySelectorAll('[data-stg]').forEach(b => b.onclick = () => { const i = +b.dataset.stg; if (STAGES[i] === x.stage) { ST.ds.tab = i; return render(); }
    run(b, async () => { const nx = await saveSale(x, { Etap1: STAGES[i] }, 'Etap: ' + STAGES[i]); ST.ds.tab = i; return nx; }); });
  document.querySelectorAll('[data-et]').forEach(b => b.onclick = () => { ST.ds.tab = +b.dataset.et; render(); });
  document.querySelectorAll('.ef .sw').forEach(b => b.onclick = () => { b.classList.toggle('on'); b.querySelector('span').textContent = b.classList.contains('on') ? 'Tak' : 'Nie'; });
  $('#dsSaveEt').onclick = e => { const f = {};
    document.querySelectorAll('.ef [data-f]').forEach(el => { const k = el.dataset.f, t = el.dataset.t;
      f[k] = t === 'bool' ? el.classList.contains('on') : t === 'date' ? (el.value ? isoNoon(toD(el.value + 'T12:00:00')) : null) : t === 'num' ? num(el.value) : el.value; });
    run(e.currentTarget, () => saveSale(x, f, 'Zapisano dane etapu: ' + STAGES[ST.ds.tab])); };
  // MEDDIC
  document.querySelectorAll('[data-med]').forEach(b => b.onclick = () => { const m = MEDDIC[+b.dataset.med], v = String(r[m[0]] || '0'), nv = v === '0' ? '8' : v === '8' ? String(m[2]) : '0';
    run(b, () => saveSale(x, { [m[0]]: nv }, `${m[1]}: ${nv} / ${m[2]}`)); });
  // status
  document.querySelectorAll('[data-st]').forEach(b => b.onclick = () => {
    const st = b.dataset.st;
    if (st === 'Aktywny') return run(b, () => saveSale(x, { Status1: 'Aktywny' }, 'Status: Aktywny'));
    if (st === 'Zamknięty wygrany') { const { m, close } = openModal(`${mHead('check', '#16A34A', '#E6F6EE', 'Gratulacje, wygrana! 🥳', 'Zamykasz oppsa jako wygranego — podaj datę zamknięcia')}
      <div class="fgrid"><label>Data zamknięcia *<input type="date" id="wD" value="${ds(x.closedWin || TODAY)}"></label></div>
      <div class="desc" style="margin-top:12px">Nowy TECS po wygranej założysz w Power Apps (formularz TECS_newOpps).</div>
      <div class="mfoot"><span style="flex:1"></span><button class="btn gray" data-close style="height:36px">Anuluj</button><button class="btn pri" id="wS" style="height:36px;background:#16A34A;border-color:#16A34A">Zapisz</button></div>`);
      $('#wS').onclick = () => { const d = $('#wD').value; if (!d) return toast('Podaj datę zamknięcia', 'err'); $('#wS').disabled = true;
        saveSale(x, { Status1: 'Zamknięty wygrany', ClosedDate: isoNoon(toD(d + 'T12:00:00')) }, 'Opps zamknięty jako wygrany').then(() => { close(); render(); }).catch(e => { $('#wS').disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); }); };
      return; }
    const p = { DR_Odrzucony: !!r.DR_Odrzucony, Konkurencja: !!r.Konkurencja, BrakDofinansowania: !!r.BrakDofinansowania };
    const { close } = openModal(`${mHead('x', '#DC2626', '#FEE2E2', 'Zamknięcie jako przegrany', 'Podaj powody, dla których zamykasz oppsa')}
      <div class="sec">POWODY</div><div class="lostp">${[['DR_Odrzucony','Odrzucony DR'],['Konkurencja','Konkurencja'],['BrakDofinansowania','Brak dofinansowania']].map(([k, l]) => `<button data-p="${k}" class="${p[k] ? 'on' : ''}">${p[k] ? '✓  ' : ''}${l}</button>`).join('')}</div>
      <label class="fl" style="margin-top:12px">Notatka<textarea id="lN" rows="8" placeholder="Co zdecydowało? Czego się nauczyliśmy?">${esc(r.Zamkni_x0119_tyOppsNotes || '')}</textarea></label>
      <div class="mfoot"><span style="flex:1"></span><button class="btn gray" data-close style="height:36px">Anuluj</button><button class="btn pri" id="lS" style="height:36px;background:#DC2626;border-color:#DC2626">Zamknij oppsa</button></div>`);
    document.querySelectorAll('[data-p]').forEach(b2 => b2.onclick = () => { const k = b2.dataset.p; p[k] = !p[k]; b2.classList.toggle('on', p[k]); b2.textContent = (p[k] ? '✓  ' : '') + b2.textContent.replace('✓  ', ''); });
    $('#lS').onclick = () => { $('#lS').disabled = true; saveSale(x, { Status1: 'Zamknięty przegrany', ...p, Zamkni_x0119_tyOppsNotes: $('#lN').value }, 'Opps zamknięty jako przegrany').then(() => { close(); render(); }).catch(e => { $('#lS').disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); }); };
  });
  // notatki
  const addNote = () => noteModal(oppNoteSrc(x));
  $('#dsNote').onclick = $('#dsNote2').onclick = addNote;
  document.querySelectorAll('[data-n]').forEach(d => d.onclick = () => { const n = DB.notes.find(z => z.id === +d.dataset.n);
    openModal(`${mHead('note', '#5B6CDB', '#EEF0FC', `${dpl(n.data)}  ·  ${esc(n.osoba || '—')}  ·  ${esc(n.rodzaj)}`, `Etap: ${esc(n.etap || '—')}  ·  dodał(a): ${esc(n.creator || '—')}${n.fu ? '  ·  follow-up: ' + dpl(n.fu) : ''}`)}
      <div class="ntext">${esc(n.text || '')}</div><div class="mfoot">${n.tel ? `<a class="btn" href="tel:${esc(n.tel.replace(/\s/g, ''))}">${svg('phone')} Zadzwoń</a>` : ''}<a class="btn" href="${SPU}Notes/EditForm.aspx?ID=${n.id}" target="_blank" rel="noopener">${svg('ext')} Edytuj w SharePoint</a><span style="flex:1"></span><button class="btn pri" data-close style="height:36px;padding:0 20px">Zamknij</button></div>`); });
  // oferty
  const recalc = btn => run(btn, () => saveSale(x, { Warto_x015b__x0107_wEUR: Math.round(sum(DB.offers[x.guid] || [], o => num(o.Suma)) * 100) / 100 }, 'Przeliczono wartość oppsa'));
  $('#dsRecalc').onclick = e => recalc(e.currentTarget);
  $('#dsOf').onclick = () => { const L = DB.offers[x.guid] || [], s0 = sum(L, o => num(o.Suma)), diff = Math.round(s0) !== Math.round(x.eur);
    const typ = o => o.PaidUP0 ? 'Paid-up' : o.LeaseDays ? `Lease ${num(o.Lease_Days) || ''} dni` : o.AECYN ? 'AEC' : o.ALHYN ? 'ALH' : '—';
    const f2 = v => (num(v) || 0).toLocaleString('pl-PL', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const { close } = openModal(`${mHead('box', '#0D9488', '#E0F5F3', 'Produkty i ceny', `${esc(x.comp)}  —  ${esc(x.name)}  ·  ${esc(x.typ)}`)}
      ${L.length ? `<div class="tbl-wrap" style="margin-top:12px"><table><thead><tr><th>Licencja</th><th class="num">Ilość</th><th>Rodzaj</th><th class="num">Paid-up</th><th class="num">TECS</th><th class="num">Lease</th><th class="num">AEC / ALH</th><th class="num">Rabat</th><th class="num">Suma</th></tr></thead><tbody>
      ${L.map(o => `<tr><td style="font-weight:600">${esc(o.ProductID || '—')}</td><td class="num">${num(o.Liczba_licencji) ?? ''}</td><td>${typ(o)}</td><td class="num">${fmt(num(o.Paidup) || 0)} €</td><td class="num">${fmt(num(o.TECS) || 0)} €</td><td class="num">${fmt(num(o.Lease) || 0)} €</td><td class="num">${fmt((num(o.AEC) || 0) + (num(o.ALH) || 0))} €</td><td class="num">${num(o.Rabat) || 0}%</td><td class="num" style="font-weight:600">${f2(o.Suma)} €</td></tr>`).join('')}</tbody></table></div>`
        : '<div class="empty">Brak produktów — dodasz je w Power Apps („Dodaj produkt”)</div>'}
      <div class="mfoot"><span class="desc" style="margin:0;max-width:420px">${diff ? 'Pomarańczowa wartość = suma pozycji różni się od wartości oppsa. Kliknij „Przelicz wartość”.' : ''}</span><span style="flex:1"></span>
      <div style="text-align:right"><div style="font-size:11px;color:#6B7280">Suma pozycji</div><div style="font-weight:600;font-size:15px">${f2(s0)} €</div></div>
      <div style="text-align:right;margin-left:18px"><div style="font-size:11px;color:#6B7280">Wartość oppsa w systemie</div><div style="font-weight:600;font-size:15px;color:${diff ? '#D97706' : '#16A34A'}">${f2(x.eur)} €</div></div>
      <button class="btn" id="ofRe" style="height:36px;margin-left:12px">${svg('euro')} Przelicz wartość</button></div>`, 1100); // wyjątek: tabela produktów ma 9 kolumn, przy standardowych 700px nie dałoby się jej czytać
    $('#ofRe').onclick = e => { close(); recalc(e.currentTarget); }; };
};


/* ================= MARKETING — webinary / wydarzenia ================= */
const pct = (a, b) => b ? Math.round(a / b * 100) + '%' : '—';
const attChip = (a, r) => { if (!r) return '—'; const p = a / r; return `<span class="chip ${p >= .75 ? 'c-ok' : p >= .4 ? 'c-amb' : 'c-red'}">${Math.round(p * 100)}%</span>`; };
const compOf = m => { const c = m.contact; if (c) { const co = DB.compBy[c.compGuid]; return { name: co ? co.name : (c.firma || m.firmaTxt || '—'), guid: c.compGuid, crm: !!co }; } return { name: m.firmaTxt || '—', guid: '', crm: false }; };
function mktPeople() {
  const by = {};
  DB.mkt.forEach(m => { const k = m.mail || 'id' + m.id; const p = by[k] = by[k] || { mail: m.mail, name: m.name, tel: m.tel, rows: [], contact: null, comp: null };
    p.rows.push(m); if (m.contact) p.contact = m.contact; if (!p.name && m.name) p.name = m.name; });
  return Object.values(by).map(p => { p.comp = compOf(p.rows.find(r => r.contact) || p.rows[0]); p.reg = p.rows.length; p.att = p.rows.filter(r => r.obecny === true).length; p.abs = p.rows.filter(r => r.obecny === false).length;
    p.rows.sort((a, b) => (b.web.date || 0) - (a.web.date || 0)); p.last = p.rows[0].web.date; p.lastAtt = (p.rows.find(r => r.obecny) || {}).web; p.crm = !!p.contact;
    const g = p.comp.guid; p.openOpps = g ? DB.sales.filter(o => o.compGuid === g && o.grp === 'open').length : 0; p.tecs = g ? DB.tecs.some(o => o.compGuid === g && o.grp !== 'demo' && o.start && o.end && o.start <= TODAY && o.end >= TODAY) : false; return p; });
}
const mFilt = P => { const F = ST.mk; return P.filter(p => (!F.crm || (F.crm === 'crm' ? p.crm : !p.crm)) && p.reg >= F.min && (!F.att || (F.att === 'never' ? p.att === 0 : p.att > 0))
  && (!F.web || p.rows.some(r => r.web.guid === F.web)) && (!F.q || lc(p.name + ' ' + p.mail + ' ' + p.comp.name).includes(lc(F.q)))); };
const evChips = p => p.rows.map(r => `<span class="chip ${r.obecny ? 'c-ok' : r.obecny === false ? 'c-red' : 'c-mut'}" title="${esc(r.web.title)} · ${dpl(r.web.date)} · ${r.obecny ? 'obecny' : r.obecny === false ? 'nieobecny' : 'brak informacji'}">${esc(r.web.title.length > 22 ? r.web.title.slice(0, 21) + '…' : r.web.title)}</span>`).join('');
const mkFilters = (withWeb = true) => { const F = ST.mk; const ws = DB.webinars.filter(w => DB.mkt.some(m => m.web === w)).sort((a, b) => (b.date || 0) - (a.date || 0));
  return `<div class="filters" style="border:0;padding:0;margin-bottom:10px"><input type="search" id="mkQ" placeholder="Szukaj osoby / firmy / e-mail…" value="${esc(F.q)}" style="width:260px">
  <div class="seg" id="mkCrm">${[['','Wszyscy'],['crm','W CRM'],['out','Spoza CRM']].map(([k, l]) => `<button data-v="${k}" class="${F.crm === k ? 'on' : ''}">${l}</button>`).join('')}</div>
  <div class="seg" id="mkAtt">${[['','Wszyscy'],['yes','Byli min. raz'],['never','Zapisani, nigdy nie byli']].map(([k, l]) => `<button data-v="${k}" class="${F.att === k ? 'on' : ''}">${l}</button>`).join('')}</div>
  <select id="mkMin">${[1, 2, 3, 5].map(n => `<option value="${n}" ${F.min === n ? 'selected' : ''}>${n === 1 ? 'Dowolna liczba zapisów' : 'min. ' + n + ' zapisy'}</option>`).join('')}</select>
  ${withWeb ? `<select id="mkWeb" style="max-width:300px"><option value="">Wszystkie wydarzenia</option>${ws.map(w => `<option value="${w.guid}" ${F.web === w.guid ? 'selected' : ''}>${dpl(w.date)} · ${esc(w.title)}</option>`).join('')}</select>` : ''}
  <button class="btn gray" id="mkReset">Wyczyść</button>${ME.staff ? `<button class="btn" id="mkMatch" style="margin-left:auto" title="Uzupełnia GUIDKontaktu w MarketingKontakty, gdy e-mail pasuje do kontaktu w Contacts">${svg('refresh')} Dopasuj kontakty po e-mailu</button>` : ''}</div>`; };
const bindMk = () => { const F = ST.mk;
  if ($('#mkQ')) $('#mkQ').onchange = e => { F.q = e.target.value.trim(); render(); };
  document.querySelectorAll('#mkCrm button').forEach(b => b.onclick = () => { F.crm = b.dataset.v; render(); });
  document.querySelectorAll('#mkAtt button').forEach(b => b.onclick = () => { F.att = b.dataset.v; render(); });
  if ($('#mkMin')) $('#mkMin').onchange = e => { F.min = +e.target.value; render(); };
  if ($('#mkWeb')) $('#mkWeb').onchange = e => { F.web = e.target.value; render(); };
  if ($('#mkReset')) $('#mkReset').onclick = () => { ST.mk = { q: '', crm: '', min: 1, att: '', web: '' }; render(); };
  if ($('#mkMatch')) $('#mkMatch').onclick = async e => { const b = e.currentTarget, todo = DB.mkt.filter(m => !m.guidK && m.mail && DB.contactByMail[m.mail]);
    if (!todo.length) return toast('Wszystkie pasujące zapisy mają już GUIDKontaktu', 'ok');
    b.disabled = true; let ok = 0;
    for (const m of todo) { const c = DB.contactByMail[m.mail]; try { await patchItem('MarketingKontakty', m.id, { GUIDKontaktu: c.guid }); m.guidK = c.guid; m.contact = c; ok++; } catch (er) { console.warn(er); } }
    toast(`Dopasowano ${ok} z ${todo.length} zapisów`, ok === todo.length ? 'ok' : 'err'); render(); };
  document.querySelectorAll('tr').forEach(tr => { const a = tr.querySelector('[data-mweb]'); if (a) a.onclick = () => { ST.mk.web = a.dataset.mweb; go('marketing', 'm-osoby'); }; });
};
VIEWS['m-osoby'] = () => { const all = mktPeople(), P = mFilt(all), regs = DB.mkt.length, att = DB.mkt.filter(m => m.obecny).length;
  const cols = [{ h: 'Uczestnik', key: 'name', f: p => `<b>${esc(p.name || '—')}</b><div style="font-size:11px;color:#9CA3AF">${esc(p.mail)}${p.contact && p.contact.stan ? ' · ' + esc(p.contact.stan) : ''}</div>` },
    { h: 'Firma', v: p => p.comp.name, f: p => (p.comp.crm ? compLink(p.comp.name, p.comp.guid) : esc(p.comp.name)) + (p.tecs ? ' <span class="chip c-vio" title="Aktywny TECS">TECS</span>' : '') + (p.openOpps ? ` <span class="chip c-br" title="Otwarte szanse sprzedaży">${p.openOpps} opps</span>` : '') },
    { h: 'CRM', v: p => p.crm ? 1 : 0, f: p => p.crm ? '<span class="chip c-ok">w CRM</span>' : '<span class="chip c-amb">brak</span>' },
    { h: 'Zapisy', key: 'reg', num: 1 }, { h: 'Obecny', key: 'att', num: 1 }, { h: 'Nieobecny', key: 'abs', num: 1 }, { h: 'Frekwencja', v: p => p.att / p.reg, num: 1, f: p => attChip(p.att, p.reg) },
    { h: 'Ostatni zapis', v: p => p.last, f: p => dpl(p.last) }, { h: 'Wydarzenia (zielone = był)', v: p => p.reg, f: evChips }];
  return `<div class="card panel">${ptitle('users', '#5B6CDB', '#EEF0FC', 'Uczestnicy wydarzeń', 'MarketingKontakty, osoba = adres e-mail · dopasowanie do Contacts po e-mailu (GUIDKontaktu)')}
    <div class="kpis">${kpi('Osoby', all.length, `${all.filter(p => p.crm).length} w CRM · ${all.filter(p => !p.crm).length} spoza CRM`, 'users')}${kpi('Zapisy', regs, `${pct(att, regs)} frekwencji`, 'list', '#0D9488', '#E0F5F3')}
    ${kpi('Wracają (≥2 zapisy)', all.filter(p => p.reg > 1).length, `${all.filter(p => p.att > 1).length} było ≥2 razy`, 'refresh', '#16A34A', '#E6F6EE')}${kpi('Zapisani, ani razu nie byli', all.filter(p => !p.att).length, 'do follow-upu z nagraniem', 'alert', '#D97706', '#FEF3E2')}
    ${kpi('Z firm z otwartą szansą / TECS', all.filter(p => p.openOpps || p.tecs).length, 'ciepłe kontakty dla handlowców', 'target', '#7C3AED', '#F1EAFE')}</div>
    ${mkFilters()}${table('mko', cols, P, { k: 3, asc: false })}</div>`; };
AFTER['m-osoby'] = bindMk;
VIEWS['m-firmy'] = () => { const P = mFilt(mktPeople()), by = {};
  P.forEach(p => { const k = p.comp.crm ? 'g:' + p.comp.guid : 't:' + lc(p.comp.name); const x = by[k] = by[k] || { name: p.comp.name, guid: p.comp.guid, crm: p.comp.crm, ppl: [], reg: 0, att: 0, ev: new Set(), openOpps: p.openOpps, tecs: p.tecs, last: null };
    x.ppl.push(p); x.reg += p.reg; x.att += p.att; p.rows.forEach(r => { x.ev.add(r.web.guid); if (r.web.date && (!x.last || r.web.date > x.last)) x.last = r.web.date; }); });
  const L = Object.values(by), ac = g => (DB.compBy[g] || {}).ac;
  const cols = [{ h: 'Firma', key: 'name', f: c => (c.crm ? compLink(c.name, c.guid) : esc(c.name)) + (c.crm ? '' : ' <span class="chip c-amb" title="Brak dopasowania do firmy w CRM">spoza CRM</span>') + (c.crm && ac(c.guid) ? ' <span class="chip c-mut">Academic</span>' : '') },
    { h: 'Osoby', v: c => c.ppl.length, num: 1 }, { h: 'Wydarzenia', v: c => c.ev.size, num: 1 }, { h: 'Zapisy', key: 'reg', num: 1 }, { h: 'Obecności', key: 'att', num: 1 }, { h: 'Frekwencja', v: c => c.att / c.reg, num: 1, f: c => attChip(c.att, c.reg) },
    { h: 'Ostatnio', v: c => c.last, f: c => dpl(c.last) }, { h: 'Sprzedaż', v: c => c.openOpps + (c.tecs ? 100 : 0), f: c => (c.tecs ? '<span class="chip c-vio">aktywny TECS</span>' : '') + (c.openOpps ? `<span class="chip c-br">${c.openOpps} otwarte szanse</span>` : '') || '<span style="color:#9CA3AF">—</span>' },
    { h: 'Uczestnicy', v: c => c.ppl.length, f: c => c.ppl.sort((a, b) => b.att - a.att).map(p => `<span title="${esc(p.mail)}">${esc(p.name || p.mail)} <span style="color:#9CA3AF">${p.att}/${p.reg}</span></span>`).join(', ') }];
  return `<div class="card panel">${ptitle('FIRMY', '#0D9488', '#E0F5F3', 'Firmy na wydarzeniach', 'Firma z CRM przez kontakt (Contacts → IdentyfikatorCompanies); osoby spoza CRM grupowane po polu „Firma” z formularza zapisu')}
    <div class="kpis">${kpi('Firmy z CRM', L.filter(c => c.crm).length, `${L.filter(c => !c.crm).length} nazw spoza CRM`, 'FIRMY', '#0D9488', '#E0F5F3')}${kpi('Firmy z ≥2 wydarzeń', L.filter(c => c.ev.size > 1).length, '', 'refresh', '#16A34A', '#E6F6EE')}
    ${kpi('Klienci z aktywnym TECS', L.filter(c => c.tecs).length, 'szansa na upsell / szkolenia', 'TECSY', '#7C3AED', '#F1EAFE')}${kpi('Firmy z otwartą szansą', L.filter(c => c.openOpps).length, '', 'OPPSY')}</div>
    ${mkFilters()}${table('mkf', cols, L, { k: 3, asc: false })}</div>`; };
AFTER['m-firmy'] = bindMk;
VIEWS['m-web'] = () => { const L = DB.webinars.map(w => { const r = DB.mkt.filter(m => m.web === w); if (!r.length) return null;
    const first = r.filter(m => !DB.mkt.some(o => o.mail === m.mail && o.web.date && w.date && o.web.date < w.date)).length;
    return { w, reg: r.length, att: r.filter(m => m.obecny).length, crm: r.filter(m => m.contact).length, nowi: first, ret: r.length - first, warm: r.filter(m => { const g = m.contact && m.contact.compGuid; return g && DB.sales.some(o => o.compGuid === g && o.grp === 'open'); }).length }; }).filter(Boolean);
  const cols = [{ h: 'Data', v: x => x.w.date, f: x => dpl(x.w.date) }, { h: 'Wydarzenie', v: x => x.w.title, f: x => `<span class="lnk" data-mweb="${x.w.guid}" title="Pokaż uczestników">${esc(x.w.title)}</span>${x.w.grupa ? ` <span class="chip c-mut">${esc(x.w.grupa)}</span>` : ''}` },
    { h: 'Zapisani', key: 'reg', num: 1 }, { h: 'Obecni', key: 'att', num: 1 }, { h: 'Frekwencja', v: x => x.att / x.reg, num: 1, f: x => attChip(x.att, x.reg) }, { h: 'W CRM', key: 'crm', num: 1, f: x => `${x.crm} <span style="color:#9CA3AF">(${pct(x.crm, x.reg)})</span>` },
    { h: 'Nowe osoby', key: 'nowi', num: 1 }, { h: 'Powracające', key: 'ret', num: 1 }, { h: 'Z firm z otwartą szansą', key: 'warm', num: 1 }];
  const regs = sum(L, x => x.reg), att = sum(L, x => x.att);
  return `<div class="card panel">${ptitle('KALENDARZ', '#D97706', '#FEF3E2', 'Wydarzenia (lista Webinary)', 'Kliknij tytuł, żeby zobaczyć uczestników')}
    <div class="kpis">${kpi('Wydarzenia', L.length, '', 'KALENDARZ', '#D97706', '#FEF3E2')}${kpi('Zapisy', regs, `średnio ${Math.round(regs / Math.max(1, L.length))} na wydarzenie`, 'list')}${kpi('Obecni', att, pct(att, regs) + ' frekwencji', 'check', '#16A34A', '#E6F6EE')}</div>
    ${table('mkw', cols, L, { k: 0, asc: false })}</div>`; };
AFTER['m-web'] = bindMk;

/* ================= FIRMY — lista i karta firmy (jak w Power Apps) ================= */
const compStatusCls = s => ({ 'Klient': 'c-ok', 'Prospekt': 'c-amb', 'Prospect': 'c-amb', 'Lead': 'c-blue', 'Nieaktywny': 'c-mut' }[s] || 'c-br');
const mapsUrl = c => `https://www.google.com/maps/dir/?api=1&travelmode=driving&destination=${encodeURIComponent((c.ulica || '') + ', ' + (c.kod || '') + ' ' + (c.miasto || '') + ', Polska')}`;
const nipFmt = nip => { const n = String(nip || '').toUpperCase().replace(/\s|-/g, '').replace(/^PL/, ''); return n ? (n.length === 10 ? n.replace(/(\d{3})(\d{2})(\d{2})(\d{3})/, '$1-$2-$3-$4') : n) : 'brak'; };
const addrText = c => (c.ulica || c.miasto) ? `ul. ${c.ulica || '—'}, ${c.kod || ''} ${c.miasto || ''}`.replace(/\s+/g, ' ').trim() : 'brak adresu';
function companiesList() { const F = ST.lf;
  return DB.comp.filter(c => !/^mesco\b/i.test(c.name))
    .filter(c => (!F.owner || c.opiekun === F.owner) && (!F.status || c.status1 === F.status) && (!F.q || lc(c.name + ' ' + c.pelna + ' ' + c.miasto + ' ' + c.nip).includes(lc(F.q))))
    .sort((a, b) => a.name.localeCompare(b.name, 'pl'));
}
const fCard = c => { const ks = DB.contacts.filter(k => k.compGuid === c.guid);
  return `<div class="fcard" data-firma="${c.id}">
    <div class="fc-top"><div class="fc-logo">${svg('FIRMY', '#5B6CDB')}</div>
      <div class="fc-name"><div class="t" title="${esc(c.name)}">${esc(c.name)}</div><div class="s" title="${esc(c.pelna)}">${esc(c.pelna || '—')}</div></div>
      <div class="fc-badges">${c.status1 ? `<span class="chip ${compStatusCls(c.status1)}">${esc(c.status1)}</span>` : ''}${c.oddzial ? '<span class="chip c-red">Oddział</span>' : ''}</div></div>
    <div class="fc-div"></div>
    <div class="fc-row"><a class="fc-item lnk" href="${mapsUrl(c)}" target="_blank" rel="noopener" title="Nawiguj w Google Maps" onclick="event.stopPropagation()">${svg('target')}${esc(addrText(c))}</a>
      <span class="fc-item" title="Kopiuj NIP" data-copynip="${esc(c.nip)}">${svg('tag')}NIP ${esc(nipFmt(c.nip))}</span>
      <span class="fc-item"><span class="av" style="width:22px;height:22px;flex:0 0 22px;font-size:9px">${initials(c.opiekun)}</span>${esc(c.opiekun || 'brak opiekuna')}</span></div>
    <div class="fc-contacts">${ks.length ? ks.slice(0, 3).map(k => `<span class="chip c-mut" title="${esc([k.mail, k.tel].filter(Boolean).join(' · '))}">${esc(k.name || k.mail || '—')}</span>`).join('') + (ks.length > 3 ? `<span class="chip c-br">+${ks.length - 3}</span>` : '') : '<span style="color:#9CA3AF;font-size:11.5px">Brak kontaktów</span>'}</div></div>`; };
VIEWS.lista = () => { const F = ST.lf, L = companiesList();
  const owners = [...new Set(DB.comp.map(c => c.opiekun).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const statuses = [...new Set(DB.comp.map(c => c.status1).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  return `<div class="card panel">${ptitle('FIRMY', '#0D9488', '#E0F5F3', 'Firmy', `${L.length} firm na liście`)}
    <div class="filters" style="border:0;padding:0;margin-bottom:10px">
      <input type="search" id="lfQ" placeholder="Szukaj: nazwa, miasto lub NIP…" value="${esc(F.q)}" style="width:260px">
      <select id="lfOwner"><option value="">Opiekun</option>${owners.map(o => `<option ${o === F.owner ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
      <select id="lfStatus"><option value="">Status</option>${statuses.map(s => `<option ${s === F.status ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select>
      <button class="btn gray" id="lfReset">Wyczyść</button>
      ${ME.staff ? `<a class="btn pri" style="margin-left:auto" href="${SPU}Companies/NewForm.aspx" target="_blank" rel="noopener">+ Dodaj firmę</a>` : ''}</div>
    <div class="fgrid-cards">${L.length ? L.map(fCard).join('') : '<div class="empty">Brak firm dla wybranych filtrów</div>'}</div></div>`; };
AFTER.lista = () => { const F = ST.lf;
  $('#lfQ').onchange = e => { F.q = e.target.value.trim(); render(); };
  $('#lfOwner').onchange = e => { F.owner = e.target.value; render(); };
  $('#lfStatus').onchange = e => { F.status = e.target.value; render(); };
  $('#lfReset').onclick = () => { ST.lf = { q: '', owner: '', status: '' }; render(); };
  document.querySelectorAll('[data-firma]').forEach(el => el.onclick = e => { if (e.target.closest('a,[data-copynip]')) return; go('firmy', 'karta', el.dataset.firma); });
  document.querySelectorAll('[data-copynip]').forEach(el => el.onclick = e => { e.stopPropagation(); copyText(el.dataset.copynip, 'Skopiowano NIP'); });
};
const curFirma = () => DB.comp.find(c => c.id === ST.firmId);
VIEWS.karta = () => { const c = curFirma();
  if (!c) return `<div class="card panel"><div class="empty">Nie znaleziono firmy #${esc(ST.firmId)} — mogła zostać usunięta.<br><br><button class="btn" id="fkBack0">Wróć do listy</button></div></div>`;
  if (!ST.fk || ST.fk.id !== c.id) ST.fk = { id: c.id, tecsAll: false, salesAll: false };
  const tecsAll = DB.tecs.filter(o => o.compGuid === c.guid && o.grp !== 'demo').sort((a, b) => (b.end || 0) - (a.end || 0));
  const tecsOpen = tecsAll.filter(o => o.grp === 'open'), tecsShown = ST.fk.tecsAll ? tecsAll : (tecsOpen.length ? tecsOpen : tecsAll);
  const salesAll = DB.sales.filter(o => o.compGuid === c.guid).sort((a, b) => (b.close || 0) - (a.close || 0));
  const salesOpen = salesAll.filter(o => o.grp === 'open'), salesShown = ST.fk.salesAll ? salesAll : (salesOpen.length ? salesOpen : salesAll);
  const demoL = demos(true).filter(d => d.compGuid === c.guid);
  const notes = [...new Set([...(DB.cNotes[c.guid] || []), ...(DB.cNotes['n:' + lc(c.name)] || [])])].sort((a, b) => (b.data || 0) - (a.data || 0));
  const contacts = DB.contacts.filter(k => k.compGuid === c.guid).sort((a, b) => (a.name || '').localeCompare(b.name || '', 'pl'));
  const sup = DB.sup[c.guid], szk = DB.szk[c.guid];
  const tCols = [{ h: 'TECS', key: 'id', f: tecsLink }, { h: 'Etap', key: 'stage', f: o => stageChip(o.stage) }, { h: 'Koniec', key: 'end', f: o => dpl(o.end) }, { h: 'Wartość', key: 'value', num: 1, f: o => fmt(o.value) }];
  const sCols = [{ h: 'Szansa', key: 'name', f: oppLink }, { h: 'Etap', key: 'stage', f: o => `<span class="chip c-br">${esc(o.stage || '—')}</span>` }, { h: 'Zamknięcie', key: 'close', f: o => dpl(o.close) }, { h: 'Wartość', key: 'eur', num: 1, f: o => eur(o.eur) }];
  const dCols2 = [{ h: 'Demo', key: 'id', f: tecsLink }, { h: 'Produkty', v: d => d.prods.join(', '), f: d => d.prods.length ? d.prods.map(p => `<span class="chip c-mut">${esc(p.replace(/^Ansys /, ''))}</span>`).join('') : '—' }, { h: 'Start', key: 'start', f: d => dpl(d.start) }, { h: 'Koniec', key: 'end', f: d => dpl(d.end) }];
  return `<div class="det">
  <div class="card dhead">${backBtn('fkBack')}
    <div class="dt"><div class="t">${esc(c.pelna || c.name)}</div><div class="s">${c.numerAnsys ? `Opiekun: ${esc(c.opiekun || '—')} · Numer klienta Ansys: ${esc(c.numerAnsys)}` : `Opiekun: ${esc(c.opiekun || '—')}`}</div>
      <div class="pills"><a class="pill lnk" href="${mapsUrl(c)}" target="_blank" rel="noopener" style="background:#F3F4F6;color:#374151">${esc(addrText(c))}</a>
        <span class="pill" style="background:#F3F4F6;color:#374151;cursor:pointer" data-copynip="${esc(c.nip)}" title="Kopiuj NIP">NIP ${esc(nipFmt(c.nip))}</span>
        ${c.status1 ? `<span class="pill" style="background:#F1EAFE;color:#7C3AED">● ${esc(c.status1)}</span>` : ''}</div></div>
    <div class="dr"><div style="display:flex;gap:10px">
        <div style="flex:1;text-align:center"><div style="font-size:10px;color:#9CA3AF">TECS</div><div style="font-weight:600">${c.tecsh ? fmt(c.tecsh) + ' h' : '—'}</div></div>
        <div style="flex:1;text-align:center"><div style="font-size:10px;color:#9CA3AF">Support Day</div><div style="font-weight:600">${c.suppDay ? fmt(c.suppDay) + ' h' : '—'}</div></div>
        <div style="flex:1;text-align:center"><div style="font-size:10px;color:#9CA3AF">PreSales</div><div style="font-weight:600">${c.presh ? fmt(c.presh) + ' h' : '—'}</div></div></div>
      <a class="btn" href="${SPU}Companies/EditForm.aspx?ID=${c.id}" target="_blank" rel="noopener">${svg('ext')} Edytuj firmę</a></div></div>
  <div class="dgrid dgrid3">
    <div class="card dc">${ptitle('TECSY', '#2F6FD6', '#E8F0FD', 'Opps TECS', tecsAll.length + ' pozycji')}
      <div class="seg" style="margin-bottom:8px"><button data-tsg="0" class="${!ST.fk.tecsAll ? 'on' : ''}">Bieżące</button><button data-tsg="1" class="${ST.fk.tecsAll ? 'on' : ''}">Archiwalne</button></div>
      ${table('fkt', tCols, tecsShown, { k: 2, asc: false }, { empty: 'Brak pozycji TECS' })}</div>
    <div class="card dc">${ptitle('OPPSY', '#16A34A', '#E6F6EE', 'Szanse sprzedaży', salesAll.length + ' pozycji')}
      <div class="seg" style="margin-bottom:8px"><button data-ssg="0" class="${!ST.fk.salesAll ? 'on' : ''}">Aktywne</button><button data-ssg="1" class="${ST.fk.salesAll ? 'on' : ''}">Zamknięte</button></div>
      ${table('fks', sCols, salesShown, { k: 2, asc: false }, { empty: 'Brak szans sprzedaży' })}</div>
    <div class="card dc">${ptitle('DEMO', '#D97706', '#FEF3E2', 'Kody demo', demoL.length + ' pozycji')}
      ${table('fkd', dCols2, demoL, { k: 2, asc: false }, { empty: 'Brak kodów demo' })}</div></div>
  <div class="dgrid"><div>
      <div class="card dc">${ptitle('note', '#7C3AED', '#F1EAFE', 'Uwagi')}<div style="font-size:12.5px;color:${c.uwagi ? '#374151' : '#9CA3AF'};white-space:pre-line">${esc(c.uwagi || 'Brak uwag dla tej firmy.')}</div></div>
      <div class="card dc">${ptitle('note', '#5B6CDB', '#EEF0FC', `Notatki (${notes.length})`, '', `<button class="btn pri" id="fkNote">+ Dodaj notatkę</button>`)}
        <div class="dnotes">${notes.length ? notes.slice(0, 20).map(n => `<div class="dn" data-n="${n.id}"><div><div class="h">${dpl(n.data)} · ${esc(n.osoba || '—')} · ${esc(n.rodzaj)}</div><div class="x">${esc(String(n.text).replace(/\n/g, ' '))}</div></div>
          ${n.fu ? `<span class="chip ${n.fuDone ? 'c-mut' : n.fu < TODAY ? 'c-red' : 'c-amb'}">FollUp ${dpl(n.fu).slice(0, 5)}${n.fuDone ? ' ✓' : ''}</span>` : ''}${svg('chevR', '#9CA3AF')}</div>`).join('') : '<div class="empty" style="padding:20px">Brak notatek</div>'}</div></div>
      <div class="card dc"><div class="kpis">
        <div data-open="support" style="cursor:pointer">${kpi('Support 12 mies.', sup ? sup.n365 : 0, sup && sup.last ? 'ostatni: ' + dpl(sup.last) : 'brak zgłoszeń', 'SUPPORTY', '#0D9488', '#E0F5F3')}</div>
        <div data-open="szkolenia" style="cursor:pointer">${kpi('Szkolenia gratis 12 mies.', szk ? eur(szk.A + szk.B) : eur(0), szk ? szk.n + ' wpisów' : '', 'SZKOLENIA', '#D97706', '#FEF3E2')}</div>
        <div data-open="stanpos" style="cursor:pointer">${kpi('Stan posiadania', (DB.stanPos[c.guid] || []).length + (DB.licTecs[c.guid] || []).length, 'licencje bez TECS i z TECS', 'TECSY', '#0D9488', '#E0F5F3')}</div></div></div></div>
    <div class="card dc">${ptitle('users', '#5B6CDB', '#EEF0FC', `Kontakty (${contacts.length})`, '', `<a class="btn" href="${SPU}Contacts/NewForm.aspx" target="_blank" rel="noopener">+ Kontakt</a>`)}
      <input type="search" id="fkSearch" placeholder="Szukaj osoby…" style="width:100%;margin-bottom:8px">
      <div class="dnotes" id="fkContacts">${contacts.length ? contacts.map(k => `<div class="dn" data-kname="${esc(lc(k.name))}" style="cursor:default"><div class="av" style="width:30px;height:30px;flex:0 0 30px;font-size:10.5px">${initials(k.name || k.mail)}</div>
        <div><div class="h">${esc(k.name || '(bez nazwiska)')}${k.stan ? ' · <span style="font-weight:400;color:#6B7280">' + esc(k.stan) + '</span>' : ''}</div><div class="x">${[k.mail, k.tel].filter(Boolean).map(esc).join('  ·  ') || '—'}</div></div>
        ${k.tel ? `<a class="btn" href="tel:${esc(k.tel.replace(/\s/g, ''))}" title="Zadzwoń" style="padding:0 8px">${svg('phone', '#16A34A')}</a>` : ''}</div>`).join('') : '<div class="empty" style="padding:20px">Brak kontaktów</div>'}</div></div>
  </div></div>`; };
AFTER.karta = () => { const back = () => goBack(() => go('firmy', 'lista'));
  if ($('#fkBack0')) { $('#fkBack0').onclick = back; return; }
  const c = curFirma();
  $('#fkBack').onclick = back;
  document.querySelectorAll('[data-tsg]').forEach(b => b.onclick = () => { ST.fk.tecsAll = b.dataset.tsg === '1'; render(); });
  document.querySelectorAll('[data-ssg]').forEach(b => b.onclick = () => { ST.fk.salesAll = b.dataset.ssg === '1'; render(); });
  document.querySelectorAll('[data-copynip]').forEach(el => el.onclick = () => copyText(el.dataset.copynip, 'Skopiowano NIP'));
  $('#fkNote').onclick = () => noteModal({ firma: c.name, guid: c.guid, osoba: '', tel: '', contact: '', etap: '', etapP: '', opps: '', oppName: '', raw: { IdentyfikatorCompanies: c.guidRaw || '', Opps_ID: '' } });
  document.querySelectorAll('[data-n]').forEach(d => d.onclick = () => { const n = DB.notes.find(z => z.id === +d.dataset.n);
    openModal(`${mHead('note', '#5B6CDB', '#EEF0FC', `${dpl(n.data)}  ·  ${esc(n.osoba || '—')}  ·  ${esc(n.rodzaj)}`, `dodał(a): ${esc(n.creator || '—')}${n.fu ? '  ·  follow-up: ' + dpl(n.fu) : ''}`)}
      <div class="ntext">${esc(n.text || '')}</div><div class="mfoot">${n.tel ? `<a class="btn" href="tel:${esc(n.tel.replace(/\s/g, ''))}">${svg('phone')} Zadzwoń</a>` : ''}<a class="btn" href="${SPU}Notes/EditForm.aspx?ID=${n.id}" target="_blank" rel="noopener">${svg('ext')} Edytuj w SharePoint</a><span style="flex:1"></span><button class="btn pri" data-close style="height:36px;padding:0 20px">Zamknij</button></div>`); });
  const sEl = $('#fkSearch'); if (sEl) sEl.oninput = () => { const q = lc(sEl.value); document.querySelectorAll('#fkContacts [data-kname]').forEach(el => el.style.display = !q || el.dataset.kname.includes(q) ? '' : 'none'); };
  const openers = { support: supportModal, szkolenia: szkoleniaModal, stanpos: stanPosiadaniaModal };
  document.querySelectorAll('[data-open]').forEach(el => el.onclick = () => openers[el.dataset.open](c));
};
/* --- Supporty / Szkolenia / Stan posiadania — okna z karty firmy --- */
function supportModal(c) {
  const all = (DB.supList[c.guid] || []).slice().sort((a, b) => (b.data || 0) - (a.data || 0));
  const st = { osoba: '', creator: '' };
  const osoby = [...new Set(all.map(s => s.osoba).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const creators = [...new Set(all.map(s => s.creator).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const typCls = t => t === 'Support Day' ? ['#D97706', '#FEF3E2'] : t === 'PreSales' ? ['#5B6CDB', '#EEF0FC'] : ['#2F6FD6', '#E8F0FD'];
  const rowHtml = s => { const [tc, tb] = typCls(s.typ); return `<div class="splist-item"><div class="top"><b style="flex:1">${esc(s.osoba || '—')}</b><span class="chip" style="color:${tc};background:${tb}">${esc(s.typ)}</span><span class="chip ${s.closed ? 'c-ok' : 'c-red'}">${s.closed ? 'Zamknięty' : 'Otwarty'}</span>
      <a class="btn" href="${SPU}Support/EditForm.aspx?ID=${s.id}" target="_blank" rel="noopener">Zobacz →</a></div>
      <div class="meta">${fmt(s.czas)} h  ·  ${esc(s.creator || '—')}  ·  ${dpl(s.data)}</div>
      ${s.opis ? `<div class="opis">${esc(s.opis)}</div>` : ''}</div>`; };
  openModal(`${mHead('SUPPORTY', '#0D9488', '#E0F5F3', 'Supporty', `${esc(c.pelna || c.name)} · ${all.length} zgłoszeń`)}
    <div class="filters" style="border:0;padding:8px 0 0;margin-bottom:0">
      <select id="spOsoba"><option value="">Osoba</option>${osoby.map(o => `<option ${o === st.osoba ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
      <select id="spCreator"><option value="">Wykonał</option>${creators.map(o => `<option ${o === st.creator ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></div>
    <div class="splist" id="spList" style="max-height:420px;overflow:auto;margin-top:10px"></div>`, 760);
  const draw = () => { const L = all.filter(s => (!st.osoba || s.osoba === st.osoba) && (!st.creator || s.creator === st.creator));
    $('#spList').innerHTML = L.length ? L.map(rowHtml).join('') : '<div class="empty" style="padding:20px">Brak zgłoszeń</div>'; };
  draw();
  $('#spOsoba').onchange = () => { st.osoba = $('#spOsoba').value; draw(); };
  $('#spCreator').onchange = () => { st.creator = $('#spCreator').value; draw(); };
}
function szkoleniaModal(c) {
  const all = (DB.szkList[c.guid] || []).slice().sort((a, b) => (a.data || 0) - (b.data || 0));
  openModal(`${mHead('SZKOLENIA', '#D97706', '#FEF3E2', 'Szkolenia', `${esc(c.pelna || c.name)} · ${all.length} uczestnictw`)}
    <div class="splist" style="max-height:440px;overflow:auto;margin-top:10px">${all.length ? all.map(s => `<div class="splist-item"><div class="top"><b>${esc(s.nazwa)}</b></div><div class="meta">${dpl(s.data)}  ·  ${esc(s.osoba || '—')}</div></div>`).join('') : '<div class="empty" style="padding:20px">Brak szkoleń dla tej firmy</div>'}</div>`);
}
function stanPosiadaniaModal(c) {
  let left = (DB.stanPos[c.guid] || []).slice();
  const right0 = DB.licTecs[c.guid] || [];
  const st = { all: false, adding: false, editing: null, delId: null };
  const rightShown = () => (st.all ? right0.slice() : right0.filter(l => !l.closed && (!l.end || l.end >= TODAY)))
    .sort((a, b) => st.all ? (b.end || 0) - (a.end || 0) : (a.end || 0) - (b.end || 0));
  openModal(`${mHead('TECSY', '#0D9488', '#E0F5F3', 'Stan posiadania', `${esc(c.pelna || c.name)}`)}
    <div class="spcols">
      <div class="spcol"><div class="spcol-hdr"><b>Licencje bez TECS</b><span class="sub" id="spLCount"></span></div>
        <div id="spLeft" class="splist" style="max-height:420px;overflow:auto"></div>
        <div class="desc" style="margin-top:8px">Dodaj ręcznie albo przenieś licencję z prawej listy strzałką.</div></div>
      <div class="spsep"></div>
      <div class="spcol"><div class="spcol-hdr"><b>Licencje z TECS</b><span class="sub" id="spRCount"></span>
        <label style="margin-left:auto;display:flex;align-items:center;gap:6px;font-size:11px;color:#6B7280"><input type="checkbox" id="spAll"> pokaż wszystkie</label></div>
        <div id="spRight" class="splist" style="max-height:420px;overflow:auto"></div></div>
    </div>`, 1040);
  const addForm = () => { const e = st.editing; return `<div class="spaddform" id="spForm">
    <label>Nazwa licencji<input type="text" id="spfName" value="${esc(e ? e.nazwa : '')}" style="width:220px"></label>
    <label>Liczba<input type="number" id="spfQty" min="0" value="${e ? e.liczba : ''}" style="width:80px"></label>
    <label>Koniec TECS<input type="date" id="spfEnd" value="${e && e.koniec ? ds(e.koniec) : ''}" style="width:150px"></label>
    <button class="btn pri" id="spfSave" style="height:34px">Zapisz</button>
    <button class="btn gray" id="spfCancel" style="height:34px">Anuluj</button></div>`; };
  const rowLeft = l => `<div class="splist-item">
    <div class="top"><b style="flex:1">${esc(l.nazwa || '—')}</b><span class="chip c-br">${l.liczba || 0} szt.</span>
      <button class="btn gray" data-ledit="${l.id}" title="Edytuj" style="padding:4px 6px">${svg('edit')}</button>
      ${ME.staff ? `<button class="btn gray" data-ldel="${l.id}" title="Usuń" style="padding:4px 6px">${svg('x')}</button>` : ''}</div>
    <div class="meta">${l.koniec ? 'Koniec TECS: ' + dpl(l.koniec) : 'bez daty końca'}</div>
    ${st.delId === l.id ? `<div class="spdelconfirm">Usunąć tę licencję?<span style="flex:1"></span><button class="btn gray" data-ldelno style="height:28px">Anuluj</button><button class="btn pri" data-ldelyes="${l.id}" style="height:28px;background:#DC2626;border-color:#DC2626">Usuń</button></div>` : ''}</div>`;
  const rowRight = l => { const days = l.end ? Math.round((l.end - TODAY) / 864e5) : null, col = days == null ? '#6B7280' : days <= 30 ? '#DC2626' : days <= 90 ? '#D97706' : '#16A34A';
    const pct = days == null ? 0 : Math.max(0, Math.min(1, days / 365));
    return `<div class="splist-item"><div class="top">
      <button class="btn gray" data-transfer="${esc(l.prod)}|${l.qty || 0}|${l.end ? ds(l.end) : ''}" title="Przenieś do licencji bez TECS" style="padding:4px 6px">${svg('chevL', '#5B6CDB')}</button>
      <b style="flex:1">${esc(l.prod || '—')}</b><span class="chip c-br">${l.qty || 0} szt.</span>
      ${l.tp ? '<span class="chip c-blue">TechPool</span>' : l.demo ? '<span class="chip c-vio">Demo</span>' : ''}</div>
      <div class="meta" style="color:${col};font-weight:600">${l.end ? dpl(l.end) : 'brak daty'}${days != null ? '  ·  ' + (days < 0 ? 'po terminie' : days + ' dni') : ''}</div>
      <div class="track"><div style="width:${Math.max(3, pct * 100)}%;background:${col}"></div></div>
      <div class="meta" style="margin-top:4px">${esc(l.oppName || '')}</div></div>`; };
  const drawLeft = () => { $('#spLCount').textContent = left.length + ' pozycji';
    $('#spLeft').innerHTML = (st.adding || st.editing ? addForm() : '<button class="btn pri" id="spAddBtn" style="margin-bottom:10px">+ Dodaj licencję</button>') +
      (left.length ? left.map(rowLeft).join('') : '<div class="empty" style="padding:16px">Brak licencji bez TECS</div>');
    bindLeft(); };
  const drawRight = () => { const L = rightShown(); $('#spRCount').textContent = L.length + ' pozycji';
    $('#spRight').innerHTML = L.length ? L.map(rowRight).join('') : '<div class="empty" style="padding:16px">Brak licencji z TECS</div>';
    $('#spRight').querySelectorAll('[data-transfer]').forEach(b => b.onclick = async () => {
      const [prod, qty, end] = b.dataset.transfer.split('|'); b.disabled = true;
      try { const f = { IdentyfikatorCompanies: c.guidRaw || c.guid, NazwaLicencji: prod, LiczbaLicencji: +qty || 0 }; if (end) f.KoniecTECS = isoNoon(toD(end + 'T12:00:00'));
        const res = await createItem('StanPosiadania', f); left.push({ id: res.id, nazwa: prod, liczba: +qty || 0, koniec: end ? toD(end + 'T12:00:00') : null });
        DB.stanPos[c.guid] = left; toast('Licencja przeniesiona do listy bez TECS', 'ok'); drawLeft();
      } catch (e) { toast('Błąd zapisu: ' + e.message, 'err'); b.disabled = false; } }); };
  const bindLeft = () => {
    if ($('#spAddBtn')) $('#spAddBtn').onclick = () => { st.adding = true; drawLeft(); };
    if ($('#spForm')) { $('#spfCancel').onclick = () => { st.adding = false; st.editing = null; drawLeft(); };
      $('#spfSave').onclick = async () => { const nazwa = $('#spfName').value.trim(); if (!nazwa) { toast('Podaj nazwę licencji', 'err'); return; }
        const qty = +$('#spfQty').value || 0, endV = $('#spfEnd').value, koniec = endV ? toD(endV + 'T12:00:00') : null;
        const f = { IdentyfikatorCompanies: c.guidRaw || c.guid, NazwaLicencji: nazwa, LiczbaLicencji: qty }; if (koniec) f.KoniecTECS = isoNoon(koniec);
        $('#spfSave').disabled = true;
        try {
          if (st.editing) { await patchItem('StanPosiadania', st.editing.id, f); Object.assign(st.editing, { nazwa, liczba: qty, koniec }); }
          else { const res = await createItem('StanPosiadania', f); left.push({ id: res.id, nazwa, liczba: qty, koniec }); }
          DB.stanPos[c.guid] = left; st.adding = false; st.editing = null; toast('Zapisano licencję', 'ok'); drawLeft();
        } catch (e) { toast('Błąd zapisu: ' + e.message, 'err'); $('#spfSave').disabled = false; } }; }
    document.querySelectorAll('[data-ledit]').forEach(b => b.onclick = () => { st.editing = left.find(l => l.id === +b.dataset.ledit); st.adding = false; drawLeft(); });
    document.querySelectorAll('[data-ldel]').forEach(b => b.onclick = () => { st.delId = +b.dataset.ldel; drawLeft(); });
    document.querySelectorAll('[data-ldelno]').forEach(b => b.onclick = () => { st.delId = null; drawLeft(); });
    document.querySelectorAll('[data-ldelyes]').forEach(b => b.onclick = async () => { const id = +b.dataset.ldelyes; b.disabled = true;
      try { await deleteItem('StanPosiadania', id); left = left.filter(l => l.id !== id); DB.stanPos[c.guid] = left; st.delId = null; toast('Licencja usunięta', 'ok'); drawLeft(); }
      catch (e) { toast('Błąd usuwania: ' + e.message, 'err'); } }); };
  drawLeft(); drawRight();
  $('#spAll').onchange = () => { st.all = $('#spAll').checked; drawRight(); };
}

/* ================= KLIENCI — wykorzystanie TECS ================= */
function clients() {
  const act = DB.tecs.filter(o => o.grp !== 'demo' && o.stage !== 'Rezygnacja z TECS' && o.start && o.end && o.start <= TODAY && o.end >= TODAY && o.compGuid);
  const by = {}; act.forEach(o => (by[o.compGuid] = by[o.compGuid] || []).push(o));
  return Object.entries(by).map(([g, x]) => { const s = DB.sup[g] || { n: 0, n90: 0, n365: 0, h365: 0, last: null, m: Array(12).fill(0) }, val = sum(x, o => o.value);
    return { guid: g, comp: x[0].comp, ac: x[0].ac, owner: [...new Set(x.map(o => o.owner))].join(', '), owners: x.map(o => o.owner), n: x.length, tp: x.some(o => o.tp), val, next: Math.min(...x.map(o => o.days)),
      s, ago: s.last ? Math.round((TODAY - s.last) / 864e5) : null, alert: s.n90 === 0, h10: val ? s.h365 / (val / 1e4) : null }; });
}
const spark = m => { const mx = Math.max(...m, 1); return `<svg class="spark" width="96" height="22">${m.map((v, i) => `<rect class="${v ? '' : 'z'}" x="${i * 8}" y="${v ? 22 - Math.max(2, v / mx * 20) : 20}" width="6" height="${v ? Math.max(2, v / mx * 20) : 2}" rx="1"><title>${DB.supMonths[i]}: ${v}</title></rect>`).join('')}</svg>`; };
VIEWS.klienci = () => {
  const K = clients().filter(c => (!ST.g.owner || c.owners.includes(ST.g.owner)) && (!ST.g.comp || lc(c.comp).includes(lc(ST.g.comp))) && (ST.g.seg === 'all' || (ST.g.seg === 'ac' ? c.ac : !c.ac)));
  const al = K.filter(c => c.alert), soon = al.filter(c => c.next <= 180);
  const cols = [{ h: 'Firma', key: 'comp', f: c => `${compLink(c.comp, c.guid)}${c.ac ? ' <span class="chip c-mut">Academic</span>' : ''}${c.tp ? ' <span class="chip c-vio">TP</span>' : ''}` }, { h: 'Opiekun TECS', key: 'owner' }, { h: 'Aktywne TECS', key: 'n', num: 1 }, { h: 'Wartość TECS', key: 'val', num: 1, f: c => fmt(c.val) },
    { h: 'Najbliższy koniec', key: 'next', num: 1, f: c => c.next <= 90 ? `<span class="chip c-amb">${c.next} dni</span>` : c.next + ' dni' }, { h: 'Wpisy 90 dni', v: c => c.s.n90, num: 1, f: c => c.s.n90 || '<span class="chip c-red">0</span>' }, { h: 'Wpisy 12 mies.', v: c => c.s.n365, num: 1, f: c => c.s.n365 },
    { h: 'Godziny 12 mies.', v: c => c.s.h365, num: 1, f: c => fmt(c.s.h365) }, { h: 'h / 10 tys. TECS', key: 'h10', num: 1, f: c => c.h10 == null ? '—' : c.h10.toFixed(1).replace('.', ',') },
    { h: 'Ostatni wpis', key: 'ago', num: 1, f: c => c.s.last ? `${dpl(c.s.last)} <span style="color:#9CA3AF">(${c.ago} dni)</span>` : '<span class="chip c-red">nigdy</span>' }, { h: `Support ${DB.supMonths[0]} → ${DB.supMonths[11]}`, v: c => c.s.n365, f: c => spark(c.s.m) },
    { h: 'Alert', v: c => c.alert ? (c.next <= 180 ? 2 : 1) : 0, f: c => c.alert ? `<span class="chip c-red">90 dni bez supportu</span>${c.next <= 180 ? '<br><span class="chip c-amb">odnowienie ≤180 dni</span>' : ''}` : '' }];
  return `<div class="card panel"><div class="kpis">${kpi('Klienci z aktywnym TECS', K.length, fmt(sum(K, c => c.val)) + ' wartości TECS', 'TECSY')}${kpi('Bez wpisu w Support od 90 dni', al.length, fmt(sum(al, c => c.val)) + ' wartości TECS', 'alert', '#DC2626', '#FEE2E2')}
    ${kpi('W tym odnowienie ≤180 dni', soon.length, 'najwyższe ryzyko rezygnacji', 'clock', '#D97706', '#FEF3E2')}${kpi('Wpisy support 12 mies.', fmt(sum(K, c => c.s.n365)), fmt(sum(K, c => c.s.h365)) + ' godzin', 'SUPPORTY', '#0D9488', '#E0F5F3')}</div>
    ${ptitle('SUPPORTY', '#0D9488', '#E0F5F3', 'Wykorzystanie TECS na kliencie', 'Aktywny TECS = dziś między Początek_TECS a Koniec_TECS (bez Demo i Rezygnacji, TP razem). Support powiązany po IdentyfikatorCompanies.')}
    ${table('kl', cols, K, { k: 11, asc: false })}</div>`;
};

/* ================= KODY DEMO ================= */
function demos(noG) {
  return (noG ? DB.tecs : gf(DB.tecs, true)).filter(o => o.grp === 'demo').map(d => {
    const after = DB.tecs.concat(DB.sales).filter(p => (p.compGuid === d.compGuid && d.compGuid) && p !== d && p.grp !== 'demo' && ((p.start || p.openD || p.close || p.end) && d.start && (p.start || p.openD || p.close || p.end) >= d.start));
    const next = after.sort((a, b) => (a.start || a.openD || a.close || a.end) - (b.start || b.openD || b.close || b.end))[0] || null;
    const prods = d.lines.map(l => l.prod).filter(Boolean);
    return { ...d, planned: !!(d.start && d.start > TODAY), active: d.days != null && d.days >= 0 && !(d.start && d.start > TODAY), ending: d.days != null && d.days >= 0 && d.days <= 7, next, nextKind: next ? (next.status1 !== undefined ? 'szansa' : 'TECS') : '', prods, len: d.start && d.end ? Math.round((d.end - d.start) / 864e5) : null };
  });
}
const dCols = () => [{ h: 'Demo', key: 'id', f: tecsLink }, { h: 'Firma', key: 'comp', f: d => compLink(d.comp, d.compGuid) }, { h: 'Opiekun', key: 'owner' }, { h: 'Produkty', v: d => d.prods.join(', '), f: d => d.prods.length ? d.prods.map(p => `<span class="chip c-mut">${esc(p.replace(/^Ansys /, ''))}</span>`).join('') : '<span style="color:#9CA3AF">—</span>' },
  { h: 'Start', key: 'start', f: d => dpl(d.start) }, { h: 'Koniec', key: 'end', f: d => dpl(d.end) }, { h: 'Dni', key: 'len', num: 1 },
  { h: 'Status', key: 'days', num: 1, f: d => d.planned ? `<span class="chip c-vio">zaplanowane od ${dpl(d.start)}</span>` : d.days == null ? '—' : d.days < 0 ? `<span class="chip c-mut">zakończone ${-d.days} dni temu</span>` : d.days <= 7 ? `<span class="chip c-amb">kończy się za ${d.days} dni</span>` : `<span class="chip c-blue">aktywne · ${d.days} dni</span>` },
  { h: 'Office', v: d => d.demoOffice ? 1 : 0, f: d => d.demoOffice ? '<span class="chip c-br">w biurze</span>' : '' }, { h: 'Kody wydał', key: 'demoAdm' },
  { h: 'Co dalej', v: d => d.next ? 1 : 0, f: d => d.next ? `<span class="chip c-ok">${d.nextKind} #${d.next.id}</span> <span style="font-size:11px;color:#6B7280">${esc(d.next.stage || d.next.status1 || '')}</span>` : (d.active ? '<span style="color:#9CA3AF">w trakcie</span>' : '<span class="chip c-amb">brak szansy</span>') },
  { h: 'Notatki', key: 'nNotes', num: 1 }];
VIEWS['demo-akt'] = () => { const D = demos(), act = D.filter(d => d.active || d.planned), end7 = act.filter(d => d.ending), endedNo = D.filter(d => !d.active && !d.next && d.days != null && d.days >= -30);
  return `<div class="card panel"><div class="kpis">${kpi('Aktywne i zaplanowane', act.length, D.filter(d => d.planned).length + ' zaplanowanych', 'DEMO', '#0D9488', '#E0F5F3')}${kpi('Kończą się w ciągu 7 dni', end7.length, 'czas na follow-up', 'clock', '#D97706', '#FEF3E2')}${kpi('Zakończone (30 dni) bez szansy', endedNo.length, 'brak szansy/TECS po demo', 'alert', '#DC2626', '#FEE2E2')}${kpi('Aktywne bez notatki', act.filter(d => !d.nNotes).length, '', 'note', '#D97706', '#FEF3E2')}</div>
    ${ptitle('DEMO', '#0D9488', '#E0F5F3', 'Aktywne kody demo', 'Opps_TECS z Etap1 = Demo, produkty z Oferty_TECS')}${table('dact', dCols(), act, { k: 7, asc: true }, { empty: 'Brak aktywnych kodów demo' })}</div>
    <div class="card panel">${ptitle('alert', '#DC2626', '#FEE2E2', 'Zakończone w ostatnich 30 dniach bez kolejnej szansy', 'Szansa sprzedaży lub TECS tej samej firmy rozpoczęte po starcie demo')}${table('dend', dCols(), endedNo, { k: 7, asc: false }, { empty: 'Wszystkie zakończone dema mają kolejną szansę 👍' })}</div>`; };
VIEWS['demo-all'] = () => { const D = demos(); return `<div class="card panel">${ptitle('list', '#5B6CDB', '#EEF0FC', 'Wszystkie dema', D.length + ' pozycji')}${table('dall', dCols(), D, { k: 4, asc: false })}</div>`; };
VIEWS['demo-konw'] = () => { const D = demos().filter(d => !d.active && !d.planned);
  const by = [...new Set(D.map(d => d.owner))].map(w => { const x = D.filter(d => d.owner === w), c = x.filter(d => d.next); return { w, n: x.length, c: c.length, r: x.length ? c.length / x.length : 0, avg: x.length ? sum(x, d => d.len || 0) / x.length : 0 }; });
  const prod = {}; D.forEach(d => d.prods.forEach(p => { const k = p.replace(/^Ansys /, ''); const x = prod[k] = prod[k] || { p: k, n: 0, c: 0 }; x.n++; if (d.next) x.c++; }));
  const conv = D.filter(d => d.next).length;
  return `<div class="card panel"><div class="kpis">${kpi('Zakończone dema', D.length, '', 'DEMO', '#0D9488', '#E0F5F3')}${kpi('Z kolejną szansą', conv, D.length ? Math.round(conv / D.length * 100) + '% konwersji' : '', 'OPPSY', '#16A34A', '#E6F6EE')}${kpi('Średnia długość demo', fmt(sum(D, d => d.len || 0) / Math.max(1, D.length)) + ' dni', '', 'clock')}</div>
    <div class="grid2"><div>${ptitle('users', '#5B6CDB', '#EEF0FC', 'Konwersja wg opiekuna', '')}${table('dko', [{ h: 'Opiekun', key: 'w' }, { h: 'Dema', key: 'n', num: 1 }, { h: 'Z szansą', key: 'c', num: 1 }, { h: 'Konwersja', key: 'r', num: 1, f: r => `${Math.round(r.r * 100)}% <span class="bar" style="width:${Math.round(r.r * 60)}px;background:#16A34A"></span>` }, { h: 'Śr. dni', key: 'avg', num: 1, f: r => fmt(r.avg) }], by, { k: 1, asc: false })}</div>
    <div>${ptitle('box', '#D97706', '#FEF3E2', 'Konwersja wg produktu', '')}${table('dkp', [{ h: 'Produkt', key: 'p' }, { h: 'Dema', key: 'n', num: 1 }, { h: 'Z szansą', key: 'c', num: 1 }, { h: 'Konwersja', v: r => r.c / r.n, num: 1, f: r => Math.round(r.c / r.n * 100) + '%' }], Object.values(prod), { k: 1, asc: false })}</div></div></div>`; };

/* ================= SUPPORTY (moduł, jak w support_ekran.yaml — Przegląd/Dodaj support, Statystyki, Analiza inżynierów) ================= */
const MIES_PL = ['Sty','Lut','Mar','Kwi','Maj','Cze','Lip','Sie','Wrz','Paź','Lis','Gru'];
const SUP_TYPY = ['TECS','PreSales','Support Day'];
// Kolory kategorii spójne w całym module (jak w support_ekran.yaml: svatTe/svatSd/svatPs/svatSzk)
const TYP_COLOR = { TECS: '#5B6CDB', 'Support Day': '#0D9488', PreSales: '#C2410C', Szkolenia: '#7C3AED' };
function addSupportModal() {
  const comps = DB.comp.filter(c => c.name !== 'MESco').sort((a, b) => a.name.localeCompare(b.name, 'pl'));
  const st = { typ: 'TECS' };
  openModal(`${mHead('SUPPORTY', '#0D9488', '#E0F5F3', 'Nowy support', 'Dodaj zgłoszenie')}
    <div class="fgrid" style="margin-top:0">
      <label>Firma *<input type="text" id="asFirma" list="asFirmaL" placeholder="Zacznij pisać nazwę firmy…"></label>
      <datalist id="asFirmaL">${comps.map(c => `<option value="${esc(c.name)}">`).join('')}</datalist>
      <label>Opiekun (inżynier)<input type="text" id="asCreator" list="asCreatorL" value="${esc(ME.name)}"></label>
      <datalist id="asCreatorL">${DB.staffSupport.map(s => `<option value="${esc(s)}">`).join('')}</datalist>
      <label>Zgłaszający<input type="text" id="asOsoba" placeholder="osoba po stronie klienta"></label>
      <label>Data<input type="date" id="asData" value="${ds(TODAY)}"></label>
      <label>Czas (h)<input type="number" id="asCzas" min="0" step="0.5" style="width:100px"></label></div>
    <div class="seg" id="asTyp" style="margin-top:10px">${SUP_TYPY.map(t => `<button class="${st.typ === t ? 'on' : ''}" data-v="${t}">${t}</button>`).join('')}</div>
    <label class="fl" style="margin-top:12px">Opis<textarea id="asOpis" rows="4" placeholder="Opis zgłoszenia"></textarea></label>
    <div class="mfoot"><span id="asMiss" style="font-size:12.5px"></span><span style="flex:1"></span>
      <button class="btn gray" data-close style="height:38px;width:110px;justify-content:center">Anuluj</button>
      <button class="btn pri" id="asSave" style="height:38px;padding:0 20px">Zapisz</button></div>`);
  document.querySelectorAll('#asTyp button').forEach(b => b.onclick = () => { st.typ = b.dataset.v; document.querySelectorAll('#asTyp button').forEach(x => x.classList.toggle('on', x === b)); });
  const check = () => { const miss = [], comp = comps.find(c => c.name === $('#asFirma').value.trim()); if (!comp) miss.push('firma'); if (!$('#asCzas').value) miss.push('czas'); if (!$('#asCreator').value.trim()) miss.push('opiekun');
    $('#asMiss').textContent = miss.length ? 'Uzupełnij: ' + miss.join(', ') : 'Gotowe do zapisu'; $('#asMiss').style.color = miss.length ? '#D97706' : '#16A34A'; $('#asSave').disabled = !!miss.length; return comp; };
  document.querySelectorAll('#modal input,#modal textarea').forEach(el => el.oninput = check); check();
  $('#asSave').onclick = async () => {
    const comp = check(); if (!comp) return;
    const f = { IdentyfikatorCompanies: comp.guidRaw || comp.guid, Firma: comp.name, Data: isoNoon(toD($('#asData').value + 'T12:00:00') || TODAY),
      Czas: +$('#asCzas').value || 0, Osoba: $('#asOsoba').value.trim(), Creator: $('#asCreator').value.trim(), Opis: $('#asOpis').value.trim(), Status: false,
      Dla_sprzeda_x017c_y: st.typ === 'PreSales', SupportDay: st.typ === 'Support Day' };
    $('#asSave').disabled = true;
    try {
      const res = await createItem('Support', f);
      DB.supAll.push({ id: res.id, guid: lc(comp.guid), firma: comp.name, data: toD(f.Data), dataZakon: null, czas: f.Czas, osoba: f.Osoba, creator: f.Creator, zlecil: '', opis: f.Opis, closed: false,
        presales: f.Dla_sprzeda_x017c_y, supportDay: f.SupportDay, ticketId: res.id, subject: '', statusTicket: '', typ: st.typ });
      DB.supList = {}; DB.supAll.forEach(s => { if (s.guid) (DB.supList[s.guid] = DB.supList[s.guid] || []).push(s); });
      $('#modal').hidden = true; $('#modal').innerHTML = ''; toast('Support zapisany', 'ok'); render();
    } catch (e) { $('#asSave').disabled = false; toast('Błąd zapisu: ' + e.message, 'err'); }
  };
}
/* --- Przegląd --- */
VIEWS['sv-przeglad'] = () => {
  const S = ST.sv;
  const owners = [...new Set(DB.supAll.map(s => s.creator).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const firmy = [...new Set(DB.supAll.map(s => s.firma).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const inRange = s => (!S.od || !s.data || s.data >= S.od) && (!S.do || !s.data || s.data <= S.do);
  const L = DB.supAll.filter(s => inRange(s) && (!S.typ || s.typ === S.typ) && (!S.op || s.creator === S.op) && (!S.f || s.firma === S.f) && (S.who !== 'me' || s.creator === ME.name));
  const open = L.filter(s => !s.closed).sort((a, b) => (b.data || 0) - (a.data || 0));
  const closed = L.filter(s => s.closed).sort((a, b) => (b.data || 0) - (a.data || 0));
  const y1ago = addDays(TODAY, -365);
  const moje12 = sum(DB.supAll.filter(s => s.creator === ME.name && s.data && s.data >= y1ago), s => s.czas);
  const wszyscy12 = sum(DB.supAll.filter(s => s.data && s.data >= y1ago), s => s.czas);
  const yStart = new Date(TODAY.getFullYear(), 0, 1), yEnd = new Date(TODAY.getFullYear(), 11, 31);
  const wszyscyRok = sum(DB.supAll.filter(s => s.data && s.data >= yStart && s.data <= yEnd), s => s.czas);
  const isR = (o, d) => S.od && S.do && +S.od === +o && +S.do === +d;
  const quick = [...MIES_PL.map((m, i) => [m, new Date(TODAY.getFullYear(), i, 1), new Date(TODAY.getFullYear(), i + 1, 0)]), ['Cały rok', yStart, yEnd], ['Wszystko', null, null]];
  const rowHtml = s => { const col = TYP_COLOR[s.typ] || '#6B7280';
    return `<div class="splist-item"><div class="top"><b style="flex:1">${compLink(s.firma, s.guid)}</b>
      <span class="chip" style="color:${col};background:${col}1a">${esc(s.typ)}</span><span class="chip ${s.closed ? 'c-ok' : 'c-red'}">${s.closed ? fmt(s.czas) + ' h' : 'Otwarty'}</span>
      ${s.creator === ME.name ? `<button class="btn gray" data-sdel="${s.id}" title="Usuń" style="padding:4px 6px">${svg('x')}</button>` : ''}</div>
      <div class="meta">Opiekun: <b style="color:#374151">${esc(s.creator || '—')}</b>${s.osoba ? '  ·  zgłosił ' + esc(s.osoba) : ''}  ·  ${dpl(s.data)}${s.zlecil ? '  ·  zlecił ' + esc(s.zlecil) : ''}</div>
      ${s.opis ? `<div class="opis">${esc(s.opis)}</div>` : ''}
      ${S.del === s.id ? `<div class="spdelconfirm">Usunąć to zgłoszenie?<span style="flex:1"></span><button class="btn gray" data-sdelno style="height:28px">Anuluj</button><button class="btn pri" data-sdelyes="${s.id}" style="height:28px;background:#DC2626;border-color:#DC2626">Usuń</button></div>` : ''}</div>`; };
  return `<div class="card panel">${ptitle('DASHBOARD', '#0D9488', '#E0F5F3', 'Przegląd', `${L.length} zgłoszeń w wybranym zakresie`, `<button class="btn pri" id="svAdd">+ Dodaj support</button>`)}
    <div class="filters" style="border:0;padding:0;margin-bottom:6px">
      <div class="seg" id="svTyp">${['', ...SUP_TYPY].map(t => `<button class="${S.typ === t ? 'on' : ''}" data-v="${t}">${t || 'Wszystkie'}</button>`).join('')}</div>
      <div class="seg" id="svWho"><button class="${S.who === 'all' ? 'on' : ''}" data-v="all">Wszyscy</button><button class="${S.who === 'me' ? 'on' : ''}" data-v="me">Moje</button></div>
      <select id="svOp"><option value="">Opiekun</option>${owners.map(o => `<option ${o === S.op ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
      <input type="search" id="svF" list="svFL" placeholder="Firma" value="${esc(S.f)}"><datalist id="svFL">${firmy.map(f => `<option value="${esc(f)}">`).join('')}</datalist>
      <input type="date" id="svOd" value="${ds(S.od)}"><input type="date" id="svDo" value="${ds(S.do)}">
      <button class="btn gray" id="svClear">Wyczyść</button></div>
    <div class="filters" style="border:0;padding:0 0 10px;margin:0">${quick.map(([l, o, d], i) => `<button class="btn ${isR(o, d) ? 'sel' : 'gray'}" data-svq="${i}">${l}</button>`).join('')}</div>
    <div class="kpis" style="grid-template-columns:repeat(4,1fr)">${kpi('Otwarte', open.length, '', 'clock', '#DC2626', '#FDEAEA')}${kpi('Zamknięte', closed.length, '', 'check', '#16A34A', '#E6F6EE')}
      ${kpi('Godziny', fmt(sum(L, s => s.czas)), 'h', 'bars', '#5B6CDB', '#EEF0FC')}${kpi('Moje w ' + TODAY.getFullYear(), DB.supAll.filter(s => s.creator === ME.name && s.data && s.data.getFullYear() === TODAY.getFullYear()).length, '', 'users', '#0D9488', '#E0F5F3')}</div>
    <div class="card" style="background:#F8F9FB;padding:12px;margin-bottom:14px">
      <div style="display:flex;gap:24px;flex-wrap:wrap;font-size:13px">
        <div>Moje 12 mies.: <b>${fmt(moje12)} h</b></div><div>Cały zespół 12 mies.: <b>${fmt(wszyscy12)} h</b></div><div>Cały zespół w ${TODAY.getFullYear()}: <b>${fmt(wszyscyRok)} h</b></div></div></div>
    <div class="grid2" style="grid-template-columns:1fr 1fr">
      <div><div style="font-weight:600;margin-bottom:8px">Otwarte (${open.length})</div><div class="splist" style="max-height:520px;overflow:auto">${open.length ? open.map(rowHtml).join('') : '<div class="empty">Brak otwartych</div>'}</div></div>
      <div><div style="font-weight:600;margin-bottom:8px">Zamknięte (${closed.length})</div><div class="splist" style="max-height:520px;overflow:auto">${closed.length ? closed.map(rowHtml).join('') : '<div class="empty">Brak zamkniętych</div>'}</div></div></div></div>`;
};
AFTER['sv-przeglad'] = () => {
  const S = ST.sv;
  $('#svAdd').onclick = addSupportModal;
  document.querySelectorAll('#svTyp button').forEach(b => b.onclick = () => { S.typ = b.dataset.v; render(); });
  document.querySelectorAll('#svWho button').forEach(b => b.onclick = () => { S.who = b.dataset.v; render(); });
  $('#svOp').onchange = e => { S.op = e.target.value; render(); };
  $('#svF').onchange = e => { S.f = e.target.value.trim(); render(); };
  $('#svOd').onchange = e => { S.od = toD(e.target.value + 'T12:00') || S.od; render(); };
  $('#svDo').onchange = e => { S.do = toD(e.target.value + 'T12:00') || S.do; render(); };
  $('#svClear').onclick = () => { Object.assign(S, { typ: '', who: 'all', op: '', f: '', od: new Date(TODAY.getFullYear(), 0, 1), do: new Date(TODAY.getFullYear(), 11, 31) }); render(); };
  const q = [...MIES_PL.map((m, i) => [new Date(TODAY.getFullYear(), i, 1), new Date(TODAY.getFullYear(), i + 1, 0)]), [new Date(TODAY.getFullYear(), 0, 1), new Date(TODAY.getFullYear(), 11, 31)], [null, null]];
  document.querySelectorAll('[data-svq]').forEach(b => b.onclick = () => { [S.od, S.do] = q[+b.dataset.svq]; render(); });
  document.querySelectorAll('[data-sdel]').forEach(b => b.onclick = () => { S.del = +b.dataset.sdel; render(); });
  document.querySelectorAll('[data-sdelno]').forEach(b => b.onclick = () => { S.del = null; render(); });
  document.querySelectorAll('[data-sdelyes]').forEach(b => b.onclick = async () => { const id = +b.dataset.sdelyes;
    try { await deleteItem('Support', id); DB.supAll = DB.supAll.filter(s => s.id !== id); DB.supList = {}; DB.supAll.forEach(s => { if (s.guid) (DB.supList[s.guid] = DB.supList[s.guid] || []).push(s); });
      S.del = null; toast('Zgłoszenie usunięte', 'ok'); render(); } catch (e) { toast('Błąd usuwania: ' + e.message, 'err'); } });
};
/* --- Statystyki (Raport supportów) --- */
VIEWS['sv-statystyki'] = () => { try { return svStatystykiHtml(); } catch (e) { console.error('sv-statystyki render error', e);
  return `<div class="card panel"><div class="empty" style="color:#DC2626;text-align:left;white-space:pre-wrap">Błąd renderowania widoku „Statystyki”:\n${esc(e.message)}\n\n(szczegóły w konsoli przeglądarki — F12)</div></div>`; } };
function svStatystykiHtml() {
  const R = ST.svr;
  const tabBtns = `<div class="seg" id="svrTab"><button class="${R.tab === 'obc' ? 'on' : ''}" data-v="obc">Obciążenie</button><button class="${R.tab === 'raport' ? 'on' : ''}" data-v="raport">Raport supportów</button></div>`;
  return `<div class="card panel">${ptitle('bars', '#5B6CDB', '#EEF0FC', 'Statystyki', R.tab === 'obc' ? 'Obciążenie zespołu wsparcia — rok, miesiące, podział wg typu' : 'Raport supportów', tabBtns)}
    ${R.tab === 'obc' ? svObcHtml() : svRaportHtml()}</div>`;
}
/* --- Obciążenie: kalendarz-heatmapa rok × inżynier × miesiąc, jak svt* w support_ekran.yaml --- */
function obcCellStats(eng, hrEntry, a, b, hol) {
  const clampB = b > TODAY ? TODAY : b;
  const cutB = (hrEntry && hrEntry.left && hrEntry.endDate && hrEntry.endDate < clampB) ? hrEntry.endDate : clampB;
  const sup = DB.supAll.filter(s => s.creator === eng && s.data && s.data >= a && s.data <= b);
  const te = sum(sup.filter(s => !s.presales && !s.supportDay), s => s.czas);
  const sd = sum(sup.filter(s => s.supportDay), s => s.czas);
  const ps = sum(sup.filter(s => s.presales && !s.supportDay), s => s.czas);
  const trn = DB.szkTrain.filter(t => t.person === eng && t.data >= a && t.data <= b);
  const szk = sum(trn, t => t.dni * 8 + t.godzPrzyg);
  const nom = bizDays(a, cutB, hol) * 8;
  const abs = DB.hrAbs.filter(h => h.person === eng && h.from && h.to && h.from <= cutB && h.to >= a);
  const wol = sum(abs, w => { const rate = (w.hours > 0 && w.days > 0) ? w.hours / w.days : 8; const from = w.from > a ? w.from : a, to = w.to < cutB ? w.to : cutB; return rate * bizDays(from, to, hol); });
  return { te, sd, ps, szk, nom, wol };
}
function heatCell(st, isTotal) {
  const avail = Math.max(0, st.nom - st.wol), used = st.te + st.sd + st.ps + st.szk, ratio = avail > 0 ? used / avail : 0;
  const bg = isTotal ? '#F5F6FE' : avail <= 0 ? '#FAFAFB' : ratio > 1 ? 'rgba(220,38,38,0.10)' : `rgba(91,108,219,${(0.03 + 0.17 * Math.min(1, ratio)).toFixed(3)})`;
  const row = (lab, v, col) => `<div style="display:flex;justify-content:space-between;gap:4px;font-size:8px;line-height:13px"><span style="color:${col}">${lab}</span><span style="font-weight:600;color:${v ? '#1F2937' : '#C4C8D2'}">${fmt(v)}</span></div>`;
  const pct = avail > 0 ? Math.round(ratio * 100) : 0;
  const segs = [[st.te, TYP_COLOR.TECS], [st.sd, TYP_COLOR['Support Day']], [st.ps, TYP_COLOR.PreSales], [st.szk, TYP_COLOR.Szkolenia]];
  let acc = 0; const bars = segs.map(([v, c]) => { if (v <= 0) return ''; const left = Math.min(1, acc / Math.max(0.01, avail)) * 100, w = Math.min(1, (acc + v) / Math.max(0.01, avail)) * 100 - left; acc += v;
    return `<div style="position:absolute;left:${left}%;width:${w}%;height:100%;background:${c}"></div>`; }).join('');
  return `<div style="background:${bg};border-radius:8px;padding:5px 7px;min-width:78px${isTotal ? ';border:1px solid #C7CDF3' : ''}" title="TECS ${fmt(st.te)} h | Support Day ${fmt(st.sd)} h | PreSales ${fmt(st.ps)} h | szkolenia ${fmt(st.szk)} h — dostępne ${fmt(avail)} h">
    ${row('TECS', st.te, TYP_COLOR.TECS)}${row('S.Day', st.sd, TYP_COLOR['Support Day'])}${row('PreSal.', st.ps, TYP_COLOR.PreSales)}${row('Szkol.', st.szk, TYP_COLOR.Szkolenia)}
    <div style="font-size:8px;color:${ratio > 1 ? '#DC2626' : '#374151'};font-weight:600;margin-top:2px">${pct}% czasu</div>
    <div style="position:relative;height:5px;border-radius:3px;background:#E4E7EE;margin-top:3px;overflow:hidden">${bars}${ratio > 1 && avail > 0 ? '<div style="position:absolute;right:0;top:0;width:3px;height:100%;background:#DC2626"></div>' : ''}</div></div>`;
}
function svObcHtml() {
  const T = ST.svt, hol = polishHolidays(T.rok, T.rok);
  const team = engTeam(T.grupa, T.byli);
  const rawEng = [...new Set([...DB.staffSupport, ...DB.supAll.map(s => s.creator), ...DB.szkTrain.map(t => t.person)].filter(Boolean))];
  const teamByName = team && new Map(team.map(t => [t.person, t]));
  const engs = (team ? rawEng.filter(e => teamByName.has(e)) : rawEng).sort((a, b) => a.localeCompare(b, 'pl'));
  const windows = [...Array(12).keys()].map(m => ({ m, lab: MIES_PL[m], a: new Date(T.rok, m, 1), b: new Date(T.rok, m + 1, 0) }));
  windows.push({ m: 12, lab: 'Rok ' + T.rok, a: new Date(T.rok, 0, 1), b: new Date(T.rok, 11, 31) });
  const rows = engs.map(eng => { const hr = teamByName && teamByName.get(eng);
    return { eng, dzial: hr ? hr.dzial : '', left: !!(hr && hr.left), endDate: hr ? hr.endDate : null, cells: windows.map(w => obcCellStats(eng, hr, w.a, w.b, hol)) }; });
  const totalCells = windows.map((w, i) => { const acc = { te: 0, sd: 0, ps: 0, szk: 0, nom: 0, wol: 0 }; rows.forEach(r => { const c = r.cells[i]; acc.te += c.te; acc.sd += c.sd; acc.ps += c.ps; acc.szk += c.szk; acc.nom += c.nom; acc.wol += c.wol; }); return acc; });
  const grpBtns = [['', 'Wszyscy'], ...DZIALY.map(d => [d, d])];
  return `<div class="filters" style="border:0;padding:0;margin-bottom:10px">
      <button class="btn gray" id="svtPrev" style="padding:0 10px">${svg('chevL')}</button><b style="font-size:14px;min-width:46px;text-align:center;display:inline-block">${T.rok}</b><button class="btn gray" id="svtNext" style="padding:0 10px">${svg('chevR')}</button>
      <div class="seg" id="svtGrupa">${grpBtns.map(([k, l]) => `<button class="${T.grupa === k ? 'on' : ''}" data-v="${k}">${l}</button>`).join('')}</div>
      <button class="btn ${T.byli ? 'sel' : 'gray'}" id="svtByli" title="Byli pracownicy (Status = tak w HRMain) – czas liczony do DataKoncaPracy">${T.byli ? '✓  ' : ''}Z byłymi pracownikami</button>
      <span style="font-size:10px;color:#9CA3AF;margin-left:auto;max-width:360px">Każdy miesiąc: godziny TECS, Support Day, PreSales i szkoleń. Procent pokazuje, ile dostępnego czasu zajęła praca (dni robocze bez świąt, minus urlopy i L4).</span></div>
    ${!team ? `<div class="empty" style="color:#D97706;margin-bottom:10px">Brak listy HRMain — pokazuję wszystkich inżynierów bez podziału na zespoły/byłych pracowników.</div>` : ''}
    ${!engs.length ? `<div class="empty">Brak inżynierów do pokazania</div>` : `<div style="overflow-x:auto"><table style="border-collapse:separate;border-spacing:5px"><thead><tr><th style="min-width:160px;text-align:left;font-size:10.5px;color:#6B7280;font-weight:600">Inżynier</th>
      ${windows.map(w => `<th style="font-size:9.5px;color:${w.m === 12 ? '#5B6CDB' : '#6B7280'};font-weight:600">${w.lab}</th>`).join('')}</tr></thead><tbody>
      ${rows.map(r => `<tr><td style="vertical-align:top;padding-top:4px"><div style="display:flex;gap:8px;align-items:center"><div class="av">${esc(initials(r.eng))}</div>
        <div><b style="font-size:11.5px">${esc(r.eng)}</b><div style="font-size:10px;color:#6B7280">${esc(r.dzial || '—')}${r.left && r.endDate ? '  ·  do ' + dpl(r.endDate) : ''}</div></div></div></td>
        ${r.cells.map((c, i) => `<td style="cursor:pointer" data-cell-eng="${esc(r.eng)}" data-cell-a="${ds(windows[i].a)}" data-cell-b="${ds(windows[i].b)}">${heatCell(c, windows[i].m === 12)}</td>`).join('')}</tr>`).join('')}
      </tbody><tfoot><tr><td style="font-weight:600;font-size:11px;padding-top:10px;border-top:1px solid #EEF0F3">${T.grupa ? 'Dział ' + esc(T.grupa) : 'Zespół — ' + DZIALY.join(', ')}</td>
        ${totalCells.map(c => `<td style="padding-top:10px;border-top:1px solid #EEF0F3">${heatCell(c, false)}</td>`).join('')}</tr></tfoot></table></div>`}`;
}
/* --- Raport supportów (tabela zgłoszeń) --- */
function svRaportHtml() {
  const R = ST.svr;
  const inR = s => (!R.od || !s.data || s.data >= R.od) && (!R.do || !s.data || s.data <= R.do);
  const base = DB.supAll.filter(inR);
  const uniq = f => [...new Set(base.map(f).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'pl'));
  const L = base.filter(s => (R.status === 'all' || (R.status === 'open' ? !s.closed : s.closed)) && (R.typ === 'all' || (R.typ === 'presales' ? s.presales : !s.presales)) && (!R.op || s.creator === R.op) && (!R.f || s.firma === R.f) && (!R.zlec || s.zlecil === R.zlec));
  const dni = s => s.data ? Math.round(((s.dataZakon || TODAY) - s.data) / 864e5) : null;
  const totCzas = sum(L, s => s.czas), dniArr = L.map(dni).filter(d => d != null), totDni = sum(dniArr, d => d);
  const byCreator = [...new Set(L.map(s => s.creator).filter(Boolean))].map(o => { const x = L.filter(s => s.creator === o); return { creator: o, n: x.length, czas: sum(x, s => s.czas) }; }).sort((a, b) => b.czas - a.czas);
  const cols = [{ h: 'Firma', key: 'firma', f: s => compLink(s.firma, s.guid) }, { h: 'Tytuł', key: 'subject', f: s => esc(s.subject || (s.opis || '').slice(0, 60) || '—') }, { h: 'Opiekun', key: 'creator' }, { h: 'Zlecił', key: 'zlecil' },
    { h: 'Otwarty', key: 'data', f: s => dpl(s.data) }, { h: 'Zamknięty', key: 'dataZakon', f: s => s.closed ? dpl(s.dataZakon) : '<span class="chip c-red">otwarty</span>' }, { h: 'Dni', v: dni, num: 1 }, { h: 'Czas', key: 'czas', num: 1, f: s => fmt(s.czas) + ' h' }];
  const segTyp = [['all','Wszystko'],['tecs','TECS'],['presales','PreSales']];
  const segStatus = [['all','Wszystko'],['open','Otwarte'],['closed','Zamknięte']];
  return `<div class="filters" style="border:0;padding:0;margin-bottom:10px">
      <div class="seg" id="rvStatus">${segStatus.map(([k,l]) => `<button class="${R.status===k?'on':''}" data-v="${k}">${l}</button>`).join('')}</div>
      <div class="seg" id="rvTyp">${segTyp.map(([k,l]) => `<button class="${R.typ===k?'on':''}" data-v="${k}">${l}</button>`).join('')}</div>
      <select id="rvOp"><option value="">Opiekun</option>${uniq(s => s.creator).map(o => `<option ${o === R.op ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>
      <input type="search" id="rvF" list="rvFL" placeholder="Firma" value="${esc(R.f)}"><datalist id="rvFL">${uniq(s => s.firma).map(f => `<option value="${esc(f)}">`).join('')}</datalist>
      <select id="rvZlec"><option value="">Zlecił</option>${uniq(s => s.zlecil).map(z => `<option ${z === R.zlec ? 'selected' : ''}>${esc(z)}</option>`).join('')}</select>
      <input type="date" id="rvOd" value="${ds(R.od)}"><input type="date" id="rvDo" value="${ds(R.do)}"></div>
    <div class="kpis" style="grid-template-columns:repeat(5,1fr)">${kpi('Liczba supportów', L.length)}${kpi('Czas supportów', fmt(totCzas) + ' h')}${kpi('Średnio na support', fmt(L.length ? totCzas / L.length : 0) + ' h')}
      ${kpi('Łączny czas otwarcia', fmt(totDni) + ' dni')}${kpi('Średni czas otwarcia', fmt(dniArr.length ? totDni / dniArr.length : 0) + ' dni')}</div>
    <div class="grid2" style="grid-template-columns:3fr 7fr">
      <div style="background:#F8F9FB;border-radius:12px;padding:12px"><div style="font-weight:600;margin-bottom:8px">Wg opiekuna</div>
        <div style="background:#fff;border:1px solid #E5E7EB;border-radius:8px;padding:8px 10px;margin-bottom:6px;display:flex;justify-content:space-between"><b>Cały zespół</b><b style="color:#5B6CDB">${fmt(totCzas)} h</b></div>
        ${byCreator.map(o => `<div style="background:#fff;border:1px solid #E5E7EB;border-radius:8px;padding:8px 10px;margin-bottom:6px;display:flex;justify-content:space-between"><span>${esc(o.creator)} (${o.n})</span><b>${fmt(o.czas)} h</b></div>`).join('') || '<div class="empty">—</div>'}</div>
      <div>${table('svr', cols, L, { k: 4, asc: false })}</div></div>`;
}
AFTER['sv-statystyki'] = () => {
  const R = ST.svr;
  document.querySelectorAll('#svrTab button').forEach(b => b.onclick = () => { R.tab = b.dataset.v; render(); });
  if (R.tab === 'obc') { const T = ST.svt;
    if ($('#svtPrev')) $('#svtPrev').onclick = () => { T.rok--; render(); };
    if ($('#svtNext')) $('#svtNext').onclick = () => { T.rok++; render(); };
    document.querySelectorAll('#svtGrupa button').forEach(b => b.onclick = () => { T.grupa = b.dataset.v; render(); });
    if ($('#svtByli')) $('#svtByli').onclick = () => { T.byli = !T.byli; render(); };
    document.querySelectorAll('[data-cell-eng]').forEach(td => td.onclick = () => {
      R.tab = 'raport'; R.op = td.dataset.cellEng; R.od = toD(td.dataset.cellA + 'T12:00'); R.do = toD(td.dataset.cellB + 'T12:00'); R.status = 'all'; R.typ = 'all'; R.f = ''; R.zlec = ''; render(); });
    return; }
  const on = (id, k) => { const el = $('#' + id); if (el) el.onchange = e => { R[k] = e.target.value; render(); }; };
  document.querySelectorAll('#rvStatus button').forEach(b => b.onclick = () => { R.status = b.dataset.v; render(); });
  document.querySelectorAll('#rvTyp button').forEach(b => b.onclick = () => { R.typ = b.dataset.v; render(); });
  [['rvOp','op'],['rvF','f'],['rvZlec','zlec']].forEach(([i, k]) => on(i, k));
  $('#rvOd').onchange = e => { R.od = toD(e.target.value + 'T12:00') || R.od; render(); };
  $('#rvDo').onchange = e => { R.do = toD(e.target.value + 'T12:00') || R.do; render(); };
};
/* --- Analiza inżynierów --- */
// Rodzaj (svAnTyp jak w yaml): all | tecs | sd | presales | szk — "szk" wyklucza supporty, liczy tylko szkolenia
const anMatch = (s, typ) => typ === 'all' ? true : typ === 'tecs' ? (!s.presales && !s.supportDay) : typ === 'sd' ? s.supportDay : typ === 'presales' ? (s.presales && !s.supportDay) : false;
// Zespoły (HRMain.Dzial: MES/CFD/EM/OP/MESex) + przełącznik "z byłymi pracownikami" — jak w support_ekran.yaml (colHRM/colAnZesp).
// Zwraca null, gdy HRMain jest puste/niewczytane (brak ograniczenia zespołowego — pokaż wszystkich, żeby brak tej listy nie chował realnych danych).
const DZIALY = ['MES', 'CFD', 'EM', 'OP', 'MESex'];
function engTeam(grupa, byli) {
  if (!DB.hrMain.length) return null;
  return DB.hrMain.filter(h => (!h.left || byli) && (!grupa || h.dzial === grupa));
}
function engineerStats(eng, od, doo, hol, typ, hrEntry) {
  const clampTo = doo > TODAY ? TODAY : doo;
  const nomTo = (hrEntry && hrEntry.left && hrEntry.endDate && hrEntry.endDate < clampTo) ? hrEntry.endDate : clampTo;
  const base = typ === 'szk' ? [] : DB.supAll.filter(s => s.creator === eng && s.data && s.data >= od && s.data <= doo && anMatch(s, typ));
  const te = sum(base.filter(s => !s.presales && !s.supportDay), s => s.czas);
  const sd = sum(base.filter(s => s.supportDay), s => s.czas);
  const ps = sum(base.filter(s => s.presales && !s.supportDay), s => s.czas);
  const closedWithEnd = base.filter(s => s.closed && s.dataZakon);
  const srDni = closedWithEnd.length ? sum(closedWithEnd, s => Math.round((s.dataZakon - s.data) / 864e5)) / closedWithEnd.length : null;
  const abs = DB.hrAbs.filter(a => a.person === eng && a.from && a.to && a.from <= clampTo && a.to >= od);
  const wol = sum(abs, a => { const rate = (a.hours > 0 && a.days > 0) ? a.hours / a.days : 8; const from = a.from > od ? a.from : od, to = a.to < clampTo ? a.to : clampTo; return rate * bizDays(from, to, hol); });
  const trnAll = DB.szkTrain.filter(t => t.person === eng && t.data >= od && t.data <= clampTo);
  const szkOk = !(typ === 'tecs' || typ === 'sd' || typ === 'presales');
  return { eng, n: base.length, otw: base.filter(s => !s.closed).length, godz: sum(base, s => s.czas), te, sd, ps, srDni, firm: new Set(base.map(s => s.guid).filter(Boolean)).size,
    nom: bizDays(od, nomTo, hol) * 8, wol, szkH: szkOk ? sum(trnAll, t => t.dni * 8 + t.godzPrzyg) : 0, szkN: trnAll.length };
}
function anTrendChart(trend) {
  if (!trend.length) return '<div class="empty">Brak danych</div>';
  const W = Math.max(560, trend.length * 58), H = 190, pt = 10, pb = 32, ih = H - pt - pb;
  const cellW = W / trend.length, bw = Math.min(34, cellW * 0.6), cw = Math.min(22, bw - 6);
  const maxV = Math.max(1, ...trend.map(t => Math.max(t.nom - t.wol, t.te + t.sd + t.ps + t.szk)));
  const y = v => pt + ih - Math.max(0, v) / maxV * ih;
  let g = '';
  trend.forEach((t, i) => {
    const cx = (i + .5) * cellW, x = cx - bw / 2, avail = Math.max(0, t.nom - t.wol);
    g += `<rect x="${x}" y="${y(avail)}" width="${bw}" height="${Math.max(0, ih - (y(avail) - pt))}" rx="4" fill="#E4E7EE"/>`;
    const segs = [['te', TYP_COLOR.TECS], ['sd', TYP_COLOR['Support Day']], ['ps', TYP_COLOR.PreSales], ['szk', TYP_COLOR.Szkolenia]];
    let acc = 0;
    segs.forEach(([k, col]) => { const v = t[k]; if (v > 0) { const y0 = y(acc), y1 = y(acc + v); g += `<rect x="${cx - cw / 2}" y="${y1}" width="${cw}" height="${Math.max(0, y0 - y1)}" fill="${col}"/>`; acc += v; } });
    const pct = avail > 0 ? Math.round((t.te + t.sd + t.ps + t.szk) / avail * 100) : null;
    if (pct != null) g += `<text x="${cx}" y="${Math.min(y(avail), y(acc)) - 6}" text-anchor="middle" style="font-size:9px;font-weight:600;fill:${pct > 100 ? '#DC2626' : '#374151'}">${pct}%</text>`;
    g += `<text x="${cx}" y="${H - pb + 14}" text-anchor="middle" style="font-size:9px;fill:#6B7280">${esc(t.lab)}</text>`;
    g += `<rect class="anhit" data-i="${i}" x="${cx - cellW / 2}" y="${pt}" width="${cellW}" height="${ih}" fill="transparent" style="cursor:pointer"/>`;
  });
  setTimeout(() => document.querySelectorAll('.anhit').forEach(r => { const t = trend[+r.dataset.i];
    r.onmousemove = e => showTip(e, `<b>${esc(t.lab)}</b><div class="r"><span>TECS</span><span>${fmt(t.te)} h</span></div><div class="r"><span>Support Day</span><span>${fmt(t.sd)} h</span></div><div class="r"><span>PreSales</span><span>${fmt(t.ps)} h</span></div><div class="r"><span>Szkolenia</span><span>${fmt(t.szk)} h</span></div><div class="r" style="border-top:1px solid #E5E7EB;margin-top:3px;padding-top:3px"><span>Dostępne</span><span>${fmt(Math.max(0, t.nom - t.wol))} h</span></div>`);
    r.onmouseleave = hideTip; }), 0);
  return `<div style="overflow-x:auto"><svg width="${W}" height="${H}" role="img" aria-label="Godziny w miesiącach">${g}</svg></div>`;
}
const barListRow = (label, value, maxValue, color) => `<div style="margin-bottom:10px"><div style="display:flex;justify-content:space-between;font-size:11.5px"><b style="color:#1F2937" title="${esc(label)}">${esc(label)}</b><span>${fmt(value)} h</span></div>
  <div style="height:5px;border-radius:3px;background:#E5E7EB;margin-top:4px;overflow:hidden"><div style="height:100%;border-radius:3px;background:${color};width:${Math.max(2, Math.min(100, value / Math.max(1, maxValue) * 100))}%"></div></div></div>`;
VIEWS['sv-inzynierowie'] = () => { try { return svInzHtml(); } catch (e) { console.error('sv-inzynierowie render error', e);
  return `<div class="card panel"><div class="empty" style="color:#DC2626;text-align:left;white-space:pre-wrap">Błąd renderowania widoku „Analiza inżynierów”:\n${esc(e.message)}\n\n(szczegóły w konsoli przeglądarki — F12)</div></div>`; } };
function svInzHtml() {
  const I_ = ST.svi, clampTo = I_.do > TODAY ? TODAY : I_.do, hol = polishHolidays(I_.od.getFullYear(), clampTo.getFullYear());
  // Zespół (HRMain.Dzial) + "z byłymi pracownikami" — jak svAnGrupa/svByli w support_ekran.yaml. team=null gdy HRMain puste (brak ograniczenia).
  const team = engTeam(I_.grupa, I_.byli);
  const teamByName = team ? new Map(team.map(t => [t.person, t])) : null;
  // Lista inżynierów = suma MEScoStaff.SupportName oraz wszystkich realnych wartości Support.Creator/Szkolenia.Prowadz_x0105_cy1
  // (nie tylko MEScoStaff) — tak, by niedopasowanie nazw między listami nie ukrywało realnych danych — zawężona do zespołu, gdy HRMain jest dostępne.
  const rawEng = [...new Set([...DB.staffSupport, ...DB.supAll.map(s => s.creator), ...DB.szkTrain.map(t => t.person)].filter(Boolean))];
  const allEng = (team ? rawEng.filter(e => teamByName.has(e)) : rawEng).sort((a, b) => a.localeCompare(b, 'pl'));
  const engList = I_.inz ? [I_.inz] : allEng;
  const rank = engList.map(e => engineerStats(e, I_.od, I_.do, hol, I_.typ, teamByName && teamByName.get(e))).filter(r => r.n || r.szkH)
    .sort((a, b) => I_.sort === 'Dni' ? (a.srDni ?? 1e9) - (b.srDni ?? 1e9) : I_.sort === 'Ile' ? (I_.typ === 'szk' ? b.szkN - a.szkN : b.n - a.n) : (b.godz + b.szkH) - (a.godz + a.szkH));
  const engSet = new Set(rank.map(r => r.eng));
  const teamCard = { godz: sum(rank, r => r.godz + r.szkH), n: rank.length,
    sub: `${allEng.length} ${allEng.length === 1 ? 'osoba' : 'osób'}  ·  ${team ? (I_.grupa ? 'dział ' + I_.grupa : 'działy ' + DZIALY.join(', ')) : 'wszystkie zespoły'}` };
  const base = I_.typ === 'szk' ? [] : DB.supAll.filter(s => s.data && s.data >= I_.od && s.data <= I_.do && anMatch(s, I_.typ) && (I_.inz ? s.creator === I_.inz : engSet.has(s.creator)));
  const months = (() => { const r = []; let y = I_.od.getFullYear(), m = I_.od.getMonth(); const eY = I_.do.getFullYear(), eM = I_.do.getMonth();
    while (y < eY || (y === eY && m <= eM)) { r.push({ y, m }); m++; if (m > 11) { m = 0; y++; } } return r; })();
  const szkBase = DB.szkTrain.filter(t => t.data >= I_.od && t.data <= clampTo && (I_.inz ? t.person === I_.inz : engSet.has(t.person)));
  const absBase = DB.hrAbs.filter(a => a.from && a.to && a.to >= I_.od && a.from <= clampTo && (I_.inz ? a.person === I_.inz : engSet.has(a.person)));
  const trend = months.map(({ y, m }) => {
    const mStart = new Date(y, m, 1), mEnd = new Date(y, m + 1, 0);
    const x = base.filter(s => s.data.getFullYear() === y && s.data.getMonth() === m);
    const ovS = mStart < I_.od ? I_.od : mStart, ovE = mEnd > clampTo ? clampTo : mEnd;
    const szkM = I_.typ === 'szk' || !(I_.typ === 'tecs' || I_.typ === 'sd' || I_.typ === 'presales') ? szkBase.filter(t => t.data >= mStart && t.data <= mEnd) : [];
    const wolM = sum(absBase, a => { const from = a.from > ovS ? a.from : ovS, to = a.to < ovE ? a.to : ovE; if (from > to) return 0; const rate = (a.hours > 0 && a.days > 0) ? a.hours / a.days : 8; return rate * bizDays(from, to, hol); });
    return { ord: y * 12 + m, lab: MIES_PL[m] + ' ' + y, n: x.length, te: sum(x.filter(s => !s.presales && !s.supportDay), s => s.czas), sd: sum(x.filter(s => s.supportDay), s => s.czas),
      ps: sum(x.filter(s => s.presales && !s.supportDay), s => s.czas), szk: sum(szkM, t => t.dni * 8 + t.godzPrzyg), wol: wolM, nom: bizDays(ovS, ovE, hol) * 8 * (I_.inz ? 1 : Math.max(1, rank.length)) };
  });
  const byFirma = I_.typ === 'szk'
    ? [...new Set(szkBase.map(t => t.firma).filter(Boolean))].map(f => ({ f, godz: sum(szkBase.filter(t => t.firma === f), t => t.dni * 8 + t.godzPrzyg) })).sort((a, b) => b.godz - a.godz).slice(0, 6)
    : [...new Set(base.map(s => s.firma).filter(Boolean))].map(f => ({ f, godz: sum(base.filter(s => s.firma === f), s => s.czas) })).sort((a, b) => b.godz - a.godz).slice(0, 6);
  const ps = base.filter(s => s.presales);
  const byZlec = I_.typ === 'szk'
    ? [...new Set(szkBase.map(t => t.nazwa).filter(Boolean))].map(z => ({ z, n: szkBase.filter(t => t.nazwa === z).length, godz: sum(szkBase.filter(t => t.nazwa === z), t => t.dni * 8 + t.godzPrzyg) })).sort((a, b) => b.n - a.n).slice(0, 6)
    : [...new Set(ps.map(s => s.zlecil).filter(Boolean))].map(z => ({ z, n: ps.filter(s => s.zlecil === z).length, godz: sum(ps.filter(s => s.zlecil === z), s => s.czas) })).sort((a, b) => b.n - a.n).slice(0, 6);
  const usedTot = sum(rank, r => r.te + r.sd + r.ps + r.szkH), availTot = sum(rank, r => Math.max(0, r.nom - r.wol));
  const isR = (o, d) => +I_.od === +o && +I_.do === +d;
  const quick = [['Ten rok', new Date(TODAY.getFullYear(), 0, 1), TODAY], ['Poprz. rok', new Date(TODAY.getFullYear() - 1, 0, 1), new Date(TODAY.getFullYear() - 1, 11, 31)], ['Ost. 3 mies.', new Date(TODAY.getFullYear(), TODAY.getMonth() - 3, 1), TODAY], ['Ost. 12 mies.', addDays(TODAY, -365), TODAY]];
  const typBtns = [['all','Wszystko'],['tecs','TECS'],['sd','Support Day'],['presales','PreSales'],['szk','Szkolenia']];
  const sortBtns = [['Godz','Godziny'],['Ile','Liczba'],['Dni','Dni']];
  const rankRow = r => { const avail = Math.max(0.01, r.nom - r.wol);
    const segs = [[r.te, TYP_COLOR.TECS], [r.sd, TYP_COLOR['Support Day']], [r.ps, TYP_COLOR.PreSales], [r.szkH, TYP_COLOR.Szkolenia]];
    let acc = 0; const bars = segs.map(([v, col]) => { if (v <= 0) return ''; const left = Math.min(1, acc / avail) * 100, w = Math.min(1, (acc + v) / avail) * 100 - left; acc += v;
      return `<div style="position:absolute;left:${left}%;width:${w}%;height:100%;background:${col}"></div>`; }).join('');
    const sub = I_.typ === 'szk' ? `${r.szkN} szkoleń  ·  wolne ${fmt(r.wol)} h` : `${r.n} supp.  ·  szkol. ${fmt(r.szkH)} h  ·  wolne ${fmt(r.wol)} h`;
    return `<div class="splist-item" data-eng="${esc(r.eng)}" style="cursor:pointer;display:flex;gap:12px;align-items:center;${I_.inz === r.eng ? 'border-color:#5B6CDB;background:#F5F6FE' : ''}">
      <div class="av">${esc(initials(r.eng))}</div>
      <div style="flex:1;min-width:0"><div style="display:flex;justify-content:space-between"><b style="font-size:12.5px">${esc(r.eng)}</b><b style="color:#5B6CDB">${fmt(r.godz + r.szkH)} h</b></div>
        <div style="font-size:11px;color:#6B7280">${esc(sub)}</div>
        <div style="position:relative;height:6px;border-radius:3px;background:#E4E7EE;margin-top:6px;overflow:hidden">${bars}</div></div></div>`; };
  return `<div class="card panel">${ptitle('users', '#7C3AED', '#F1EAFE', 'Analiza inżynierów', `${dpl(I_.od)} – ${dpl(I_.do)} · obciążenie względem godzin nominalnych`)}
    <div class="filters" style="border:0;padding:0;margin-bottom:10px">
      <div class="seg" id="viTyp">${typBtns.map(([k, l]) => `<button class="${I_.typ === k ? 'on' : ''}" data-v="${k}">${l}</button>`).join('')}</div>
      <select id="viInz"><option value="">Wszyscy inżynierowie${allEng.length ? '' : ' (brak listy MEScoStaff — patrz niżej)'}</option>${allEng.map(e => `<option ${e === I_.inz ? 'selected' : ''}>${esc(e)}</option>`).join('')}</select>
      <input type="date" id="viOd" value="${ds(I_.od)}"><input type="date" id="viDo" value="${ds(I_.do)}">
      ${quick.map(([l, o, d], i) => `<button class="btn ${isR(o, d) ? 'sel' : 'gray'}" data-viq="${i}">${l}</button>`).join('')}
      ${I_.inz ? `<span class="chip c-br" id="viClearEng" style="cursor:pointer">${esc(I_.inz)} ✕</span>` : ''}</div>
    <div class="filters" style="border:0;padding:0;margin-bottom:10px">
      <div class="seg" id="viGrupa"><button class="${!I_.grupa ? 'on' : ''}" data-v="">Cały zespół</button>${DZIALY.map(d => `<button class="${I_.grupa === d ? 'on' : ''}" data-v="${d}">${d}</button>`).join('')}</div>
      <button class="btn ${I_.byli ? 'sel' : 'gray'}" id="viByli" title="Byli pracownicy (Status = tak w HRMain) – czas liczony do DataKoncaPracy">${I_.byli ? '✓  ' : ''}Z byłymi pracownikami</button>
      ${!team ? '<span class="chip c-amb">brak listy HRMain — podział na zespoły niedostępny</span>' : ''}</div>
    ${!allEng.length ? `<div class="empty" style="color:#D97706;margin-bottom:10px">Brak jakichkolwiek inżynierów — ani w MEScoStaff.SupportName, ani w Support.Creator, ani w Szkolenia.Prowadz_x0105_cy1. Sprawdź, czy listy Support/MEScoStaff w ogóle mają dane i czy nazwy pól w F pasują do SharePoint.</div>` : ''}
    <div class="kpis" style="grid-template-columns:repeat(4,1fr)">${kpi('Inżynierowie z aktywnością', rank.length)}${kpi(I_.typ === 'szk' ? 'Godziny szkoleń razem' : 'Godziny supportu razem', fmt(usedTot) + ' h')}
      ${kpi('Nominalne h (1 inż.)', fmt(bizDays(I_.od, clampTo, hol) * 8) + ' h')}${kpi('Wykorzystanie', availTot ? Math.round(usedTot / availTot * 100) + '%' : '—')}</div>
    <div class="grid2" style="grid-template-columns:5fr 5fr">
      <div><div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px"><div style="font-weight:600">Ranking inżynierów</div>
        <div class="seg" id="viSort">${sortBtns.map(([k, l]) => `<button class="${I_.sort === k ? 'on' : ''}" data-v="${k}">${l}</button>`).join('')}</div></div>
        <div class="splist-item" data-eng="" style="cursor:pointer;display:flex;gap:12px;align-items:center;margin-bottom:10px;${!I_.inz ? 'border-color:#5B6CDB;background:#F5F6FE' : ''}">
          <div class="av">${svg('users', '#5B6CDB')}</div>
          <div style="flex:1;min-width:0"><div style="display:flex;justify-content:space-between"><b style="font-size:12.5px">${I_.grupa ? 'Dział ' + esc(I_.grupa) : 'Cały zespół'}</b><b style="color:#5B6CDB">${fmt(teamCard.godz)} h</b></div>
            <div style="font-size:11px;color:#6B7280">${esc(teamCard.sub)}</div></div></div>
        <div class="splist" style="max-height:420px;overflow:auto">${rank.length ? rank.map(rankRow).join('') : '<div class="empty">Brak aktywności w wybranym zakresie</div>'}</div></div>
      <div><div style="font-weight:600;margin-bottom:8px">Godziny w miesiącach</div>
        <div style="font-size:10.5px;color:#9CA3AF;margin-bottom:4px">${[['TECS',TYP_COLOR.TECS],['Support Day',TYP_COLOR['Support Day']],['PreSales',TYP_COLOR.PreSales],['Szkolenia',TYP_COLOR.Szkolenia]].map(([l,c]) => `<span style="margin-right:10px"><span style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${c};margin-right:4px"></span>${l}</span>`).join('')}<span>▢ dostępne h</span></div>
        ${anTrendChart(trend)}</div></div>
    <div class="grid2" style="margin-top:16px">
      <div class="card" style="background:#F8F9FB;padding:12px"><div style="font-weight:600;margin-bottom:10px">${I_.typ === 'szk' ? 'Top firmy (szkolenia)' : 'Top firmy wg godzin'}</div>
        ${byFirma.length ? byFirma.map(r => barListRow(r.f, r.godz, byFirma[0].godz, '#5B6CDB')).join('') : '<div class="empty">Brak danych</div>'}</div>
      <div class="card" style="background:#F8F9FB;padding:12px"><div style="font-weight:600;margin-bottom:10px">${I_.typ === 'szk' ? 'Najczęstsze szkolenia' : 'Kto zleca PreSales'}</div>
        ${byZlec.length ? byZlec.map(r => `<div style="margin-bottom:10px"><div style="display:flex;justify-content:space-between;font-size:11.5px"><b title="${esc(r.z)}">${esc(r.z)}</b><span>${r.n}×  ·  ${fmt(r.godz)} h</span></div>
          <div style="height:5px;border-radius:3px;background:#E5E7EB;margin-top:4px;overflow:hidden"><div style="height:100%;border-radius:3px;background:#7C3AED;width:${Math.max(2, Math.min(100, r.n / Math.max(1, byZlec[0].n) * 100))}%"></div></div></div>`).join('') : `<div class="empty">${I_.typ === 'szk' ? 'Brak danych szkoleń' : 'Brak danych PreSales'}</div>`}</div></div></div>`;
}
AFTER['sv-inzynierowie'] = () => {
  const I_ = ST.svi;
  document.querySelectorAll('#viTyp button').forEach(b => b.onclick = () => { I_.typ = b.dataset.v; render(); });
  document.querySelectorAll('#viSort button').forEach(b => b.onclick = () => { I_.sort = b.dataset.v; render(); });
  document.querySelectorAll('#viGrupa button').forEach(b => b.onclick = () => { I_.grupa = b.dataset.v; I_.inz = ''; render(); });
  if ($('#viByli')) $('#viByli').onclick = () => { I_.byli = !I_.byli; render(); };
  if ($('#viInz')) $('#viInz').onchange = e => { I_.inz = e.target.value; render(); };
  $('#viOd').onchange = e => { I_.od = toD(e.target.value + 'T12:00') || I_.od; render(); };
  $('#viDo').onchange = e => { I_.do = toD(e.target.value + 'T12:00') || I_.do; render(); };
  const q = [[new Date(TODAY.getFullYear(), 0, 1), TODAY], [new Date(TODAY.getFullYear() - 1, 0, 1), new Date(TODAY.getFullYear() - 1, 11, 31)], [new Date(TODAY.getFullYear(), TODAY.getMonth() - 3, 1), TODAY], [addDays(TODAY, -365), TODAY]];
  document.querySelectorAll('[data-viq]').forEach(b => b.onclick = () => { [I_.od, I_.do] = q[+b.dataset.viq]; render(); });
  if ($('#viClearEng')) $('#viClearEng').onclick = () => { I_.inz = ''; render(); };
  document.querySelectorAll('[data-eng]').forEach(b => b.onclick = () => { I_.inz = I_.inz === b.dataset.eng ? '' : b.dataset.eng; render(); });
};

/* ================= start ================= */
function clock() { const d = new Date(); $('#uClock').textContent = d.toLocaleTimeString('pl-PL', { hour: '2-digit', minute: '2-digit' }) + '  ·  ' + d.toLocaleDateString('pl-PL', { weekday: 'short', day: 'numeric', month: 'short' }); }
async function start() {
  clock(); setInterval(clock, 15000);
  try {
    if (MOCK) { ME.name = MOCK.me.displayName; ME.mail = MOCK.me.mail; }
    else {
      msal = new window.msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenantId, redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' } });
      const r = await msal.handleRedirectPromise();
      account = (r && r.account) || msal.getAllAccounts()[0];
      if (!account) { loader('Przekierowuję do logowania Microsoft 365…'); await msal.loginRedirect({ scopes: CFG.scopes }); return; }
      msal.setActiveAccount(account);
      const me = await gfetch('/me?$select=displayName,mail,userPrincipalName'); ME.name = me.displayName; ME.mail = me.mail || me.userPrincipalName;
      try { const t = await token(); const p = await fetch(G + '/me/photos/64x64/$value', { headers: { Authorization: 'Bearer ' + t } }); if (p.ok) { const u = URL.createObjectURL(await p.blob()); $('#uAvatar').innerHTML = `<img src="${u}" alt="">`; } } catch (e) {}
    }
    $('#uName').textContent = ME.name; if (!$('#uAvatar img')) $('#uAvatar').textContent = initials(ME.name);
    await initSite(); await loadAll(); loader(false); fromHash(); render();
  } catch (e) {
    console.error(e); loader(false);
    $('#view').innerHTML = `<div class="card login"><h2>Nie udało się wczytać danych</h2><p style="color:#6B7280">${esc(e.message)}</p><button class="btn pri" onclick="location.reload()">Spróbuj ponownie</button></div>`;
  }
}
$('.brand').onclick = () => go('dashboard');
window.CRM = { DB, ST, render };
start();
})();
