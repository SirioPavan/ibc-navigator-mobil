'use strict';
/* IBC Navigator mobil – Web-App für Android (und iPhone) (zum Startbildschirm hinzufügen). Nur lesen.
   Anmeldung in zwei Schritten: 1. Microsoft-Konto (OAuth 2.0 mit PKCE, ohne Bibliothek) für den Zugriff auf den
   SharePoint-Ordner des Navigators (Microsoft Graph), 2. Person und persönliches Navigator-Passwort wie am PC
   (PBKDF2-Prüfung gegen team.json im Gerät). Kein eigener Server; Daten werden nicht gespeichert. */
const VERSION_MOBIL = '2026.12.11.1';
const K = window.KONFIG || {};
const P = K.demo ? 'ibc.demo.' : 'ibc.app.'; // eigener Speicher für Demo und App (gleiche Domain)

// ------------------------------------------------------------ Hilfen
const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const NF = new Intl.NumberFormat('de-CH', { maximumFractionDigits: 0 });
const chf = (n) => NF.format(Math.round(n || 0));
const mio = (n) => ((n || 0) / 1e6).toLocaleString('de-CH', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' Mio.';
const proz = (x, d = 1) => (x > 0 ? '+' : '') + (x * 100).toLocaleString('de-CH', { minimumFractionDigits: d, maximumFractionDigits: d }) + ' %';
const datum = (iso) => (iso ? `${iso.slice(8, 10)}.${iso.slice(5, 7)}.${iso.slice(0, 4)}` : '');
const heute = () => new Date().toISOString().slice(0, 10);
const tageSeit = (d) => Math.max(0, Math.round((new Date(heute()) - new Date(d)) / 864e5));
const store = {
  get(k) { try { return localStorage.getItem(k); } catch { return null; } },
  set(k, v) { try { localStorage.setItem(k, v); } catch { /* privat */ } },
  del(k) { try { localStorage.removeItem(k); } catch { /* privat */ } },
};
function toast(text, art = '', ms = 4000) {
  const t = $('#toast'); t.textContent = text; t.className = 'zeigen ' + art;
  clearTimeout(toast.t); toast.t = setTimeout(() => (t.className = ''), ms);
}

const PHASEN = { 1: 'Bauprojekt', 2: 'Baugesuch', 3: 'Verkaufsstart & AVOR', 4: 'Ausführung', 5: 'Garantie & Doku' };
let S = null;          // { team, projekte, aufgaben, geladen }
let ICH = null;        // Person im Team (id)
let KONTO = null;      // Microsoft-Konto { name, mail }
let PW = {};           // Passwort-Hashes aus team.json pro Person – nur im Speicher, nie gespeichert oder angezeigt
let UI = { aufgWer: store.get(P + 'aufgWer') || 'ich', aufgUeber: false, suche: '', phase: store.get(P + 'phase') || '', archiv: false };
let MEL_VORHER = null; // «gesehen bis» beim Öffnen der Benachrichtigungen (für die Marke «neu»)

// ------------------------------------------------------------ Anmeldung (Microsoft Entra ID, Autorisierungscode mit PKCE)
const SCOPE = 'openid profile offline_access User.Read Files.Read.All Sites.Read.All';
const eingerichtet = () => !!(K.lokal || (K.tenantId && K.clientId && (K.datenLink || K.datenOrt)));
const authUrl = (teil) => `https://login.microsoftonline.com/${encodeURIComponent(K.tenantId)}/oauth2/v2.0/${teil}`;
const rueckUrl = () => location.origin + location.pathname.replace(/index\.html$/, '');
const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
let TOKEN = null; // Zugriffstoken nur im Speicher

class AnmeldungNoetig extends Error {}

async function anmelden() {
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const state = b64url(crypto.getRandomValues(new Uint8Array(16)));
  store.set(P + 'pkce', JSON.stringify({ verifier, state }));
  const q = new URLSearchParams({
    client_id: K.clientId, response_type: 'code', redirect_uri: rueckUrl(), response_mode: 'query',
    scope: SCOPE, state, code_challenge: challenge, code_challenge_method: 'S256', prompt: 'select_account',
  });
  location.assign(authUrl('authorize') + '?' + q);
}

async function rueckkehrVerarbeiten() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return;
  const pk = JSON.parse(store.get(P + 'pkce') || '{}');
  store.del(P + 'pkce');
  history.replaceState(null, '', rueckUrl() + location.hash);
  if (q.get('error')) throw new Error((q.get('error_description') || q.get('error')).split('\n')[0]);
  if (!pk.state || q.get('state') !== pk.state) throw new Error('Die Anmeldung konnte nicht bestätigt werden. Bitte erneut anmelden.');
  await tokenHolen({ grant_type: 'authorization_code', code: q.get('code'), code_verifier: pk.verifier, redirect_uri: rueckUrl() });
}

async function tokenHolen(werte) {
  const r = await fetch(authUrl('token'), {
    method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: K.clientId, scope: SCOPE, ...werte }),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error((j.error_description || j.error || 'Anmeldung fehlgeschlagen').split('\r\n')[0]);
  TOKEN = { wert: j.access_token, bis: Date.now() + ((j.expires_in || 3600) - 120) * 1000 };
  if (j.refresh_token) store.set(P + 'rt', j.refresh_token); // gilt bei Web-Apps 24 h, danach neu anmelden
}

async function zugriff() {
  if (TOKEN && TOKEN.bis > Date.now()) return TOKEN.wert;
  const rt = store.get(P + 'rt');
  if (!rt) throw new AnmeldungNoetig();
  try { await tokenHolen({ grant_type: 'refresh_token', refresh_token: rt }); } catch { store.del(P + 'rt'); throw new AnmeldungNoetig(); }
  return TOKEN.wert;
}

function abmelden() {
  TOKEN = null; S = null; KONTO = null; ICH = null; PW = {};
  store.del(P + 'rt'); store.del(P + 'ich'); store.del(P + 'nav');
  location.hash = '#/uebersicht'; render();
}

// ------------------------------------------------------------ Daten aus SharePoint (Microsoft Graph)
async function graph(pfad, nochmal = true) {
  const r = await fetch(pfad.startsWith('https://') ? pfad : 'https://graph.microsoft.com/v1.0' + pfad, { headers: { Authorization: 'Bearer ' + (await zugriff()) } });
  if (r.status === 401 && nochmal) { TOKEN = null; return graph(pfad, false); }
  if (!r.ok) {
    const j = await r.json().catch(() => ({}));
    const e = new Error(j.error?.message || `Fehler ${r.status}`); e.status = r.status; throw e;
  }
  return r.json();
}
async function kinder(driveId, itemId) {
  const out = [];
  let url = `/drives/${driveId}/items/${itemId}/children?$top=999`;
  while (url) { const j = await graph(url); out.push(...j.value); url = j['@odata.nextLink'] || null; }
  return out;
}
const shareId = (link) => 'u!' + btoa(unescape(encodeURIComponent(link.trim()))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
async function jsonVon(driveId, item) {
  const u = item['@microsoft.graph.downloadUrl'];
  if (u) { try { const r = await fetch(u); if (r.ok) return await r.json(); } catch { /* unten über Graph */ } }
  const r = await fetch(`https://graph.microsoft.com/v1.0/drives/${driveId}/items/${item.id}/content`, { headers: { Authorization: 'Bearer ' + (await zugriff()) } });
  if (!r.ok) throw new Error(`${item.name} nicht lesbar (${r.status})`);
  return r.json();
}
async function parallel(liste, fn, n = 8) {
  const out = new Array(liste.length); let i = 0;
  await Promise.all(Array.from({ length: Math.min(n, liste.length) }, async () => {
    while (i < liste.length) { const k = i++; try { out[k] = await fn(liste[k]); } catch { out[k] = null; } }
  }));
  return out;
}

// Datenordner finden: über eine feste Kennung (datenOrt: { driveId, itemId }), einen Freigabelink (…/:f:/…)
// oder die normale Ordneradresse https://<firma>.sharepoint.com/sites/<Website>/<Bibliothek>/<Pfad>
let ORT = null;
async function ordnerFinden() {
  if (K.datenOrt) return K.datenOrt;
  const link = K.datenLink.trim();
  if (/\/:[a-z]:\//i.test(link)) { const w = await graph('/shares/' + shareId(link) + '/driveItem'); return { driveId: w.parentReference.driveId, itemId: w.id }; }
  const u = new URL(link);
  const teile = decodeURIComponent(u.pathname).split('/').filter(Boolean); // sites, Website, Bibliothek, …Pfad
  if (teile[0] !== 'sites' && teile[0] !== 'teams') throw new Error('Ordneradresse nicht erkannt.');
  const site = await graph(`/sites/${u.hostname}:/${teile[0]}/${encodeURIComponent(teile[1])}?$select=id`);
  const drives = (await graph(`/sites/${site.id}/drives?$select=id,name,webUrl`)).value;
  const lib = drives.find((d) => decodeURIComponent(new URL(d.webUrl).pathname).split('/').filter(Boolean)[2] === teile[2] || d.name === teile[2]);
  if (!lib) throw new Error('Dokumentbibliothek «' + teile[2] + '» nicht gefunden.');
  const pfad = teile.slice(3).map(encodeURIComponent).join('/');
  const item = await graph(`/drives/${lib.id}/root:/${pfad}?$select=id`);
  return { driveId: lib.id, itemId: item.id };
}

async function ladeSharePoint() {
  try { ORT = ORT || await ordnerFinden(); } catch (e) {
    if (e instanceof AnmeldungNoetig) throw e;
    throw new Error(e.status === 403 || e.status === 404 ? 'Kein Zugriff auf den Navigator-Ordner in SharePoint. Bitte beim Administrator Zugriff anfragen.' : e.message);
  }
  const wurzel = { id: ORT.itemId };
  const d = ORT.driveId;
  const oben = await kinder(d, wurzel.id);
  const datei = (n) => oben.find((k) => k.file && k.name === n);
  const ordner = (n) => oben.find((k) => k.folder && k.name === n);
  const sammlung = async (n) => {
    const o = ordner(n); if (!o) return [];
    const l = (await kinder(d, o.id)).filter((k) => k.file && k.name.endsWith('.json') && !k.name.startsWith('_tmp_'));
    // Dateien, deren Name nicht zur id passt (OneDrive-Konfliktkopien), auslassen – wie im Navigator
    return (await parallel(l, async (k) => { const r = await jsonVon(d, k); return r && r.id === k.name.slice(0, -5) ? r : null; })).filter(Boolean);
  };
  // Benachrichtigungen der letzten 45 Tage (Dateiname N-JJMMTT…, wie im Navigator)
  const meldungen = async () => {
    const o = ordner('benachrichtigungen'); if (!o) return [];
    const ab = new Date(Date.now() - 45 * 864e5), z = (n) => String(n).padStart(2, '0');
    const grenze = 'N-' + z(ab.getFullYear() % 100) + z(ab.getMonth() + 1) + z(ab.getDate());
    const l = (await kinder(d, o.id)).filter((k) => k.file && k.name.startsWith('N-') && k.name.endsWith('.json') && k.name >= grenze);
    return (await parallel(l, (k) => jsonVon(d, k).catch(() => null))).filter(Boolean);
  };
  const [team, projekte, aufgaben, benachrichtigungen, gueltig] = await Promise.all([datei('team.json') ? jsonVon(d, datei('team.json')) : [],
    sammlung('projekte'), sammlung('aufgaben'), meldungen().catch(() => []), datei('gueltig.json') ? jsonVon(d, datei('gueltig.json')).catch(() => ({})) : {}]);
  return { team, projekte, aufgaben, benachrichtigungen, gueltig };
}

async function ladeLokal() {
  const r = await fetch(K.lokal + 'alles.json', { cache: 'no-store' });
  if (!r.ok) throw new Error('Lokale Testdaten nicht gefunden');
  return r.json();
}

async function laden() {
  $('#neu').classList.add('dreht');
  try {
    const roh = K.lokal ? await ladeLokal() : await ladeSharePoint();
    if (!K.lokal && !KONTO) { try { const me = await graph('/me?$select=displayName,mail,userPrincipalName'); KONTO = { name: me.displayName, mail: (me.mail || me.userPrincipalName || '').toLowerCase() }; } catch { KONTO = null; } }
    PW = Object.fromEntries((roh.team || []).filter((t) => t.pw && t.pw.salz && t.pw.hash).map((t) => [t.id, t.pw]));
    const team = (roh.team || []).map(({ pw, einladung, ...t }) => t); // Passwortdaten nur in PW
    const projekte = (roh.projekte || []).map((p) => ({ ...p, phase: Math.max(1, ...((p.ablauf || {}).freigaben || []).map((f) => +f.phase || 1)) }));
    // Demo: Termine als Abstand zu heute («tage»), damit die Fantasiedaten nicht veralten
    const plus = (t) => { const d = new Date(); d.setDate(d.getDate() + t); return d.toISOString().slice(0, 10); };
    const aufgaben = (roh.aufgaben || []).map((a) => (a.tage != null ? { ...a, termin: plus(a.tage) } : a));
    const meldungen = (roh.benachrichtigungen || []).map((m) => (m.tage != null ? { ...m, zeit: plus(m.tage) + ' 09:00' } : m))
      .filter((m) => m && m.zeit).sort((a, b) => b.zeit.localeCompare(a.zeit));
    S = { team, projekte, aufgaben, meldungen, gueltig: roh.gueltig || {}, geladen: new Date() };
    if (K.demo && !store.get(P + 'ich')) store.set(P + 'ich', 'mf');
    ICH = K.demo ? personBestimmen() : navPerson();
  } finally { $('#neu').classList.remove('dreht'); }
}

function personBestimmen() {
  const gewaehlt = store.get(P + 'ich');
  if (gewaehlt && S.team.some((t) => t.id === gewaehlt)) return gewaehlt;
  if (!KONTO) return null;
  const n = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
  const t = S.team.find((x) => x.email && n(x.email) === n(KONTO.mail)) || S.team.find((x) => n(x.name) === n(KONTO.name));
  return t ? t.id : null;
}

// ------------------------------------------------------------ Navigator-Anmeldung (gleiches Passwort wie am PC)
// Prüfung wie server.py pw_pruefen: PBKDF2-HMAC-SHA256, 200'000 Runden, Salz als Hex, 32 Byte. Gültig 12 h wie die
// Sitzung am PC; ungültig, sobald die Person deaktiviert ist oder ihr Passwort geändert/zurückgesetzt wurde.
const PW_RUNDEN = 200000;
const NAV_STUNDEN = 12;
const hexZuBytes = (h) => new Uint8Array((h.match(/../g) || []).map((x) => parseInt(x, 16)));
const bytesZuHex = (b) => Array.from(new Uint8Array(b), (x) => x.toString(16).padStart(2, '0')).join('');
async function pwHash(pw, salz) {
  const schluessel = await crypto.subtle.importKey('raw', new TextEncoder().encode(String(pw)), 'PBKDF2', false, ['deriveBits']);
  return bytesZuHex(await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: hexZuBytes(salz), iterations: PW_RUNDEN }, schluessel, 256));
}
function gleich(a, b) { // Vergleich ohne frühes Abbrechen
  if (a.length !== b.length) return false;
  let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}
async function pwPruefen(pw, gespeichert) {
  if (!gespeichert || !pw) return false;
  return gleich(await pwHash(pw, gespeichert.salz), gespeichert.hash);
}
function navPerson() { // angemeldete Person, wenn die Anmeldung noch gilt
  let n = null; try { n = JSON.parse(store.get(P + 'nav') || 'null'); } catch { n = null; }
  const t = n && S.team.find((x) => x.id === n.id);
  if (!t || t.inaktiv || !PW[t.id] || PW[t.id].hash.slice(0, 10) !== n.stempel || !(n.bis > Date.now())) return null;
  return t.id;
}
const FEHLER = {}; // Person -> { n, bis } wie FEHLVERSUCHE am PC: nach 5 Fehlversuchen eine Minute warten
async function navAnmelden(pid, pw) {
  const f = FEHLER[pid] || { n: 0, bis: 0 };
  if (f.bis > Date.now()) throw new Error('Zu viele Fehlversuche. Bitte eine Minute warten.');
  const t = S.team.find((x) => x.id === pid && !x.inaktiv);
  if (!t) throw new Error('Bitte Ihren Namen wählen.');
  if (!PW[pid]) throw new Error('Für diese Person ist noch kein Zugang eingerichtet. Bitte zuerst im IBC Navigator am PC anmelden.');
  if (!(await pwPruefen(pw, PW[pid]))) {
    const n = f.n + 1;
    FEHLER[pid] = n >= 5 ? { n: 0, bis: Date.now() + 60000 } : { n, bis: 0 };
    throw new Error(n >= 5 ? 'Zu viele Fehlversuche. Bitte eine Minute warten.' : 'Passwort falsch.');
  }
  delete FEHLER[pid];
  store.set(P + 'nav', JSON.stringify({ id: pid, stempel: PW[pid].hash.slice(0, 10), bis: Date.now() + NAV_STUNDEN * 3600 * 1000 }));
  store.set(P + 'ich', pid);
  ICH = pid;
}
function navAbmelden() { store.del(P + 'nav'); ICH = null; location.hash = '#/uebersicht'; render(); }

function navLoginView() {
  const vorschlag = store.get(P + 'ich') || personBestimmen() || '';
  const aktive = S.team.filter((t) => !t.inaktiv);
  return `<div class="anmelden"><span class="logo gross">ibc</span><h1>Anmelden</h1>
    <p>Mit Ihrem Namen und Ihrem Passwort aus dem IBC Navigator – dasselbe wie am PC.</p>
    <form id="nav-form" class="navlogin" autocomplete="on">
      <label class="klein" for="nav-wer">Name</label>
      <select id="nav-wer" name="username" autocomplete="username"><option value="">– bitte wählen –</option>${aktive.map((t) => `<option value="${esc(t.id)}" ${t.id === vorschlag ? 'selected' : ''}>${esc(t.name)}</option>`).join('')}</select>
      <label class="klein" for="nav-pw">Passwort</label>
      <input type="password" id="nav-pw" name="password" autocomplete="current-password" required>
      <button class="btn" id="nav-los" type="submit">Anmelden</button>
      <p class="fehler" id="nav-fehler" role="alert"></p>
    </form>
    ${K.lokal ? '' : '<p class="klein">Passwort vergessen? Ein Administrator gibt Ihnen im Navigator am PC einen neuen Einladungscode.</p><button class="btn leer" id="abmelden">Microsoft-Konto abmelden</button>'}</div>`;
}

// ------------------------------------------------------------ Berechnungen (wie im Navigator)
const person = (id) => S.team.find((t) => t.id === id);
const name = (id) => person(id)?.name || '';
const kuerzel = (id) => (person(id)?.name || '?').split(' ').map((w) => w[0]).join('').slice(0, 2);
const avatar = (id) => `<span class="avatar ${id === 'mf' ? 'mf' : ''}">${esc(kuerzel(id))}</span>`;
const projekt = (id) => S.projekte.find((p) => p.id === id);
function summe(gruppen) {
  const s = { kv: 0, vertrag: 0, erwartung: 0, zahlung: 0, prognose: 0 };
  for (const g of gruppen || []) for (const k in s) s[k] += g[k] || 0;
  return s;
}
function kosten(p) {
  const ks = p.kostenstaende || [];
  if (!ks.length) return null;
  const s = summe(ks.at(-1).gruppen);
  s.datum = ks.at(-1).datum; s.abw = s.prognose - s.kv; s.abwP = s.kv ? s.abw / s.kv : 0;
  s.zahlP = s.prognose ? s.zahlung / s.prognose : 0;
  s.delta = ks.length > 1 ? s.prognose - summe(ks.at(-2).gruppen).prognose : 0;
  s.vorDatum = ks.length > 1 ? ks.at(-2).datum : null;
  return s;
}
const archiviert = (p) => !!(p && p.archiviert);
const aktiveProjekte = () => S.projekte.filter((p) => !archiviert(p));
// Offen = nicht erledigt und nicht in einem archivierten Projekt (wie im Navigator am PC)
const offen = (a) => a.status !== 'erledigt' && !archiviert(projekt(a.projektId));
const istGueltig = (pfad) => !!(S.gueltig || {})[pfad];
const meineMeldungen = () => (ICH ? (S.meldungen || []).filter((m) => (m.an || []).includes(ICH)) : []);
const gesehenBis = () => store.get(P + 'gesehen.' + ICH) || '';
const neueMeldungen = () => meineMeldungen().filter((m) => m.zeit > gesehenBis());
const ueberfaellig = (a) => offen(a) && a.termin && a.termin < heute();
const abwKlasse = (x) => (x > 0.005 ? 'pos' : x < -0.005 ? 'neg' : '');

// ------------------------------------------------------------ Ansichten
function render() {
  const [route, arg] = (location.hash.replace(/^#\//, '') || 'uebersicht').split('/');
  const main = $('#main');
  $('#zurueck').hidden = route !== 'projekt' || !S;
  if (!S) $('#titel').textContent = 'IBC Navigator';
  if (!eingerichtet()) {
    $('#tabs').hidden = true;
    main.innerHTML = `<div class="leer"><h2>Noch nicht eingerichtet</h2><p>In <code>konfig.js</code> fehlen Tenant-ID, Client-ID oder der Link zum Datenordner.</p></div>`;
    return;
  }
  if (!S) {
    $('#tabs').hidden = true;
    if (!K.lokal && !store.get(P + 'rt') && !TOKEN) {
      main.innerHTML = `<div class="anmelden"><span class="logo gross">ibc</span><h1>IBC Navigator</h1>
        <p>Projekte, Kosten und Pendenzen – unterwegs, nur lesen.</p>
        <button class="btn" id="login">Mit Microsoft anmelden</button>
        <p class="klein">Mit Ihrem Geschäftskonto (wie bei Outlook und Teams).</p></div>`;
      $('#login').onclick = () => anmelden();
    } else main.innerHTML = '<p class="laden">Lade Daten aus SharePoint …</p>';
    return;
  }
  if (!K.demo && !ICH) {
    $('#tabs').hidden = true; $('#zurueck').hidden = true; $('#titel').textContent = 'IBC Navigator';
    if (!$('#nav-form')) { main.innerHTML = navLoginView(); const f = $('#nav-wer').value ? $('#nav-pw') : $('#nav-wer'); f.focus(); }
    return;
  }
  $('#tabs').hidden = false;
  document.querySelectorAll('#tabs a').forEach((a) => a.classList.toggle('aktiv', a.dataset.r === route || (route === 'projekt' && a.dataset.r === 'projekte')));
  const meine = ICH ? S.aufgaben.filter((a) => a.zustaendig === ICH && offen(a)) : [];
  $('#badge').textContent = meine.length || '';
  if (route === 'meldungen' && render.route !== 'meldungen') MEL_VORHER = gesehenBis();
  render.route = route;
  if (route === 'meldungen' && meineMeldungen().length) store.set(P + 'gesehen.' + ICH, meineMeldungen()[0].zeit);
  $('#badge-mel').textContent = neueMeldungen().length || '';
  const views = { uebersicht, projekte: projekteView, projekt: () => projektView(decodeURIComponent(arg || '')), aufgaben: aufgabenView, meldungen: meldungenView, ich: kontoView };
  $('#titel').textContent = { projekt: projekt(decodeURIComponent(arg || ''))?.name || 'Projekt', projekte: 'Projekte', aufgaben: 'Pendenzen', meldungen: 'Benachrichtigungen', ich: 'Konto' }[route] || 'IBC Navigator';
  main.innerHTML = (K.demo ? '<div class="demo">Demo mit Fantasiedaten – keine echten Projekte</div>' : '') + (views[route] || uebersicht)();
  if (route + arg !== render.zuletzt) window.scrollTo(0, 0);
  render.zuletzt = route + arg;
}

function uebersicht() {
  const rows = aktiveProjekte().map((p) => ({ p, k: kosten(p) })).filter((x) => x.k);
  const kv = rows.reduce((s, x) => s + x.k.kv, 0), pr = rows.reduce((s, x) => s + x.k.prognose, 0), za = rows.reduce((s, x) => s + x.k.zahlung, 0);
  const meine = ICH ? S.aufgaben.filter((a) => a.zustaendig === ICH && offen(a)).sort((a, b) => (a.termin || '9').localeCompare(b.termin || '9')) : [];
  const ueber = S.aufgaben.filter(ueberfaellig);
  const sprung = rows.filter((x) => x.k.kv && x.k.delta / x.k.kv > 0.01).sort((a, b) => b.k.delta - a.k.delta);
  const std = new Date().getHours();
  return `<h1 class="gruss">${std < 11 ? 'Guten Morgen' : std < 18 ? 'Guten Tag' : 'Guten Abend'}${ICH ? ', ' + esc(name(ICH).split(' ')[0]) : ''}</h1>
    <div class="kpis">
      <div class="kpi"><small>Projekte</small><b>${aktiveProjekte().length}</b></div>
      <div class="kpi akzent"><small>Prognose</small><b>${mio(pr)}</b><span class="${abwKlasse(kv ? (pr - kv) / kv : 0)}">${proz(kv ? (pr - kv) / kv : 0)} ggü. KV</span></div>
      <div class="kpi"><small>Bezahlt</small><b>${Math.round(pr ? (za / pr) * 100 : 0)} %</b><span>CHF ${mio(za)}</span></div>
      <div class="kpi"><small>Meine offenen</small><b>${meine.length}</b><span class="${meine.filter(ueberfaellig).length ? 'pos' : ''}">${meine.filter(ueberfaellig).length} überfällig</span></div>
    </div>
    ${neueMeldungen().length ? `<a class="karte hinweis-neu" href="#/meldungen">🔔 <b>${neueMeldungen().length} neue Benachrichtigung${neueMeldungen().length === 1 ? '' : 'en'}</b> <span>ansehen →</span></a>` : ''}
    ${ueberKarte(ueber)}
    <section class="karte"><h2>Meine nächsten Pendenzen</h2>
      ${ICH ? (meine.length ? meine.slice(0, 5).map(aufgabeZeile).join('') : '<p class="klein">Keine offenen Pendenzen.</p>')
        : '<p class="klein">Ihr Konto ist noch keiner Person im Team zugeordnet. <a href="#/ich">Zuordnen →</a></p>'}</section>
    ${sprung.length ? `<section class="karte"><h2>Prognose gestiegen</h2>${sprung.slice(0, 5).map(({ p, k }) => `
      <a class="zeile" href="#/projekt/${encodeURIComponent(p.id)}"><div class="t"><b>${esc(p.name)}</b><small>seit ${datum(k.vorDatum)} · ${proz(k.delta / k.kv)} vom KV</small></div>
        <div class="w pos">+${chf(k.delta)}</div></a>`).join('')}</section>` : ''}
    <p class="stand">Stand ${S.geladen.toLocaleTimeString('de-CH', { hour: '2-digit', minute: '2-digit' })} · nur lesen</p>`;
}

function ueberKarte(ueber) {
  if (!ueber.length) return '<section class="karte"><h2>Überfällige Pendenzen</h2><p class="klein">Keine – alles im Termin.</p></section>';
  const pro = {};
  ueber.forEach((a) => (pro[a.zustaendig || ''] ||= []).push(a));
  const zeilen = Object.entries(pro).map(([id, l]) => ({ id, l: l.sort((a, b) => a.termin.localeCompare(b.termin)) }))
    .sort((a, b) => b.l.length - a.l.length);
  const max = zeilen[0].l.length;
  return `<section class="karte"><h2>Überfällige Pendenzen <span class="zahl">${ueber.length}</span></h2>
    ${zeilen.map(({ id, l }) => { const t = tageSeit(l[0].termin); return `
      <a class="zeile" href="#/aufgaben" data-wer="${esc(id || '-')}">${id ? avatar(id) : '<span class="avatar">?</span>'}
        <div class="t"><b>${esc(name(id) || 'Nicht zugewiesen')}</b><small>älteste: ${esc(l[0].titel)}</small>
          <div class="balken"><i style="width:${Math.max(6, (l.length / max) * 100)}%"></i></div></div>
        <div class="w"><b>${l.length}</b><small class="${t > 30 ? 'pos' : ''}">seit ${t} ${t === 1 ? 'Tag' : 'Tagen'}</small></div></a>`; }).join('')}</section>`;
}

function projekteView() {
  const q = UI.suche.toLowerCase();
  const nArchiv = S.projekte.filter(archiviert).length;
  const rows = S.projekte.filter((p) => (UI.archiv ? archiviert(p) : !archiviert(p)) && (!UI.phase || String(p.phase) === UI.phase))
    .map((p) => ({ p, k: kosten(p) }))
    .filter(({ p }) => !q || `${p.name} ${p.projektNr}`.toLowerCase().includes(q))
    .sort((a, b) => (b.k?.abwP ?? -9) - (a.k?.abwP ?? -9));
  return `<input type="search" id="suche" placeholder="Projekt suchen" value="${esc(UI.suche)}" autocomplete="off">
    <div class="filter"><select id="f-phase"><option value="">Alle Phasen</option>${[1, 2, 3, 4, 5].map((n) => `<option value="${n}" ${UI.phase === String(n) ? 'selected' : ''}>Phase ${n} · ${esc(PHASEN[n])}</option>`).join('')}</select>
      ${nArchiv ? `<label class="schalter"><input type="checkbox" id="f-archiv" ${UI.archiv ? 'checked' : ''}> nur archivierte Projekte (${nArchiv})</label>` : ''}</div>
    <div class="liste">${rows.map(({ p, k }) => `
      <a class="projekt" href="#/projekt/${encodeURIComponent(p.id)}">
        <div class="t"><b>${esc(p.name)}</b><small>${esc(p.projektNr || '')} · Phase ${p.phase} ${esc(PHASEN[p.phase] || '')}${archiviert(p) ? ' · archiviert' : ''}</small></div>
        ${k ? `<div class="w"><b class="${abwKlasse(k.abwP)}">${proz(k.abwP)}</b><small>${mio(k.prognose)}</small></div>` : '<div class="w klein">ohne Kosten</div>'}
      </a>`).join('') || `<p class="klein">Keine Projekte${UI.phase ? ' in Phase ' + UI.phase : ''} gefunden.</p>`}</div>`;
}

function projektView(id) {
  const p = projekt(id);
  if (!p) return '<p class="klein">Projekt nicht gefunden.</p>';
  const k = kosten(p);
  const auf = S.aufgaben.filter((a) => a.projektId === p.id && a.status !== 'erledigt').sort((a, b) => (a.termin || '9').localeCompare(b.termin || '9'));
  const ks = p.kostenstaende || [];
  const gruppen = ks.length ? ks.at(-1).gruppen.filter((g) => g.kv || g.prognose) : [];
  const maxG = Math.max(1, ...gruppen.map((g) => Math.max(g.kv || 0, g.prognose || 0)));
  return `${archiviert(p) ? `<div class="archiv">Archiviert seit ${datum(p.archiviert)} – erscheint nicht in Übersicht und Listen.</div>` : ''}<div class="pkopf"><div class="klein">${esc(p.projektNr || '')}${p.leitung ? ' · Leitung ' + esc(name(p.leitung)) : ''}</div>
      <div class="phasen">${[1, 2, 3, 4, 5].map((n) => `<span class="${n < p.phase ? 'fertig' : n === p.phase ? 'jetzt' : ''}" title="${esc(PHASEN[n])}">${n}</span>`).join('')}
        <b>${esc(PHASEN[p.phase] || '')}</b></div></div>
    ${k ? `<div class="kpis">
      <div class="kpi"><small>KV-Rev.</small><b>${mio(k.kv)}</b></div>
      <div class="kpi akzent"><small>Prognose</small><b>${mio(k.prognose)}</b><span class="${abwKlasse(k.abwP)}">${proz(k.abwP)} ggü. KV</span></div>
      <div class="kpi"><small>Abweichung</small><b class="${abwKlasse(k.abwP)}">${k.abw > 0 ? '+' : ''}${chf(k.abw)}</b><span>CHF</span></div>
      <div class="kpi"><small>Bezahlt</small><b>${Math.round(k.zahlP * 100)} %</b><span>CHF ${mio(k.zahlung)}</span></div>
    </div>
    <section class="karte"><h2>Prognose-Verlauf</h2>${ks.slice().reverse().map((x, i, arr) => {
      const pr = summe(x.gruppen).prognose, vor = arr[i + 1] ? summe(arr[i + 1].gruppen).prognose : null, d = vor == null ? 0 : pr - vor;
      return `<div class="zeile"><div class="t"><b>${datum(x.datum)}</b></div><div class="w"><b>${chf(pr)}</b>${vor != null ? `<small class="${d > 0 ? 'pos' : d < 0 ? 'neg' : ''}">${d ? (d > 0 ? '+' : '') + chf(d) : '±0'}</small>` : '<small>erster Stand</small>'}</div></div>`;
    }).join('')}</section>
    <section class="karte"><h2>Kosten nach Hauptgruppen <span class="klein">Stand ${datum(k.datum)}</span></h2>
      <p class="legende"><i class="kv"></i> KV-Rev. <i class="pr"></i> Prognose</p>
      ${gruppen.map((g) => { const a = g.kv ? (g.prognose - g.kv) / g.kv : 0; return `<div class="gruppe">
        <div class="gk"><b>${esc(g.bkp)} ${esc(g.bez || '')}</b><span class="${abwKlasse(g.kv ? a : 0)}">${g.kv ? proz(a) : ''}</span></div>
        <div class="gb"><i class="kv" style="width:${(g.kv / maxG) * 100}%"></i><i class="pr ${g.kv && g.prognose > g.kv * 1.005 ? 'hoch' : ''}" style="width:${(g.prognose / maxG) * 100}%"></i></div>
        <div class="gw klein">${chf(g.kv)} → <b>${chf(g.prognose)}</b></div></div>`; }).join('')}</section>` : '<p class="klein">Noch kein Baukostenstand.</p>'}
    ${verkaufKarte(p)}
    <section class="karte"><h2>Offene Pendenzen <span class="klein">${auf.length}</span></h2>${auf.map(aufgabeZeile).join('') || '<p class="klein">Keine.</p>'}</section>`;
}

function aufgabeZeile(a) {
  const p = projekt(a.projektId), ua = a.unteraufgaben || [];
  return `<details class="aufgabe ${a.prio === 'hoch' ? 'hoch' : ''}"><summary>
      ${avatar(a.zustaendig)}<div class="t"><b>${esc(a.titel)}</b><small>${esc(p?.name || 'ohne Projekt')}${a.status === 'in Arbeit' ? ' · in Arbeit' : ''}${ua.length ? ` · ☑ ${ua.filter((u) => u.erledigt).length}/${ua.length}` : ''}${(a.dateien || []).length ? ` · 📎${a.dateien.length}` : ''}</small></div>
      <div class="w ${ueberfaellig(a) ? 'pos' : ''}">${a.termin ? datum(a.termin) : ''}</div></summary>
    <div class="detail">
      <div><span class="klein">Zuständig</span> ${esc(name(a.zustaendig) || '–')}</div>
      ${a.phase ? `<div><span class="klein">Phase</span> ${a.phase} ${esc(PHASEN[a.phase] || '')}</div>` : ''}
      ${a.notiz ? `<p>${esc(a.notiz)}</p>` : ''}
      ${ua.length ? `<ul class="ua">${ua.map((u) => `<li class="${u.erledigt ? 'fertig' : ''}"><span>${u.erledigt ? '☑' : '☐'}</span> ${esc(u.text)}${u.erledigt && u.von ? ` <small>· ${esc(u.von)}</small>` : ''}</li>`).join('')}</ul>` : ''}
      ${(a.dateien || []).length ? `<div class="dateien">${a.dateien.slice().sort((x, y) => istGueltig(y) - istGueltig(x)).map(dateiKnopf).join('')}</div>` : ''}
      ${(a.verlauf || []).slice(-3).reverse().map((v) => `<div class="klein">${esc(v.zeit)} · ${esc(v.wer)}: ${esc(v.was)}</div>`).join('')}
      ${p ? `<a href="#/projekt/${encodeURIComponent(p.id)}" class="klein">Zum Projekt →</a>` : ''}
    </div></details>`;
}

function aufgabenView() {
  let l = S.aufgaben.filter(offen);
  if (UI.aufgWer === 'ich') l = l.filter((a) => a.zustaendig === ICH);
  else if (UI.aufgWer === '-') l = l.filter((a) => !a.zustaendig);
  else if (UI.aufgWer) l = l.filter((a) => a.zustaendig === UI.aufgWer);
  const nUeber = l.filter(ueberfaellig).length;
  if (UI.aufgUeber) l = l.filter(ueberfaellig);
  l.sort((a, b) => (a.termin || '9').localeCompare(b.termin || '9'));
  const teamOpt = S.team.filter((t) => !t.inaktiv || t.id === UI.aufgWer);
  return `<div class="filter">
      <select id="f-wer"><option value="ich" ${UI.aufgWer === 'ich' ? 'selected' : ''}>Meine Pendenzen</option>
        <option value="" ${UI.aufgWer === '' ? 'selected' : ''}>Ganzes Team</option>
        ${teamOpt.map((t) => `<option value="${esc(t.id)}" ${UI.aufgWer === t.id ? 'selected' : ''}>${esc(t.name)}</option>`).join('')}</select>
      <label class="schalter"><input type="checkbox" id="f-ueber" ${UI.aufgUeber ? 'checked' : ''}> nur überfällige (${nUeber})</label>
    </div>
    ${UI.aufgWer === 'ich' && !ICH ? '<p class="klein">Ihr Konto ist noch keiner Person zugeordnet. <a href="#/ich">Zuordnen →</a></p>' : ''}
    <section class="karte">${l.map(aufgabeZeile).join('') || '<p class="klein">Keine offenen Pendenzen.</p>'}</section>`;
}

function verkaufKarte(p) {
  const e = p.einheiten || [], neben = p.nebenobjekte || [];
  if (!e.length) return '';
  const n = (s) => e.filter((x) => (x.status || 'frei') === s).length;
  const frei = e.filter((x) => (x.status || 'frei') === 'frei').reduce((s, x) => s + (x.preis || 0), 0);
  return `<section class="karte"><h2>Verkauf <span class="klein">${e.length} Einheiten</span></h2>
    <div class="vk"><span class="frei">frei <b>${n('frei')}</b></span><span class="reserviert">reserviert <b>${n('reserviert')}</b></span><span class="verkauft">verkauft <b>${n('verkauft')}</b></span></div>
    ${frei ? `<p class="klein">Angebotswert frei: CHF ${mio(frei)}</p>` : ''}
    ${e.map((x) => `<div class="zeile"><div class="t"><b>${esc(x.nr)} · ${esc(x.typ || '–')}</b><small>${esc(x.geschoss || '')}${x.zimmer ? ' · ' + esc(x.zimmer) + ' Zi.' : ''}${x.hnf ? ' · ' + esc(x.hnf) + ' m²' : ''}${x.kaeufer ? ' · ' + esc(x.kaeufer) : ''}</small></div>
      <div class="w"><b>${x.preis ? chf(x.preis) : '–'}</b><small class="st ${esc(x.status || 'frei')}">${esc(x.status || 'frei')}</small></div></div>`).join('')}
    ${neben.length ? `<h3>Nebenobjekte</h3>${neben.map((x) => `<div class="zeile"><div class="t"><b>${esc(x.bez)}</b><small>${esc(x.anzahl)} Stück</small></div><div class="w"><b>${x.preis ? chf(x.preis) : '–'}</b><small>pro Stück</small></div></div>`).join('')}` : ''}
    ${p.verkaufsliste ? `<p class="klein">Quelle: ${esc(String(p.verkaufsliste.pfad || '').split('/').pop())}${p.verkaufsliste.eingelesen ? ', eingelesen ' + esc(p.verkaufsliste.eingelesen.slice(0, 10).split('-').reverse().join('.')) : ''}</p>` : ''}</section>`;
}

function dateiKnopf(pfad) {
  const nm = String(pfad).split('/').pop();
  return `<button type="button" class="datei ${istGueltig(pfad) ? 'gueltig' : ''}" data-datei="${esc(pfad)}" title="${istGueltig(pfad) ? 'Gültige Fassung' : ''}">${istGueltig(pfad) ? '★' : '📄'} ${esc(nm)}</button>`;
}

// Dateien nur ansehen: über Microsoft Graph die Web-Adresse holen und im Browser bzw. in der Office-App öffnen.
// Dafür braucht konfig.js «bibliothek»: { '<oberster Ordner der Wissensbibliothek>': Freigabelink oder { driveId, itemId } }.
async function dateiOeffnen(pfad) {
  if (K.lokal) return toast('In der Demo lassen sich keine Dateien öffnen. In der echten App öffnet sich hier die Datei.', '', 6000);
  const [wurzel, ...rest] = String(pfad).split('/');
  let ort = (K.bibliothek || {})[wurzel];
  if (!ort) return toast('Diese Ablage ist für das Handy nicht eingerichtet – Datei bitte am PC öffnen.', 'warn', 6000);
  const fenster = window.open('', '_blank');
  try {
    if (typeof ort === 'string') { // Freigabelink des Ordners: einmal in eine Kennung übersetzen
      const it = await graph(`/shares/${shareId(ort)}/driveItem?$select=id,parentReference`);
      ort = K.bibliothek[wurzel] = { driveId: it.parentReference.driveId, itemId: it.id };
    }
    const item = await graph(`/drives/${ort.driveId}/items/${ort.itemId}:/${rest.map(encodeURIComponent).join('/')}?$select=webUrl`);
    if (fenster) fenster.location.href = item.webUrl; else location.href = item.webUrl;
  } catch (e) {
    if (fenster) fenster.close();
    toast(e.status === 404 ? 'Datei nicht gefunden – verschoben oder gelöscht?' : e.status === 403 ? 'Kein Zugriff auf diese Datei.' : e.message, 'err', 6000);
  }
}

const MEL_SYMBOL = { zugewiesen: '👤', erledigt: '✅', status: '↻', termin: '📅', projekt: '📁' };
function meldungenView() {
  const l = meineMeldungen();
  const recht = 'Notification' in window ? Notification.permission : 'nicht';
  return `<section class="karte">${l.length ? l.map((m) => {
      const a = S.aufgaben.find((x) => x.id === m.aufgabeId), p = projekt(m.projektId);
      return `<div class="zeile meldung"><div class="t"><b>${m.zeit > (MEL_VORHER || '') ? '<span class="neu">neu</span> ' : ''}${MEL_SYMBOL[m.art] || '•'} ${esc(m.titel)}</b>
        <small>${esc(m.text)} · ${esc(m.von || '')}, ${datum(m.zeit.slice(0, 10))} ${esc(m.zeit.slice(11, 16))}${p ? ' · ' + esc(p.name) : ''}${a ? '' : ' · (gelöscht)'}</small></div></div>`;
    }).join('') : '<p class="klein">Keine Benachrichtigungen in den letzten 45 Tagen.</p>'}</section>
    <section class="karte"><h2>Mitteilungen auf dem Handy</h2>
      <p class="klein">Wenn Pendenzen Ihnen zugewiesen, verschoben oder erledigt werden. Das Handy meldet sich, sobald die App geöffnet oder
        aktualisiert wird (alle 5 Minuten, solange sie offen ist). Bei ganz geschlossener App kommt keine Mitteilung – dafür bräuchte es einen eigenen Server.</p>
      ${recht === 'default' ? '<button class="btn" id="mitteilungen">Mitteilungen einschalten</button>'
        : recht === 'granted' ? '<p class="klein"><b>Mitteilungen sind eingeschaltet.</b></p>'
        : recht === 'denied' ? '<p class="klein">Mitteilungen sind gesperrt. Einschalten in Chrome: ⋮ → Einstellungen → Website-Einstellungen → Benachrichtigungen.</p>'
        : '<p class="klein">Dieser Browser kann keine Mitteilungen anzeigen.</p>'}</section>`;
}

// Neue Benachrichtigungen als Mitteilung des Handys (nur einmal pro Benachrichtigung)
async function mitteilen() {
  if (!S || !ICH || !('Notification' in window) || Notification.permission !== 'granted') return;
  const schl = P + 'gemeldet.' + ICH, bis = store.get(schl);
  const l = neueMeldungen().filter((m) => m.zeit > (bis || ''));
  if (meineMeldungen().length) store.set(schl, meineMeldungen()[0].zeit);
  if (!bis || !l.length) return; // erstes Mal: nur merken, nicht alles Alte melden
  const titel = l.length === 1 ? l[0].titel : `${l.length} neue Benachrichtigungen`;
  const text = l.length === 1 ? `${l[0].text} · ${l[0].von || ''}` : l.slice(0, 3).map((m) => m.titel).join(' · ');
  try {
    const reg = 'serviceWorker' in navigator ? await navigator.serviceWorker.getRegistration() : null;
    if (reg) await reg.showNotification(titel, { body: text, icon: 'icons/icon-192.png', badge: 'icons/icon-192.png', tag: 'ibc-meldungen', data: { url: location.href.split('#')[0] + '#/meldungen' } });
    else new Notification(titel, { body: text, icon: 'icons/icon-192.png' });
  } catch { /* ohne Mitteilung weiter */ }
}

function kontoView() {
  return `<section class="karte"><h2>Angemeldet</h2>
      ${K.demo ? '<p>Demo ohne Anmeldung. In der echten App meldet man sich mit dem Microsoft-Konto an, und die Daten kommen aus SharePoint.</p>'
        : K.lokal ? '<p>Testbetrieb mit lokalen Daten.</p>' : `<p><b>${esc(KONTO?.name || '–')}</b><br><span class="klein">${esc(KONTO?.mail || '')}</span></p>`}
      ${K.demo ? `<label class="klein" for="f-ich">Ich bin im Team</label>
      <select id="f-ich"><option value="">– bitte wählen –</option>${S.team.filter((t) => !t.inaktiv).map((t) => `<option value="${esc(t.id)}" ${ICH === t.id ? 'selected' : ''}>${esc(t.name)}</option>`).join('')}</select>
      <p class="klein">Bestimmt «Meine Pendenzen».</p>` : `<p><span class="klein">Im Navigator angemeldet als</span><br><b>${esc(name(ICH))}</b> <span class="klein">${esc(person(ICH)?.rolle || '')}</span></p>
      <button class="btn leer" id="nav-ab">Person wechseln</button>`}
      ${K.lokal || K.demo ? '' : '<button class="btn leer" id="abmelden">Ganz abmelden (auch Microsoft)</button>'}</section>
    <section class="karte"><h2>Über diese App</h2>
      <p class="klein">Nur lesen: Ändern, Erfassen und Einstellungen im IBC Navigator auf dem PC. Die Daten kommen bei jedem Öffnen frisch aus SharePoint
        und werden auf dem Handy nicht gespeichert. Die Microsoft-Anmeldung gilt 24 Stunden, die Navigator-Anmeldung 12 Stunden.</p>
      <p class="klein">Version ${VERSION_MOBIL}${ORT && !K.datenOrt ? `<br>Ordner-Kennung: <code id="ort">${esc(JSON.stringify(ORT))}</code>` : ''}</p></section>`;
}

// ------------------------------------------------------------ Ereignisse
document.addEventListener('click', (e) => {
  const w = e.target.closest('[data-wer]');
  if (w) { UI.aufgWer = w.dataset.wer; UI.aufgUeber = true; }
  if (e.target.id === 'abmelden') abmelden();
  if (e.target.id === 'nav-ab') navAbmelden();
  const d = e.target.closest('[data-datei]');
  if (d) dateiOeffnen(d.dataset.datei);
  if (e.target.id === 'mitteilungen') Notification.requestPermission().then(() => { mitteilen(); render(); });
});
document.addEventListener('submit', async (e) => {
  if (e.target.id !== 'nav-form') return;
  e.preventDefault();
  const knopf = $('#nav-los'), fehler = $('#nav-fehler');
  knopf.disabled = true; knopf.textContent = 'Prüfe …'; fehler.textContent = '';
  try { await navAnmelden($('#nav-wer').value, $('#nav-pw').value); render(); } catch (x) {
    fehler.textContent = x.message; knopf.disabled = false; knopf.textContent = 'Anmelden'; $('#nav-pw').select();
  }
});
document.addEventListener('change', (e) => {
  if (e.target.id === 'f-wer') { UI.aufgWer = e.target.value; store.set(P + 'aufgWer', UI.aufgWer); render(); }
  if (e.target.id === 'f-ueber') { UI.aufgUeber = e.target.checked; render(); }
  if (e.target.id === 'f-phase') { UI.phase = e.target.value; store.set(P + 'phase', UI.phase); render(); }
  if (e.target.id === 'f-archiv') { UI.archiv = e.target.checked; render(); }
  if (e.target.id === 'f-ich') { ICH = e.target.value || null; if (ICH) store.set(P + 'ich', ICH); else store.del(P + 'ich'); toast('Gespeichert'); render(); }
});
document.addEventListener('input', (e) => {
  if (e.target.id !== 'suche') return;
  UI.suche = e.target.value; const pos = e.target.selectionStart;
  render(); const i = $('#suche'); i.focus(); i.setSelectionRange(pos, pos);
});
$('#zurueck').onclick = () => (history.length > 1 ? history.back() : (location.hash = '#/projekte'));
$('#neu').onclick = () => aktualisieren(true);
window.addEventListener('hashchange', render);
// Nach längerer Pause (App wieder geöffnet) frisch laden
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && S && Date.now() - S.geladen > 5 * 60 * 1000) aktualisieren();
});

// Solange die App offen ist, alle 5 Minuten frisch laden (neue Benachrichtigungen)
setInterval(() => { if (S && document.visibilityState === 'visible' && Date.now() - S.geladen > 4.5 * 60 * 1000) aktualisieren(); }, 60 * 1000);

async function aktualisieren(meldung) {
  try { await laden(); render(); mitteilen(); if (meldung) toast('Aktualisiert'); } catch (e) {
    if (e instanceof AnmeldungNoetig) { S = null; render(); return; }
    toast(e.message, 'err', 8000);
    if (!S) $('#main').innerHTML = `<div class="leer"><h2>Daten nicht erreichbar</h2><p>${esc(e.message)}</p><button class="btn" id="nochmal">Erneut versuchen</button></div>`;
    if (!S) $('#nochmal').onclick = () => location.reload();
  }
}

(async function start() {
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
  render();
  if (!eingerichtet()) return;
  try { await rueckkehrVerarbeiten(); } catch (e) { toast(e.message, 'err', 8000); }
  if (K.lokal || TOKEN || store.get(P + 'rt')) { render(); await aktualisieren(); }
})();
