/**
 * BAMBOO LOUNGE · Gestionale prenotazioni tavoli
 * Google Sheet + Apps Script (web app). Riceve le richieste dalla pagina
 * https://bamboolounge.github.io/prenota/ e le scrive nel foglio "Prenotazioni".
 *
 * Installazione: vedi README.md (Estensioni > Apps Script, incolla, esegui setup, Distribuisci come app web).
 */

/* ======================= CONFIGURAZIONE ======================= */
const CFG = {
  TZ: 'Europe/Rome',
  NOTIFY_TO: '',              // mail che ricevono ogni nuova richiesta, separate da virgola. Vuoto = proprietario del foglio
  REPORT_TO: '',              // mail che ricevono l'Excel giornaliero. Vuoto = come NOTIFY_TO
  REPORT_HOUR: 16,            // ora invio report .xlsx (0-23, ora italiana)
  REPORT_DAYS: 7,             // il report copre oggi + N giorni
  ACK_EMAIL: false,           // true = manda al cliente (se ha messo l'email) "richiesta ricevuta"
  MAIL_CLIENT: { 'Confermata': true, 'In lista': true, 'Annullata': true, 'Rifiutata': true },   // stato cambiato dallo staff -> mail al cliente (se ha lasciato l'email)
  REPLY_TO: '',               // dove arrivano le risposte dei clienti a quelle mail. Vuoto = proprietario del foglio
  CAPACITY: 60,               // coperti massimi ai tavoli nello stesso momento
  HOLD_MIN: 90,               // il tavolo resta occupato un'ora e mezza dall'orario di arrivo
  SLOTS: ['19:00', '19:30', '20:00', '20:30', '21:00', '21:30', '22:00', '22:30', '23:00', '23:30', '00:00'],   // orari prenotabili (ultimo arrivo mezzanotte), uguali a TIMES della pagina
  MAX_PEOPLE: 60,             // oltre la capienza non ha senso, allineato a MAX_PEOPLE della pagina
  NIGHT_MAX: 180,             // persone massime per serata, tavoli + lista dopo cena insieme: raggiunto il tetto è sold out per entrambi
  LIST_SAME_DAY_UNTIL: '23:30',   // per la lista di stasera si può chiedere fino a quest'ora
  MAX_AHEAD_DAYS: 90,
  MAX_PER_PHONE_PER_DAY: 3,   // anti-spam: richieste per numero nelle 24 ore
  MIN_FILL_MS: 2500,          // anti-bot: moduli compilati più in fretta vengono scartati in silenzio
  RETENTION_DAYS: 365,        // cancellazione automatica (GDPR), allineata all'informativa
  PAGE_URL: 'https://bamboolounge.github.io/prenota/',
  VENUE_PHONE: '+393716609596',   // numero WhatsApp del locale: non accettato come numero del cliente
  NO_BOOKING_EVENTS: ['fabulosa'],   // serate di altri organizzatori (nome nel calendario, minuscolo): non si prenotano
  CLOSED_WEEKDAYS: [1, 2],    // 1 = lunedì, 2 = martedì: giorni di riposo, rifiutati anche lato server
  EVENTS_ID: '1TWq5wpbPpnppEpJ691IKOzHIdxfh3tJQ-z_b9pTJ1B0'   // foglio "Calendario EVENTI Bamboo" (letto, mai modificato)
};
/* ============================================================== */

const SH = { BOOK: 'Prenotazioni', LIST: 'Liste', NIGHT: 'Serata', DASH: 'Dashboard', CLIENTS: 'Clienti' };
const PAL = { HEAD: '#0F4C5C', HEAD_TXT: '#E8F3F4', PICK: '#D4EBEE' };   // palette gestionale: blu petrolio
const STATI = ['Da confermare', 'Confermata', 'In attesa', 'Rifiutata', 'Annullata', 'Arrivati', 'No-show'];
const LIBERANO = ['In attesa', 'Rifiutata', 'Annullata', 'No-show', "Lista d'attesa"];   // stati che NON occupano posti: tutti gli altri sì, anche lo stato vuoto. "Lista d'attesa" = nome vecchio di In attesa
const COLS = ['ID', 'Ricevuta il', 'Serata', 'Orario', 'Persone', 'Nome', 'Telefono', 'Email', 'Tipo tavolo', 'Occasione',
  'Note cliente', 'Stato', 'Tavolo', 'Note staff', 'Gestita da', 'Aggiornata il', 'WhatsApp', 'Lingua', 'Consenso marketing', '_ord'];
const C = {}; COLS.forEach((n, i) => C[n] = i + 1);             // indice colonna 1-based per nome
// Lista dopo cena (chi viene senza tavolo): foglio a parte, la approva lo staff
const COLS_L = ['ID', 'Ricevuta il', 'Serata', 'Persone', 'Nome', 'Telefono', 'Email', 'Note cliente', 'Stato', 'Note staff', 'Gestita da', 'Aggiornata il', 'WhatsApp', 'Lingua', 'Consenso marketing'];
const CL = {}; COLS_L.forEach((n, i) => CL[n] = i + 1);
const STATI_L = ['Da confermare', 'In lista', 'Rifiutata', 'Annullata', 'Entrati', 'No-show'];
const LIBERANO_L = ['Rifiutata', 'Annullata', 'No-show'];          // stati della lista che NON occupano posti
const OCC = { compleanno: 'Compleanno', anniversario: 'Anniversario', addio: 'Addio celibato/nubilato', lavoro: 'Lavoro', altro: 'Altro' };

/* ---------------------------- WEB APP ---------------------------- */

function doGet(e) {
  if (e && e.parameter && e.parameter.events) return json_({ ok: true, events: events_(), avail: availSafe_(), list: listAvailSafe_() });
  if (e && e.parameter && e.parameter.avail) return json_({ ok: true, avail: availSafe_(), list: listAvailSafe_() });
  return json_({ ok: true, service: 'bamboo-prenota' });
}

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.hp || (typeof d.ms === 'number' && d.ms < CFG.MIN_FILL_MS)) return json_({ ok: true, id: fakeId_() }); // bot: finto ok
    if (d.kind === 'list') return postList_(d);                     // lista dopo cena
    const v = validate_(d);
    if (!v.ok) return json_({ ok: false, error: 'invalid', field: v.field });

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    let id, seats, hist, night;
    try {
      const sh = book_();
      const last = sh.getLastRow();
      const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
      const now = new Date();
      const dayAgo = now.getTime() - 864e5;
      let recent = 0, seen = 0, noshow = 0;
      const tn = todayNight_();
      for (const r of rows) {
        if (String(r[C['Telefono'] - 1]).replace(/\D/g, '') !== v.phone.replace(/\D/g, '')) continue;
        if (ymd_(r[C['Serata'] - 1]) === v.date && ['Annullata', 'Rifiutata'].indexOf(r[C['Stato'] - 1]) < 0)
          return json_({ ok: false, error: 'dup', id: r[C['ID'] - 1] });
        if (r[C['Ricevuta il'] - 1] instanceof Date && r[C['Ricevuta il'] - 1].getTime() > dayAgo) recent++;
        const st = r[C['Stato'] - 1];                                   // storico del cliente, per la mail allo staff
        if (st === 'No-show') noshow++;
        else if ((st === 'Arrivati' || st === 'Confermata') && ymd_(r[C['Serata'] - 1]) < tn) seen++;
      }
      hist = seen || noshow ? `già venuto ${seen} ${seen === 1 ? 'volta' : 'volte'}${noshow ? `, ${noshow} no-show` : ''}` : 'prima prenotazione';
      if (recent >= CFG.MAX_PER_PHONE_PER_DAY) return json_({ ok: false, error: 'limit' });

      // capienza: posti liberi per tutte le 2 ore a partire dall'orario scelto
      const times = last > 1 ? sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues() : [];
      const list = seatsOf_(rows, times, v.date)[v.date] || [];
      const free = freeAt_(list, ord_(v.time));
      const used = nightPax_(rows)[v.date] || 0, left = Math.max(0, CFG.NIGHT_MAX - used);   // tetto della serata: tavoli + lista
      if (free < v.people || left < v.people) return json_({ ok: false, error: 'full', free: capMap_(freeMap_(list), left) });
      seats = CFG.CAPACITY - free + v.people;
      night = used + v.people;

      const ids = new Set(rows.map(r => r[0]));
      do { id = newId_(v.date); } while (ids.has(id));

      const row = new Array(COLS.length).fill('');
      row[C['ID'] - 1] = id;
      row[C['Ricevuta il'] - 1] = now;
      row[C['Serata'] - 1] = Utilities.parseDate(v.date, CFG.TZ, 'yyyy-MM-dd');
      row[C['Orario'] - 1] = v.time;
      row[C['Persone'] - 1] = v.people;
      row[C['Nome'] - 1] = safe_(v.name);
      row[C['Telefono'] - 1] = v.phone;
      row[C['Email'] - 1] = safe_(v.email);
      row[C['Tipo tavolo'] - 1] = safe_(v.type);
      row[C['Occasione'] - 1] = OCC[v.occasion] || '';
      row[C['Note cliente'] - 1] = safe_(v.notes);
      row[C['Stato'] - 1] = 'Da confermare';
      row[C['WhatsApp'] - 1] = waFormula_(v, id);
      row[C['Lingua'] - 1] = v.lang.toUpperCase();
      row[C['Consenso marketing'] - 1] = v.marketing ? 'Sì' : 'No';
      row[C['_ord'] - 1] = ord_(v.time);
      // telefono e orario restano testo: le colonne G e D sono formattate come testo da setup()
      writeRow_(sh, last + 1, row);
    } finally {
      lock.releaseLock();
    }

    try { notify_(v, id, seats, hist, night); } catch (err) { console.error('notify', err); }
    if (CFG.ACK_EMAIL && v.email) { try { ack_(v, id); } catch (err) { console.error('ack', err); } }
    return json_({ ok: true, id: id });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

/* ---------------------------- CAPIENZA ----------------------------- */

/** Prenotazioni che occupano posti, per serata: { 'yyyy-MM-dd': [[ord, persone], ...] }.
 *  rows = valori del foglio Prenotazioni, times = valori visualizzati della colonna Orario. */
function seatsOf_(rows, times, fromDate) {
  const out = {};
  rows.forEach((r, i) => {
    const d = ymd_(r[C['Serata'] - 1]), n = Number(r[C['Persone'] - 1]);
    const t = String((times[i] && times[i][0]) || '').trim().replace('.', ':');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || (fromDate && d < fromDate) || !(n > 0) || !/^\d{1,2}:\d{2}$/.test(t)) return;
    if (LIBERANO.indexOf(String(r[C['Stato'] - 1]).trim()) >= 0) return;
    (out[d] = out[d] || []).push([ord_(t), n]);
  });
  return out;
}
/** Posti liberi per chi arriva a `start` (scala ord_) e tiene il tavolo HOLD_MIN minuti. */
function freeAt_(list, start) {
  const end = start + CFG.HOLD_MIN;
  const pts = [start].concat(list.map(x => x[0]).filter(s => s > start && s < end));   // l'occupazione sale solo agli arrivi
  let peak = 0;
  pts.forEach(t => {
    let occ = 0;
    list.forEach(x => { if (x[0] <= t && t < x[0] + CFG.HOLD_MIN) occ += x[1]; });
    if (occ > peak) peak = occ;
  });
  return Math.max(0, CFG.CAPACITY - peak);
}
function freeMap_(list) { const o = {}; CFG.SLOTS.forEach(t => { o[t] = freeAt_(list || [], ord_(t)); }); return o; }
/** Persone che contano sul tetto della serata (NIGHT_MAX), tavoli + lista, esclusi gli stati che liberano il posto.
 *  bookRows / listRows = valori dei fogli Prenotazioni e Liste; se mancano li legge. Torna { 'yyyy-MM-dd': persone }. */
function nightPax_(bookRows, listRows) {
  const out = {}, add = (d, n) => { if (/^\d{4}-\d{2}-\d{2}$/.test(d) && n > 0) out[d] = (out[d] || 0) + n; };
  if (!bookRows) { const sh = book_(), last = sh.getLastRow(); bookRows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : []; }
  if (!listRows) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST); listRows = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COLS_L.length).getValues() : []; }
  bookRows.forEach(r => { if (LIBERANO.indexOf(String(r[C['Stato'] - 1]).trim()) < 0) add(ymd_(r[C['Serata'] - 1]), Number(r[C['Persone'] - 1])); });
  listRows.forEach(r => { if (LIBERANO_L.indexOf(String(r[CL['Stato'] - 1]).trim()) < 0) add(ymd_(r[CL['Serata'] - 1]), Number(r[CL['Persone'] - 1])); });
  return out;
}
/** Posti ancora liberi sotto il tetto della serata. */
const nightFree_ = (pax, d) => Math.max(0, CFG.NIGHT_MAX - (pax[d] || 0));
/** Posti per orario, limitati anche da quelli rimasti nella serata. */
function capMap_(m, night) { const o = {}; Object.keys(m).forEach(t => { o[t] = Math.min(m[t], night); }); return o; }
/** Posti liberi per la pagina: solo serate e orari non completamente liberi. */
function avail_() {
  const sh = book_(), last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
  const times = last > 1 ? sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues() : [];
  const tn = todayNight_(), by = seatsOf_(rows, times, tn), pax = nightPax_(rows), out = {};
  Object.keys(by).concat(Object.keys(pax)).forEach(d => {          // anche serate senza tavoli ma con la lista quasi piena
    if (d < tn || out[d]) return;
    const m = capMap_(freeMap_(by[d]), nightFree_(pax, d)), o = {};
    Object.keys(m).forEach(t => { if (m[t] < CFG.CAPACITY) o[t] = m[t]; });
    if (Object.keys(o).length) out[d] = o;
  });
  return out;
}
function availSafe_() { try { return avail_(); } catch (err) { console.error('avail', err); return {}; } }

/* ----------------------------- LISTA ----------------------------- */

/** Posti liberi nella serata (tavoli + lista) per la pagina: solo serate da stasera in poi con qualcuno dentro. */
function listAvail_() {
  const pax = nightPax_(), tn = todayNight_(), out = {};
  Object.keys(pax).forEach(d => { if (d >= tn) out[d] = nightFree_(pax, d); });
  return out;
}
function listAvailSafe_() { try { return listAvail_(); } catch (err) { console.error('lista', err); return {}; } }

/** Richiesta per la lista dopo cena dalla pagina. */
function postList_(d) {
  const v = validate_(d, true);
  if (!v.ok) return json_({ ok: false, error: 'invalid', field: v.field });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let id, count, hist;
  try {
    const sh = list_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS_L.length).getValues() : [];
    const now = new Date(), dayAgo = now.getTime() - 864e5, ph = v.phone.replace(/\D/g, ''), tn = todayNight_();
    let recent = 0, seen = 0, noshow = 0;
    for (const r of rows) {
      if (String(r[CL['Telefono'] - 1]).replace(/\D/g, '') !== ph) continue;
      if (ymd_(r[CL['Serata'] - 1]) === v.date && ['Annullata', 'Rifiutata'].indexOf(r[CL['Stato'] - 1]) < 0)
        return json_({ ok: false, error: 'dup', id: r[CL['ID'] - 1] });
      if (r[CL['Ricevuta il'] - 1] instanceof Date && r[CL['Ricevuta il'] - 1].getTime() > dayAgo) recent++;
      const st = r[CL['Stato'] - 1];
      if (st === 'No-show') noshow++;
      else if ((st === 'Entrati' || st === 'In lista') && ymd_(r[CL['Serata'] - 1]) < tn) seen++;
    }
    if (recent >= CFG.MAX_PER_PHONE_PER_DAY) return json_({ ok: false, error: 'limit' });
    hist = seen || noshow ? `già venuto ${seen} ${seen === 1 ? 'volta' : 'volte'} in lista${noshow ? `, ${noshow} no-show` : ''}` : 'prima volta in lista';
    const used = nightPax_(null, rows)[v.date] || 0;                // tetto della serata: tavoli + lista
    if (used + v.people > CFG.NIGHT_MAX) return json_({ ok: false, error: 'full', listFree: Math.max(0, CFG.NIGHT_MAX - used) });
    count = used + v.people;
    const ids = new Set(rows.map(r => r[0]));
    do { id = newId_(v.date, 'L'); } while (ids.has(id));
    const row = new Array(COLS_L.length).fill('');
    row[CL['ID'] - 1] = id;
    row[CL['Ricevuta il'] - 1] = now;
    row[CL['Serata'] - 1] = Utilities.parseDate(v.date, CFG.TZ, 'yyyy-MM-dd');
    row[CL['Persone'] - 1] = v.people;
    row[CL['Nome'] - 1] = safe_(v.name);
    row[CL['Telefono'] - 1] = v.phone;
    row[CL['Email'] - 1] = safe_(v.email);
    row[CL['Note cliente'] - 1] = safe_(v.notes);
    row[CL['Stato'] - 1] = 'Da confermare';
    row[CL['WhatsApp'] - 1] = waFormula_(v, id);
    row[CL['Lingua'] - 1] = v.lang.toUpperCase();
    row[CL['Consenso marketing'] - 1] = v.marketing ? 'Sì' : 'No';
    writeRow_(sh, last + 1, row);
  } finally {
    lock.releaseLock();
  }
  try { notify_(v, id, null, hist, count); } catch (err) { console.error('notify lista', err); }
  if (CFG.ACK_EMAIL && v.email) { try { ack_(v, id); } catch (err) { console.error('ack lista', err); } }
  return json_({ ok: true, id: id });
}

/* --------------------------- VALIDAZIONE -------------------------- */

function validate_(d, list) {
  const s = (x, n) => String(x == null ? '' : x).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n);
  const v = {
    date: s(d.date, 10), time: s(d.time, 5), people: Number(d.people),
    name: s(d.name, 80), phone: normPhone_(d.phone), email: s(d.email, 120).toLowerCase(),
    type: s(d.type, 40), occasion: s(d.occasion, 20), notes: String(d.notes == null ? '' : d.notes).replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, ' ').trim().slice(0, 500),
    lang: d.lang === 'en' ? 'en' : 'it', marketing: d.marketing === true, kind: list ? 'list' : 'table'
  };
  if (d.privacy !== true) return { ok: false, field: 'privacy' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.date)) return { ok: false, field: 'date' };
  const today = todayNight_();
  const diff = daysBetween_(today, v.date);
  if (diff < 0 || diff > CFG.MAX_AHEAD_DAYS) return { ok: false, field: 'date' };
  const wd = new Date(Date.UTC(+v.date.slice(0, 4), +v.date.slice(5, 7) - 1, +v.date.slice(8, 10))).getUTCDay();
  if (CFG.CLOSED_WEEKDAYS.indexOf(wd) >= 0) return { ok: false, field: 'date' };
  if (extNight_(v.date)) return { ok: false, field: 'date' };   // serata esterna (es. Fabulosa)
  if (list) {
    if (v.date === today && nowOrd_() > ord_(CFG.LIST_SAME_DAY_UNTIL)) return { ok: false, field: 'date' };   // lista di stasera chiusa
    v.time = '';
    if (!Number.isInteger(v.people) || v.people < 1 || v.people > CFG.NIGHT_MAX) return { ok: false, field: 'people' };
  } else {
    if (CFG.SLOTS.indexOf(v.time) < 0) return { ok: false, field: 'time' };
    if (v.date === today && ord_(v.time) < nowOrd_() - 15) return { ok: false, field: 'time' };   // orario già passato stasera
    if (!Number.isInteger(v.people) || v.people < 1 || v.people > CFG.MAX_PEOPLE) return { ok: false, field: 'people' };
  }
  if (v.name.length < 2) return { ok: false, field: 'name' };
  if (!v.phone) return { ok: false, field: 'phone' };
  if (CFG.VENUE_PHONE && v.phone.replace(/\D/g, '') === CFG.VENUE_PHONE.replace(/\D/g, '')) return { ok: false, field: 'phone' };   // numero del locale
  if (v.email && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v.email)) return { ok: false, field: 'email' };
  v.ok = true;
  return v;
}

function normPhone_(raw) {
  let p = String(raw == null ? '' : raw).replace(/[\s().\-\/]/g, '');
  if (p.indexOf('00') === 0) p = '+' + p.slice(2);
  if (p[0] !== '+' && /^3\d{8,9}$/.test(p)) p = '+39' + p;
  if (p[0] !== '+' && /^0\d{5,10}$/.test(p)) p = '+39' + p;
  return /^\+\d{8,15}$/.test(p) ? p : '';
}

/** Neutralizza la formula injection: testo che inizia con = + - @ viene salvato come testo. */
function safe_(x) {
  const t = String(x == null ? '' : x);
  return /^[=+\-@\t\r]/.test(t) ? "'" + t : t;
}

/** Serata "corrente" in ora italiana: prima delle 6 del mattino conta ancora la sera prima. */
function todayNight_() {
  const now = new Date();
  const h = Number(Utilities.formatDate(now, CFG.TZ, 'H'));
  const base = h < 6 ? new Date(now.getTime() - 6 * 3600e3) : now;
  return Utilities.formatDate(base, CFG.TZ, 'yyyy-MM-dd');
}
/** Serata di un altro organizzatore? (dal calendario eventi; se il calendario non risponde, no) */
function isExt_(ev, d) { const e = ev && ev[d]; return !!e && (e.n || []).some(n => CFG.NO_BOOKING_EVENTS.some(k => String(n).toLowerCase().indexOf(k) >= 0)); }
function extNight_(d) { try { return isExt_(events_(), d); } catch (e) { return false; } }
function daysBetween_(a, b) {
  const p = s => { const x = s.split('-').map(Number); return Date.UTC(x[0], x[1] - 1, x[2]); };
  return Math.round((p(b) - p(a)) / 864e5);
}
function ymd_(d) { return d instanceof Date ? Utilities.formatDate(d, CFG.TZ, 'yyyy-MM-dd') : String(d); }
/** Chiave d'ordinamento: gli orari dopo mezzanotte vanno in fondo alla serata. */
function ord_(time) { const x = time.split(':').map(Number); return (x[0] < 6 ? x[0] + 24 : x[0]) * 60 + x[1]; }
/** Adesso sulla stessa scala di ord_ (prima delle 6 conta come serata precedente). */
function nowOrd_() {
  const n = new Date(), h = Number(Utilities.formatDate(n, CFG.TZ, 'H')), m = Number(Utilities.formatDate(n, CFG.TZ, 'm'));
  return (h < 6 ? h + 24 : h) * 60 + m;
}
function hhmm_(o) { o = o % 1440; return ('0' + Math.floor(o / 60)).slice(-2) + ':' + ('0' + o % 60).slice(-2); }

function newId_(date, p) {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let r = ''; for (let i = 0; i < 3; i++) r += A[Math.floor(Math.random() * A.length)];
  return (p || 'B') + date.slice(5, 7) + date.slice(8, 10) + '-' + r;   // B = dal sito, M = inserita a mano      // es. B1206-K7Q
}
function fakeId_() { return newId_(Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd')); }

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ----------------------------- WHATSAPP ---------------------------- */

function niceDate_(iso, lang) {
  const x = iso.split('-').map(Number);
  const d = new Date(Date.UTC(x[0], x[1] - 1, x[2], 12));
  const wd = lang === 'en' ? ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    : ['domenica', 'lunedì', 'martedì', 'mercoledì', 'giovedì', 'venerdì', 'sabato'];
  const mo = lang === 'en' ? ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    : ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre'];
  return `${wd[d.getUTCDay()]} ${x[2]} ${mo[x[1] - 1]}`;
}

function waText_(v, id) {
  const first = v.name.split(/\s+/)[0];
  if (v.kind === 'list') return v.lang === 'en'
    ? `Hi ${first}, you are on the list at Bamboo Lounge ✱ ${niceDate_(v.date, 'en')} night, ${v.people} people. Code ${id}. Please show this message at the door. See you there! Via Alfredo Testoni 5/A, Bologna`
    : `Ciao ${first}, sei in lista al Bamboo Lounge ✱ serata di ${niceDate_(v.date, 'it')}, ${v.people} persone. Codice ${id}. Mostra questo messaggio all'ingresso. Ti aspettiamo! Via Alfredo Testoni 5/A, Bologna`;
  const until = hhmm_(ord_(v.time) + CFG.HOLD_MIN);
  return v.lang === 'en'
    ? `Hi ${first}, your table at Bamboo Lounge is confirmed ✱ ${niceDate_(v.date, 'en')} night, arriving at ${v.time}, ${v.people} people, table until ${until}. Booking code ${id}. Please show this message at the door. See you there! Via Alfredo Testoni 5/A, Bologna`
    : `Ciao ${first}, ti confermiamo il tavolo al Bamboo Lounge ✱ serata di ${niceDate_(v.date, 'it')}, arrivo alle ${v.time}, ${v.people} persone, tavolo fino alle ${until}. Codice ${id}. Mostra questo messaggio all'ingresso. Ti aspettiamo! Via Alfredo Testoni 5/A, Bologna`;
}
function waUrl_(v, id) { return 'https://wa.me/' + v.phone.replace('+', '') + '?text=' + encodeURIComponent(waText_(v, id)); }
function waFormula_(v, id) { return '=HYPERLINK("' + waUrl_(v, id).replace(/"/g, '""') + '"' + sep_() + '"Conferma su WhatsApp")'; }

/** Separatore argomenti delle formule: ';' nei locale con la virgola decimale (it_IT), ',' in inglese. */
function sep_() {
  const l = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetLocale() || '';
  return /^(en|ja|zh|ko|th|he|iw)/.test(l) ? ',' : ';';
}

/* ------------------------------ EMAIL ------------------------------ */

function notifyTo_() { return CFG.NOTIFY_TO || Session.getEffectiveUser().getEmail(); }

function notify_(v, id, seats, hist, night) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), isList = v.kind === 'list';
  const subj = isList ? `Nuova richiesta lista · ${niceDate_(v.date, 'it')} · ${v.people} pax · ${v.name}`
    : `Nuova richiesta tavolo · ${niceDate_(v.date, 'it')} · ${v.time} · ${v.people} pax · ${v.name}`;
  const rows = isList
    ? [['Codice', id], ['Serata', niceDate_(v.date, 'it')], ['Persone', v.people], ['Nome', v.name], ['Telefono', v.phone], ['Email', v.email || '—'],
      ['Note', v.notes || '—'], ['Lingua', v.lang.toUpperCase()], ['Marketing', v.marketing ? 'Sì' : 'No']]
    : [['Codice', id], ['Serata', niceDate_(v.date, 'it')], ['Arrivo', v.time], ['Persone', v.people], ['Nome', v.name],
      ['Telefono', v.phone], ['Email', v.email || '—'], ['Tipo tavolo', v.type || '—'], ['Occasione', OCC[v.occasion] || '—'], ['Note', v.notes || '—'],
      ['Lingua', v.lang.toUpperCase()], ['Marketing', v.marketing ? 'Sì' : 'No']];
  if (hist) rows.splice(isList ? 4 : 5, 0, ['Cliente', hist]);
  if (seats) rows.splice(4, 0, ['Coperti', `${seats}/${CFG.CAPACITY} nel picco tra le ${v.time} e le ${hhmm_(ord_(v.time) + CFG.HOLD_MIN)}`]);
  if (night) rows.splice(isList ? 3 : 5, 0, ['Serata', `${night}/${CFG.NIGHT_MAX} persone tra tavoli e lista, con questa richiesta`]);
  try { const ev = events_()[v.date]; if (ev) rows.splice(2, 0, ['Evento', ev.n.join(' / ') + (ev.t ? ' (' + ev.t + ')' : '')]); } catch (err) { /* il calendario è facoltativo */ }
  const html = `<div style="font-family:Arial,sans-serif;font-size:15px">
    <h2 style="color:#0F4C5C;margin:0 0 12px">Nuova richiesta ${isList ? 'lista dopo cena' : 'tavolo'}</h2>
    <table cellpadding="6" style="border-collapse:collapse">${rows.map(r => `<tr><td style="color:#777">${esc_(r[0])}</td><td><b>${esc_(r[1])}</b></td></tr>`).join('')}</table>
    <p><a href="${waUrl_(v, id)}" style="background:#25D366;color:#fff;padding:10px 16px;border-radius:20px;text-decoration:none;font-weight:bold">Conferma su WhatsApp</a></p>
    <p><a href="${ss.getUrl()}">Apri il gestionale</a> e metti lo stato su <b>${isList ? 'In lista' : 'Confermata'}</b> (foglio ${isList ? SH.LIST : SH.BOOK}) dopo aver scritto al cliente.</p></div>`;
  MailApp.sendEmail({ to: notifyTo_(), subject: subj, htmlBody: html, name: 'Bamboo Prenotazioni' });
}

function ack_(v, id) {
  const en = v.lang === 'en';
  if (v.kind === 'list') {
    MailApp.sendEmail({ to: v.email, name: 'Bamboo Lounge',
      subject: en ? `Bamboo Lounge · list request received (${id})` : `Bamboo Lounge · richiesta lista ricevuta (${id})`,
      body: en ? `Hi ${v.name.split(/\s+/)[0]},\n\nwe received your list request for ${niceDate_(v.date, 'en')} night, ${v.people} people.\nThis is not a confirmation yet: we will message you.\n\nCode: ${id}\nBamboo Lounge Bistrot · Via Alfredo Testoni 5/A, Bologna`
        : `Ciao ${v.name.split(/\s+/)[0]},\n\nabbiamo ricevuto la tua richiesta per la lista della serata di ${niceDate_(v.date, 'it')}, ${v.people} persone.\nNon è ancora una conferma: ti scriviamo noi.\n\nCodice: ${id}\nBamboo Lounge Bistrot · Via Alfredo Testoni 5/A, Bologna` });
    return;
  }
  const subj = en ? `Bamboo Lounge · table request received (${id})` : `Bamboo Lounge · richiesta tavolo ricevuta (${id})`;
  const body = en
    ? `Hi ${v.name.split(/\s+/)[0]},\n\nwe received your request for ${niceDate_(v.date, 'en')} night, arriving at ${v.time}, ${v.people} people.\nThis is not a confirmation yet: we will message you on WhatsApp.\n\nCode: ${id}\nBamboo Lounge Bistrot · Via Alfredo Testoni 5/A, Bologna`
    : `Ciao ${v.name.split(/\s+/)[0]},\n\nabbiamo ricevuto la tua richiesta per la serata di ${niceDate_(v.date, 'it')}, arrivo alle ${v.time}, ${v.people} persone.\nNon è ancora una conferma: ti scriviamo su WhatsApp.\n\nCodice: ${id}\nBamboo Lounge Bistrot · Via Alfredo Testoni 5/A, Bologna`;
  MailApp.sendEmail({ to: v.email, subject: subj, body: body, name: 'Bamboo Lounge' });
}

function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }

/* --------------------------- REPORT EXCEL --------------------------- */

/** Trigger giornaliero: manda l'Excel delle prenotazioni da oggi a +REPORT_DAYS. */
function dailyReport() { sendReport_(CFG.REPORT_TO || notifyTo_()); }

/** Dal menu: manda l'Excel a chi lo chiede. */
function reportToMe() {
  const me = Session.getActiveUser().getEmail() || notifyTo_();
  const n = sendReport_(me);
  SpreadsheetApp.getUi().alert(`Excel inviato a ${me} (${n} prenotazioni).`);
}

function sendReport_(to) {
  const sh = book_();
  const last = sh.getLastRow();
  const from = todayNight_();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
  const keep = rows.filter(r => {
    const k = daysBetween_(from, ymd_(r[C['Serata'] - 1]));
    return k >= 0 && k <= CFG.REPORT_DAYS && ['Annullata', 'Rifiutata'].indexOf(r[C['Stato'] - 1]) < 0;
  }).sort((a, b) => (a[C['Serata'] - 1] - b[C['Serata'] - 1]) || (a[C['_ord'] - 1] - b[C['_ord'] - 1]));

  const out = ['Serata', 'Orario', 'Persone', 'Nome', 'Telefono', 'Stato', 'Tavolo', 'Tipo tavolo', 'Occasione', 'Note cliente', 'Note staff', 'ID', 'Email', 'Ricevuta il'];
  const data = [out].concat(keep.map(r => out.map(h => r[C[h] - 1])));
  // lista dopo cena, stessi giorni
  const ls = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST);
  const lrows = ls && ls.getLastRow() > 1 ? ls.getRange(2, 1, ls.getLastRow() - 1, COLS_L.length).getValues() : [];
  const lkeep = lrows.filter(r => {
    const k = daysBetween_(from, ymd_(r[CL['Serata'] - 1]));
    return k >= 0 && k <= CFG.REPORT_DAYS && ['Annullata', 'Rifiutata'].indexOf(r[CL['Stato'] - 1]) < 0;
  }).sort((a, b) => (a[CL['Serata'] - 1] - b[CL['Serata'] - 1]) || String(a[CL['Nome'] - 1]).localeCompare(String(b[CL['Nome'] - 1])));
  const lout = ['Serata', 'Persone', 'Nome', 'Telefono', 'Stato', 'Note cliente', 'Note staff', 'ID', 'Email', 'Ricevuta il'];
  const ldata = [lout].concat(lkeep.map(r => lout.map(h => r[CL[h] - 1])));
  const blob = toXlsx_(data, `Bamboo_Prenotazioni_${from}`, [{ name: 'Lista dopo cena', data: ldata }]);
  const listBy = {};
  lkeep.forEach(r => { const k = ymd_(r[CL['Serata'] - 1]); listBy[k] = (listBy[k] || 0) + (Number(r[CL['Persone'] - 1]) || 0); });

  const byNight = {};
  keep.forEach(r => {
    const k = ymd_(r[C['Serata'] - 1]);
    byNight[k] = byNight[k] || { req: 0, conf: 0, pax: 0, todo: 0 };
    byNight[k].req++;
    if (['Confermata', 'Arrivati'].indexOf(r[C['Stato'] - 1]) >= 0) { byNight[k].conf++; byNight[k].pax += Number(r[C['Persone'] - 1]) || 0; }
    if (r[C['Stato'] - 1] === 'Da confermare') byNight[k].todo++;
  });
  Object.keys(listBy).forEach(k => { byNight[k] = byNight[k] || { req: 0, conf: 0, pax: 0, todo: 0 }; });
  const pax = nightPax_(rows, lrows);
  const lines = Object.keys(byNight).sort().map(k => {
    const x = byNight[k];
    return `<tr><td>${esc_(niceDate_(k, 'it'))}</td><td align="right">${x.req}</td><td align="right">${x.conf}</td><td align="right">${x.pax}</td><td align="right"${x.todo ? ' style="color:#b00;font-weight:bold"' : ''}>${x.todo}</td><td align="right">${listBy[k] || 0}</td><td align="right"${(pax[k] || 0) >= CFG.NIGHT_MAX ? ' style="color:#b00;font-weight:bold"' : ''}>${pax[k] || 0}/${CFG.NIGHT_MAX}</td></tr>`;
  }).join('');
  const html = `<div style="font-family:Arial,sans-serif;font-size:14px">
    <h2 style="color:#0F4C5C">Prenotazioni Bamboo · prossimi ${CFG.REPORT_DAYS} giorni</h2>
    ${lines ? `<table cellpadding="6" style="border-collapse:collapse" border="1"><tr><th>Serata</th><th>Richieste tavolo</th><th>Confermate</th><th>Persone attese</th><th>Da confermare</th><th>Lista</th><th>Serata (tavoli + lista)</th></tr>${lines}</table>` : '<p>Nessuna prenotazione.</p>'}
    <p>In allegato l'Excel. <a href="${SpreadsheetApp.getActiveSpreadsheet().getUrl()}">Apri il gestionale</a></p></div>`;
  MailApp.sendEmail({ to: to, subject: `Bamboo · prenotazioni dal ${niceDate_(from, 'it')} (${keep.length} tavoli, ${lkeep.length} in lista)`, htmlBody: html, attachments: [blob], name: 'Bamboo Prenotazioni' });
  return keep.length;
}

/** Crea un foglio temporaneo, lo esporta in .xlsx e lo cestina. */
function toXlsx_(data, name, extra) {
  const tmp = SpreadsheetApp.create(name);
  try {
    [{ name: 'Prenotazioni', data: data }].concat(extra || []).forEach((x, k) => fillXlsx_(k ? tmp.insertSheet(x.name) : tmp.getSheets()[0].setName(x.name), x.data));
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
    const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    return res.getBlob().setName(name + '.xlsx');
  } finally {
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
  }
}
function fillXlsx_(s, data) {
    const w = data[0].length;
    s.getRange(1, 1, data.length, w).setNumberFormat('@');                      // testo: orari, telefoni e codici restano come sono
    const nCol = data[0].indexOf('Persone');
    if (nCol >= 0) s.getRange(1, nCol + 1, data.length, 1).setNumberFormat('0');  // persone come numero, così in Excel si sommano
    const fmt = (c, h) => c instanceof Date ? Utilities.formatDate(c, CFG.TZ, h === 'Ricevuta il' ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy') : h === 'Persone' ? (Number(c) || 0) : String(c);
    s.getRange(1, 1, data.length, w).setValues(data.map((r, i) => i === 0 ? r : r.map((c, j) => fmt(c, data[0][j]))));
    s.getRange(1, 1, 1, w).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
    s.setFrozenRows(1);
    s.autoResizeColumns(1, w);
}

/* ----------------------------- GESTIONALE ----------------------------- */

function onOpen() {
  // il foglio "Serata" si apre sempre sulla serata di oggi
  try {
    const n = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.NIGHT);
    if (n) n.getRange('B1').setValue(Utilities.parseDate(todayNight_(), CFG.TZ, 'yyyy-MM-dd'));
  } catch (e) { /* solo lettura o foglio mancante: si va avanti */ }
  SpreadsheetApp.getUi().createMenu('Bamboo')
    .addItem('Vai alla serata di oggi', 'goTonight')
    .addItem('Nuova prenotazione o lista (telefono o di persona)', 'showManual')
    .addItem('Check-in con codice', 'checkIn')
    .addSeparator()
    .addItem('Aggiorna dashboard e clienti', 'refreshDashboard')
    .addItem('Mandami l\'Excel dei prossimi giorni', 'reportToMe')
    .addSeparator()
    .addItem('Setup / ripara struttura', 'setup')
    .addToUi();
}

/** Quando lo staff cambia lo stato, segna chi e quando. */
function onEdit(e) {
  const r = e && e.range;
  if (!r || r.getRow() < 2) return;
  const sh = r.getSheet(), name = sh.getName();
  if (name === SH.LIST) {                                          // lista: segna chi e quando
    if (r.getColumn() > CL['Stato'] || r.getLastColumn() < CL['Stato']) return;
    const who = (Session.getActiveUser().getEmail() || '').split('@')[0];
    for (let i = r.getRow(); i <= r.getLastRow(); i++) {
      sh.getRange(i, CL['Aggiornata il']).setValue(new Date());
      if (who && !sh.getRange(i, CL['Gestita da']).getValue()) sh.getRange(i, CL['Gestita da']).setValue(who);
    }
    return;
  }
  if (name !== SH.BOOK) return;
  // orario scritto a mano: aggiorna la chiave _ord, che serve per ordinare e per i coperti per fascia
  if (r.getColumn() <= C['Orario'] && r.getLastColumn() >= C['Orario']) {
    const t = sh.getRange(r.getRow(), C['Orario'], r.getNumRows(), 1).getDisplayValues();
    sh.getRange(r.getRow(), C['_ord'], r.getNumRows(), 1).setValues(t.map(x => {
      const s = String(x[0]).trim().replace('.', ':');
      return [/^\d{1,2}:\d{2}$/.test(s) ? ord_(s) : ''];
    }));
  }
  if (r.getColumn() > C['Stato'] || r.getLastColumn() < C['Stato']) return;
  for (let i = r.getRow(); i <= r.getLastRow(); i++) {
    sh.getRange(i, C['Aggiornata il']).setValue(new Date());
    const who = Session.getActiveUser().getEmail();
    if (who && !sh.getRange(i, C['Gestita da']).getValue()) sh.getRange(i, C['Gestita da']).setValue(who.split('@')[0]);
  }
}

function goTonight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName(SH.NIGHT);
  s.getRange('B1').setValue(Utilities.parseDate(todayNight_(), CFG.TZ, 'yyyy-MM-dd'));
  ss.setActiveSheet(s);
}

/**
 * Scrive una riga nuova nel foglio Prenotazioni.
 * Se qualcuno ha lasciato un filtro attivo, la riga nuova nasce vuota e quindi nascosta, e in una riga
 * nascosta dal filtro il foglio scarta date e formule (restano solo testi e numeri). Per questo il filtro
 * viene tolto per un istante e rimesso identico subito dopo.
 */
function writeRow_(sh, r, row) {
  withoutFilter_(sh, () => sh.getRange(r, 1, 1, row.length).setValues([row]));
}
/** Esegue fn col filtro del foglio tolto (le righe nascoste dal filtro ignorano scritture di date/formule e cancellazioni), poi lo rimette uguale. */
function withoutFilter_(sh, fn) {
  const f = sh.getFilter(), saved = [];
  if (f) {
    const c0 = f.getRange().getColumn(), n = f.getRange().getNumColumns();
    for (let c = c0; c < c0 + n; c++) {
      const cr = f.getColumnFilterCriteria(c);
      if (cr) { saved.push([c, cr.copy().build()]); f.removeColumnFilterCriteria(c); }
    }
  }
  try {
    const out = fn();
    SpreadsheetApp.flush();
    return out;
  } finally {
    saved.forEach(x => { try { f.setColumnFilterCriteria(x[0], x[1]); } catch (e) { console.error('filtro', e); } });
  }
}

function book_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.BOOK);
  if (!s) throw new Error('Foglio "Prenotazioni" mancante: esegui setup()');
  return s;
}
function list_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST);
  if (!s) throw new Error('Foglio "Liste" mancante: esegui setup()');
  return s;
}

/** Crea/ripara fogli, formati, convalide, formattazione condizionale e trigger. Si può rieseguire. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(CFG.TZ);
  ss.setSpreadsheetLocale('it_IT');
  SpreadsheetApp.flush();
  const S = sep_();                 // separatore formule del locale (';' in italiano)
  const F = f => f.replace(/§/g, S);  // nelle formule sotto § = separatore

  // --- Prenotazioni
  let b = ss.getSheetByName(SH.BOOK) || ss.insertSheet(SH.BOOK, 0);
  b.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  b.setFrozenRows(1);
  b.setFrozenColumns(1);
  const N = b.getMaxRows() - 1;
  b.getRange(2, C['Ricevuta il'], N).setNumberFormat('dd/MM/yyyy HH:mm');
  b.getRange(2, C['Serata'], N).setNumberFormat('ddd dd/MM/yyyy');
  b.getRange(2, C['Orario'], N).setNumberFormat('@');
  b.getRange(2, C['Telefono'], N).setNumberFormat('@');
  b.getRange(2, C['Aggiornata il'], N).setNumberFormat('dd/MM HH:mm');
  b.getRange(2, C['Stato'], N).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATI, true).setAllowInvalid(false).build());
  b.hideColumns(C['_ord']);
  const widths = { 'ID': 95, 'Ricevuta il': 120, 'Serata': 120, 'Orario': 60, 'Persone': 65, 'Nome': 170, 'Telefono': 130, 'Email': 180,
    'Tipo tavolo': 110, 'Occasione': 110, 'Note cliente': 220, 'Stato': 120, 'Tavolo': 70, 'Note staff': 200, 'Gestita da': 100, 'Aggiornata il': 100, 'WhatsApp': 150, 'Lingua': 55, 'Consenso marketing': 90 };
  Object.keys(widths).forEach(k => b.setColumnWidth(C[k], widths[k]));
  if (!b.getFilter()) b.getRange(1, 1, b.getMaxRows(), COLS.length - 1).createFilter();

  const area = b.getRange(2, 1, N, COLS.length - 1);
  const rule = (f, bg, fg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setBackground(bg).setFontColor(fg || null).setRanges([area]).build();
  b.setConditionalFormatRules([
    // richiesta ferma da più di 3 ore: stato in arancione, va gestita
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(F('=AND($L2="Da confermare"§NOW()-$B2>3/24)'))
      .setBackground('#FFC98B').setBold(true).setRanges([b.getRange(2, C['Stato'], N, 1)]).build(),
    rule('=$L2="Da confermare"', '#FFF1C2'),
    rule('=$L2="Confermata"', '#D7F0D9'),
    rule('=$L2="Arrivati"', '#D6E8FB'),
    rule('=$L2="In attesa"', '#EDE3F7'),
    rule('=$L2="No-show"', '#F8D0CC'),
    rule(F('=OR($L2="Rifiutata"§$L2="Annullata")'), '#EEEEEE', '#999999')
  ]);

  // --- Liste (lista dopo cena)
  let l = ss.getSheetByName(SH.LIST) || ss.insertSheet(SH.LIST, 1);
  l.getRange(1, 1, 1, COLS_L.length).setValues([COLS_L]).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  l.setFrozenRows(1);
  l.setFrozenColumns(1);
  const NL = l.getMaxRows() - 1;
  l.getRange(2, CL['Ricevuta il'], NL).setNumberFormat('dd/MM/yyyy HH:mm');
  l.getRange(2, CL['Serata'], NL).setNumberFormat('ddd dd/MM/yyyy');
  l.getRange(2, CL['Telefono'], NL).setNumberFormat('@');
  l.getRange(2, CL['Aggiornata il'], NL).setNumberFormat('dd/MM HH:mm');
  l.getRange(2, CL['Stato'], NL).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATI_L, true).setAllowInvalid(false).build());
  const wl = { 'ID': 95, 'Ricevuta il': 120, 'Serata': 120, 'Persone': 65, 'Nome': 170, 'Telefono': 130, 'Email': 180, 'Note cliente': 200,
    'Stato': 120, 'Note staff': 200, 'Gestita da': 100, 'Aggiornata il': 100, 'WhatsApp': 150, 'Lingua': 55, 'Consenso marketing': 90 };
  Object.keys(wl).forEach(k => l.setColumnWidth(CL[k], wl[k]));
  if (!l.getFilter()) l.getRange(1, 1, l.getMaxRows(), COLS_L.length).createFilter();
  const lArea = l.getRange(2, 1, NL, COLS_L.length);
  const lRule = (f, bg, fg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setBackground(bg).setFontColor(fg || null).setRanges([lArea]).build();
  l.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(F('=AND($I2="Da confermare"§NOW()-$B2>3/24)'))
      .setBackground('#FFC98B').setBold(true).setRanges([l.getRange(2, CL['Stato'], NL, 1)]).build(),
    lRule('=$I2="Da confermare"', '#FFF1C2'),
    lRule('=$I2="In lista"', '#D7F0D9'),
    lRule('=$I2="Entrati"', '#D6E8FB'),
    lRule('=$I2="No-show"', '#F8D0CC'),
    lRule(F('=OR($I2="Rifiutata"§$I2="Annullata")'), '#EEEEEE', '#999999')
  ]);

  // --- Serata (vista di lavoro per la sera)
  let n = ss.getSheetByName(SH.NIGHT) || ss.insertSheet(SH.NIGHT, 1);
  n.clear();
  n.getRange('A1').setValue('Serata').setFontWeight('bold');
  n.getRange('B1').setValue(Utilities.parseDate(todayNight_(), CFG.TZ, 'yyyy-MM-dd')).setNumberFormat('dddd dd/MM/yyyy')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build())
    .setBackground(PAL.PICK).setFontWeight('bold');
  n.getRange('D1').setValue('← cambia la data per vedere un\'altra serata').setFontColor('#888888');
  const P = SH.BOOK;
  n.getRange('A2:A5').setValues([['Richieste'], ['Da confermare'], ['Persone confermate'], ['Arrivati']]);
  n.getRange('B2:B5').setFormulas([
    [F(`=COUNTIFS(${P}!C:C§B1§${P}!L:L§"<>Annullata"§${P}!L:L§"<>Rifiutata")`)],
    [F(`=COUNTIFS(${P}!C:C§B1§${P}!L:L§"Da confermare")`)],
    [F(`=SUMIFS(${P}!E:E§${P}!C:C§B1§${P}!L:L§"Confermata")+SUMIFS(${P}!E:E§${P}!C:C§B1§${P}!L:L§"Arrivati")`)],
    [F(`=SUMIFS(${P}!E:E§${P}!C:C§B1§${P}!L:L§"Arrivati")`)]
  ]);
  n.getRange('A2:A5').setFontColor('#666666');
  n.getRange('B2:B5').setFontWeight('bold').setHorizontalAlignment('left');
  const q = F(`=IFERROR(QUERY(${P}!A1:T§"select D,E,F,G,L,M,I,J,K,N,A where C = date '"&TEXT(YEAR(B1)§"0000")&"-"&TEXT(MONTH(B1)§"00")&"-"&TEXT(DAY(B1)§"00")&"' and L <> 'Annullata' and L <> 'Rifiutata' order by T"§1)§"Nessuna prenotazione per questa serata")`);
  n.getRange('A7').setFormula(q);
  n.getRange('A7:K7').setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  n.setFrozenRows(7);
  // coperti per fascia: chi è al tavolo in quel momento (ogni prenotazione tiene il tavolo HOLD_MIN minuti)
  n.getRange('M7:O7').setValues([['Fascia', 'Coperti', 'Liberi']]).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  n.getRange(8, 13, CFG.SLOTS.length, 1).setNumberFormat('@').setValues(CFG.SLOTS.map(x => [x]));
  n.getRange(8, 14, CFG.SLOTS.length, 2).setFormulas(CFG.SLOTS.map((x, i) => {
    const o = ord_(x), base = `${P}!E:E§${P}!C:C§$B$1§${P}!T:T§">${o - CFG.HOLD_MIN}"§${P}!T:T§"<=${o}"`;
    const minus = LIBERANO.map(st => `-SUMIFS(${base}§${P}!L:L§"${st}")`).join('');
    return [F(`=SUMIFS(${base})${minus}`), F(`=MAX(0§${CFG.CAPACITY}-N${8 + i})`)];
  }));
  n.getRange(8, 14, CFG.SLOTS.length, 2).setFontWeight('bold').setHorizontalAlignment('center');
  const fr = n.getRange(8, 15, CFG.SLOTS.length, 1);
  n.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0).setBackground('#F8D0CC').setRanges([fr]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(10).setBackground('#FCEBC5').setRanges([fr]).build()
  ]);
  n.getRange('M' + (9 + CFG.SLOTS.length)).setValue(`Capienza ${CFG.CAPACITY} coperti, tavolo per ${String(CFG.HOLD_MIN / 60).replace('.', ',')} ore`).setFontColor('#888888');
  // lista dopo cena della serata: riepilogo + nomi (colonne Q..W)
  const L = SH.LIST, ld = `${L}!C:C§$B$1`;
  n.getRange('Q1').setValue('Lista dopo cena').setFontWeight('bold').setFontColor(PAL.HEAD);
  n.getRange('Q2:Q5').setValues([['In lista (persone)'], ['Da confermare (persone)'], ['Posti liberi serata'], ['Entrati (persone)']]).setFontColor('#666666');
  const B = SH.BOOK, bd = `${B}!C:C§$B$1`;
  n.getRange('R2:R5').setFormulas([
    [F(`=SUMIFS(${L}!D:D§${ld}§${L}!I:I§"In lista")+SUMIFS(${L}!D:D§${ld}§${L}!I:I§"Entrati")`)],
    [F(`=SUMIFS(${L}!D:D§${ld}§${L}!I:I§"Da confermare")`)],
    [F(`=MAX(0§${CFG.NIGHT_MAX}-(SUMIFS(${L}!D:D§${ld})` + LIBERANO_L.map(st => `-SUMIFS(${L}!D:D§${ld}§${L}!I:I§"${st}")`).join('')
      + `)-(SUMIFS(${B}!E:E§${bd})` + LIBERANO.map(st => `-SUMIFS(${B}!E:E§${bd}§${B}!L:L§"${st}")`).join('') + '))')],
    [F(`=SUMIFS(${L}!D:D§${ld}§${L}!I:I§"Entrati")`)]
  ]).setFontWeight('bold').setHorizontalAlignment('left');
  n.getRange('R4').setNote(`Tetto di ${CFG.NIGHT_MAX} persone per serata, tavoli + lista insieme: a 0 è sold out per entrambi (contano anche le richieste da confermare)`);
  const ql = F(`=IFERROR(QUERY(${L}!A1:O§"select D,E,F,I,H,J,A where C = date '"&TEXT(YEAR(B1)§"0000")&"-"&TEXT(MONTH(B1)§"00")&"-"&TEXT(DAY(B1)§"00")&"' and I <> 'Annullata' and I <> 'Rifiutata' order by E"§1)§"Nessuno in lista per questa serata")`);
  n.getRange('Q7').setFormula(ql);
  n.getRange('Q7:W7').setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  [60, 65, 170, 130, 120, 70, 110, 110, 220, 200, 95, 24, 70, 80, 70, 24, 65, 170, 130, 120, 180, 180, 95].forEach((w, i) => n.setColumnWidth(i + 1, w));

  // pulizia fogli vuoti di default
  const def = ss.getSheetByName('Foglio1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  // --- Trigger
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['dailyReport', 'purgeOld', 'onCalendarEdit', 'refreshDashboard', 'onStatusEdit'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1).atHour(CFG.REPORT_HOUR).inTimezone(CFG.TZ).create();
  ScriptApp.newTrigger('purgeOld').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(5).inTimezone(CFG.TZ).create();
  try { ScriptApp.newTrigger('onCalendarEdit').forSpreadsheet(CFG.EVENTS_ID).onEdit().create(); } catch (e) { console.error('trigger calendario', e); }
  ScriptApp.newTrigger('refreshDashboard').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();   // mail al cliente quando cambia lo stato
  CacheService.getScriptCache().remove('events_v1');

  // --- Dashboard e Clienti
  refreshDashboard();
  const dash = ss.getSheetByName(SH.DASH);
  if (dash) { ss.setActiveSheet(dash); ss.moveActiveSheet(1); }

  try { SpreadsheetApp.getUi().alert('Setup completato. Ora: Distribuisci > Nuova distribuzione > App web (vedi README).'); } catch (e) { /* lanciato dall'editor */ }
}

/** Cancella le prenotazioni più vecchie di RETENTION_DAYS (dalla data della serata). */
function purgeOld() {
  const sh = book_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const from = todayNight_();
  const vals = sh.getRange(2, C['Serata'], last - 1, 1).getValues();
  withoutFilter_(sh, () => {
    for (let i = vals.length - 1; i >= 0; i--) {
      if (vals[i][0] instanceof Date && daysBetween_(ymd_(vals[i][0]), from) > CFG.RETENTION_DAYS) sh.deleteRow(i + 2);
    }
  });
  const ls = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST);
  if (ls && ls.getLastRow() > 1) {
    const lv = ls.getRange(2, CL['Serata'], ls.getLastRow() - 1, 1).getValues();
    withoutFilter_(ls, () => {
      for (let i = lv.length - 1; i >= 0; i--) {
        if (lv[i][0] instanceof Date && daysBetween_(ymd_(lv[i][0]), from) > CFG.RETENTION_DAYS) ls.deleteRow(i + 2);
      }
    });
  }
  // memoria delle mail ai clienti: via le prenotazioni che non esistono più
  const left = sh.getLastRow() > 1 ? new Set(sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]))) : new Set();
  if (ls && ls.getLastRow() > 1) ls.getRange(2, 1, ls.getLastRow() - 1, 1).getValues().forEach(r => left.add(String(r[0])));
  const props = PropertiesService.getScriptProperties();
  props.getKeys().filter(k => k.indexOf('mail:') === 0 && !left.has(k.slice(5))).forEach(k => props.deleteProperty(k));
}

/** Prova dall'editor: inserisce una prenotazione finta per domani (poi cancellala). */
function testInsert() {
  const d = Utilities.formatDate(new Date(Date.now() + 864e5), CFG.TZ, 'yyyy-MM-dd');
  const res = doPost({ postData: { contents: JSON.stringify({ date: d, time: '22:30', people: 4, name: 'Test Prova', phone: '+393330000000', privacy: true, lang: 'it', ms: 9999 }) } });
  console.log(res.getContent());
}

/* ------------------------- CALENDARIO EVENTI ------------------------- */

/** Eventi per serata letti dal foglio "Calendario EVENTI" (cache 5 minuti, svuotata a ogni modifica del calendario). Formato: { 'yyyy-MM-dd': { n: [format...], t: 'nota' } } */
function events_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('events_v1');
  if (hit) return JSON.parse(hit);
  let out = {};
  try {
    const vals = SpreadsheetApp.openById(CFG.EVENTS_ID).getSheets()[0].getDataRange().getDisplayValues();
    out = parseEvents_(vals, new Date());
  } catch (err) { console.error('events', err); }
  cache.put('events_v1', JSON.stringify(out), 300);
  return out;
}

/**
 * Il calendario è un foglio "a blocchi": riga "MESE: DICEMBRE", righe intestazione con "GIOVEDÌ 3",
 * sotto righe con "FORMAT:" seguito dal nome. Il format appartiene all'intestazione più vicina
 * a sinistra (colonna <= colonna di "FORMAT:") dell'ultima riga intestazione sopra.
 */
/** Trigger su modifica del calendario: il sito vede subito la nuova versione. */
function onCalendarEdit() { CacheService.getScriptCache().remove('events_v1'); }

function parseEvents_(rows, now) {
  const MESI = { GENNAIO: 1, FEBBRAIO: 2, MARZO: 3, APRILE: 4, MAGGIO: 5, GIUGNO: 6, LUGLIO: 7, AGOSTO: 8, SETTEMBRE: 9, OTTOBRE: 10, NOVEMBRE: 11, DICEMBRE: 12 };
  const DAY = /^(LUNED[IÌ]|MARTED[IÌ]|MERCOLED[IÌ]|GIOVED[IÌ]|VENERD[IÌ]|SABATO|DOMENICA)\s+(\d{1,2})\s*(?:\((.+)\))?/i;
  const LABEL = /^(FORMAT|CENA|DJ SET|GIORNI|MESE):?$/i;
  const out = {};
  let month = 0, heads = [], pending = [];
  const nowY = now.getFullYear(), nowT = now.getTime();
  const iso = (m, d) => {
    let y = nowY;
    const t = Date.UTC(y, m - 1, d);
    if (t < nowT - 120 * 864e5) y++;
    else if (t > nowT + 240 * 864e5) y--;
    return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
  };
  const add = (h, name) => {
    if (!month) return;
    const k = iso(month, h.day);
    const e = out[k] = out[k] || { n: [], t: '' };
    if (h.note) e.t = h.note.charAt(0).toUpperCase() + h.note.slice(1).toLowerCase();
    if (name && e.n.indexOf(name) < 0) e.n.push(name);
  };
  // le note "(NATALE)" si assegnano alla prima riga utile dopo l'intestazione: così vale anche il mese
  // scritto sotto l'intestazione (in gennaio la riga "MESE:" sta sotto "VENERDÌ 1 / SABATO 2 / DOMENICA 3")
  const flush = () => { pending.forEach(h => add(h, '')); pending = []; };
  rows.forEach(row => {
    const c = row.map(x => String(x == null ? '' : x).replace(/\s+/g, ' ').trim());
    const hs = [];
    c.forEach((x, i) => { const m = x.match(DAY); if (m) hs.push({ col: i, day: +m[2], note: (m[3] || '').trim() }); });
    if (hs.length) { flush(); heads = hs; pending = hs.filter(h => h.note); return; }
    const mi = c.findIndex(x => /^MESE:?$/i.test(x));
    if (mi >= 0) month = MESI[(c[mi + 1] || '').toUpperCase()] || month;   // niente return: nella stessa riga possono esserci dei FORMAT
    if (c.some(x => x)) flush();
    c.forEach((x, i) => {
      const name = c[i + 1];
      if (/^FORMAT:?$/i.test(x) && name && !LABEL.test(name) && !/^[\W_]+$/.test(name)) {
        const h = heads.filter(h => h.col <= i).pop();
        if (h) add(h, name);
      }
    });
  });
  flush();
  const from = Utilities.formatDate(new Date(nowT - 864e5), CFG.TZ, 'yyyy-MM-dd');
  Object.keys(out).forEach(k => { if (k < from || (!out[k].n.length && !out[k].t)) delete out[k]; });
  return out;
}

/* ============================ GESTIONALE ============================
 * Dashboard, Clienti, prenotazione a mano, check-in.
 * La dashboard ha due parti: i riquadri in alto sono formule (sempre in tempo reale),
 * tabelle e grafici li scrive refreshDashboard() (trigger ogni 30 minuti + menu Bamboo).
 */

const VIZ = { BAR: '#00809A', REF: '#9A9A9A', GRID: '#E7E7E7', TXT: '#666666', INK: '#191919', TILE: '#EEF5F6', WARN: '#B3261E' };
const RENAME = { 'sofa events': 'Sofa' };          // come sulla pagina
const GIORNI = ['dom', 'lun', 'mar', 'mer', 'gio', 'ven', 'sab'];
const GIORNI_L = ['Domenica', 'Lunedì', 'Martedì', 'Mercoledì', 'Giovedì', 'Venerdì', 'Sabato'];
const NOEVENT = 'Bamboo Lounge';

function fx_(f) { return f.replace(/§/g, sep_()); }
function col_(name) { return String.fromCharCode(64 + C[name]); }
function addDays_(iso, n) { const x = iso.split('-').map(Number); return Utilities.formatDate(new Date(Date.UTC(x[0], x[1] - 1, x[2] + n, 12)), 'UTC', 'yyyy-MM-dd'); }
function wday_(iso) { const x = iso.split('-').map(Number); return new Date(Date.UTC(x[0], x[1] - 1, x[2], 12)).getUTCDay(); }
function short_(iso) { return GIORNI[wday_(iso)] + ' ' + iso.slice(8, 10) + '/' + iso.slice(5, 7); }
function tidy_(s) {
  s = String(s || '').trim();
  const r = RENAME[s.toLowerCase()];
  if (r) return r;
  return /[a-zà-ù]/.test(s) ? s : s.toLowerCase().replace(/(^|[\s(\-\/])([a-zà-ù])/g, (m, a, b) => a + b.toUpperCase());
}
function evName_(ev, iso) {
  const e = ev && ev[iso];
  if (!e) return NOEVENT;
  return (e.n || []).map(tidy_).filter(Boolean).join(' / ') || e.t || NOEVENT;
}
const occupies_ = b => LIBERANO.indexOf(b.status) < 0;
const r1_ = x => Math.round(x * 10) / 10;
const pct_ = (a, b) => b ? Math.round(a / b * 100) + '%' : 'n/d';

/** Tutte le prenotazioni come oggetti. */
function readBook_() {
  const sh = book_(), last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, COLS.length).getValues();
  const times = sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues();
  return vals.map((r, i) => {
    const g = k => r[C[k] - 1];
    const t = String((times[i] && times[i][0]) || '').trim().replace('.', ':');
    const ok = /^\d{1,2}:\d{2}$/.test(t);
    const recv = g('Ricevuta il');
    return {
      id: String(g('ID')).trim(), date: ymd_(g('Serata')), time: ok ? t : '', ord: ok ? ord_(t) : null,
      people: Number(g('Persone')) || 0, name: String(g('Nome')).trim(), phoneRaw: String(g('Telefono')).trim(),
      phone: String(g('Telefono')).replace(/\D/g, ''), email: String(g('Email')).trim().toLowerCase(),
      occ: String(g('Occasione')).trim(), status: String(g('Stato')).trim(), lang: String(g('Lingua')).trim().toUpperCase(),
      mkt: String(g('Consenso marketing')).trim() === 'Sì', recv: recv instanceof Date ? ymd_(recv) : ''
    };
  }).filter(b => /^\d{4}-\d{2}-\d{2}$/.test(b.date));
}

/** Tutta la lista dopo cena come oggetti (stessa forma di readBook_, senza orario). */
function readList_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS_L.length).getValues().map(r => {
    const g = k => r[CL[k] - 1], recv = g('Ricevuta il');
    return {
      id: String(g('ID')).trim(), date: ymd_(g('Serata')), time: '', ord: null, people: Number(g('Persone')) || 0,
      name: String(g('Nome')).trim(), phoneRaw: String(g('Telefono')).trim(), phone: String(g('Telefono')).replace(/\D/g, ''),
      email: String(g('Email')).trim().toLowerCase(), occ: '', status: String(g('Stato')).trim(), lang: String(g('Lingua')).trim().toUpperCase(),
      mkt: String(g('Consenso marketing')).trim() === 'Sì', recv: recv instanceof Date ? ymd_(recv) : '', list: true
    };
  }).filter(b => /^\d{4}-\d{2}-\d{2}$/.test(b.date));
}
const listOcc_ = b => LIBERANO_L.indexOf(b.status) < 0;

/** Massimo di coperti nello stesso momento: list = [[ord, persone], ...]. */
function peak_(list) {
  let best = { peak: 0, at: '' };
  list.forEach(x => {
    let occ = 0;
    list.forEach(y => { if (y[0] <= x[0] && x[0] < y[0] + CFG.HOLD_MIN) occ += y[1]; });
    if (occ > best.peak) best = { peak: occ, at: hhmm_(x[0]) };
  });
  return best;
}

/** Calcola tutte le tabelle della dashboard. tn = serata di oggi, ev = eventi del calendario. */
function dashData_(books, tn, ev, lists) {
  books = books.filter(b => !isExt_(ev, b.date));                  // le serate di altri organizzatori non le gestiamo
  lists = (lists || []).filter(b => !isExt_(ev, b.date));
  const listBy = {};
  lists.filter(listOcc_).forEach(b => { listBy[b.date] = (listBy[b.date] || 0) + b.people; });
  const byDate = {};
  books.forEach(b => { (byDate[b.date] = byDate[b.date] || []).push(b); });
  const occOf = d => (byDate[d] || []).filter(occupies_);
  const peakOf = d => peak_(occOf(d).filter(b => b.ord != null).map(b => [b.ord, b.people]));
  const sum = arr => arr.reduce((s, b) => s + b.people, 0);
  const open = d => CFG.CLOSED_WEEKDAYS.indexOf(wday_(d)) < 0 && !isExt_(ev, d);

  // 1. prossime 14 serate aperte
  const next = [];
  for (let i = 0; next.length < 14 && i < 40; i++) {
    const d = addDays_(tn, i);
    if (!open(d)) continue;
    const bs = occOf(d), p = peakOf(d).peak;
    next.push([short_(d), evName_(ev, d), bs.length, sum(bs),
      sum(bs.filter(b => b.status === 'Confermata' || b.status === 'Arrivati')), sum(bs.filter(b => b.status === 'Da confermare')),
      p, CFG.CAPACITY - p, listBy[d] || 0, CFG.NIGHT_MAX - sum(bs) - (listBy[d] || 0)]);
  }

  // periodo per lo storico: ultimi 90 giorni, ma non prima della prima prenotazione
  const first = books.reduce((m, b) => (b.date < m ? b.date : m), tn);
  const back = addDays_(tn, -90);
  const from = first > back ? first : back;
  const nights = [];
  for (let d = from; d <= tn; d = addDays_(d, 1)) if (open(d)) nights.push(d);
  const inWin = books.filter(b => b.date >= from && b.date <= tn);
  const occWin = inWin.filter(occupies_);

  // 2. persone per settimana (12 settimane, fino a quella in corso)
  const mon0 = addDays_(tn, -((wday_(tn) + 6) % 7));
  const weeks = [];
  for (let k = 11; k >= 0; k--) {
    const s = addDays_(mon0, -7 * k), e = addDays_(s, 6);
    const bs = books.filter(b => occupies_(b) && b.date >= s && b.date <= e);
    weeks.push([s.slice(8, 10) + '/' + s.slice(5, 7), bs.length, sum(bs)]);
  }

  // 3. giorni della settimana (solo giorni di apertura)
  const order = [3, 4, 5, 6, 0, 1, 2].filter(w => CFG.CLOSED_WEEKDAYS.indexOf(w) < 0);
  const wdays = order.map(w => {
    const ns = nights.filter(d => wday_(d) === w);
    const bs = occWin.filter(b => wday_(b.date) === w);
    const pk = ns.reduce((s, d) => s + peakOf(d).peak, 0);
    return [GIORNI_L[w], ns.length, ns.length ? r1_(sum(bs) / ns.length) : 0, ns.length ? r1_(pk / ns.length) : 0, bs.length ? r1_(sum(bs) / bs.length) : 0];
  });

  // 4. orari di arrivo
  const slots = CFG.SLOTS.map(t => { const bs = occWin.filter(b => b.time === t); return [t, bs.length, sum(bs)]; });

  // 5. eventi: anche le serate con zero prenotazioni contano
  const evs = {};
  nights.forEach(d => {
    const n = evName_(ev, d), bs = occOf(d), x = evs[n] = evs[n] || { nights: 0, req: 0, ppl: 0, pk: 0 };
    x.nights++; x.req += bs.length; x.ppl += sum(bs); x.pk = Math.max(x.pk, peakOf(d).peak);
  });
  const events = Object.keys(evs).map(n => [n === NOEVENT ? NOEVENT + ' (senza evento)' : n, evs[n].nights, evs[n].req, evs[n].ppl, r1_(evs[n].ppl / evs[n].nights), evs[n].pk])
    .sort((a, b) => b[4] - a[4] || b[3] - a[3]).slice(0, 10);

  // 6. qualità e clienti
  const cnt = s => inWin.filter(b => b.status === s).length;
  const conf = cnt('Confermata') + cnt('Arrivati') + cnt('No-show'), rif = cnt('Rifiutata'), arr = cnt('Arrivati'), ns = cnt('No-show');
  const lead = inWin.filter(b => b.recv).map(b => daysBetween_(b.recv, b.date)).filter(x => x >= 0);
  const occCount = {};
  inWin.forEach(b => { if (b.occ) occCount[b.occ] = (occCount[b.occ] || 0) + 1; });
  const phones = {};
  books.filter(b => b.phone && ['Annullata', 'Rifiutata'].indexOf(b.status) < 0).forEach(b => { (phones[b.phone] = phones[b.phone] || new Set()).add(b.date); });
  const mails = new Set(books.filter(b => b.mkt && b.email).map(b => b.email));
  const quality = [
    ['Periodo', from === tn ? 'stasera' : `dal ${short_(from)} a stasera (${nights.length} serate aperte)`],
    ['Richieste ricevute', String(inWin.length)],
    ['Richieste per la lista dopo cena', (() => { const lw = lists.filter(b => b.date >= from && b.date <= tn); return `${lw.length} (${lw.filter(listOcc_).reduce((s, b) => s + b.people, 0)} persone)`; })()],
    ['Tasso di conferma', `${pct_(conf, conf + rif)} (${conf} confermate, ${rif} rifiutate)`],
    ['Annullate', String(cnt('Annullata'))],
    ['Tavoli in attesa', String(cnt('In attesa'))],
    ['Ancora da confermare', String(cnt('Da confermare'))],
    ['No-show', arr + ns ? `${pct_(ns, arr + ns)} (${ns} su ${arr + ns} tavoli segnati Arrivati o No-show)` : 'n/d: segnate Arrivati e No-show per misurarlo'],
    ['Persone per tavolo (media)', occWin.length ? String(r1_(sum(occWin) / occWin.length)) : 'n/d'],
    ['Gruppi da 20 persone in su', String(occWin.filter(b => b.people >= 20).length)],
    ['Anticipo medio', lead.length ? `${r1_(lead.reduce((s, x) => s + x, 0) / lead.length)} giorni (${pct_(lead.filter(x => x === 0).length, lead.length)} per la sera stessa)` : 'n/d'],
    ['Inserite a mano (telefono, di persona)', String(inWin.filter(b => /^M\d{4}-/.test(b.id)).length)],
    ['Richieste in inglese', pct_(inWin.filter(b => b.lang === 'EN').length, inWin.length)],
    ['Occasioni', Object.keys(occCount).sort((a, b) => occCount[b] - occCount[a]).map(k => `${k} ${occCount[k]}`).join(', ') || 'nessuna'],
    ['Clienti diversi (da sempre)', String(Object.keys(phones).length)],
    ['Clienti tornati (2 serate o più)', String(Object.keys(phones).filter(p => phones[p].size >= 2).length)],
    ['Email per la newsletter (con consenso)', String(mails.size)]
  ];
  return { next, weeks, wdays, slots, events, quality, from };
}

/** Un cliente per numero di telefono (o per nome, se manca). */
function clientsData_(books) {
  const by = {};
  books.slice().sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0)).forEach(b => {
    const k = b.phone || 'nome:' + b.name.toLowerCase();
    if (!b.phone && !b.name) return;
    const x = by[k] = by[k] || { name: '', phone: '', email: '', dates: new Set(), ppl: 0, arr: 0, ns: 0, ko: 0, first: b.date, last: b.date, mkt: '', lang: '' };
    x.name = b.name || x.name; x.phone = b.phoneRaw || x.phone; x.email = b.email || x.email; x.lang = b.lang || x.lang;
    if (b.email) x.mkt = b.mkt ? 'Sì' : 'No';
    if (['Annullata', 'Rifiutata'].indexOf(b.status) >= 0) { x.ko++; return; }
    x.dates.add(b.date); x.ppl += b.people; x.last = b.date;
    if (x.dates.size === 1) x.first = b.date;
    if (b.status === 'Arrivati') x.arr++;
    if (b.status === 'No-show') x.ns++;
  });
  const d = iso => Utilities.parseDate(iso, CFG.TZ, 'yyyy-MM-dd');
  return Object.keys(by).map(k => by[k])
    .sort((a, b) => b.dates.size - a.dates.size || (a.last < b.last ? 1 : -1))
    .map(x => [safe_(x.name), x.phone, safe_(x.email), x.dates.size, x.ppl, x.arr, x.ns, x.ko, x.dates.size ? d(x.first) : '', x.dates.size ? d(x.last) : '', x.mkt || '—', x.lang]);
}

/** Ricalcola dashboard e clienti. Trigger ogni 30 minuti + menu Bamboo. */
function refreshDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const books = readBook_();
  let ev = {};
  try { ev = events_(); } catch (e) { console.error('eventi', e); }
  let lists = [];
  try { lists = readList_(); } catch (e) { console.error('lista', e); }
  drawDashboard_(ss, dashData_(books, todayNight_(), ev, lists));
  const asBook = { 'In lista': 'Confermata', 'Entrati': 'Arrivati' };     // per Clienti la lista conta come una serata
  drawClients_(ss, clientsData_(books.concat(lists.map(b => Object.assign({}, b, { status: asBook[b.status] || b.status })))));
  try { ss.toast('Dashboard e clienti aggiornati', 'Bamboo', 4); } catch (e) { /* trigger: niente interfaccia */ }
}

function drawDashboard_(ss, D) {
  let sh = ss.getSheetByName(SH.DASH);
  if (!sh) sh = ss.insertSheet(SH.DASH, 0);
  sh.getCharts().forEach(c => sh.removeChart(c));
  if (sh.getMaxRows() < 140) sh.insertRowsAfter(sh.getMaxRows(), 140 - sh.getMaxRows());
  if (sh.getMaxColumns() < 26) sh.insertColumnsAfter(sh.getMaxColumns(), 26 - sh.getMaxColumns());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  sh.setConditionalFormatRules([]);
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 18);
  for (let c = 2; c <= 13; c++) sh.setColumnWidth(c, 112);
  sh.setColumnWidth(3, 150);                                           // colonna dei nomi (serata, evento)
  sh.getRange(1, 1, sh.getMaxRows(), 23).setFontFamily('Arial').setFontSize(10).setFontColor(VIZ.INK).setVerticalAlignment('middle');

  sh.getRange('B1').setValue('Bamboo · Dashboard prenotazioni').setFontSize(18).setFontWeight('bold').setFontColor(PAL.HEAD);
  sh.setRowHeight(1, 36);
  sh.getRange('B2').setValue(`Riquadri in tempo reale. Tabelle e grafici aggiornati ${Utilities.formatDate(new Date(), CFG.TZ, "dd/MM 'alle' HH:mm")} (ogni 30 minuti, o da Bamboo > Aggiorna dashboard).`)
    .setFontSize(9).setFontColor(VIZ.TXT);
  tiles_(sh);

  let r = 9;
  const capCol = 26;                                                   // colonna nascosta con la capienza, per la linea del grafico
  r = block_(sh, r, 'Prossime serate',
    `Tavoli: contano da confermare, confermate e arrivati. Picco = massimo di coperti nello stesso momento (capienza ${CFG.CAPACITY}, tavolo ${CFG.HOLD_MIN} minuti). Lista dopo cena: persone in lista o da confermare. Liberi serata = ${CFG.NIGHT_MAX} meno tavoli e lista insieme: a 0 è sold out.`,
    ['Serata', 'Evento', 'Richieste', 'Persone', 'Confermate', 'Da confermare', 'Picco coperti', 'Liberi al picco', 'Lista', 'Liberi serata'], D.next, (top, n, pos) => {
      sh.getRange(top, capCol, n + 1, 1).setValues([['Capienza']].concat(D.next.map(() => [CFG.CAPACITY])));
      chart_(sh, 'combo', [sh.getRange(top, 2, n + 1, 1), sh.getRange(top, 8, n + 1, 1), sh.getRange(top, capCol, n + 1, 1)], pos,
        'Coperti al picco per serata, capienza ' + CFG.CAPACITY,
        { colors: [VIZ.BAR, VIZ.REF], legend: true, seriesType: 'bars', series: { 1: { type: 'line', lineWidth: 2, lineDashStyle: [6, 4], pointSize: 0 } } });
      const pk = sh.getRange(top + 1, 8, n, 1), fr = sh.getRange(top + 1, 9, n, 1), lf = sh.getRange(top + 1, 11, n, 1);
      sh.setConditionalFormatRules(sh.getConditionalFormatRules().concat([
        SpreadsheetApp.newConditionalFormatRule().whenNumberLessThanOrEqualTo(0).setFontColor(VIZ.WARN).setBold(true).setBackground('#F8D0CC').setRanges([lf]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(20).setBackground('#FCEBC5').setRanges([lf]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(CFG.CAPACITY).setFontColor(VIZ.WARN).setBold(true).setRanges([pk]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor(VIZ.WARN).setBold(true).setRanges([fr]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(10).setBackground('#FCEBC5').setRanges([fr]).build()
      ]));
    }, true);
  r = block_(sh, r, 'Persone per settimana', 'Ultime 12 settimane per data della serata, settimana in corso compresa. La settimana è indicata dal suo lunedì.',
    ['Settimana', 'Richieste', 'Persone'], D.weeks, (top, n, pos) =>
      chart_(sh, 'column', [sh.getRange(top, 2, n + 1, 1), sh.getRange(top, 4, n + 1, 1)], pos, 'Persone per settimana', {}));
  r = block_(sh, r, 'Giorni della settimana', 'Media per serata aperta nel periodo dello storico (vedi sotto), comprese le serate senza prenotazioni.',
    ['Giorno', 'Serate', 'Persone medie', 'Picco medio', 'Persone per tavolo'], D.wdays, (top, n, pos) =>
      chart_(sh, 'bar', [sh.getRange(top, 2, n + 1, 1), sh.getRange(top, 4, n + 1, 1)], pos, 'Persone medie per serata', {}));
  r = block_(sh, r, 'Orari di arrivo', 'Quando arrivano i tavoli, nel periodo dello storico.',
    ['Orario', 'Richieste', 'Persone'], D.slots, (top, n, pos) =>
      chart_(sh, 'column', [sh.getRange(top, 2, n + 1, 1), sh.getRange(top, 4, n + 1, 1)], pos, 'Persone per orario di arrivo', {}));
  r = block_(sh, r, 'Eventi', 'Le 10 serate a tema che portano più persone in media. Nome dal calendario eventi.',
    ['Evento', 'Serate', 'Richieste', 'Persone', 'Media per serata', 'Picco massimo'], D.events, (top, n, pos) =>
      chart_(sh, 'bar', [sh.getRange(top, 2, n + 1, 1), sh.getRange(top, 6, n + 1, 1)], pos, 'Persone medie per serata, per evento', {}));

  // qualità: elenco voce / valore
  sh.getRange(r, 2).setValue('Qualità e clienti').setFontSize(13).setFontWeight('bold').setFontColor(PAL.HEAD);
  const q = D.quality;
  sh.getRange(r + 1, 2, q.length, 1).setValues(q.map(x => [x[0]])).setFontColor(VIZ.TXT);
  q.forEach((x, i) => sh.getRange(r + 1 + i, 4, 1, 6).merge());
  sh.getRange(r + 1, 4, q.length, 1).setValues(q.map(x => [x[1]])).setFontWeight('bold').setHorizontalAlignment('left');
  sh.getRange(r + 1, 2, q.length, 8).setBorder(null, null, true, null, null, true, VIZ.GRID, SpreadsheetApp.BorderStyle.SOLID);

  sh.hideColumns(24, 3);                                               // X:Z aiuti per formule e grafici
  sh.setFrozenRows(0);
  if (!sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length)
    sh.protect().setWarningOnly(true).setDescription('Generato in automatico: le modifiche si perdono al prossimo aggiornamento');
}

/** Riquadri in alto: formule, quindi sempre aggiornati. Aiuti nascosti in X:Y. */
function tiles_(sh) {
  const P = SH.BOOK, E = `${P}!${col_('Persone')}:${col_('Persone')}`, D = `${P}!${col_('Serata')}:${col_('Serata')}`;
  const S = `${P}!${col_('Stato')}:${col_('Stato')}`, R = `${P}!${col_('Ricevuta il')}:${col_('Ricevuta il')}`, O = `${P}!${col_('_ord')}:${col_('_ord')}`;
  const H = `${P}!${col_('Email')}2:${col_('Email')}`, M = `${P}!${col_('Consenso marketing')}2:${col_('Consenso marketing')}`;
  const tn = '$Y$1', LS = SH.LIST;
  const listF = `(SUMIFS(${LS}!D:D§${LS}!C:C§${tn})` + LIBERANO_L.map(s => `-SUMIFS(${LS}!D:D§${LS}!C:C§${tn}§${LS}!I:I§"${s}")`).join('') + ')';
  const occF = x => `(SUMIFS(${E}${x})` + LIBERANO.map(s => `-SUMIFS(${E}${x}§${S}§"${s}")`).join('') + ')';
  const cntF = x => `(COUNTIFS(${x.slice(1)})` + LIBERANO.map(s => `-COUNTIFS(${x.slice(1)}§${S}§"${s}")`).join('') + ')';
  sh.getRange('X1').setValue('serata di oggi');
  sh.getRange('Y1').setFormula(fx_('=IF(HOUR(NOW())<6§TODAY()-1§TODAY())'));
  sh.getRange(3, 24, CFG.SLOTS.length, 1).setNumberFormat('@').setValues(CFG.SLOTS.map(t => [t]));
  sh.getRange(3, 25, CFG.SLOTS.length, 1).setFormulas(CFG.SLOTS.map(t => {
    const o = ord_(t);
    return [fx_('=' + occF(`§${D}§${tn}§${O}§">${o - CFG.HOLD_MIN}"§${O}§"<=${o}"`))];
  }));
  const wk = `§${D}§">="&${tn}§${D}§"<="&(${tn}+6)`;
  const T = [
    ['Stasera, persone', '=' + occF(`§${D}§${tn}`), `="di cui "&SUMIFS(${E}§${D}§${tn}§${S}§"Da confermare")&" da confermare"`],
    ['Picco coperti stasera', '=MAX($Y$3:$Y$14)', `=IF(MAX($Y$3:$Y$14)=0§"nessun tavolo prenotato"§"su ${CFG.CAPACITY}, alle "&INDEX($X$3:$X$14§MATCH(MAX($Y$3:$Y$14)§$Y$3:$Y$14§0)))`],
    ['Da confermare', `=COUNTIFS(${S}§"Da confermare"§${D}§">="&${tn})`, `=SUMIFS(${E}§${S}§"Da confermare"§${D}§">="&${tn})&" persone in attesa di risposta"`],
    ['Prossimi 7 giorni, persone', '=' + occF(wk), '=' + cntF(wk) + '&" richieste"'],
    ['Serata stasera, tavoli + lista', '=' + occF(`§${D}§${tn}`) + '+' + listF, `="su ${CFG.NIGHT_MAX}, in lista "&${listF}`],
    ['Email per la newsletter', `=IFERROR(COUNTUNIQUE(FILTER(${H}§${M}="Sì"§${H}<>""))§0)`, '="clienti con consenso marketing"']
  ];
  T.forEach((t, i) => {
    const c = 2 + i * 2, box = sh.getRange(4, c, 3, 2);
    [4, 5, 6].forEach(row => sh.getRange(row, c, 1, 2).merge());
    box.setBackground(VIZ.TILE).setHorizontalAlignment('left')
      .setBorder(true, true, true, true, false, false, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
    sh.getRange(4, c).setValue(t[0]).setFontSize(9).setFontColor(VIZ.TXT);
    sh.getRange(5, c).setFormula(fx_(t[1])).setFontSize(24).setFontWeight('bold').setFontColor(PAL.HEAD).setNumberFormat('0');
    sh.getRange(6, c).setFormula(fx_(t[2])).setFontSize(9).setFontColor(VIZ.TXT);
  });
  sh.setRowHeight(4, 22); sh.setRowHeight(5, 40); sh.setRowHeight(6, 22);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(CFG.CAPACITY).setFontColor(VIZ.WARN).setRanges([sh.getRange(5, 4)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(CFG.NIGHT_MAX).setFontColor(VIZ.WARN).setRanges([sh.getRange(5, 10)]).build()
  ]);
}

/** Titolo + nota + tabella (a sinistra) + grafico (a destra). Ritorna la prima riga libera dopo il blocco. */
function block_(sh, r, title, note, head, rows, drawChart, below) {
  sh.getRange(r, 2).setValue(title).setFontSize(13).setFontWeight('bold').setFontColor(PAL.HEAD);
  sh.getRange(r + 1, 2).setValue(note).setFontSize(9).setFontColor(VIZ.TXT);
  const top = r + 2, w = head.length;
  sh.getRange(top, 2, 1, w).setValues([head]).setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT).setFontWeight('bold').setWrap(true);
  sh.setRowHeight(top, 30);
  if (rows.length) {
    sh.getRange(top + 1, 2, rows.length, 1).setNumberFormat('@');      // etichette come testo: '30/11' e '19:00' non diventano date
    sh.getRange(top + 1, 2, rows.length, w).setValues(rows.map(x => x.map(v => (typeof v === 'string' ? safe_(v) : v))));
    for (let j = 1; j < w; j++) {                                        // decimali solo dove servono (medie)
      const vals = rows.map(x => x[j]);
      if (vals.every(v => typeof v === 'number')) sh.getRange(top + 1, 2 + j, rows.length, 1).setNumberFormat(vals.some(v => !Number.isInteger(v)) ? '0.0' : '0');
    }
    sh.getRange(top + 1, 2, rows.length, w).setBorder(null, null, true, null, null, true, VIZ.GRID, SpreadsheetApp.BorderStyle.SOLID);
    if (w > 1) sh.getRange(top, 3, rows.length + 1, w - 1).setHorizontalAlignment('center');
    if (head[1] === 'Evento') sh.getRange(top, 3, rows.length + 1, 1).setHorizontalAlignment('left');
    drawChart(top, rows.length, below ? { row: top + rows.length + 2, col: 2, width: 940 } : { row: top, col: 2 + w + 1, width: 560 });
  } else {
    sh.getRange(top + 1, 2).setValue('Ancora nessun dato.').setFontColor(VIZ.TXT);
  }
  return below && rows.length ? top + rows.length + 1 + 17 : top + Math.max(rows.length + 1, 15) + 2;
}

function chart_(sh, kind, ranges, pos, title, opt) {
  let b = sh.newChart();
  b = kind === 'bar' ? b.asBarChart() : kind === 'combo' ? b.asComboChart() : b.asColumnChart();
  ranges.forEach(rg => { b = b.addRange(rg); });
  const axis = { textStyle: { color: VIZ.TXT, fontSize: 10 }, gridlines: { color: VIZ.GRID }, baselineColor: VIZ.GRID, minValue: 0, format: '0' };
  b = b.setNumHeaders(1)
    .setHiddenDimensionStrategy(Charts.ChartHiddenDimensionStrategy.SHOW_BOTH)
    .setPosition(pos.row, pos.col, 0, 0)
    .setOption('title', title)
    .setOption('titleTextStyle', { color: VIZ.INK, fontSize: 13, bold: true })
    .setOption('width', pos.width).setOption('height', 300)
    .setOption('colors', opt.colors || [VIZ.BAR])
    .setOption('legend', opt.legend ? { position: 'top', textStyle: { color: VIZ.TXT, fontSize: 11 } } : { position: 'none' })
    .setOption('hAxis', kind === 'bar' ? axis : { textStyle: { color: VIZ.TXT, fontSize: 10 } })
    .setOption('vAxis', kind === 'bar' ? { textStyle: { color: VIZ.TXT, fontSize: 10 } } : axis)
    .setOption('bar', { groupWidth: '62%' })
    .setOption('backgroundColor', '#FFFFFF');
  if (opt.seriesType) b = b.setOption('seriesType', opt.seriesType);
  if (opt.series) b = b.setOption('series', opt.series);
  sh.insertChart(b.build());
}

function drawClients_(ss, rows) {
  let sh = ss.getSheetByName(SH.CLIENTS);
  if (!sh) sh = ss.insertSheet(SH.CLIENTS);
  const H = ['Nome', 'Telefono', 'Email', 'Serate', 'Persone', 'Arrivati', 'No-show', 'Annullate o rifiutate', 'Prima serata', 'Ultima serata', 'Newsletter', 'Lingua'];
  if (sh.getFilter()) sh.getFilter().remove();
  sh.clear();
  sh.setConditionalFormatRules([]);
  sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  sh.setFrozenRows(1);
  const n = Math.max(rows.length, 1);
  if (sh.getMaxRows() < n + 1) sh.insertRowsAfter(sh.getMaxRows(), n + 1 - sh.getMaxRows());
  sh.getRange(2, 2, n, 1).setNumberFormat('@');
  sh.getRange(2, 9, n, 2).setNumberFormat('dd/MM/yyyy');
  if (rows.length) sh.getRange(2, 1, rows.length, H.length).setValues(rows);
  sh.getRange(2, 4, n, 5).setHorizontalAlignment('center');
  sh.getRange(1, 1, n + 1, H.length).createFilter();
  [170, 130, 200, 60, 70, 70, 70, 90, 95, 95, 85, 55].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#F8D0CC').setRanges([sh.getRange(2, 7, n, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(3).setBackground('#D7F0D9').setRanges([sh.getRange(2, 4, n, 1)]).build()
  ]);
  if (!sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length)
    sh.protect().setWarningOnly(true).setDescription('Generato in automatico dal foglio Prenotazioni');
}

/* ----------------------- PRENOTAZIONE A MANO ----------------------- */

function showManual() {
  const html = HtmlService.createHtmlOutput(manualHtml_()).setWidth(420).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, 'Nuova prenotazione o lista');
}

/** Posti liberi per orario + evento della serata, per il modulo a mano. */
function manualInfo(date) {
  date = String(date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { free: {} };
  const list = readBook_().filter(b => b.date === date && occupies_(b) && b.ord != null).map(b => [b.ord, b.people]);
  let ev = {};
  try { ev = events_(); } catch (e) { /* il calendario è facoltativo */ }
  const listFree = nightFree_(nightPax_(), date);                    // tetto della serata: tavoli + lista
  return { free: capMap_(freeMap_(list), listFree), listFree: listFree, listMax: CFG.NIGHT_MAX, event: evName_(ev, date), closed: CFG.CLOSED_WEEKDAYS.indexOf(wday_(date)) >= 0, ext: isExt_(ev, date) };
}

/** Salva una prenotazione presa al telefono o di persona. force = salva anche oltre la capienza. */
function manualAdd(d, force) {
  d = d || {};
  if (d.kind === 'list') return manualAddList_(d, force);
  const v = {
    date: String(d.date || ''), time: String(d.time || ''), people: Number(d.people), name: String(d.name || '').trim().slice(0, 80),
    phone: d.phone ? normPhone_(d.phone) : '', email: '', notes: String(d.notes || '').trim().slice(0, 500),
    stato: ['Confermata', 'Da confermare', 'Arrivati'].indexOf(d.stato) >= 0 ? d.stato : 'Confermata', lang: 'it'
  };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.date) || daysBetween_(todayNight_(), v.date) < 0) return { ok: false, msg: 'Data non valida o già passata.' };
  if (CFG.SLOTS.indexOf(v.time) < 0) return { ok: false, msg: 'Scegli un orario.' };
  if (!Number.isInteger(v.people) || v.people < 1 || v.people > 200) return { ok: false, msg: 'Numero di persone non valido.' };
  if (v.name.length < 2) return { ok: false, msg: 'Scrivi il nome.' };
  if (d.phone && String(d.phone).trim() && !v.phone) return { ok: false, msg: 'Telefono non valido: scrivilo col prefisso, es. +39 333 123 4567.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = book_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
    const times = last > 1 ? sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues() : [];
    const free = freeAt_(seatsOf_(rows, times, v.date)[v.date] || [], ord_(v.time)), left = nightFree_(nightPax_(rows), v.date);
    if (free < v.people && !force)
      return { ok: false, full: true, free: free, msg: `Alle ${v.time} restano ${free} posti su ${CFG.CAPACITY} per i ${CFG.HOLD_MIN} minuti successivi.` };
    if (left < v.people && !force)
      return { ok: false, full: true, free: left, msg: `Nella serata restano ${left} posti su ${CFG.NIGHT_MAX} tra tavoli e lista.` };
    const ids = new Set(rows.map(r => r[0]));
    let id;
    do { id = newId_(v.date, 'M'); } while (ids.has(id));
    const now = new Date(), who = (Session.getActiveUser().getEmail() || '').split('@')[0];
    const row = new Array(COLS.length).fill('');
    row[C['ID'] - 1] = id;
    row[C['Ricevuta il'] - 1] = now;
    row[C['Serata'] - 1] = Utilities.parseDate(v.date, CFG.TZ, 'yyyy-MM-dd');
    row[C['Orario'] - 1] = v.time;
    row[C['Persone'] - 1] = v.people;
    row[C['Nome'] - 1] = safe_(v.name);
    row[C['Telefono'] - 1] = v.phone;
    row[C['Stato'] - 1] = v.stato;
    row[C['Note staff'] - 1] = safe_(v.notes);
    row[C['Gestita da'] - 1] = who;
    row[C['Aggiornata il'] - 1] = now;
    row[C['WhatsApp'] - 1] = v.phone ? waFormula_(v, id) : '';
    row[C['Lingua'] - 1] = 'IT';
    row[C['Consenso marketing'] - 1] = 'No';
    row[C['_ord'] - 1] = ord_(v.time);
    writeRow_(sh, last + 1, row);
    return { ok: true, id: id, seats: CFG.CAPACITY - free + v.people, night: CFG.NIGHT_MAX - left + v.people };
  } finally {
    lock.releaseLock();
  }
}

/** Lista dopo cena inserita a mano (chi arriva senza tavolo, al telefono o alla porta). force = anche oltre il sold out. */
function manualAddList_(d, force) {
  const v = {
    date: String(d.date || ''), people: Number(d.people), name: String(d.name || '').trim().slice(0, 80),
    phone: d.phone ? normPhone_(d.phone) : '', notes: String(d.notes || '').trim().slice(0, 500),
    stato: ['In lista', 'Da confermare', 'Entrati'].indexOf(d.stato) >= 0 ? d.stato : 'In lista', lang: 'it', kind: 'list'
  };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.date) || daysBetween_(todayNight_(), v.date) < 0) return { ok: false, msg: 'Data non valida o già passata.' };
  if (!Number.isInteger(v.people) || v.people < 1 || v.people > 500) return { ok: false, msg: 'Numero di persone non valido.' };
  if (v.name.length < 2) return { ok: false, msg: 'Scrivi il nome.' };
  if (d.phone && String(d.phone).trim() && !v.phone) return { ok: false, msg: 'Telefono non valido: scrivilo col prefisso, es. +39 333 123 4567.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = list_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS_L.length).getValues() : [];
    const free = nightFree_(nightPax_(null, rows), v.date), used = CFG.NIGHT_MAX - free;   // tetto della serata: tavoli + lista
    if (free < v.people && !force) return { ok: false, full: true, free: free, msg: `Nella serata restano ${free} posti su ${CFG.NIGHT_MAX} tra tavoli e lista.` };
    const ids = new Set(rows.map(r => r[0]));
    let id;
    do { id = newId_(v.date, 'L'); } while (ids.has(id));
    const now = new Date(), who = (Session.getActiveUser().getEmail() || '').split('@')[0];
    const row = new Array(COLS_L.length).fill('');
    row[CL['ID'] - 1] = id;
    row[CL['Ricevuta il'] - 1] = now;
    row[CL['Serata'] - 1] = Utilities.parseDate(v.date, CFG.TZ, 'yyyy-MM-dd');
    row[CL['Persone'] - 1] = v.people;
    row[CL['Nome'] - 1] = safe_(v.name);
    row[CL['Telefono'] - 1] = v.phone;
    row[CL['Stato'] - 1] = v.stato;
    row[CL['Note staff'] - 1] = safe_(v.notes);
    row[CL['Gestita da'] - 1] = who;
    row[CL['Aggiornata il'] - 1] = now;
    row[CL['WhatsApp'] - 1] = v.phone ? waFormula_(v, id) : '';
    row[CL['Lingua'] - 1] = 'IT';
    row[CL['Consenso marketing'] - 1] = 'No';
    writeRow_(sh, last + 1, row);
    return { ok: true, id: id, night: used + v.people };
  } finally {
    lock.releaseLock();
  }
}

function manualHtml_() {
  return `<!DOCTYPE html><html><head><base target="_top"><style>
body{font:14px Arial,sans-serif;color:#191919;margin:0;padding:2px 4px}
label{display:block;margin:12px 0 4px;color:#555;font-size:12px}
input,select{width:100%;box-sizing:border-box;padding:8px;border:1px solid #c9c9c9;border-radius:4px;font:14px Arial,sans-serif}
.row{display:flex;gap:10px}.row>div{flex:1}
.seg{display:flex;border:1px solid #0F4C5C;border-radius:4px;overflow:hidden;margin-top:2px}
.seg button{flex:1;margin:0;padding:9px;border:0;border-radius:0;background:#fff;color:#0F4C5C;font:bold 13px Arial,sans-serif;cursor:pointer}
.seg button[aria-pressed=true]{background:#0F4C5C;color:#fff}
button.save{margin-top:16px;width:100%;padding:11px;border:0;border-radius:4px;background:#0F4C5C;color:#fff;font:bold 14px Arial,sans-serif;cursor:pointer}
button:disabled{opacity:.5;cursor:default}
button.sec{margin-top:8px;width:100%;padding:10px;border:0;border-radius:4px;background:#eee;color:#191919;font:bold 13px Arial,sans-serif;cursor:pointer}
#info{margin-top:6px;font-size:12px;color:#555;min-height:15px}
#msg{margin-top:12px;font-size:13px;line-height:1.4}.err{color:#B3261E}.ok{color:#1B6E3A}
</style></head><body>
<div class="seg" role="group" aria-label="Tipo"><button type="button" id="kT" aria-pressed="true">Tavolo</button><button type="button" id="kL" aria-pressed="false">Lista dopo cena</button></div>
<label for="date">Serata</label><input type="date" id="date">
<div id="info"></div>
<div class="row"><div><label for="people">Persone</label><input type="number" id="people" min="1" value="2"></div>
<div id="timeBox"><label for="time">Orario</label><select id="time"></select></div></div>
<label for="name">Nome</label><input id="name" maxlength="80" autocomplete="off">
<label for="phone">Telefono (facoltativo)</label><input id="phone" type="tel" placeholder="+39 333 123 4567" autocomplete="off">
<label for="notes">Note staff</label><input id="notes" maxlength="500" autocomplete="off">
<label for="stato">Stato</label><select id="stato"></select>
<button class="save" id="save">Salva</button>
<div id="msg" role="status"></div>
<script>
var SLOTS = ${JSON.stringify(CFG.SLOTS)}, CAP = ${CFG.CAPACITY}, LMAX = ${CFG.NIGHT_MAX}, free = {}, listFree = LMAX, kind = 'table', info = {};
var STATI = { table: ['Confermata', 'Da confermare', 'Arrivati'], list: ['In lista', 'Da confermare', 'Entrati'] };
function $(id){ return document.getElementById(id); }
function paint(){
  var n = parseInt($('people').value, 10) || 1, cur = $('time').value;
  $('time').innerHTML = SLOTS.map(function(t){ var f = free[t] == null ? CAP : free[t];
    return '<option value="' + t + '">' + t + ' · ' + (f >= n ? f + ' liberi' : 'sold out, ' + f + ' liberi') + '</option>'; }).join('');
  if (cur) $('time').value = cur;
  $('timeBox').style.display = kind === 'list' ? 'none' : '';
  var st = $('stato').value;
  $('stato').innerHTML = STATI[kind].map(function(x){ return '<option>' + x + '</option>'; }).join('');
  if (STATI[kind].indexOf(st) >= 0) $('stato').value = st;
  $('kT').setAttribute('aria-pressed', kind === 'table'); $('kL').setAttribute('aria-pressed', kind === 'list');
  $('info').textContent = [info.event || '', info.closed ? 'giorno di chiusura' : '', info.ext ? 'serata di altri organizzatori' : '',
    'serata: ' + (listFree > 0 ? listFree + ' posti liberi su ' + LMAX + ' tra tavoli e lista' : 'sold out')].filter(Boolean).join(' · ');
}
function load(){
  var d = $('date').value; if (!d) return;
  $('info').textContent = 'Controllo i posti…';
  google.script.run.withSuccessHandler(function(r){
    info = r || {}; free = info.free || {}; listFree = info.listFree == null ? LMAX : info.listFree; paint();
  }).withFailureHandler(function(e){ $('info').textContent = 'Non riesco a leggere i posti: ' + e.message; }).manualInfo(d);
}
function save(force){
  var m = $('msg'); m.className = ''; m.textContent = 'Salvo…'; $('save').disabled = true;
  google.script.run.withSuccessHandler(function(r){
    $('save').disabled = false;
    if (r.ok) { m.className = 'ok'; m.textContent = 'Salvata con codice ' + r.id + '. ' + (kind === 'list' ? '' : 'Coperti al picco: ' + r.seats + ' su ' + CAP + '. ') + 'Serata: ' + r.night + ' su ' + LMAX + ' tra tavoli e lista.';
      ['name','phone','notes'].forEach(function(k){ $(k).value = ''; }); load(); return; }
    m.className = 'err'; m.textContent = r.msg;
    if (r.full) { var b = document.createElement('button'); b.className = 'sec'; b.textContent = 'Salva comunque, oltre il sold out'; b.onclick = function(){ save(true); }; m.appendChild(b); }
  }).withFailureHandler(function(e){ $('save').disabled = false; m.className = 'err'; m.textContent = e.message; })
  .manualAdd({kind: kind, date:$('date').value, time:$('time').value, people:parseInt($('people').value, 10), name:$('name').value,
    phone:$('phone').value, notes:$('notes').value, stato:$('stato').value}, !!force);
}
$('date').value = '${todayNight_()}';
$('kT').onclick = function(){ kind = 'table'; paint(); }; $('kL').onclick = function(){ kind = 'list'; paint(); };
$('date').onchange = load; $('people').oninput = paint; $('save').onclick = function(){ save(false); };
paint(); load();
</script></body></html>`;
}

/* ------------------------------ CHECK-IN ------------------------------ */

/** All'ingresso: codice (o le ultime 3 lettere, per stasera) -> Arrivati (tavolo) o Entrati (lista). */
function checkIn() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Check-in', 'Codice del tavolo o della lista (es. B1205-K7Q o L1205-K7Q, oppure solo K7Q per stasera):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const code = a.getResponseText().toUpperCase().replace(/\s/g, '');
  if (!code) return;
  const tn = todayNight_(), ss = SpreadsheetApp.getActiveSpreadsheet();
  const srcs = [{ sh: ss.getSheetByName(SH.BOOK), M: C, W: COLS.length, done: 'Arrivati', list: false },
                { sh: ss.getSheetByName(SH.LIST), M: CL, W: COLS_L.length, done: 'Entrati', list: true }];
  let hit = null;
  for (const x of srcs) {
    if (!x.sh || x.sh.getLastRow() < 2) continue;
    const rows = x.sh.getRange(2, 1, x.sh.getLastRow() - 1, x.W).getValues();
    let i = rows.findIndex(r => String(r[0]).toUpperCase() === code);
    if (i < 0 && code.length === 3) i = rows.findIndex(r => String(r[0]).toUpperCase().endsWith('-' + code) && ymd_(r[x.M['Serata'] - 1]) === tn);
    if (i >= 0) { hit = Object.assign({ r: rows[i], row: i + 2 }, x); break; }
  }
  if (!hit) { ui.alert('Codice non trovato', `Nessuna prenotazione o lista con codice ${code}${code.length === 3 ? ' per stasera' : ''}.`, ui.ButtonSet.OK); return; }
  const { sh, M, r, row, done } = hit, st = String(r[M['Stato'] - 1]), date = ymd_(r[M['Serata'] - 1]);
  const what = hit.list ? 'lista' : 'alle ' + sh.getRange(row, C['Orario']).getDisplayValue();
  const info = `${r[M['Nome'] - 1]}, ${r[M['Persone'] - 1]} persone, ${short_(date)}, ${what}. Stato: ${st || 'vuoto'}.` + (date !== tn ? '\n\nAttenzione: non è di stasera.' : '');
  if (st === done) { ui.alert(`Già segnati come ${done.toLowerCase()}`, info, ui.ButtonSet.OK); return; }
  if (ui.alert(`Segnare come ${done.toLowerCase()}?`, info, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  withoutFilter_(sh, () => {
    sh.getRange(row, M['Stato']).setValue(done);
    sh.getRange(row, M['Aggiornata il']).setValue(new Date());
    const who = (Session.getActiveUser().getEmail() || '').split('@')[0];
    if (who && !sh.getRange(row, M['Gestita da']).getValue()) sh.getRange(row, M['Gestita da']).setValue(who);
  });
  ss.toast(`${r[M['Nome'] - 1]}: ${done.toLowerCase()}`, 'Check-in', 4);
}

/* ------------------------- MAIL AL CLIENTE ------------------------- */

/**
 * Trigger installabile "alla modifica" (creato da setup): quando lo staff mette una prenotazione
 * su Confermata, Annullata o Rifiutata, manda una mail al cliente se ha lasciato l'email.
 * Una sola mail per stato (memoria in PropertiesService), solo per serate da stasera in poi.
 * Sulla cella dello stato resta una nota con l'esito.
 */
function onStatusEdit(e) {
  const r = e && e.range;
  if (!r || r.getLastRow() < 2) return;
  const sh = r.getSheet(), isList = sh.getName() === SH.LIST;
  if (!isList && sh.getName() !== SH.BOOK) return;
  const M = isList ? CL : C, W = isList ? COLS_L.length : COLS.length;
  if (r.getColumn() > M['Stato'] || r.getLastColumn() < M['Stato']) return;
  const first = Math.max(2, r.getRow()), n = r.getLastRow() - first + 1;
  const rows = sh.getRange(first, 1, n, W).getValues();
  const times = isList ? null : sh.getRange(first, C['Orario'], n, 1).getDisplayValues();
  const props = PropertiesService.getScriptProperties(), tn = todayNight_();
  let ev = null;
  rows.forEach((row, i) => {
    const st = String(row[M['Stato'] - 1]).trim();
    if (!CFG.MAIL_CLIENT[st]) return;
    const id = String(row[M['ID'] - 1]).trim(), email = String(row[M['Email'] - 1]).trim().replace(/^'/, '');
    const date = ymd_(row[M['Serata'] - 1]), cell = sh.getRange(first + i, M['Stato']);
    if (!id || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) || !/^\d{4}-\d{2}-\d{2}$/.test(date) || date < tn) return;
    const key = 'mail:' + id;
    if (props.getProperty(key) === st) return;                              // già mandata per questo stato
    const when = Utilities.formatDate(new Date(), CFG.TZ, 'dd/MM HH:mm');
    if (MailApp.getRemainingDailyQuota() < 1) { cell.setNote(`${when} · mail "${st}" NON inviata: finita la quota giornaliera di Gmail. Avvisa il cliente su WhatsApp.`); return; }
    if (ev === null) { try { ev = events_(); } catch (err) { ev = {}; } }
    try {
      clientMail_({ id: id, email: email, date: date, time: isList ? '' : String(times[i][0]).trim(), people: Number(row[M['Persone'] - 1]) || 0,
        name: String(row[M['Nome'] - 1]).replace(/^'/, '').trim(), lang: String(row[M['Lingua'] - 1]).trim().toUpperCase() === 'EN' ? 'en' : 'it',
        event: evName_(ev, date), kind: isList ? 'list' : 'table' }, st);
      props.setProperty(key, st);
      cell.setNote(`${when} · mail "${st}" inviata a ${email}`);
    } catch (err) {
      console.error('mail cliente', err);
      cell.setNote(`${when} · mail "${st}" NON inviata (${err.message}). Avvisa il cliente su WhatsApp.`);
    }
  });
}

/** Mail al cliente per lo stato st (Confermata, Annullata, Rifiutata). b = dati della prenotazione. */
function clientMail_(b, st) {
  const en = b.lang === 'en', first = (b.name.split(/\s+/)[0] || '').trim();
  const hi = en ? (first ? `Hi ${first}, ` : 'Hi, ') : (first ? `Ciao ${first}, ` : 'Ciao, ');
  const day = niceDate_(b.date, b.lang), ev = b.event && b.event !== NOEVENT ? b.event : '';
  const until = /^\d{1,2}:\d{2}$/.test(b.time) ? hhmm_(ord_(b.time) + CFG.HOLD_MIN) : '';
  const wa = 'https://wa.me/' + CFG.VENUE_PHONE.replace(/\D/g, '');
  const T = en ? {
    Confermata: { subj: `Your table is confirmed · ${day}, ${b.time}`, head: 'Your table is confirmed',
      lead: `${hi}see you on ${day}${ev ? ' for ' + ev : ''}.`, foot: 'Please show this email or our WhatsApp message at the door. To change or cancel, message us on WhatsApp.' },
    Annullata: { subj: `Booking cancelled · ${day}`, head: 'Your booking has been cancelled',
      lead: `${hi}your booking for ${day} has been cancelled.`, foot: 'If this is a mistake or you want another night, message us on WhatsApp or book again from our page.' },
    Rifiutata: { subj: `We can't hold a table · ${day}`, head: 'We can\'t hold a table this time',
      lead: `${hi}we are sorry: we can't give you a table on ${day}.`, foot: 'Try another night from our page or message us on WhatsApp.' }
  } : {
    Confermata: { subj: `Tavolo confermato · ${day}, ${b.time}`, head: 'Il tuo tavolo è confermato',
      lead: `${hi}ti aspettiamo ${day}${ev ? ' per ' + ev : ''}.`, foot: 'Mostra questa mail o il nostro messaggio WhatsApp all\'ingresso. Per cambiare o annullare scrivici su WhatsApp.' },
    Annullata: { subj: `Prenotazione annullata · ${day}`, head: 'La tua prenotazione è annullata',
      lead: `${hi}la tua prenotazione per la serata di ${day} è stata annullata.`, foot: 'Se è un errore o vuoi un\'altra serata, scrivici su WhatsApp o prenota di nuovo dalla nostra pagina.' },
    Rifiutata: { subj: `Nessun tavolo disponibile · ${day}`, head: 'Questa volta non riusciamo a darti un tavolo',
      lead: `${hi}ci dispiace: per la serata di ${day} non riusciamo a darti un tavolo.`, foot: 'Prova un\'altra serata dalla nostra pagina o scrivici su WhatsApp.' }
  };
  const TL = en ? {
    'In lista': { subj: `You're on the list · ${day}`, head: 'You are on the list',
      lead: `${hi}you are on the list for ${day}${ev ? ' (' + ev + ')' : ''}.`, foot: 'Please show this email or our WhatsApp message at the door. To change or cancel, message us on WhatsApp.' },
    Annullata: { subj: `List request cancelled · ${day}`, head: 'Your list request has been cancelled',
      lead: `${hi}your list request for ${day} has been cancelled.`, foot: 'If this is a mistake or you want another night, message us on WhatsApp or ask again from our page.' },
    Rifiutata: { subj: `The list is full · ${day}`, head: 'We can\'t put you on the list this time',
      lead: `${hi}we are sorry: we can't put you on the list for ${day}.`, foot: 'Try another night from our page or message us on WhatsApp.' }
  } : {
    'In lista': { subj: `Sei in lista · ${day}`, head: 'Sei in lista',
      lead: `${hi}sei in lista per ${day}${ev ? ' (' + ev + ')' : ''}.`, foot: 'Mostra questa mail o il nostro messaggio WhatsApp all\'ingresso. Per cambiare o annullare scrivici su WhatsApp.' },
    Annullata: { subj: `Richiesta lista annullata · ${day}`, head: 'La tua richiesta per la lista è annullata',
      lead: `${hi}la tua richiesta per la lista della serata di ${day} è stata annullata.`, foot: 'Se è un errore o vuoi un\'altra serata, scrivici su WhatsApp o richiedi di nuovo dalla nostra pagina.' },
    Rifiutata: { subj: `Lista al completo · ${day}`, head: 'Questa volta non riusciamo a metterti in lista',
      lead: `${hi}ci dispiace: per la serata di ${day} non riusciamo a metterti in lista.`, foot: 'Prova un\'altra serata dalla nostra pagina o scrivici su WhatsApp.' }
  };
  const isList = b.kind === 'list';
  const t = (isList ? TL : T)[st];
  if (!t) return;
  const ok = st === 'Confermata' || st === 'In lista';
  const L = en ? { night: 'Night', arr: 'Arrival', ppl: 'People', until: 'Table until', code: 'Code', wa: 'Message us on WhatsApp', book: 'Book another night', list: 'List', after: 'after dinner' }
               : { night: 'Serata', arr: 'Arrivo', ppl: 'Persone', until: 'Tavolo fino alle', code: 'Codice', wa: 'Scrivici su WhatsApp', book: 'Prenota un\'altra serata', list: 'Lista', after: 'dopo cena' };
  const rows = [[L.night, day.charAt(0).toUpperCase() + day.slice(1) + (ev ? ' · ' + ev : '')], isList ? [L.list, L.after] : [L.arr, b.time], [L.ppl, String(b.people)]];
  if (st === 'Confermata' && until && !isList) rows.push([L.until, until]);
  rows.push([L.code, b.id]);
  const btn = (href, label, bg, fg) => `<a href="${href}" style="display:inline-block;margin:4px 8px 4px 0;padding:11px 18px;border-radius:4px;background:${bg};color:${fg};text-decoration:none;font-weight:bold">${esc_(label)}</a>`;
  const html = `<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.5;color:#191919;max-width:520px">
    <div style="background:#0F4C5C;color:#E8F3F4;padding:18px 22px;font-weight:bold;letter-spacing:.5px">BAMBOO LOUNGE BISTROT</div>
    <div style="padding:22px;border:1px solid #DDE7E9;border-top:0">
      <h2 style="margin:0 0 10px;font-size:20px;color:#0F4C5C">${esc_(t.head)}</h2>
      <p style="margin:0 0 16px">${esc_(t.lead)}</p>
      <table cellpadding="6" style="border-collapse:collapse;margin:0 0 16px">${rows.map(x => `<tr><td style="color:#666;padding-left:0">${esc_(x[0])}</td><td><b>${esc_(x[1])}</b></td></tr>`).join('')}</table>
      <p style="margin:0 0 16px;color:#444">${esc_(t.foot)}</p>
      ${btn(wa, L.wa, '#25D366', '#ffffff')}${!ok ? btn(CFG.PAGE_URL, L.book, '#0F4C5C', '#ffffff') : ''}
      <p style="margin:20px 0 0;font-size:12px;color:#888">Bamboo Lounge Bistrot · Via Alfredo Testoni 5/A, 40123 Bologna</p>
    </div></div>`;
  const text = `${t.head}\n\n${t.lead}\n\n${rows.map(x => x[0] + ': ' + x[1]).join('\n')}\n\n${t.foot}\nWhatsApp: ${wa}\n${!ok ? CFG.PAGE_URL + '\n' : ''}\nBamboo Lounge Bistrot · Via Alfredo Testoni 5/A, 40123 Bologna`;
  const msg = { to: b.email, subject: 'Bamboo Lounge · ' + t.subj, body: text, htmlBody: html, name: 'Bamboo Lounge' };
  if (CFG.REPLY_TO) msg.replyTo = CFG.REPLY_TO;
  MailApp.sendEmail(msg);
}
