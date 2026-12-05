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
  CAPACITY: 70,               // coperti massimi ai tavoli nello stesso momento
  HOLD_MIN: 120,              // il tavolo resta occupato 2 ore dall'orario di arrivo
  SLOTS: ['19:00', '19:30', '20:00', '20:30', '21:00', '21:30', '22:00', '22:30', '23:00', '23:30', '00:00', '00:30'],   // orari prenotabili, uguali a TIMES della pagina
  MAX_PEOPLE: 70,             // oltre la capienza non ha senso, allineato a MAX_PEOPLE della pagina
  MAX_AHEAD_DAYS: 90,
  MAX_PER_PHONE_PER_DAY: 3,   // anti-spam: richieste per numero nelle 24 ore
  MIN_FILL_MS: 2500,          // anti-bot: moduli compilati più in fretta vengono scartati in silenzio
  RETENTION_DAYS: 365,        // cancellazione automatica (GDPR), allineata all'informativa
  PAGE_URL: 'https://bamboolounge.github.io/prenota/',
  VENUE_PHONE: '+393716609596',   // numero WhatsApp del locale: non accettato come numero del cliente
  CLOSED_WEEKDAYS: [1, 2],    // 1 = lunedì, 2 = martedì: giorni di riposo, rifiutati anche lato server
  EVENTS_ID: '1TWq5wpbPpnppEpJ691IKOzHIdxfh3tJQ-z_b9pTJ1B0'   // foglio "Calendario EVENTI Bamboo" (letto, mai modificato)
};
/* ============================================================== */

const SH = { BOOK: 'Prenotazioni', NIGHT: 'Serata' };
const PAL = { HEAD: '#0F4C5C', HEAD_TXT: '#E8F3F4', PICK: '#D4EBEE' };   // palette gestionale: blu petrolio
const STATI = ['Da confermare', 'Confermata', "Lista d'attesa", 'Rifiutata', 'Annullata', 'Arrivati', 'No-show'];
const LIBERANO = ["Lista d'attesa", 'Rifiutata', 'Annullata', 'No-show'];   // stati che NON occupano posti: tutti gli altri sì, anche lo stato vuoto
const COLS = ['ID', 'Ricevuta il', 'Serata', 'Orario', 'Persone', 'Nome', 'Telefono', 'Email', 'Tipo tavolo', 'Occasione',
  'Note cliente', 'Stato', 'Tavolo', 'Note staff', 'Gestita da', 'Aggiornata il', 'WhatsApp', 'Lingua', 'Consenso marketing', '_ord'];
const C = {}; COLS.forEach((n, i) => C[n] = i + 1);             // indice colonna 1-based per nome
const OCC = { compleanno: 'Compleanno', anniversario: 'Anniversario', addio: 'Addio celibato/nubilato', lavoro: 'Lavoro', altro: 'Altro' };

/* ---------------------------- WEB APP ---------------------------- */

function doGet(e) {
  if (e && e.parameter && e.parameter.events) return json_({ ok: true, events: events_(), avail: availSafe_() });
  if (e && e.parameter && e.parameter.avail) return json_({ ok: true, avail: availSafe_() });
  return json_({ ok: true, service: 'bamboo-prenota' });
}

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.hp || (typeof d.ms === 'number' && d.ms < CFG.MIN_FILL_MS)) return json_({ ok: true, id: fakeId_() }); // bot: finto ok
    const v = validate_(d);
    if (!v.ok) return json_({ ok: false, error: 'invalid', field: v.field });

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    let id, seats;
    try {
      const sh = book_();
      const last = sh.getLastRow();
      const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
      const now = new Date();
      const dayAgo = now.getTime() - 864e5;
      let recent = 0;
      for (const r of rows) {
        if (String(r[C['Telefono'] - 1]).replace(/\D/g, '') !== v.phone.replace(/\D/g, '')) continue;
        if (ymd_(r[C['Serata'] - 1]) === v.date && ['Annullata', 'Rifiutata'].indexOf(r[C['Stato'] - 1]) < 0)
          return json_({ ok: false, error: 'dup', id: r[C['ID'] - 1] });
        if (r[C['Ricevuta il'] - 1] instanceof Date && r[C['Ricevuta il'] - 1].getTime() > dayAgo) recent++;
      }
      if (recent >= CFG.MAX_PER_PHONE_PER_DAY) return json_({ ok: false, error: 'limit' });

      // capienza: posti liberi per tutte le 2 ore a partire dall'orario scelto
      const times = last > 1 ? sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues() : [];
      const list = seatsOf_(rows, times, v.date)[v.date] || [];
      const free = freeAt_(list, ord_(v.time));
      if (free < v.people) return json_({ ok: false, error: 'full', free: freeMap_(list) });
      seats = CFG.CAPACITY - free + v.people;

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
      sh.getRange(last + 1, 1, 1, COLS.length).setValues([row]);
    } finally {
      lock.releaseLock();
    }

    try { notify_(v, id, seats); } catch (err) { console.error('notify', err); }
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
/** Posti liberi per la pagina: solo serate e orari non completamente liberi. */
function avail_() {
  const sh = book_(), last = sh.getLastRow();
  if (last < 2) return {};
  const rows = sh.getRange(2, 1, last - 1, COLS.length).getValues();
  const times = sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues();
  const by = seatsOf_(rows, times, todayNight_()), out = {};
  Object.keys(by).forEach(d => {
    const m = freeMap_(by[d]), o = {};
    Object.keys(m).forEach(t => { if (m[t] < CFG.CAPACITY) o[t] = m[t]; });
    out[d] = o;
  });
  return out;
}
function availSafe_() { try { return avail_(); } catch (err) { console.error('avail', err); return {}; } }

/* --------------------------- VALIDAZIONE -------------------------- */

function validate_(d) {
  const s = (x, n) => String(x == null ? '' : x).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n);
  const v = {
    date: s(d.date, 10), time: s(d.time, 5), people: Number(d.people),
    name: s(d.name, 80), phone: normPhone_(d.phone), email: s(d.email, 120).toLowerCase(),
    type: s(d.type, 40), occasion: s(d.occasion, 20), notes: String(d.notes == null ? '' : d.notes).replace(/[\u0000-\u0009\u000b-\u001f\u007f]/g, ' ').trim().slice(0, 500),
    lang: d.lang === 'en' ? 'en' : 'it', marketing: d.marketing === true
  };
  if (d.privacy !== true) return { ok: false, field: 'privacy' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.date)) return { ok: false, field: 'date' };
  const today = todayNight_();
  const diff = daysBetween_(today, v.date);
  if (diff < 0 || diff > CFG.MAX_AHEAD_DAYS) return { ok: false, field: 'date' };
  const wd = new Date(Date.UTC(+v.date.slice(0, 4), +v.date.slice(5, 7) - 1, +v.date.slice(8, 10))).getUTCDay();
  if (CFG.CLOSED_WEEKDAYS.indexOf(wd) >= 0) return { ok: false, field: 'date' };
  if (CFG.SLOTS.indexOf(v.time) < 0) return { ok: false, field: 'time' };
  if (v.date === today && ord_(v.time) < nowOrd_() - 15) return { ok: false, field: 'time' };   // orario già passato stasera
  if (!Number.isInteger(v.people) || v.people < 1 || v.people > CFG.MAX_PEOPLE) return { ok: false, field: 'people' };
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

function newId_(date) {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let r = ''; for (let i = 0; i < 3; i++) r += A[Math.floor(Math.random() * A.length)];
  return 'B' + date.slice(5, 7) + date.slice(8, 10) + '-' + r;      // es. B1206-K7Q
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

function notify_(v, id, seats) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subj = `Nuova richiesta tavolo · ${niceDate_(v.date, 'it')} · ${v.time} · ${v.people} pax · ${v.name}`;
  const rows = [['Codice', id], ['Serata', niceDate_(v.date, 'it')], ['Arrivo', v.time], ['Persone', v.people], ['Nome', v.name],
    ['Telefono', v.phone], ['Email', v.email || '—'], ['Tipo tavolo', v.type || '—'], ['Occasione', OCC[v.occasion] || '—'], ['Note', v.notes || '—'],
    ['Lingua', v.lang.toUpperCase()], ['Marketing', v.marketing ? 'Sì' : 'No']];
  if (seats) rows.splice(4, 0, ['Coperti', `${seats}/${CFG.CAPACITY} nel picco tra le ${v.time} e le ${hhmm_(ord_(v.time) + CFG.HOLD_MIN)}`]);
  try { const ev = events_()[v.date]; if (ev) rows.splice(2, 0, ['Evento', ev.n.join(' / ') + (ev.t ? ' (' + ev.t + ')' : '')]); } catch (err) { /* il calendario è facoltativo */ }
  const html = `<div style="font-family:Arial,sans-serif;font-size:15px">
    <h2 style="color:#0F4C5C;margin:0 0 12px">Nuova richiesta tavolo</h2>
    <table cellpadding="6" style="border-collapse:collapse">${rows.map(r => `<tr><td style="color:#777">${esc_(r[0])}</td><td><b>${esc_(r[1])}</b></td></tr>`).join('')}</table>
    <p><a href="${waUrl_(v, id)}" style="background:#25D366;color:#fff;padding:10px 16px;border-radius:20px;text-decoration:none;font-weight:bold">Conferma su WhatsApp</a></p>
    <p><a href="${ss.getUrl()}">Apri il gestionale</a> e metti lo stato su <b>Confermata</b> dopo aver scritto al cliente.</p></div>`;
  MailApp.sendEmail({ to: notifyTo_(), subject: subj, htmlBody: html, name: 'Bamboo Prenotazioni' });
}

function ack_(v, id) {
  const en = v.lang === 'en';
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
  const blob = toXlsx_(data, `Bamboo_Prenotazioni_${from}`);

  const byNight = {};
  keep.forEach(r => {
    const k = ymd_(r[C['Serata'] - 1]);
    byNight[k] = byNight[k] || { req: 0, conf: 0, pax: 0, todo: 0 };
    byNight[k].req++;
    if (['Confermata', 'Arrivati'].indexOf(r[C['Stato'] - 1]) >= 0) { byNight[k].conf++; byNight[k].pax += Number(r[C['Persone'] - 1]) || 0; }
    if (r[C['Stato'] - 1] === 'Da confermare') byNight[k].todo++;
  });
  const lines = Object.keys(byNight).sort().map(k => {
    const x = byNight[k];
    return `<tr><td>${esc_(niceDate_(k, 'it'))}</td><td align="right">${x.req}</td><td align="right">${x.conf}</td><td align="right">${x.pax}</td><td align="right"${x.todo ? ' style="color:#b00;font-weight:bold"' : ''}>${x.todo}</td></tr>`;
  }).join('');
  const html = `<div style="font-family:Arial,sans-serif;font-size:14px">
    <h2 style="color:#0F4C5C">Prenotazioni Bamboo · prossimi ${CFG.REPORT_DAYS} giorni</h2>
    ${lines ? `<table cellpadding="6" style="border-collapse:collapse" border="1"><tr><th>Serata</th><th>Richieste</th><th>Confermate</th><th>Persone attese</th><th>Da confermare</th></tr>${lines}</table>` : '<p>Nessuna prenotazione.</p>'}
    <p>In allegato l'Excel. <a href="${SpreadsheetApp.getActiveSpreadsheet().getUrl()}">Apri il gestionale</a></p></div>`;
  MailApp.sendEmail({ to: to, subject: `Bamboo · prenotazioni dal ${niceDate_(from, 'it')} (${keep.length})`, htmlBody: html, attachments: [blob], name: 'Bamboo Prenotazioni' });
  return keep.length;
}

/** Crea un foglio temporaneo, lo esporta in .xlsx e lo cestina. */
function toXlsx_(data, name) {
  const tmp = SpreadsheetApp.create(name);
  try {
    const s = tmp.getSheets()[0].setName('Prenotazioni');
    const w = data[0].length;
    s.getRange(1, 1, data.length, w).setNumberFormat('@');                      // testo: orari, telefoni e codici restano come sono
    const nCol = data[0].indexOf('Persone');
    if (nCol >= 0) s.getRange(1, nCol + 1, data.length, 1).setNumberFormat('0');  // persone come numero, così in Excel si sommano
    const fmt = (c, h) => c instanceof Date ? Utilities.formatDate(c, CFG.TZ, h === 'Ricevuta il' ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy') : h === 'Persone' ? (Number(c) || 0) : String(c);
    s.getRange(1, 1, data.length, w).setValues(data.map((r, i) => i === 0 ? r : r.map((c, j) => fmt(c, data[0][j]))));
    s.getRange(1, 1, 1, w).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
    s.setFrozenRows(1);
    s.autoResizeColumns(1, w);
    SpreadsheetApp.flush();
    const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
    const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
    return res.getBlob().setName(name + '.xlsx');
  } finally {
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
  }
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
    .addItem('Mandami l\'Excel dei prossimi giorni', 'reportToMe')
    .addSeparator()
    .addItem('Setup / ripara struttura', 'setup')
    .addToUi();
}

/** Quando lo staff cambia lo stato, segna chi e quando. */
function onEdit(e) {
  const r = e && e.range;
  if (!r || r.getSheet().getName() !== SH.BOOK || r.getRow() < 2) return;
  const sh = r.getSheet();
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

function book_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.BOOK);
  if (!s) throw new Error('Foglio "Prenotazioni" mancante: esegui setup()');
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
    rule('=$L2="Da confermare"', '#FFF1C2'),
    rule('=$L2="Confermata"', '#D7F0D9'),
    rule('=$L2="Arrivati"', '#D6E8FB'),
    rule('=$L2="Lista d\'attesa"', '#EDE3F7'),
    rule('=$L2="No-show"', '#F8D0CC'),
    rule(F('=OR($L2="Rifiutata"§$L2="Annullata")'), '#EEEEEE', '#999999')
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
  n.getRange('M' + (9 + CFG.SLOTS.length)).setValue(`Capienza ${CFG.CAPACITY} coperti, tavolo per ${CFG.HOLD_MIN / 60} ore`).setFontColor('#888888');
  [60, 65, 170, 130, 120, 70, 110, 110, 220, 200, 95, 24, 70, 80, 70].forEach((w, i) => n.setColumnWidth(i + 1, w));

  // pulizia fogli vuoti di default
  const def = ss.getSheetByName('Foglio1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  // --- Trigger
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['dailyReport', 'purgeOld', 'onCalendarEdit'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1).atHour(CFG.REPORT_HOUR).inTimezone(CFG.TZ).create();
  ScriptApp.newTrigger('purgeOld').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(5).inTimezone(CFG.TZ).create();
  try { ScriptApp.newTrigger('onCalendarEdit').forSpreadsheet(CFG.EVENTS_ID).onEdit().create(); } catch (e) { console.error('trigger calendario', e); }
  CacheService.getScriptCache().remove('events_v1');

  try { SpreadsheetApp.getUi().alert('Setup completato. Ora: Distribuisci > Nuova distribuzione > App web (vedi README).'); } catch (e) { /* lanciato dall'editor */ }
}

/** Cancella le prenotazioni più vecchie di RETENTION_DAYS (dalla data della serata). */
function purgeOld() {
  const sh = book_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const from = todayNight_();
  const vals = sh.getRange(2, C['Serata'], last - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (vals[i][0] instanceof Date && daysBetween_(ymd_(vals[i][0]), from) > CFG.RETENTION_DAYS) sh.deleteRow(i + 2);
  }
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
