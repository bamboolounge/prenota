/**
 * BAMBOO LOUNGE · Gestionale prenotazioni tavoli
 * Google Sheet + Apps Script (web app). Riceve le richieste dalla pagina
 * https://bamboolounge.github.io/prenota/ e le scrive nel foglio "Prenotazioni".
 *
 * Copia storica. Per gli aggiornamenti partire dal progetto Apps Script in uso. Vedi README.md.
 */

/* ======================= CONFIGURAZIONE ======================= */
/* Il link pubblico e il pannello sono due distribuzioni della stessa app, ognuna ferma su una sua versione.
 * Il codice salvato resta sempre 'pubblico': il link dei clienti non conosce il pannello (?p=pannello risponde come
 * un indirizzo qualsiasi). Solo per creare la versione della distribuzione "Pannello" si mette 'pannello', si
 * distribuisce e si rimette 'pubblico'. Quella distribuzione mostra soltanto il pannello e non accetta prenotazioni. */
const SURFACE = 'pubblico';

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
  LIST_GROUP_MAX: 5,          // lista dal sito: al massimo 5 persone per richiesta, ognuna con nome e cognome, cellulare ed email propri
  VERIFY_MIN: 10,             // minuti per confermare dal link WhatsApp: poi la richiesta decade e libera i posti
  WA_MAX_PER_HOUR: 60,        // freno: messaggi WhatsApp di conferma al massimo all'ora (costi e abusi)
  NOTIFY_CONFIRMED: false,    // true = mail allo staff anche per ogni prenotazione confermata dal cliente (le richieste da gestire a mano arrivano sempre)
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

const SH = { BOOK: 'Prenotazioni', LIST: 'Liste', NIGHT: 'Serata', DASH: 'Dashboard', CLIENTS: 'Clienti', CAL: 'Calendario' };
const PAL = { HEAD: '#0F4C5C', HEAD_TXT: '#E8F3F4', PICK: '#D4EBEE' };   // palette gestionale: blu petrolio
const STATI = ['In verifica', 'Da confermare', 'Confermata', 'In attesa', 'Rifiutata', 'Annullata', 'Scaduta', 'Arrivati', 'No-show'];
const LIBERANO = ['In attesa', 'Rifiutata', 'Annullata', 'Scaduta', 'No-show', "Lista d'attesa"];   // stati che NON occupano posti: tutti gli altri sì, anche lo stato vuoto. "Lista d'attesa" = nome vecchio di In attesa
const COLS = ['ID', 'Ricevuta il', 'Serata', 'Orario', 'Persone', 'Nome', 'Telefono', 'Email', 'Tipo tavolo', 'Occasione',
  'Note cliente', 'Stato', 'Tavolo', 'Note staff', 'Gestita da', 'Aggiornata il', 'WhatsApp', 'Lingua', 'Consenso marketing', '_ord'];
const C = {}; COLS.forEach((n, i) => C[n] = i + 1);             // indice colonna 1-based per nome
// Lista dopo cena (chi viene senza tavolo): foglio a parte, la approva lo staff
const COLS_L = ['ID', 'Ricevuta il', 'Serata', 'Persone', 'Nome', 'Telefono', 'Email', 'Note cliente', 'Stato', 'Note staff', 'Gestita da', 'Aggiornata il', 'WhatsApp', 'Lingua', 'Consenso marketing', 'Ospiti'];
// Ospiti: gli altri del gruppo, una riga ciascuno "Nome Cognome | +39... | email" (chi prenota è in Nome, Telefono, Email)
const CL = {}; COLS_L.forEach((n, i) => CL[n] = i + 1);
const STATI_L = ['In verifica', 'Da confermare', 'In lista', 'Rifiutata', 'Annullata', 'Scaduta', 'Entrati', 'No-show'];
const LIBERANO_L = ['Rifiutata', 'Annullata', 'Scaduta', 'No-show'];   // stati della lista che NON occupano posti
// "In verifica" = il cliente deve ancora toccare Conferma nel messaggio WhatsApp: tiene i posti per VERIFY_MIN minuti
const NON_BLOCCA = ['Annullata', 'Rifiutata', 'Scaduta'];         // richieste che non impediscono di riprovare la stessa serata
// Calendario delle serate, gestito dal pannello: una riga per serata con impostazioni diverse dal solito
const COLS_K = ['Serata', 'Stato', 'Evento', 'Coperti', 'Tetto serata', 'Note', 'Aggiornata il', 'Da'];
const CK = {}; COLS_K.forEach((n, i) => CK[n] = i + 1);
const STATI_K = ['Aperta', 'Solo tavoli', 'Solo lista', 'Chiusa'];
const OCC = { compleanno: 'Compleanno', anniversario: 'Anniversario', addio: 'Addio celibato/nubilato', lavoro: 'Lavoro', altro: 'Altro' };

/* ---------------------------- WEB APP ---------------------------- */

function doGet(e) {
  const q = (e && e.parameter) || {};
  if (SURFACE === 'pannello') return panelPage_(q);            // distribuzione interna: solo il pannello (?t=CODICE lo apre in Ingresso)
  if (q.ticket) { try { return json_(ticket_(q.ticket, q.wallet, q.staff)); } catch (err) { console.error('biglietto', err); return json_({ ok: false, error: 'server' }); } }
  if (q.staff) return json_({ ok: !!staffOk_(q.staff) });       // abilitazione del telefono della porta
  if (q.confirm) { try { return json_(confirm_(q.confirm)); } catch (err) { console.error('conferma', err); return json_({ ok: false, error: 'server' }); } }
  if (q.events) return json_({ ok: true, events: events_(), cal: calPublicSafe_(), verify: !!waCfg_(), vmin: CFG.VERIFY_MIN, avail: availSafe_(), list: listAvailSafe_() });
  if (q.avail) return json_({ ok: true, avail: availSafe_(), list: listAvailSafe_() });
  return json_({ ok: true, service: 'bamboo-prenota' });
}

function doPost(e) {
  if (SURFACE === 'pannello') return json_({ ok: false, error: 'server' });   // dal pannello niente prenotazioni via POST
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
      CacheService.getScriptCache().remove('cal_v1');
      const fresh = validate_(d);
      if (!fresh.ok) return json_({ ok: false, error: 'invalid', field: fresh.field });
      v.nc = fresh.nc;
      const sh = book_();
      const last = sh.getLastRow();
      const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
      const now = new Date();
      const dayAgo = now.getTime() - 864e5;
      let recent = 0, seen = 0, noshow = 0;
      const tn = todayNight_();
      for (const r of rows) {
        if (String(r[C['Telefono'] - 1]).replace(/\D/g, '') !== v.phone.replace(/\D/g, '')) continue;
        if (ymd_(r[C['Serata'] - 1]) === v.date && NON_BLOCCA.indexOf(r[C['Stato'] - 1]) < 0 && !lapsed_(r[C['Stato'] - 1], r[C['Ricevuta il'] - 1]))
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
      const free = freeAt_(list, ord_(v.time), v.nc.cap);
      const used = nightPax_(rows)[v.date] || 0, left = Math.max(0, v.nc.max - used);   // tetto della serata: tavoli + lista
      if (free < v.people || left < v.people) return json_({ ok: false, error: 'full', free: capMap_(freeMap_(list, v.nc.cap), left) });
      seats = v.nc.cap - free + v.people;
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
      row[C['Stato'] - 1] = waCfg_() ? 'In verifica' : 'Da confermare';
      row[C['WhatsApp'] - 1] = waFormula_(v, id);
      row[C['Lingua'] - 1] = v.lang.toUpperCase();
      row[C['Consenso marketing'] - 1] = v.marketing ? 'Sì' : 'No';
      row[C['_ord'] - 1] = ord_(v.time);
      // telefono e orario restano testo: le colonne G e D sono formattate come testo da setup()
      writeRow_(sh, last + 1, row);
    } finally {
      lock.releaseLock();
    }

    return json_(afterRequest_(v, id, seats, hist, night));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });
  }
}

/* ------------------- VERIFICA DEL CLIENTE (WhatsApp) ------------------- *
 * Il cliente prenota, la richiesta resta "In verifica" e tiene i posti. Gli arriva un messaggio WhatsApp
 * (template approvato da Meta) con il pulsante Conferma: il link porta alla pagina, che chiama ?confirm=.
 * Senza conferma entro VERIFY_MIN minuti la richiesta decade ("Scaduta") e i posti tornano liberi.
 * Credenziali in Proprietà script (mai nel codice): WA_TOKEN, WA_PHONE_ID, facoltative WA_TEMPLATE, WA_LANGS, WA_API_VERSION,
 * WA_NUMBER (numero che manda i messaggi, se diverso da quello del locale: la pagina apre quella chat).
 * Senza credenziali si resta al flusso di prima: richiesta "Da confermare", conferma a mano dello staff.
 */

/** Richiesta in verifica e oltre il tempo per confermare? Allora non tiene più i posti. */
function lapsed_(st, recv) {
  if (String(st == null ? '' : st).trim() !== 'In verifica') return false;
  const t = recv instanceof Date ? recv.getTime() : NaN;
  return !(t > 0) || Date.now() - t > CFG.VERIFY_MIN * 60e3;
}

function waCfg_() {
  const p = PropertiesService.getScriptProperties(), token = p.getProperty('WA_TOKEN'), phone = p.getProperty('WA_PHONE_ID');
  if (!token || !phone) return null;
  return { token: token, phone: phone, tpl: p.getProperty('WA_TEMPLATE') || 'bamboo_conferma', ver: p.getProperty('WA_API_VERSION') || 'v23.0',
    langs: (p.getProperty('WA_LANGS') || 'it').split(',').map(x => x.trim()).filter(Boolean) };
}

/** Firma del link di conferma: senza la chiave nessuno può confermare un codice altrui. */
let SIGN_K_ = null;
function signKey_() {
  if (SIGN_K_) return SIGN_K_;
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('SIGN_KEY');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SIGN_KEY', k); }
  return (SIGN_K_ = k);
}
function sign_(id) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(id, signKey_())).replace(/=+$/, '').slice(0, 16); }
function confirmToken_(id) { return id + '.' + sign_(id); }

/* ------------------------------ BIGLIETTO ------------------------------ *
 * Ogni prenotazione ha il suo biglietto: pagina biglietto.html?t=CODICE.FIRMA con QR e stato letto dal foglio in tempo reale.
 * La firma è diversa da quella di conferma: con il biglietto non si conferma niente e il link di un altro non si indovina.
 * Il QR contiene lo stesso link: alla porta lo si inquadra con la fotocamera e si vede lo stato vero, non una foto.
 */
const TICKET_OK = ['Confermata', 'In lista'], TICKET_IN = ['Arrivati', 'Entrati'];
function ticketToken_(id) { return id + '.' + sign_('t:' + id); }
function ticketUrl_(id) { return CFG.PAGE_URL + 'biglietto.html?t=' + ticketToken_(id); }
function ticketState_(st, date) {
  let s = TICKET_OK.indexOf(st) >= 0 ? 'valid' : TICKET_IN.indexOf(st) >= 0 ? 'used'
    : ['In verifica', 'Da confermare', 'In attesa', ''].indexOf(st) >= 0 ? 'pending' : st === 'Scaduta' ? 'expired' : 'void';
  if (date < todayNight_() && s !== 'void' && s !== 'expired') s = 'past';
  return s;
}
/** ?ticket=CODICE.FIRMA: dati essenziali del biglietto (nome e iniziale, serata, persone), mai telefono o email. */
function ticket_(t, wallet, staff) {
  const m = String(t || '').trim().match(/^([BLM]\d{4}-[A-Z0-9]{3})\.([\w-]{16})$/);
  if (!m || sign_('t:' + m[1]) !== m[2]) return { ok: false, error: 'bad' };
  const hit = findById_(m[1]);
  if (!hit) return { ok: false, error: 'bad' };
  const b = bookingOf_(hit), st = lapsed_(b.status, hit.r[hit.M['Ricevuta il'] - 1]) ? 'Scaduta' : b.status;
  const state = ticketState_(st, b.date);
  let ev = {}; try { ev = events_(); } catch (e) { /* facoltativo */ }
  const evn = nightCfg_(b.date, null, ev).ev || evName_(ev, b.date), parts = b.name.split(/\s+/).filter(Boolean);
  const out = { ok: true, state: state, wallet: state === 'valid' && !!gwCfg_(), t: {
    id: b.id, kind: b.kind, date: b.date, time: b.time, people: b.people, lang: b.lang, event: evn === NOEVENT ? '' : evn,
    until: b.kind === 'table' && /^\d{1,2}:\d{2}$/.test(b.time) ? hhmm_(ord_(b.time) + CFG.HOLD_MIN) : '',
    name: parts.length ? parts[0] + (parts[1] ? ' ' + parts[1].charAt(0).toUpperCase() + '.' : '') : '' } };
  if (wallet === 'google' && out.wallet) out.walletUrl = gwSaveUrl_(b, out.t.event);
  if (staff) {   // telefono della porta: il pannello su questa prenotazione
    const link = staffOk_(staff) ? panelLink_(b.id) : '';
    if (link) out.staff = { panel: link }; else out.staffBad = true;
  }
  return out;
}

/* ------------------------ TELEFONI DELLA PORTA ------------------------ *
 * Un socio abilita il suo telefono dal pannello (Ingresso). Quando quel telefono inquadra il QR di un biglietto, la pagina del
 * biglietto manda il codice del telefono e, se il socio è ancora tra gli autorizzati, si apre il pannello su quella prenotazione.
 * Ai clienti il link del pannello non arriva mai; il pannello chiede comunque il login Google del socio.
 */
function staffToken_(email) { const e = String(email || '').trim().toLowerCase(); return b64u_(e) + '.' + sign_('s:' + e); }
function staffOk_(tok) {
  const m = String(tok || '').trim().match(/^([\w-]{4,200})\.([\w-]{16})$/);
  if (!m) return '';
  let e = '';
  try { e = Utilities.newBlob(Utilities.base64DecodeWebSafe(m[1] + '==='.slice((m[1].length + 3) % 4))).getDataAsString().toLowerCase(); } catch (err) { return ''; }
  return sign_('s:' + e) === m[2] && admins_().indexOf(e) >= 0 ? e : '';
}
function panelLink_(id) {
  const u = PropertiesService.getScriptProperties().getProperty('PANEL_URL');
  return u ? u + (u.indexOf('?') >= 0 ? '&' : '?') + 't=' + encodeURIComponent(id) : '';
}

/* ---------------------------- GOOGLE WALLET ---------------------------- *
 * Pass generico con il QR del biglietto. Si accende con tre Proprietà script: GW_ISSUER_ID (Google Pay & Wallet Console),
 * GW_SA_EMAIL e GW_SA_KEY (account di servizio collegato all'emittente, chiave privata PEM). Il link "Aggiungi a Google Wallet"
 * è un JWT firmato qui: la chiave non esce dal server. Il pass scade da solo alle 6 del mattino dopo la serata.
 */
function gwCfg_() {
  const p = PropertiesService.getScriptProperties(), iss = p.getProperty('GW_ISSUER_ID'), em = p.getProperty('GW_SA_EMAIL'), key = p.getProperty('GW_SA_KEY');
  if (!iss || !em || !key) return null;
  return { issuer: String(iss).trim(), email: String(em).trim(), key: String(key).replace(/\\n/g, '\n') };
}
function b64u_(x) { return Utilities.base64EncodeWebSafe(typeof x === 'string' ? Utilities.newBlob(x).getBytes() : x).replace(/=+$/, ''); }
function gwObject_(g, b, ev) {
  const en = b.lang === 'en', lang = en ? 'en' : 'it', T = v => ({ defaultValue: { language: lang, value: String(v) } });
  const url = ticketUrl_(b.id), list = b.kind === 'list', day = niceDate_(b.date, lang);
  const mods = [{ id: 'serata', header: en ? 'Night' : 'Serata', body: day.charAt(0).toUpperCase() + day.slice(1) + (ev ? ' · ' + ev : '') }];
  if (!list && /^\d{1,2}:\d{2}$/.test(b.time)) mods.push({ id: 'arrivo', header: en ? 'Arrival' : 'Arrivo', body: b.time + (en ? ', table until ' : ', tavolo fino alle ') + hhmm_(ord_(b.time) + CFG.HOLD_MIN) });
  mods.push({ id: 'persone', header: en ? 'People' : 'Persone', body: String(b.people) });
  const start = Utilities.parseDate(b.date + ' 12:00', CFG.TZ, 'yyyy-MM-dd HH:mm'), iso = d => Utilities.formatDate(d, CFG.TZ, "yyyy-MM-dd'T'HH:mm:ssXXX");
  return {
    id: g.issuer + '.' + b.id, classId: g.issuer + '.bamboo_biglietto', state: 'ACTIVE',
    cardTitle: T('Bamboo Lounge'), subheader: T(list ? (en ? 'After-dinner list' : 'Lista dopo cena') : (en ? 'Table' : 'Tavolo')), header: T(b.name || b.id),
    textModulesData: mods, barcode: { type: 'QR_CODE', value: url, alternateText: b.id }, hexBackgroundColor: '#0E4552',
    logo: { sourceUri: { uri: CFG.PAGE_URL + 'img/wallet-logo.png' }, contentDescription: T('Bamboo Lounge') },
    heroImage: { sourceUri: { uri: CFG.PAGE_URL + 'img/wallet-hero.png' }, contentDescription: T('Bamboo Lounge Bistrot') },
    linksModuleData: { uris: [{ id: 'biglietto', uri: url, description: en ? 'Live ticket' : 'Biglietto aggiornato' },
      { id: 'mappa', uri: 'https://maps.google.com/?q=Bamboo+Lounge+Bistrot+Via+Alfredo+Testoni+5A+Bologna', description: 'Via Alfredo Testoni 5/A, Bologna' }] },
    validTimeInterval: { start: { date: iso(start) }, end: { date: iso(new Date(start.getTime() + 18 * 3600e3)) } }
  };
}
function gwSaveUrl_(b, ev) {
  const g = gwCfg_();
  if (!g) return '';
  const claims = { iss: g.email, aud: 'google', typ: 'savetowallet', iat: Math.floor(Date.now() / 1000),
    origins: [CFG.PAGE_URL.replace(/^(https?:\/\/[^/]+).*$/, '$1')],
    payload: { genericClasses: [{ id: g.issuer + '.bamboo_biglietto' }], genericObjects: [gwObject_(g, b, ev)] } };
  const unsigned = b64u_(JSON.stringify({ alg: 'RS256', typ: 'JWT' })) + '.' + b64u_(JSON.stringify(claims));
  return 'https://pay.google.com/gp/v/save/' + unsigned + '.' + b64u_(Utilities.computeRsaSha256Signature(unsigned, g.key));
}

/** Dopo aver scritto la richiesta: messaggio WhatsApp di conferma o, se non si può, richiesta da gestire a mano. */
function afterRequest_(v, id, seats, hist, night) {
  if (waCfg_()) {
    let sent = false;
    try { sent = waSendConfirm_(v, id); } catch (err) { console.error('whatsapp', err); }
    if (sent) return { ok: true, id: id, verify: true, mins: CFG.VERIFY_MIN, wa: String(PropertiesService.getScriptProperties().getProperty('WA_NUMBER') || '').replace(/\D/g, '') };
    try { const hit = findById_(id); if (hit) setStatus_(hit, 'Da confermare', '', 'WhatsApp di conferma non partito: confermare a mano'); } catch (err) { console.error('stato', err); }
  }
  try { notify_(v, id, seats, hist, night); } catch (err) { console.error('notify', err); }
  if (CFG.ACK_EMAIL && v.email) { try { ack_(v, id); } catch (err) { console.error('ack', err); } }
  return { ok: true, id: id };
}

/** Manda il template WhatsApp con il pulsante Conferma. true se Meta l'ha accettato. */
function waSendConfirm_(v, id) { const w = waCfg_(); return !!w && waTemplate_(w, v, id, confirmToken_(id)); }

/** Biglietto su WhatsApp in automatico: template Meta (WA_TICKET_TEMPLATE) con il pulsante al biglietto. Una volta sola per prenotazione. */
function waTicketCfg_() {
  const w = waCfg_(), t = PropertiesService.getScriptProperties().getProperty('WA_TICKET_TEMPLATE');
  return w && t ? Object.assign({}, w, { tpl: String(t).trim() }) : null;
}
function waTicketFor_(id, st) {
  const w = waTicketCfg_();
  if (!w || TICKET_OK.indexOf(st) < 0) return false;
  const hit = findById_(id);
  if (!hit || String(hit.r[hit.M['Stato'] - 1]).trim() !== st) return false;
  const b = bookingOf_(hit), props = PropertiesService.getScriptProperties(), key = 'wat:' + b.id;
  if (!/^\+\d{8,15}$/.test(b.phone) || b.date < todayNight_() || props.getProperty(key)) return false;
  const ok = waTemplate_(w, b, b.id, ticketToken_(b.id));
  if (ok) props.setProperty(key, '1');
  return ok;
}

/** Template WhatsApp: corpo [nome, quando, persone, codice] e pulsante URL con il parametro dato. */
function waTemplate_(w, v, id, param) {
  const cache = CacheService.getScriptCache(), hk = 'wa_h_' + Utilities.formatDate(new Date(), CFG.TZ, 'yyyyMMddHH');
  const n = Number(cache.get(hk) || 0);
  if (n >= CFG.WA_MAX_PER_HOUR) { console.error('whatsapp: freno orario raggiunto'); return false; }
  cache.put(hk, String(n + 1), 3700);
  const lang = w.langs.indexOf(v.lang) >= 0 ? v.lang : w.langs[0], en = lang === 'en';
  const when = niceDate_(v.date, en ? 'en' : 'it') + (v.kind === 'list' ? (en ? ', after-dinner list' : ', lista dopo cena') : (en ? ', at ' : ', ore ') + v.time);
  const first = String(v.name).split(/\s+/)[0] || v.name;
  const payload = {
    messaging_product: 'whatsapp', to: v.phone.replace(/\D/g, ''), type: 'template',
    template: { name: w.tpl, language: { code: lang }, components: [
      { type: 'body', parameters: [first, when, String(v.people), id].map(t => ({ type: 'text', text: String(t) })) },
      { type: 'button', sub_type: 'url', index: '0', parameters: [{ type: 'text', text: param }] }
    ] }
  };
  const res = UrlFetchApp.fetch('https://graph.facebook.com/' + w.ver + '/' + w.phone + '/messages', {
    method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + w.token },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  const code = res.getResponseCode(), body = res.getContentText();
  if (code === 200) { try { const j = JSON.parse(body); if (j.messages && j.messages[0]) return true; } catch (e) { /* risposta strana */ } }
  console.error('whatsapp', code, String(body).slice(0, 500));
  return false;
}

/** Conferma dal link del messaggio (?confirm=ID.FIRMA): idempotente, rifiuta link alterati e richieste scadute. */
function confirm_(c) {
  const m = String(c || '').trim().match(/^([BLM]\d{4}-[A-Z0-9]{3})\.([\w-]{16})$/);
  if (!m || sign_(m[1]) !== m[2]) return { ok: false, error: 'bad' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let res, hit, done = null;
  try {
    hit = findById_(m[1]);
    if (!hit) return { ok: false, error: 'bad' };
    const st = String(hit.r[hit.M['Stato'] - 1]).trim(), okSt = hit.list ? 'In lista' : 'Confermata';
    if (st === 'In verifica') {
      if (lapsed_(st, hit.r[hit.M['Ricevuta il'] - 1])) { setStatus_(hit, 'Scaduta', ''); res = { ok: false, error: 'expired' }; }
      else { setStatus_(hit, okSt, 'cliente'); res = { ok: true, status: 'confirmed' }; done = okSt; }
    } else if ([okSt, 'Arrivati', 'Entrati'].indexOf(st) >= 0) res = { ok: true, status: 'already' };
    else if (st === 'Da confermare' || st === '') res = { ok: true, status: 'pending' };
    else if (st === 'Scaduta') res = { ok: false, error: 'expired' };
    else res = { ok: false, error: 'cancelled' };
  } finally {
    lock.releaseLock();
  }
  const b = bookingOf_(hit);
  if (done) {
    if (CFG.MAIL_CLIENT[done]) { try { mailFor_(b.id, done); } catch (err) { console.error('mail conferma', err); } }
    try { waTicketFor_(b.id, done); } catch (err) { console.error('biglietto whatsapp', err); }
    if (CFG.NOTIFY_CONFIRMED) { try { notify_(Object.assign({}, b, { type: '', occasion: '', marketing: false }), b.id, null, 'confermata dal cliente', null); } catch (err) { console.error('notify conferma', err); } }
  }
  let ev = {}; try { ev = events_(); } catch (e) { /* facoltativo */ }
  const name = nightCfg_(b.date, null, ev).ev || evName_(ev, b.date);
  res.b = { id: b.id, kind: b.kind, date: b.date, time: b.time, people: b.people, name: b.name, event: name === NOEVENT ? '' : name };
  if (res.ok && (res.status === 'confirmed' || res.status === 'already')) res.ticket = ticketToken_(b.id);
  return res;
}

/** Riga di una prenotazione o lista dal codice (B, M = tavoli; L = lista). */
function findById_(id) {
  id = String(id || '').trim().toUpperCase();
  if (!id) return null;
  const list = id[0] === 'L', sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(list ? SH.LIST : SH.BOOK);
  if (!sh || sh.getLastRow() < 2) return null;
  const M = list ? CL : C, W = list ? COLS_L.length : COLS.length;
  const i = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().findIndex(x => String(x[0]).trim().toUpperCase() === id);
  if (i < 0) return null;
  const row = i + 2;
  return { sh: sh, M: M, W: W, row: row, list: list, r: sh.getRange(row, 1, 1, W).getValues()[0], time: list ? '' : sh.getRange(row, C['Orario']).getDisplayValue() };
}
function bookingOf_(hit) {
  const g = k => hit.r[hit.M[k] - 1], clean = x => String(x == null ? '' : x).replace(/^'/, '').trim();
  return { id: clean(g('ID')), kind: hit.list ? 'list' : 'table', date: ymd_(g('Serata')), time: String(hit.time || '').trim(), people: Number(g('Persone')) || 0,
    name: clean(g('Nome')), phone: clean(g('Telefono')), email: clean(g('Email')).toLowerCase(), notes: clean(g('Note cliente')),
    lang: clean(g('Lingua')).toUpperCase() === 'EN' ? 'en' : 'it', status: clean(g('Stato')) };
}
function setStatus_(hit, st, who, note) {
  const sh = hit.sh, M = hit.M, row = hit.row;
  withoutFilter_(sh, () => {
    sh.getRange(row, M['Stato']).setValue(st);
    sh.getRange(row, M['Aggiornata il']).setValue(new Date());
    if (who && !sh.getRange(row, M['Gestita da']).getValue()) sh.getRange(row, M['Gestita da']).setValue(who);
    if (note) { const c = sh.getRange(row, M['Note staff']), old = String(c.getValue() || ''); c.setValue(old ? old + ' | ' + note : note); }
  });
  hit.r[M['Stato'] - 1] = st;
}

/** Trigger ogni 5 minuti: chiude le richieste non confermate in tempo e manda le mail messe in coda dal pannello. */
function pendingJobs() {
  try { expirePending_(); } catch (err) { console.error('scadenze', err); }
  try { sendMailQueue_(); } catch (err) { console.error('coda mail', err); }
}
function expirePending_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    [[SH.BOOK, C, COLS.length], [SH.LIST, CL, COLS_L.length]].forEach(x => {
      const sh = ss.getSheetByName(x[0]), M = x[1];
      if (!sh || sh.getLastRow() < 2) return;
      const rows = [];
      sh.getRange(2, 1, sh.getLastRow() - 1, x[2]).getValues().forEach((r, i) => { if (lapsed_(r[M['Stato'] - 1], r[M['Ricevuta il'] - 1])) rows.push(i + 2); });
      if (rows.length) withoutFilter_(sh, () => rows.forEach(row => { sh.getRange(row, M['Stato']).setValue('Scaduta'); sh.getRange(row, M['Aggiornata il']).setValue(new Date()); }));
    });
  } finally {
    lock.releaseLock();
  }
}

/** Le mail ai clienti partono sempre dall'account del proprietario: il pannello le mette in coda. */
function queueMail_(id, st) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = PropertiesService.getScriptProperties(), q = JSON.parse(p.getProperty('mailq') || '[]');
    q.push([id, st]);
    p.setProperty('mailq', JSON.stringify(q.slice(-200)));
  } finally {
    lock.releaseLock();
  }
}
function sendMailQueue_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  let q;
  try {
    const p = PropertiesService.getScriptProperties();
    q = JSON.parse(p.getProperty('mailq') || '[]');
    p.deleteProperty('mailq');
  } finally {
    lock.releaseLock();
  }
  q.forEach(x => {
    try { mailFor_(x[0], x[1]); } catch (err) { console.error('mail', x[0], err); }
    try { waTicketFor_(x[0], x[1]); } catch (err) { console.error('biglietto whatsapp', x[0], err); }
  });
}
/** Mail al cliente per lo stato st, se lo stato è ancora quello, ha l'email, la serata non è passata e non l'ha già ricevuta. */
function mailFor_(id, st) {
  const hit = findById_(id);
  if (!hit || String(hit.r[hit.M['Stato'] - 1]).trim() !== st || !CFG.MAIL_CLIENT[st]) return false;
  const b = bookingOf_(hit), props = PropertiesService.getScriptProperties(), key = 'mail:' + b.id;
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(b.email) || b.date < todayNight_() || props.getProperty(key) === st) return false;
  const when = Utilities.formatDate(new Date(), CFG.TZ, 'dd/MM HH:mm'), cell = hit.sh.getRange(hit.row, hit.M['Stato']);
  if (MailApp.getRemainingDailyQuota() < 1) { cell.setNote(`${when} · mail "${st}" NON inviata: finita la quota giornaliera di Gmail.`); return false; }
  let ev = {}; try { ev = events_(); } catch (e) { /* facoltativo */ }
  const name = nightCfg_(b.date, null, ev).ev || evName_(ev, b.date);
  clientMail_(Object.assign({}, b, { event: name }), st);
  props.setProperty(key, st);
  cell.setNote(`${when} · mail "${st}" inviata a ${b.email}`);
  return true;
}

/* ------------------------ CALENDARIO SERATE ------------------------ *
 * Foglio "Calendario", scritto dal pannello: solo le serate diverse dal solito (aperte da mercoledì a domenica,
 * tavoli e lista, capienze di CFG). Stato: Aperta, Solo tavoli, Solo lista, Chiusa. Coperti e Tetto vuoti = predefiniti.
 */
function calendar_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('cal_v1');
  if (hit) return JSON.parse(hit);
  const out = {}, sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.CAL);
  const num = x => (x === '' || x == null || !isFinite(Number(x))) ? null : Math.max(0, Math.round(Number(x)));
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, COLS_K.length).getValues().forEach(r => {
    const d = ymd_(r[CK['Serata'] - 1]), st = String(r[CK['Stato'] - 1]).trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return;
    out[d] = { s: STATI_K.indexOf(st) >= 0 ? st : '', ev: String(r[CK['Evento'] - 1] == null ? '' : r[CK['Evento'] - 1]).replace(/^'/, '').trim(),
      cap: num(r[CK['Coperti'] - 1]), max: num(r[CK['Tetto serata'] - 1]) };
  });
  cache.put('cal_v1', JSON.stringify(out), 120);
  return out;
}
const capOf_ = (cal, d) => cal[d] && cal[d].cap != null ? cal[d].cap : CFG.CAPACITY;
const maxOf_ = (cal, d) => cal[d] && cal[d].max != null ? cal[d].max : CFG.NIGHT_MAX;
/** Come va una serata: aperta? tavoli? lista? nome evento e capienze. ev = calendario eventi (facoltativo). */
function nightCfg_(d, cal, ev) {
  cal = cal || calendar_();
  const k = cal[d] || {};
  let open, tables, list;
  if (k.s) { open = k.s !== 'Chiusa'; tables = open && k.s !== 'Solo lista'; list = open && k.s !== 'Solo tavoli'; }
  else {
    if (!ev) { try { ev = events_(); } catch (e) { ev = {}; } }
    open = CFG.CLOSED_WEEKDAYS.indexOf(wday_(d)) < 0 && !isExt_(ev, d);
    tables = list = open;
  }
  return { open: open, tables: tables, list: list, s: k.s || '', ev: k.ev || '', cap: capOf_(cal, d), max: maxOf_(cal, d), set: !!cal[d] };
}
function calPublic_() { const cal = calendar_(), tn = todayNight_(), out = {}; Object.keys(cal).forEach(d => { if (d >= tn) out[d] = cal[d]; }); return out; }
function calPublicSafe_() { try { return calPublic_(); } catch (err) { console.error('calendario', err); return {}; } }
function calSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let k = ss.getSheetByName(SH.CAL);
  if (!k) {
    k = ss.insertSheet(SH.CAL);
    k.getRange(1, 1, 1, COLS_K.length).setValues([COLS_K]).setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
    k.setFrozenRows(1);
  }
  const N = k.getMaxRows() - 1;
  k.getRange(2, CK['Serata'], N).setNumberFormat('ddd dd/MM/yyyy');
  k.getRange(2, CK['Aggiornata il'], N).setNumberFormat('dd/MM HH:mm');
  k.getRange(2, CK['Stato'], N).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATI_K, true).setAllowInvalid(false).build());
  [120, 110, 200, 80, 100, 240, 100, 90].forEach((w, i) => k.setColumnWidth(i + 1, w));
  return k;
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
    const st = String(r[C['Stato'] - 1]).trim();
    if (LIBERANO.indexOf(st) >= 0 || lapsed_(st, r[C['Ricevuta il'] - 1])) return;
    (out[d] = out[d] || []).push([ord_(t), n]);
  });
  return out;
}
/** Posti liberi per chi arriva a `start` (scala ord_) e tiene il tavolo HOLD_MIN minuti. */
function freeAt_(list, start, cap) {
  const end = start + CFG.HOLD_MIN;
  const pts = [start].concat(list.map(x => x[0]).filter(s => s > start && s < end));   // l'occupazione sale solo agli arrivi
  let peak = 0;
  pts.forEach(t => {
    let occ = 0;
    list.forEach(x => { if (x[0] <= t && t < x[0] + CFG.HOLD_MIN) occ += x[1]; });
    if (occ > peak) peak = occ;
  });
  return Math.max(0, (cap == null ? CFG.CAPACITY : cap) - peak);
}
function freeMap_(list, cap) { const o = {}; CFG.SLOTS.forEach(t => { o[t] = freeAt_(list || [], ord_(t), cap); }); return o; }
/** Persone che contano sul tetto della serata (NIGHT_MAX), tavoli + lista, esclusi gli stati che liberano il posto.
 *  bookRows / listRows = valori dei fogli Prenotazioni e Liste; se mancano li legge. Torna { 'yyyy-MM-dd': persone }. */
function nightPax_(bookRows, listRows) {
  const out = {}, add = (d, n) => { if (/^\d{4}-\d{2}-\d{2}$/.test(d) && n > 0) out[d] = (out[d] || 0) + n; };
  if (!bookRows) { const sh = book_(), last = sh.getLastRow(); bookRows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : []; }
  if (!listRows) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST); listRows = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COLS_L.length).getValues() : []; }
  const holds = (st, recv, L) => L.indexOf(st) < 0 && !lapsed_(st, recv);
  bookRows.forEach(r => { if (holds(String(r[C['Stato'] - 1]).trim(), r[C['Ricevuta il'] - 1], LIBERANO)) add(ymd_(r[C['Serata'] - 1]), Number(r[C['Persone'] - 1])); });
  listRows.forEach(r => { if (holds(String(r[CL['Stato'] - 1]).trim(), r[CL['Ricevuta il'] - 1], LIBERANO_L)) add(ymd_(r[CL['Serata'] - 1]), Number(r[CL['Persone'] - 1])); });
  return out;
}
/** Posti ancora liberi sotto il tetto della serata. */
const nightFree_ = (pax, d, max) => Math.max(0, (max == null ? CFG.NIGHT_MAX : max) - (pax[d] || 0));
/** Posti per orario, limitati anche da quelli rimasti nella serata. */
function capMap_(m, night) { const o = {}; Object.keys(m).forEach(t => { o[t] = Math.min(m[t], night); }); return o; }
/** Posti liberi per la pagina: solo serate e orari non completamente liberi. */
function avail_() {
  const sh = book_(), last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
  const times = last > 1 ? sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues() : [];
  const tn = todayNight_(), by = seatsOf_(rows, times, tn), pax = nightPax_(rows), cal = calendar_(), out = {};
  Object.keys(by).concat(Object.keys(pax), Object.keys(cal)).forEach(d => {   // anche serate senza tavoli ma con la lista quasi piena o capienze ridotte
    if (d < tn || out[d]) return;
    const m = capMap_(freeMap_(by[d], capOf_(cal, d)), nightFree_(pax, d, maxOf_(cal, d))), o = {};
    Object.keys(m).forEach(t => { if (m[t] < CFG.CAPACITY) o[t] = m[t]; });
    if (Object.keys(o).length) out[d] = o;
  });
  return out;
}
function availSafe_() { try { return avail_(); } catch (err) { console.error('avail', err); return {}; } }

/* ----------------------------- LISTA ----------------------------- */

/** Posti liberi nella serata (tavoli + lista) per la pagina: solo serate da stasera in poi con qualcuno dentro. */
function listAvail_() {
  const pax = nightPax_(), cal = calendar_(), tn = todayNight_(), out = {};
  Object.keys(pax).concat(Object.keys(cal)).forEach(d => { if (d >= tn && (pax[d] || (cal[d] && cal[d].max != null))) out[d] = nightFree_(pax, d, maxOf_(cal, d)); });
  return out;
}
function listAvailSafe_() { try { return listAvail_(); } catch (err) { console.error('lista', err); return {}; } }

/** Richiesta per la lista dopo cena dalla pagina. */
function postList_(d) {
  const v = validate_(d, true);
  if (!v.ok) return json_({ ok: false, error: 'invalid', field: v.field, i: v.i, part: v.part });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let id, count, hist;
  try {
    CacheService.getScriptCache().remove('cal_v1');
    const fresh = validate_(d, true);
    if (!fresh.ok) return json_({ ok: false, error: 'invalid', field: fresh.field, i: fresh.i, part: fresh.part });
    v.nc = fresh.nc;
    const sh = list_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS_L.length).getValues() : [];
    const now = new Date(), dayAgo = now.getTime() - 864e5, ph = v.phone.replace(/\D/g, ''), tn = todayNight_();
    let recent = 0, seen = 0, noshow = 0;
    for (const r of rows) {
      if (String(r[CL['Telefono'] - 1]).replace(/\D/g, '') !== ph) continue;
      if (ymd_(r[CL['Serata'] - 1]) === v.date && NON_BLOCCA.indexOf(r[CL['Stato'] - 1]) < 0 && !lapsed_(r[CL['Stato'] - 1], r[CL['Ricevuta il'] - 1]))
        return json_({ ok: false, error: 'dup', id: r[CL['ID'] - 1] });
      if (r[CL['Ricevuta il'] - 1] instanceof Date && r[CL['Ricevuta il'] - 1].getTime() > dayAgo) recent++;
      const st = r[CL['Stato'] - 1];
      if (st === 'No-show') noshow++;
      else if ((st === 'Entrati' || st === 'In lista') && ymd_(r[CL['Serata'] - 1]) < tn) seen++;
    }
    if (recent >= CFG.MAX_PER_PHONE_PER_DAY) return json_({ ok: false, error: 'limit' });
    const taken = {};
    rows.forEach(r => {
      if (ymd_(r[CL['Serata'] - 1]) !== v.date || NON_BLOCCA.indexOf(r[CL['Stato'] - 1]) >= 0 || lapsed_(r[CL['Stato'] - 1], r[CL['Ricevuta il'] - 1])) return;
      [String(r[CL['Telefono'] - 1])].concat(String(r[CL['Ospiti'] - 1] || '').match(/\+\d{8,15}/g) || []).forEach(x => { taken[x.replace(/\D/g, '')] = 1; });
    });
    const gi = (v.guests || []).findIndex(g => taken[g.phone.replace(/\D/g, '')]);
    if (gi >= 0) return json_({ ok: false, error: 'guestDup', i: gi });
    hist = seen || noshow ? `già venuto ${seen} ${seen === 1 ? 'volta' : 'volte'} in lista${noshow ? `, ${noshow} no-show` : ''}` : 'prima volta in lista';
    const used = nightPax_(null, rows)[v.date] || 0;                // tetto della serata: tavoli + lista
    if (used + v.people > v.nc.max) return json_({ ok: false, error: 'full', listFree: Math.max(0, v.nc.max - used) });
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
    row[CL['Stato'] - 1] = waCfg_() ? 'In verifica' : 'Da confermare';
    row[CL['WhatsApp'] - 1] = waFormula_(v, id);
    row[CL['Lingua'] - 1] = v.lang.toUpperCase();
    row[CL['Consenso marketing'] - 1] = v.marketing ? 'Sì' : 'No';
    row[CL['Ospiti'] - 1] = safe_((v.guests || []).map(g => `${g.name} | ${g.phone} | ${g.email}`).join('\n'));
    writeRow_(sh, last + 1, row);
  } finally {
    lock.releaseLock();
  }
  return json_(afterRequest_(v, id, null, hist, count));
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
  if (!validDate_(v.date)) return { ok: false, field: 'date' };
  const today = todayNight_();
  const diff = daysBetween_(today, v.date);
  if (diff < 0 || diff > CFG.MAX_AHEAD_DAYS) return { ok: false, field: 'date' };
  v.nc = nightCfg_(v.date);                                         // calendario: aperta, solo tavoli, solo lista, chiusa
  if (!v.nc.open || (list ? !v.nc.list : !v.nc.tables)) return { ok: false, field: 'date' };
  if (list) {
    if (v.date === today && nowOrd_() > ord_(CFG.LIST_SAME_DAY_UNTIL)) return { ok: false, field: 'date' };   // lista di stasera chiusa
    v.time = '';
    if (!Number.isInteger(v.people) || v.people < 1 || v.people > CFG.LIST_GROUP_MAX) return { ok: false, field: 'people' };
    // ognuno con i propri dati: chi prenota (nome, telefono, email) e gli altri in d.guests
    if (!/\S\s+\S/.test(v.name)) return { ok: false, field: 'name' };
    if (!v.email) return { ok: false, field: 'email' };
    const raw = Array.isArray(d.guests) ? d.guests.slice(0, CFG.LIST_GROUP_MAX) : [];
    if (raw.length !== v.people - 1) return { ok: false, field: 'people' };
    const seen = [v.phone.replace(/\D/g, '')];
    v.guests = [];
    for (let i = 0; i < raw.length; i++) {
      const g = raw[i] || {}, name = s(g.name, 80), phone = normPhone_(g.phone), email = s(g.email, 120).toLowerCase();
      if (!/\S\s+\S/.test(name)) return { ok: false, field: 'guest', i: i, part: 'name' };
      if (!phone || (CFG.VENUE_PHONE && phone.replace(/\D/g, '') === CFG.VENUE_PHONE.replace(/\D/g, ''))) return { ok: false, field: 'guest', i: i, part: 'phone' };
      if (seen.indexOf(phone.replace(/\D/g, '')) >= 0) return { ok: false, field: 'guest', i: i, part: 'same' };
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return { ok: false, field: 'guest', i: i, part: 'email' };
      seen.push(phone.replace(/\D/g, ''));
      v.guests.push({ name: name, phone: phone, email: email });
    }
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
function validDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + 'T12:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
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
    ? `Hi ${first}, you are on the list at Bamboo Lounge ✱ ${niceDate_(v.date, 'en')} night, ${v.people} people. Code ${id}. Your ticket with the QR code, to show at the door: ${ticketUrl_(id)} See you there! Via Alfredo Testoni 5/A, Bologna`
    : `Ciao ${first}, sei in lista al Bamboo Lounge ✱ serata di ${niceDate_(v.date, 'it')}, ${v.people} persone. Codice ${id}. Il tuo biglietto con il QR da mostrare all'ingresso: ${ticketUrl_(id)} Ti aspettiamo! Via Alfredo Testoni 5/A, Bologna`;
  const until = hhmm_(ord_(v.time) + CFG.HOLD_MIN);
  return v.lang === 'en'
    ? `Hi ${first}, your table at Bamboo Lounge is confirmed ✱ ${niceDate_(v.date, 'en')} night, arriving at ${v.time}, ${v.people} people, table until ${until}. Booking code ${id}. Your ticket with the QR code, to show at the door: ${ticketUrl_(id)} See you there! Via Alfredo Testoni 5/A, Bologna`
    : `Ciao ${first}, ti confermiamo il tavolo al Bamboo Lounge ✱ serata di ${niceDate_(v.date, 'it')}, arrivo alle ${v.time}, ${v.people} persone, tavolo fino alle ${until}. Codice ${id}. Il tuo biglietto con il QR da mostrare all'ingresso: ${ticketUrl_(id)} Ti aspettiamo! Via Alfredo Testoni 5/A, Bologna`;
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
  const lout = ['Serata', 'Persone', 'Nome', 'Telefono', 'Stato', 'Ospiti', 'Note cliente', 'Note staff', 'ID', 'Email', 'Ricevuta il'];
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
    .addItem('Pannello: soci autorizzati', 'panelAdmins')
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
    rule('=$L2="In verifica"', '#E4F1F8'),
    rule('=$L2="Confermata"', '#D7F0D9'),
    rule('=$L2="Arrivati"', '#D6E8FB'),
    rule('=$L2="In attesa"', '#EDE3F7'),
    rule('=$L2="No-show"', '#F8D0CC'),
    rule(F('=OR($L2="Rifiutata"§$L2="Annullata"§$L2="Scaduta")'), '#EEEEEE', '#999999')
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
    'Stato': 120, 'Note staff': 200, 'Gestita da': 100, 'Aggiornata il': 100, 'WhatsApp': 150, 'Lingua': 55, 'Consenso marketing': 90, 'Ospiti': 320 };
  Object.keys(wl).forEach(k => l.setColumnWidth(CL[k], wl[k]));
  l.getRange(2, CL['Ospiti'], NL).setWrap(true);
  if (!l.getFilter()) l.getRange(1, 1, l.getMaxRows(), COLS_L.length).createFilter();
  const lArea = l.getRange(2, 1, NL, COLS_L.length);
  const lRule = (f, bg, fg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setBackground(bg).setFontColor(fg || null).setRanges([lArea]).build();
  l.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(F('=AND($I2="Da confermare"§NOW()-$B2>3/24)'))
      .setBackground('#FFC98B').setBold(true).setRanges([l.getRange(2, CL['Stato'], NL, 1)]).build(),
    lRule('=$I2="Da confermare"', '#FFF1C2'),
    lRule('=$I2="In verifica"', '#E4F1F8'),
    lRule('=$I2="In lista"', '#D7F0D9'),
    lRule('=$I2="Entrati"', '#D6E8FB'),
    lRule('=$I2="No-show"', '#F8D0CC'),
    lRule(F('=OR($I2="Rifiutata"§$I2="Annullata"§$I2="Scaduta")'), '#EEEEEE', '#999999')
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
  const ql = F(`=IFERROR(QUERY(${L}!A1:P§"select D,E,F,I,P,H,J,A where C = date '"&TEXT(YEAR(B1)§"0000")&"-"&TEXT(MONTH(B1)§"00")&"-"&TEXT(DAY(B1)§"00")&"' and I <> 'Annullata' and I <> 'Rifiutata' order by E"§1)§"Nessuno in lista per questa serata")`);
  n.getRange('Q7').setFormula(ql);
  n.getRange('Q7:X7').setFontWeight('bold').setBackground(PAL.HEAD).setFontColor(PAL.HEAD_TXT);
  [60, 65, 170, 130, 120, 70, 110, 110, 220, 200, 95, 24, 70, 80, 70, 24, 65, 170, 130, 120, 260, 180, 180, 95].forEach((w, i) => n.setColumnWidth(i + 1, w));

  // pulizia fogli vuoti di default
  const def = ss.getSheetByName('Foglio1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  // --- Trigger
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['dailyReport', 'purgeOld', 'onCalendarEdit', 'refreshDashboard', 'onStatusEdit', 'pendingJobs'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1).atHour(CFG.REPORT_HOUR).inTimezone(CFG.TZ).create();
  ScriptApp.newTrigger('purgeOld').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(5).inTimezone(CFG.TZ).create();
  try { ScriptApp.newTrigger('onCalendarEdit').forSpreadsheet(CFG.EVENTS_ID).onEdit().create(); } catch (e) { console.error('trigger calendario', e); }
  ScriptApp.newTrigger('refreshDashboard').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();   // mail al cliente quando cambia lo stato
  ScriptApp.newTrigger('pendingJobs').timeBased().everyMinutes(5).create();    // richieste non confermate in tempo + mail dal pannello
  CacheService.getScriptCache().removeAll(['events_v1', 'cal_v1']);

  // --- Calendario serate (pannello) e accessi
  calSheet_();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('OWNER')) props.setProperty('OWNER', Session.getEffectiveUser().getEmail());
  signKey_();

  // --- Dashboard e Clienti
  refreshDashboard();
  const dash = ss.getSheetByName(SH.DASH);
  if (dash) { ss.setActiveSheet(dash); ss.moveActiveSheet(1); }

  try { SpreadsheetApp.getUi().alert('Setup completato. Ora: Distribuisci > Nuova distribuzione > App web (vedi README).'); } catch (e) { /* lanciato dall'editor */ }
}

/** Cancella le prenotazioni più vecchie di RETENTION_DAYS (dalla data della serata). */
function privacyRetentionRows_(sheet, dateColumn, from) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, dateColumn, sheet.getLastRow() - 1, 1).getValues();
  return values.flatMap((r, i) => r[0] instanceof Date &&
    daysBetween_(ymd_(r[0]), from) > CFG.RETENTION_DAYS ? [i + 2] : []);
}

/** Verifica senza cancellare o esporre dati personali. Eseguire dall'editor del progetto attivo. */
function privacyRetentionAudit_() {
  const sh = book_(), ls = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST);
  const from = todayNight_();
  return {date:from, retentionDays:CFG.RETENTION_DAYS,
    tables:privacyRetentionRows_(sh,C['Serata'],from).length,
    lists:privacyRetentionRows_(ls,CL['Serata'],from).length,
    retentionTriggers:ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='purgeOld').length};
}

function purgeOld() {
  const lock=LockService.getScriptLock();
  lock.waitLock(15000);
  let removed=0;
  try {
    const sh=book_(), ls=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.LIST);
    const from=todayNight_();
    [[sh,C['Serata']],[ls,CL['Serata']]].forEach(([sheet,col])=>{
      const rows=privacyRetentionRows_(sheet,col,from);
      if(!rows.length)return;
      withoutFilter_(sheet,()=>{
        rows.slice().reverse().forEach(row=>{sheet.deleteRow(row);removed++;});
      });
    });
    const left=sh.getLastRow()>1?new Set(sh.getRange(2,1,sh.getLastRow()-1,1).getValues().map(r=>String(r[0]))):new Set();
    if(ls&&ls.getLastRow()>1)ls.getRange(2,1,ls.getLastRow()-1,1).getValues().forEach(r=>left.add(String(r[0])));
    const props=PropertiesService.getScriptProperties();
    props.getKeys().filter(k=>(k.indexOf('mail:')===0&&!left.has(k.slice(5)))||(k.indexOf('wat:')===0&&!left.has(k.slice(4)))).forEach(k=>props.deleteProperty(k));
  } finally {lock.releaseLock();}
  // Rigenera l'anagrafica derivata, evitando che resti una copia delle righe scadute.
  if(removed)refreshDashboard();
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
    cache.put('events_v1', JSON.stringify(out), 300);      // in cache solo se letto: chi non ha accesso al calendario non lo svuota per tutti
  } catch (err) { console.error('events', err); }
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
      occ: String(g('Occasione')).trim(), status: lapsed_(g('Stato'), recv) ? 'Scaduta' : String(g('Stato')).trim(), lang: String(g('Lingua')).trim().toUpperCase(),
      mkt: String(g('Consenso marketing')).trim() === 'Sì', recv: recv instanceof Date ? ymd_(recv) : '',
      notes: String(g('Note cliente')).replace(/^'/, '').trim(), staff: String(g('Note staff')).replace(/^'/, '').trim(), table: String(g('Tavolo')).trim()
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
      email: String(g('Email')).trim().toLowerCase(), occ: '', status: lapsed_(g('Stato'), recv) ? 'Scaduta' : String(g('Stato')).trim(), lang: String(g('Lingua')).trim().toUpperCase(),
      mkt: String(g('Consenso marketing')).trim() === 'Sì', recv: recv instanceof Date ? ymd_(recv) : '', list: true,
      notes: String(g('Note cliente')).replace(/^'/, '').trim(), staff: String(g('Note staff')).replace(/^'/, '').trim(), table: '',
      guests: String(g('Ospiti') || '').replace(/^'/, '').split('\n').map(x => x.split('|').map(y => y.trim())).filter(x => x[0]).map(x => ({ name: x[0], phone: x[1] || '', email: x[2] || '' }))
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
function dashData_(books, tn, ev, lists, cal) {
  cal = cal || {};
  books = books.filter(b => !isExt_(ev, b.date));                  // le serate di altri organizzatori non le gestiamo
  lists = (lists || []).filter(b => !isExt_(ev, b.date));
  const listBy = {};
  lists.filter(listOcc_).forEach(b => { listBy[b.date] = (listBy[b.date] || 0) + b.people; });
  const byDate = {};
  books.forEach(b => { (byDate[b.date] = byDate[b.date] || []).push(b); });
  const occOf = d => (byDate[d] || []).filter(occupies_);
  const peakOf = d => peak_(occOf(d).filter(b => b.ord != null).map(b => [b.ord, b.people]));
  const sum = arr => arr.reduce((s, b) => s + b.people, 0);
  const open = d => nightCfg_(d, cal, ev).open;

  // 1. prossime 14 serate aperte
  const next = [];
  for (let i = 0; next.length < 14 && i < 40; i++) {
    const d = addDays_(tn, i);
    if (!open(d)) continue;
    const bs = occOf(d), p = peakOf(d).peak;
    next.push([short_(d), evName_(ev, d), bs.length, sum(bs),
      sum(bs.filter(b => b.status === 'Confermata' || b.status === 'Arrivati')), sum(bs.filter(b => b.status === 'Da confermare')),
      p, capOf_(cal, d) - p, listBy[d] || 0, maxOf_(cal, d) - sum(bs) - (listBy[d] || 0)]);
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
  let cal = {}; try { cal = calendar_(); } catch (e) { /* calendario non ancora creato */ }
  drawDashboard_(ss, dashData_(books, todayNight_(), ev, lists, cal));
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
  guard_();
  date = String(date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { free: {} };
  const list = readBook_().filter(b => b.date === date && occupies_(b) && b.ord != null).map(b => [b.ord, b.people]);
  let ev = {};
  try { ev = events_(); } catch (e) { /* il calendario è facoltativo */ }
  const nc = nightCfg_(date, null, ev), listFree = nightFree_(nightPax_(), date, nc.max);   // tetto della serata: tavoli + lista
  return { free: capMap_(freeMap_(list, nc.cap), listFree), listFree: listFree, listMax: nc.max, cap: nc.cap, event: nc.ev || evName_(ev, date),
    closed: !nc.open, tables: nc.tables, list: nc.list, ext: !nc.set && isExt_(ev, date) };
}

/** Salva una prenotazione presa al telefono o di persona. force = salva anche oltre la capienza. */
function manualAdd(d, force) {
  guard_();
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
  let added;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = book_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS.length).getValues() : [];
    const times = last > 1 ? sh.getRange(2, C['Orario'], last - 1, 1).getDisplayValues() : [];
    const nc = nightCfg_(v.date);
    if (!nc.tables && !force)
      return { ok: false, full: true, free: 0, msg: nc.open ? 'Dal calendario questa serata è solo lista: i tavoli sono chiusi.' : 'Dal calendario questa serata è chiusa.' };
    const free = freeAt_(seatsOf_(rows, times, v.date)[v.date] || [], ord_(v.time), nc.cap), left = nightFree_(nightPax_(rows), v.date, nc.max);
    if (free < v.people && !force)
      return { ok: false, full: true, free: free, msg: `Alle ${v.time} restano ${free} posti su ${nc.cap} per i ${CFG.HOLD_MIN} minuti successivi.` };
    if (left < v.people && !force)
      return { ok: false, full: true, free: left, msg: `Nella serata restano ${left} posti su ${nc.max} tra tavoli e lista.` };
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
    added = { ok: true, id: id, seats: nc.cap - free + v.people, night: nc.max - left + v.people };
  } finally {
    lock.releaseLock();
  }
  if (v.phone && TICKET_OK.indexOf(v.stato) >= 0) queueMail_(added.id, v.stato);   // biglietto su WhatsApp, se attivo
  return added;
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
  let added;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = list_(), last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, COLS_L.length).getValues() : [];
    const nc = nightCfg_(v.date), max = nc.max, free = nightFree_(nightPax_(null, rows), v.date, max), used = max - free;   // tetto della serata: tavoli + lista
    if (!nc.list && !force)
      return { ok: false, full: true, free: 0, msg: nc.open ? 'Dal calendario questa serata è solo tavoli: la lista è chiusa.' : 'Dal calendario questa serata è chiusa.' };
    if (free < v.people && !force) return { ok: false, full: true, free: free, msg: `Nella serata restano ${free} posti su ${max} tra tavoli e lista.` };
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
    added = { ok: true, id: id, night: used + v.people };
  } finally {
    lock.releaseLock();
  }
  if (v.phone && TICKET_OK.indexOf(v.stato) >= 0) queueMail_(added.id, v.stato);   // biglietto su WhatsApp, se attivo
  return added;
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

/* ============================ PANNELLO WEB ============================ *
 * Distribuzione a parte, ferma su una versione con SURFACE = 'pannello': "Esegui come: utente che accede", "Chi ha
 * accesso: chiunque abbia un account Google". Link: il suo .../exec, senza parametri. Entrano il proprietario e gli indirizzi in ADMINS
 * (menu Bamboo > Pannello: soci autorizzati): la verifica in due passaggi è quella dell'account Google.
 * I soci devono avere il foglio condiviso in modifica. Le mail ai clienti partono dalla coda, con l'account del proprietario.
 */
function owner_() { return String(PropertiesService.getScriptProperties().getProperty('OWNER') || '').toLowerCase(); }
function admins_() {
  const list = String(PropertiesService.getScriptProperties().getProperty('ADMINS') || '').split(/[,;\s]+/).map(x => x.trim().toLowerCase()).filter(Boolean);
  return owner_() ? list.concat([owner_()]) : list;
}
function me_() { try { return String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { return ''; } }
function guard_() {
  const m = me_();
  if (!m || admins_().indexOf(m) < 0) throw new Error('Accesso non autorizzato' + (m ? ' per ' + m : ''));
  return m;
}
/** Funzioni del solo pannello: fuori dalla sua distribuzione non rispondono a nessuno. */
function pguard_() {
  if (SURFACE !== 'pannello') throw new Error('Accesso non autorizzato');
  return guard_();
}
/** La pagina del pannello si costruisce solo per chi è autorizzato: agli altri arriva un avviso, senza accesso alle funzioni. */
function panelPage_(q) {
  const m = me_(), ok = m && admins_().indexOf(m) >= 0, code = String((q && q.t) || '').toUpperCase().match(/[BLM]\d{4}-[A-Z0-9]{3}/);
  return HtmlService.createHtmlOutput(ok ? panelHtml_(code ? code[0] : '') : deniedHtml_(m)).setTitle('Bamboo · Pannello')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}
function deniedHtml_(m) {
  return '<!doctype html><html lang="it"><head><meta charset="utf-8"><style>body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;background:#F7F1E6;color:#0E4552;font:16px/1.5 Helvetica,Arial,sans-serif;padding:24px;text-align:center}p{max-width:380px}</style></head><body><div>'
    + '<p style="font-size:22px;margin:0 0 10px">Accesso non autorizzato</p>'
    + '<p>' + (m ? 'L\'account ' + esc_(m) + ' non è tra i soci autorizzati.' : 'Accedi con il tuo account Google per entrare.') + ' Chiedi al proprietario del foglio di aggiungerti dal menu Bamboo.</p></div></body></html>';
}
/** Menu del foglio: il proprietario sceglie chi entra nel pannello. */
function panelAdmins() {
  const ui = SpreadsheetApp.getUi(), p = PropertiesService.getScriptProperties();
  if (!owner_()) p.setProperty('OWNER', Session.getEffectiveUser().getEmail());
  if (me_() && me_() !== owner_()) { ui.alert('Solo il proprietario del foglio può cambiare gli accessi.'); return; }
  const url = p.getProperty('PANEL_URL') || '(link della distribuzione "Pannello")';
  const a = ui.prompt('Soci autorizzati al pannello', 'Indirizzi Google separati da virgola (tu entri sempre).\n\nAttuali: ' + (p.getProperty('ADMINS') || 'nessuno') + '\n\nPannello: ' + url, ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const list = a.getResponseText().split(/[,;\s]+/).map(x => x.trim().toLowerCase()).filter(x => /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(x));
  p.setProperty('ADMINS', list.join(','));
  ui.alert('Accessi aggiornati', (list.length ? list.join(', ') : 'Nessun socio') + '. Condividi il foglio con loro in modifica, altrimenti il pannello non legge le prenotazioni.', ui.ButtonSet.OK);
}

function panelInit() {
  const m = pguard_();
  return { me: m, today: todayNight_(), wa: !!waCfg_(), verifyMin: CFG.VERIFY_MIN, pair: CFG.PAGE_URL + 'biglietto.html?staff=' + staffToken_(m) };
}
const panelPub_ = b => {
  const phone = b.phoneRaw.replace(/^'/, ''), ok = TICKET_OK.indexOf(b.status) >= 0, name = b.name.replace(/^'/, '');
  const v = { name: name, kind: b.list ? 'list' : 'table', date: b.date, time: b.time, people: b.people, lang: b.lang === 'EN' ? 'en' : 'it', phone: phone };
  return { id: b.id, kind: v.kind, date: b.date, time: b.time, people: b.people, name: name, phone: phone, status: b.status, notes: b.notes || '',
    staff: b.staff || '', table: b.table || '', guests: b.guests || [], tk: ticketUrl_(b.id),
    wa: /^\+\d{8,15}$/.test(phone) ? (ok ? waUrl_(v, b.id) : 'https://wa.me/' + phone.slice(1)) : '' };
};

/** Tutto della serata: impostazioni, contatori, tavoli e lista. */
function panelNight(date) {
  pguard_();
  date = /^\d{4}-\d{2}-\d{2}$/.test(String(date || '')) ? String(date) : todayNight_();
  let ev = {}; try { ev = events_(); } catch (e) { /* facoltativo */ }
  const nc = nightCfg_(date, null, ev), name = nc.ev || evName_(ev, date);
  const books = readBook_().filter(b => b.date === date), lists = readList_().filter(b => b.date === date);
  const sum = a => a.reduce((x, b) => x + b.people, 0), occT = books.filter(occupies_), occL = lists.filter(listOcc_);
  const pk = peak_(occT.filter(b => b.ord != null).map(b => [b.ord, b.people]));
  books.sort((a, b) => ((a.ord || 9999) - (b.ord || 9999)) || a.name.localeCompare(b.name));
  lists.sort((a, b) => a.name.localeCompare(b.name));
  return { date: date, today: todayNight_(), nice: niceDate_(date, 'it'), cfg: nc, event: name === NOEVENT ? '' : name,
    peak: pk.peak, peakAt: pk.at, tablePax: sum(occT), listPax: sum(occL), nightPax: sum(occT) + sum(occL),
    tables: books.map(panelPub_), list: lists.map(panelPub_) };
}

/** Cambia lo stato (Confermata, Arrivati, Entrati, No-show, Annullata...). La mail al cliente, se serve, va in coda. */
function panelSetStatus(id, st) {
  const m = pguard_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let date;
  try {
    const hit = findById_(id);
    if (!hit) throw new Error('Codice non trovato: ' + id);
    if ((hit.list ? STATI_L : STATI).indexOf(st) < 0) throw new Error('Stato non valido: ' + st);
    setStatus_(hit, st, m.split('@')[0]);
    date = ymd_(hit.r[hit.M['Serata'] - 1]);
  } finally {
    lock.releaseLock();
  }
  if (CFG.MAIL_CLIENT[st]) queueMail_(String(id).toUpperCase(), st);
  return panelNight(date);
}

/** Ingresso: codice intero, ultime 3 lettere (stasera) o nome (stasera). */
function panelFind(q) {
  pguard_();
  q = String(q || '').trim();
  if (q.length < 2) return [];
  const tn = todayNight_(), Q = q.toUpperCase().replace(/\s/g, ''), low = q.toLowerCase();
  return readBook_().concat(readList_()).filter(b => b.id.toUpperCase() === Q
    || (b.date === tn && Q.length === 3 && b.id.toUpperCase().slice(-4) === '-' + Q)
    || (b.date === tn && low.length >= 3 && [b.name].concat((b.guests || []).map(g => g.name)).some(n => n.toLowerCase().indexOf(low) >= 0)))
    .sort((a, b) => (a.date === tn ? 0 : 1) - (b.date === tn ? 0 : 1) || a.name.localeCompare(b.name))
    .slice(0, 20).map(b => Object.assign(panelPub_(b), { nice: niceDate_(b.date, 'it'), tonight: b.date === tn }));
}

/** Mese del calendario: come va ogni serata e quante persone ha già. */
function panelMonth(ym) {
  pguard_();
  if (!/^\d{4}-\d{2}$/.test(String(ym || ''))) ym = todayNight_().slice(0, 7);
  const cal = calendar_(), pax = nightPax_();
  let ev = {}; try { ev = events_(); } catch (e) { /* facoltativo */ }
  const y = Number(ym.slice(0, 4)), mo = Number(ym.slice(5, 7)), n = new Date(Date.UTC(y, mo, 0)).getUTCDate(), days = [];
  for (let i = 1; i <= n; i++) {
    const d = ym + '-' + ('0' + i).slice(-2), c = nightCfg_(d, cal, ev), name = c.ev || evName_(ev, d), k = cal[d] || {};
    days.push({ d: d, wd: wday_(d), s: c.s, open: c.open, tables: c.tables, list: c.list, ev: name === NOEVENT ? '' : name, evSet: k.ev || '',
      cap: c.cap, max: c.max, capSet: k.cap != null ? k.cap : null, maxSet: k.max != null ? k.max : null, pax: pax[d] || 0, set: c.set, ext: !c.set && isExt_(ev, d) });
  }
  return { ym: ym, today: todayNight_(), days: days, defCap: CFG.CAPACITY, defMax: CFG.NIGHT_MAX, closedWd: CFG.CLOSED_WEEKDAYS };
}

/** Salva una serata del calendario. Tutto vuoto = torna alle impostazioni predefinite. */
function panelSaveDay(o) {
  const m = pguard_();
  o = o || {};
  const d = String(o.date || '');
  if (!validDate_(d)) throw new Error('Data non valida');
  const s = STATI_K.indexOf(o.s) >= 0 ? o.s : '', ev = String(o.ev || '').trim().slice(0, 60);
  const num = x => (x === '' || x == null) ? '' : (isFinite(Number(x)) && Number(x) >= 0 && Number(x) <= 1000 ? Math.round(Number(x)) : null);
  const cap = num(o.cap), max = num(o.max);
  if (cap === null || max === null) throw new Error('Coperti e tetto: numeri da 0 a 1000');
  const reset = !s && !ev && cap === '' && max === '';
  const sh = calSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    withoutFilter_(sh, () => {
      const last = sh.getLastRow(), i = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().findIndex(r => ymd_(r[0]) === d) : -1;
      if (reset) { if (i >= 0) sh.deleteRow(i + 2); return; }
      sh.getRange(i >= 0 ? i + 2 : last + 1, 1, 1, COLS_K.length).setValues([[Utilities.parseDate(d, CFG.TZ, 'yyyy-MM-dd'), s, safe_(ev), cap, max, '', new Date(), m.split('@')[0]]]);
    });
    CacheService.getScriptCache().remove('cal_v1');
  } finally {
    lock.releaseLock();
  }
  return panelMonth(d.slice(0, 7));
}

/** HTML del pannello (sorgente leggibile: apps-script/pannello.html). */
function panelHtml_(open) {
  const conf = { slots: CFG.SLOTS, cap: CFG.CAPACITY, max: CFG.NIGHT_MAX, closedWd: CFG.CLOSED_WEEKDAYS, open: open || '' };
  return PANEL_HTML.replace('__CONF__', JSON.stringify(conf));
}
const PANEL_HTML = String.raw`<!doctype html>
<html lang="it">
<head>
<meta charset="utf-8">
<base target="_blank">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Archivo:wght@400..900&display=swap">
<style>
/* Pannello Bamboo: la console petrolio sullo sfondo avorio, stesso linguaggio della pagina. Una mano sola, pollice sulla barra in basso. */
:root{--petrol:#551417;--petrol-d:#2C0D0E;--ivory:#F4EAD6;--paper:#F3EBDD;--card:#FFFCF7;--ink:#551417;--mut:#6E5650;--sky:#E8B46C;
 --line:rgba(85,20,23,.16);--line2:rgba(85,20,23,.38);--soft:rgba(85,20,23,.05);--err:#B3261E;--ok:#1F6B45;--warn:#8A5A00;--r:14px;
 --sans:"Archivo","Helvetica Neue",Helvetica,Arial,sans-serif}
*{box-sizing:border-box;min-width:0}
html,body{margin:0;background:var(--paper);color:var(--ink);font:400 15px/1.45 var(--sans);-webkit-font-smoothing:antialiased;-webkit-tap-highlight-color:transparent}
button,input,select,textarea{font:inherit;color:inherit}
button{cursor:pointer;touch-action:manipulation;-webkit-user-select:none;user-select:none}
:focus-visible{outline:2px solid var(--petrol);outline-offset:2px}
[hidden]{display:none!important}
.wrap{max-width:560px;margin:0 auto;padding:0 16px}
.top{position:sticky;top:0;z-index:5;background:var(--petrol);color:var(--ivory)}
.top .wrap{display:flex;align-items:center;justify-content:space-between;min-height:52px}
.top b{font-weight:700;letter-spacing:.08em;text-transform:uppercase;font-size:13px}
.top span{font-size:12px;color:rgba(244,234,214,.78);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:60%}
main.wrap{padding:18px 16px calc(96px + env(safe-area-inset-bottom,0px))}   /* main.wrap: .wrap da solo azzerava sopra e sotto e il fondo finiva sotto il menu */
h1{font:600 28px/1 var(--sans);letter-spacing:-.015em;text-transform:uppercase;margin:0;text-align:center}
.sub{color:var(--mut);font-size:14px;text-align:center;margin:6px 0 0}
.chip{display:inline-block;font-size:12px;font-weight:600;padding:3px 9px;border-radius:999px;border:1px solid var(--line2);vertical-align:1px}
.chip.c{background:var(--soft);color:var(--mut);border-color:transparent}
.nav{display:grid;grid-template-columns:44px 1fr 44px;align-items:center;gap:8px}
.icon{width:44px;height:44px;border:1px solid var(--line);border-radius:var(--r);background:var(--card);font-size:18px;line-height:1}
.linkbtn{background:none;border:0;color:var(--ink);font-weight:600;text-decoration:underline;text-underline-offset:3px;padding:6px 4px;min-height:36px}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:18px 0 14px}
.stat{background:var(--card);border:1px solid var(--line);border-radius:var(--r);padding:10px 12px}
.stat small{display:block;font-size:12px;color:var(--mut)}
.stat b{display:block;font-size:24px;font-weight:600;letter-spacing:-.02em;font-variant-numeric:tabular-nums;margin-top:2px}
.stat b i{font-style:normal;font-size:14px;font-weight:500;color:var(--mut)}
.stat.full{border-color:var(--err)}
.seg{display:grid;grid-auto-flow:column;grid-auto-columns:1fr;gap:4px;padding:4px;background:var(--soft);border-radius:var(--r)}
.seg button{border:0;background:none;border-radius:9px;min-height:40px;font-weight:600;color:var(--mut)}
.seg button[aria-pressed=true]{background:var(--card);color:var(--ink);box-shadow:0 0 0 1.5px var(--line)}
.rows{list-style:none;margin:12px 0 0;padding:0;display:grid;gap:8px}
.row{display:grid;grid-template-columns:54px 1fr auto;gap:2px 12px;align-items:center;width:100%;text-align:left;background:var(--card);border:1px solid var(--line);border-radius:var(--r);padding:12px 14px}
.row .t{font-weight:600;font-variant-numeric:tabular-nums}
.row .n{font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.row .m{grid-column:2/4;font-size:13px;color:var(--mut);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.row.off{opacity:.5}
.st{font-size:12px;font-weight:600;padding:3px 9px;border-radius:999px;white-space:nowrap;background:var(--soft)}
.st.k-ok{background:#DCEFE2;color:var(--ok)}.st.k-in{background:#DCE9F6;color:#1D4F7A}.st.k-wait{background:#FBEFD2;color:var(--warn)}.st.k-ver{background:#E4F1F8;color:#24627A}.st.k-no{background:#F8D9D5;color:var(--err)}.st.k-off{background:#ECECEC;color:#777}
.empty{text-align:center;color:var(--mut);padding:28px 0}
.field{display:block;margin-top:12px}
.field>span{display:block;font-size:13px;font-weight:500;color:var(--mut);margin:0 0 6px 2px}
.field input,.field select,.field textarea{display:block;width:100%;min-height:48px;padding:0 14px;background:var(--card);border:1px solid var(--line);border-radius:var(--r);font-size:16px}
.field textarea{min-height:76px;padding:12px 14px}
.field input:focus,.field select:focus,.field textarea:focus{outline:none;border-color:var(--petrol)}
.two{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.btn{display:flex;align-items:center;justify-content:center;width:100%;min-height:52px;border-radius:var(--r);border:1px solid var(--petrol);background:var(--petrol);color:var(--ivory);font-weight:600;font-size:13px;letter-spacing:.1em;text-transform:uppercase;margin-top:16px}
.btn.ghost{background:transparent;color:var(--petrol)}
.btn:disabled{opacity:.5}
.search{display:grid;grid-template-columns:1fr auto;gap:8px;margin-top:16px}
.search input{min-height:52px;padding:0 14px;border:1px solid var(--line);border-radius:var(--r);background:var(--card);font-size:18px}
.search input:focus{outline:none;border-color:var(--petrol)}
.search button{min-width:96px;border-radius:var(--r);border:0;background:var(--petrol);color:var(--ivory);font-weight:600}
.card{background:var(--card);border:1px solid var(--line);border-radius:var(--r);padding:14px;margin-top:10px}
.card h3{margin:0;font-size:18px;font-weight:600}
.card p{margin:4px 0 0;color:var(--mut);font-size:14px}
.card .btn{margin-top:12px}
.week{display:grid;grid-template-columns:repeat(7,1fr);gap:4px;margin-top:16px;font-size:12px;color:var(--mut);text-align:center}
.grid{display:grid;grid-template-columns:repeat(7,1fr);gap:4px;margin-top:6px}
.day{position:relative;min-height:62px;border:1px solid var(--line);border-radius:10px;background:var(--card);padding:5px 4px 4px;text-align:left;display:flex;flex-direction:column;gap:2px;overflow:hidden}
.day b{font-size:14px;font-weight:600;font-variant-numeric:tabular-nums}
.day i{font-style:normal;font-size:10.5px;line-height:1.15;color:var(--mut);overflow:hidden;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}
.day em{font-style:normal;font-size:10px;color:var(--mut);margin-top:auto;font-variant-numeric:tabular-nums}
.day.closed{background:transparent;border-style:dashed;color:var(--mut)}
.day.part::after{content:"";position:absolute;top:6px;right:6px;width:7px;height:7px;border-radius:50%;background:#C98A00}
.day.set b{text-decoration:underline;text-underline-offset:3px}
.day.today{border-color:var(--petrol)}
.day[aria-pressed=true]{background:var(--petrol);border-color:var(--petrol);color:var(--ivory)}
.day[aria-pressed=true] i,.day[aria-pressed=true] em{color:rgba(244,234,214,.75)}
.day.pad{visibility:hidden}
.legend{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:12px;color:var(--mut);margin-top:10px}
.editor{margin-top:16px;padding:16px;border-radius:var(--r);background:var(--card);border:1px solid var(--line)}
.editor h2{margin:0 0 4px;font:600 18px/1.3 var(--sans)}
.editor .hint{font-size:13px;color:var(--mut);margin:0 0 12px}
.tabs{position:fixed;left:0;right:0;bottom:0;z-index:6;background:var(--petrol);padding-bottom:env(safe-area-inset-bottom,0px)}
.tabs .wrap{display:grid;grid-template-columns:repeat(4,1fr)}
.tabs button{border:0;background:none;min-height:60px;font-size:12px;font-weight:500;letter-spacing:.08em;text-transform:uppercase;color:rgba(244,234,214,.7);border-top:2px solid transparent}
.tabs button[aria-selected=true]{color:var(--ivory);border-top-color:var(--sky)}
.sheet{position:fixed;inset:0;z-index:10;background:rgba(10,40,48,.45);display:flex;align-items:flex-end;justify-content:center}
.sheet>div{width:100%;max-width:560px;background:var(--paper);border-radius:16px 16px 0 0;padding:18px 16px calc(20px + env(safe-area-inset-bottom,0px));max-height:88vh;overflow:auto}
.sheet h2{margin:0;font:600 20px/1.25 var(--sans)}
.sheet .meta{color:var(--mut);margin:4px 0 0}
.sheet .note{background:var(--soft);border-radius:10px;padding:10px 12px;margin-top:10px;font-size:14px;white-space:pre-wrap}
.acts{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:14px}
.acts button{min-height:48px;border-radius:var(--r);border:1px solid var(--line);background:var(--card);font-weight:600}
.acts button.main{grid-column:1/3;background:var(--petrol);border-color:var(--petrol);color:var(--ivory)}
.acts button[aria-current=true]{border-color:var(--petrol);box-shadow:inset 0 0 0 1px var(--petrol)}
.contact{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:12px}
.contact a{display:flex;align-items:center;justify-content:center;min-height:44px;border-radius:var(--r);border:1px solid var(--line);text-decoration:none;font-weight:600;color:var(--ink);background:var(--card)}
.contact a.tk{grid-column:1/-1;background:#1F7A4D;border-color:#1F7A4D;color:#fff}
.contact a.tk2{grid-column:1/-1}
.nw{white-space:nowrap}
.pair{margin-top:28px;padding-top:18px;border-top:1px solid var(--line);text-align:center}
.pair a{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:0 16px;border:1px solid var(--petrol);border-radius:var(--r);color:var(--ink);font-weight:600;text-decoration:none}
.pair .sub{margin:10px auto 0;max-width:32ch}
.card .btn.ns{margin-top:10px;min-height:44px}
.toast{position:fixed;left:50%;bottom:calc(76px + env(safe-area-inset-bottom,0px));transform:translateX(-50%);z-index:20;background:var(--petrol);color:var(--ivory);padding:10px 16px;border-radius:999px;font-size:14px;max-width:90vw;opacity:0;pointer-events:none;transition:opacity .2s}
.toast.on{opacity:1}
.toast.bad{background:var(--err)}
.busy{position:fixed;top:0;left:0;right:0;height:2px;z-index:30;background:linear-gradient(90deg,transparent,var(--petrol),transparent);background-size:50% 100%;animation:b 1s linear infinite}
@keyframes b{from{background-position:-50% 0}to{background-position:150% 0}}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}

/* Bamboo operator UI */
h1{font-weight:800;letter-spacing:-.025em}.top,.tabs{background:#2C0D0E}.tabs button{letter-spacing:.025em;font-weight:600}.stat b{font-weight:800}.seg button,.linkbtn{min-height:44px}.sheet>div{max-height:88dvh}.row .n{white-space:normal;overflow-wrap:anywhere}
@media(min-width:760px){main.wrap{max-width:760px}.day{min-height:86px}}
</style>
</head>
<body>
<div class="busy" id="busy" hidden></div>
<header class="top"><div class="wrap"><b>Bamboo</b><span id="me"></span></div></header>

<main class="wrap">
 <!-- SERATA -->
 <section id="v-sera">
  <div class="nav">
   <button class="icon" id="prev" aria-label="Serata precedente">‹</button>
   <h1 id="nTitle">Carico…</h1>
   <button class="icon" id="next" aria-label="Serata successiva">›</button>
  </div>
  <p class="sub" id="nSub"></p>
  <div class="stats">
   <div class="stat" id="sT"><small>Tavoli, picco</small><b>–</b></div>
   <div class="stat" id="sN"><small>Serata</small><b>–</b></div>
   <div class="stat" id="sL"><small>Lista</small><b>–</b></div>
  </div>
  <div class="seg" id="kind"><button data-k="table" aria-pressed="true">Tavoli</button><button data-k="list" aria-pressed="false">Lista</button></div>
  <ul class="rows" id="rows"><li class="empty">Carico la serata…</li></ul>
  <p class="sub"><button class="linkbtn" id="todayBtn" hidden>Torna a stasera</button></p>
 </section>

 <!-- INGRESSO -->
 <section id="v-porta" hidden>
  <h1>Ingresso</h1>
  <p class="sub">Codice, ultime tre lettere, nome o link del biglietto</p>
  <form class="search" id="findF"><input id="q" autocomplete="off" autocapitalize="characters" placeholder="K7Q" enterkeyhint="search"><button type="submit">Cerca</button></form>
  <div id="found"></div>
  <div class="pair">
   <a id="pairLink" href="#" target="_blank" rel="noopener" hidden>Abilita questo telefono alla porta</a>
   <p class="sub">Una volta sola per telefono. Poi, inquadrando il QR di un biglietto con la fotocamera, la prenotazione si apre qui.</p>
  </div>
 </section>

 <!-- CALENDARIO -->
 <section id="v-cal" hidden>
  <div class="nav">
   <button class="icon" id="mPrev" aria-label="Mese precedente">‹</button>
   <h1 id="mTitle">Calendario</h1>
   <button class="icon" id="mNext" aria-label="Mese successivo">›</button>
  </div>
  <div class="week"><span>L</span><span>M</span><span>M</span><span>G</span><span>V</span><span>S</span><span>D</span></div>
  <div class="grid" id="grid"></div>
  <div class="legend"><span>Bordo tratteggiato: chiusa</span><span>Punto: solo tavoli o solo lista</span><span>Numero sottolineato: impostata a mano</span></div>
  <div class="editor" id="ed" hidden>
   <h2 id="edTitle"></h2>
   <p class="hint" id="edHint"></p>
   <div class="seg" id="edState"><button data-s="Aperta">Aperta</button><button data-s="Solo tavoli">Solo tavoli</button><button data-s="Solo lista">Solo lista</button><button data-s="Chiusa">Chiusa</button></div>
   <label class="field"><span>Evento</span><input id="edEv" maxlength="60" placeholder="Nome della serata"></label>
   <div class="two">
    <label class="field"><span>Coperti ai tavoli</span><input id="edCap" type="number" inputmode="numeric" min="0" max="1000"></label>
    <label class="field"><span>Tetto serata</span><input id="edMax" type="number" inputmode="numeric" min="0" max="1000"></label>
   </div>
   <button class="btn" id="edSave">Salva serata</button>
   <button class="btn ghost" id="edReset">Ripristina predefinito</button>
  </div>
 </section>

 <!-- NUOVA -->
 <section id="v-nuova" hidden>
  <h1>Nuova</h1>
  <p class="sub">Prenotazione o lista presa al telefono o alla porta</p>
  <div class="seg" id="nKind" style="margin-top:16px"><button data-k="table" aria-pressed="true">Tavolo</button><button data-k="list" aria-pressed="false">Lista dopo cena</button></div>
  <label class="field"><span>Serata</span><input id="nDate" type="date"></label>
  <p class="sub" id="nInfo" style="text-align:left;margin:6px 2px 0"></p>
  <div class="two">
   <label class="field" id="nTimeBox"><span>Orario</span><select id="nTime"></select></label>
   <label class="field"><span>Persone</span><input id="nPeople" type="number" inputmode="numeric" min="1" max="500" value="2"></label>
  </div>
  <label class="field"><span>Nome</span><input id="nName" maxlength="80" autocomplete="off"></label>
  <label class="field"><span>Telefono (facoltativo)</span><input id="nPhone" type="tel" placeholder="+39 333 123 4567" autocomplete="off"></label>
  <label class="field"><span>Note</span><input id="nNotes" maxlength="500" autocomplete="off"></label>
  <label class="field"><span>Stato</span><select id="nStato"></select></label>
  <button class="btn" id="nSave">Salva</button>
 </section>
</main>

<nav class="tabs" role="tablist"><div class="wrap">
 <button role="tab" data-v="sera" aria-selected="true">Serata</button>
 <button role="tab" data-v="porta" aria-selected="false">Ingresso</button>
 <button role="tab" data-v="cal" aria-selected="false">Calendario</button>
 <button role="tab" data-v="nuova" aria-selected="false">Nuova</button>
</div></nav>

<div class="sheet" id="sheet" hidden><div role="dialog" aria-modal="true" aria-labelledby="shName">
 <h2 id="shName"></h2>
 <p class="meta" id="shMeta"></p>
 <div class="contact" id="shContact"></div>
 <div class="note" id="shNote" hidden></div>
 <div class="acts" id="shActs"></div>
 <button class="btn ghost" id="shClose">Chiudi</button>
</div></div>
<div class="toast" id="toast" role="status"></div>

<script>
var CONF = __CONF__;
var S = { view: 'sera', date: null, today: null, kind: 'table', night: null, ym: null, month: null, sel: null, nKind: 'table', info: {} };
var MESI = ['gennaio','febbraio','marzo','aprile','maggio','giugno','luglio','agosto','settembre','ottobre','novembre','dicembre'];
var GIORNI = ['domenica','lunedì','martedì','mercoledì','giovedì','venerdì','sabato'];
var ACT = {
 table: { main: 'Arrivati', more: ['Confermata', 'No-show', 'Annullata', 'Rifiutata', 'Da confermare'] },
 list: { main: 'Entrati', more: ['In lista', 'No-show', 'Annullata', 'Rifiutata', 'Da confermare'] }
};
var KIND = { 'Confermata': 'ok', 'In lista': 'ok', 'Arrivati': 'in', 'Entrati': 'in', 'Da confermare': 'wait', 'In verifica': 'ver', 'No-show': 'no',
 'Annullata': 'off', 'Rifiutata': 'off', 'Scaduta': 'off', 'In attesa': 'wait' };
var OFF = ['Annullata', 'Rifiutata', 'Scaduta', 'In attesa', 'No-show'];
var TICKET = ['Confermata', 'In lista'];

function $(id) { return document.getElementById(id); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function cap(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
function pad(n) { return (n < 10 ? '0' : '') + n; }
function fromIso(d) { var x = d.split('-'); return new Date(Date.UTC(+x[0], +x[1] - 1, +x[2], 12)); }
function iso(dt) { return dt.getUTCFullYear() + '-' + pad(dt.getUTCMonth() + 1) + '-' + pad(dt.getUTCDate()); }
function addDays(d, n) { var x = fromIso(d); x.setUTCDate(x.getUTCDate() + n); return iso(x); }
function nice(d) { var x = fromIso(d); return GIORNI[x.getUTCDay()] + ' ' + x.getUTCDate() + ' ' + MESI[x.getUTCMonth()]; }
function people(n) { return n + (n === 1 ? ' persona' : ' persone'); }
var pending = 0;
function busy(on) { pending += on ? 1 : -1; $('busy').hidden = pending <= 0; }
var tt;
function toast(msg, bad) { var t = $('toast'); t.textContent = msg; t.className = 'toast on' + (bad ? ' bad' : ''); clearTimeout(tt); tt = setTimeout(function () { t.className = 'toast'; }, bad ? 5000 : 2200); }
function run(fn, args, ok) {
 busy(true);
 var r = google.script.run.withSuccessHandler(function (x) { busy(false); ok(x); }).withFailureHandler(function (e) { busy(false); toast((e && e.message) || String(e), true); });
 r[fn].apply(r, args || []);
}

/* ---------- viste ---------- */
function show(v) {
 S.view = v;
 ['sera', 'porta', 'cal', 'nuova'].forEach(function (k) { $('v-' + k).hidden = k !== v; });
 Array.prototype.forEach.call(document.querySelectorAll('.tabs button'), function (b) { b.setAttribute('aria-selected', b.getAttribute('data-v') === v ? 'true' : 'false'); });
 if (v === 'sera') loadNight(S.date);
 if (v === 'cal') loadMonth(S.ym || (S.date || S.today).slice(0, 7));
 if (v === 'porta') setTimeout(function () { $('q').focus(); }, 50);
 if (v === 'nuova') { if (!$('nDate').value) $('nDate').value = S.date || S.today; loadInfo(); }
 window.scrollTo(0, 0);
}
document.querySelector('.tabs').addEventListener('click', function (e) { var b = e.target.closest('button[data-v]'); if (b) show(b.getAttribute('data-v')); });

/* ---------- serata ---------- */
function loadNight(d) { run('panelNight', [d || S.today], paintNight); }
function stateLabel(c) { return !c.open ? 'Chiusa' : c.tables && c.list ? 'Aperta' : c.tables ? 'Solo tavoli' : 'Solo lista'; }
function paintNight(n) {
 S.night = n; S.date = n.date;
 $('nTitle').textContent = cap(n.nice);
 $('nSub').innerHTML = (n.event ? esc(n.event) + ' ' : '') + '<span class="chip' + (n.cfg.open ? '' : ' c') + '">' + stateLabel(n.cfg) + '</span>';
 $('todayBtn').hidden = n.date === n.today;
 $('sT').querySelector('b').innerHTML = n.peak + ' <i>/ ' + n.cfg.cap + '</i>';
 $('sN').querySelector('b').innerHTML = n.nightPax + ' <i>/ ' + n.cfg.max + '</i>';
 $('sL').querySelector('b').innerHTML = n.listPax + ' <i>pers.</i>';
 $('sT').className = 'stat' + (n.peak >= n.cfg.cap ? ' full' : '');
 $('sN').className = 'stat' + (n.nightPax >= n.cfg.max ? ' full' : '');
 var kb = document.querySelectorAll('#kind button');
 kb[0].textContent = 'Tavoli ' + n.tables.filter(function (b) { return OFF.indexOf(b.status) < 0; }).length;
 kb[1].textContent = 'Lista ' + n.list.filter(function (b) { return OFF.indexOf(b.status) < 0; }).length;
 paintRows();
}
function paintRows() {
 var n = S.night; if (!n) return;
 Array.prototype.forEach.call(document.querySelectorAll('#kind button'), function (b) { b.setAttribute('aria-pressed', b.getAttribute('data-k') === S.kind ? 'true' : 'false'); });
 var list = S.kind === 'table' ? n.tables : n.list;
 if (!list.length) { $('rows').innerHTML = '<li class="empty">' + (S.kind === 'table' ? 'Nessun tavolo per questa serata' : 'Nessuno in lista per questa serata') + '</li>'; return; }
 $('rows').innerHTML = list.map(function (b, i) {
  var meta = [people(b.people)]; if (b.guests && b.guests.length) meta.push('con ' + b.guests.map(function (g) { return g.name; }).join(', ')); if (b.table) meta.push('tavolo ' + b.table); if (b.notes) meta.push(b.notes); if (b.staff) meta.push(b.staff);
  return '<li><button class="row' + (OFF.indexOf(b.status) >= 0 ? ' off' : '') + '" data-i="' + i + '"><span class="t">' + (b.kind === 'table' ? esc(b.time) : b.people) + '</span><span class="n">' + esc(b.name) + '</span>'
   + '<span class="st k-' + (KIND[b.status] || 'wait') + '">' + esc(b.status || 'Senza stato') + '</span><span class="m">' + esc(meta.join(', ')) + '</span></button></li>';
 }).join('');
}
$('kind').addEventListener('click', function (e) { var b = e.target.closest('button[data-k]'); if (b) { S.kind = b.getAttribute('data-k'); paintRows(); } });
$('rows').addEventListener('click', function (e) { var b = e.target.closest('.row'); if (!b) return; var n = S.night; openSheet((S.kind === 'table' ? n.tables : n.list)[+b.getAttribute('data-i')]); });
$('prev').addEventListener('click', function () { loadNight(addDays(S.date, -1)); });
$('next').addEventListener('click', function () { loadNight(addDays(S.date, 1)); });
$('todayBtn').addEventListener('click', function () { loadNight(S.today); });

/* ---------- scheda prenotazione ---------- */
var cur = null;
function openSheet(b) {
 cur = b;
 $('shName').textContent = b.name;
 $('shMeta').innerHTML = esc(cap(nice(b.date)) + ', ' + (b.kind === 'table' ? 'ore ' + b.time : 'lista') + ', ' + people(b.people) + '. Codice ') + '<span class="nw">' + esc(b.id) + '</span>' + esc('. Stato: ' + (b.status || 'nessuno'));
 var ph = String(b.phone || '').replace(/[^0-9+]/g, '');
 var ok = TICKET.indexOf(b.status) >= 0;
 $('shContact').innerHTML = (ok && b.wa ? '<a class="tk" href="' + esc(b.wa) + '" target="_blank" rel="noopener">Manda il biglietto su WhatsApp</a>' : '')
  + (ph ? '<a href="tel:' + esc(ph) + '" target="_top">Chiama</a>' : '')
  + (ph && b.wa && !ok ? '<a href="' + esc(b.wa) + '" target="_blank" rel="noopener">WhatsApp</a>' : '')
  + (ok ? '<a class="' + (ph ? '' : 'tk2') + '" href="' + esc(b.tk) + '" target="_blank" rel="noopener">Apri il biglietto</a>' : '');
 var gl = (b.guests || []).map(function (g) { return g.name + (g.phone ? ', ' + g.phone : '') + (g.email ? ', ' + g.email : ''); });
 var note = [gl.length ? 'Con:\n' + gl.join('\n') : '', b.notes ? 'Cliente: ' + b.notes : '', b.staff ? 'Staff: ' + b.staff : ''].filter(Boolean).join('\n\n');
 $('shNote').hidden = !note; $('shNote').textContent = note;
 var a = ACT[b.kind];
 $('shActs').innerHTML = [a.main].concat(a.more).map(function (s, i) {
  return '<button data-s="' + esc(s) + '"' + (i === 0 ? ' class="main"' : '') + (b.status === s ? ' aria-current="true"' : '') + '>' + esc(s) + '</button>';
 }).join('');
 $('sheet').hidden = false;
}
function closeSheet() { $('sheet').hidden = true; cur = null; }
$('shClose').addEventListener('click', closeSheet);
$('sheet').addEventListener('click', function (e) { if (e.target === $('sheet')) closeSheet(); });
$('shActs').addEventListener('click', function (e) {
 var b = e.target.closest('button[data-s]'); if (!b || !cur) return;
 var s = b.getAttribute('data-s'), id = cur.id;
 if ((s === 'Annullata' || s === 'Rifiutata') && !confirm(s + ': ' + cur.name + '?')) return;
 closeSheet();
 run('panelSetStatus', [id, s], function (n) {
  toast(id + ': ' + s); if (S.view === 'sera') paintNight(n); else find();
  if (TICKET.indexOf(s) >= 0) {   /* confermata: la scheda torna aperta con il biglietto da mandare */
   var hit = (n.tables || []).concat(n.list || []).filter(function (x) { return x.id === id; })[0];
   if (hit && hit.wa) openSheet(hit);
  }
 });
});

/* ---------- ingresso ---------- */
function find() {
 var q = $('q').value.trim(), code = q.toUpperCase().match(/[BLM]\d{4}-[A-Z0-9]{3}/);
 if (code) { q = code[0]; $('q').value = q; }   /* link del biglietto (QR) o codice intero: basta il codice */
 if (q.length < 2) { $('found').innerHTML = ''; return; }
 run('panelFind', [q], function (list) {
  if (!list.length) { $('found').innerHTML = '<p class="empty">Nessuna prenotazione trovata</p>'; return; }
  $('found').innerHTML = list.map(function (b, i) {
   var done = b.kind === 'table' ? 'Arrivati' : 'Entrati', already = b.status === done, off = OFF.indexOf(b.status) >= 0;
   return '<div class="card"><h3>' + esc(b.name) + '</h3><p>' + (b.tonight ? 'Stasera' : cap(b.nice)) + ', ' + (b.kind === 'table' ? 'ore ' + esc(b.time) : 'lista') + ', ' + people(b.people) + '. Codice <span class="nw">' + esc(b.id) + '</span></p>'
    + (b.guests && b.guests.length ? '<p>Con ' + esc(b.guests.map(function (g) { return g.name; }).join(', ')) + '</p>' : '')
    + '<p><span class="st k-' + (KIND[b.status] || 'wait') + '">' + esc(b.status || 'Senza stato') + '</span></p>'
    + (already ? '' : '<button class="btn' + (off || !b.tonight ? ' ghost' : '') + '" data-in="' + i + '">Segna ' + done.toLowerCase() + '</button>')
    + (already || b.status === 'No-show' ? '' : '<button class="btn ghost ns" data-ns="' + i + '">No-show</button>') + '</div>';
  }).join('');
  S.found = list;
 });
}
$('findF').addEventListener('submit', function (e) { e.preventDefault(); find(); });
$('found').addEventListener('click', function (e) {
 var ns = e.target.closest('button[data-ns]');
 if (ns) {
  var y = S.found[+ns.getAttribute('data-ns')];
  if (!y.tonight && !confirm('Non è di stasera. Segnare no-show lo stesso?')) return;
  run('panelSetStatus', [y.id, 'No-show'], function () { toast(y.name + ': no-show'); find(); });
  return;
 }
 var b = e.target.closest('button[data-in]'); if (!b) return;
 var x = S.found[+b.getAttribute('data-in')], done = x.kind === 'table' ? 'Arrivati' : 'Entrati';
 if ((OFF.indexOf(x.status) >= 0 || !x.tonight) && !confirm('Stato ' + (x.status || 'vuoto') + (x.tonight ? '' : ', non è di stasera') + '. Segnare ' + done.toLowerCase() + ' lo stesso?')) return;
 run('panelSetStatus', [x.id, done], function () { toast(x.name + ': ' + done.toLowerCase()); find(); });
});

/* ---------- calendario ---------- */
function loadMonth(ym) { run('panelMonth', [ym], paintMonth); }
function paintMonth(m) {
 S.month = m; S.ym = m.ym;
 var y = +m.ym.slice(0, 4), mo = +m.ym.slice(5, 7);
 $('mTitle').textContent = cap(MESI[mo - 1]) + ' ' + y;
 var lead = (m.days[0].wd + 6) % 7, html = '';
 for (var i = 0; i < lead; i++) html += '<span class="day pad"></span>';
 m.days.forEach(function (d, i) {
  var cls = 'day' + (!d.open ? ' closed' : '') + (d.open && !(d.tables && d.list) ? ' part' : '') + (d.set ? ' set' : '') + (d.d === m.today ? ' today' : '');
  var lab = cap(nice(d.d)) + ', ' + stateLabel(d) + (d.ev ? ', ' + d.ev : '');
  html += '<button class="' + cls + '" data-i="' + i + '" aria-pressed="' + (S.sel === d.d ? 'true' : 'false') + '" aria-label="' + esc(lab) + '"><b>' + (+d.d.slice(8)) + '</b><i>' + esc(d.ev || '') + '</i><em>' + (d.open && d.pax ? d.pax + '/' + d.max : '') + '</em></button>';
 });
 $('grid').innerHTML = html;
 var sel = m.days.filter(function (d) { return d.d === S.sel; })[0];
 if (sel) paintEditor(sel); else $('ed').hidden = true;
}
var edState = '';
function paintEditor(d) {
 $('ed').hidden = false;
 $('edTitle').textContent = cap(nice(d.d));
 var def = CONF.closedWd.indexOf(d.wd) >= 0 ? 'chiusa' : 'aperta, tavoli e lista';
 $('edHint').textContent = (d.ext ? 'Serata di altri organizzatori nel calendario eventi: senza impostazioni resta chiusa. ' : 'Senza impostazioni: ' + def + '. ') + (d.pax ? 'Già dentro: ' + people(d.pax) + '.' : '');
 edState = d.s || '';
 paintEdState();
 $('edEv').value = d.evSet || ''; $('edEv').placeholder = d.ev && !d.evSet ? d.ev + ' (dal calendario eventi)' : 'Nome della serata';
 $('edCap').value = d.capSet == null ? '' : d.capSet; $('edCap').placeholder = String(CONF.cap);
 $('edMax').value = d.maxSet == null ? '' : d.maxSet; $('edMax').placeholder = String(CONF.max);
}
function paintEdState() { Array.prototype.forEach.call(document.querySelectorAll('#edState button'), function (b) { b.setAttribute('aria-pressed', b.getAttribute('data-s') === edState ? 'true' : 'false'); }); }
$('edState').addEventListener('click', function (e) { var b = e.target.closest('button[data-s]'); if (!b) return; var s = b.getAttribute('data-s'); edState = edState === s ? '' : s; paintEdState(); });
$('grid').addEventListener('click', function (e) {
 var b = e.target.closest('button[data-i]'); if (!b) return;
 var d = S.month.days[+b.getAttribute('data-i')]; S.sel = d.d;
 Array.prototype.forEach.call(document.querySelectorAll('#grid .day'), function (x) { x.setAttribute('aria-pressed', x === b ? 'true' : 'false'); });
 paintEditor(d);
 setTimeout(function () { $('ed').scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 30);
});
$('mPrev').addEventListener('click', function () { var y = +S.ym.slice(0, 4), m = +S.ym.slice(5, 7) - 1; if (m < 1) { m = 12; y--; } S.sel = null; loadMonth(y + '-' + pad(m)); });
$('mNext').addEventListener('click', function () { var y = +S.ym.slice(0, 4), m = +S.ym.slice(5, 7) + 1; if (m > 12) { m = 1; y++; } S.sel = null; loadMonth(y + '-' + pad(m)); });
function saveDay(reset) {
 var o = reset ? { date: S.sel } : { date: S.sel, s: edState, ev: $('edEv').value.trim(), cap: $('edCap').value.trim(), max: $('edMax').value.trim() };
 run('panelSaveDay', [o], function (m) { toast(reset ? 'Serata riportata al predefinito' : 'Serata salvata'); paintMonth(m); });
}
$('edSave').addEventListener('click', function () { saveDay(false); });
$('edReset').addEventListener('click', function () { saveDay(true); });

/* ---------- nuova ---------- */
var STATI_N = { table: ['Confermata', 'Da confermare', 'Arrivati'], list: ['In lista', 'Da confermare', 'Entrati'] };
function paintNew() {
 Array.prototype.forEach.call(document.querySelectorAll('#nKind button'), function (b) { b.setAttribute('aria-pressed', b.getAttribute('data-k') === S.nKind ? 'true' : 'false'); });
 $('nTimeBox').hidden = S.nKind === 'list';
 var st = $('nStato').value;
 $('nStato').innerHTML = STATI_N[S.nKind].map(function (x) { return '<option>' + x + '</option>'; }).join('');
 if (STATI_N[S.nKind].indexOf(st) >= 0) $('nStato').value = st;
 var n = Math.max(1, parseInt($('nPeople').value, 10) || 1), free = S.info.free || {}, curT = $('nTime').value;
 $('nTime').innerHTML = CONF.slots.map(function (t) { var f = free[t] == null ? CONF.cap : free[t]; return '<option value="' + t + '">' + t + (f >= n ? ', ' + f + ' liberi' : ', pieno (' + f + ' liberi)') + '</option>'; }).join('');
 if (curT) $('nTime').value = curT;
 var i = S.info, bits = [];
 if (i.event) bits.push(i.event);
 if (i.closed) bits.push('serata chiusa');
 else { if (!i.tables) bits.push('niente tavoli'); if (!i.list) bits.push('niente lista'); }
 if (i.listFree != null) bits.push(i.listFree > 0 ? 'nella serata restano ' + i.listFree + ' posti su ' + i.listMax : 'serata sold out');
 $('nInfo').textContent = bits.map(cap).join('. ');
}
function loadInfo() { var d = $('nDate').value; if (!d) return; run('manualInfo', [d], function (r) { S.info = r || {}; paintNew(); }); }
$('nKind').addEventListener('click', function (e) { var b = e.target.closest('button[data-k]'); if (b) { S.nKind = b.getAttribute('data-k'); paintNew(); } });
$('nDate').addEventListener('change', loadInfo);
$('nPeople').addEventListener('input', paintNew);
function saveNew(force) {
 var d = { kind: S.nKind, date: $('nDate').value, time: $('nTime').value, people: parseInt($('nPeople').value, 10), name: $('nName').value.trim(), phone: $('nPhone').value.trim(), notes: $('nNotes').value.trim(), stato: $('nStato').value };
 $('nSave').disabled = true;
 google.script.run.withSuccessHandler(function (r) {
  $('nSave').disabled = false;
  if (r && r.ok) { toast('Salvata: ' + r.id); $('nName').value = ''; $('nPhone').value = ''; $('nNotes').value = ''; loadInfo(); return; }
  if (r && r.full && confirm(r.msg + '\n\nSalvare lo stesso?')) return saveNew(true);
  if (r && !r.full) toast(r.msg || 'Non salvata', true);
 }).withFailureHandler(function (e) { $('nSave').disabled = false; toast(e.message || String(e), true); }).manualAdd(d, !!force);
}
$('nSave').addEventListener('click', function () { saveNew(false); });

/* ---------- avvio ---------- */
run('panelInit', [], function (r) {
 S.today = r.today; S.date = r.today;
 $('me').textContent = r.me + (r.wa ? '' : ', WhatsApp non collegato');
 if (r.pair) { $('pairLink').href = r.pair; $('pairLink').hidden = false; }
 if (CONF.open) { show('porta'); $('q').value = CONF.open; find(); setTimeout(function () { $('q').blur(); }, 120); }   /* aperto dal QR di un biglietto: niente tastiera */
 else show('sera');
});
setInterval(function () { if (S.view === 'sera' && !document.hidden && $('sheet').hidden && pending <= 0 && S.date) loadNight(S.date); }, 60000);
</script>
</body>
</html>
`;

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
    if (TICKET_OK.indexOf(st) >= 0) { try { waTicketFor_(String(row[M['ID'] - 1]).trim(), st); } catch (err) { console.error('biglietto whatsapp', err); } }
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
      lead: `${hi}see you on ${day}${ev ? ' for ' + ev : ''}.`, foot: 'Show your ticket with the QR code at the door. To change or cancel, message us on WhatsApp.' },
    Annullata: { subj: `Booking cancelled · ${day}`, head: 'Your booking has been cancelled',
      lead: `${hi}your booking for ${day} has been cancelled.`, foot: 'If this is a mistake or you want another night, message us on WhatsApp or book again from our page.' },
    Rifiutata: { subj: `We can't hold a table · ${day}`, head: 'We can\'t hold a table this time',
      lead: `${hi}we are sorry: we can't give you a table on ${day}.`, foot: 'Try another night from our page or message us on WhatsApp.' }
  } : {
    Confermata: { subj: `Tavolo confermato · ${day}, ${b.time}`, head: 'Il tuo tavolo è confermato',
      lead: `${hi}ti aspettiamo ${day}${ev ? ' per ' + ev : ''}.`, foot: 'All\'ingresso mostra il biglietto con il QR. Per cambiare o annullare scrivici su WhatsApp.' },
    Annullata: { subj: `Prenotazione annullata · ${day}`, head: 'La tua prenotazione è annullata',
      lead: `${hi}la tua prenotazione per la serata di ${day} è stata annullata.`, foot: 'Se è un errore o vuoi un\'altra serata, scrivici su WhatsApp o prenota di nuovo dalla nostra pagina.' },
    Rifiutata: { subj: `Nessun tavolo disponibile · ${day}`, head: 'Questa volta non riusciamo a darti un tavolo',
      lead: `${hi}ci dispiace: per la serata di ${day} non riusciamo a darti un tavolo.`, foot: 'Prova un\'altra serata dalla nostra pagina o scrivici su WhatsApp.' }
  };
  const TL = en ? {
    'In lista': { subj: `You're on the list · ${day}`, head: 'You are on the list',
      lead: `${hi}you are on the list for ${day}${ev ? ' (' + ev + ')' : ''}.`, foot: 'Show your ticket with the QR code at the door. To change or cancel, message us on WhatsApp.' },
    Annullata: { subj: `List request cancelled · ${day}`, head: 'Your list request has been cancelled',
      lead: `${hi}your list request for ${day} has been cancelled.`, foot: 'If this is a mistake or you want another night, message us on WhatsApp or ask again from our page.' },
    Rifiutata: { subj: `The list is full · ${day}`, head: 'We can\'t put you on the list this time',
      lead: `${hi}we are sorry: we can't put you on the list for ${day}.`, foot: 'Try another night from our page or message us on WhatsApp.' }
  } : {
    'In lista': { subj: `Sei in lista · ${day}`, head: 'Sei in lista',
      lead: `${hi}sei in lista per ${day}${ev ? ' (' + ev + ')' : ''}.`, foot: 'All\'ingresso mostra il biglietto con il QR. Per cambiare o annullare scrivici su WhatsApp.' },
    Annullata: { subj: `Richiesta lista annullata · ${day}`, head: 'La tua richiesta per la lista è annullata',
      lead: `${hi}la tua richiesta per la lista della serata di ${day} è stata annullata.`, foot: 'Se è un errore o vuoi un\'altra serata, scrivici su WhatsApp o richiedi di nuovo dalla nostra pagina.' },
    Rifiutata: { subj: `Lista al completo · ${day}`, head: 'Questa volta non riusciamo a metterti in lista',
      lead: `${hi}ci dispiace: per la serata di ${day} non riusciamo a metterti in lista.`, foot: 'Prova un\'altra serata dalla nostra pagina o scrivici su WhatsApp.' }
  };
  const isList = b.kind === 'list';
  const t = (isList ? TL : T)[st];
  if (!t) return;
  const ok = st === 'Confermata' || st === 'In lista';
  const L = en ? { night: 'Night', arr: 'Arrival', ppl: 'People', until: 'Table until', code: 'Code', wa: 'Message us on WhatsApp', book: 'Book another night', list: 'List', after: 'after dinner', ticket: 'Open your ticket' }
               : { night: 'Serata', arr: 'Arrivo', ppl: 'Persone', until: 'Tavolo fino alle', code: 'Codice', wa: 'Scrivici su WhatsApp', book: 'Prenota un\'altra serata', list: 'Lista', after: 'dopo cena', ticket: 'Apri il biglietto' };
  const tk = ok ? ticketUrl_(b.id) : '';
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
      ${ok ? btn(tk, L.ticket, '#0E4552', '#F7F1E6') : ''}${btn(wa, L.wa, '#25D366', '#ffffff')}${!ok ? btn(CFG.PAGE_URL, L.book, '#0F4C5C', '#ffffff') : ''}
      <p style="margin:20px 0 0;font-size:12px;color:#888">Bamboo Lounge Bistrot · Via Alfredo Testoni 5/A, 40123 Bologna</p>
    </div></div>`;
  const text = `${t.head}\n\n${t.lead}\n\n${rows.map(x => x[0] + ': ' + x[1]).join('\n')}\n\n${ok ? L.ticket + ': ' + tk + '\n\n' : ''}${t.foot}\nWhatsApp: ${wa}\n${!ok ? CFG.PAGE_URL + '\n' : ''}\nBamboo Lounge Bistrot · Via Alfredo Testoni 5/A, 40123 Bologna`;
  const msg = { to: b.email, subject: 'Bamboo Lounge · ' + t.subj, body: text, htmlBody: html, name: 'Bamboo Lounge' };
  if (CFG.REPLY_TO) msg.replyTo = CFG.REPLY_TO;
  MailApp.sendEmail(msg);
}
