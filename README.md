# Bamboo · Prenotazione tavoli e lista dopo cena

Pagina: `https://bamboobologna.it/prenota/` (GitHub Pages, repo `bamboolounge/prenota`)
Gestionale: Google Sheet + Apps Script (`apps-script/Code.gs`)

```
Cliente → pagina /prenota → POST → Apps Script (web app) → foglio "Prenotazioni" (tavoli) o "Liste" (lista dopo cena)
                                                         ├─ mail allo staff per ogni richiesta (con bottone WhatsApp)
                                                         └─ ogni giorno alle 16: mail con Excel .xlsx dei prossimi 7 giorni
Staff → foglio "Serata" (vista della sera) → link "Conferma su WhatsApp" → Stato = Confermata (tavolo) / In lista (lista)
```

## Setup gestionale (una volta, ~10 minuti)

1. Con l'account Google **del locale** (non personale): crea un Google Sheet vuoto chiamato `Bamboo · Prenotazioni`.
2. `Estensioni > Apps Script` → cancella il contenuto di `Codice.gs` → incolla tutto `apps-script/Code.gs` → salva.
3. In `CFG` in cima: imposta `NOTIFY_TO` (mail staff, separate da virgola) e, se serve, `REPORT_TO` / `REPORT_HOUR`.
4. `Impostazioni progetto` (ingranaggio) → Fuso orario: `(GMT+01:00) Rome`.
5. Nell'editor seleziona la funzione `setup` → `Esegui` → autorizza (Avanzate → Vai al progetto). Crea i fogli `Prenotazioni`, `Liste` e `Serata`, le convalide, i colori per stato e i trigger (report giornaliero, pulizia settimanale).
6. `Distribuisci > Nuova distribuzione` → tipo `App web` → Esegui come: **Me** · Chi ha accesso: **Chiunque** → Distribuisci → copia l'URL che finisce con `/exec`.
7. Incolla l'URL in `index.html` → `const ENDPOINT = '...'` → commit. Da quel momento la pagina scrive nel foglio.
8. Prova: funzione `testInsert` dall'editor, oppure una richiesta vera dalla pagina. Poi cancella la riga di test.

**Quando modifichi `Code.gs`:** `Distribuisci > Gestisci distribuzioni >` distribuzione del link pubblico `> Modifica (matita) > Versione: Nuova versione`. Così l'URL resta lo stesso; con "Nuova distribuzione" l'URL cambia e va aggiornato nella pagina.

## Pannello dei soci

Il pannello è uno strumento interno: **non si apre dal link pubblico**. Ha una distribuzione sua, ferma su una versione in cui `SURFACE = 'pannello'`; quella distribuzione mostra solo il pannello e non accetta prenotazioni. Il codice salvato resta sempre `SURFACE = 'pubblico'`, così il link dei clienti non lo conosce (`?p=pannello` risponde come un indirizzo qualsiasi e le funzioni del pannello rifiutano ogni chiamata).

Per aggiornare il pannello: in `Code.gs` metti `SURFACE = 'pannello'` → salva → `Gestisci distribuzioni >` **Pannello** `> Modifica > Nuova versione` → rimetti `SURFACE = 'pubblico'` e salva. Mai distribuire il link pubblico con `'pannello'`.
Distribuzione Pannello: Esegui come **Utente che accede all'applicazione web** · Chi ha accesso: **Chiunque abbia un account Google**.

Link: URL `/exec` della distribuzione **Pannello**, senza parametri (salvato anche in Proprietà script → `PANEL_URL`). Al primo accesso Google chiede a ogni socio di autorizzare l'app (Avanzate → Vai a Bamboo Prenotazioni).
Entrano il proprietario del foglio e gli indirizzi messi da menu **Bamboo → Pannello: soci autorizzati**, con il loro account Google (verifica in due passaggi di Google). I soci devono avere il foglio condiviso in modifica.

- **Serata**: tavoli e lista della sera, contatori (picco coperti, totale serata su tetto, lista), tocca una riga per Arrivati / Entrati, Confermata, No-show, Annullata…
- **Ingresso**: cerca per codice, ultime 3 lettere o nome di stasera e segna gli ingressi.
- **Calendario**: per ogni serata Aperta, Solo tavoli, Solo lista o Chiusa, nome evento, coperti e tetto. Vuoto = predefinito (aperta da mercoledì a domenica, 60 coperti, 180 a serata). La pagina si aggiorna da sola.
- **Nuova**: prenotazione o lista presa al telefono o alla porta (avvisa se si sfora, si può salvare lo stesso).

Le mail ai clienti partite dal pannello escono dall'account del proprietario (coda svuotata ogni 5 minuti).

## Conferma del cliente su WhatsApp

Con WhatsApp collegato: il cliente invia la richiesta, gli arriva un messaggio WhatsApp con il pulsante **Conferma**; senza conferma entro 10 minuti la richiesta è **Scaduta** e i posti tornano liberi. Nessuno dello staff deve rispondere. Senza WhatsApp collegato si resta al flusso di prima (Da confermare, conferma a mano).

Attivazione (una volta):
1. Meta Business e app sviluppatore con il prodotto **WhatsApp** (developers.facebook.com). Numero: uno dedicato (SIM non usata su WhatsApp) oppure lo stesso del locale in coesistenza con l'app WhatsApp Business, se la procedura di registrazione lo offre.
2. In WhatsApp Manager crea il modello **bamboo_conferma**, categoria *Utilità*, lingua *Italiano*:
   - Testo: `Ciao {{1}}, abbiamo ricevuto la vostra richiesta al Bamboo Lounge per {{2}}, {{3}} persone. Codice {{4}}. Toccate Conferma entro 10 minuti: senza conferma la richiesta decade.`
   - Pulsante URL, testo `Conferma`, URL dinamico `https://bamboobologna.it/prenota/?c={{1}}` (esempio: `B1212-K7Q.abcdefghijklmnop`).
   - Facoltativo, stesso nome in *Inglese*: `Hi {{1}}, we received your request at Bamboo Lounge for {{2}}, {{3}} people. Code {{4}}. Tap Confirm within 10 minutes: without confirmation the request lapses.` (pulsante `Confirm`).
3. Utente di sistema con token permanente (permesso `whatsapp_business_messaging`) e metodo di pagamento in WhatsApp Manager (circa 2,5 centesimi a messaggio in Italia).
4. Apps Script → Impostazioni progetto → Proprietà script: `WA_TOKEN` (token), `WA_PHONE_ID` (ID del numero), `WA_NUMBER` (il numero, solo cifre, se diverso da quello del locale), `WA_LANGS` = `it,en` se c'è anche il modello inglese.
5. Fatto: la pagina passa da sola al flusso con conferma. Per spegnerlo basta togliere `WA_TOKEN`.

Freno: al massimo 60 messaggi all'ora (`WA_MAX_PER_HOUR`). L'informativa privacy deve citare WhatsApp (Meta) per i messaggi di conferma.

## Biglietto con QR

Ogni prenotazione e ogni lista ha il suo biglietto: `biglietto.html?t=CODICE.FIRMA`. Mostra nome e iniziale, serata, orario, persone, codice e un QR. Il QR contiene lo stesso link, con lo **stato vero letto dal foglio** (Valido, In attesa di conferma, Annullato, Scaduto, Già entrati, Serata passata): uno screenshot vecchio non inganna.

**Alla porta.** Ogni socio abilita il suo telefono una volta sola: pannello → Ingresso → **Abilita questo telefono alla porta** (si apre nel browser del telefono, quello che usa la fotocamera). Da lì in poi, inquadrando il QR di un biglietto con la fotocamera, si apre il **pannello già sulla prenotazione**, con **Segna entrati/arrivati** e **No-show**. Il cliente che inquadra il suo QR vede solo il suo biglietto: il link del pannello lo ricevono solo i telefoni abilitati di soci ancora autorizzati (chi viene tolto dai soci torna a vedere il biglietto normale). Per disattivare un telefono: `biglietto.html?staff=off`. Sul telefono della porta conviene che l'account Google principale del browser sia quello autorizzato. In alternativa si cerca a mano in Ingresso: codice, ultime 3 lettere, nome o link del biglietto.

- La firma è diversa da quella del link di conferma: il biglietto non conferma niente e il link di un altro non si indovina. Telefono ed email non compaiono mai.
- Dove arriva al cliente:
  - nella mail di conferma (pulsante **Apri il biglietto**);
  - nel messaggio WhatsApp pronto del foglio (colonna WhatsApp) e del pannello: dopo **Confermata** o **In lista** la scheda si riapre con **Manda il biglietto su WhatsApp**;
  - sulla pagina, subito dopo che il cliente ha confermato dal link WhatsApp.
- **In automatico su WhatsApp** (con WhatsApp collegato): crea il modello **bamboo_biglietto**, categoria *Utilità*:
  - Testo: `Ciao {{1}}, ci vediamo al Bamboo Lounge: {{2}}, {{3}} persone. Codice {{4}}. All'ingresso mostra il biglietto con il QR.`
  - Pulsante URL, testo `Apri il biglietto`, URL dinamico `https://bamboobologna.it/prenota/biglietto.html?t={{1}}` (esempio: `B1212-K7Q.abcdefghijklmnop`).
  - Facoltativo in *Inglese*: `Hi {{1}}, see you at Bamboo Lounge: {{2}}, {{3}} people. Code {{4}}. Show your ticket with the QR code at the door.` (pulsante `Open your ticket`).
  - Proprietà script `WA_TICKET_TEMPLATE` = `bamboo_biglietto`. Parte una volta sola per prenotazione, quando diventa Confermata o In lista (dal cliente, dal pannello, dal foglio o da un inserimento a mano col telefono).

## QR nel Wallet

**Google Wallet** (Android): sul biglietto valido compare **Aggiungi a Google Wallet**. Il pass ha il QR del biglietto, serata, orario, persone e scade da solo alle 6 del mattino dopo. Attivazione:
1. Google Pay & Wallet Console → Google Wallet API → crea l'account emittente (nome pubblico: Bamboo Lounge) e copia l'**ID emittente**.
2. Google Cloud console → nuovo progetto → abilita **Google Wallet API** → Account di servizio → crea → Chiavi → Aggiungi chiave JSON.
3. Nella Wallet Console → Utenti → invita l'email dell'account di servizio come *Sviluppatore*.
4. Proprietà script: `GW_ISSUER_ID` (ID emittente), `GW_SA_EMAIL` (`client_email` del JSON), `GW_SA_KEY` (`private_key` del JSON, così com'è, con i `\n`).
5. Finché l'account è in modalità demo i pass li salvano solo gli account di test aggiunti nella console e hanno "[TEST ONLY]" nel titolo. Per tutti: profilo aziendale completo e richiesta di accesso alla pubblicazione. Prima della revisione conviene sostituire il pulsante con quello ufficiale "Add to Google Wallet" delle linee guida Google.

**Apple Wallet** (iPhone): non attivo. Serve l'Apple Developer Program a pagamento, un Pass Type ID con il suo certificato e la firma del file `.pkpass` lato server. Su iPhone intanto il biglietto si apre dal link e si può aggiungere alla schermata Home.

## Uso quotidiano

- **Pagina**: in copertina il logo e due scelte, "Prenota un tavolo" (serata, ospiti, orario, dati) e "Mettiti in lista" per chi viene dopo cena senza tavolo. La lista sta in due passi: serata, poi una pagina sola dove si sceglie quante persone (da 1 a 5) e compare un modulo per ognuna con nome e cognome, telefono ed email. Le serate piene compaiono come Sold out e non si possono scegliere.
- **Foglio `Prenotazioni`**: una riga per richiesta di tavolo. Lo staff cambia `Stato` (menu a tendina), compila `Tavolo` e `Note staff`. `Aggiornata il` / `Gestita da` si compilano da soli.
- **Foglio `Liste`**: una riga per richiesta di lista (codice `L…`): chi ha prenotato nelle colonne normali, gli altri del gruppo nella colonna `Ospiti` (una riga per persona: nome | telefono | email). Si approva come i tavoli: "Conferma su WhatsApp" → `Stato = In lista`. Alla porta: `Entrati`.
- **Conferma**: clic su "Conferma su WhatsApp" → si apre la chat col messaggio pronto → invia → `Stato = Confermata`.
- **Foglio `Dashboard`**: in alto 6 riquadri sempre aggiornati (persone e picco coperti di stasera, da confermare, prossimi 7 giorni, serata di stasera tavoli + lista su 180, email per la newsletter). Sotto, tabelle e grafici aggiornati ogni 30 minuti: prossime 14 serate con picco coperti, lista e posti liberi della serata, persone per settimana, giorni della settimana, orari di arrivo, eventi che portano più gente, qualità (tasso di conferma, no-show, anticipo medio, clienti tornati).
- **Foglio `Serata`**: cambia la data in B1 → vedi la lista della sera ordinata per orario (dopo mezzanotte in fondo), i totali, coperti e posti liberi per fascia e, più a destra, la lista dopo cena con i posti liberi della serata.
- **Foglio `Clienti`**: un cliente per numero di telefono con serate, persone, arrivi, no-show, prima e ultima serata, consenso newsletter. Generato in automatico: si filtra, non si modifica.
- **Menu `Bamboo`** (nel foglio, solo da computer): vai alla serata di oggi, nuova prenotazione o lista presa al telefono o alla porta (controlla i posti liberi, si può forzare), check-in con codice tavolo o lista (anche solo le ultime 3 lettere per stasera), aggiorna dashboard, mandami l'Excel, ripara struttura.
- **Richieste ferme**: una richiesta "Da confermare" da più di 3 ore ha lo stato in arancione.
- **Mail di ogni richiesta**: coperti al picco nella fascia e storico del cliente (volte già venuto, no-show).
- **Mail al cliente**: quando lo staff mette lo stato su Confermata / In lista, Annullata o Rifiutata parte una mail al cliente (se ha lasciato l'email), una sola per stato, solo per serate da stasera in poi. Sulla cella dello stato resta una nota con l'esito. Si regola con `MAIL_CLIENT` e `REPLY_TO` in `Code.gs`. Funziona anche dall'app Fogli sul telefono.
- **Filtri nel foglio**: si possono usare liberamente, lo script li toglie per un istante quando scrive o cancella righe e li rimette uguali.
- Excel manuale: `File > Scarica > Microsoft Excel (.xlsx)`.

Stati tavoli: In verifica · Da confermare · Confermata · In attesa · Rifiutata · Annullata · Scaduta · Arrivati · No-show
Stati lista: In verifica · Da confermare · In lista · Rifiutata · Annullata · Scaduta · Entrati · No-show

## Regole già attive

- Serata = data della sera: quello che succede dopo mezzanotte di sabato appartiene alla serata di sabato.
- Tavoli: arrivi dalle 19:00 alle 00:00, dopo mezzanotte stop tavoli. 60 coperti nello stesso momento, tavolo tenuto un'ora e mezza (`CAPACITY`, `HOLD_MIN`, `SLOTS` in `Code.gs`; `CAPACITY`, `HOLD_MIN`, `TIMES` nella pagina).
- Tetto della serata: 180 persone tra tavoli e lista insieme (`NIGHT_MAX`, uguale in `Code.gs` e nella pagina). Raggiunto il tetto la serata è sold out per tutti e due; un tavolo si chiude anche prima se le fasce orarie sono piene.
- Contano sui posti tutte le richieste attive, anche quelle da confermare e quelle in verifica (per 10 minuti). Liberano il posto: tavoli In attesa, Rifiutata, Annullata, No-show; lista Rifiutata, Annullata, No-show.
- Lista: gruppi da 1 a 5 persone per richiesta (`LIST_GROUP_MAX`), nome e cognome, telefono ed email obbligatori per ognuno, numeri tutti diversi. Un numero già in lista quella sera (come titolare o come ospite) viene rifiutato.
- Stessa sera: tavoli fino alle 21:00 (`SAME_DAY_UNTIL`, solo orari ad almeno 30 minuti), lista fino alle 23:30 (`LIST_SAME_DAY_UNTIL`).
- Inserimento a mano dal menu: avvisa se si sfora e permette di salvare lo stesso (per chi entra alla porta).
- Un numero può avere una sola richiesta attiva per serata (→ messaggio "hai già una richiesta").
- Massimo 3 richieste in 24 ore per numero; campo trappola anti-bot e tempo minimo di compilazione.
- Testo che inizia con `= + - @` viene salvato come testo (niente formula injection nel foglio).
- Prenotazioni cancellate in automatico 365 giorni dopo la serata (`RETENTION_DAYS`, allineato all'informativa).

## Limiti da sapere

- Gmail personale: circa 100 destinatari di mail al giorno per lo script. Ogni richiesta = 1 mail per ogni indirizzo in `NOTIFY_TO`. Con 3 indirizzi stai sulle ~30 richieste al giorno: meglio un solo indirizzo condiviso o un Google Group.
- Il foglio deve essere di proprietà di un account del locale: lo script gira e manda mail come il proprietario.
- `privacy.html` ha dei campi `[DA COMPILARE]` (titolare, P.IVA, email): vanno riempiti **prima** di pubblicare il link.

## Link dal sito (bamboobologna.it)

- `?d=AAAA-MM-GG`: entra già sulla serata (passo Persone per i tavoli, passo Contatti per la lista). Se la serata non si può prenotare torna alla scelta della data.
- `?m=lista`: entra nella lista dopo cena. Si combina con `d`.
- `?embed=1`: aperta dal sito nel riquadro laterale da computer. Niente copertina e niente piede; "indietro" dal primo passo chiude il riquadro (messaggio `{bamboo:'close'}` alla pagina del sito).
- Il carattere Archivo arriva da `/assets/fonts.css` del sito (repo `bamboolounge.github.io`), non più da Google Fonts.

## Configurazione pagina (`index.html`, blocco CONFIGURAZIONE)

`ENDPOINT`, `OPEN_DAYS`, `TIMES`, `SAME_DAY_UNTIL`, `LIST_SAME_DAY_UNTIL`, `CLOSED` (date chiuse), `CAPACITY`, `HOLD_MIN`, `MAX_PEOPLE`, `NIGHT_MAX`, `CONTACT_WA`, `TABLE_TYPES`.
Devono essere uguali in `Code.gs`: `TIMES`/`SLOTS`, `CAPACITY`, `HOLD_MIN`, `MAX_PEOPLE`, `NIGHT_MAX`, `MAX_AHEAD_DAYS`, `LIST_SAME_DAY_UNTIL`, `LIST_GROUP` (= `LIST_GROUP_MAX`). Il server ricontrolla comunque tutto all'invio.
