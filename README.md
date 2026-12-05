# Bamboo · Prenotazione tavoli

Pagina: `https://bamboolounge.github.io/prenota/` (GitHub Pages, repo `bamboolounge/prenota`)
Gestionale: Google Sheet + Apps Script (`apps-script/Code.gs`)

```
Cliente → pagina /prenota → POST → Apps Script (web app) → foglio "Prenotazioni"
                                                         ├─ mail allo staff per ogni richiesta (con bottone WhatsApp)
                                                         └─ ogni giorno alle 16: mail con Excel .xlsx dei prossimi 7 giorni
Staff → foglio "Serata" (vista della sera) → link "Conferma su WhatsApp" → Stato = Confermata
```

## Setup gestionale (una volta, ~10 minuti)

1. Con l'account Google **del locale** (non personale): crea un Google Sheet vuoto chiamato `Bamboo · Prenotazioni`.
2. `Estensioni > Apps Script` → cancella il contenuto di `Codice.gs` → incolla tutto `apps-script/Code.gs` → salva.
3. In `CFG` in cima: imposta `NOTIFY_TO` (mail staff, separate da virgola) e, se serve, `REPORT_TO` / `REPORT_HOUR`.
4. `Impostazioni progetto` (ingranaggio) → Fuso orario: `(GMT+01:00) Rome`.
5. Nell'editor seleziona la funzione `setup` → `Esegui` → autorizza (Avanzate → Vai al progetto). Crea i fogli `Prenotazioni` e `Serata`, le convalide, i colori per stato e i trigger (report giornaliero, pulizia settimanale).
6. `Distribuisci > Nuova distribuzione` → tipo `App web` → Esegui come: **Me** · Chi ha accesso: **Chiunque** → Distribuisci → copia l'URL che finisce con `/exec`.
7. Incolla l'URL in `index.html` → `const ENDPOINT = '...'` → commit. Da quel momento la pagina scrive nel foglio.
8. Prova: funzione `testInsert` dall'editor, oppure una richiesta vera dalla pagina. Poi cancella la riga di test.

**Quando modifichi `Code.gs`:** `Distribuisci > Gestisci distribuzioni > Modifica (matita) > Versione: Nuova versione`. Così l'URL resta lo stesso; con "Nuova distribuzione" l'URL cambia e va aggiornato nella pagina.

## Uso quotidiano

- **Foglio `Prenotazioni`**: una riga per richiesta. Lo staff cambia `Stato` (menu a tendina), compila `Tavolo` e `Note staff`. `Aggiornata il` / `Gestita da` si compilano da soli.
- **Conferma**: clic su "Conferma su WhatsApp" → si apre la chat col messaggio pronto → invia → `Stato = Confermata`.
- **Foglio `Dashboard`**: in alto 6 riquadri sempre aggiornati (persone e picco coperti di stasera, da confermare, prossimi 7 giorni, richieste di oggi, email per la newsletter). Sotto, tabelle e grafici aggiornati ogni 30 minuti: prossime 14 serate con picco coperti e posti liberi, persone per settimana, giorni della settimana, orari di arrivo, eventi che portano più gente, qualità (tasso di conferma, no-show, anticipo medio, clienti tornati).
- **Foglio `Serata`**: cambia la data in B1 → vedi la lista della sera ordinata per orario (dopo mezzanotte in fondo), i totali e a destra coperti e posti liberi per fascia.
- **Foglio `Clienti`**: un cliente per numero di telefono con serate, persone, arrivi, no-show, prima e ultima serata, consenso newsletter. Generato in automatico: si filtra, non si modifica.
- **Menu `Bamboo`** (nel foglio, solo da computer): vai alla serata di oggi, nuova prenotazione presa al telefono o di persona (controlla i posti liberi, codice `M…`), check-in con codice (anche solo le ultime 3 lettere per stasera), aggiorna dashboard, mandami l'Excel, ripara struttura.
- **Richieste ferme**: una richiesta "Da confermare" da più di 3 ore ha lo stato in arancione.
- **Mail di ogni richiesta**: coperti al picco nella fascia e storico del cliente (volte già venuto, no-show).
- **Mail al cliente**: quando lo staff mette lo stato su Confermata, Annullata o Rifiutata parte una mail al cliente (se ha lasciato l'email), una sola per stato, solo per serate da stasera in poi. Sulla cella dello stato resta una nota con l'esito. Si regola con `MAIL_CLIENT` e `REPLY_TO` in `Code.gs`. Funziona anche dall'app Fogli sul telefono.
- **Filtri nel foglio**: si possono usare liberamente, lo script li toglie per un istante quando scrive o cancella righe e li rimette uguali.
- Excel manuale: `File > Scarica > Microsoft Excel (.xlsx)`.

Stati: Da confermare · Confermata · Lista d'attesa · Rifiutata · Annullata · Arrivati · No-show

## Regole già attive

- Serata = data della sera: un arrivo alle 00:30 di sabato notte appartiene alla serata di sabato.
- Stessa sera dopo le 21:00: non si può più prenotare (`SAME_DAY_UNTIL`); prima, solo orari ad almeno 30 minuti.
- Capienza: 70 coperti nello stesso momento, tavolo tenuto 2 ore (`CAPACITY`, `HOLD_MIN` in `Code.gs`, `CAPACITY`, `HOLD_H` nella pagina). Occupano posti tutte le righe tranne Lista d'attesa, Rifiutata, Annullata, No-show.
- Un numero può avere una sola richiesta attiva per serata (→ messaggio "hai già una richiesta").
- Massimo 3 richieste in 24 ore per numero; campo trappola anti-bot e tempo minimo di compilazione.
- Testo che inizia con `= + - @` viene salvato come testo (niente formula injection nel foglio).
- Prenotazioni cancellate in automatico 365 giorni dopo la serata (`RETENTION_DAYS`, allineato all'informativa).

## Limiti da sapere

- Gmail personale: circa 100 destinatari di mail al giorno per lo script. Ogni richiesta = 1 mail per ogni indirizzo in `NOTIFY_TO`. Con 3 indirizzi stai sulle ~30 richieste al giorno: meglio un solo indirizzo condiviso o un Google Group.
- Il foglio deve essere di proprietà di un account del locale: lo script gira e manda mail come il proprietario.
- `privacy.html` ha dei campi `[DA COMPILARE]` (titolare, P.IVA, email): vanno riempiti **prima** di pubblicare il link.

## Configurazione pagina (`index.html`, blocco CONFIGURAZIONE)

`ENDPOINT`, `OPEN_DAYS`, `TIMES`, `SAME_DAY_UNTIL`, `CLOSED` (date chiuse), `MAX_PEOPLE`, `CONTACT_WA`, `TABLE_TYPES`.
`MAX_PEOPLE` e `MAX_AHEAD_DAYS` devono essere uguali in `Code.gs`.
