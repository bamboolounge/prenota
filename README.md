# Bamboo Lounge Bologna

La [pagina di prenotazione](https://bamboobologna.it/prenota/) consente di richiedere un tavolo o un ingresso in lista. Dopo aver compilato il modulo, invia il messaggio proposto da WhatsApp e attendi la risposta del locale. Se la chat non si apre, usa il pulsante “Copia messaggio”.

La pagina utilizza gli stili e le risorse pubbliche di [Bamboo Bologna](https://bamboobologna.it/). Dopo le modifiche a JavaScript incorporato nelle pagine eseguire `python3 _tools/update_csp.py` e includere gli HTML aggiornati nello stesso commit. Per verificare le impronte senza modifiche eseguire `python3 _tools/update_csp.py --check`.

## Manutenzione dei servizi Google

GitHub Pages pubblica il sito e il modulo. I servizi Google vengono distribuiti separatamente. Le copie in `apps-script/` sono precedenti alla versione attiva. Sovrascrivere il progetto Google con queste copie farebbe perdere i controlli sui ruoli, le integrazioni del gestionale e le ultime correzioni.

Per una modifica partire dai progetti Apps Script associati ai fogli Prenotazioni e Soci. Il pannello interno usa l’HTML incluso nel codice di Prenotazioni. Conservare le distribuzioni esistenti, i rispettivi indirizzi e le impostazioni di accesso. Nel progetto di lavoro lasciare la configurazione pubblica dopo aver creato la versione del pannello interno.

Al rilascio del 17 dicembre 2026 le versioni di riferimento sono la 33 per Prenotazioni, la 34 per il pannello interno e la 8 per Soci. Prima di ogni rilascio successivo controllare le versioni correnti nella console Google. Tenere configurazioni private e link personali fuori dal repository pubblico.

Per il collaudo usare dati di prova isolati. Verificare che un secondo invio non duplichi la richiesta, che l’annullamento liberi i posti e invalidi il QR e che l’operatore possa leggere il calendario e registrare solo ingressi confermati della serata. Nel rendiconto dei soci confrontare margini e stato pagamenti con il foglio Costi per ID evento.
