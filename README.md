# Presenze – Bela Burdela

Sistema di timbratura per il ristorante.

- **iPad all'ingresso** (`kiosk.html`): mostra un QR che cambia ogni 20 secondi, l'orologio e chi è presente. Nessun PIN: l'area responsabile (aggiungere dipendenti, inviti, timbrature manuali) si apre inquadrando con il telefono di un **responsabile** e confermando con Face ID.
- **Telefono del dipendente** (`index.html`): nessuna app da installare. Si inquadra il QR con la fotocamera, si tocca il link e si conferma con Face ID, impronta o codice del telefono (passkey). Entrata e uscita vengono riconosciute in automatico.
- **Gestione** (`gestione.html`): dashboard per i responsabili con presenti, ore per giorno, ultime timbrature, anomalie, dipendenti e approvazione del mese. Si entra con la passkey del dispositivo o inquadrando il QR con il telefono.
- **Google Sheet + Apps Script** (`apps-script/`): registra le timbrature, aggiorna il riepilogo ogni ora, il 1° del mese prepara la chiusura del mese precedente, e quando si spunta "Approva" genera il PDF per il consulente paghe.

## 1. Google Sheet e script (una volta)

1. Crea un nuovo Google Sheet, ad esempio "Presenze Bela Burdela".
2. Apri **Estensioni → Apps Script** e incolla `apps-script/Presenze.gs`, poi salva.
3. Nel menu in alto scegli la funzione `setup` e premi **Esegui**. Google chiederà le autorizzazioni: accettale.
4. Torna allo Sheet e apri il foglio **Config**:
   - `APP_URL` → `https://mattiafermlabs.github.io/presenze/`
   - `EMAIL_CONSULENTE` → compilalo se vuoi che il PDF approvato parta in automatico
5. In Apps Script scegli **Esegui il deployment → Nuovo deployment → Tipo: App web**, con *Esegui come: Me* e *Chi ha accesso: Chiunque*. Copia l'URL che finisce con `/exec` e incollalo in `config.js` (`API_URL`).
6. Nel foglio **Dipendenti** aggiungi te stesso, spunta **Responsabile** e apri il link di invito sul tuo telefono.
7. Ricarica lo Sheet e controlla con **Presenze → Verifica sistema**.

> Se modifichi lo script, ripubblicalo da *Gestisci deployment → Modifica → Nuova versione*: così l'URL resta lo stesso.

## 2. iPad

1. Apri `https://mattiafermlabs.github.io/presenze/kiosk.html` in Safari, poi **Condividi → Aggiungi a schermata Home**.
2. Apri l'app dalla Home: compare un QR. Inquadralo con il telefono di un responsabile e conferma con Face ID.
3. In Impostazioni metti **Blocco automatico: Mai**, attiva **Accesso guidato** e tieni l'iPad sotto carica.

## 3. Aggiungere un dipendente

Ci sono due modi:

- **Dall'iPad:** ⚙︎ → il responsabile inquadra il QR → Nome e Cognome → *Aggiungi*. Compare un QR: il dipendente lo inquadra con il **suo** telefono e conferma con Face ID.
- **Dal foglio:** nel foglio *Dipendenti* scrivi Nome e Cognome in una riga nuova. ID e link di invito si compilano da soli. Manda il link al dipendente, ad esempio su WhatsApp.

Il link funziona una volta sola. Per un telefono nuovo usa ⚙︎ → *Nuovo telefono*, oppure dal foglio **Presenze → Nuovo invito per il dipendente selezionato**: quando il nuovo telefono viene attivato, il vecchio smette di funzionare.
Per disattivare un dipendente togli la spunta da *Attivo*.

## 4. Correzioni

- **Errore appena timbrato:** il dipendente tocca "Era un'uscita? Correggi" entro 15 minuti.
- **Timbratura dimenticata:** aggiungi una riga nel foglio *Timbrature* con Data (`gg/mm/aaaa`), Ora (`hh:mm`), Dipendente (nome e cognome), Tipo e Fonte = `Correzione`.
- **Turni serali:** ogni turno conta nel giorno di entrata, e fino alle 05:00 di notte vale ancora il giorno prima (modificabile con `ORA_CAMBIO_GIORNO` in Config).

## 5. Fine mese

1. Il 1° del mese, alle 5:00, viene creato il foglio *Mese AAAA-MM* e arriva un'email a `EMAIL_ADMIN`.
2. Se ci sono anomalie, come un'uscita o un'entrata mancante, correggile nel foglio *Timbrature*.
3. Nel foglio **Chiusure** spunta **Approva ✓**. Viene generato il PDF nella cartella Drive "Presenze … – PDF mensili" e, se `EMAIL_CONSULENTE` è compilato, viene inviato al consulente. Se ci sono ancora anomalie l'approvazione viene bloccata.
4. Per chiudere un mese a mano: **Presenze → Prepara chiusura di un mese…**

## Sicurezza e privacy

- **Dati biometrici:** Face ID e impronta restano sul telefono. Il sistema riceve solo una firma crittografica, quindi non tratta dati biometrici.
- **QR rotante:** una foto del QR scade in meno di un minuto, quindi non si può timbrare da casa per un collega.
- **Repository:** è pubblico ma non contiene dati. Il segreto del QR e le timbrature stanno solo nello Sheet.
- **Responsabili:** solo chi ha la spunta *Responsabile* nel foglio Dipendenti può associare l'iPad e aprire l'area responsabile.
- **Cambio di indirizzo:** se l'indirizzo delle pagine cambia (per esempio passando a un dominio proprio), tutti i telefoni vanno riattivati.
- **Informativa:** ai dipendenti va data un'informativa privacy sulla rilevazione presenze.

## Test

I test (crittografia, calcolo ore, chiusura, end-to-end con passkey virtuale) sono nel progetto di sviluppo e non in questo repository.

## Font e logo

Yanone Kaffeesatz (licenza OFL) è incluso. Il logo è un'immagine: il font Marmalade è per uso personale e non viene pubblicato qui.
