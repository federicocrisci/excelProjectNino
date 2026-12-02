# New — Convertitore Canvas offline

Scarica [New-Canvas-offline.zip](download/New-Canvas-offline.zip), estrailo e apri `New.html` in un browser aggiornato. Seleziona il Canvas originale `.xlsx`, leggi le eventuali segnalazioni e premi **Scarica New.xlsx**. Il programma funziona senza Internet, server o installazioni. Le istruzioni sono anche in [LEGGIMI.txt](LEGGIMI.txt).

## I due fogli

**CANVAS** usa le 13 colonne A–M e lo stile di New Grieco, con Calibri 9 per gli EAN, Calibri 10 per gli articoli, Calibri 13 rosso per i titoli e la fascia giallo pallido in D. La riga 1 contiene le intestazioni. La riga originale n si trova alla riga n+1, anche per omaggi, duplicati, righe vuote, composizioni e note.

Se il file madre contiene l’intestazione `PRODOTTI ESCLUSI`, il programma esporta le righe che la precedono. Il taglio comprende l’intestazione e tutto il seguito, e si applica anche alle righe analizzate per il foglio OMAGGI.

| Colonna CANVAS | A | B | C | D | E | F | G | H | I | J | K | L | M |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| Contenuto | Titolo | EAN | Codice | Cartoni ordinati | Pezzi per cartone | Descrizione e dettagli | Note e periodo | Prezzo orig. | PR. IVATO | Varianza | IVA | CxB | Totale |
| Colonna originale | D | R | C | Da compilare | E | G e dettagli | M | O | Calcolato | — | Q | F | Formula |

H e K riportano il prezzo e l’aliquota originali. Per I si applica al prezzo lo sconto percentuale del file madre, se presente, e poi l’aliquota IVA della riga. Il netto intermedio e il risultato sono arrotondati al centesimo, con la metà esatta al centesimo pari. I resta vuota quando i dati non bastano, come negli omaggi privi di prezzo. Gli sconti delle righe articolo sono usati solo per il calcolo. J è il campo Varianza e resta vuoto.

Inserisci i cartoni ordinati in D. Le formule in M moltiplicano i cartoni per i pezzi per cartone in E e per il prezzo netto unitario ricavato dal Canvas al momento della conversione. L’importo è IVA esclusa. Le celle con formula di riga mostrano l’importo appena inserisci la quantità. Il totale ordine è in M2 quando il primo articolo inizia più in basso. Gli omaggi senza prezzo e le righe di note sono privi di formula d’ordine.

Le colonne A e B del file madre, con la categoria ripetuta e la sigla tecnica, sono escluse. Le quantità di composizione in I o H del file madre confluiscono in E quando E è vuota. I dettagli delle altre colonne, comprese le note e i premi nei campi di righe non articolo, vengono riportati in F sulla stessa riga. I testi multipli sono separati da un ritorno a capo.

**OMAGGI** riporta le condizioni individuate nel foglio originale e le righe che documentano ciascun risultato. La colonna del collegamento distingue le condizioni esplicite dagli abbinamenti ricavati dalla sequenza delle righe. Le quantità e le unità mancanti restano vuote. Le informazioni dubbie sono indicate con «Da verificare».

Il formato supportato è un Canvas Excel `.xlsx` standard con un solo foglio e almeno le colonne A–R. Eventuali formule vengono esportate come risultati salvati nel file madre e segnalate. La conversione chiede un file salvato con i risultati quando mancano. Le note del formato Canvas sono testi nelle celle.

## Sviluppo e verifica

Apri `index.html` per usare i sorgenti locali. Per ricreare l’HTML autonomo e lo ZIP in `download/`:

```sh
python tools/package_app.py --output download
```

Per eseguire le verifiche di regressione usa Node.js con Playwright e Chromium. Puoi indicare il binario del browser tramite `CHROMIUM_PATH`. Python esegue un confronto indipendente dei dati OOXML, inclusi i numeri confrontati senza arrotondamento.

```sh
node tests/test_converter.cjs "/percorso/Canvas-originale.xlsx" "/percorso/New.xlsx"
python tests/verify_canvas.py "/percorso/Canvas-originale.xlsx" "/percorso/New.xlsx"
```

Senza allegati, il test Node esegue comunque il caso sintetico. Le librerie per la conversione sono incluse in `vendor/`. Gli allegati del cliente e il foglio convertito restano fuori dal pacchetto.

`converter.js` verifica le righe e i valori riportati nel layout A–M prima del download. `gifts.js` analizza le condizioni degli omaggi. `app.js` gestisce il caricamento, le segnalazioni e il download.
