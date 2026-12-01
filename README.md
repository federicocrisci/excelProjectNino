# New — Convertitore Canvas offline

Scarica [New-Canvas-offline.zip](download/New-Canvas-offline.zip), estrailo e apri `New.html` in un browser aggiornato. Seleziona il Canvas originale `.xlsx`, leggi le eventuali segnalazioni e premi **Scarica New.xlsx**. Il programma funziona senza Internet, server o installazioni. Le istruzioni sono anche in [LEGGIMI.txt](LEGGIMI.txt).

## I due fogli

**CANVAS** mantiene i numeri di riga originali, comprese le righe vuote, e riporta tutte le colonne. Copia valori e tipi Excel direttamente dall’originale. Codici testuali, zeri iniziali, stringhe vuote e precisione dei numeri restano nel file. Prezzo, sconto e IVA rimangono separati. Anche composizioni, note e premi sono riportati nelle celle. Le segnalazioni sono consultabili e copiabili dall’interfaccia.

La parte A–M segue le posizioni di New Grieco, con Calibri 9 per gli EAN, Calibri 10 per gli articoli, Calibri 13 rosso per i titoli e la fascia giallo pallido in D.

| Colonna CANVAS | A | B | C | D | E | F | G | H | I | J | K | L | M |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| Contenuto | Titolo | EAN | Codice | Vuota | Pezzi per cartone | Descrizione | Vuota | Prezzo originale | Vuota | Vuota | Vuota | CxB | Vuota |
| Colonna originale | D | R | C | — | E | G | — | O | — | — | — | F | — |

Le sei colonne riservate sono vuote. Il prezzo in H è il valore originale. Sconto e IVA sono in N e O. Le altre colonne del file madre seguono a destra, secondo questa mappa.

| Colonna CANVAS | N | O | P | Q | R | S | T | U | V | W | X |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| Colonna originale | P | Q | A | B | H | I | J | K | L | M | N |

Le colonne di origine da S in poi proseguono in CANVAS da Y in poi, nello stesso ordine. Nelle sezioni delle promozioni e dei premi le colonne possono contenere valori diversi da quelli delle righe articolo.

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

`converter.js` copia e verifica i dati originali invertendo la mappa delle colonne prima del download. `gifts.js` analizza le condizioni degli omaggi. `app.js` gestisce il caricamento, le segnalazioni e il download.
