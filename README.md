# Meta-Tax: MT5 Steuerauswertung

Lokale Mac-App: verdichtet MetaTrader-5-Exporte (`.xlsx`) zu einer Excel-Aufstellung in EUR
(Deckblatt, Einzelaufstellung, Zahlungen, Prüfprotokoll). Keine Steuerberatung.

## Starten (Node.js 22 oder neuer)

    npm install
    npm start

## Als App bauen

    npm run build

Die App liegt danach im Ordner `dist/`.

## Hinweise

- Die einzige Internetverbindung der App ist der Download der EZB-Referenzkurse.
- Keine Exporte oder Ergebnisdateien ins Repository legen (`.gitignore` schließt sie aus).
