# Verlofmania

PWA die je verlof plant: zo lang mogelijk vrij met zo weinig mogelijk verlofdagen. Profielen (bv. per partner) worden ingeladen uit een Excel per persoon per jaar; alle gegevens blijven in de browser van het toestel.

- `index.html`, `app.js`, `style.css`: de app; `plan.js`: feestdagen, Excel-inlezen en optimalisatie
- `sjabloon-2027.xlsx`: leeg sjabloon (wettelijke feestdagen al ingevuld), te downloaden in de app
- `npm run excel` maakt het sjabloon en `profielen/` (persoonlijk, niet in git); `npm test` test de rekenlogica
- `npm run vendor` kopieert ExcelJS naar `vendor/` na een update; verhoog dan `VERSION` in `sw.js`

Lokaal: `python3 -m http.server 8765` en open http://localhost:8765. Installeren op Android: open de gehoste https-URL in Chrome > menu > Toevoegen aan startscherm.

## Synchroniseren met Google Drive

Excels en plannen (`plan-<Naam>-<Jaar>.json`, met per periode een status gepland/aangevraagd/goedgekeurd) staan in de Drive-map `FOLDER` uit `drive.js`. Bij een conflict wint de nieuwste wijziging (de wijzigingstijd van het planbestand). De desktoptools (`verlofmania`, `verlofmania-gui`) gebruiken dezelfde bestanden via rclone.

Eenmalig, voor de inlog van de app:
1. https://console.cloud.google.com → nieuw project (bv. "Verlofmania").
2. APIs & Services → Library → **Google Drive API** → Enable.
3. OAuth consent screen (Google Auth Platform): type **External**, app-naam Verlofmania, je e-mail als contact.
   Bij **Audience/Test users**: voeg beide Google-accounts toe (jij en je partner). Zet daarna **Publish app** ("In production"):
   zonder controle door Google blijft de waarschuwing "niet geverifieerd" (max. 100 gebruikers), maar verloopt de rclone-login niet na 7 dagen.
   Voor rclone maak je in hetzelfde project ook een client van type **Desktop app** (zie de README van de desktoptools).
4. Clients → Create client → **Web application**. Authorized JavaScript origins: `https://migdur.github.io` (en `http://localhost:8765` om lokaal te testen). Geen redirect-URI nodig.
5. Zet de Client ID in `CLIENT_ID` in `drive.js`, verhoog `VERSION` in `sw.js` en publiceer.

De map moet gedeeld zijn met beide accounts (Bewerker). Het toegangstoken blijft alleen in het geheugen; na het herstarten van de app vraagt ⟳ opnieuw toegang (meestal één tik zonder vragen).
