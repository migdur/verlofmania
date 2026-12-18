# Verlofmania

PWA die je verlof plant: zo lang mogelijk vrij met zo weinig mogelijk verlofdagen. Profielen (bv. per partner) worden ingeladen uit een Excel per persoon per jaar; alle gegevens blijven in de browser van het toestel.

- `index.html`, `app.js`, `style.css`: de app; `plan.js`: feestdagen, Excel-inlezen en optimalisatie
- `sjabloon-2027.xlsx`: leeg sjabloon (wettelijke feestdagen al ingevuld), te downloaden in de app
- `npm run excel` maakt het sjabloon en `profielen/` (persoonlijk, niet in git); `npm test` test de rekenlogica
- `npm run vendor` kopieert ExcelJS naar `vendor/` na een update; verhoog dan `VERSION` in `sw.js`

Lokaal: `python3 -m http.server 8765` en open http://localhost:8765. Installeren op Android: open de gehoste https-URL in Chrome > menu > Toevoegen aan startscherm.
