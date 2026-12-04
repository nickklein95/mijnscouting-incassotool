# SOL-incasso

Statische browser-app om een Excel-export met incassoregels om te zetten naar een SEPA `pain.008.001.08` XML-bestand, met optie voor het oude `pain.008.001.02` formaat.

Live versie:

- [mijnscouting-incassotool.pages.dev](https://mijnscouting-incassotool.pages.dev/)

## Ontwikkelen en bouwen

Vereist Node.js 22 of hoger en npm 10 of hoger.

```sh
npm ci
npm test
npm run build
```

- `npm test` voert de typecontrole en unit tests uit.
- `npm run build` controleert dependencies met `npm audit`, voert de tests uit en bouwt daarna de statische site in `dist/`. Voor `npm audit` is toegang tot de npm registry nodig.
- `npm run watch` start de esbuild-ontwikkelserver en houdt JavaScript-wijzigingen bij. HTML-, CSS- en SVG-bestanden worden bij het starten gekopieerd; herstart de watcher na wijzigingen aan die bestanden.

Serveer de bestanden uit `dist/` met een lokale statische webserver om de site lokaal te bekijken. De bronbestanden in de projectroot zijn niet de deploybare versie: `app.js` bevat imports die tijdens de build worden gebundeld.

## Gebruik

1. Open de gebouwde site of de live versie.
2. Upload het Excel-bestand met incassoregels vanuit het rapport "Termijnen voor Incasso".
3. Controleer de preview en meldingen.
4. Kies eventueel het oude `pain.008.001.02` formaat.
5. Klik op `XML genereren` en daarna op `XML downloaden`.

Excel-bestanden worden in de browser verwerkt. De app heeft geen backend en verstuurt het geselecteerde bestand niet naar een server.

## Cloudflare Pages

Stel de build als volgt in:

- Build command: `npm run build`
- Build output directory: `dist`
- Node.js: versie 22 of hoger
- npm: versie 10 of hoger

De build bundelt de browsercode, inclusief de Excel-parser, en kopieert `index.html`, `styles.css` en `upload-icon.svg` naar `dist/`. Er is geen Excel-parser-CDN nodig tijdens gebruik.

## Belangrijkste bronbestanden

- [index.html](./index.html): pagina-structuur
- [app.js](./app.js): browser-app en XML-generatie
- [Data.Functions.js](./Data.Functions.js): verwerking en normalisatie van Excel-rijen
- [Excel.Functions.js](./Excel.Functions.js): validatie van Excel-kolomkoppen
- [String.Functions.js](./String.Functions.js): validatie en normalisatie van waarden
- [Constants.js](./Constants.js): verplichte velden en veldlimieten
- [bic-list.js](./bic-list.js): lokale BIC-lookup voor Nederlandse bankcodes
- [styles.css](./styles.css): styling
- [upload-icon.svg](./upload-icon.svg): uploadicoon
- [build.js](./build.js): productiebuild
