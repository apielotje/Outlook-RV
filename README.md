# Outlook-RV

Eigen Chrome-extensie (Manifest V3) voor Outlook Web: interface opschonen, To-Do router, templates en snelle
categorieën. Alles draait lokaal in je browser. Werkt op `outlook.cloud.microsoft` (productie) en
`outlook.office.com` / `outlook.live.com` (sandbox om te testen).

## Installeren
1. Download de extensie: [Outlook-RV-main.zip](https://github.com/apielotje/Outlook-RV/archive/refs/heads/main.zip)
   en pak hem uit in een map die blijft staan (op een Mac: buiten iCloud, bijvoorbeeld `~/Outlook-RV`).
   Of met git: `git clone https://github.com/apielotje/Outlook-RV`.
2. Ga naar `chrome://extensions` en zet rechtsboven **Ontwikkelaarsmodus** aan.
3. Klik **Uitgepakte extensie laden** en kies de map met `manifest.json`.
4. Er opent vanzelf een welkomstpagina: klik **Map kiezen** en kies dezelfde map. Eén keer; daarna werkt de
   extensie zichzelf bij.
5. Open Outlook. Het zijpaneel open je met de knop **⚙** in de RV-tab van het lint, of met het icoon
   van de extensie. De categorieën die je in Outlook hebt
   aangemaakt, gebruikt de extensie automatisch als labels.

## Functies
In het lint staat een eigen tab **RV** (standaard open) met helemaal links **Nieuw**, daarna Focus, Templates, het
**To-Do-icoon** (linkjes beheren) en als laatste de instellingenknop **⚙**. To-Do en deeplink staan naast de labels
boven de geopende mail.

| Module | Wat | Native basis |
|---|---|---|
| Interface opschonen | Verbergt Premium, Nu vergaderen, Mijn dag, Viva Insights, Apps, advertenties, de losse samenvat-knop + je eigen selectors; antwoordknoppen icoon-only (zonder flikkering) | CSS |
| Focus-modus | Knop ◧ Focus in de RV-tab of `Alt+Shift+F` maakt de mappenlijst smaller (alleen iconen) en verbergt het account | CSS |
| Tellers | Aantal gesprekken in Postvak IN naast elk label in Favorieten; Postvak IN rood boven je drempel (standaard 30), met af en toe een (steeds andere) opruimmelding. Drempel en hoe vaak de herinnering komt stel je in het zijpaneel in, onder Tellers | service.svc (alleen tellen) |
| To-Do router | Menu ✓ To-Do naast de labels: vult Aan + deeplink/labels in de body, controleert dat de ontvanger precies het To-Do-adres is, verstuurt en archiveert het origineel (en meldt het als iets daarvan niet lukt) | Doorsturen |
| Snel labelen | Knoppen per label, in de volgorde en kleuren van je labels bij Favorieten; het menu Categoriseren blijft onzichtbaar. Klik op een label in Favorieten zoekt die categorie in de huidige map | Categoriseren |
| Deeplink | 🔗 naast de labels kopieert `…/mail/deeplink/read/{ItemID}` | URL |
| Templates | Knop Templates in de RV-balk opent een modal (kiezen, maken, bewerken, verwijderen); in het bericht via rechtermuisknop > Template plakken. Variabelen: `{naam}`/`[naam]` `{voornaam}` `{achternaam}` `{email}` `{datum}` | – |

Elke module zet je aan of uit in het zijpaneel. Je **gegevens** (borden, templates, labels) staan alleen lokaal in
Chrome, niet in deze openbare repo.

Ook in een mail die je in een nieuw venster opent (dubbelklik) staan de labels, To-Do en deeplink, en werkt het
opschonen. Gebruik je Outlook als app (PWA), dan opent ⚙ de instellingen als klein los venster naast Outlook, omdat een
appvenster geen zijpaneel heeft.

## Werkt iets niet?
Elke mislukte stap geeft een melding met een code tussen `[ ]`, bijvoorbeeld `[TODO-ONTVANGER]`. Open het zijpaneel,
klik bij **Diagnose** op **Rapport kopiëren** (met Outlook open) en geef dat aan wie het moet oplossen. Het rapport
bevat de versie, een zelftest van de pagina en de laatste foutcodes, maar geen mailinhoud, namen, adressen, URL's of
ID's. Wat de codes betekenen: [docs/foutcodes.md](docs/foutcodes.md).

### To-Do-parser
Een doorgestuurde To-Do-mail begint met twee regels die je parser kan uitlezen:

```
Deeplink: https://outlook.cloud.microsoft/mail/deeplink/read/<ItemID>
Labels: ["SOB","Project"]
```

De labels komen uit de categorieën die op de originele mail staan. Daarna volgt de doorgestuurde mail. Staat er geen
mail-ID in de URL, dan ontbreekt de `Deeplink:`-regel; de mail wordt dan wel verstuurd, maar niet automatisch
gearchiveerd.

## Bijwerken
De extensie kijkt elk uur op GitHub (tak `main`) of `manifest.json` een hoger versienummer heeft. Zo ja, dan krijgt
het icoon een oranje ↑. In het zijpaneel bij **Bijwerken** klik je op **Controleren** en daarna op
**Bijwerken naar <versie>**: de gewijzigde bestanden komen in je extensiemap, de extensie herlaadt en je
Outlook-tabbladen worden ververst. **Geforceerd bijwerken** haalt alles op wat afwijkt, ook zonder nieuw versienummer.
Er wordt nooit iets verwijderd. Met git kan het ook: `git pull` en dan ↻ bij de extensie.

## Hoe het werkt
| Bestand | Wat |
|---|---|
| `manifest.json` | Welke bestanden waar draaien |
| `modules.js` | Groepen, modules met hun instelling, standaardwaarden en standaardgegevens |
| `kern.js` | `Ext`: zet modules aan/uit, `Ext.volg` (MutationObserver), `Ext.gegevens` |
| `hulp.js` | `Hulp`: aria-labels (NL/EN), gedeelde balken, melding, React-invoer |
| `start.js` | Start alles (staat als laatste in het manifest) |
| `stijl.css` | Verberg-lijst en stijl van de eigen knoppen |
| `paneel.html/.js` + `diagnose.js` + `bijwerken.js` | Zijpaneel: schakelaars per module en per groep, diagnoserapport, bijwerken |
| `background.js` | Opent het zijpaneel; controleert elk uur op updates |
| `github.js` / `bijwerken.js` / `map.js` | Zelf bijwerken vanaf GitHub |
| `welkom.html/.js` | Welkomstpagina: extensiemap aanwijzen |
| `modules/` | De modules; `instellingen.js` (knop ⚙) staat altijd aan |
| `tools/test.js` | Test tegen een nagebootste Outlook en GitHub |

## Nieuwe module toevoegen
1. Maak `modules/<id>.js` met `Ext.register({ id, init(Ext), update(Ext), destroy(Ext) })`.
2. Zet een regel in `MODULES` en een standaardwaarde in `STANDAARD` (`modules.js`).
3. Zet het bestand in `manifest.json` bij `content_scripts`, vóór `start.js`.
4. Verhoog het versienummer in `manifest.json`.

## Selectors
Alleen stabiele selectors: `aria-label`, `role`, `data-app-section`, id's. Nooit gegenereerde classes
(`.ms-…`, `.fui-…`). De aria-labels van Outlook staan in `hulp.js` (object `L`, Nederlands en Engels). Verandert
Microsoft een label of vindt de extensie een knop niet, pas het daar aan.

## Testen
```
npm i -D playwright
npx playwright install chromium
node tools/test.js
```

## Privacy
Er worden geen afzenders, onderwerpen of berichtinhoud opgeslagen of verstuurd. Ontvangernamen worden alleen in het
geheugen gebruikt om een template in te vullen. Het enige netwerkverkeer is het ophalen van de eigen bestanden van GitHub.
