# Outlook-RV

Outlook Web Tools: een Chrome-extensie (Manifest V3) die Outlook Web opschoont en de dagelijkse mailworkflow versnelt.

Werkt op `outlook.cloud.microsoft` (productie) en op `outlook.office.com` / `outlook.live.com` (sandbox).

## Functies

| Module | Wat het doet | Native basis |
|---|---|---|
| **Interface opschonen** | Verbergt knoppen/zijbalken via `clean-ui.css` (geen flikkering) + extra selectors uit de opties. Focus-toggle (knop of `Alt+Shift+F`) klapt de navigatie in. | CSS |
| **To-Do router** | Dropdown "✓ To-Do" bij een geopende mail → start Doorsturen naar `todo+{bord}-{lijst}@rubenkoops.nl`. Jij controleert en verstuurt. | Outlook *Doorsturen* |
| **Templates** | Selector "📝 Template…" boven het berichtveld. Vult `{naam}`, `{voornaam}`, `{achternaam}`, `{email}`, `{datum}` in op basis van de eerste ontvanger. | – |
| **Snel labelen** | Knoppen `SOB`, `LD`, `LesterBos` bij een geopende mail. Klik = native categorie toewijzen/verwijderen. | Outlook *Categoriseren* |
| **Filteren** | Filterbalk boven de berichtenlijst → zoekt `category:"SOB"` via de ingebouwde zoekbalk. `✕` wist het filter. | Outlook *Zoeken* |
| **Deeplink** | 🔗 kopieert `…/mail/deeplink/read/{ItemID}` van de open mail. | URL |

## Installeren (ontwikkelmodus)

1. Ga naar `chrome://extensions` en zet **Ontwikkelaarsmodus** aan.
2. **Uitgepakte extensie laden** → kies deze map.
3. Klik op het extensie-icoon voor de instellingen.

Na het wijzigen van code: klik op ↻ bij de extensie en herlaad het Outlook-tabblad. Wijzigingen in de *instellingen* worden direct toegepast.

## Structuur

```
manifest.json      MV3-manifest (content scripts, opties, storage)
clean-ui.css       Verberg-lijst + stijl van eigen elementen (document_start)
config.js          DEFAULT_CONFIG + laden/opslaan via chrome.storage.local
content.js         MutationObserver + injectie van alle modules
background.js      Icoon-klik opent de opties
options/           Opties-pagina (JSON-editors per sectie)
```

## Principes

- **Native first** – we klikken op bestaande Outlook-knoppen (Doorsturen, Categoriseren, Zoeken) in plaats van eigen logica of opslag.
- **Privacy-by-design (AVG)** – er worden geen afzenders, onderwerpen of berichtinhoud opgeslagen of verstuurd. Ontvangernamen worden alleen in het geheugen gebruikt om een template in te vullen. Opslag bevat uitsluitend je eigen instellingen. Geen netwerkverzoeken.
- **Robuuste selectors** – alleen `aria-label`, `role`, `data-app-section` en id's; nooit gegenereerde classes (`.ms-…`, `.fui-…`). Eigen elementen hebben het prefix `owt-` en worden vóór injectie op duplicaten gecontroleerd.

## Selectors aanpassen

De Nederlandse en Engelse aria-labels van Outlook-knoppen staan bovenin `content.js` (object `L`). Draai je Outlook in een andere taal of verandert Microsoft een label, dan pas je het daar aan. Een element verbergen: zoek in DevTools de `aria-label` op en voeg de selector toe aan `clean-ui.css` of aan *Verborgen selectors* in de opties.

## Debuggen

Kies in DevTools > Console de context **Outlook Web Tools** (dropdown linksboven) en gebruik `OWT.deeplink()`, `OWT.applyCategory('SOB')`, `OWT.runSearch('category:"LD"')`, `OWT.toggleFocus()` of `OWT.rescan()`.

## Te verifiëren in de echte Outlook

De selectors zijn getest tegen een nagebootste DOM; controleer in de live omgeving (begin in de sandbox):

- [ ] Reading pane-container en Doorsturen-knop worden gevonden (balk verschijnt naast de knop).
- [ ] Na Doorsturen wordt het `Aan`-veld gevuld en het adres als ontvanger herkend.
- [ ] Knop *Categoriseren* staat zichtbaar in het lint (anders toevoegen via lint-aanpassen).
- [ ] `category:"SOB"` geeft de juiste resultaten in de zoekbalk.
- [ ] Ontvangernaam wordt correct uitgelezen voor `{voornaam}`.
