# Foutcodes

Als iets niet lukt, toont de extensie een melding met een code tussen `[ ]` (rode rand links) en zet ze een regel in
het logboek (`chrome.storage.local` `owtLog`, laatste 100, zonder mailinhoud, namen, adressen, URL's of ID's).
In het zijpaneel maakt **Diagnose > Rapport kopiëren** daar een rapport van: versie, zelftest van de selectors op de
pagina, modules, brugstatus, knopnamen in het lint en de laatste 20 fouten. Plak dat bij Claude.

Voor Claude: begin bij de zelftest in het rapport. Staat een selector op **ONTBREEKT**, dan heeft Microsoft de pagina
veranderd: zoek de nieuwe naam in "Knoppen in lint en werkbalken", werk `Hulp.L` / `ZELFTEST` in `hulp.js`, de mock in
`tools/test.js` en `docs/outlook-pagina.md` bij. Twijfel je: vraag de gebruiker `tools/meet-outlook.js` te draaien.

Nieuwe code nodig? Voeg hem hier toe, met module, wat de gebruiker merkt en waar je moet kijken.

| Code | Module | Wat er gebeurt | Waar kijken |
|---|---|---|---|
| `TODO-DOORSTUREN` | todo | Geen Doorsturen-knop bij de open mail; niets gedaan | `Hulp.doorsturenKnop()`; zelftest `mail-doorsturen` |
| `TODO-AAN` | todo | Doorstuurvenster/veld Aan niet gevonden; adres op het klembord | `L.aan`; zelftest `opstellen-aan` |
| `TODO-ONTVANGER` | todo | Na Enter staat er niet precies het To-Do-adres in Aan (andere autocomplete-keuze: `anders` > 0; of geen pil: `pillen` = 0, ook niet na 3x Enter). **Niet verzonden** | `Hulp.ontvangers()`: pil = `span[aria-label="<naam> <adres>"]` in het Aan-veld; Enter werkt pas als de suggestielijst (`aria-controls`) er is (gemeten 2026-12-16) |
| `TODO-BODY` | todo | Berichtveld niet gevonden of deeplink/labels niet ingevoegd; niet verzonden | `L.berichttekst`; `execCommand('insertHTML')` |
| `TODO-VERZENDKNOP` | todo | Verzenden niet gevonden of niet actief; venster blijft staan | `L.verzenden`; zelftest `opstellen-verzenden` |
| `TODO-VERZONDEN` | todo | Opstelvenster ging niet dicht na Verzenden; onzeker of het verstuurd is | Outlook-melding in beeld? |
| `TODO-TERUG` | todo | Verzonden, maar Outlook ging niet terug naar de originele mail; niet gearchiveerd | URL na verzenden (`/id/…`) |
| `TODO-ARCHIEFKNOP` | todo | Verzonden, knop Archiveren niet gevonden; niet gearchiveerd | `L.archiveren`; zelftest `lint-archiveren` |
| `TODO-ARCHIEF` | todo | Archiveren aangeklikt maar niet bevestigd (URL hetzelfde én kop van de mail nog daar) | Afgeleid, niet gemeten: na archiveren gaat Outlook naar een andere mail. Klopt dat nog? |
| `NIEUW-KNOP` | nieuw | Knop "Nieuwe e-mail" niet gevonden | `L.nieuw`; zelftest `lint-nieuw` |
| `TELLER-OPHALEN` | teller | Alleen in het logboek: de tellers naast de labels konden niet worden opgehaald (REST-fout, `fout`). Geen melding; volgende poging over een minuut | `brug.js` labelTellers: service.svc `FindItem` (Postvak IN, item:Categories + item:ConversationId), anders REST `/api/v2.0/me/mailfolders/inbox/messages` met `$filter=Categories/any(...)` |
| `TPL-NIEUW` | templates | Template gekozen zonder opstelvenster, en "Nieuwe e-mail" niet gevonden | `Hulp.nieuwKnop()` |
| `TPL-VELD` | templates | Nieuw bericht geopend, berichtveld niet gevonden | `L.berichttekst` |
| `TPL-INVOEGEN` | templates | `execCommand('insertHTML')` weigerde (geen focus/cursor in het bericht) | `invoegen()` |
| `LBL-KNOP` | labels | Knop Categoriseren niet gevonden | `L.categoriseren`; zelftest `lint-categoriseren` |
| `LBL-CATEGORIE` | labels | Categorie niet in het menu Categoriseren (`items` = aantal gevonden menu-items) | Naam gelijk aan Outlook? Menu-opbouw: docs/outlook-pagina.md "Menu Categoriseren" |
| `LBL-NIET-GEZET` | labels | Categorie aangeklikt maar `aria-checked` veranderde niet | `zetCategorie()` |
| `ZOEK-VELD` | labels | Zoekbalk `#topSearchInput` niet gevonden (klik op label in Favorieten) | zelftest `zoekveld` |
| `ZOEK-BEREIK` | labels | Keuze "Huidige map" niet in het menu Zoekbereik | docs/outlook-pagina.md "Zoekbereik" |
| `MODULE-INIT` / `MODULE-UPDATE` / `MODULE-DESTROY` | elke | Onverwachte fout bij aan/uit/bijwerken van een module (`fout` = foutmelding van JavaScript). Geen melding in beeld, wel in het logboek | De module zelf; `kern.js draai()` |
| `VOLG-FOUT` | elke | Onverwachte fout bij het bijwerken na een paginawijziging. Geen melding in beeld; herhalingen worden opgeteld (`aantal`) | De `plaats()` van die module |
