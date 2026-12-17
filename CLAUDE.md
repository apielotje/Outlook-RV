# Outlook RV: projectcontext

Eigen Chrome-extensie (Manifest V3) voor Outlook Web (`outlook.cloud.microsoft` productie; `outlook.office.com` en
`outlook.live.com` als sandbox). Zelfde opzet als apielotje/Simulise-RV: modules met schakelaars in een zijpaneel en
zelf bijwerken vanaf deze openbare repo.

## Opbouw
- `modules.js`: GROEPEN, MODULES, STANDAARD (chrome.storage.sync) en GEGEVENS (standaard voor chrome.storage.local
  `gegevens`: todo {prefix, domein, borden[{id, naam, lijsten[{id, naam}]}]}, labels [{naam, kleur}],
  templates [{naam, tekst}], verbergen [selectors], focusSelectors). `todoAdres(todo, bord, lijst)`.
- `kern.js` (`Ext`: register, klaar, volg, isAan, draai, start; `Ext.gegevens`). Wijziging in sync of in
  local.gegevens = opnieuw draaien (update van actieve modules).
- `hulp.js` (`Hulp`): aria-labels NL/EN in `L`, LEESWEERGAVE, wachtOp, zetWaarde (React-input), toets, melding
  (`#owt-toast`), knop, `deeplink()`/`mailId()` (alleen het ID uit de URL), `categorieen()` (labels op de mail uit de
  extensiepillen plus de native pillen, ook als een categorie nog niet is ingelezen), `verzendKnop()`/`archiefKnop()`,
  `nieuwKnop()` (`L.nieuw`), `doorsturenKnop()` (ook `[role=menuitem]`, Berichtacties eerst), `ontvangers(aanVeld)`
  (adressen uit de pillen `[aria-label*="@"]` in het Aan-veld; gemeten 2026-12-16).
  **Foutcodes en diagnose (0.15.0):** `Hulp.fout(module, code, tekst, details)` = melding met `[CODE]` (rode rand) +
  regel in het logboek `chrome.storage.local owtLog` (laatste 100, herhaling binnen 60 s = teller). `Hulp.log()` alleen
  het logboek. Details: alleen getallen/ja-nee/korte tekst; e-mailadressen en URL's worden weggepoetst. `kern.js` logt
  onverwachte fouten als `MODULE-INIT/UPDATE/DESTROY` en `VOLG-FOUT` (met de module die `Ext.volg` aanriep).
  `Hulp.zelftest()` telt de selectors uit `ZELFTEST` (met `wanneer`: altijd/mail/opstellen) en geeft de aria-labels van
  lint, Berichtacties en Snelle acties. Het zijpaneel (`diagnose.js`, sectie Diagnose) vraagt dat via
  `chrome.tabs.sendMessage({type:'owt-diagnose'})` (kern.js antwoordt, met brugstatus via `Hulp.api('status')`) en
  maakt met **Rapport kopiëren** een markdownrapport voor Claude. Codes en betekenis: `docs/foutcodes.md`.
  Gedeelde balken: `kopbalk()` (`.owt-kopbalk` direct na het onderwerp; labels,
  To-Do, deeplink) en `rvbalk()` (`#owt-rv-balk` in de native tabpanel; focus, instellingen). Elke module zet een
  eigen `.owt-sec-<id>` erin via `Hulp.sectie` en haalt die weg met `Hulp.weg(id)`.
- `brug.js` (world MAIN, document_start; zelfde idee als Simulise-RV): kijkt mee met Outlooks eigen fetch-verzoeken
  en onthoudt alleen de headers (token, in het geheugen) van `/api/(v2.0|beta)/me/…` en `/owa/service.svc`. Stuurt
  op verzoek (`Hulp.api(soort, …)` via CustomEvents `owt-api`/`owt-api-antwoord` op document, detail = JSON-tekst; NIET
  window.postMessage: Outlook leest elk message-bericht met JSON.parse en gooide dan fouten, 0.14.0) hetzelfde verzoek als Outlook.
  Soort `labelTellers` (alleen lezen, voor teller.js; service.svc FindItem, anders REST). Hulpjes klaar: `restGet` (REST met Outlooks headers), `mapAlsEws` (translateExchangeIds restId->ewsId),
  `owaActie` (service.svc, inhoud in de header `x-owa-urlpostdata`, zoals Outlook). Nog geen soorten: bedoeld voor
  To-Do doorsturen en archiveren (archiveren = `ApplyConversationAction` `Move`, gemeten). Gemeten in
  docs/outlook-pagina.md "Verzoeken naar de server".
  **Labels NIET via de brug** (geprobeerd in 0.14.0-0.14.2 met `UpdateAlwaysCategorizeRule`, werkte): de
  berichtenlijst toont het label dan pas na de melding van de server (seconden); via het menu werkt Outlook zijn
  eigen lijst meteen bij. Gebruiker koos daarom voor het menu.
- `modules/lint.js` (niet in MODULES, altijd aan): eigen lint-tab "RV" vóór Start (`#tablist`), staat standaard aan;
  verbergt de native lintinhoud via `html[data-owt-rv]` en toont de slanke RV-balk. Een klik op een native tab zet
  hem weer uit. Op RV verbergt stijl.css de actieve opmaak van de native tabs; hun `aria-selected` NIET aanpassen
  (dan zet een klik op de al actieve tab hem niet terug en is het streepje weg). RV-tab niet als flex-kolom: de tabrij
  lijnt op de basislijn uit en zakt dan weg.
  Opmaak zoals Outlook (gemeten, zie docs/outlook-pagina.md "Lint"): tab 27px, streepje onder in
  `--colorCompoundBrandStroke`; balkknoppen 32px, 14px, hover `--colorSubtleBackgroundHover`, icoon 20px uit
  `Hulp.icoon(naam)` (lijn-SVG, currentColor). Geen tekentjes als ✎ ◧ ⚙ in knoppen.
- `modules/nieuw.js` (niet in MODULES, altijd aan): knop Nieuw helemaal links in de RV-balk; klikt de native knop via
  `Hulp.nieuwKnop()` (`L.nieuw`; gemeten 2026-12-16: "Nieuwe e-mail", "Nieuw" bestaat niet meer), zodat opstellen vanuit de RV-tab werkt.
- `modules/todo-beheer.js` (niet in MODULES, altijd aan): To-Do-icoon (`img/todo-32x32.png`) naast ⚙ in de RV-balk.
  Menu toont de borden/lijsten en `gegevens.todo.links` (titel + e-mailadres), en kan eigen linkjes toevoegen of
  verwijderen. Alleen lokaal in chrome.storage.local; de router (`todo.js`) toont ze als losse items.
- `modules/opschonen.js`: verberg-lijst staat in stijl.css onder `html:not([data-owt-schoon-uit])` (geen flikkering);
  uit = attribuut erop. Eigen selectors in `<style id="owt-verbergen">`. Verbergt de losse knop
  "Maak een samenvatting van dit e-mailbericht" (Copilot heeft die optie al) en maakt Beantwoorden/Allen
  beantwoorden/Doorsturen in Berichtacties icoon-only: op aria-label-keywords; alleen tekstknopen buiten
  `svg/img/[aria-hidden]/i` worden verborgen, iconen blijven staan. Verbergt ook Viva Insights en Apps.
- `modules/focus.js`: `html[data-owt-focus]` + `<style id="owt-focus-stijl">`, Alt+Shift+F, sessionStorage `owt-focus`.
  Maakt de mappenkolom 200px: de breedte zit op de OUDER van NavigationPane (region, flex-kolom; een flex-basis op
  NavigationPane zelf maakt hem 56px hoog = mappen weg), schuifbalk verborgen. Alles links uitgelijnd in een
  icoonvak van 24px: mappen én labels (`[data-icon-name="TagIconBundle"]`) icoon + naam (naam kort indien nodig).
  Verbergt de kopregels (`aria-level="1"`: Favorieten, account, Groepen), de accountregel (kleinste element met een
  e-mailadres) én de inhoud daaronder (alle mappen) tot de volgende kopregel (gemeten 2026-12-16: de
  accountregel zit in eigen omhulsels, de mappen in een broer van dat omhulsel; dus eerst omhoog, dan de broers), `#LeftRail` (app-balk) en de
  afspraak-herinnering rechtsboven (`#TopBar > div:has(> button[role=menuitem])`).
  Op de RV-tab verbergt hij ook de hele tabrij `#TopBar` (`html[data-owt-focus][data-owt-rv]`, stijl.css; wens
  gebruiker); op een native tab blijven de tabs staan zodat je terug kunt. Het lint krijgt dan 8px padding-top, anders plakt de RV-balk
  tegen de blauwe titelbalk (0.19.1).
  De mappen en labels zelf regelt stijl.css (Outlook tekent een map bij hover opnieuw; eigen spans/classes daarop gaan
  dan verloren); de accountregel en de inhoud daaronder krijgen een klasse via JS.
  `focusSelectors` geldt voor extra elementen; selectors die de mappenlijst raken worden gefilterd.
- `modules/todo.js`: menu ✓ To-Do naast de labels (borden/lijsten en eigen linkjes). `Hulp.doorsturenKnop()` klikt
  native Doorsturen, typt het adres in Aan, wacht tot Outlook de suggestielijst toont (`aria-controls` van het veld,
  gemeten: Enter daarvóór doet niets) en bevestigt met Enter (zonder `;`, dat gaf "Geen resultaat gevonden").
  **Vóór Verzenden** moeten alle ontvangers in Aan (`Hulp.ontvangers`) precies het To-Do-adres zijn (Enter kiest anders
  misschien een ander contact uit de autocomplete); anders `TODO-ONTVANGER` en niets verstuurd. Zet bovenaan de body
  `Deeplink: <url>` en `Labels: ["…"]` (JSON, voor de To-Do-parser), klikt Verzenden, wacht tot het opstelvenster dicht
  is, en archiveert de originele mail alleen als de URL nog hetzelfde mail-ID heeft. "Gearchiveerd" meldt hij pas als
  de mail weg is (andere URL of de kop verdwenen; afgeleid, niet gemeten), anders `TODO-ARCHIEF`. Zonder
  mail-ID/deeplink wordt er wel verstuurd (zonder `Deeplink:`-regel) maar niet gearchiveerd. Elke mislukte stap heeft
  een eigen code (docs/foutcodes.md).
- `modules/labels.js`: pillen in de kop van de mail (`.owt-kopbalk` direct na `[role=heading][id$="_SUBJECT"]`); de
  native categoriepillen daar verborgen via `.owt-kop` (stijl.css). Gekleurd (kleur uit de native pil) = staat op de
  mail, grijs = niet. Klik kleurt meteen (`_wens` per onderwerp-id) en zet dan in Outlook; lukt dat niet, dan terug.
  Klikken in een rij (`categorie(naam, wil)`). Het zetten zelf (bewust niet via `brug.js`, zie daar): klikt native Categoriseren (lint), dan `[role=menuitemcheckbox]` met die naam (aria-label/tekst);
  anders zoekveld in het menu. Nog eens klikken = weghalen. Het menu én zijn omlijsting zijn tijdens die klik
  onzichtbaar (`visibility:hidden` via `#owt-label-stil`), zodat labelen direct lijkt. Outlook laat het menu na een
  keuze open: `sluitMenu()` klikt de knop nog eens en wacht op `aria-expanded="false"`. Leest de labels bij elke paginalading uit
  Favorieten in de mappenlijst (`leesFavorieten`: treeitems met `[data-icon-name="TagIconBundle"]` tussen de eerste
  kopregel `aria-level="1"` en de volgende; DOM-volgorde = schermvolgorde; kleur = laatste icoonlaag), alleen namen en
  kleuren, lokaal in `gegevens.outlookCategorieen` (`outlookCategorieenBron: 'favorieten'`). Opgeslagen lijst wordt meteen gebruikt; opnieuw opgeslagen alleen als Favorieten anders is
  (versleept/verwijderd) en dat na 1 s nog zo is (geen half getekende lijst). Rand van een pil = labelkleur op 40%
  (`--owt-kleur`). Geen ↻-knop meer.
  Klik op een label in Favorieten (`favorietKlik`, capture op window, vóór React): opent NIET de categoriemap van
  Outlook (die toont alle mappen) maar zoekt `category:"<naam>"` + Enter (sneller dan de categorie-suggestie aanklikken, die op de server
  wacht), met zoekbereik `#searchScopeButtonId` > "Huidige map"
  (= de map waar je zat; door de gebruiker bevestigd). Het menu Zoekbereik is tijdens die keuze onzichtbaar
  (`#owt-bereik-stil`, `visibility:hidden` op `[role=menu]:has([role=menuitemradio])` en zijn omlijsting), anders flitst het op. Ctrl/Shift-klik laat Outlook zijn gang gaan. Staan er
  geen labels bij Favorieten, dan één keer per dag uit het menu Categoriseren. Opgeslagen `gegevens.labels` (eigen knoppen
  en kleuren) staan vooraan; bewerken in het paneel kan niet meer (0.16.0).
- `modules/templates.js`: knop 📝 Templates in de RV-balk opent een modal met de templates. GEEN keuzelijst boven het bericht (gebruiker wil dat niet; plakken gaat via de rechtermuisknop). Voorheen stond er een
  `<select>` boven `div[contenteditable][aria-label=Berichttekst|Message body]`. De eerste ontvanger uit de pil in de
  groep van Aan vult `{naam}`/`[naam]`, `{voornaam}`, `{achternaam}`, `{email}` en `{datum}`; tekst met insertHTML
  bovenaan (citaat blijft eronder). Zonder open opstelvenster start de modal een nieuw bericht via `Hulp.nieuwKnop()` (tot 0.14.3 zocht templates.js
  alleen "Nieuw" en werkte dit niet).
  In de modal ook beheer: per template ✎ bewerken en 🗑 verwijderen, onderaan "+ Nieuw template" (formulier naam +
  tekst); `bewaar()` schrijft `gegevens.templates` in chrome.storage.local.
  Outlook vangt de rechtsklik in het berichtveld zelf af (eigen menu: Emoji, Kopiëren, Knippen, Plakken, Plakopties,
  Handtekening), dus het Chrome-menu komt daar NIET. Daarom zet `rechtsklik()` een kopie van Outlooks item Plakken
  als "Template plakken" in dat menu, met pijltje zoals Plakopties (kopie van dat item). Hover/klik opent een submenu
  `.owt-template-sub` LOS onder body (kopie van omhulsel div[role=presentation] + menu + groep, zonder inhoud; binnen
  het menu werd het afgesneden). Kiezen op mousedown (Outlook sluit zijn menu bij een klik ernaast), plakken op de plek
  van de rechtsklik (`caretRangeFromPoint`). `ontvanger()` haalt onzichtbare tekens en icoontekens uit de naampil.
  Daarnaast, voor andere tekstvelden: "Template plakken" > per template een item (Chrome `contextMenus`, opgebouwd in
  background.js uit `gegevens.templates`, opnieuw bij elke wijziging). De klik stuurt `template-plakken` naar het
  tabblad; templates.js plakt dan op de plek van de cursor (rechtsklik zet de cursor), anders bovenaan.
- `modules/teller.js` (0.17.0): naast elk label in Favorieten het aantal GESPREKKEN met dat label in Postvak IN (wens
  gebruiker: wat je in de lijst ziet). Via `brug.js` soort `labelTellers`: één `FindItem` via service.svc op Postvak IN
  met alleen `item:Categories` en `item:ConversationId` (gemeten 2026-12-16: 52 mails in 42 ms; de OWA-sessie is er direct
  na het laden), anders REST per label (`$select=ConversationId`). Unieke gesprekken tellen. De brug stuurt
  `owt-brug-sessie` bij de eerste sessie, dan telt teller.js meteen. Getal als `data-owt-teller` op de treeitem, getoond met
  `::after` (stijl.css); `Ext.volg` zet het terug na opnieuw tekenen. Ververst bij laden, 2 s na een URL-wissel, na een
  labelwijziging op de open mail (`Hulp.categorieen()`, 1,5 en 5 s) en elke minuut. Bij hover zet Outlook rechts "…"
  (32px, 7px van de rand): getal dan op right 44px; zonder sessie (`geen-sessie`) elke 10 s opnieuw. Postvak IN: aantal uit de
  `title` "Postvak IN - 52 items (0 ongelezen)" (gemeten; het zichtbare getal is een span "[52]"); boven de drempel
  rood (`data-owt-vol`) en hooguit eens per `meldMin` minuten de melding `#owt-opruim`, steeds een andere grap uit
  `MELDINGEN` (met de voornaam van de gebruiker, op zijn verzoek; nooit twee keer dezelfde achter elkaar, index in
  `opruimLaatste`; tijd in `opruimMelding`). Instellen in het zijpaneel, direct onder de schakelaar Tellers (wens
  gebruiker; eerst een knop + modal in de RV-balk, dat vond hij te vol): `paneel.js` `inboxExtra()`, drempel (standaard 30)
  en herinnering (Nooit … 1x per dag, standaard 2 uur; `INBOX` in modules.js), opgeslagen bij elke wijziging in
  chrome.storage.local `inboxInstellingen` (local, zodat kern.js niet alle modules opnieuw draait; teller.js luistert mee).
  Velden zijn `div`s, geen `label`s (de groepsschakelaar telt `label input`). Knop "Voorbeeld in Outlook" stuurt
  `owt-opruim-voorbeeld` naar het Outlook-tabblad. Verborgen als Tellers uit staat.
- `modules/deeplink.js`: knop 🔗 naast de labels; `/id/<ItemID>` uit de URL -> `/mail/deeplink/read/<ItemID>`.
- `modules/instellingen.js` (niet in MODULES, altijd aan): knop ⚙ als laatste in de RV-balk -> `open-paneel`.
- `paneel.html/.js`: zijpaneel (ook options_page), schakelaars in groepen, met per (sub)groep een schakelaar die alles
  in één keer aan/uit zet (half aan = tussenstand). Sectie Gegevens (JSON) is weg sinds 0.16.0 (gebruiker: overbodig);
  de opgeslagen `gegevens` blijven werken, maar borden/labels/verbergen/focusSelectors zijn niet meer in het paneel te
  bewerken (links via het To-Do-icoon, templates via de modal). Bijwerken = zelfde blok als Simulise-RV (Controleren + Geforceerd, Instellen
  ingeklapt; wens gebruiker), met een rond statusicoon voor de statusregel (`#bw-kop[data-staat]`).
  `diagnose.js`: sectie Diagnose (aantal fouten, Rapport kopiëren, Logboek wissen).
  `diagnose.js`: sectie Diagnose (aantal fouten, Rapport kopiëren, Logboek wissen).
- **Mail in een nieuw venster**: Outlook vult een about:blank-venster vanuit het hoofdvenster; manifest heeft daarom
  `match_origin_as_fallback: true` (anders geen content scripts/stijl.css daar). Geen RV-balk zonder `#tablist`; zo'n
  venster meldt zich niet aan in `outlookTabs` (`window.opener`). Zie docs/outlook-pagina.md.
- **Zijpaneel bij Outlook als app (PWA)**: een appvenster heeft geen zijpaneel, maar `sidePanel.open` meldt daar
  wél "gelukt" (bij de gebruiker in 0.15.1: knop deed niets). Daarom stuurt ⚙ `app: Hulp.alsApp()` mee (display-mode
  standalone/window-controls-overlay/minimal-ui) en opent background.js dan meteen `paneel.html` als los popup-venster
  rechts in het Outlook-venster (`chrome.storage.session` `paneelVenster`; tweede klik op ⚙ sluit het). Lukt dat niet,
  dan als tabblad. De test bootst app-weergave na met sessionStorage `owt-test-app`.
- `background.js`, `github.js`, `bijwerken.js`, `map.js`, `welkom.*`: als in Simulise-RV (repo `apielotje/Outlook-RV`,
  tak main, tabs in `outlookTabs`, IndexedDB `outlook-rv`).
- `tools/test.js`: headless Chromium met nagebootste Outlook en GitHub.
- `tools/meet-outlook.js`: console-snippet dat de echte Outlook-pagina opmeet (geen onderdeel van de extensie).
- `tools/meet-api.js`: console-snippet dat meeluistert met de verzoeken van Outlook naar zijn eigen server
  (`service.svc`-acties, headernamen, opbouw van de inhoud, of het ID uit de adresbalk erin zit) bij label aan/uit,
  archiveren en doorsturen in de map sjablonen. Voorbereiding op een brug zoals `brug.js` in Simulise-RV, zodat labels,
  To-Do en archiveren achter de schermen kunnen in plaats van knoppen na te klikken. Geen tokens, adressen of tekst in het rapport.

## De echte Outlook-pagina
**Lees `docs/outlook-pagina.md` voordat je selectors, CSS of het invoegen van elementen aanpast.** Daar staat wat er
op 2026-12-13 in de echte Outlook is gemeten: indeling, `data-app-section`'s, aria-labels, id's, opstelvenster, menu
Categoriseren, thema-variabelen en wat de extensie daar nu fout doet (sectie Afwijkingen). Je kunt zelf niet in de
browser kijken: ga uit van dat bestand, niet van aannames. Past de pagina er niet meer bij, vraag de gebruiker
`tools/meet-outlook.js` te draaien en werk het bestand bij.

## Aanpak bij UI-wijzigingen (geleerd van 0.8.5/0.8.6)
- **Eerst meten, dan code.** Werk `docs/outlook-pagina.md` bij met de echte DOM vóór je selectors of CSS aanpast:
  welke ouder de breedte/hoogte bepaalt, `aria-level`s, icoonlettertype-tekens in `<i aria-hidden>`, labels
  (`data-icon-name="TagIconBundle"`), schuifbalk/padding en posities. Geen aannames.
- **Mock gelijk aan de meting.** Bouw `tools/test.js` na zoals de pagina echt is (flex-ouder, scroller, icoonletters,
  `aria-level`, labelkleuren) en test ook **opnieuw tekenen na hover**. Zet in de testmelding de gemeten waarden
  (breedte, hoogte, `display`, x-positie), zodat een fout meteen uitlegbaar is.
- **Layout: zit de maat op de juiste laag?** Een breedte/`flex-basis` op een kind van een flex-kolom kan de hoogte
  bepalen (NavigationPane werd 56px hoog en de mappen verdwenen). Zet de breedte op de ouder die de kolom bepaalt en
  geef het kind `flex: 1 1 auto; width: 100%`.
- **Iconen zijn soms tekst.** Fluent-iconen in de mappenlijst zijn glyphs uit een icoonlettertype in
  `<i aria-hidden="true">` (privégebied). Verberg niet blind alle tekst: sla `i`, `[aria-hidden]`,
  `svg/img/[role=img]` en private-use-tekens over; gebruik liever een icoonvak van vaste maat.
- **CSS boven injectie bij React-hertekenen.** Outlook tekent een map bij hover opnieuw; eigen spans/classes op die
  elementen verdwijnen dan. Los zulke dingen op met stabiele structuur-selectors (`[role=treeitem]`, `aria-level`,
  `:has(> [data-app-section=…])`) en CSS, niet met injecties.
- **Kleinste element voor identificatie.** Voor bijvoorbeeld het account: het kleinste element met een e-mailadres
  nemen, niet een ouder die ook alle mappen bevat.
- **Schrijf de `waarom` in CLAUDE.md/docs**, niet alleen de selector; anders maakt de volgende ronde dezelfde fout.

## Werkwijze voor agents zonder browser (OpenCode)
Wat in eerdere rondes misging, en hoe het wel moet:
- **Je ziet de echte pagina niet, dus raad niet.** Een selector of CSS-regel die in de test werkt, kan in Outlook
  niets doen of het verkeerde element raken. Twijfel je aan de opbouw: zeg dat, en vraag de gebruiker
  `tools/meet-outlook.js` te draaien (of een stuk HTML te plakken) vóór je bouwt.
- **Lees de vraag als het eindresultaat dat de gebruiker ziet.** "Ik wil het in het rechtermuisknopmenu" betekent ook:
  de oude plek (keuzelijst) weg. Vervang je iets, haal het oude dan weg; laat geen twee manieren naast elkaar staan
  tenzij de gebruiker dat vraagt.
- **Werkt het niet bij de gebruiker? Eerst de saaie oorzaken.** Staat de module aan (schakelaar in het zijpaneel,
  `STANDAARD` in modules.js is alleen de beginwaarde)? Draait de nieuwe versie (Bijwerken > Controleren, of herladen
  in `chrome://extensions`, nodig bij een nieuwe permissie)? Pas daarna de code wantrouwen.
- **Klein en meetbaar.** Eén wijziging per versie, met een test die controleert wat de gebruiker ziet (zichtbaar,
  breedte, kleur, positie, tekst), en in de testmelding de gemeten waarden. Een test die alleen controleert dat een
  element bestaat, vangt geen opmaakfouten.
- **Bootst de mock het echte gedrag na?** Bouw `tools/test.js` naar `docs/outlook-pagina.md`, niet naar je eigen code.
  Outlook tekent elementen opnieuw (hover, wisselen van mail): test ook dat.
- **Faalt een test: zoek de oorzaak, pas de test niet aan tot hij groen is.** Een test versoepelen mag alleen als de
  gebruiker het gedrag zelf zo wil (zoals een bredere kolom).
- **Eén poging die niet werkt is informatie.** Na twee mislukte pogingen op dezelfde manier: stop, schrijf op wat je
  weet en vraag de gebruiker om een meting, in plaats van een derde variant te gokken.
- **Zeg eerlijk wat je getest hebt.** "Tests slagen" is iets anders dan "werkt in Outlook"; noem het verschil.
- **Kleine valkuilen op deze pc (Windows, PowerShell 5.1):** bestanden niet via `Get-Content`/`Set-Content` zonder
  `-Encoding UTF8` (dan breken é en ë); een commitbericht met aanhalingstekens via `git commit -F bestand`; git hier met
  `-c safe.directory=E:/ai-sandbox/work/Outlook-RV`.

## Regels
- **Elke wijziging aan de extensie (js, html, css, manifest) die naar main gaat: versie in manifest.json ophogen**.
  Fix: laatste getal; iets nieuws: middelste getal en laatste op 0. Alleen README/CLAUDE.md/tools: niet ophogen.
- Voor elke push: `node tools/test.js` (in de cloud: `NODE_PATH=$(npm root -g) node tools/test.js`).
- **Een stap die kan mislukken, krijgt een foutcode**: `Hulp.fout(module, 'MODULE-WAT', 'tekst voor de gebruiker',
  {getallen})` en een regel in `docs/foutcodes.md`. Geen lege `catch {}` om een gebruikersactie heen, en geen
  "gelukt"-melding zonder dat het resultaat gecontroleerd is (zie todo.js). Nieuwe selector waar de extensie op
  leunt: ook in `ZELFTEST` (hulp.js) zetten, zodat het diagnoserapport hem meeneemt.
- **Werkt iets niet bij de gebruiker:** vraag eerst om het diagnoserapport (zijpaneel > Diagnose > Rapport kopiëren).
  Daar staan de versie, welke selectors ontbreken en de laatste foutcodes in.
- Nederlands in UI-teksten en commentaar.
- Native first: eerst kijken of het met Outlook zelf kan (categorieën, zoeken, sneltoetsen).
- Privacy (AVG): nooit afzenders, onderwerpen, berichtinhoud of ontvangers opslaan of versturen; alleen anonieme mail-ID's.
  Persoonlijke gegevens (borden, templates) alleen in chrome.storage, nooit in de repo (die is openbaar).
- Meekijken of testen in de echte Outlook (agent met browsertoegang): **alleen in de map `sjablonen`** (onder het
  eigen account), nooit in Postvak IN of andere mappen (AVG). Categorieën aan/uit zetten mag daar; zet een
  test-wijziging daarna terug. Geen namen of inhoud uit die mails in code, commits of docs.
- Niets naar externe servers behalve GitHub (alleen de eigen bestanden ophalen).
- Geen gegenereerde classes (`.ms-…`, `.fui-…`); eigen elementen met prefix `owt-`, duplicaten controleren.
