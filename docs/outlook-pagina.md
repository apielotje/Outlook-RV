# Outlook Web: wat er op de echte pagina staat

Gemeten op **2026-12-13** in Chrome op `outlook.cloud.microsoft/mail/` (zakelijk account, Nederlands, donker thema,
venster 1920x855, nieuw lint uitgeklapt) met Outlook RV 0.2.0 aan. Alleen structuur: geen namen, onderwerpen of
mailinhoud. Opnieuw meten: `tools/meet-outlook.js` (staat erin hoe).

Dit bestand is er voor agents die zelf niet in de browser kunnen kijken. Klopt iets niet meer: opnieuw meten en dit
bestand bijwerken, niet gokken.

## Indeling (van links naar rechts)

| Gebied | Selector | Positie (x,y breedte x hoogte) |
|---|---|---|
| Titelbalk met zoekveld | `#OwaTitleBar`, zoekveld `#topSearchInput` | bovenaan, hoogte ±48 |
| App-balk (E-mail, Agenda, To Do…) | `#LeftRail`, `[role=navigation][aria-label="left-rail-appbar"]` | 4,48 40 breed |
| Lint | `[data-app-section="Ribbon"]` = `[role=region][aria-label="Lint"]`, ook `#RibbonRoot` | 49,48 1863x137 |
| Copilot-knop in het lint | `[data-app-section="CopilotDabRibbon"]`, `#copilot-dab-main-button` | rechts in het lint |
| Upsell-balk | `[data-app-section="UpsellBannerSection"]` | onder het lint, hoogte 0 (leeg) |
| Mappen | `[data-app-section="NavigationPane"]`, `[role=region][aria-label="Navigatiedeelvenster"]`, boom `[role=tree]` | 50,185 246x671 |
| **Outlook RV lint-tab** | `#owt-rv-tab` in `#tablist` (vóór Start); balk `#owt-rv-balk` in de native `[role="tabpanel"]` | staat standaard aan |
| Berichtenlijst | `[data-app-section="MessageList"]`, `#MailList`, `[role=listbox]` (aria-label begint met "Berichtenlijst") | 410,185 381x671 |
| Leesvenster / opstellen | `[data-app-section="MailReadCompose"]` = `[role=main][aria-label="Leesvenster"]`, `#ReadingPaneContainerId` | 792,185 1128x671 |
| Meldingen | `[data-app-section="NotificationPane"]` | rechtsboven, 12x12 |

Er bestaan **geen** `[data-app-section="ConversationContainer"]`, `[data-app-section="ReadingPane"]`,
`[data-app-section="ads"]` of `#owaadbar` (wel in `hulp.js`/`stijl.css`; kunnen blijven als reserve, ze doen nu niets).

De focus-modus van de extensie maakt de mappenkolom 200px (breedte op de ouder van NavigationPane), toont mappen en
labels als icoon + naam en verbergt de kopregels, de accountregel met de inhoud daaronder (alle mappen), `#LeftRail`
en de afspraakherinnering. Op de RV-tab verdwijnt ook de hele tabrij `#TopBar` (Bestand, RV, Start, …); alleen de
RV-balk blijft (0.19.0). De mappen en labels zelf met alleen CSS, omdat Outlook een map bij hover opnieuw tekent.

Andere stabiele id's: `#app`, `#appContainer`, `#mainApp`, `#MainModule`, `#TopBar`, `#BottomBar`, `#tablist`
(lint-tabbladen), `#RightPaddle`, `#RibbonModeToggle`, `#mailListFilterMenu`, `#mailListSortMenu`,
`#folderPaneDroppableContainer`, `#favoritesRoot`, `#owaSettingsBtn_container`, `#EmptyState_MainMessage`,
`#fluent-default-layer-host` (hier komen menu's en dialogen in).

**Niet gebruiken:** id's met een mail-ID erin (`MSG_<id>_FROM`, `CONV_<id>_SUBJECT`), id's met een guid,
`fui-…`-id's en alle gegenereerde classes (`.fui-…`, `.___xxxx`, `.fxxxx`).

## Titelbalk
- Zoekveld: `input#topSearchInput[role=combobox]`, aria-label **"Zoek naar e-mail, vergaderingen, bestanden en meer"**.
  `input[aria-label="Zoeken"]` bestaat dus niet; `#topSearchInput` is de selector die werkt.
- Knoppen rechts: `#owaTeamsBtn_container`, `#owaTimePanelBtn_container` ("Mijn dag"), `#owaActivityFeedButton_container`
  ("Meldingen"), `#owaSyncButton_container`, `#owaSettingsBtn_container`, `#owaOverflowMenuBtn_container`,
  `#owa-me-control-container` (profiel).

## Lint (tab Start, mail geselecteerd)
Tabbladen: `[role=tab]` in `#tablist`: Start, Weergeven, Help; tijdens opstellen erbij: Bericht, Invoegen,
Tekst opmaken, Tekenen, Opties.

Knoppen (aria-label, allemaal `button`): **Nieuwe e-mail** (heette eerder "Nieuw"; gemeten 2026-12-16), Negeren, Blokkeren, Verwijderen, Archiveren, Ongewenste e-mail melden,
Aanmerken als phishing, Beantwoorden, Allen beantwoorden, **Doorsturen**, Vergadering, Delen met Teams, Verplaatsen,
Opruimen, Regels, Snelle stappen, Alles markeren als gelezen, **Categoriseren**, Vlag, Uitstellen, Beleid, Afdrukken,
Viva Insights, Ongedaan maken, "Navigatiedeelvenster verbergen", "Indeling wisselen".

### Eigen tab "RV" (vanaf 0.5.0)
- "Bestand" is een losse menuknop vóór `#tablist` (geen `[role=tab]`). De tabbladen zelf zijn `[role=tab]` in
  `#tablist` (gemeten: Start, Weergeven, Help, Prioriteit, Overige; tekst staat er soms dubbel in).
- De native lintinhoud zit in een `[role=tabpanel]` in `#BottomBar`, met daarin `#outerRibbonContainer`.
- Bij de RV-tab zet de extensie `html[data-owt-rv]`: de native inhoud blijft in de DOM (nodig om Categoriseren
  programmatisch te kunnen klikken) maar wordt absoluut en `visibility:hidden` gezet; `#owt-rv-balk` is dan het enige
  zichtbare kind van de tabpanel. De native tabs krijgen `aria-selected="false"` en geen actieve styling meer.
- Helemaal links in de RV-balk staat **Nieuw**; die klikt de native knop uit `Hulp.L.nieuw` (`Hulp.nieuwKnop()`), nu
  `button[aria-label="Nieuwe e-mail"]`.
- Naast ⚙ staat het To-Do-beheericoon (`img/todo-32x32.png`, via `web_accessible_resources`); het menu beheert
  `gegevens.todo.links` (titel + e-mailadres) en toont ook de borden/lijsten als bestaande adressen.

## Mappenlijst (gemeten 2026-12-13)
- Breedte zit op `[role=region][aria-label="Navigatiedeelvenster"]` (flex-kolom, max-width 400px); daarin
  `[data-app-section="NavigationPane"]`, daarin een scroller (padding-left 8px, schuifbalk 18px) met `[role=tree]`.
- Treeitems zijn broers, niet genest: kopregels hebben `aria-level="1"` (Favorieten met pijltje, het account,
  "Ga naar Groepen"), mappen `aria-level="2"`.
- Iconen zijn tekens uit een icoonlettertype (privégebied U+E000–U+F8FF) in `<i aria-hidden="true">`; een
  TreeWalker over tekst vindt ze dus ook. Labels (categorie-favorieten) hebben
  `i[data-icon-name="TagIconBundle"]` met twee lagen: donkere en lichte kleur van de categorie.
- Map = treeitem > div (icoonvak 54px, teken gecentreerd) + span naam (+ span aantal). Outlook tekent een treeitem
  bij hover opnieuw: aanpassingen aan de elementen zelf verdwijnen dan, CSS niet.
- Afspraak-herinnering rechtsboven in het lint: `#TopBar > div` met daarin het enige `button[role=menuitem]`.
- Het icoon staat ±29px ingesprongen (x 87 bij een boom op x 58): kolom van 64px zonder schuifbalk is het minimum.

## Berichtenlijst
- Kop: knoppen "Favoriete map", `#mailListFilterMenu` ("Filter"), `#mailListSortMenu` ("Gesorteerd: Op Datum").
- Items zijn `[role=option]` in de listbox. Hun aria-label bevat afzender en onderwerp: **nooit uitlezen of opslaan**.

## Leesweergave (mail geopend)
In `[role=main]` zit `[data-app-section="ItemContainer"]`. Daarin per bericht:

| Wat | Selector | Opmerking |
|---|---|---|
| Onderwerp, Van, Aan, datum | `[role=heading]` met id `CONV_…`/`MSG_…` | privé, niet gebruiken |
| Categoriepillen naast het onderwerp | broers ná het onderwerp-`span`; elk een `div` met daarin `[id^="fui-InteractionTag-"]` (achtergrond- en tekstkleur van de categorie), `button > span` = naam, tweede knop `aria-label="<naam> verwijderen"` | worden ververst ná de lijst links (merkbare vertraging) |
| Knoppen bovenaan het bericht | `[role=toolbar][aria-label="Berichtacties"]` | Reacties, Beantwoorden, Allen beantwoorden, Doorsturen, Meer berichtacties. **Beantwoorden/Allen beantwoorden/Doorsturen zijn `div[role=menuitem]`, geen `button`** (gemeten 2026-12-16) |
| Berichttekst (alleen lezen) | `div[role=document][aria-label="Berichttekst"]`, id `UniqueMessageBody_<n>` | **niet** contenteditable |
| Knoppen onderaan het bericht | `[role=toolbar][aria-label="Snelle acties"]` | Doorsturen is hier `button[role=menuitem]` |

Het bericht is hoger dan het venster: "Snelle acties" stond op y≈1111 bij een venster van 855 hoog, dus pas
zichtbaar na scrollen.

## Opstellen (Nieuw, Beantwoorden of Doorsturen)
Opent **in het leesvenster** (geen pop-up), in `[role=main]`.

| Wat | Selector |
|---|---|
| Aan | `div[contenteditable=true][aria-label="Aan"]`, in een `div[role=group]` |
| CC | `div[contenteditable=true][aria-label="CC"]` |
| Onderwerp | `input[aria-label="Onderwerp"]` |
| Berichttekst | `div[role=textbox][contenteditable=true][aria-label="Berichttekst"]` |
| Ouder van de editor | `#editorParent_<n>` (hier zet templates zijn `<select>`) |
| Knoppen | Verzenden, Meer verzendopties, Stel uw gevoeligheid in, Verwijderen (= concept weggooien, vraagt bevestiging), Pop-out, Sluiten |

De handtekening staat er meteen in en Outlook slaat het concept direct op ("Concept opgeslagen om …").

## Menu Categoriseren
- Knop: lint `button[aria-label="Categoriseren"]`. Menu: `[role=menu][aria-label="Categoriseren"]` in
  `#fluent-default-layer-host`.
- Categorieën: `[role=menuitemcheckbox]` met `aria-checked="true|false"` en **`aria-label` = de naam**. Geen `title`.
- `textContent` is de naam **twee keer** achter elkaar ("VergaderingVergadering": twee spans). `innerText.trim()` geeft
  de naam één keer. De module Snel labelen leest deze lijst (max. één keer per dag) en klikt de categorie aan terwijl
  het menu met `visibility:hidden` onzichtbaar is, zodat labelen direct lijkt.
- Onderaan `[role=menuitem]`: "Nieuwe categorie", "Categorieën beheren".
- Zoekveld in het menu: `input` met "Categorie zoeken".
- **Open of dicht: lees `aria-expanded` van de knop Categoriseren.** Het menu blijft na het sluiten in de DOM staan;
  dan krijgt zijn ouder (de omlijsting met zwarte achtergrond) `visibility:hidden`. `getClientRects()` geeft voor een
  dicht menu dus nog steeds iets terug: `Hulp.zichtbaar()` zegt dan ten onrechte "zichtbaar".
- **Een klik op een categorie laat het menu open** (je kunt er meer aanvinken). Dichtdoen: nog een `click()` op de
  knop Categoriseren, of een `keydown` Escape op het `[role=menu]` zelf (gemeten 2026-12-13, allebei werken; Escape op
  `document.activeElement` of `window` niet).
- Onzichtbaar labelen: verberg zowel het menu als zijn ouder
  (`#fluent-default-layer-host div:has(> [role="menu"][aria-label="Categoriseren"])`), anders flitst er een zwart
  blok. Zo gemeten: label aan of uit in ±175 ms zonder dat er iets in beeld komt.

## Thema (Fluent-variabelen)
Staan op `.fui-FluentProvider` (die class is stabiel, de rest niet). Gebruik ze in `stijl.css` zodat eigen knoppen
meekleuren met licht/donker, bv. `background: var(--colorNeutralBackground1, Canvas)`.

| Variabele | Donker thema |
|---|---|
| `--colorNeutralBackground1` | `#292929` |
| `--colorNeutralBackground2` | `#1f1f1f` |
| `--colorNeutralBackground3` | `#141414` |
| `--colorNeutralForeground1` | `#ffffff` |
| `--colorNeutralForeground2` | `#d6d6d6` |
| `--colorBrandBackground` | `#62ABF5` |
| `--colorBrandForeground1` | `#2B88D8` |
| `--colorNeutralStroke1` | `#666666` |
| `--borderRadiusMedium` | `4px` |
| `--fontSizeBase300` | `14px` |
| `--fontFamilyBase` | `'Segoe UI', 'Segoe UI Web (West European)', …` |

## Opschonen: wat er echt is
| Selector uit `stijl.css` | Gevonden |
|---|---|
| `[aria-label="Mijn dag"]` | ja (titelbalk), wordt verborgen |
| `[aria-label="Premium"]`, `"Upgrade naar Microsoft 365"`, `"Nu vergaderen"`, `[data-app-section="ads"]`, `#owaadbar` | nee (zakelijk account; op outlook.live.com kan het anders zijn) |

Kandidaten om te verbergen die er wel zijn: `[data-app-section="CopilotDabRibbon"]`, `[data-app-section="UpsellBannerSection"]`,
lintknoppen "Viva Insights", "Delen met Teams", app-balkknoppen "Copilot Chat", "Org Explorer", "Nieuwsbrieven".
Sinds 0.5.0 verbergt de extensie ook "Viva Insights" en "Apps"/"Alle apps", plus de losse knop "Maak een
samenvatting van dit e-mailbericht" (Copilot biedt die optie al); Beantwoorden, Allen beantwoorden en Doorsturen in
`[role=toolbar][aria-label="Berichtacties"]` tonen alleen hun icoon.

## Afwijkingen (in 0.2.0; opgelost in 0.2.1)

> Opgelost in 0.2.1: punten 1 t/m 6 hieronder (lijstbalk in MessageList, mailbalk na Berichtacties, labels via
> `aria-label`, menu sluiten via de Categoriseren-knop, zoeklabel/`MailReadCompose`, testmock gelijk aan deze pagina).
> De punten blijven staan als beschrijving van wat er in 0.2.0 misging.

1. **Lijstbalk staat als kolom naast de lijst.** `lijstbalk()` zet `#owt-lijstbalk` vóór
   `[data-app-section="MessageList"]`, maar die ouder is een flex-rij. Gevolg: een kolom van 110x671 links van de lijst
   in plaats van een balk erboven. Oplossing: de balk ín MessageList bovenaan zetten, of de ouder/balk zo stylen dat hij
   de volle breedte krijgt (`flex-basis:100%` werkt alleen met `flex-wrap`).
2. **Mailbalk staat onderaan de mail.** De eerste `button[aria-label="Doorsturen"]` in `[role=main]` is die in
   "Snelle acties" onderaan; de balk komt daarachter (y≈1143, buiten beeld). Beter: na
   `[role=toolbar][aria-label="Berichtacties"]` bovenaan het bericht.
3. **Labels vindt de categorie niet.** `labels.js` vergelijkt `title`/`textContent` met de naam; `title` ontbreekt en
   `textContent` is de naam dubbel. Vergelijk met `aria-label` (of `innerText.trim()`).
4. **Escape via `Hulp.toets`** sluit het menu Categoriseren niet (zie hierboven). Let op: Outlook sluit het menu
   ook **niet** zelf na een klik op een categorie (dat stond hier eerst verkeerd; tot en met 0.3.1 bleef het menu daarom
   open staan). Opgelost in 0.3.2: na de klik nog een klik op de knop Categoriseren, met `aria-expanded` als controle.
5. **`L.zoeken` en `LEESWEERGAVE`** bevatten labels/secties die niet bestaan. Werkt toch dankzij `#topSearchInput` en
   `[aria-label="Leesvenster"]`/`[role=main]`; voeg `[data-app-section="MailReadCompose"]` toe.
6. **`tools/test.js`** bootst een andere pagina na dan deze. Pas de nagebootste Outlook aan op de tabellen hierboven,
   dan vangen de tests de punten 1 t/m 3.

Goed bevonden: Aan (`contenteditable` in `role=group`), Berichttekst in opstellen, de template-keuzelijst in
`#editorParent_<n>`, de verberg-stijl `owt-verbergen` en `owt-focus-stijl`.

## Rechtsklikmenu in het berichtveld (gemeten 2026-12-13)
- Outlook roept `preventDefault()` aan op `contextmenu` in `div[contenteditable][aria-label="Berichttekst"]` en toont
  een eigen `[role=menu]` (in een `div[role=presentation]` direct onder body) > `[role=group]` > `[role=menuitem]` met
  aria-label Emoji, Kopiëren, Knippen, Plakken, Plakopties (aria-haspopup), Handtekening wijzigen, Handtekeningopties.
  Item = span (icoon, `<i>`) + span (tekst). Escape als keydown op het menu sluit het. Een Chrome-contextmenu-item
  verschijnt hier dus nooit.
- Een leeg nieuw bericht wordt direct als concept opgeslagen; testen = daarna weggooien (prullenbak in het
  opstelvenster, dan OK).

## Lint: tabs en knoppen (gemeten 2026-12-13, donker thema)
- Tab (`#tablist [role=tab]`): button 27px hoog, padding 6px, marge 2px, hoeken 4px; twee spans: zichtbare tekst
  (14px/400, `--colorNeutralForeground2` #d6d6d6) en een onzichtbare vette kopie die de breedte vasthoudt. Actief:
  tekst wit 600 en `::after` 2px hoog, 6px van de zijkanten, rond, `--colorCompoundBrandStroke` (#479ef5).
- Lintknop: 32px hoog, padding 5px, hoeken 4px, rand 1px doorzichtig, 14px/400, wit; hoofdknop (Nieuwe e-mail)
  achtergrond `--colorBrandBackground` (#115ea3). Lint-paneel 40px hoog.
- Thema-variabelen op body: `--colorSubtleBackgroundHover` #383838, `--colorSubtleBackgroundPressed` #2e2e2e,
  `--colorBrandBackgroundHover` #0f6cbd, `--borderRadiusMedium` 4px, `--fontFamilyBase` Segoe UI.
- In RV-modus schuift `#owt-rv-balk` 3px over de tabrij; een streepje op bottom 0 valt daardoor weg.

## Zoekbereik (gemeten 2026-12-13)
- Focus op `#topSearchInput` toont `#searchScopeButtonId` met de naam van de open map. Klik = menu met
  `[role=menuitemradio]` Alle mappen / Huidige map / Submappen (daarna mappen). Huidige map zoekt in de map waar je zat.
- Typen toont suggesties `[role=option][id^="searchSuggestion-"]`; een categorie heeft `[data-icon-name="TagIconBundle"]`,
  tekst = de naam en aria-label "Suggestie voor categorie - <naam>". Klik = categoriefilter in de zoekbalk (veld leeg).

## Labels in Favorieten (gemeten 2026-12-13)
- In `[data-app-section="NavigationPane"]` is elk label een `[role=treeitem][aria-level="2"]` met
  `i[data-icon-name="TagIconBundle"]` (twee `<i>`-lagen: donker en licht, de lichte is de labelkleur) en de naam in
  `:scope > span`. De treeitems zijn geen broers van hun kopregel; het blok Favorieten = alle treeitems na de eerste
  `aria-level="1"` tot de volgende. De DOM-volgorde is de volgorde op het scherm (slepen in Favorieten verandert hem).

## Verzoeken naar de server (gemeten 2026-12-15 met `tools/meet-api.js`, in de pagina)
Doel: labels, To-Do en archiveren achter de schermen doen (zoals `brug.js` in Simulise-RV) in plaats van te klikken.
- Outlook praat met `outlook.cloud.microsoft/owa/service.svc?action=<Actie>` (JSON, `__type` "…:#Exchange",
  `RequestServerVersion` V2018_01_08; de inhoud staat soms in de header `x-owa-urlpostdata` in plaats van de body) en
  met de REST-API `outlook.cloud.microsoft/api/v2.0/me/…` en `/api/beta/me/…`.
- Headers: `authorization: Bearer …` (~5170 tekens, ververst door Outlook zelf), `prefer: IdType="ImmutableId"`,
  `x-anchormailbox`, `x-owa-sessionid`, `x-tenantid`, `x-req-source: Mail`, `x-ms-appname: owa-reactmail`. Geen
  `x-owa-canary` gezien.
- Mail-ID in de adresbalk: 70 tekens URL-gecodeerd (68 gedecodeerd), begint met `AAkA` = **restImmutableEntryId**.
  Outlook zet zulke ID's zelf om met `POST /api/beta/me/translateExchangeIds`
  `{InputIds, SourceIdType:"restImmutableEntryId", TargetIdType:"ewsId"}` -> EWS-ID van 152 tekens (`AAMk…`).
- In de pagina zelf (fetch, XHR én de Performance-lijst) kwam bij label aan/uit en archiveren **geen** UpdateItem of
  MoveItem langs, wel FindCategoryDetails, FindItem enz. De wijzigende verzoeken gaan dus vermoedelijk via een worker
  (nog te meten: script plakken in de console-context van de worker).
- Tweede meting (zelfde dag, weer in de pagina): bij label aan, archiveren en terugzetten opnieuw geen UpdateItem/MoveItem;
  bij terugzetten alleen `SetFolderMruConfiguration` (lijst recente mappen, EWS-map-ID's van 116 tekens `AQMk…`) en
  `SaveExtensionSettings`. In de console staat bij de workers een **DataWorker** (outlook.cloud.microsoft) en `sw.js`
  (service worker); de wijzigingen gaan vermoedelijk via DataWorker.

### In de DataWorker (gemeten 2026-12-15)
De wijzigingen gaan via de **DataWorker** (zelfde `service.svc`, zelfde soort headers, inhoud in `x-owa-urlpostdata`).
Outlook werkt op **gesprekken**, niet op losse mails:
- **Label aan:** `ApplyConversationAction` met `ConversationActions: [{ __type: "ConversationAction:#Exchange",
  Action: "UpdateAlwaysCategorizeRule", ConversationId: { __type: "ItemId:#Exchange", Id: <80 tekens, AAQk…> },
  ConversationLastSyncTime: <datum>, Categories: [<naam>], ClearCategories: false, ProcessRightAway: true,
  ContextFolderId: { __type: "TargetFolderId:#Exchange", BaseFolderId: { __type: "FolderId:#Exchange", Id: <map, 120
  tekens, AQMk…> } } }], ReturnMovedItemIds: false`.
- **Label uit:** idem, met `CategoriesToRemove: [<naam>]` in plaats van `Categories`.
- Daarnaast `UpdateMasterCategoryList` met alleen `UpdateCategoryLastTimeUsedList: [<naam>]` (laatst gebruikt; niet
  nodig om te labelen). Het antwoord bevat wel de hele lijst categorieën met `Color` (getal) en `Id`.
- **Archiveren:** `ApplyConversationAction` met `Action: "Move"`, `ConversationId`, `ContextFolderId` (huidige map)
  en `DestinationFolderId` (Archief, 120 tekens `AAMk…`), `ReturnMovedItemIds: true`. Antwoord: `MovedItemIds` met
  het nieuwe item-ID (68 tekens `AAkA…`, zelfde vorm als in de adresbalk). Header-tijdzone daar `UTC`.
- Verder in de worker: `GetItem`, `GetConversationItems`, `FindConversation`, `GetFolder` (alleen lezen).
- Hoe we vanuit het ID in de adresbalk aan `ConversationId` en de map-ID's komen: zie "API-proef" hieronder.

### API-proef (meetApi.proef(), alleen lezen, 2026-12-15)
Met de headers van Outlooks eigen REST-verzoek (in de pagina, geen worker nodig):
- `GET /api/v2.0/me/messages/<ID uit adresbalk, gedecodeerd>?$select=ConversationId,ParentFolderId,Categories` -> 200.
  ConversationId 80 tekens `AAQk…` (zelfde vorm als in ApplyConversationAction), ParentFolderId 116 tekens `AQMk…`
  (de ContextFolderId in de worker was 120 tekens: vorm nog niet zeker), Categories aanwezig.
- `GET /api/v2.0/me/mailfolders/archive?$select=Id` -> 200, 120 tekens `AAMk…` (zelfde vorm als DestinationFolderId
  bij Archiveren).
Conclusie: de brug kan in de pagina draaien (zoals brug.js in Simulise-RV) met de headers van Outlooks eigen
`/api/…/me/`-verzoeken; het ID uit de adresbalk werkt direct in de REST-API.

### Geleerd bij het bouwen van brug.js (0.14.0-0.14.3)
- **Outlook leest elk `message`-bericht met `JSON.parse`** (luisteraar in `owa.*.js`). Een object via
  `window.postMessage` gaf in de console `"[object Object]" is not valid JSON`. Extensie en brug praten daarom via
  eigen CustomEvents op `document` met een JSON-tekst als detail (een tekst komt heel over tussen de wereld van de
  extensie en die van de pagina, een object niet). De mock in `tools/test.js` heeft die luisteraar ook.
- **Labels via de server werkten, maar waren te traag in beeld.** `ApplyConversationAction` met
  `UpdateAlwaysCategorizeRule` zette het label goed, maar de berichtenlijst toonde het pas na de melding van de server
  (seconden). Via het (onzichtbare) menu Categoriseren werkt Outlook zijn eigen lijst meteen bij. Labels gaan daarom
  weer via het menu (keuze gebruiker, 0.14.3). Vuistregel: via de server alleen voor dingen waar een paar seconden
  vertraging in de lijst niet uitmaakt (To-Do doorsturen, archiveren).
- **De brug heeft pas een sessie als Outlook zelf een verzoek heeft gedaan** (headers worden meegelezen, niet
  opgevraagd). Direct na verversen kan dat nog ontbreken; dan valt een module terug op klikken.
- **Menu's onzichtbaar maken:** `visibility:hidden` op het menu én zijn omlijsting (de directe ouder in
  `#fluent-default-layer-host`), anders flitst er een zwart blok. Let op: `innerText` is dan leeg; zoek items op
  `aria-label` of `textContent` (zonder icoontekens en onzichtbare tekens). Zo ook het menu Zoekbereik bij zoeken via
  Favorieten (`#owt-bereik-stil`, 0.14.2).
- **Nog te meten:** het verzoek voor doorsturen (To-Do). `meetApi` in de DataWorker plakken en één To-Do doorsturen.

## Gemeten 2026-12-16 (0.14.3, map sjablonen)
- **Lintknop "Nieuwe e-mail"**: `button[aria-label="Nieuw"]` gaf 0 treffers. `nieuw.js` vond hem nog (had "Nieuwe e-mail"
  als reserve), `templates.js` niet (zocht alleen "Nieuw"/"New"): een template kiezen zonder opstelvenster startte dus
  geen nieuw bericht. Sinds 0.15.0 zoeken beide via `Hulp.nieuwKnop()` / `Hulp.L.nieuw`.
- **Doorsturen in Berichtacties** is een `div[role=menuitem]` (geen `button`). `Hulp.doorsturenKnop()` zocht alleen
  `button` en viel daardoor terug op `button[role=menuitem]` in "Snelle acties" onderaan (werkte, maar bij toeval).
  Sinds 0.15.0 zoekt hij ook `[role=menuitem]` en kiest Berichtacties eerst.
- **Ontvanger na Enter in Aan** (doorsturen, adres getypt met `execCommand('insertText')`, dan Enter): de ontvanger
  staat als pil **in** het `div[contenteditable][aria-label="Aan"]`:
  `span[aria-label="<weergavenaam> <adres>"] > span > span (leeg teken) + span "<weergavenaam> <adres>" + i (icoon)`.
  Daarnaast in de `role=group` een `div[role=status]` "<weergavenaam> toegevoegd.". De To-Do router controleert
  sinds 0.15.0 met `Hulp.ontvangers()` (adressen uit `[aria-label*="@"]` in het veld) dat dit precies het To-Do-adres
  is vóór hij op Verzenden klikt.
- **Wanneer Enter in Aan werkt**: na typen zet Outlook `aria-controls` op het Aan-veld, naar een lijst met
  `[role=option]`-suggesties (verschijnt na ±180 ms). Enter **vóór** die lijst er is, doet niets: met een vaste 200 ms
  (zoals tot 0.14.3) kwam er geen pil, ook niet na 2,5 s; pas een tweede Enter gaf hem (120 ms). Wachten op de lijst plus
  150 ms gaf drie keer op rij binnen ±60 ms de goede pil. Enter kiest de **bovenste suggestie** (er stonden er 3), dus
  de ontvanger moet na Enter gecontroleerd worden. Verzenden is pas actief als er een pil staat.
- **`execCommand('insertHTML')` in het berichtveld** (doorsturen, cursor bovenaan): geeft `true` terug en de tekst
  staat er direct in (`textContent`, ook na 500 ms). De controles `TODO-BODY` en `TPL-INVOEGEN` leunen daarop.
- **Concept weggooien**: knop `button[aria-label="Verwijderen"]` in dezelfde groep als Verzenden (in het lint staat dan
  geen Verwijderen), daarna dialoog "Bericht verwijderen" met OK/Annuleren.
- Niet gemeten (zou echt versturen/archiveren): wat Outlook na Verzenden en na Archiveren laat zien. De To-Do router
  gaat ervan uit dat het opstelvenster dichtgaat en dat Outlook na archiveren naar een andere mail gaat (andere URL);
  gebeurt dat niet, dan meldt hij `TODO-VERZONDEN` of `TODO-ARCHIEF` (zie docs/foutcodes.md).

## Mail in een nieuw venster (gemeten 2026-12-16)
- Dubbelklik op een mail: Outlook roept `window.open('about:blank', '_blank', 'location=0,menubar=0,…')` aan en vult dat
  venster vanuit het hoofdvenster (React rendert erin). Het kopieert alle `<style>`-tags van het hoofdvenster mee
  (ook `#owt-verbergen`, `#owt-focus-stijl`) en zet `data-owt-rv` op `<html>`, maar Chrome laadt daar **geen content
  scripts en geen stijl.css** (about:blank valt niet onder de `matches`). Gevolg tot en met 0.14.3: samenvat-knop en
  knopteksten terug, geen labels/To-Do/deeplink.
- **Geen `[role=main]`** in dat venster: het onderwerp zit in `#ItemReadingPaneContainer` binnen
  `[data-app-section="Form_Content"]` (in het hoofdvenster bestaat Form_Content niet; het lint valt erbuiten). Tot
  0.15.0 stond die niet in `Hulp.LEESWEERGAVE`, dus laadde de extensie wel (opschonen werkte) maar kwam er geen kopbalk.
- In het venster: `[role=heading][id$="_SUBJECT"]`, `[role=toolbar]` Berichtacties (Doorsturen = `div[role=menuitem]`) en
  Snelle acties, een eigen lint met o.a. Archiveren, Categoriseren, Verwijderen (geen `#tablist`), `data-app-section`
  CopilotDabRibbon, Form_Content, ItemContainer.
- Oplossing 0.15.0: `"match_origin_as_fallback": true` op de content scripts in manifest.json; dan laadt Chrome ze ook
  in een about:blank-venster met de oorsprong van Outlook. Geen RV-balk daar (`Hulp.rvbalk()` geeft null zonder
  `#tablist`) en het venster wordt niet aangemeld voor herladen na een update (`start.js`, `window.opener`).
- Niet gemeten met 0.15.0 erin: of labelen en To-Do in dat venster werken (menu Categoriseren en het opstelvenster
  kunnen daar anders zijn). Lukt het niet, dan komt er een foutcode.

## Postvak IN en tellers per label (gemeten 2026-12-16)
- Postvak IN in de mappenlijst: `[role=treeitem][data-folder-name="postvak in"]` met
  `title="Postvak IN - 52 items (0 ongelezen)"`. Het zichtbare getal is een losse `span` "[52]" (grijs, 600), met een
  broer-span "items"; bij deze gebruiker toont Outlook het totaal aantal items, niet ongelezen.
- Aantal per categorie via REST met Outlooks eigen headers: `GET /api/v2.0/me/mailfolders/inbox/messages?$filter=
  Categories/any(c:c eq '<naam>')&$select=ConversationId&$top=500` -> 200, ±80 ms per label. Unieke ConversationId's =
  gesprekken (in deze meting bv. 19 mails = 14 gesprekken). Outlook doet niet direct na het laden een REST-verzoek; na
  het openen van een mail wel (dan heeft de brug headers).
- **Tellen via service.svc** (zelfde dag): `FindItem` met `ParentFolderIds: [DistinguishedFolderId inbox]`,
  `ItemShape: IdOnly + AdditionalProperties item:Categories, item:ConversationId`, `Paging IndexedPageView` (max 1000) ->
  alle 52 mails in 42 ms, met `TotalItemsInView` en `IncludesLastItemInRange`; LD gaf 15 gesprekken, gelijk aan REST.
  De OWA-sessie (headers van service.svc) is er direct na het laden; REST vaak pas na het openen van een mail.
  Niet bruikbaar: `FindConversation` met een restriction op categorieën (`item:Categories` geeft 0, conversation-velden
  geven ErrorUnsupportedPathForQuery; zonder filter wel: 32 gesprekken in Postvak IN) en `FindCategoryDetails`
  (`ItemCount`/`UnreadCount` per categorie voor de hele mailbox, losse mails).
