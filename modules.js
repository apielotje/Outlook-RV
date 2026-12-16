/* Lijst van modules. Wordt gelezen door de content scripts (kern.js) en door het zijpaneel (paneel.js).
 * Nieuwe module toevoegen:
 *   1. maak modules/<id>.js met Ext.register({ id, init, update, destroy })
 *   2. zet hieronder een regel in MODULES (met groep uit GROEPEN) en een standaardwaarde in STANDAARD
 *   3. zet het bestand in manifest.json bij content_scripts, vóór start.js
 */
globalThis.GROEPEN = [
  { id: 'interface', naam: 'Interface' },
  { id: 'mail', naam: 'Geopende mail', uitleg: 'Knoppen naast Doorsturen in de leesweergave' },
  { id: 'opstellen', naam: 'Opstellen' },
];

globalThis.MODULES = [
  { id: 'opschonen', groep: 'interface', naam: 'Interface opschonen', uitleg: 'Verbergt overbodige knoppen (Premium, Nu vergaderen, Mijn dag, Viva Insights, Apps, advertenties) en de losse samenvat-knop, maakt antwoordknoppen icoon-only en past je eigen extra selectors uit Gegevens toe', sleutel: 'opschonen' },
  { id: 'focus', groep: 'interface', naam: 'Focus-modus', uitleg: 'Knop ◧ Focus en Alt+Shift+F maken de mappenlijst smaller (alleen iconen) en verbergen het account', sleutel: 'focus' },
  { id: 'teller', groep: 'interface', naam: 'Tellers', uitleg: 'Aantal gesprekken in Postvak IN naast elk label in Favorieten; Postvak IN wordt rood boven je drempel, met af en toe een melding om op te ruimen; drempel en herinnering stel je hieronder in', sleutel: 'teller' },
  { id: 'todo', groep: 'mail', naam: 'To-Do router', uitleg: 'Menu ✓ To-Do naast de labels: vult Aan en de body (deeplink + labels), verstuurt direct en archiveert de originele mail', sleutel: 'todo' },
  { id: 'labels', groep: 'mail', naam: 'Snel labelen', uitleg: 'Knoppen per label; de categorieën leest hij automatisch uit Outlook', sleutel: 'labels' },
  { id: 'deeplink', groep: 'mail', naam: 'Deeplink kopiëren', uitleg: 'Knop 🔗 kopieert de directe link (alleen het mail-ID) naar de open mail', sleutel: 'deeplink' },
  { id: 'templates', groep: 'opstellen', naam: 'Templates', uitleg: 'Rechtermuisknop > Template plakken in het bericht, en knop 📝 Templates in de RV-balk om te kiezen en te beheren; vult {naam}, {voornaam}, {achternaam}, {email} en {datum} in', sleutel: 'templates' },
];

/* Inbox-instellingen van de module Tellers (chrome.storage.local `inboxInstellingen`), in het zijpaneel onder Tellers.
 * meldMin = hoe vaak de opruimherinnering mag komen (minuten; 0 = nooit). */
globalThis.INBOX = {
  standaard: { drempel: 30, meldMin: 120 },
  keuzes: [[0, 'Nooit'], [15, 'Elk kwartier'], [30, 'Elk half uur'], [60, 'Elk uur'], [120, 'Elke 2 uur'], [240, 'Elke 4 uur'], [1440, 'Eén keer per dag']],
};

/* Instellingen (chrome.storage.sync) met hun standaardwaarde. */
globalThis.STANDAARD = {
  opschonen: true,
  focus: true,
  teller: true,
  todo: true,
  labels: true,
  deeplink: true,
  templates: true,
};

/* Gegevens (chrome.storage.local `gegevens`), te bewerken in het zijpaneel. Dit zijn de standaardwaarden; je eigen
 * borden en templates staan alleen lokaal in Chrome, niet in deze (openbare) repo. */
globalThis.GEGEVENS = {
  todo: {
    prefix: 'todo',
    domein: 'rubenkoops.nl',
    borden: [
      // { id: 18, naam: 'Werk', lijsten: [{ id: 62, naam: 'Backlog' }] }
    ],
    /* Eenvoudige eigen linkjes: titel + e-mailadres waar de mail naartoe gaat. */
    links: [],
  },
  /* Eigen labels met een kleur (optioneel); de categorieën uit Outlook komen hier automatisch bij. */
  labels: [],
  /* Automatisch ingelezen uit het menu Categoriseren van Outlook (alleen lokaal; nooit in de repo). */
  outlookCategorieen: [],
  outlookCategorieenTijd: 0,
  templates: [
    { naam: 'Bedankt, kom erop terug', tekst: 'Beste {voornaam},\n\nBedankt voor je bericht. Ik kom er zo snel mogelijk bij je op terug.\n\nMet vriendelijke groet,\nRuben' },
  ],
  verbergen: [],
  focusSelectors: [],
};

/* todo+18-62@rubenkoops.nl */
globalThis.todoAdres = (todo, bord, lijst) => `${todo.prefix}+${bord}-${lijst}@${todo.domein}`;
