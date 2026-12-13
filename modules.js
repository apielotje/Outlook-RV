/* Lijst van modules. Wordt gelezen door de content scripts (kern.js) en door het zijpaneel (paneel.js).
 * Nieuwe module toevoegen:
 *   1. maak modules/<id>.js met Ext.register({ id, init, update, destroy })
 *   2. zet hieronder een regel in MODULES (met groep uit GROEPEN) en een standaardwaarde in STANDAARD
 *   3. zet het bestand in manifest.json bij content_scripts, vóór start.js
 */
globalThis.GROEPEN = [
  { id: 'interface', naam: 'Interface' },
  { id: 'mail', naam: 'Geopende mail', uitleg: 'Knoppen naast Doorsturen in de leesweergave' },
  { id: 'lijst', naam: 'Berichtenlijst' },
  { id: 'opstellen', naam: 'Opstellen' },
];

globalThis.MODULES = [
  { id: 'opschonen', groep: 'interface', naam: 'Interface opschonen', uitleg: 'Verbergt overbodige knoppen (Premium, Nu vergaderen, Mijn dag, advertenties) en je eigen extra selectors uit Gegevens', sleutel: 'opschonen' },
  { id: 'focus', groep: 'interface', naam: 'Focus-modus', uitleg: 'Knop ◧ Focus en Alt+Shift+F klappen de navigatie in en uit', sleutel: 'focus' },
  { id: 'todo', groep: 'mail', naam: 'To-Do router', uitleg: 'Menu ✓ To-Do: stuurt de mail door naar todo+{bord}-{lijst}@… (jij controleert en verstuurt)', sleutel: 'todo' },
  { id: 'labels', groep: 'mail', naam: 'Snel labelen', uitleg: 'Knoppen per label; de categorieën leest hij automatisch uit Outlook', sleutel: 'labels' },
  { id: 'deeplink', groep: 'mail', naam: 'Deeplink kopiëren', uitleg: 'Knop 🔗 kopieert de directe link (alleen het mail-ID) naar de open mail', sleutel: 'deeplink' },
  { id: 'filterbalk', groep: 'lijst', naam: 'Filterbalk', uitleg: 'Balk boven de berichtenlijst die met de zoekbalk van Outlook op category:"…" filtert', sleutel: 'filterbalk' },
  { id: 'templates', groep: 'opstellen', naam: 'Templates', uitleg: 'Keuzelijst boven het berichtveld; vult {naam}, {voornaam}, {achternaam}, {email} en {datum} in', sleutel: 'templates' },
];

/* Instellingen (chrome.storage.sync) met hun standaardwaarde. */
globalThis.STANDAARD = {
  opschonen: true,
  focus: true,
  todo: true,
  labels: true,
  deeplink: true,
  filterbalk: true,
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
  focusSelectors: ['[data-app-section="NavigationPane"]', '#LeftRail'],
};

/* todo+18-62@rubenkoops.nl */
globalThis.todoAdres = (todo, bord, lijst) => `${todo.prefix}+${bord}-${lijst}@${todo.domein}`;
