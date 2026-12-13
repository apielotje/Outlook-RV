importScripts('github.js');

/* Outlook-tabbladen onthouden (alleen nummers, geen URL's) zodat ze na een zelf-update ververst kunnen worden.
 * start.js meldt elk tabblad bij het laden en weer af bij het sluiten of wegnavigeren. */
let tabWacht = Promise.resolve();
function wijzigTabs(fn) {
  tabWacht = tabWacht.then(async () => {
    const { outlookTabs = [] } = await chrome.storage.local.get('outlookTabs');
    const set = new Set(Array.isArray(outlookTabs) ? outlookTabs : []);
    fn(set);
    await chrome.storage.local.set({ outlookTabs: [...set] });
  }).catch(() => {});
}

let herlaadUpdateBezig = false;
async function herlaadNaUpdate() {
  if (herlaadUpdateBezig) return;
  herlaadUpdateBezig = true;
  try {
    const { herlaadTabs } = await chrome.storage.local.get('herlaadTabs');
    if (!herlaadTabs) return;
    await chrome.storage.local.remove('herlaadTabs');
    const { outlookTabs = [] } = await chrome.storage.local.get('outlookTabs');
    for (const id of Array.isArray(outlookTabs) ? outlookTabs : []) {
      try { await chrome.tabs.reload(Number(id)); } catch { /* tab bestaat niet meer */ }
    }
  } finally {
    herlaadUpdateBezig = false;
  }
}
herlaadNaUpdate().catch(() => {});

chrome.runtime.onMessage.addListener((bericht, afzender) => {
  const id = afzender.tab?.id;
  if (id == null) return;
  if (bericht?.type === 'ext-tab') wijzigTabs((s) => s.add(id));
  else if (bericht?.type === 'ext-tab-weg') wijzigTabs((s) => s.delete(id));
});
chrome.tabs.onRemoved.addListener((tabId) => wijzigTabs((s) => s.delete(tabId)));

// Klik op het icoon van de extensie opent het zijpaneel (paneel.html).
chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }).catch(() => {});

// Welke vensters het zijpaneel open hebben. Het paneel (paneel.js) houdt zolang het open is een verbinding open
// ("zijpaneel") en zegt in welk venster het staat; sluit het, dan valt de verbinding weg. Stopt Chrome deze
// achtergrond tussendoor, dan maakt het paneel meteen opnieuw verbinding, zodat deze lijst weer klopt.
const openPanelen = new Map();   // windowId -> port
chrome.runtime.onConnect.addListener((port) => {
  if (port.name !== 'zijpaneel') return;
  port.onMessage.addListener((b) => { if (b?.windowId != null) { port.windowId = b.windowId; openPanelen.set(b.windowId, port); } });
  port.onDisconnect.addListener(() => { if (openPanelen.get(port.windowId) === port) openPanelen.delete(port.windowId); });
});

// Knop ⚙ in Outlook (modules/instellingen.js): zijpaneel open of dicht.
// Openen moet direct (zonder await), want Chrome staat het alleen toe meteen na een klik. Lukt het niet,
// dan openen we het paneel als tabblad.
chrome.runtime.onMessage.addListener((bericht, afzender) => {
  if (bericht?.type !== 'open-paneel') return;
  const tab = afzender.tab;
  const open = openPanelen.get(tab.windowId);
  if (open) { open.postMessage({ type: 'sluit' }); return; }
  chrome.sidePanel.open({ tabId: tab.id, windowId: tab.windowId })
    .catch(() => chrome.runtime.openOptionsPage());
});

// Elk uur kijken of er op GitHub een nieuwere versie staat (zie github.js); ook bij installeren, bijwerken en opstarten.
chrome.alarms.create('controleer', { delayInMinutes: 1, periodInMinutes: 60 });
chrome.alarms.onAlarm.addListener((a) => { if (a.name === 'controleer') GH.controleer(); });
chrome.runtime.onInstalled.addListener(({ reason }) => {
  GH.controleer();
  herlaadNaUpdate().catch(() => {});
  // Direct na het installeren: welkomstpagina om de extensiemap aan te wijzen (niet bij bijwerken of herladen).
  if (reason === 'install') chrome.tabs.create({ url: chrome.runtime.getURL('welkom.html') });
});
chrome.runtime.onStartup.addListener(() => { GH.controleer(); herlaadNaUpdate().catch(() => {}); });
