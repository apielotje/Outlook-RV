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
// Openen moet direct (zonder await), want Chrome staat het alleen toe meteen na een klik.
// Outlook als app (PWA; de knop stuurt app: true, uit display-mode): een appvenster heeft geen zijpaneel, en
// sidePanel.open meldt daar toch "gelukt" (in 0.15.1 bij de gebruiker: knop deed niets). Dan meteen het paneel als
// klein los venster rechts in het Outlook-venster; nog een klik sluit dat venster weer. Lukt ook dat niet, dan als tabblad.
const PANEEL_BREED = 420;
async function paneelVenster(windowId) {
  const { paneelVenster: oud } = await chrome.storage.session.get('paneelVenster');
  if (oud != null) {
    try { await chrome.windows.remove(oud); await chrome.storage.session.remove('paneelVenster'); return; }
    catch { /* venster bestaat niet meer: nieuw openen */ }
  }
  let plek = {};
  try {
    const w = await chrome.windows.get(windowId);
    const breed = Math.min(PANEEL_BREED, w.width);
    plek = { left: w.left + w.width - breed, top: w.top + 40, width: breed, height: Math.max(300, w.height - 40) };
  } catch { plek = { width: PANEEL_BREED, height: 700 }; }
  const basis = { url: chrome.runtime.getURL('paneel.html'), type: 'popup', focused: true };
  // Valt de plek buiten het scherm (Chrome weigert dan), dan zonder plek.
  const nieuw = await chrome.windows.create({ ...basis, ...plek }).catch(() => chrome.windows.create({ ...basis, width: PANEEL_BREED, height: 700 }));
  await chrome.storage.session.set({ paneelVenster: nieuw.id });
}
chrome.windows.onRemoved.addListener(async (id) => {
  const { paneelVenster: v } = await chrome.storage.session.get('paneelVenster');
  if (v === id) await chrome.storage.session.remove('paneelVenster');
});
chrome.runtime.onMessage.addListener((bericht, afzender) => {
  if (bericht?.type !== 'open-paneel') return;
  const tab = afzender.tab;
  const open = openPanelen.get(tab.windowId);
  if (open) { open.postMessage({ type: 'sluit' }); return; }
  if (bericht.app) { paneelVenster(tab.windowId).catch(() => chrome.runtime.openOptionsPage()); return; }
  chrome.sidePanel.open({ tabId: tab.id, windowId: tab.windowId })
    .catch(() => paneelVenster(tab.windowId))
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

/* Rechtermuisknop in een tekstveld van Outlook: "Template plakken" met per template een item. De lijst volgt
 * chrome.storage.local `gegevens.templates`; de klik gaat naar modules/templates.js in dat tabblad. */
const OUTLOOK = ['https://outlook.cloud.microsoft/*', 'https://outlook.office.com/*', 'https://outlook.live.com/*'];
let menuWacht = Promise.resolve();
function bouwTemplateMenu() {
  menuWacht = menuWacht.then(async () => {
    await chrome.contextMenus.removeAll();
    const { gegevens } = await chrome.storage.local.get('gegevens');
    const lijst = Array.isArray(gegevens?.templates) ? gegevens.templates : [];
    const basis = { contexts: ['editable'], documentUrlPatterns: OUTLOOK };
    chrome.contextMenus.create({ ...basis, id: 'owt-template', title: 'Template plakken', enabled: lijst.length > 0 });
    lijst.forEach((t, i) => chrome.contextMenus.create({ ...basis, id: `owt-template-${i}`, parentId: 'owt-template', title: String(t?.naam || `Template ${i + 1}`).slice(0, 60) }));
  }).catch(() => {});
}
chrome.runtime.onInstalled.addListener(bouwTemplateMenu);
chrome.runtime.onStartup.addListener(bouwTemplateMenu);
chrome.storage.onChanged.addListener((w, gebied) => { if (gebied === 'local' && w.gegevens) bouwTemplateMenu(); });
chrome.contextMenus.onClicked.addListener((info, tab) => {
  const m = /^owt-template-(\d+)$/.exec(String(info.menuItemId));
  if (!m || tab?.id == null) return;
  chrome.tabs.sendMessage(tab.id, { type: 'template-plakken', index: Number(m[1]) }, { frameId: info.frameId ?? 0 }).catch(() => {});
});
