// Start alle modules. Dit bestand staat als laatste in manifest.json.
Ext.start();

/* Meld dit tabblad aan de achtergrond, zodat na een zelf-update de Outlook-tabbladen ververst kunnen worden.
 * Alleen het tabbladnummer wordt onthouden; geen URL (daar staat het mail-ID in). */
try {
  // Een mail in een nieuw venster (about:blank dat Outlook vanuit het hoofdvenster vult, gemeten 2026-12-16) niet
  // aanmelden: na een update herladen geeft daar een leeg venster.
  if (window.opener) throw new Error('los mailvenster');
  chrome.runtime.sendMessage({ type: 'ext-tab' })?.catch?.(() => {});
  addEventListener('pagehide', () => {
    try { chrome.runtime.sendMessage({ type: 'ext-tab-weg' })?.catch?.(() => {}); } catch { /* extensie al herladen */ }
  }, { once: true });
} catch { /* extensie al herladen */ }
