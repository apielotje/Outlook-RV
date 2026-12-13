/* Welkomstpagina, opent vanzelf direct na het installeren (background.js). Laat je meteen de extensiemap
 * aanwijzen, nu je nog weet waar je de extensie hebt uitgepakt. De map wordt bewaard via map.js. */
(() => {
  const $ = (id) => document.getElementById(id);

  function melding(tekst, fout = false) {
    $('melding').textContent = tekst;
    $('melding').classList.toggle('fout', fout);
  }

  async function toon() {
    const map = await ExtMap.lees();
    document.body.classList.toggle('klaar', !!map);
    $('stap-map').classList.toggle('gedaan', !!map);
    $('mapnaam').textContent = map ? map.name : '';
  }

  async function klaar() {
    await chrome.storage.local.set({ mapGewijzigd: Date.now() });   // een open zijpaneel ziet de nieuwe map dan ook
    melding('');
    await toon();
  }

  $('kies').addEventListener('click', async () => {
    $('kies').disabled = true;
    try {
      const dir = await ExtMap.kies();
      if (dir) await klaar();
    } catch (e) {
      melding(e.code === 'kan-hier-niet' ? 'Kiezen lukte niet. Probeer het nog eens, of kies de map later in het zijpaneel.' : e.message, true);
    }
    $('kies').disabled = false;
  });

  /* Voor de test (tools/test.js): een gekozen map doorgeven zonder kiesvenster. */
  globalThis.Welkom = {
    async gekozen(dir) {
      try { await ExtMap.gekozen(dir); await klaar(); }
      catch (e) { melding(e.message, true); }
    },
  };

  toon();
})();
