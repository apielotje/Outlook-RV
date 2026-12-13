/* Kern: modules registreren en aan- of uitzetten op basis van de instellingen.
 * Een module is een object { id, init(Ext), update(Ext)?, destroy(Ext)? }.
 *   init     wordt aangeroepen als de module aan gaat
 *   update   bij elke wijziging van de instellingen of gegevens, zolang de module aan staat
 *   destroy  als de module uit gaat: ruim alles op wat init heeft gemaakt
 *
 * Instellingen (modules aan/uit) staan in chrome.storage.sync, gegevens (borden, templates, labels, selectors)
 * in chrome.storage.local `gegevens`. Er wordt nooit iets uit je mail opgeslagen.
 */
(() => {
  if (globalThis.Ext) return;
  const modules = new Map();

  const Ext = {
    instellingen: { ...globalThis.STANDAARD },
    gegevens: structuredClone(globalThis.GEGEVENS),
    root: document.documentElement,

    register(mod) { modules.set(mod.id, { ...mod, actief: false }); },

    /* Voert fn uit zodra <body> bestaat (we starten al bij document_start). */
    klaar(fn) {
      if (document.body) fn();
      else document.addEventListener('DOMContentLoaded', fn, { once: true });
    },

    /* Roept fn aan als de pagina verandert (React bouwt delen steeds opnieuw op), uiterlijk wacht ms na de eerste
     * wijziging: de timer schuift niet op bij nieuwe wijzigingen. Geeft een functie terug om weer te stoppen. */
    volg(fn, wacht = 150) {
      let t = null;
      const mo = new MutationObserver(() => {
        if (t === null) t = setTimeout(() => { t = null; try { fn(); } catch (e) { console.warn('[Outlook RV]', e); } }, wacht);
      });
      Ext.klaar(() => mo.observe(document.body, { childList: true, subtree: true }));
      return () => { clearTimeout(t); t = null; mo.disconnect(); };
    },

    isAan(id) {
      const m = globalThis.MODULES.find((x) => x.id === id);
      return m ? Ext.instellingen[m.sleutel] !== false : true;
    },

    draai() {
      for (const mod of modules.values()) {
        const aan = Ext.isAan(mod.id);
        try {
          if (aan && !mod.actief) { mod.init(Ext); mod.actief = true; }
          else if (!aan && mod.actief) { mod.destroy?.(Ext); mod.actief = false; }
          else if (aan) mod.update?.(Ext);
        } catch (e) { console.warn(`[Outlook RV] module ${mod.id} faalde`, e); }
      }
    },

    async start() {
      const laad = async () => {
        const [inst, { gegevens }] = await Promise.all([
          chrome.storage.sync.get(globalThis.STANDAARD),
          chrome.storage.local.get('gegevens'),
        ]);
        Ext.instellingen = inst;
        Ext.gegevens = { ...structuredClone(globalThis.GEGEVENS), ...(gegevens || {}) };
        Ext.draai();
      };
      await laad();
      chrome.storage.onChanged.addListener((wijz, gebied) => {
        if (gebied === 'sync' || (gebied === 'local' && wijz.gegevens)) laad();
      });
    },
  };
  globalThis.Ext = Ext;
})();
