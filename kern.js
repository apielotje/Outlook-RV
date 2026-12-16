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
      const bron = Ext._huidig || '?';   // welke module dit aanvroeg (gezet door draai), voor het logboek
      const mo = new MutationObserver(() => {
        if (t === null) t = setTimeout(() => { t = null; try { fn(); } catch (e) { Ext.meldFout(bron, 'VOLG-FOUT', e); } }, wacht);
      });
      Ext.klaar(() => mo.observe(document.body, { childList: true, subtree: true }));
      return () => { clearTimeout(t); t = null; mo.disconnect(); };
    },

    isAan(id) {
      const m = globalThis.MODULES.find((x) => x.id === id);
      return m ? Ext.instellingen[m.sleutel] !== false : true;
    },

    /* Onverwachte fout in een module: in de console én in het logboek (zonder melding: dat zou bij elke
     * paginawijziging opnieuw komen). Het logboek telt herhalingen op. */
    meldFout(module, code, e) {
      console.warn(`[Outlook RV] ${module} ${code}`, e);
      try { globalThis.Hulp?.log(module, code, { fout: e?.message || String(e) }); } catch { /* logboek zelf kapot */ }
    },

    draai() {
      for (const mod of modules.values()) {
        const aan = Ext.isAan(mod.id);
        let stap = 'update';
        Ext._huidig = mod.id;
        try {
          if (aan && !mod.actief) { stap = 'init'; mod.init(Ext); mod.actief = true; }
          else if (!aan && mod.actief) { stap = 'destroy'; mod.destroy?.(Ext); mod.actief = false; }
          else if (aan) mod.update?.(Ext);
        } catch (e) { Ext.meldFout(mod.id, `MODULE-${stap.toUpperCase()}`, e); }
        Ext._huidig = null;
      }
    },

    /* Voor het diagnoserapport: welke modules er zijn en of ze aan en actief zijn. */
    status() {
      return [...modules.values()].map((m) => ({ id: m.id, aan: Ext.isAan(m.id), actief: !!m.actief }));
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
      /* Het zijpaneel vraagt een diagnose (knop "Rapport kopiëren"): zelftest van de selectors, modules en brug.
       * Alleen structuur en getallen; zie Hulp.zelftest. */
      chrome.runtime.onMessage.addListener((b, _afzender, antwoord) => {
        if (b?.type !== 'owt-diagnose') return;
        (async () => {
          const brug = await globalThis.Hulp.api('status', {}, 1500);
          antwoord({
            host: location.host, app: Hulp.alsApp(), taal: document.documentElement.lang || '', rvTab: Ext.root.hasAttribute('data-owt-rv'),
            focus: Ext.root.hasAttribute('data-owt-focus'), modules: Ext.status(),
            brug: brug.ok ? brug.data : { fout: brug.fout }, zelftest: globalThis.Hulp.zelftest(),
          });
        })().catch((e) => antwoord({ fout: String(e?.message || e) }));
        return true;   // antwoord komt later
      });
    },
  };
  globalThis.Ext = Ext;
})();
