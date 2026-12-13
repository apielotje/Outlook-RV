/* Snel labelen: knoppen per label bij een geopende mail. Een klik opent het native menu Categoriseren van Outlook en
 * klikt de categorie met dezelfde naam aan (nog eens klikken = weghalen). De categorieën leest de module zelf uit dat
 * menu (namen alleen lokaal in chrome.storage); Gegevens > labels blijft voor eigen knoppen en kleuren. */
Ext.register({
  id: 'labels',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) { Hulp.weg('labels'); this.plaats(Ext); },

  /* Het native menu Categoriseren even onzichtbaar maken: we klikken er toch programmatisch in, de gebruiker hoeft
   * het niet te zien. visibility:hidden (geen display:none) houdt de items vindbaar en klikbaar. Ook de omlijsting
   * (de ouder van het menu, met de zwarte achtergrond) verbergen, anders flitst er een zwart blok. */
  verbergMenu() {
    if (document.getElementById('owt-label-stil')) return;
    const st = document.createElement('style');
    st.id = 'owt-label-stil';
    st.textContent = '[role="menu"][aria-label="Categoriseren"], [role="menu"][aria-label="Categorize"],'
      + ' #fluent-default-layer-host [role="menu"]:has([role="menuitemcheckbox"]),'
      + ' #fluent-default-layer-host div:has(> [role="menu"][aria-label="Categoriseren"]),'
      + ' #fluent-default-layer-host div:has(> [role="menu"][aria-label="Categorize"]) { visibility: hidden !important; }';
    (document.head || document.documentElement).append(st);
  },
  toonMenu() { document.getElementById('owt-label-stil')?.remove(); },

  /* Het menu blijft na een keuze open (je kunt er meer categorieën in aanvinken) en blijft ook dicht in de DOM staan
   * (de omlijsting krijgt dan visibility:hidden). Open of dicht lees je dus af aan aria-expanded van de knop; nog een
   * klik op de knop sluit het. Pas daarna mag het onzichtbaar-maken eraf. */
  async sluitMenu(knop) {
    const open = () => knop.getAttribute('aria-expanded') === 'true';
    if (!open()) return;
    knop.click();
    await Hulp.wachtOp(() => !open(), 1000, 50);
  },

  plaats(Ext) {
    const balken = Hulp.mailbalken();
    for (const { balk } of balken) {
      Hulp.sectie(balk, 'labels', (s) => {
        const lijst = Hulp.labelLijst(Ext.gegevens);
        if (!lijst.length) {
          s.append(Hulp.knop('🏷️ Categorieën laden', 'Categorieën uit het menu Categoriseren van Outlook inlezen', () => this.haalCategorieen()));
        } else {
          for (const l of lijst) {
            s.append(Hulp.knop(l.naam, `Categorie "${l.naam}" toewijzen of weghalen`, () => this.categorie(l.naam), l.kleur || '#888'));
          }
          s.append(Hulp.knop('↻', 'Categorieën uit Outlook opnieuw inlezen', () => this.haalCategorieen()));
        }
      });
    }
    if (balken.length) this.misschienInlezen(Ext);
  },

  /* De categorieën van Outlook veranderen zelden: hooguit één keer per dag het menu inlezen. */
  misschienInlezen(Ext) {
    if (this._bezig || this._geprobeerd) return;
    const oud = Number(Ext.gegevens.outlookCategorieenTijd || 0);
    if (Date.now() - oud < 24 * 60 * 60 * 1000) return;
    this.haalCategorieen();
  },

  /* Leest de categorieën uit het native menu Categoriseren (aria-label) en sluit het weer met dezelfde knop. */
  async haalCategorieen() {
    if (this._bezig) return;
    const { L, aria, eerste, zichtbaar, wachtOp, slaap, melding } = Hulp;
    const knop = eerste(document, aria('button', L.categoriseren));
    if (!knop) return;
    this._geprobeerd = true;
    this._bezig = true;
    try {
      this.verbergMenu();
      knop.click();
      const items = await wachtOp(() => {
        const gevonden = [...document.querySelectorAll('[role="menu"] [role="menuitemcheckbox"]')].filter(zichtbaar);
        return gevonden.length ? gevonden : null;
      }, 2500);
      const categorieen = [];
      const gezien = new Set();
      for (const item of items || []) {
        const naam = (item.getAttribute('aria-label') || item.innerText || item.textContent || '').replace(/\s+/g, ' ').trim();
        if (!naam || gezien.has(naam.toLowerCase())) continue;
        gezien.add(naam.toLowerCase());
        const sw = item.querySelector('[style*="background"]');
        categorieen.push({ naam, kleur: (sw && (sw.style.backgroundColor || sw.style.background)) || '' });
      }
      await this.sluitMenu(knop);
      if (!categorieen.length) return;
      const { gegevens } = await chrome.storage.local.get('gegevens');
      await chrome.storage.local.set({ gegevens: { ...(gegevens || {}), outlookCategorieen: categorieen, outlookCategorieenTijd: Date.now() } });
      melding(`${categorieen.length} Outlook-categorieën ingelezen als labels.`);
    } catch { /* menu niet gevonden of extensie herladen: volgende keer opnieuw */ }
    finally {
      await slaap(150);   // sluitanimatie niet laten flitsen
      this.toonMenu();
      this._bezig = false;
    }
  },

  async categorie(naam) {
    if (this._bezig) return;   // niet tegelijk met inlezen of een tweede klik
    const { L, aria, eerste, zichtbaar, wachtOp, zetWaarde, slaap, melding } = Hulp;
    const knop = eerste(document, aria('button', L.categoriseren));
    if (!knop) { melding('Knop "Categoriseren" niet zichtbaar. Zet hem in het lint (tab Start).'); return; }
    this._bezig = true;
    try {
      this.verbergMenu();
      knop.click();
      /* aria-label is de categorienaam; textContent staat er twee keer in en title ontbreekt. */
      const naamVan = (i) => (i.getAttribute('aria-label') || i.innerText || i.textContent || '').replace(/\s+/g, ' ').trim();
      const zoek = () => {
        const items = [...document.querySelectorAll('[role="menuitemcheckbox"], [role="menuitem"]')].filter(zichtbaar);
        return items.find((i) => naamVan(i) === naam)
          || items.find((i) => naamVan(i).toLowerCase() === naam.toLowerCase());
      };
      let item = await wachtOp(zoek, 2500);
      if (!item) {   // niet bij de recente categorieën: zoekveld in het menu gebruiken (als dat er is)
        const veld = eerste(document, '[role="menu"] input, [role="dialog"] input[type="text"]');
        if (veld) { veld.focus(); zetWaarde(veld, naam); item = await wachtOp(zoek, 2000); }
      }
      if (!item) {
        await this.sluitMenu(knop);
        melding(`Categorie "${naam}" niet gevonden. Maak hem in Outlook aan met precies deze naam.`);
        return;
      }
      const was = item.getAttribute('aria-checked') === 'true';
      item.click();
      await slaap(50);
      await this.sluitMenu(knop);   // Outlook laat het menu na een keuze open
      melding(was ? `Categorie "${naam}" weggehaald` : `Categorie "${naam}" toegewezen`);
    } finally {
      await slaap(150);   // sluitanimatie niet laten flitsen
      this.toonMenu();
      this._bezig = false;
    }
  },
  destroy() { this._stop?.(); Hulp.weg('labels'); },
});
