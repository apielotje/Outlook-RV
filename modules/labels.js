/* Snel labelen: knoppen per label bij een geopende mail. De labels komen bij elke paginalading uit Favorieten in de
 * mappenlijst (volgorde en kleur daarvan); staan daar geen labels, dan uit het menu Categoriseren. Een klik opent het native menu Categoriseren van Outlook en
 * klikt de categorie met dezelfde naam aan (nog eens klikken = weghalen). De categorieën leest de module zelf uit dat
 * menu (namen alleen lokaal in chrome.storage); Gegevens > labels blijft voor eigen knoppen en kleuren. */
Ext.register({
  id: 'labels',
  init(Ext) {
    this._klikFav = (e) => this.favorietKlik(e);
    window.addEventListener('click', this._klikFav, true);
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) {
    Hulp.weg('labels');
    this.plaats(Ext);
  },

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
    this._ext = Ext;
    this.leesFavorieten(Ext);
    const koppen = Hulp.onderwerpen();
    for (const onderwerp of koppen) this.kopbalk(Ext, onderwerp);
    if (koppen.length) this.misschienInlezen(Ext);
  },

  /* Opgeslagen labels (lokaal) worden meteen gebruikt; de labels uit Favorieten in de mappenlijst (treeitems met het tag-icoon
   * i[data-icon-name="TagIconBundle"], gemeten 2026-12-13; DOM-volgorde = schermvolgorde), in die volgorde en met de lichte kleur van hun icoon.
   * Geen menu nodig; alleen namen en kleuren, lokaal in chrome.storage. Alleen opslaan als er iets veranderd is. */
  leesFavorieten(Ext) {
    const lijst = this.favorieten();
    if (!lijst) return;
    this._favGezien = true;
    const sleutel = (l) => l.map((c) => c.naam + '=' + c.kleur).join('|');
    const oud = Ext.gegevens.outlookCategorieen || [];
    if (sleutel(oud) === sleutel(lijst) && Ext.gegevens.outlookCategorieenBron === 'favorieten') { clearTimeout(this._favTimer); return; }
    // Anders dan opgeslagen (eerste keer, versleept of verwijderd): na 1 s nog eens kijken, pas dan opslaan. Zo wordt
    // een half getekende mappenlijst (tijdens laden of slepen) niet bewaard.
    clearTimeout(this._favTimer);
    this._favTimer = setTimeout(() => {
      const nu = this.favorieten();
      if (!nu || sleutel(nu) !== sleutel(lijst)) return;
      chrome.storage.local.get('gegevens').then(({ gegevens }) => chrome.storage.local.set({ gegevens: {
        ...(gegevens || {}), outlookCategorieen: nu, outlookCategorieenBron: 'favorieten', outlookCategorieenTijd: Date.now(),
      } })).catch(() => {});
    }, 1000);
  },

  /* Klik op een label in Favorieten: niet de categoriemap van Outlook openen (die toont alle mappen), maar zoeken op
   * die categorie in de map waar je zat. Zoekbereik: #searchScopeButtonId > menuitemradio "Huidige map" (gemeten
   * 2026-12-13; de gebruiker heeft bevestigd dat dat in de open map zoekt). Vangt de klik in de capture-fase op window,
   * vóór React. */
  favorietKlik(e) {
    if (e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey) return;
    const item = e.target.closest?.('[data-app-section="NavigationPane"] [role="treeitem"]');
    if (!item || !item.querySelector('[data-icon-name="TagIconBundle"]')) return;
    const alle = [...document.querySelectorAll('[data-app-section="NavigationPane"] [role="treeitem"]')];
    const kop = alle.findIndex((i) => i.getAttribute('aria-level') === '1');
    const eind = alle.findIndex((i, n) => n > kop && i.getAttribute('aria-level') === '1');
    const n = alle.indexOf(item);
    if (kop < 0 || n <= kop || (eind >= 0 && n >= eind)) return;
    const naam = ((item.querySelector(':scope > span') || item).textContent || '')
      .replace(/[\uE000-\uF8FF\u200B-\u200F\u2060-\u206F\uFEFF]/g, '').replace(/\s+/g, ' ').trim();
    if (!naam) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    this.zoekInMap(naam);
  },

  async zoekInMap(naam) {
    const { wachtOp, slaap, zetWaarde, toets } = Hulp;
    const veld = document.getElementById('topSearchInput');
    if (!veld) { Hulp.fout('labels', 'ZOEK-VELD', 'Zoekbalk niet gevonden.'); return; }
    veld.focus();
    veld.click();
    const bereik = await wachtOp(() => document.getElementById('searchScopeButtonId'), 1500);
    if (bereik) {
      if (!/^(Huidige map|Current folder)$/i.test(bereik.innerText.trim())) {
        // Het menu Zoekbereik even onzichtbaar (zoals het menu Categoriseren bij labels), anders flitst het op.
        // visibility:hidden houdt de items klikbaar. Zelfde omlijsting-truc als verbergMenu().
        if (!document.getElementById('owt-bereik-stil')) {
          const st = document.createElement('style');
          st.id = 'owt-bereik-stil';
          st.textContent = '[role="menu"]:has([role="menuitemradio"]), #fluent-default-layer-host div:has(> [role="menu"] [role="menuitemradio"]) { visibility: hidden !important; }';
          (document.head || document.documentElement).append(st);
        }
        bereik.click();
        const keuze = await wachtOp(() => [...document.querySelectorAll('[role="menuitemradio"]')]
          .find((o) => /^(Huidige map|Current folder)$/i.test((o.textContent || '').replace(/[\uE000-\uF8FF\u200B-\u200F\u2060-\u206F\uFEFF]/g, '').replace(/\s+/g, ' ').trim())), 1500);
        // textContent, geen innerText: die is leeg bij visibility:hidden. Icoontekens en onzichtbare tekens eruit.
        if (keuze) keuze.click();
        else { toets(document.activeElement || document.body, 'Escape'); Hulp.fout('labels', 'ZOEK-BEREIK', 'Keuze "Huidige map" niet gevonden; zoekt in de standaardmap.'); }
        await slaap(150);   // sluitanimatie niet laten flitsen
        document.getElementById('owt-bereik-stil')?.remove();
      }
    }
    // category:"<naam>" + Enter: meteen. (De categorie-suggestie aanklikken kan ook, maar wacht op de server en was
    // merkbaar trager; 0.13.1.)
    veld.focus();
    zetWaarde(veld, `category:"${naam}"`);
    await slaap(50);
    toets(veld, 'Enter');
  },

  /* De labels in het blok Favorieten, of null als die (nog) niet getekend zijn. */
  favorieten() {
    // Alleen het eerste blok (Favorieten): de treeitems na de eerste kopregel (aria-level 1) tot de volgende.
    const alle = [...document.querySelectorAll('[data-app-section="NavigationPane"] [role="treeitem"]')];
    const kop = alle.findIndex((i) => i.getAttribute('aria-level') === '1');
    if (kop < 0) return null;
    const eind = alle.findIndex((i, n) => n > kop && i.getAttribute('aria-level') === '1');
    const items = alle.slice(kop + 1, eind < 0 ? undefined : eind).filter((i) => i.querySelector('[data-icon-name="TagIconBundle"]'));
    if (!items.length) return null;
    const lijst = [];
    const gezien = new Set();
    for (const item of items) {
      const naam = ((item.querySelector(':scope > span') || item).textContent || '')
        .replace(/[\uE000-\uF8FF\u200B-\u200F\u2060-\u206F\uFEFF]/g, '').replace(/\s+/g, ' ').trim();
      if (!naam || gezien.has(naam.toLowerCase())) continue;
      gezien.add(naam.toLowerCase());
      const lagen = [...item.querySelectorAll('[data-icon-name="TagIconBundle"] i')].filter((i) => !i.children.length);
      const kleur = lagen.length ? getComputedStyle(lagen[lagen.length - 1]).color : '';
      lijst.push({ naam, kleur });
    }
    return lijst.length ? lijst : null;
  },

  /* Welke categorieën staan nu echt op de mail: de naam in de native pillen (ook als die verborgen zijn). Geeft ook
   * hun kleuren, zodat onze gekleurde pil er hetzelfde uitziet. */
  nativeStaat(onderwerp) {
    const aan = new Map();
    for (const tag of onderwerp.parentElement.querySelectorAll(':scope > div [id^="fui-InteractionTag-"]')) {
      const naam = (tag.querySelector('button span')?.textContent || '').trim();
      if (!naam) continue;
      const cs = getComputedStyle(tag);
      aan.set(naam.toLowerCase(), { bg: cs.backgroundColor, fg: cs.color });
    }
    return aan;
  },

  kopbalk(Ext, onderwerp) {
    const balk = Hulp.kopbalk(onderwerp);
    onderwerp.parentElement.classList.add('owt-kop');   // verbergt de native pillen (stijl.css)
    const s = Hulp.sectie(balk, 'labels', () => {});
    const lijst = Hulp.labelLijst(Ext.gegevens);
    const sleutel = onderwerp.id;
    if (!lijst.length) {
      if (!s.querySelector('.owt-laden')) {
        s.replaceChildren(Hulp.knop('🏷️ Categorieën laden', 'Categorieën uit het menu Categoriseren van Outlook inlezen', () => this.haalCategorieen()));
        s.firstChild.classList.add('owt-laden');
      }
      return;
    }
    const echt = this.nativeStaat(onderwerp);
    this._kleuren ||= {};
    for (const [naam, k] of echt) this._kleuren[naam] = k;   // kleuren onthouden, ook voor als het label er later af is
    const wens = (this._wens ||= {})[sleutel] || {};
    const namen = lijst.map((l) => l.naam);
    if (s.dataset.namen !== namen.join('\n')) {   // alleen opnieuw bouwen als de labels zelf veranderen
      s.replaceChildren(...lijst.map((l) => {
        const b = Hulp.el('button', { class: 'owt-pil', type: 'button', 'data-naam': l.naam, text: l.naam });
        b.addEventListener('click', (e) => { e.stopPropagation(); this.wissel(onderwerp, l.naam); });
        return b;
      }));   // geen ↻-knop meer: de labels worden bij elke paginalading uit Favorieten gelezen
      s.dataset.namen = namen.join('\n');
    }
    for (const b of s.querySelectorAll('.owt-pil')) {
      const naam = b.dataset.naam;
      const sl = naam.toLowerCase();
      const isEcht = echt.has(sl);
      if (sl in wens && wens[sl] === isEcht) delete wens[sl];   // Outlook heeft ons ingehaald
      const aan = sl in wens ? wens[sl] : isEcht;
      const kleur = this._kleuren[sl];
      const l = lijst.find((x) => x.naam === naam);
      const bg = aan ? (kleur?.bg || l?.kleur || '#2b7cd3') : '';
      const fg = aan ? (kleur?.fg || '#fff') : '';
      if (b.getAttribute('aria-pressed') !== String(aan)) b.setAttribute('aria-pressed', String(aan));
      if (b.style.backgroundColor !== bg && b.style.background !== bg) b.style.background = bg;
      if (b.style.color !== fg) b.style.color = fg;
      const rand = l?.kleur || kleur?.bg || '';
      if (b.style.getPropertyValue('--owt-kleur') !== rand) { if (rand) b.style.setProperty('--owt-kleur', rand); else b.style.removeProperty('--owt-kleur'); }
      const t = aan ? `"${naam}" weghalen` : `"${naam}" toewijzen`;
      if (b.title !== t) b.title = t;
    }
  },

  /* Klik op een pil: meteen omkleuren (wens), dan in Outlook zetten. Lukt dat niet, dan terug en een melding. */
  wissel(onderwerp, naam) {
    const sleutel = onderwerp.id;
    const sl = naam.toLowerCase();
    const wens = ((this._wens ||= {})[sleutel] ||= {});
    const nu = sl in wens ? wens[sl] : this.nativeStaat(onderwerp).has(sl);
    wens[sl] = !nu;
    this.kopbalk(this._ext, onderwerp);
    this.categorie(naam, !nu).then((gelukt) => {
      if (gelukt === !nu) return;
      delete wens[sl];
      if (onderwerp.isConnected) this.kopbalk(this._ext, onderwerp);
    });
  },

  /* Terugval als er geen labels bij Favorieten staan: het menu Categoriseren inlezen, hooguit één keer per dag. */
  misschienInlezen(Ext) {
    if (this._bezig || this._geprobeerd || this._favGezien || Ext.gegevens.outlookCategorieenBron === 'favorieten') return;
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
        const ikoon = item.querySelector('i');   // het gekleurde labelicoontje voor de naam
        categorieen.push({ naam, kleur: (sw && (sw.style.backgroundColor || sw.style.background)) || (ikoon && getComputedStyle(ikoon).color) || '' });
      }
      await this.sluitMenu(knop);
      if (!categorieen.length) return;
      const { gegevens } = await chrome.storage.local.get('gegevens');
      await chrome.storage.local.set({ gegevens: { ...(gegevens || {}), outlookCategorieen: categorieen, outlookCategorieenBron: 'menu', outlookCategorieenTijd: Date.now() } });
      melding(`${categorieen.length} Outlook-categorieën ingelezen als labels.`);
    } catch { /* menu niet gevonden of extensie herladen: volgende keer opnieuw */ }
    finally {
      await slaap(150);   // sluitanimatie niet laten flitsen
      this.toonMenu();
      this._bezig = false;
    }
  },

  /* Klikken achter elkaar (meerdere labels) gaan in een rij: elke klik wacht tot de vorige klaar is, geen klik valt weg. */
  categorie(naam, wil) {
    const klus = (this._rij || Promise.resolve()).then(() => this.zetCategorie(naam, wil)).catch(() => null);
    this._rij = klus;
    return klus;
  },

  /* Zet de categorie (wil = true/false) of wisselt hem (wil leeg). Geeft de nieuwe stand (true/false) of null.
   * Bewust via het menu en NIET via brug.js (0.14.0-0.14.2): via de server toont de berichtenlijst het label pas na
   * de melding van de server (seconden), via het menu werkt Outlook zijn eigen lijst meteen bij (wens gebruiker). */
  async zetCategorie(naam, wil) {
    const { L, aria, eerste, wachtOp, zetWaarde, slaap } = Hulp;
    await wachtOp(() => !this._bezig, 5000);   // inlezen van de categorieën eerst laten afmaken
    const knop = eerste(document, aria('button', L.categoriseren));
    if (!knop) { Hulp.fout('labels', 'LBL-KNOP', 'Knop "Categoriseren" niet gevonden in het lint.'); return null; }
    this._bezig = true;
    try {
      this.verbergMenu();
      if (knop.getAttribute('aria-expanded') !== 'true') knop.click();
      /* Het dichte menu blijft in de DOM staan: pas zoeken als het echt open is (aria-expanded), anders klik je in
       * een dicht menu en gebeurt er niets. Dat was de fout bij de tweede klik in 0.3.2. */
      const open = () => knop.getAttribute('aria-expanded') === 'true';
      /* aria-label is de categorienaam; textContent staat er twee keer in en title ontbreekt. */
      const naamVan = (i) => (i.getAttribute('aria-label') || i.innerText || i.textContent || '').replace(/\s+/g, ' ').trim();
      const zoek = () => {
        if (!open()) return null;
        const items = [...document.querySelectorAll('[role="menu"] [role="menuitemcheckbox"], [role="menu"] [role="menuitem"]')];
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
        Hulp.fout('labels', 'LBL-CATEGORIE', `Categorie "${naam}" niet gevonden in het menu Categoriseren. Maak hem in Outlook aan met precies deze naam.`,
          { tekst: 'Categorie niet in het menu', items: document.querySelectorAll('[role="menu"] [role="menuitemcheckbox"]').length });
        return null;
      }
      const was = item.getAttribute('aria-checked') === 'true';
      if (wil === undefined || wil !== was) {
        item.click();
        await slaap(50);
      }
      const nu = item.getAttribute('aria-checked') === 'true';
      await this.sluitMenu(knop);   // Outlook laat het menu na een keuze open
      if (wil !== undefined && nu !== wil) Hulp.fout('labels', 'LBL-NIET-GEZET', `Categorie "${naam}" kon niet worden ${wil ? 'toegewezen' : 'weggehaald'}.`,
        { tekst: `Categorie niet ${wil ? 'toegewezen' : 'weggehaald'}`, wil: !!wil });
      return nu;
    } finally {
      await slaap(150);   // sluitanimatie niet laten flitsen
      this.toonMenu();
      this._bezig = false;
    }
  },
  destroy() {
    this._stop?.();
    window.removeEventListener('click', this._klikFav, true);
    clearTimeout(this._favTimer);
    Hulp.weg('labels');
    document.querySelectorAll('.owt-kopbalk').forEach((n) => { if (!n.children.length) n.remove(); });
    document.querySelectorAll('.owt-kop').forEach((n) => n.classList.remove('owt-kop'));
  },
});
