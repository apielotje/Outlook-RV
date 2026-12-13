/* Snel labelen: knoppen per label bij een geopende mail. Een klik opent het native menu Categoriseren van Outlook en
 * klikt de categorie met dezelfde naam aan (nog eens klikken = weghalen). De categorieën leest de module zelf uit dat
 * menu (namen alleen lokaal in chrome.storage); Gegevens > labels blijft voor eigen knoppen en kleuren. */
Ext.register({
  id: 'labels',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) {
    document.querySelectorAll('.owt-kopbalk').forEach((n) => { delete n.dataset.namen; });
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
    const koppen = this.koppen();
    for (const onderwerp of koppen) this.kopbalk(Ext, onderwerp);
    if (koppen.length) this.misschienInlezen(Ext);
  },

  /* Labels in de kop van de mail, op de plek van de native categoriepillen (naast het onderwerp).
   * Gemeten 2026-12-13: onderwerp = [role=heading] met id ..._SUBJECT; de native pillen zijn de broers erna, elk een
   * div met een Fluent InteractionTag (id fui-InteractionTag-…) en een knop "<naam> verwijderen". */
  koppen() {
    return [...document.querySelectorAll(`${Hulp.LEESWEERGAVE.split(',').map((s) => `${s} [role="heading"][id$="_SUBJECT"]`).join(',')}`)]
      .filter((n, i, a) => a.indexOf(n) === i && n.parentElement);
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
    const lijst = Hulp.labelLijst(Ext.gegevens);
    const sleutel = onderwerp.id;
    let balk = onderwerp.parentElement.querySelector(':scope > .owt-kopbalk');
    if (!balk) {
      balk = Hulp.el('div', { class: 'owt-kopbalk', role: 'group', 'aria-label': 'Labels' });
      onderwerp.after(balk);
      onderwerp.parentElement.classList.add('owt-kop');   // verbergt de native pillen (stijl.css)
    }
    if (!lijst.length) {
      if (!balk.querySelector('.owt-laden')) {
        balk.replaceChildren(Hulp.knop('🏷️ Categorieën laden', 'Categorieën uit het menu Categoriseren van Outlook inlezen', () => this.haalCategorieen()));
        balk.firstChild.classList.add('owt-laden');
      }
      return;
    }
    const echt = this.nativeStaat(onderwerp);
    this._kleuren ||= {};
    for (const [naam, k] of echt) this._kleuren[naam] = k;   // kleuren onthouden, ook voor als het label er later af is
    const wens = (this._wens ||= {})[sleutel] || {};
    const namen = lijst.map((l) => l.naam);
    if (balk.dataset.namen !== namen.join('\n')) {   // alleen opnieuw bouwen als de labels zelf veranderen
      balk.replaceChildren(...lijst.map((l) => {
        const b = Hulp.el('button', { class: 'owt-pil', type: 'button', 'data-naam': l.naam, text: l.naam });
        b.addEventListener('click', (e) => { e.stopPropagation(); this.wissel(onderwerp, l.naam); });
        return b;
      }), Hulp.knop('↻', 'Categorieën uit Outlook opnieuw inlezen', () => this.haalCategorieen()));
      balk.dataset.namen = namen.join('\n');
    }
    for (const b of balk.querySelectorAll('.owt-pil')) {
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
        const ikoon = item.querySelector('i');   // het gekleurde labelicoontje voor de naam
        categorieen.push({ naam, kleur: (sw && (sw.style.backgroundColor || sw.style.background)) || (ikoon && getComputedStyle(ikoon).color) || '' });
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

  /* Klikken achter elkaar (meerdere labels) gaan in een rij: elke klik wacht tot de vorige klaar is, geen klik valt weg. */
  categorie(naam, wil) {
    const klus = (this._rij || Promise.resolve()).then(() => this.zetCategorie(naam, wil)).catch(() => null);
    this._rij = klus;
    return klus;
  },

  /* Zet de categorie (wil = true/false) of wisselt hem (wil leeg). Geeft de nieuwe stand (true/false) of null. */
  async zetCategorie(naam, wil) {
    const { L, aria, eerste, wachtOp, zetWaarde, slaap, melding } = Hulp;
    await wachtOp(() => !this._bezig, 5000);   // inlezen van de categorieën eerst laten afmaken
    const knop = eerste(document, aria('button', L.categoriseren));
    if (!knop) { melding('Knop "Categoriseren" niet zichtbaar. Zet hem in het lint (tab Start).'); return null; }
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
        melding(`Categorie "${naam}" niet gevonden. Maak hem in Outlook aan met precies deze naam.`);
        return null;
      }
      const was = item.getAttribute('aria-checked') === 'true';
      if (wil === undefined || wil !== was) {
        item.click();
        await slaap(50);
      }
      const nu = item.getAttribute('aria-checked') === 'true';
      await this.sluitMenu(knop);   // Outlook laat het menu na een keuze open
      if (wil !== undefined && nu !== wil) melding(`Categorie "${naam}" kon niet worden ${wil ? 'toegewezen' : 'weggehaald'}.`);
      return nu;
    } finally {
      await slaap(150);   // sluitanimatie niet laten flitsen
      this.toonMenu();
      this._bezig = false;
    }
  },
  destroy() {
    this._stop?.();
    Hulp.weg('labels');
    document.querySelectorAll('.owt-kopbalk').forEach((n) => n.remove());
    document.querySelectorAll('.owt-kop').forEach((n) => n.classList.remove('owt-kop'));
  },
});
