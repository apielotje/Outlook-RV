/* Snel labelen: knoppen per label bij een geopende mail. Een klik opent het native menu Categoriseren van Outlook en
 * klikt de categorie met dezelfde naam aan (nog eens klikken = weghalen). Geen eigen opslag. Labels: Gegevens > labels. */
Ext.register({
  id: 'labels',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) { Hulp.weg('labels'); this.plaats(Ext); },
  plaats(Ext) {
    for (const { balk } of Hulp.mailbalken()) {
      Hulp.sectie(balk, 'labels', (s) => {
        for (const l of Ext.gegevens.labels || []) {
          s.append(Hulp.knop(l.naam, `Categorie "${l.naam}" toewijzen of weghalen`, () => this.categorie(l.naam), l.kleur || '#888'));
        }
      });
    }
  },
  async categorie(naam) {
    const { L, aria, eerste, zichtbaar, wachtOp, zetWaarde, slaap, melding } = Hulp;
    const knop = eerste(document, aria('button', L.categoriseren));
    if (!knop) { melding('Knop "Categoriseren" niet zichtbaar. Zet hem in het lint (tab Start).'); return; }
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
      /* Een nagebootste Escape sluit dit menu niet; nog een klik op Categoriseren wel. */
      if (zichtbaar(knop)) knop.click();
      melding(`Categorie "${naam}" niet gevonden. Maak hem in Outlook aan met precies deze naam.`);
      return;
    }
    const was = item.getAttribute('aria-checked') === 'true';
    item.click();   /* Outlook sluit het menu zelf na een keuze */
    await slaap(100);
    melding(was ? `Categorie "${naam}" weggehaald` : `Categorie "${naam}" toegewezen`);
  },
  destroy() { this._stop?.(); Hulp.weg('labels'); },
});
