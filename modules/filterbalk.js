/* Filterbalk boven de berichtenlijst: per label een knop die de zoekbalk van Outlook vult met category:"<naam>"
 * (native zoeken, geen eigen database). ✕ wist het filter. */
Ext.register({
  id: 'filterbalk',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) { Hulp.weg('filterbalk'); this.plaats(Ext); },
  plaats(Ext) {
    const balk = Hulp.lijstbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'filterbalk', (s) => {
      for (const l of Hulp.labelLijst(Ext.gegevens)) {
        s.append(Hulp.knop(l.naam, `Alleen mails met categorie "${l.naam}"`, () => this.zoek(`category:"${l.naam}"`), l.kleur || '#888'));
      }
      s.append(Hulp.knop('✕', 'Filter wissen', () => this.wis()));
    });
  },
  veld() {
    const { L, aria, eerste } = Hulp;
    return eerste(document, `${aria('input', L.zoeken)}, #topSearchInput`);
  },
  async zoek(vraag) {
    const veld = this.veld();
    if (!veld) { Hulp.melding('Zoekbalk niet gevonden.'); return; }
    veld.focus();
    veld.click();
    await Hulp.slaap(50);
    Hulp.zetWaarde(veld, vraag);
    await Hulp.slaap(50);
    Hulp.toets(veld, 'Enter');
  },
  wis() {
    const { L, aria, eerste } = Hulp;
    const sluit = eerste(document, aria('button', L.zoekenSluiten));
    if (sluit) { sluit.click(); return; }
    const veld = this.veld();
    if (veld) { veld.focus(); Hulp.zetWaarde(veld, ''); Hulp.toets(veld, 'Escape'); }
  },
  destroy() { this._stop?.(); Hulp.weg('filterbalk'); },
});
