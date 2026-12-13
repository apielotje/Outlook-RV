/* Knop ⚙ in de balk boven de berichtenlijst: opent het zijpaneel, nog een klik sluit het.
 * Staat bewust niet in MODULES (modules.js): altijd aan, zodat je jezelf niet kunt buitensluiten.
 * Het icoon van de extensie opent het zijpaneel ook. */
Ext.register({
  id: 'instellingen',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats());
    Ext.klaar(() => this.plaats());
  },
  plaats() {
    const balk = Hulp.lijstbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'instellingen', (s) => s.append(Hulp.knop('⚙', 'Outlook RV: zijpaneel openen of sluiten', () => {
      const los = 'Outlook RV is bijgewerkt of herladen. Herlaad deze pagina om de knop weer te gebruiken.';
      if (!chrome.runtime?.id) { Hulp.melding(los, 6000); return; }
      chrome.runtime.sendMessage({ type: 'open-paneel' }).catch(() => Hulp.melding(los, 6000));
    })));
  },
  destroy() { this._stop?.(); Hulp.weg('instellingen'); },
});
