/* Knop ✎ Nieuw helemaal links in de RV-balk: klikt de native Nieuw-knop van Outlook, zodat je vanuit de RV-tab
 * meteen kunt opstellen. Staat bewust niet in MODULES (altijd aan). */
Ext.register({
  id: 'nieuw',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats());
    Ext.klaar(() => this.plaats());
  },
  plaats() {
    const balk = Hulp.rvbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'nieuw', (s) => {
      const b = Hulp.knop('Nieuw', 'Nieuwe mail', () => {
        const knop = Hulp.nieuwKnop();   // aria-labels in Hulp.L.nieuw (gemeten: "Nieuwe e-mail")
        if (knop) knop.click();
        else Hulp.fout('nieuw', 'NIEUW-KNOP', 'Knop "Nieuwe e-mail" van Outlook niet gevonden.');
      });
      b.classList.add('owt-nieuw');
      b.prepend(Hulp.icoon('nieuw'));
      s.append(b);
    });
  },
  destroy() { this._stop?.(); Hulp.weg('nieuw'); },
});
