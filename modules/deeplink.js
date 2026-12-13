/* Deeplink: knop 🔗 naast de labels kopieert {origin}/mail/deeplink/read/{ItemID} van de open mail. Alleen het ID
 * uit de URL. */
Ext.register({
  id: 'deeplink',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats());
    Ext.klaar(() => this.plaats());
  },
  plaats() {
    for (const onderwerp of Hulp.onderwerpen()) {
      const balk = Hulp.kopbalk(onderwerp);
      Hulp.sectie(balk, 'deeplink', (s) => s.append(Hulp.knop('🔗', 'Directe link naar deze mail kopiëren', () => {
        const link = this.link();
        if (!link) { Hulp.melding('Geen mail-ID in de adresbalk gevonden.'); return; }
        navigator.clipboard.writeText(link).then(() => Hulp.melding('Link gekopieerd'), () => Hulp.melding('Kopiëren lukte niet.'));
      })));
    }
  },
  link() {
    const m = location.pathname.match(/\/id\/([^/?#]+)/);
    return m ? `${location.origin}/mail/deeplink/read/${encodeURIComponent(decodeURIComponent(m[1]))}` : null;
  },
  destroy() { this._stop?.(); Hulp.weg('deeplink'); },
});
