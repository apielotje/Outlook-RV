/* Interface opschonen. De vaste verberg-lijst staat in stijl.css en geldt al vanaf het laden (geen flikkering);
 * staat de module uit, dan zet deze module html[data-owt-schoon-uit] en toont stijl.css alles weer.
 * Eigen extra selectors (Gegevens > verbergen) komen in een <style> die deze module bijhoudt.
 * Ook worden lange knopteksten van Outlook ingekort (o.a. de Copilot-samenvatting). */
const LANGE_KNOPTEKST = 'Maak een samenvatting van dit e-mailbericht';
const KORTE_KNOPTEKST = 'Samenvatten';

Ext.register({
  id: 'opschonen',
  init(Ext) {
    Ext.root.removeAttribute('data-owt-schoon-uit');
    this._tekst = new Map();   // textnode -> originele waarde
    this._attr = new Map();    // element -> { attr: originele waarde }
    this.update(Ext);
    this._stop = Ext.volg(() => this.verkort(), 80);
    Ext.klaar(() => this.verkort());
  },
  update(Ext) {
    const sels = (Ext.gegevens.verbergen || []).filter(Boolean);
    let st = document.getElementById('owt-verbergen');
    if (!st) { st = document.createElement('style'); st.id = 'owt-verbergen'; (document.head || Ext.root).append(st); }
    st.textContent = sels.length ? `${sels.join(',\n')} { display: none !important; }` : '';
    this.verkort();
  },

  /* Vervangt de lange tekst in de knop zelf (en in aria-label/title). React zet hem soms terug; Ext.volg herhaalt. */
  verkort() {
    for (const b of document.querySelectorAll('button, [role="button"], [role="menuitem"], a')) {
      if (!b.textContent.includes(LANGE_KNOPTEKST) && !(b.getAttribute('aria-label') || '').includes(LANGE_KNOPTEKST)) continue;
      const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
      for (let t; (t = w.nextNode());) {
        if (!t.nodeValue.includes(LANGE_KNOPTEKST)) continue;
        if (!this._tekst.has(t)) this._tekst.set(t, t.nodeValue);
        t.nodeValue = t.nodeValue.replaceAll(LANGE_KNOPTEKST, KORTE_KNOPTEKST);
      }
      let oud = this._attr.get(b);
      if (!oud) { oud = {}; this._attr.set(b, oud); }
      for (const naam of ['aria-label', 'title']) {
        const v = b.getAttribute(naam);
        if (!v?.includes(LANGE_KNOPTEKST)) continue;
        if (!(naam in oud)) oud[naam] = v;
        b.setAttribute(naam, v.replaceAll(LANGE_KNOPTEKST, KORTE_KNOPTEKST));
      }
    }
  },

  destroy(Ext) {
    this._stop?.();
    for (const [n, v] of this._tekst) if (n.isConnected) n.nodeValue = v;
    this._tekst.clear();
    for (const [el, attrs] of this._attr) {
      if (!el.isConnected) continue;
      for (const [naam, v] of Object.entries(attrs)) el.setAttribute(naam, v);
    }
    this._attr.clear();
    Ext.root.setAttribute('data-owt-schoon-uit', '');
    document.getElementById('owt-verbergen')?.remove();
  },
});
// Standaard aan: pas als de instellingen zeggen dat hij uit staat, gaat het attribuut erop (zie destroy).
