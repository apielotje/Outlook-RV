/* Interface opschonen. De vaste verberg-lijst staat in stijl.css en geldt al vanaf het laden (geen flikkering);
 * staat de module uit, dan zet deze module html[data-owt-schoon-uit] en toont stijl.css alles weer.
 * Eigen extra selectors (Gegevens > verbergen) komen in een <style> die deze module bijhoudt.
 * Ook worden lange knopteksten van Outlook ingekort (o.a. de Copilot-samenvatting) en tonen Beantwoorden,
 * Allen beantwoorden en Doorsturen in de berichtacties alleen hun icoon. */
const LANGE_KNOPTEKST = 'Maak een samenvatting van dit e-mailbericht';
const KORTE_KNOPTEKST = 'Samenvatten';
const ICOON_KNOPPEN = ['Beantwoorden', 'Reply', 'Allen beantwoorden', 'Reply All', 'Doorsturen', 'Forward'];
const ICOON = 'svg, img, [role="img"], [role="presentation"]';

Ext.register({
  id: 'opschonen',
  init(Ext) {
    Ext.root.removeAttribute('data-owt-schoon-uit');
    this._tekst = new Map();   // textnode -> originele waarde
    this._attr = new Map();    // element -> { attr: originele waarde }
    this.update(Ext);
    this._stop = Ext.volg(() => { this.verkort(); this.alleenIcoon(); }, 80);
    Ext.klaar(() => { this.verkort(); this.alleenIcoon(); });
  },
  update(Ext) {
    const sels = (Ext.gegevens.verbergen || []).filter(Boolean);
    let st = document.getElementById('owt-verbergen');
    if (!st) { st = document.createElement('style'); st.id = 'owt-verbergen'; (document.head || Ext.root).append(st); }
    st.textContent = sels.length ? `${sels.join(',\n')} { display: none !important; }` : '';
    this.verkort();
    this.alleenIcoon();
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

  /* Beantwoorden, Allen beantwoorden en Doorsturen boven de mail: alleen het icoon, geen tekst. De tekst wordt in
   * een verborgen span gezet; bij uitzetten van de module weer terug. */
  alleenIcoon() {
    const knoppen = new Set();
    for (const tb of document.querySelectorAll('[role="toolbar"][aria-label="Berichtacties"], [role="toolbar"][aria-label="Message actions"]')) {
      for (const label of ICOON_KNOPPEN) for (const b of tb.querySelectorAll(`button[aria-label="${label}"]`)) knoppen.add(b);
    }
    for (const b of knoppen) {
      const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
      const teksten = [];
      for (let t; (t = w.nextNode());) {
        if (!t.nodeValue.trim()) continue;
        if (t.parentElement?.closest('.owt-alleen-icoon-verborgen')) continue;
        if (t.parentElement?.closest(ICOON)) continue;   // tekst binnen een icoon niet aanraken
        teksten.push(t);
      }
      for (const t of teksten) {
        const span = document.createElement('span');
        span.className = 'owt-alleen-icoon-verborgen';
        span.dataset.owtIcoon = '1';
        t.parentNode.insertBefore(span, t);
        span.append(t);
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
    for (const n of document.querySelectorAll('.owt-alleen-icoon-verborgen')) {
      if (n.dataset.owtIcoon === '1' && n.parentNode) n.replaceWith(...n.childNodes);
      else n.classList.remove('owt-alleen-icoon-verborgen');
    }
    Ext.root.setAttribute('data-owt-schoon-uit', '');
    document.getElementById('owt-verbergen')?.remove();
  },
});
// Standaard aan: pas als de instellingen zeggen dat hij uit staat, gaat het attribuut erop (zie destroy).
