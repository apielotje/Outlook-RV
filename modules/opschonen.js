/* Interface opschonen. De vaste verberg-lijst staat in stijl.css en geldt al vanaf het laden (geen flikkering);
 * staat de module uit, dan zet deze module html[data-owt-schoon-uit] en toont stijl.css alles weer.
 * Eigen extra selectors (Gegevens > verbergen) komen in een <style> die deze module bijhoudt.
 * Ook verbergt de module de losse samenvat-knop en toont Beantwoorden, Allen beantwoorden en Doorsturen in de
 * berichtacties alleen hun icoon. */
const SAMENVAT_KNOP = 'Maak een samenvatting van dit e-mailbericht';
const ICOON = 'svg, img, [role="img"], [role="none"], [aria-hidden="true"], i';

Ext.register({
  id: 'opschonen',
  init(Ext) {
    Ext.root.removeAttribute('data-owt-schoon-uit');
    this.update(Ext);
    this._mo = new MutationObserver(() => this._plan());
    Ext.klaar(() => {
      this._mo.observe(document.body, { childList: true, subtree: true, characterData: true });
      this.verbergSamenvat();
      this.alleenIcoon();
    });
  },
  update(Ext) {
    const sels = (Ext.gegevens.verbergen || []).filter(Boolean);
    let st = document.getElementById('owt-verbergen');
    if (!st) { st = document.createElement('style'); st.id = 'owt-verbergen'; (document.head || Ext.root).append(st); }
    st.textContent = sels.length ? `${sels.join(',\n')} { display: none !important; }` : '';
    this.verbergSamenvat();
    this.alleenIcoon();
  },

  /* Kleine vertraging: React doet soms meerdere wijzigingen achter elkaar. */
  _plan() {
    clearTimeout(this._timer);
    this._timer = setTimeout(() => {
      try { this.verbergSamenvat(); this.alleenIcoon(); } catch { /* pagina nog niet klaar */ }
    }, 50);
  },

  /* De losse knop "Maak een samenvatting van dit e-mailbericht": Copilot biedt die optie al, dus weg ermee. */
  verbergSamenvat() {
    for (const b of document.querySelectorAll('button, [role="button"], [role="menuitem"], a')) {
      if (b.classList.contains('owt-verborgen')) continue;
      if (!b.textContent.includes(SAMENVAT_KNOP) && !(b.getAttribute('aria-label') || '').includes(SAMENVAT_KNOP)) continue;
      b.classList.add('owt-verborgen');
    }
  },

  /* Beantwoorden, Allen beantwoorden en Doorsturen boven de mail: alleen het icoon, geen tekst. De knop krijgt een
   * klasse (CSS verbergt de tekst, ook als de structuur wijzigt) en alle tekstknopen gaan in een verborgen span. */
  alleenIcoon() {
    const knoppen = new Set();
    for (const tb of document.querySelectorAll('[role="toolbar"][aria-label="Berichtacties"], [role="toolbar"][aria-label="Message actions"]')) {
      for (const b of tb.querySelectorAll('button, [role="button"], [role="menuitem"]')) {
        const label = (b.getAttribute('aria-label') || '').toLowerCase();
        if (/(beantwoorden|reply|doorsturen|forward)/.test(label)) knoppen.add(b);
      }
    }
    for (const b of knoppen) {
      b.classList.add('owt-icoon-only');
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
    clearTimeout(this._timer);
    this._mo?.disconnect();
    for (const n of document.querySelectorAll('.owt-alleen-icoon-verborgen')) {
      if (n.dataset.owtIcoon === '1' && n.parentNode) n.replaceWith(...n.childNodes);
      else n.classList.remove('owt-alleen-icoon-verborgen');
    }
    document.querySelectorAll('.owt-icoon-only').forEach((n) => n.classList.remove('owt-icoon-only'));
    document.querySelectorAll('.owt-verborgen').forEach((n) => n.classList.remove('owt-verborgen'));
    Ext.root.setAttribute('data-owt-schoon-uit', '');
    document.getElementById('owt-verbergen')?.remove();
  },
});
