/* Eigen lint-tab "RV" direct na Bestand (vóór Start). Staat standaard aan en toont een slanke balk met de
 * moduleknoppen. De native lintinhoud blijft in de DOM (nodig voor Categoriseren) maar wordt onzichtbaar gemaakt.
 * Staat bewust niet in MODULES: altijd aan, net als de instellingenknop die erin staat. */
Ext.register({
  id: 'lint',
  init(Ext) {
    this._ext = Ext;
    this._stop = Ext.volg(() => this.onderhoud());
    Ext.klaar(() => this.onderhoud());
    this._klik = (e) => {
      const tab = e.target?.closest?.('[role="tab"]');
      if (!tab || tab.id === 'owt-rv-tab' || !tab.closest('#tablist') || !this._actief) return;
      this._actief = false;
      this.toon();
    };
    document.addEventListener('click', this._klik, true);
  },
  destroy() {
    this._stop?.();
    document.removeEventListener('click', this._klik, true);
    this._ext?.root.removeAttribute('data-owt-rv');
    document.getElementById('owt-rv-tab')?.remove();
  },
  onderhoud() {
    this._tab();
    Hulp.rvbalk();
    if (this._actief == null) this._actief = true;   // standaard op de RV-tab
    this.toon();
  },
  _tab() {
    const tablist = document.getElementById('tablist');
    if (!tablist) return;
    let tab = document.getElementById('owt-rv-tab');
    if (!tab) {
      tab = Hulp.el('button', { id: 'owt-rv-tab', class: 'owt-rv-tab', role: 'tab', type: 'button', text: 'RV' });
      tab.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        this._actief = true;
        this.toon();
      });
    }
    if (tab.parentElement !== tablist) {
      const eersteTab = tablist.querySelector('[role="tab"]');
      tablist.insertBefore(tab, eersteTab || null);
    }
  },
  toon() {
    const tab = document.getElementById('owt-rv-tab');
    if (!tab || this._actief == null) return;
    const aan = !!this._actief;
    if (this._ext.root.hasAttribute('data-owt-rv') !== aan) this._ext.root.toggleAttribute('data-owt-rv', aan);
    if (tab.getAttribute('aria-selected') !== String(aan)) tab.setAttribute('aria-selected', String(aan));
    /* Native tabs NIET op aria-selected="false" zetten: Outlook (React) weet dan niet dat het veranderd is, en een klik
     * op de tab die al actief was (Start) zet hem niet terug: geen streepje meer (0.11.5). Hun actieve opmaak
     * verbergt stijl.css zolang RV aan staat. */
  },
});
