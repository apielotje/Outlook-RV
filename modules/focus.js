/* Focus-modus: klapt de navigatie in en uit (knop ◧ Focus in de lijstbalk en Alt+Shift+F).
 * Welke elementen: Gegevens > focusSelectors. Stand onthouden per tabblad (sessionStorage). */
Ext.register({
  id: 'focus',
  init(Ext) {
    this.toets = (e) => {
      if (e.altKey && e.shiftKey && (e.key === 'F' || e.key === 'f')) {
        e.preventDefault();
        Hulp.melding(this.wissel() ? 'Focus-modus aan' : 'Focus-modus uit', 1200);
      }
    };
    document.addEventListener('keydown', this.toets);
    try { if (sessionStorage.getItem('owt-focus') === '1') Ext.root.setAttribute('data-owt-focus', ''); } catch { /* negeren */ }
    this.update(Ext);
    this._stop = Ext.volg(() => this.plaats());
    Ext.klaar(() => this.plaats());
  },
  update(Ext) {
    const sels = (Ext.gegevens.focusSelectors || []).filter(Boolean);
    let st = document.getElementById('owt-focus-stijl');
    if (!st) { st = document.createElement('style'); st.id = 'owt-focus-stijl'; (document.head || Ext.root).append(st); }
    st.textContent = sels.length ? `${sels.map((s) => `html[data-owt-focus] ${s}`).join(',\n')} { display: none !important; }` : '';
  },
  wissel() {
    const aan = !Ext.root.hasAttribute('data-owt-focus');
    Ext.root.toggleAttribute('data-owt-focus', aan);
    document.querySelectorAll('.owt-sec-focus button').forEach((b) => b.setAttribute('aria-pressed', String(aan)));
    try { sessionStorage.setItem('owt-focus', aan ? '1' : '0'); } catch { /* negeren */ }
    return aan;
  },
  plaats() {
    const balk = Hulp.lijstbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'focus', (s) => {
      const b = Hulp.knop('◧ Focus', 'Navigatie in/uitklappen (Alt+Shift+F)', () => this.wissel());
      b.setAttribute('aria-pressed', String(Ext.root.hasAttribute('data-owt-focus')));
      s.append(b);
    });
  },
  destroy(Ext) {
    this._stop?.();
    document.removeEventListener('keydown', this.toets);
    Ext.root.removeAttribute('data-owt-focus');
    document.getElementById('owt-focus-stijl')?.remove();
    Hulp.weg('focus');
  },
});
