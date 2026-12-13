/* Focus-modus: maakt de mappenlijst smaller en toont alleen de iconen (knop ◧ Focus in de RV-balk en Alt+Shift+F).
 * Het account bovenaan de mappenlijst wordt verborgen. Extra elementen die verborgen moeten worden: Gegevens >
 * focusSelectors. Stand onthouden per tabblad (sessionStorage). */
Ext.register({
  id: 'focus',
  init(Ext) {
    this._ext = Ext;
    this.toets = (e) => {
      if (e.altKey && e.shiftKey && (e.key === 'F' || e.key === 'f')) {
        e.preventDefault();
        Hulp.melding(this.wissel() ? 'Focus-modus aan' : 'Focus-modus uit', 1200);
      }
    };
    document.addEventListener('keydown', this.toets);
    try { if (sessionStorage.getItem('owt-focus') === '1') Ext.root.setAttribute('data-owt-focus', ''); } catch { /* negeren */ }
    this.update(Ext);
    this._stop = Ext.volg(() => { this.plaats(); this.icoonModus(); });
    Ext.klaar(() => { this.plaats(); this.icoonModus(); });
  },
  update(Ext) {
    /* De mappenlijst en de app-balk worden niet meer verborgen, ook niet als een oude instelling dat nog zegt. */
    const nav = document.querySelector('[data-app-section="NavigationPane"]')
      || document.querySelector('[aria-label="Navigatiedeelvenster"]')
      || document.querySelector('[aria-label="Navigation pane"]');
    const sels = (Ext.gegevens.focusSelectors || []).filter((s) => {
      const sel = String(s || '').trim();
      if (!sel || sel === '#LeftRail') return false;   // de app-balk verbergt stijl.css zelf al
      if (/NavigationPane|Navigatiedeelvenster|Navigation pane/i.test(sel)) return false;
      if (nav) {
        try { if (nav.closest(sel)) return false; } catch { return false; }   // ongeldig of raakt de mappenlijst
      }
      return true;
    });
    let st = document.getElementById('owt-focus-stijl');
    if (!st) { st = document.createElement('style'); st.id = 'owt-focus-stijl'; (document.head || Ext.root).append(st); }
    st.textContent = sels.length ? `${sels.map((s) => `html[data-owt-focus] ${s}`).join(',\n')} { display: none !important; }` : '';
    this.icoonModus();
  },
  wissel() {
    const aan = !Ext.root.hasAttribute('data-owt-focus');
    Ext.root.toggleAttribute('data-owt-focus', aan);
    document.querySelectorAll('.owt-sec-focus button').forEach((b) => b.setAttribute('aria-pressed', String(aan)));
    try { sessionStorage.setItem('owt-focus', aan ? '1' : '0'); } catch { /* negeren */ }
    this.icoonModus();
    return aan;
  },
  plaats() {
    const balk = Hulp.rvbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'focus', (s) => {
      const b = Hulp.knop('◧ Focus', 'Mappen smaller en alleen iconen (Alt+Shift+F)', () => this.wissel());
      b.setAttribute('aria-pressed', String(Ext.root.hasAttribute('data-owt-focus')));
      s.append(b);
    });
  },

  /* Mappen: iconen en (bij labels) de naam regelt stijl.css helemaal, zonder Outlooks elementen aan te passen.
   * Outlook tekent een map bij hover opnieuw; eigen spans of classes op die elementen gaan dan verloren (0.8.5:
   * bij hover kwam het labelicoon terug). Alleen de accountregel krijgt nog een class (staat buiten de mappen). */
  icoonModus() {
    if (!this._ext?.root.hasAttribute('data-owt-focus')) { this.toonAlles(); return; }
    const nav = document.querySelector('[data-app-section="NavigationPane"]');
    if (!nav) return;
    this.toonAlles(true);   // resten van oudere versies (tekst-spans, label-class) opruimen
    this.verbergAccount(nav);
  },
  verbergAccount(nav) {
    if (nav.querySelector('.owt-focus-account')) return;
    for (const el of nav.querySelectorAll('button, [role="button"], [role="treeitem"], [role="heading"], div, span')) {
      const tekst = (el.innerText || '').trim();
      if (!tekst || tekst.length > 80) continue;
      if (!/[^\s@]+@[^\s@]+\.[^\s@]+/.test(tekst)) continue;
      /* Het kleinste element met het adres nemen, niet een ouder die ook alle mappen bevat. */
      if ([...el.children].some((k) => /[^\s@]+@[^\s@]+\.[^\s@]+/.test(k.innerText || ''))) continue;
      const doel = el.closest('button, [role="button"], [role="treeitem"]') || el;
      doel.classList.add('owt-focus-account', 'owt-focus-verberg');
      return;
    }
  },
  toonAlles(alleenResten = false) {
    for (const n of document.querySelectorAll('.owt-focus-tekst')) {
      if (n.dataset.owtFocus === '1' && n.parentNode) n.replaceWith(...n.childNodes);
      else n.classList.remove('owt-focus-tekst');
    }
    document.querySelectorAll('.owt-focus-label').forEach((n) => { n.classList.remove('owt-focus-label'); n.style.removeProperty('--owt-label-kleur'); });
    if (alleenResten) return;
    document.querySelectorAll('.owt-focus-account').forEach((n) => n.classList.remove('owt-focus-account', 'owt-focus-verberg'));
  },
  destroy(Ext) {
    this._stop?.();
    document.removeEventListener('keydown', this.toets);
    this.toonAlles();
    Ext.root.removeAttribute('data-owt-focus');
    document.getElementById('owt-focus-stijl')?.remove();
    Hulp.weg('focus');
  },
});
