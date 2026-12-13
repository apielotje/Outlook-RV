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

  /* Mappen: tekst in een verborgen span, iconen blijven. Accountregel met een e-mailadres verbergen. */
  icoonModus() {
    if (!this._ext?.root.hasAttribute('data-owt-focus')) { this.toonAlles(); return; }
    const nav = document.querySelector('[data-app-section="NavigationPane"]');
    if (!nav) return;
    this.verbergAccount(nav);
    for (const item of nav.querySelectorAll('[role="treeitem"]')) {
      /* Labels (categorie-favorieten, icoon TagIconBundle) houden hun naam: tekst in de lichte kleur van hun icoon,
       * het icoon zelf verbergt stijl.css (anders past het niet in de smalle kolom). */
      const tag = item.querySelector('[data-icon-name="TagIconBundle"]');
      if (tag) {
        if (!item.classList.contains('owt-focus-label')) {
          const lagen = [...tag.querySelectorAll('i')].filter((i) => !i.children.length);
          const kleur = lagen.length ? getComputedStyle(lagen[lagen.length - 1]).color : '';
          item.classList.add('owt-focus-label');
          if (kleur) item.style.setProperty('--owt-label-kleur', kleur);
        }
        continue;
      }
      const w = document.createTreeWalker(item, NodeFilter.SHOW_TEXT);
      const teksten = [];
      for (let t; (t = w.nextNode());) {
        if (!t.nodeValue.trim()) continue;
        if (t.parentElement?.closest('.owt-focus-tekst')) continue;
        /* Map-iconen zijn een teken uit een icoonlettertype in <i aria-hidden="true">: dat is geen tekst, laten staan. */
        if (t.parentElement?.closest('svg, img, i, [role="img"], [role="presentation"], [aria-hidden="true"]')) continue;
        if (/^[-\s]+$/.test(t.nodeValue)) continue;
        teksten.push(t);
      }
      for (const t of teksten) {
        const span = document.createElement('span');
        span.className = 'owt-focus-tekst';
        span.dataset.owtFocus = '1';
        t.parentNode.insertBefore(span, t);
        span.append(t);
      }
    }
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
  toonAlles() {
    for (const n of document.querySelectorAll('.owt-focus-tekst')) {
      if (n.dataset.owtFocus === '1' && n.parentNode) n.replaceWith(...n.childNodes);
      else n.classList.remove('owt-focus-tekst');
    }
    document.querySelectorAll('.owt-focus-label').forEach((n) => { n.classList.remove('owt-focus-label'); n.style.removeProperty('--owt-label-kleur'); });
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
