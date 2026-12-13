/* Templates: plakken via de rechtermuisknop (Template plakken, op de cursor) en beheren/invoegen via de knop in de
 * RV-balk. Vult variabelen in uit de eerste ontvanger in het veld Aan (alleen in het geheugen, niets bewaard). */
Ext.register({
  id: 'templates',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
    /* Rechtermuisknop > Template plakken (menu in background.js): op de plek van de cursor in het berichtveld. */
    this._plak = (b) => {
      if (b?.type !== 'template-plakken') return;
      const t = (Ext.gegevens.templates || [])[b.index];
      if (t) this.plakBijCursor(t);
    };
    chrome.runtime.onMessage.addListener(this._plak);
    /* Outlook vangt de rechtsklik in het berichtveld af (preventDefault) en toont een eigen menu (Emoji, Kopiëren,
     * Knippen, Plakken, Plakopties, Handtekening…); het Chrome-menu komt daar dus niet. Daarom zetten we
     * "Template plakken" in Outlooks eigen menu (gemeten 2026-12-13: [role=menu] > [role=group] > [role=menuitem]). */
    this._rechts = (e) => this.rechtsklik(Ext, e);
    document.addEventListener('contextmenu', this._rechts, true);
  },
  rechtsklik(Ext, e) {
    const { L, aria } = Hulp;
    const veld = e.target?.closest?.(aria('div[contenteditable="true"]', L.berichttekst));
    if (!veld || !(Ext.gegevens.templates || []).length) return;
    const pos = document.caretRangeFromPoint?.(e.clientX, e.clientY);
    const sel = getSelection();
    const range = pos && veld.contains(pos.startContainer) ? pos
      : (sel.rangeCount && veld.contains(sel.anchorNode) ? sel.getRangeAt(0).cloneRange() : null);
    this._plek = { veld, range };
    const zoek = () => [...document.querySelectorAll('[role="menu"]')]
      .find((m) => m.getClientRects().length && m.querySelector(aria('[role="menuitem"]', L.plakken || ['Plakken', 'Paste'])));
    Hulp.wachtOp(zoek, 1500).then((menu) => { if (menu) this.menuItem(Ext, menu); });
  },
  menuItem(Ext, menu) {
    if (menu.querySelector('.owt-template-plak')) return;
    const { L, aria } = Hulp;
    const plakken = menu.querySelector(aria('[role="menuitem"]', L.plakken || ['Plakken', 'Paste']));
    /* Kopie van Outlooks eigen item (zelfde opmaak), met eigen tekst, icoon en klik. */
    const item = plakken.cloneNode(true);
    item.classList.add('owt-template-plak');
    item.removeAttribute('id');
    item.removeAttribute('aria-disabled');
    item.setAttribute('aria-label', 'Template plakken');
    const spans = item.querySelectorAll(':scope > span');
    const tekst = spans[spans.length - 1];
    if (tekst) tekst.textContent = 'Template plakken';
    const icoonVak = spans.length > 1 ? spans[0] : null;
    if (icoonVak) { const s = this.icoon(); s.classList.add('owt-template-plak-icoon'); icoonVak.replaceChildren(s); }
    const kies = (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      const r = item.getBoundingClientRect();
      menu.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', keyCode: 27, bubbles: true }));
      this.kiesLijst(Ext, r.right, r.top);
    };
    item.addEventListener('click', kies, true);
    item.addEventListener('keydown', (ev) => { if (ev.key === 'Enter' || ev.key === ' ') kies(ev); }, true);
    plakken.after(item);
  },
  /* Kleine lijst met templates naast het menu; klik = plakken op de plek van de rechtsklik. */
  kiesLijst(Ext, x, y) {
    const { el } = Hulp;
    document.querySelectorAll('.owt-template-lijst').forEach((n) => n.remove());
    const lijst = el('div', { class: 'owt-menu owt-template-lijst', role: 'menu', 'aria-label': 'Templates' });
    const sluit = () => { lijst.remove(); document.removeEventListener('mousedown', buiten, true); document.removeEventListener('keydown', toets, true); };
    const buiten = (e) => { if (!lijst.contains(e.target)) sluit(); };
    const toets = (e) => { if (e.key === 'Escape') sluit(); };
    for (const t of Ext.gegevens.templates || []) {
      lijst.append(el('button', { class: 'owt-menu-item', type: 'button', role: 'menuitem', text: t.naam,
        onclick: () => { sluit(); this.plakOpPlek(t); } }));
    }
    lijst.style.left = `${Math.min(x + 4, innerWidth - 220)}px`;
    lijst.style.top = `${Math.min(y, innerHeight - 40 - 32 * lijst.children.length)}px`;
    document.body.append(lijst);
    setTimeout(() => { document.addEventListener('mousedown', buiten, true); document.addEventListener('keydown', toets, true); });
    lijst.querySelector('button')?.focus();
  },
  plakOpPlek(template) {
    const plek = this._plek;
    if (!plek?.veld?.isConnected) { this.plakBijCursor(template); return; }
    if (plek.range) { const sel = getSelection(); sel.removeAllRanges(); sel.addRange(plek.range); }
    this.invoegen(plek.veld, template, !!plek.range);
  },
  plakBijCursor(template) {
    const { L, aria, zichtbaar, melding } = Hulp;
    const velden = [...document.querySelectorAll(aria('div[contenteditable="true"]', L.berichttekst))].filter(zichtbaar);
    const sel = getSelection();
    const hier = sel.rangeCount ? sel.anchorNode : null;
    const veld = velden.find((v) => hier && v.contains(hier)) || velden.find((v) => v.contains(document.activeElement)) || velden[0];
    if (!veld) { melding('Klik eerst in het bericht.'); return; }
    this.invoegen(veld, template, !!(hier && veld.contains(hier)));
  },
  update(Ext) { this.opruimen(); this.plaats(Ext); },
  /* Geen keuzelijst meer boven het bericht (0.11.1): templates gaan via de rechtermuisknop of de RV-knop. */
  plaats(Ext) {
    this.opruimen();
    try { this.plaatsRv(Ext); } catch (e) { console.warn('[Outlook RV] templateknop', e); }
  },
  /* Knop in de RV-balk: opent een modal met de templates. */
  plaatsRv(Ext) {
    if (typeof Hulp.rvbalk !== 'function' || typeof Hulp.sectie !== 'function') return;
    const balk = Hulp.rvbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'templates', (s) => {
      const knop = Hulp.el('button', { class: 'owt-btn owt-icoon-knop owt-templates-knop', type: 'button',
        title: 'Templates kiezen en beheren', 'aria-label': 'Templates' });
      knop.append(this.icoon());
      knop.addEventListener('click', () => this.modal(Ext));
      s.append(knop);
    });
  },
  /* Wit lijnicoon (document met tekstregels), 16 px; stroke = currentColor, kleur zet stijl.css. */
  icoon() {
    const ns = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(ns, 'svg');
    for (const [k, v] of Object.entries({ viewBox: '0 0 16 16', width: '16', height: '16', fill: 'none', stroke: 'currentColor',
      'stroke-width': '1.4', 'stroke-linecap': 'round', 'stroke-linejoin': 'round', 'aria-hidden': 'true' })) svg.setAttribute(k, v);
    for (const d of ['M4 1.75h5.5L12.5 4.75v9.5H4z', 'M9.5 1.75v3h3', 'M6.25 8h4', 'M6.25 10.5h4', 'M6.25 5.5h1.5']) {
      const p = document.createElementNS(ns, 'path');
      p.setAttribute('d', d);
      svg.append(p);
    }
    return svg;
  },
  /* Modal: template kiezen (klik op de naam), aanmaken, bewerken en verwijderen. Opslaan gaat naar
   * chrome.storage.local `gegevens.templates`; kern.js draait de modules dan opnieuw en background.js werkt het
   * rechtermuisknopmenu bij. */
  modal(Ext) {
    const { el } = Hulp;
    document.querySelectorAll('.owt-modal').forEach((n) => n.remove());
    const overlay = el('div', { class: 'owt-modal', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Templates' });
    const dialoog = el('div', { class: 'owt-modal-dialoog' });
    const sluit = () => { overlay.remove(); document.removeEventListener('keydown', toets); };
    const toets = (e) => { if (e.key === 'Escape') sluit(); };
    const inhoud = el('div');
    dialoog.append(el('div', { class: 'owt-modal-kop' }, [
      el('strong', { text: 'Templates' }),
      el('button', { class: 'owt-modal-sluit', type: 'button', 'aria-label': 'Sluiten', text: '×', onclick: sluit }),
    ]), inhoud);

    const lijstWeergave = () => {
      const templates = Ext.gegevens.templates || [];
      const lijst = el('div', { class: 'owt-modal-lijst' });
      if (!templates.length) lijst.append(el('div', { class: 'owt-menu-leeg', text: 'Nog geen templates.' }));
      templates.forEach((t, i) => {
        lijst.append(el('div', { class: 'owt-modal-rij' }, [
          el('button', { class: 'owt-btn owt-modal-item', type: 'button', text: t.naam, title: 'Invoegen',
            onclick: () => { this.kies(Ext, t); sluit(); } }),
          el('button', { class: 'owt-btn owt-modal-actie', type: 'button', text: '✎', title: 'Bewerken', 'aria-label': `Bewerk ${t.naam}`,
            onclick: () => formulier(i) }),
          el('button', { class: 'owt-btn owt-modal-actie', type: 'button', text: '🗑', title: 'Verwijderen', 'aria-label': `Verwijder ${t.naam}`,
            onclick: async () => {
              if (!confirm(`Template "${t.naam}" verwijderen?`)) return;
              await this.bewaar(Ext, templates.filter((_, j) => j !== i));
              lijstWeergave();
            } }),
        ]));
      });
      inhoud.replaceChildren(
        el('div', { class: 'owt-modal-hint', text: 'Klik op een naam om in te voegen. [naam], {voornaam}, {achternaam}, {email} en {datum} worden ingevuld.' }),
        lijst,
        el('button', { class: 'owt-btn owt-modal-nieuw', type: 'button', text: '+ Nieuw template', onclick: () => formulier(-1) }),
      );
      lijst.querySelector('button')?.focus();
    };

    const formulier = (i) => {
      const templates = Ext.gegevens.templates || [];
      const oud = templates[i] || { naam: '', tekst: '' };
      const naam = el('input', { class: 'owt-modal-invoer', type: 'text', 'aria-label': 'Naam', placeholder: 'Naam' });
      const tekst = el('textarea', { class: 'owt-modal-invoer owt-modal-tekst', 'aria-label': 'Tekst', placeholder: 'Beste {voornaam},\n\n…' });
      naam.value = oud.naam;
      tekst.value = oud.tekst;
      for (const v of [naam, tekst]) v.addEventListener('keydown', (e) => e.stopPropagation());
      const opslaan = async () => {
        const n = naam.value.trim();
        if (!n) { naam.focus(); return; }
        const nieuw = [...templates];
        if (i >= 0) nieuw[i] = { ...oud, naam: n, tekst: tekst.value }; else nieuw.push({ naam: n, tekst: tekst.value });
        await this.bewaar(Ext, nieuw);
        lijstWeergave();
      };
      inhoud.replaceChildren(
        el('div', { class: 'owt-modal-hint', text: i >= 0 ? 'Template bewerken' : 'Nieuw template' }),
        naam, tekst,
        el('div', { class: 'owt-modal-knoppen' }, [
          el('button', { class: 'owt-btn', type: 'button', text: 'Annuleren', onclick: lijstWeergave }),
          el('button', { class: 'owt-btn owt-modal-opslaan', type: 'button', text: 'Opslaan', onclick: opslaan }),
        ]),
      );
      naam.focus();
    };

    overlay.append(dialoog);
    overlay.addEventListener('click', (e) => { if (e.target === overlay) sluit(); });
    document.addEventListener('keydown', toets);
    document.body.append(overlay);
    lijstWeergave();
  },
  async bewaar(Ext, templates) {
    const { gegevens } = await chrome.storage.local.get('gegevens');
    await chrome.storage.local.set({ gegevens: { ...(gegevens || {}), templates } });
    Ext.gegevens.templates = templates;
  },  async kies(Ext, template) {
    const { L, aria, zichtbaar, wachtOp, eerste, melding } = Hulp;
    let veld = [...document.querySelectorAll(aria('div[contenteditable="true"]', L.berichttekst))].filter(zichtbaar)[0] || null;
    if (!veld) {   // nog geen opstelvenster: nieuw bericht starten
      const nieuw = eerste(document, 'button[aria-label="Nieuw"], button[aria-label="New"]');
      if (nieuw) {
        nieuw.click();
        veld = await wachtOp(() => [...document.querySelectorAll(aria('div[contenteditable="true"]', L.berichttekst))].filter(zichtbaar)[0] || null, 3000);
      }
    }
    if (!veld) { melding('Open eerst een nieuw bericht.'); return; }
    this.invoegen(veld, template);
  },

  /* "Jan de Vries <jan@x.nl>", "Vries, Jan de" of alleen een adres -> { naam, voornaam, achternaam, email } */
  ontvanger(ruw) {
    /* Pillen bevatten soms onzichtbare tekens (zero-width, richtingstekens) of een icoonteken uit een
     * icoonlettertype (privégebied); die gaven "Beste ?Naam". Weg ermee, en harde spaties worden gewone. */
    let tekst = String(ruw || '')
      .replace(/[\u00AD\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF\uE000-\uF8FF]/g, '')
      .replace(/[\u00A0\u2007\u202F]/g, ' ')
      .replace(/[;,]+$/, '').trim();
    let email = '';
    const m = tekst.match(/<?([^\s<>]+@[^\s<>]+)>?/);
    if (m) { email = m[1]; tekst = tekst.replace(m[0], '').replace(/["']/g, '').trim(); }
    if (!tekst && email) tekst = email.split('@')[0].split('+')[0].split(/[._-]+/).map((p) => p.charAt(0).toUpperCase() + p.slice(1)).join(' ');
    if (tekst.includes(',')) { const [achter, voor] = tekst.split(',').map((s) => s.trim()); if (voor) tekst = `${voor} ${achter}`; }
    const delen = tekst.split(/\s+/).filter(Boolean);
    return { naam: tekst, voornaam: delen[0] || '', achternaam: delen.slice(1).join(' '), email };
  },

  eersteOntvanger(root) {
    const { L, eerste } = Hulp;
    const veld = eerste(root, L.aan.map((l) => `[aria-label="${l}"]`).join(','));
    if (!veld) return this.ontvanger('');
    const bak = veld.closest('[role="group"]') || veld.parentElement || veld;
    const pil = [...bak.querySelectorAll('[role="button"], [role="listitem"], span[title]')]
      .map((n) => (n.getAttribute('title') || n.textContent || '').trim())
      .find((s) => s && !L.aan.includes(s) && !/^(cc|bcc)$/i.test(s));
    return this.ontvanger(pil || (veld.value || veld.textContent || '').split(';')[0]);
  },

  invoegen(veld, template, bijCursor = false) {
    const root = veld.closest('[role="main"], [role="dialog"], form') || document;
    const vars = { ...this.eersteOntvanger(root), datum: new Date().toLocaleDateString('nl-NL', { day: 'numeric', month: 'long', year: 'numeric' }) };
    const tekst = template.tekst.replace(/\{(\w+)\}|\[(\w+)\]/g, (alles, a, b) => {
      const k = a || b;
      return k in vars && vars[k] ? vars[k] : alles;
    });
    const html = tekst.split('\n').map((r) => r.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`)).join('<br>');
    const sel = getSelection();
    const bewaard = bijCursor && sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    veld.focus();
    const r = bewaard || document.createRange();
    if (!bewaard) { r.setStart(veld, 0); r.collapse(true); }
    sel.removeAllRanges();
    sel.addRange(r);
    document.execCommand('insertHTML', false, bewaard ? html : `${html}<br>`);
    if (/\{\w+\}|\[\w+\]/.test(tekst)) Hulp.melding('Let op: niet alle variabelen konden worden ingevuld.');
  },

  opruimen() { document.querySelectorAll('.owt-templatebalk').forEach((n) => n.remove()); },
  destroy() { this._stop?.(); if (this._plak) chrome.runtime.onMessage.removeListener(this._plak); if (this._rechts) document.removeEventListener('contextmenu', this._rechts, true); document.querySelectorAll('.owt-template-lijst, .owt-template-plak').forEach((n) => n.remove()); this.opruimen(); Hulp.weg('templates'); document.querySelectorAll('.owt-modal').forEach((n) => n.remove()); },
});
