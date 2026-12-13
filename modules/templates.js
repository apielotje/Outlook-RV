/* Templates: keuzelijst boven het berichtveld bij opstellen en beantwoorden. Vult variabelen in uit de eerste
 * ontvanger in het veld Aan (alleen in het geheugen, niets bewaard) en zet de tekst bovenaan het bericht.
 * Templates: Gegevens > templates. */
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
  plaats(Ext) {
    const { L, aria, zichtbaar, el } = Hulp;
    const lijst = Ext.gegevens.templates || [];
    if (lijst.length) {
      for (const veld of [...document.querySelectorAll(aria('div[contenteditable="true"]', L.berichttekst))].filter(zichtbaar)) {
        const ouder = veld.parentElement;
        if (!ouder || ouder.querySelector(':scope > .owt-templatebalk')) continue;
        const kies = el('select', { class: 'owt-template-select', 'aria-label': 'Template invoegen' }, [
          el('option', { value: '', text: '📝 Template…' }),
          ...lijst.map((t, i) => el('option', { value: String(i), text: t.naam })),
        ]);
        kies.addEventListener('mousedown', (e) => e.stopPropagation());
        kies.addEventListener('change', () => {
          const t = (Ext.gegevens.templates || [])[Number(kies.value)];
          kies.value = '';
          if (t) this.invoegen(veld, t);
        });
        ouder.insertBefore(el('div', { class: 'owt-bar owt-templatebalk' }, [kies]), veld);
      }
    }
    /* De RV-knop mag nooit de keuzelijst boven het bericht blokkeren. */
    try { this.plaatsRv(Ext); } catch (e) { console.warn('[Outlook RV] templateknop', e); }
  },

  /* Knop in de RV-balk: opent een modal met de templates. */
  plaatsRv(Ext) {
    if (typeof Hulp.rvbalk !== 'function' || typeof Hulp.sectie !== 'function') return;
    const balk = Hulp.rvbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'templates', (s) => s.append(Hulp.knop('📝 Templates', 'Template kiezen en invoegen', () => this.modal(Ext))));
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
    let tekst = String(ruw || '').replace(/[;,]+$/, '').trim();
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
  destroy() { this._stop?.(); if (this._plak) chrome.runtime.onMessage.removeListener(this._plak); this.opruimen(); Hulp.weg('templates'); document.querySelectorAll('.owt-modal').forEach((n) => n.remove()); },
});
