/* Templates: keuzelijst boven het berichtveld bij opstellen en beantwoorden. Vult variabelen in uit de eerste
 * ontvanger in het veld Aan (alleen in het geheugen, niets bewaard) en zet de tekst bovenaan het bericht.
 * Templates: Gegevens > templates. */
Ext.register({
  id: 'templates',
  init(Ext) {
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) { this.opruimen(); this.plaats(Ext); },
  plaats(Ext) {
    const { L, aria, zichtbaar, el } = Hulp;
    const lijst = Ext.gegevens.templates || [];
    if (!lijst.length) return;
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

  invoegen(veld, template) {
    const root = veld.closest('[role="main"], [role="dialog"], form') || document;
    const vars = { ...this.eersteOntvanger(root), datum: new Date().toLocaleDateString('nl-NL', { day: 'numeric', month: 'long', year: 'numeric' }) };
    const tekst = template.tekst.replace(/\{(\w+)\}/g, (alles, k) => (k in vars && vars[k] ? vars[k] : alles));
    const html = tekst.split('\n').map((r) => r.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`)).join('<br>');
    veld.focus();
    const sel = getSelection();
    const r = document.createRange();
    r.setStart(veld, 0);
    r.collapse(true);
    sel.removeAllRanges();
    sel.addRange(r);
    document.execCommand('insertHTML', false, `${html}<br>`);
    if (/\{\w+\}/.test(tekst)) Hulp.melding('Let op: niet alle variabelen konden worden ingevuld.');
  },

  opruimen() { document.querySelectorAll('.owt-templatebalk').forEach((n) => n.remove()); },
  destroy() { this._stop?.(); this.opruimen(); },
});
