/* To-Do router: menu ✓ To-Do bij een geopende mail. Een lijst kiezen start de native Doorsturen van Outlook en
 * vult todo+{bord}-{lijst}@{domein} in het veld Aan in. Versturen doe je zelf. Borden en lijsten: Gegevens > todo. */
Ext.register({
  id: 'todo',
  init(Ext) {
    this.sluit = () => document.querySelectorAll('.owt-sec-todo .owt-menu').forEach((m) => { m.hidden = true; });
    document.addEventListener('click', this.sluit);
    this._stop = Ext.volg(() => this.plaats(Ext));
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) { Hulp.weg('todo'); this.plaats(Ext); },
  plaats(Ext) {
    for (const { balk, doorsturen } of Hulp.mailbalken()) {
      Hulp.sectie(balk, 'todo', (s) => s.append(this.menu(Ext, doorsturen)));
    }
  },
  menu(Ext, doorsturen) {
    const { el } = Hulp;
    const todo = Ext.gegevens.todo || {};
    const menu = el('div', { class: 'owt-menu', role: 'menu', hidden: '' });
    const borden = todo.borden || [];
    if (!borden.length) menu.append(el('div', { class: 'owt-menu-leeg', text: 'Nog geen borden. Voeg ze toe in het zijpaneel (Gegevens).' }));
    for (const bord of borden) {
      menu.append(el('div', { class: 'owt-menu-groep', text: bord.naam }));
      for (const lijst of bord.lijsten || []) {
        const adres = todoAdres(todo, bord.id, lijst.id);
        menu.append(el('button', {
          class: 'owt-menu-item', type: 'button', role: 'menuitem', title: adres, text: lijst.naam,
          onclick: (e) => { e.stopPropagation(); this.sluit(); this.doorsturen(doorsturen, adres); },
        }));
      }
    }
    const knop = Hulp.knop('✓ To-Do ▾', 'Doorsturen naar een To-Do lijst', () => {
      const open = menu.hidden;
      this.sluit();
      menu.hidden = !open;
    });
    knop.setAttribute('aria-haspopup', 'menu');
    return el('div', { class: 'owt-dropdown' }, [knop, menu]);
  },
  async doorsturen(knop, adres) {
    const { L, aria, zichtbaar, wachtOp, zetWaarde, melding } = Hulp;
    knop.click();
    const aan = await wachtOp(() => {
      const velden = [...document.querySelectorAll(`${aria('[contenteditable="true"]', L.aan)},${aria('input', L.aan)}`)].filter(zichtbaar);
      return velden.find((v) => !(v.value || v.textContent || '').trim()) || velden[0];
    }, 6000);
    if (!aan) {
      navigator.clipboard?.writeText(adres).catch(() => {});
      melding('Doorstuurvenster niet gevonden. Het adres staat op het klembord.');
      return;
    }
    aan.focus();
    if (aan.tagName === 'INPUT') zetWaarde(aan, `${adres};`);
    else document.execCommand('insertText', false, `${adres};`);
    melding(`Doorsturen naar ${adres}: controleer en verstuur.`);
  },
  destroy() {
    this._stop?.();
    document.removeEventListener('click', this.sluit);
    Hulp.weg('todo');
  },
});
