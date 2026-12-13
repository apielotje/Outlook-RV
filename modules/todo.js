/* To-Do router: menu ✓ To-Do naast de labels bij een geopende mail. Een lijst kiezen start de native Doorsturen van
 * Outlook en vult todo+{bord}-{lijst}@{domein} in het veld Aan in. Versturen doe je zelf. Borden: Gegevens > todo. */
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
    for (const onderwerp of Hulp.onderwerpen()) {
      const balk = Hulp.kopbalk(onderwerp);
      Hulp.sectie(balk, 'todo', (s) => s.append(this.menu(Ext)));
    }
  },
  menu(Ext) {
    const { el } = Hulp;
    const todo = Ext.gegevens.todo || {};
    const menu = el('div', { class: 'owt-menu', role: 'menu', hidden: '' });
    const borden = todo.borden || [];
    const links = todo.links || [];
    if (!borden.length && !links.length) menu.append(el('div', { class: 'owt-menu-leeg', text: 'Nog geen To-Do linkjes. Voeg ze toe via het To-Do-icoon in de RV-balk of in het zijpaneel (Gegevens).' }));
    for (const bord of borden) {
      menu.append(el('div', { class: 'owt-menu-groep', text: bord.naam }));
      for (const lijst of bord.lijsten || []) {
        const adres = todoAdres(todo, bord.id, lijst.id);
        menu.append(el('button', {
          class: 'owt-menu-item', type: 'button', role: 'menuitem', title: adres, text: lijst.naam,
          onclick: (e) => { e.stopPropagation(); this.sluit(); this.doorsturen(adres); },
        }));
      }
    }
    if (links.length) {
      menu.append(el('div', { class: 'owt-menu-groep', text: 'Eigen linkjes' }));
      for (const l of links) {
        menu.append(el('button', {
          class: 'owt-menu-item', type: 'button', role: 'menuitem', title: l.email, text: l.titel || l.email,
          onclick: (e) => { e.stopPropagation(); this.sluit(); this.doorsturen(l.email); },
        }));
      }
    }
    const knop = Hulp.knop('✓ To-Do ▾', 'Doorsturen naar een To-Do lijst', () => {
      const open = menu.hidden;
      this.sluit();
      if (open) {
        const r = knop.getBoundingClientRect();
        menu.style.position = 'fixed';
        menu.style.left = `${Math.max(4, Math.min(r.left, innerWidth - 240))}px`;
        menu.style.top = `${r.bottom + 4}px`;
      }
      menu.hidden = !open;
    });
    knop.setAttribute('aria-haspopup', 'menu');
    return el('div', { class: 'owt-dropdown' }, [knop, menu]);
  },
  async doorsturen(adres) {
    const { L, aria, zichtbaar, wachtOp, zetWaarde, melding } = Hulp;
    const knop = Hulp.doorsturenKnop();
    if (!knop) { melding('Open eerst een mail om door te sturen.'); return; }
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
