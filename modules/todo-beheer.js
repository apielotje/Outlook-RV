/* To-Do beheer: icoon naast de instellingen in de RV-balk. Toont de bestaande borden/lijsten en eigen linkjes
 * (titel + e-mailadres) en laat je er een toevoegen of weggooien. Alleen lokaal in chrome.storage.local. */
Ext.register({
  id: 'todo-beheer',
  init(Ext) {
    this._ext = Ext;
    this._stop = Ext.volg(() => this.plaats(Ext));
    this._sluit = (e) => this.sluitBuiten(e);
    document.addEventListener('click', this._sluit);
    Ext.klaar(() => this.plaats(Ext));
  },
  update(Ext) { Hulp.weg('todo-beheer'); this.plaats(Ext); },
  destroy() {
    this._stop?.();
    document.removeEventListener('click', this._sluit);
    Hulp.weg('todo-beheer');
  },
  sluitBuiten(e) {
    for (const menu of document.querySelectorAll('.owt-beheer')) {
      if (menu.hidden || menu.contains(e.target) || menu.parentElement?.contains(e.target)) continue;
      menu.hidden = true;
    }
  },
  plaats(Ext) {
    const balk = Hulp.rvbalk();
    if (!balk) return;
    Hulp.sectie(balk, 'todo-beheer', (s) => s.append(this.knop(Ext)));
  },
  knop(Ext) {
    const { el } = Hulp;
    const menu = el('div', { class: 'owt-menu owt-beheer', role: 'menu', hidden: '' });
    menu.addEventListener('click', (e) => e.stopPropagation());
    const img = el('img', { src: chrome.runtime.getURL('img/todo-32x32.png'), alt: '', width: '16', height: '16' });
    const knop = el('button', {
      class: 'owt-btn owt-icoon-knop', type: 'button', title: 'To-Do linkjes beheren',
      'aria-haspopup': 'menu', 'aria-label': 'To-Do linkjes beheren',
    }, [img]);
    knop.addEventListener('click', (e) => {
      e.stopPropagation();
      const open = menu.hidden;
      if (open) {
        this.vul(Ext, menu);
        const r = knop.getBoundingClientRect();
        menu.style.position = 'fixed';
        menu.style.left = `${Math.max(4, Math.min(r.left, innerWidth - 320))}px`;
        menu.style.top = `${r.bottom + 4}px`;
      }
      menu.hidden = !open;
    });
    return el('div', { class: 'owt-dropdown' }, [knop, menu]);
  },
  vul(Ext, menu) {
    const { el } = Hulp;
    const todo = Ext.gegevens.todo || {};
    const borden = todo.borden || [];
    const links = todo.links || [];
    const lijst = el('div', { class: 'owt-beheer-lijst' });
    for (const bord of borden) {
      for (const l of bord.lijsten || []) {
        lijst.append(el('div', { class: 'owt-beheer-item' }, [
          el('span', { class: 'owt-beheer-titel', text: `${bord.naam} › ${l.naam}` }),
          el('span', { class: 'owt-beheer-email', text: todoAdres(todo, bord.id, l.id) }),
        ]));
      }
    }
    links.forEach((l, i) => {
      lijst.append(el('div', { class: 'owt-beheer-item' }, [
        el('span', { class: 'owt-beheer-titel', text: l.titel || l.email }),
        el('span', { class: 'owt-beheer-email', text: l.email }),
        el('button', {
          class: 'owt-beheer-weg', type: 'button', title: 'Verwijderen',
          'aria-label': `Verwijder ${l.titel || l.email}`, text: '×',
          onclick: (e) => { e.stopPropagation(); this.verwijder(i); },
        }),
      ]));
    });
    if (!lijst.children.length) lijst.append(el('div', { class: 'owt-menu-leeg', text: 'Nog geen To-Do linkjes.' }));
    const titel = el('input', { class: 'owt-beheer-input', type: 'text', placeholder: 'Titel', 'aria-label': 'Titel' });
    const email = el('input', { class: 'owt-beheer-input', type: 'email', placeholder: 'E-mailadres', 'aria-label': 'E-mailadres' });
    const voeg = el('button', {
      class: 'owt-btn owt-beheer-toevoegen', type: 'button', text: 'Toevoegen',
      onclick: (e) => { e.stopPropagation(); this.voegToe(titel.value, email.value); },
    });
    menu.replaceChildren(
      el('div', { class: 'owt-menu-groep', text: 'To-Do linkjes' }),
      lijst,
      el('div', { class: 'owt-beheer-form' }, [titel, email, voeg]),
    );
  },
  async voegToe(titel, email) {
    const adres = String(email || '').trim();
    if (!/^[^@\s]+@[^@\s]+$/.test(adres)) { Hulp.melding('Vul een geldig e-mailadres in.'); return; }
    const naam = String(titel || '').trim() || adres;
    await this.bewaar((links) => links.push({ titel: naam, email: adres }));
    Hulp.melding(`To-Do linkje "${naam}" toegevoegd.`);
  },
  async verwijder(i) {
    await this.bewaar((links) => links.splice(i, 1));
    Hulp.melding('To-Do linkje verwijderd.');
  },
  async bewaar(mutatie) {
    const { gegevens } = await chrome.storage.local.get('gegevens');
    const todo = { ...structuredClone(globalThis.GEGEVENS.todo), ...(gegevens?.todo || {}) };
    const links = [...(todo.links || [])];
    mutatie(links);
    todo.links = links;
    await chrome.storage.local.set({ gegevens: { ...(gegevens || {}), todo } });
  },
});
