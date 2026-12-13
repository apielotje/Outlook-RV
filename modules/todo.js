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
    const { L, aria, zichtbaar, wachtOp, zetWaarde, toets, slaap, melding, deeplink, mailId, categorieen } = Hulp;
    const link = deeplink();
    const id = mailId();
    const labels = categorieen();   // nog vóór het opstelvenster de kop vervangt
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
    if (aan.tagName === 'INPUT') zetWaarde(aan, adres);
    else document.execCommand('insertText', false, adres);
    await slaap(200);    // autocomplete laten reageren
    toets(aan, 'Enter'); // ontvanger bevestigen; geen ";" in het veld (dat gaf "Geen resultaat gevonden")
    await slaap(150);

    /* Bovenaan de body de deeplink (als die er is) en de labels, in een vaste vorm voor de To-Do-parser. */
    const body = await wachtOp(() => [...document.querySelectorAll(aria('div[contenteditable="true"]', L.berichttekst))].filter(zichtbaar)[0] || null, 3000);
    if (!body) { melding('Berichtveld niet gevonden; mail niet verzonden.'); return; }
    const esc = (s) => String(s).replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
    const regels = [];
    if (link) regels.push(`Deeplink: <a href="${esc(link)}">${esc(link)}</a>`);
    regels.push(`Labels: ${esc(JSON.stringify(labels))}`);
    const html = `${regels.join('<br>')}<br><br>`;
    body.focus();
    const sel = getSelection();
    const r = document.createRange();
    r.setStart(body, 0);
    r.collapse(true);
    sel.removeAllRanges();
    sel.addRange(r);
    document.execCommand('insertHTML', false, html);

    /* Meteen versturen. Lukt dat niet, dan blijft het venster staan en archiveren we niets. */
    const klaarOmTeVerzenden = () => {
      const b = Hulp.verzendKnop();
      return b && !b.disabled && b.getAttribute('aria-disabled') !== 'true' ? b : null;
    };
    let verzend = await wachtOp(klaarOmTeVerzenden, 4000);
    if (!verzend && aan.isConnected) {   // ontvanger nog niet bevestigd: nog een Enter
      toets(aan, 'Enter');
      await slaap(200);
      verzend = await wachtOp(klaarOmTeVerzenden, 2000);
    }
    if (!verzend) { melding('Verzendknop niet gevonden of nog niet actief; controleer en verstuur zelf.'); return; }
    verzend.click();
    const dicht = await wachtOp(() => {
      const veld = document.querySelector(`${aria('[contenteditable="true"]', L.aan)},${aria('input', L.aan)}`);
      return !veld || !zichtbaar(veld);
    }, 8000);
    if (!dicht) { melding('Verzenden lukte niet; controleer het opstelvenster.'); return; }

    /* Alleen archiveren als we een mail-ID hebben en weer op dezelfde mail staan. */
    if (!id) { melding(`Mail verzonden naar ${adres} (geen deeplink; niet gearchiveerd).`); return; }
    const terug = await wachtOp(() => location.pathname.includes(id), 3000, 100);
    if (!terug) { melding(`Mail verzonden naar ${adres}; origineel niet automatisch gearchiveerd.`); return; }
    const archief = Hulp.archiefKnop();
    if (!archief) { melding(`Mail verzonden naar ${adres}; archiveren niet gevonden.`); return; }
    archief.click();
    melding(`Mail verzonden naar ${adres} en gearchiveerd.`);
  },
  destroy() {
    this._stop?.();
    document.removeEventListener('click', this.sluit);
    Hulp.weg('todo');
  },
});
