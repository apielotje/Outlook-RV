/* To-Do router: menu ✓ To-Do naast de labels bij een geopende mail. Een lijst kiezen start de native Doorsturen van
 * Outlook, vult todo+{bord}-{lijst}@{domein} in het veld Aan in, zet deeplink en labels bovenaan, verstuurt na
 * controle van de ontvanger en archiveert het origineel. Borden: Gegevens > todo. */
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
  /* Doorsturen naar een To-Do-adres. Elke stap die niet lukt, stopt met een foutcode (docs/foutcodes.md) en er
   * wordt niets verstuurd of gearchiveerd dat niet klopt:
   *   - vóór Verzenden: de ontvanger-pil in Aan moet precies dit adres zijn (Enter kiest anders misschien een ander
   *     contact uit de autocomplete);
   *   - na Verzenden: het opstelvenster moet dicht zijn;
   *   - na Archiveren: de mail moet weg zijn (andere URL of de kop van de mail verdwenen). */
  async doorsturen(adres) {
    const { L, aria, zichtbaar, wachtOp, zetWaarde, toets, slaap, melding, deeplink, mailId, categorieen, ontvangers } = Hulp;
    const fout = (code, tekst, details) => Hulp.fout('todo', code, tekst, details);
    const link = deeplink();
    const id = mailId();
    const labels = categorieen();   // nog vóór het opstelvenster de kop vervangt
    const knop = Hulp.doorsturenKnop();
    if (!knop) { fout('TODO-DOORSTUREN', 'Doorsturen-knop niet gevonden. Open eerst een mail.'); return; }
    knop.click();
    const aanVelden = () => [...document.querySelectorAll(`${aria('[contenteditable="true"]', L.aan)},${aria('input', L.aan)}`)].filter(zichtbaar);
    const aan = await wachtOp(() => {
      const velden = aanVelden();
      return velden.find((v) => !(v.value || v.textContent || '').trim()) || velden[0];
    }, 6000);
    if (!aan) {
      navigator.clipboard?.writeText(adres).catch(() => {});
      fout('TODO-AAN', 'Doorstuurvenster niet gevonden; het adres staat op het klembord.', { velden: aanVelden().length });
      return;
    }
    aan.focus();
    if (aan.tagName === 'INPUT') zetWaarde(aan, adres);
    else document.execCommand('insertText', false, adres);
    /* Gemeten 2026-12-16: Enter na een vaste 200 ms was te vroeg (geen pil; pas een tweede Enter werkte). Wacht tot
     * Outlook de suggestielijst toont (het Aan-veld wijst ernaar met aria-controls, ±180 ms) en dan nog 150 ms; dan
     * staat de pil er ±60 ms na Enter. Zonder suggestielijst (bijv. andere Outlook-versie) gewoon na 2 s. */
    const suggesties = () => {
      const lijst = document.getElementById(aan.getAttribute('aria-controls') || aan.getAttribute('aria-owns') || '');
      return !!lijst && [...lijst.querySelectorAll('[role="option"]')].some(zichtbaar);
    };
    await wachtOp(suggesties, 2000, 25);
    await slaap(150);
    toets(aan, 'Enter'); // ontvanger bevestigen; geen ";" in het veld (dat gaf "Geen resultaat gevonden")

    /* Controle vóór verzenden: alle ontvangers in Aan moeten dit ene adres zijn. Enter kiest de bovenste suggestie;
     * dat kan een ander contact zijn. */
    const doel = adres.toLowerCase();
    const klopt = () => { const o = ontvangers(aan); return o.length > 0 && o.every((a) => a === doel); };
    let goed = await wachtOp(klopt, 2000, 50);
    for (let poging = 0; !goed && poging < 2 && aan.isConnected && !ontvangers(aan).length; poging++) {   // nog geen pil: nog eens Enter
      toets(aan, 'Enter');
      goed = await wachtOp(klopt, 1500, 50);
    }
    if (!goed) {
      const o = ontvangers(aan);
      fout('TODO-ONTVANGER', o.length
        ? 'Outlook koos een andere ontvanger dan het To-Do-adres; niet verzonden. Controleer het veld Aan.'
        : 'Ontvanger niet bevestigd in Aan; niet verzonden. Controleer het veld Aan.',
      { pillen: o.length, anders: o.filter((a) => a !== doel).length });
      return;
    }

    /* Bovenaan de body de deeplink (als die er is) en de labels, in een vaste vorm voor de To-Do-parser. */
    const body = await wachtOp(() => [...document.querySelectorAll(aria('div[contenteditable="true"]', L.berichttekst))].filter(zichtbaar)[0] || null, 3000);
    if (!body) { fout('TODO-BODY', 'Berichtveld niet gevonden; niet verzonden.'); return; }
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
    if (!body.textContent.includes('Labels:')) { fout('TODO-BODY', 'Deeplink en labels niet in het bericht gezet; niet verzonden.'); return; }

    /* Versturen. Lukt dat niet, dan blijft het venster staan en archiveren we niets. */
    const verzend = await wachtOp(() => {
      const b = Hulp.verzendKnop();
      return b && !b.disabled && b.getAttribute('aria-disabled') !== 'true' ? b : null;
    }, 4000);
    if (!verzend) { fout('TODO-VERZENDKNOP', 'Verzendknop niet gevonden of niet actief; controleer en verstuur zelf.', { gevonden: !!Hulp.verzendKnop() }); return; }
    verzend.click();
    const dicht = await wachtOp(() => {
      const veld = document.querySelector(`${aria('[contenteditable="true"]', L.aan)},${aria('input', L.aan)}`);
      return !veld || !zichtbaar(veld);
    }, 8000);
    if (!dicht) { fout('TODO-VERZONDEN', 'Het opstelvenster ging niet dicht na Verzenden; controleer of de mail verstuurd is.'); return; }

    /* Alleen archiveren als we een mail-ID hebben en weer op dezelfde mail staan. */
    if (!id) { melding(`Mail verzonden naar ${adres} (geen deeplink; niet gearchiveerd).`); return; }
    const terug = await wachtOp(() => location.pathname.includes(id), 3000, 100);
    if (!terug) { fout('TODO-TERUG', `Mail verzonden naar ${adres}; origineel niet gearchiveerd (niet terug op de mail).`); return; }
    const archief = Hulp.archiefKnop();
    if (!archief) { fout('TODO-ARCHIEFKNOP', `Mail verzonden naar ${adres}; knop Archiveren niet gevonden, archiveer zelf.`); return; }
    const kop = Hulp.onderwerpen()[0] || null;
    archief.click();
    /* Controle na archiveren: Outlook gaat dan naar een andere mail (andere URL) of de kop van deze mail verdwijnt. */
    const weg = await wachtOp(() => !location.pathname.includes(id) || (kop && !kop.isConnected), 4000);
    if (!weg) { fout('TODO-ARCHIEF', `Mail verzonden naar ${adres}; archiveren niet bevestigd, controleer de mail.`); return; }
    melding(`Mail verzonden naar ${adres} en gearchiveerd.`);
  },
  destroy() {
    this._stop?.();
    document.removeEventListener('click', this.sluit);
    Hulp.weg('todo');
  },
});
