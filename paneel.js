/* Zijpaneel: een schakelaar per module uit modules.js, in inklapbare groepen en subgroepen. Wijzigingen gaan direct
 * naar chrome.storage.sync; kern.js in de open Outlook-tabbladen hoort dat en zet de module aan of uit.
 * Standaard is alles ingeklapt; wat open staat, staat in chrome.storage.local `paneelOpen`. Elke groep en subgroep
 * toont hoeveel modules er aangevinkt zijn, en een schakelaar om alles in die (sub)groep in één keer aan of uit te
 * zetten (alles aan -> alles uit, anders alles aan; half aan = tussenstand). */
(async () => {
  const [inst, { paneelOpen = {} }] = await Promise.all([
    chrome.storage.sync.get(globalThis.STANDAARD),
    chrome.storage.local.get('paneelOpen'),
  ]);
  const lijst = document.getElementById('lijst');
  const open = { ...paneelOpen };
  const bewaarOpen = () => chrome.storage.local.set({ paneelOpen: open });

  function koppelOpen(details, sleutel) {
    details.open = !!open[sleutel];
    details.addEventListener('toggle', () => {
      if (details.open) open[sleutel] = true; else delete open[sleutel];
      bewaarOpen();
    });
  }

  function kop(naam, uitleg) {
    const s = document.createElement('summary');
    s.append(document.createTextNode(`${naam} `));
    const tel = document.createElement('span');
    tel.className = 'ext-tel';
    s.append(tel);
    const schakel = document.createElement('span');
    schakel.className = 'ext-schakel';
    schakel.setAttribute('role', 'switch');
    schakel.tabIndex = 0;
    schakel.title = `Alles in ${naam} aan of uit`;
    const wissel = (e) => {
      e.preventDefault(); e.stopPropagation();   // niet de groep in- of uitklappen
      const vakken = [...s.parentElement.querySelectorAll('label input[type=checkbox]')];
      const wil = !vakken.every((v) => v.checked);
      const nieuw = {};
      for (const v of vakken) { v.checked = wil; nieuw[v.dataset.sleutel] = wil; }
      chrome.storage.sync.set(nieuw);
      werkTellers();
    };
    schakel.addEventListener('click', wissel);
    schakel.addEventListener('keydown', (e) => { if (e.key === ' ' || e.key === 'Enter') wissel(e); });
    s.append(schakel);
    if (uitleg) { const u = document.createElement('small'); u.textContent = uitleg; s.append(u); }
    return s;
  }

  function label(m) {
    const l = document.createElement('label');
    const vak = document.createElement('input');
    vak.type = 'checkbox';
    vak.checked = inst[m.sleutel] !== false;
    vak.dataset.sleutel = m.sleutel;
    vak.onchange = () => { chrome.storage.sync.set({ [m.sleutel]: vak.checked }); werkTellers(); };
    const tekst = document.createElement('span');
    tekst.textContent = m.naam;
    const uitleg = document.createElement('small');
    uitleg.textContent = m.uitleg;
    tekst.append(uitleg);
    l.append(vak, tekst);
    return l;
  }

  /* Inbox-instellingen van Tellers (modules/teller.js): drempel voor rood en hoe vaak de opruimmelding komt.
   * chrome.storage.local `inboxInstellingen`; teller.js luistert mee en past het meteen toe. Geen checkboxen hier
   * (de groepsschakelaar telt die). */
  function inboxExtra() {
    const { standaard, keuzes } = globalThis.INBOX;
    const doos = document.createElement('div');
    doos.className = 'ext-extra';
    doos.id = 'inbox-instellingen';
    const veld = (tekst, invoer, na) => {
      // div, geen label: #lijst label is een module-rij (opmaak, groepsschakelaar telt 'label input').
      const r = document.createElement('div');
      r.className = 'veld';
      invoer.setAttribute('aria-label', tekst);
      const t = document.createElement('span'); t.textContent = tekst;
      r.append(t, invoer);
      if (na) { const n = document.createElement('span'); n.textContent = na; r.append(n); }
      return r;
    };
    const drempel = document.createElement('input');
    Object.assign(drempel, { type: 'number', min: 1, max: 9999, step: 1, id: 'inbox-drempel' });
    const meld = document.createElement('select');
    meld.id = 'inbox-meld';
    for (const [min, naam] of keuzes) meld.append(new Option(naam, String(min)));
    const melding = document.createElement('p');
    melding.className = 'ext-extra-melding';
    melding.setAttribute('role', 'status');
    const voorbeeld = document.createElement('button');
    voorbeeld.type = 'button';
    voorbeeld.id = 'inbox-voorbeeld';
    voorbeeld.textContent = 'Voorbeeld in Outlook';
    const zeg = (t, fout) => { melding.textContent = t; melding.classList.toggle('fout', !!fout); };
    chrome.storage.local.get('inboxInstellingen').then(({ inboxInstellingen }) => {
      const w = { ...standaard, ...(inboxInstellingen || {}) };
      drempel.value = String(w.drempel);
      meld.value = String(w.meldMin);
      if (!meld.value) meld.value = String(standaard.meldMin);
    });
    const bewaar = async () => {
      const d = Math.round(Number(drempel.value));
      if (!(d >= 1 && d <= 9999)) { zeg('Vul een getal van 1 tot 9999 in.', true); return; }
      await chrome.storage.local.set({ inboxInstellingen: { drempel: d, meldMin: Number(meld.value) } });
      zeg('Opgeslagen');
    };
    drempel.addEventListener('change', bewaar);
    meld.addEventListener('change', bewaar);
    voorbeeld.addEventListener('click', async () => {
      if (await stuurNaarOutlook({ type: 'owt-opruim-voorbeeld' })) zeg('Kijk in Outlook');
      else zeg('Geen Outlook-tabblad bereikt (open Outlook en ververs het).', true);
    });
    doos.append(veld('Rood boven', drempel, 'items in Postvak IN'), veld('Opruimherinnering', meld), voorbeeld, melding);
    return doos;
  }

  /* Bericht naar het actieve Outlook-tabblad, anders het laatst gebruikte (zoals diagnose.js). */
  async function stuurNaarOutlook(bericht) {
    const kandidaten = [];
    try { const [actief] = await chrome.tabs.query({ active: true, lastFocusedWindow: true }); if (actief?.id != null) kandidaten.push(actief.id); } catch { /* geen */ }
    const { outlookTabs = [] } = await chrome.storage.local.get('outlookTabs');
    for (const id of [...(Array.isArray(outlookTabs) ? outlookTabs : [])].reverse()) if (!kandidaten.includes(id)) kandidaten.push(id);
    for (const id of kandidaten) {
      try { if ((await chrome.tabs.sendMessage(Number(id), bericht))?.ok) return true; } catch { /* geen Outlook */ }
    }
    return false;
  }

  function werkTellers() {
    for (const d of lijst.querySelectorAll('details')) {
      const vakken = d.querySelectorAll('input[type=checkbox]');
      const aan = [...vakken].filter((v) => v.checked).length;
      const tel = d.querySelector(':scope > summary .ext-tel');
      if (tel) tel.textContent = `${aan}/${vakken.length}`;
      const sch = d.querySelector(':scope > summary .ext-schakel');
      if (sch) sch.setAttribute('aria-checked', aan === vakken.length ? 'true' : aan ? 'mixed' : 'false');
    }
  }

  const rij = (m) => (m.id === 'teller' ? [label(m), inboxExtra()] : [label(m)]);
  for (const g of globalThis.GROEPEN) {
    const mods = globalThis.MODULES.filter((m) => m.groep === g.id);
    if (!mods.length) continue;
    const groep = document.createElement('details');
    groep.className = 'ext-groep';
    groep.append(kop(g.naam, g.uitleg));
    const inhoud = document.createElement('div');
    inhoud.className = 'ext-groep-inhoud';
    if (g.subgroepen?.length) {
      for (const sg of g.subgroepen) {
        const smods = mods.filter((m) => m.subgroep === sg.id);
        if (!smods.length) continue;
        const sub = document.createElement('details');
        sub.className = 'ext-subgroep';
        sub.append(kop(sg.naam));
        const subInhoud = document.createElement('div');
        subInhoud.className = 'ext-groep-inhoud';
        for (const m of smods) subInhoud.append(...rij(m));
        sub.append(subInhoud);
        koppelOpen(sub, `s:${g.id}/${sg.id}`);
        inhoud.append(sub);
      }
      for (const m of mods.filter((m) => !g.subgroepen.some((sg) => sg.id === m.subgroep))) inhoud.append(...rij(m));
    } else {
      for (const m of mods) inhoud.append(...rij(m));
    }
    groep.append(inhoud);
    koppelOpen(groep, `g:${g.id}`);
    lijst.append(groep);
  }
  werkTellers();
})();

/* Als zijpaneel (niet als tabblad): verbinding met background.js houden, zodat de knop ⚙ in Outlook weet dat
 * het paneel open is. Op een tweede klik vraagt background.js het paneel te sluiten. */
(async () => {
  if (await chrome.tabs.getCurrent()) return;   // als tabblad geopend: niet meedoen
  const { id: windowId } = await chrome.windows.getCurrent();
  const verbind = () => {
    const port = chrome.runtime.connect({ name: 'zijpaneel' });
    port.postMessage({ windowId });
    port.onMessage.addListener((b) => { if (b?.type === 'sluit') window.close(); });
    port.onDisconnect.addListener(() => setTimeout(verbind, 200));   // achtergrond herstart: opnieuw melden
  };
  verbind();
})();
