/* Hulpfuncties voor de modules (globalThis.Hulp). Alleen stabiele selectors: aria-label, role, data-app-section,
 * id's. Nooit gegenereerde classes (.ms-…, .fui-…). Eigen elementen hebben het prefix owt-.
 *
 * Gedeelde balken: elke module zet een eigen sectie (.owt-sec-<id>) in een gedeelde balk en haalt die bij destroy
 * weer weg. Zo kunnen modules los aan en uit.
 *   - mailbalken(): één balk direct na de knoppen van elke geopende mail (bij Doorsturen)
 *   - lijstbalk():  één balk boven de berichtenlijst
 */
(() => {
  if (globalThis.Hulp) return;

  /* aria-labels van Outlook (NL + EN). Draai je Outlook in een andere taal of wijzigt Microsoft een label: hier aanpassen. */
  const L = {
    doorsturen: ['Forward', 'Doorsturen'],
    categoriseren: ['Categorize', 'Categoriseren'],
    aan: ['To', 'Aan'],
    berichttekst: ['Message body', 'Berichttekst', 'Hoofdtekst van bericht'],
    zoeken: [
      'Search', 'Zoeken',
      'Search for email, meetings, files and more', 'Search mail, meetings, files and more',
      'Zoek naar e-mail, vergaderingen, bestanden en meer',
    ],
    zoekenSluiten: ['Exit search', 'Zoeken afsluiten', 'Clear search', 'Zoekopdracht wissen'],
    berichtacties: ['Message actions', 'Berichtacties'],
    snelleActies: ['Quick actions', 'Snelle acties'],
  };

  /* Leesweergave; zo slaan we de knop Doorsturen in het lint over. */
  const LEESWEERGAVE = [
    '[data-app-section="MailReadCompose"]',
    '[data-app-section="ConversationContainer"]',
    '[data-app-section="ReadingPane"]',
    '[aria-label="Reading Pane"]',
    '[aria-label="Leesvenster"]',
    '[role="main"]',
  ].join(',');

  const esc = (s) => (globalThis.CSS?.escape ? CSS.escape(s) : String(s).replace(/"/g, '\\"'));
  const aria = (tag, labels) => labels.map((l) => `${tag}[aria-label="${esc(l)}"]`).join(',');
  const zichtbaar = (n) => !!n && n.isConnected && n.getClientRects().length > 0;
  const eerste = (root, sel) => [...(root || document).querySelectorAll(sel)].find(zichtbaar) || null;
  const slaap = (ms) => new Promise((r) => setTimeout(r, ms));

  function wachtOp(fn, max = 5000, stap = 100) {
    return new Promise((klaar) => {
      const begin = Date.now();
      (function tik() {
        let r = null;
        try { r = fn(); } catch { /* negeren */ }
        if (r) return klaar(r);
        if (Date.now() - begin > max) return klaar(null);
        setTimeout(tik, stap);
      })();
    });
  }

  function el(tag, attr = {}, kinderen = []) {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attr)) {
      if (k === 'class') n.className = v;
      else if (k === 'text') n.textContent = v;
      else if (k.startsWith('on') && typeof v === 'function') n.addEventListener(k.slice(2), v);
      else if (v != null) n.setAttribute(k, v);
    }
    for (const c of [].concat(kinderen)) if (c) n.append(c);
    return n;
  }

  function melding(tekst, ms = 3000) {
    let t = document.getElementById('owt-toast');
    if (!t) { t = el('div', { id: 'owt-toast', role: 'status', 'aria-live': 'polite' }); document.body.append(t); }
    t.textContent = tekst;
    t.hidden = false;
    clearTimeout(t._timer);
    t._timer = setTimeout(() => { t.hidden = true; }, ms);
  }

  function toets(doel, key) {
    const code = { Enter: 13, Escape: 27 }[key];
    for (const type of ['keydown', 'keypress', 'keyup']) {
      doel.dispatchEvent(new KeyboardEvent(type, { key, code: key, keyCode: code, which: code, bubbles: true, cancelable: true }));
    }
  }

  /* Waarde zetten in een <input> van React. */
  function zetWaarde(input, waarde) {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, waarde);
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function knop(tekst, title, onclick, kleur) {
    const b = el('button', { class: 'owt-btn', type: 'button', title, onclick: (e) => { e.stopPropagation(); onclick(e); } });
    if (kleur) b.append(el('span', { class: 'owt-dot', style: `background:${kleur}` }));
    b.append(tekst);
    return b;
  }

  /* Handmatige labels (Gegevens) plus de uit Outlook ingelezen categorieën; bij dezelfde naam wint Gegevens. */
  function labelLijst(gegevens = {}) {
    const uit = [];
    const gezien = new Set();
    for (const l of [...(gegevens.labels || []), ...(gegevens.outlookCategorieen || [])]) {
      const naam = String(l?.naam || '').trim();
      if (!naam || gezien.has(naam.toLowerCase())) continue;
      gezien.add(naam.toLowerCase());
      uit.push({ ...l, naam });
    }
    return uit;
  }

  /* Balk per geopende mail, direct na de berichtacties bovenaan (niet na "Snelle acties" onderaan).
   * Geeft [{ balk, doorsturen }]. */
  function mailbalken() {
    const uit = [];
    const ankers = new Set();
    const kandidaten = [...document.querySelectorAll(aria('button', L.doorsturen))]
      .filter((b) => zichtbaar(b) && !b.closest('[role="menu"]') && b.closest(LEESWEERGAVE));
    /* Onderaan staat nog een Doorsturen als menu-item in "Snelle acties"; die slaan we over.
     * Bij voorkeur de berichtacties bovenaan het bericht. */
    const snel = aria('[role="toolbar"]', L.snelleActies);
    const acties = aria('[role="toolbar"]', L.berichtacties);
    const boven = kandidaten.filter((b) => b.getAttribute('role') !== 'menuitem' && !b.closest(snel));
    const inActies = boven.filter((b) => b.closest(acties));
    for (const fwd of (inActies.length ? inActies : boven.length ? boven : kandidaten)) {
      const anker = fwd.closest('[role="toolbar"]') || fwd.parentElement;
      if (!anker?.parentElement || ankers.has(anker)) continue;
      ankers.add(anker);
      let balk = anker.nextElementSibling;
      if (!balk?.classList.contains('owt-mailbalk')) {
        balk = el('div', { class: 'owt-bar owt-mailbalk', role: 'group', 'aria-label': 'Outlook RV' });
        anker.after(balk);
      }
      uit.push({ balk, doorsturen: fwd });
    }
    return uit;
  }

  /* Balk bovenaan de berichtenlijst, als eerste kind van [data-app-section="MessageList"]. */
  function lijstbalk() {
    const lijst = eerste(document, '[data-app-section="MessageList"]');
    if (!lijst) return null;
    let balk = document.getElementById('owt-lijstbalk');
    if (!balk) balk = el('div', { id: 'owt-lijstbalk', role: 'toolbar', 'aria-label': 'Outlook RV' });
    if (lijst.firstElementChild !== balk) lijst.insertBefore(balk, lijst.firstChild);
    return balk;
  }

  /* Eigen sectie in een balk; maakt hem als hij er nog niet is. vul(sectie) vult een nieuwe sectie. */
  function sectie(balk, id, vul) {
    let s = balk.querySelector(`:scope > .owt-sec-${id}`);
    if (!s) {
      s = el('div', { class: `owt-sec owt-sec-${id}` });
      vul(s);
      balk.append(s);
    }
    return s;
  }

  const weg = (id) => document.querySelectorAll(`.owt-sec-${id}`).forEach((n) => n.remove());

  globalThis.Hulp = { L, LEESWEERGAVE, aria, zichtbaar, eerste, slaap, wachtOp, el, melding, toets, zetWaarde, knop, labelLijst, mailbalken, lijstbalk, sectie, weg };
})();
