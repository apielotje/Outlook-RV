/* Hulpfuncties voor de modules (globalThis.Hulp). Alleen stabiele selectors: aria-label, role, data-app-section,
 * id's. Nooit gegenereerde classes (.ms-…, .fui-…). Eigen elementen hebben het prefix owt-.
 *
 * Gedeelde balken: elke module zet een eigen sectie (.owt-sec-<id>) in een gedeelde balk en haalt die bij destroy
 * weer weg. Zo kunnen modules los aan en uit.
 *   - kopbalk():  naast het onderwerp van een geopende mail (labels, To-Do, deeplink)
 *   - rvbalk():   de slanke balk onder de eigen lint-tab "RV" (focus, instellingen)
 */
(() => {
  if (globalThis.Hulp) return;

  /* aria-labels van Outlook (NL + EN). Draai je Outlook in een andere taal of wijzigt Microsoft een label: hier aanpassen. */
  const L = {
    doorsturen: ['Forward', 'Doorsturen'],
    categoriseren: ['Categorize', 'Categoriseren'],
    aan: ['To', 'Aan'],
    berichttekst: ['Message body', 'Berichttekst', 'Hoofdtekst van bericht'],
    berichtacties: ['Message actions', 'Berichtacties'],
    snelleActies: ['Quick actions', 'Snelle acties'],
    verzenden: ['Send', 'Verzenden'],
    archiveren: ['Archive', 'Archiveren'],
    /* Gemeten 2026-12-16: de lintknop heet "Nieuwe e-mail"; "Nieuw" bestaat niet meer (oude namen als reserve). */
    nieuw: ['Nieuwe e-mail', 'New mail', 'Nieuw', 'New'],
    plakken: ['Plakken', 'Paste'],
  };

  /* Leesweergave; zo slaan we de knop Doorsturen in het lint over. */
  const LEESWEERGAVE = [
    '[data-app-section="MailReadCompose"]',
    '[data-app-section="ConversationContainer"]',
    '[data-app-section="ReadingPane"]',
    '[aria-label="Reading Pane"]',
    '[aria-label="Leesvenster"]',
    '[role="main"]',
    // Mail in een nieuw venster: geen role=main; het onderwerp zit in #ItemReadingPaneContainer binnen
    // data-app-section Form_Content (gemeten 2026-12-16). Het lint valt daar buiten.
    '[data-app-section="Form_Content"]',
    '#ItemReadingPaneContainer',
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

  function melding(tekst, ms = 3000, isFout = false) {
    let t = document.getElementById('owt-toast');
    if (!t) { t = el('div', { id: 'owt-toast', role: 'status', 'aria-live': 'polite' }); document.body.append(t); }
    t.textContent = tekst;
    t.classList.toggle('owt-toast-fout', isFout);
    t.hidden = false;
    clearTimeout(t._timer);
    t._timer = setTimeout(() => { t.hidden = true; }, ms);
  }

  /* ---------- Logboek en foutcodes ----------
   * Elke stap die mislukt, krijgt een vaste code (lijst: docs/foutcodes.md). Hulp.fout() toont de melding mét code en
   * zet een regel in het logboek (chrome.storage.local `owtLog`, de laatste 100). Het zijpaneel maakt daar met
   * "Rapport kopiëren" een rapport van om aan Claude te geven.
   * Privacy (AVG): in het logboek alleen module, code, stap en getallen/ja-nee. Geen mailinhoud, onderwerpen, namen,
   * URL's of ID's; e-mailadressen worden vervangen door <adres>. */
  const LOG_MAX = 100;
  let logRij = Promise.resolve();
  function schoon(details = {}) {
    const uit = {};
    for (const [k, v] of Object.entries(details || {}).slice(0, 12)) {
      if (typeof v === 'number' || typeof v === 'boolean') uit[k] = v;
      else if (v != null) {
        uit[k] = String(v).replace(/[^\s<>"';,]+@[^\s<>"';,]+/g, '<adres>').replace(/https?:\/\/\S+/g, '<url>').slice(0, 120);
      }
    }
    return uit;
  }
  function log(module, code, details = {}, niveau = 'fout') {
    const regel = { tijd: Date.now(), versie: versie(), module: String(module), code: String(code), niveau, ...schoon(details) };
    if (niveau === 'fout') console.warn('[Outlook RV]', regel.code, regel);
    if (!globalThis.chrome?.runtime?.id) return Promise.resolve();   // extensie herladen: dit tabblad praat niet meer
    logRij = logRij.then(async () => {
      const { owtLog = [] } = await chrome.storage.local.get('owtLog');
      const lijst = Array.isArray(owtLog) ? owtLog : [];
      // Dezelfde fout vlak achter elkaar (bijv. bij elke paginawijziging): één regel met een teller.
      const vorige = lijst[lijst.length - 1];
      if (vorige && vorige.module === regel.module && vorige.code === regel.code && regel.tijd - vorige.tijd < 60000) {
        vorige.aantal = (vorige.aantal || 1) + 1;
        vorige.tijd = regel.tijd;
      } else lijst.push(regel);
      await chrome.storage.local.set({ owtLog: lijst.slice(-LOG_MAX) });
    }).catch(() => {});
    return logRij;
  }
  /* Iets lukte niet: melding met code voor de gebruiker, regel in het logboek. Staat er iets persoonlijks in de tekst
   * (zoals een categorienaam), geef dan in details een eigen `tekst` voor het logboek zonder die naam. */
  function fout(module, code, tekst, details = {}) {
    melding(`${tekst} [${code}]`, 6000, true);
    return log(module, code, { tekst, ...details });
  }
  const versie = () => { try { return chrome.runtime.getManifest().version; } catch { return '?'; } };

  /* Zelftest: de selectors waar de extensie op leunt, met hoeveel er op deze pagina zijn en hoeveel zichtbaar.
   * `wanneer` zegt wanneer hij er hoort te zijn: altijd, bij een open mail of bij opstellen. */
  const ZELFTEST = [
    { naam: 'lint-tabs', sel: '#tablist [role="tab"]', wanneer: 'altijd' },
    { naam: 'lint-paneel', sel: '#BottomBar [role="tabpanel"]', wanneer: 'altijd' },
    { naam: 'lint-nieuw', sel: aria('button', L.nieuw), wanneer: 'altijd' },
    { naam: 'lint-categoriseren', sel: aria('button', L.categoriseren), wanneer: 'mail' },
    { naam: 'lint-archiveren', sel: aria('button', L.archiveren), wanneer: 'mail' },
    { naam: 'zoekveld', sel: '#topSearchInput', wanneer: 'altijd' },
    { naam: 'mappen', sel: '[data-app-section="NavigationPane"] [role="treeitem"]', wanneer: 'altijd' },
    { naam: 'mappen-kopregel', sel: '[data-app-section="NavigationPane"] [role="treeitem"][aria-level="1"]', wanneer: 'altijd' },
    { naam: 'favorieten-labels', sel: '[data-app-section="NavigationPane"] [data-icon-name="TagIconBundle"]', wanneer: 'altijd' },
    { naam: 'postvak-in-aantal', sel: '[data-app-section="NavigationPane"] [role="treeitem"][title^="Postvak IN - "], [data-app-section="NavigationPane"] [role="treeitem"][title^="Inbox - "]', wanneer: 'altijd' },
    { naam: 'mail-onderwerp', sel: '[role="heading"][id$="_SUBJECT"]', wanneer: 'mail' },
    { naam: 'mail-berichtacties', sel: aria('[role="toolbar"]', L.berichtacties), wanneer: 'mail' },
    { naam: 'mail-doorsturen', sel: `${aria('button', L.doorsturen)},${aria('[role="menuitem"]', L.doorsturen)}`, wanneer: 'mail' },
    { naam: 'opstellen-aan', sel: `${aria('[contenteditable="true"]', L.aan)},${aria('input', L.aan)}`, wanneer: 'opstellen' },
    { naam: 'opstellen-berichttekst', sel: aria('div[contenteditable="true"]', L.berichttekst), wanneer: 'opstellen' },
    { naam: 'opstellen-verzenden', sel: aria('button', L.verzenden), wanneer: 'opstellen' },
    { naam: 'rv-tab', sel: '#owt-rv-tab', wanneer: 'altijd' },
    { naam: 'rv-balk', sel: '#owt-rv-balk', wanneer: 'altijd' },
  ];
  function zelftest() {
    const tel = (sel) => { const a = [...document.querySelectorAll(sel)]; return { n: a.length, zichtbaar: a.filter(zichtbaar).length }; };
    const context = {
      mail: tel('[role="heading"][id$="_SUBJECT"]').n > 0,
      opstellen: tel(aria('div[contenteditable="true"]', L.berichttekst)).zichtbaar > 0,
    };
    const regels = ZELFTEST.map((t) => {
      const { n, zichtbaar: z } = tel(t.sel);
      const nodig = t.wanneer === 'altijd' || context[t.wanneer];
      return { naam: t.naam, wanneer: t.wanneer, n, zichtbaar: z, ok: nodig ? n > 0 : null };
    });
    /* Knopnamen in het lint en boven de mail (geen persoonsgegevens; helpt een hernoemde knop te vinden). */
    /* Alleen het lint en de vaste werkbalken boven/onder de mail; niet de lijst, bijlagen of het opstelvenster. */
    const balken = ['#outerRibbonContainer', aria('[role="toolbar"]', L.berichtacties), aria('[role="toolbar"]', L.snelleActies)].join(',');
    const knopNamen = [...document.querySelectorAll(balken)]
      .flatMap((b) => [...b.querySelectorAll('button[aria-label], [role="menuitem"][aria-label], [role="button"][aria-label]')])
      .map((b) => b.getAttribute('aria-label').replace(/[^\s<>"';,]+@[^\s<>"';,]+/g, '<adres>').slice(0, 40));
    return { context, regels, knopNamen: [...new Set(knopNamen)].slice(0, 60) };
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

  /* Draait Outlook als app (PWA)? Dan heeft het venster geen zijpaneel. In een gewoon tabblad is display-mode 'browser'. */
  // sessionStorage owt-test-app: alleen voor tools/test.js (Chromium kan display-mode niet nabootsen).
  const alsApp = () => ['standalone', 'window-controls-overlay', 'minimal-ui']
    .some((m) => globalThis.matchMedia?.(`(display-mode: ${m})`).matches) || sessionStorage.getItem('owt-test-app') === '1';

  /* Labels in het blok Favorieten van de mappenlijst: treeitems met het tag-icoon tussen de eerste kopregel
   * (aria-level 1) en de volgende (gemeten 2026-12-13). Geeft [{ item, naam }] in schermvolgorde. */
  function favorietLabels() {
    const alle = [...document.querySelectorAll('[data-app-section="NavigationPane"] [role="treeitem"]')];
    const kop = alle.findIndex((i) => i.getAttribute('aria-level') === '1');
    if (kop < 0) return [];
    const eind = alle.findIndex((i, n) => n > kop && i.getAttribute('aria-level') === '1');
    return alle.slice(kop + 1, eind < 0 ? undefined : eind)
      .filter((i) => i.querySelector('[data-icon-name="TagIconBundle"]'))
      .map((item) => ({ item, naam: ((item.querySelector(':scope > span') || item).textContent || '')
        .replace(/[\uE000-\uF8FF\u200B-\u200F\u2060-\u206F\uFEFF]/g, '').replace(/\s+/g, ' ').trim() }))
      .filter((x) => x.naam);
  }

  /* Onderwerp-koppen van geopende mails (één per bericht). */
  function onderwerpen() {
    const sels = LEESWEERGAVE.split(',').map((s) => `${s} [role="heading"][id$="_SUBJECT"]`).join(',');
    return [...document.querySelectorAll(sels)].filter((n, i, a) => a.indexOf(n) === i && n.parentElement);
  }

  /* Balk naast het onderwerp; maakt hem als hij er nog niet is. */
  function kopbalk(onderwerp) {
    let balk = onderwerp.parentElement.querySelector(':scope > .owt-kopbalk');
    if (!balk) {
      balk = el('div', { class: 'owt-kopbalk', role: 'group', 'aria-label': 'Outlook RV' });
      onderwerp.after(balk);
    }
    return balk;
  }

  /* De Doorsturen-knop van de open mail: bij voorkeur bovenaan in "Berichtacties", niet het menu-item onderaan. */
  /* Gemeten 2026-12-16: in "Berichtacties" is Doorsturen een div[role=menuitem] (geen button); in "Snelle acties"
   * onderaan een button[role=menuitem]. Voorkeur: Berichtacties, dan iets anders boven, dan Snelle acties. */
  function doorsturenKnop() {
    const kandidaten = [...document.querySelectorAll(`${aria('button', L.doorsturen)},${aria('[role="menuitem"]', L.doorsturen)}`)]
      .filter((b) => zichtbaar(b) && !b.closest('[role="menu"]') && b.closest(LEESWEERGAVE));
    const snel = aria('[role="toolbar"]', L.snelleActies);
    const acties = aria('[role="toolbar"]', L.berichtacties);
    const inActies = kandidaten.filter((b) => b.closest(acties));
    const boven = kandidaten.filter((b) => !b.closest(snel));
    return (inActies.length ? inActies : boven.length ? boven : kandidaten)[0] || null;
  }

  /* Mail-ID en deeplink uit de adresbalk; alleen het ID, geen mailinhoud. */
  function mailId() {
    const m = location.pathname.match(/\/id\/([^/?#]+)/);
    return m ? m[1] : null;
  }
  function deeplink() {
    const id = mailId();
    return id ? `${location.origin}/mail/deeplink/read/${encodeURIComponent(decodeURIComponent(id))}` : null;
  }

  /* Categorieën die nu op de open mail staan. De pillen van de extensie zijn meteen bij; categorieën die daar nog
   * niet in zitten (bijv. pas in Outlook aangemaakt) komen uit de native pillen. */
  function categorieen() {
    const onderwerp = onderwerpen()[0];
    const kop = onderwerp?.parentElement;
    if (!kop) return [];
    const balk = kop.querySelector(':scope > .owt-kopbalk');
    const pillen = balk ? [...balk.querySelectorAll('.owt-pil')] : [];
    const bekend = new Set(pillen.map((b) => (b.dataset.naam || '').trim().toLowerCase()).filter(Boolean));
    const uit = [];
    for (const b of pillen) {
      const naam = (b.dataset.naam || '').trim();
      if (naam && b.getAttribute('aria-pressed') === 'true') uit.push(naam);
    }
    for (const tag of kop.querySelectorAll('[id^="fui-InteractionTag-"]')) {
      const naam = (tag.querySelector('button span')?.textContent || '').trim();
      if (naam && !bekend.has(naam.toLowerCase())) uit.push(naam);
    }
    return [...new Set(uit)];
  }

  function verzendKnop() {
    return eerste(document, aria('button', L.verzenden));
  }
  /* Native knop voor een nieuwe mail (lint). Eén plek, zodat Nieuw en Templates dezelfde knop zoeken. */
  function nieuwKnop() {
    return eerste(document, aria('button', L.nieuw));
  }
  /* E-mailadressen van de ontvanger-pillen in een Aan-veld. Gemeten 2026-12-16: na Enter staat de ontvanger in het
   * veld als span[aria-label="<weergavenaam> <adres>"] (of alleen het adres). Kleine letters. */
  function ontvangers(veld) {
    const adressen = [];
    for (const n of veld?.querySelectorAll('[aria-label*="@"]') || []) {
      for (const a of n.getAttribute('aria-label').match(/[^\s<>"';,]+@[^\s<>"';,]+/g) || []) adressen.push(a.toLowerCase());
    }
    return [...new Set(adressen)];
  }
  function archiefKnop() {
    const b = eerste(document, aria('button', L.archiveren));
    return b && !b.disabled ? b : null;
  }

  /* De slanke RV-balk onder de eigen lint-tab. Staat in de native tabpanel; maakt hem als hij er nog niet is. */
  function rvbalk() {
    let balk = document.getElementById('owt-rv-balk');
    if (balk?.isConnected) return balk;
    // Zonder lint-tabs (zoals in een mail in een nieuw venster) geen RV-balk: er is dan ook geen RV-tab.
    if (!document.getElementById('tablist')) return null;
    const buiten = document.getElementById('outerRibbonContainer');
    const paneel = buiten?.closest('[role="tabpanel"]') || eerste(document, '#BottomBar [role="tabpanel"]') || eerste(document, '[role="tabpanel"]');
    if (!paneel) return null;
    if (!balk) balk = el('div', { id: 'owt-rv-balk', class: 'owt-bar', role: 'toolbar', 'aria-label': 'Outlook RV' });
    paneel.insertBefore(balk, paneel.firstChild);
    return balk;
  }

  /* Lijnicoontjes voor de RV-balk: 20 px zoals Outlooks eigen lintknoppen, kleur via currentColor. */
  const ICOON = {
    nieuw: ['M9 3.5H5A1.5 1.5 0 0 0 3.5 5v10A1.5 1.5 0 0 0 5 16.5h10a1.5 1.5 0 0 0 1.5-1.5v-4', 'M14.6 3.1l2.3 2.3-6.9 6.9-3 .7.7-3z'],
    focus: ['M3.5 4.5h13v11h-13z', 'M8 4.5v11', 'M13.5 8l-2 2 2 2'],
    instellingen: ['M8.93 2.48 A7.6 7.6 0 0 1 11.07 2.48 L10.79 4.46 A5.6 5.6 0 0 1 13.36 5.52 L14.56 3.92 A7.6 7.6 0 0 1 16.08 5.44 L14.48 6.64 A5.6 5.6 0 0 1 15.54 9.21 L17.52 8.93 A7.6 7.6 0 0 1 17.52 11.07 L15.54 10.79 A5.6 5.6 0 0 1 14.48 13.36 L16.08 14.56 A7.6 7.6 0 0 1 14.56 16.08 L13.36 14.48 A5.6 5.6 0 0 1 10.79 15.54 L11.07 17.52 A7.6 7.6 0 0 1 8.93 17.52 L9.21 15.54 A5.6 5.6 0 0 1 6.64 14.48 L5.44 16.08 A7.6 7.6 0 0 1 3.92 14.56 L5.52 13.36 A5.6 5.6 0 0 1 4.46 10.79 L2.48 11.07 A7.6 7.6 0 0 1 2.48 8.93 L4.46 9.21 A5.6 5.6 0 0 1 5.52 6.64 L3.92 5.44 A7.6 7.6 0 0 1 5.44 3.92 L6.64 5.52 A5.6 5.6 0 0 1 9.21 4.46 L8.93 2.48 Z',
      'M10 7.4a2.6 2.6 0 1 1 0 5.2 2.6 2.6 0 1 1 0-5.2z'],
    template: ['M5 2.5h6.9L15.5 6.1v11.4H5z', 'M11.9 2.5v3.6h3.6', 'M7.8 10h4.9', 'M7.8 13h4.9', 'M7.8 7h1.8'],
  };
  function icoon(naam) {
    const ns = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(ns, 'svg');
    for (const [k, v] of Object.entries({ viewBox: '0 0 20 20', width: '20', height: '20', fill: 'none', stroke: 'currentColor',
      'stroke-width': '1.3', 'stroke-linecap': 'round', 'stroke-linejoin': 'round', 'aria-hidden': 'true', class: 'owt-icoon' })) svg.setAttribute(k, v);
    for (const d of ICOON[naam] || []) {
      const p = document.createElementNS(ns, 'path');
      p.setAttribute('d', d);
      svg.append(p);
    }
    return svg;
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

  /* Vraag aan brug.js (draait in de pagina zelf; eigen event op document met JSON-tekst): stuurt hetzelfde verzoek als Outlook naar Outlooks eigen server.
   * Geeft { ok, fout }. Geen antwoord binnen max ms = { ok: false }, zodat de module kan terugvallen op klikken. */
  let apiNr = 0;
  function api(soort, gegevens = {}, max = 8000) {
    const id = `owt-${Date.now()}-${++apiNr}`;
    return new Promise((klaar) => {
      const timer = setTimeout(() => { document.removeEventListener('owt-api-antwoord', luister); klaar({ ok: false, fout: 'geen antwoord' }); }, max);
      function luister(e) {
        let a = null;
        try { a = JSON.parse(e.detail); } catch { return; }
        if (a?.id !== id) return;
        clearTimeout(timer);
        document.removeEventListener('owt-api-antwoord', luister);
        klaar({ ok: !!a.ok, fout: a.fout || '', data: a.data ?? null });
      }
      document.addEventListener('owt-api-antwoord', luister);
      // Geen window.postMessage: Outlook leest elk message-bericht met JSON.parse (zie brug.js).
      document.dispatchEvent(new CustomEvent('owt-api', { detail: JSON.stringify({ id, soort, ...gegevens }) }));
    });
  }

  const weg = (id) => document.querySelectorAll(`.owt-sec-${id}`).forEach((n) => n.remove());

  globalThis.Hulp = { L, LEESWEERGAVE, alsApp, favorietLabels, aria, zichtbaar, eerste, slaap, wachtOp, el, melding, toets, zetWaarde, knop, labelLijst, onderwerpen, kopbalk, doorsturenKnop, mailId, deeplink, categorieen, verzendKnop, archiefKnop, nieuwKnop, ontvangers, rvbalk, sectie, weg, icoon, api,
    log, fout, zelftest, versie };
})();
