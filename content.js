/*
 * Outlook Web Tools – content.js
 *
 * Injecteert eigen knoppen in de React-SPA van Outlook Web via een MutationObserver.
 * Principes:
 *  - Native first: we klikken op bestaande Outlook-knoppen (Doorsturen, Categoriseren,
 *    zoekbalk) in plaats van zelf mail te versturen of data op te slaan.
 *  - Stabiele selectors: aria-label, role, data-app-section. Geen gegenereerde classes.
 *  - Elk geïnjecteerd element heeft een owt-prefix en wordt eerst op duplicaten gecontroleerd.
 *  - Privacy: namen/adressen uit de mailheader worden alleen in het geheugen gebruikt
 *    om een template in te vullen. Er wordt niets opgeslagen of verstuurd.
 */
(function () {
  'use strict';

  if (window.__owtLoaded) return;
  window.__owtLoaded = true;

  const { loadConfig, onConfigChange, todoAddress } = window.OWT_CONFIG;
  let config = null;

  // ------------------------------------------------------------------
  // Stabiele labels (NL + EN). Uitbreiden als je Outlook in een andere taal draait.
  // ------------------------------------------------------------------
  const L = {
    forward: ['Forward', 'Doorsturen'],
    categorize: ['Categorize', 'Categoriseren'],
    to: ['To', 'Aan'],
    body: ['Message body', 'Berichttekst', 'Hoofdtekst van bericht'],
    search: ['Search', 'Zoeken'],
    exitSearch: ['Exit search', 'Zoeken afsluiten', 'Clear search', 'Zoekopdracht wissen']
  };

  // ------------------------------------------------------------------
  // Hulpfuncties
  // ------------------------------------------------------------------
  const cssEsc = (s) => (window.CSS && CSS.escape ? CSS.escape(s) : s.replace(/"/g, '\\"'));

  /** Selector voor exacte aria-labels, bijv. ariaSel('button', L.forward). */
  function ariaSel(tag, labels) {
    return labels.map((l) => `${tag}[aria-label="${cssEsc(l)}"]`).join(',');
  }

  function isVisible(el) {
    return !!el && el.isConnected && el.getClientRects().length > 0;
  }

  function firstVisible(root, selector) {
    return [...(root || document).querySelectorAll(selector)].find(isVisible) || null;
  }

  /** Wacht tot fn() iets truthy teruggeeft (of timeout). */
  function waitFor(fn, timeout = 5000, interval = 100) {
    return new Promise((resolve) => {
      const start = Date.now();
      (function tick() {
        let res = null;
        try { res = fn(); } catch (_) { /* negeren */ }
        if (res) return resolve(res);
        if (Date.now() - start > timeout) return resolve(null);
        setTimeout(tick, interval);
      })();
    });
  }

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  function el(tag, attrs = {}, children = []) {
    const node = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (k === 'class') node.className = v;
      else if (k === 'text') node.textContent = v;
      else if (k.startsWith('on') && typeof v === 'function') node.addEventListener(k.slice(2), v);
      else if (v !== undefined && v !== null) node.setAttribute(k, v);
    }
    for (const c of [].concat(children)) if (c) node.append(c);
    return node;
  }

  function toast(msg, ms = 3000) {
    let t = document.getElementById('owt-toast');
    if (!t) {
      t = el('div', { id: 'owt-toast', role: 'status', 'aria-live': 'polite' });
      document.body.append(t);
    }
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(t._timer);
    t._timer = setTimeout(() => { t.hidden = true; }, ms);
  }

  function pressKey(target, key) {
    const codes = { Enter: 13, Escape: 27 };
    for (const type of ['keydown', 'keypress', 'keyup']) {
      target.dispatchEvent(new KeyboardEvent(type, {
        key, code: key, keyCode: codes[key], which: codes[key], bubbles: true, cancelable: true
      }));
    }
  }

  /** Zet de waarde van een React-gecontroleerd <input>. */
  function setReactInputValue(input, value) {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    setter.call(input, value);
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
  }

  /** Typ tekst in een contenteditable (React/Outlook pikt execCommand op). */
  function insertIntoEditable(editable, text) {
    editable.focus();
    document.execCommand('insertText', false, text);
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  // ------------------------------------------------------------------
  // Deeplink (alleen het anonieme mail-ID, uit de URL)
  // ------------------------------------------------------------------
  function currentItemId() {
    const m = location.pathname.match(/\/id\/([^/?#]+)/);
    return m ? decodeURIComponent(m[1]) : null;
  }

  function deeplink(itemId = currentItemId()) {
    if (!itemId) return null;
    return `${location.origin}/mail/deeplink/read/${encodeURIComponent(itemId)}`;
  }

  // ------------------------------------------------------------------
  // 1. Interface opschonen: dynamische verberg-lijst + focus-toggle
  // ------------------------------------------------------------------
  function applyDynamicStyles() {
    let style = document.getElementById('owt-dynamic-style');
    if (!style) {
      style = el('style', { id: 'owt-dynamic-style' });
      document.head.append(style);
    }
    const hidden = (config.hiddenSelectors || []).filter(Boolean);
    const focus = (config.focusSelectors || []).filter(Boolean);
    style.textContent =
      (hidden.length ? `${hidden.join(',\n')} { display: none !important; }\n` : '') +
      (focus.length ? `${focus.map((s) => `body.owt-focus ${s}`).join(',\n')} { display: none !important; }\n` : '');
  }

  function toggleFocus(force) {
    const on = document.body.classList.toggle('owt-focus', force);
    document.querySelectorAll('.owt-focus-btn').forEach((b) => b.setAttribute('aria-pressed', String(on)));
    try { sessionStorage.setItem('owt-focus', on ? '1' : '0'); } catch (_) { /* negeren */ }
    return on;
  }

  // ------------------------------------------------------------------
  // 2. To-Do Router
  // ------------------------------------------------------------------
  async function forwardTo(forwardButton, address) {
    forwardButton.click();
    // Wacht op het (nieuwe, lege) Aan-veld van het doorstuurvenster.
    const toField = await waitFor(() => {
      const fields = [...document.querySelectorAll(ariaSel('[contenteditable="true"]', L.to) + ',' + ariaSel('input', L.to))]
        .filter(isVisible);
      return fields.find((f) => !(f.value || f.textContent || '').trim()) || fields[0];
    }, 6000);

    if (!toField) {
      toast('Doorstuurvenster niet gevonden. Adres staat op het klembord.');
      navigator.clipboard?.writeText(address);
      return;
    }

    if (toField.tagName === 'INPUT') {
      toField.focus();
      setReactInputValue(toField, address);
    } else {
      insertIntoEditable(toField, address);
    }
    await sleep(150);
    // Laat Outlook de ontvanger resolven (puntkomma = scheiding, werkt in beide talen).
    if (toField.tagName === 'INPUT') setReactInputValue(toField, address + ';');
    else document.execCommand('insertText', false, ';');

    toast(`Doorsturen naar ${address} – controleer en verstuur.`);
  }

  function buildTodoDropdown(forwardButton) {
    const menu = el('div', { class: 'owt-menu', role: 'menu', hidden: '' });
    const btn = el('button', {
      class: 'owt-btn owt-todo-btn',
      type: 'button',
      'aria-haspopup': 'menu',
      'aria-expanded': 'false',
      title: 'Doorsturen naar een To-Do lijst',
      text: '✓ To-Do ▾'
    });

    const close = () => { menu.hidden = true; btn.setAttribute('aria-expanded', 'false'); };

    for (const board of config.todo.boards || []) {
      menu.append(el('div', { class: 'owt-menu-group', text: board.name }));
      for (const list of board.lists || []) {
        const address = todoAddress(config.todo, board.id, list.id);
        menu.append(el('button', {
          class: 'owt-menu-item',
          type: 'button',
          role: 'menuitem',
          title: address,
          text: list.name,
          onclick: (e) => {
            e.stopPropagation();
            close();
            forwardTo(forwardButton, address);
          }
        }));
      }
    }

    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      const open = menu.hidden;
      document.querySelectorAll('.owt-menu').forEach((m) => { m.hidden = true; });
      menu.hidden = !open;
      btn.setAttribute('aria-expanded', String(open));
    });
    menu.addEventListener('keydown', (e) => { if (e.key === 'Escape') { close(); btn.focus(); } });

    return el('div', { class: 'owt-dropdown' }, [btn, menu]);
  }

  // ------------------------------------------------------------------
  // 4a. Snel labelen via de native Categoriseren-functie
  // ------------------------------------------------------------------
  async function applyCategory(name) {
    const catBtn = firstVisible(document, ariaSel('button', L.categorize));
    if (!catBtn) {
      toast('Knop "Categoriseren" niet zichtbaar. Zet hem in het lint (Start-tab).');
      return;
    }
    catBtn.click();

    const findItem = () => {
      const items = [...document.querySelectorAll('[role="menuitemcheckbox"], [role="menuitem"]')].filter(isVisible);
      return items.find((i) => (i.getAttribute('title') || i.textContent || '').trim() === name) ||
             items.find((i) => (i.textContent || '').trim().toLowerCase() === name.toLowerCase());
    };

    let item = await waitFor(findItem, 2500);

    // Niet in de korte lijst? Gebruik het zoekveld in het categoriemenu (indien aanwezig).
    if (!item) {
      const menuSearch = firstVisible(document, '[role="menu"] input, [role="dialog"] input[type="text"]');
      if (menuSearch) {
        menuSearch.focus();
        setReactInputValue(menuSearch, name);
        item = await waitFor(findItem, 2000);
      }
    }

    if (!item) {
      pressKey(document.activeElement || document.body, 'Escape');
      toast(`Categorie "${name}" niet gevonden. Maak hem aan in Outlook (exact dezelfde naam).`);
      return;
    }

    const wasChecked = item.getAttribute('aria-checked') === 'true';
    item.click();
    await sleep(100);
    // Sommige menu's blijven open na een checkbox-klik.
    if (isVisible(item)) pressKey(document.activeElement || document.body, 'Escape');
    toast(wasChecked ? `Categorie "${name}" verwijderd` : `Categorie "${name}" toegewezen`);
  }

  function buildLabelButtons() {
    return (config.labels || []).map((label) => el('button', {
      class: 'owt-btn owt-label-btn',
      type: 'button',
      title: `Categorie "${label.name}" toewijzen/verwijderen`,
      onclick: (e) => { e.stopPropagation(); applyCategory(label.name); }
    }, [el('span', { class: 'owt-dot', style: `background:${label.color || '#888'}` }), label.name]));
  }

  // ------------------------------------------------------------------
  // Actiebalk in de leesweergave (To-Do + labels + deeplink)
  // ------------------------------------------------------------------
  // Leesweergave-containers; zo slaan we de Doorsturen-knop in het lint over.
  const READING_PANE = [
    '[data-app-section="ConversationContainer"]',
    '[data-app-section="ReadingPane"]',
    '[aria-label="Reading Pane"]',
    '[aria-label="Leesvenster"]',
    '[role="main"]'
  ].join(',');

  function injectMessageBars() {
    if (!config.features.todoRouter && !config.features.labelButtons) return;

    // Doorsturen-knoppen in de leesweergave (niet het lint bovenin).
    const forwardButtons = [...document.querySelectorAll(ariaSel('button', L.forward))]
      .filter((b) => isVisible(b) && !b.closest('[role="menu"]') && b.closest(READING_PANE));

    for (const fwd of forwardButtons) {
      const anchor = fwd.closest('[role="toolbar"]') || fwd.parentElement;
      if (!anchor || !anchor.parentElement) continue;
      // Duplicaatcontrole: staat er al een owt-balk direct na dit anker?
      if (anchor.nextElementSibling && anchor.nextElementSibling.classList.contains('owt-msgbar')) continue;
      if (anchor.querySelector('.owt-msgbar')) continue;

      const bar = el('div', { class: 'owt-bar owt-msgbar', role: 'group', 'aria-label': 'Outlook Web Tools' });
      if (config.features.todoRouter) bar.append(buildTodoDropdown(fwd));
      if (config.features.labelButtons) bar.append(...buildLabelButtons());
      bar.append(el('button', {
        class: 'owt-btn',
        type: 'button',
        title: 'Kopieer deeplink naar deze mail',
        text: '🔗',
        onclick: (e) => {
          e.stopPropagation();
          const link = deeplink();
          if (!link) return toast('Geen mail-ID in de URL gevonden.');
          navigator.clipboard.writeText(link).then(() => toast('Deeplink gekopieerd'));
        }
      }));
      anchor.after(bar);
    }
  }

  // ------------------------------------------------------------------
  // 4b. Filterbalk: native zoekfunctie met category:"…"
  // ------------------------------------------------------------------
  async function runSearch(query) {
    const input = firstVisible(document, ariaSel('input', L.search) + ', #topSearchInput, input[role="combobox"][type="search"]');
    if (!input) {
      toast('Zoekbalk niet gevonden.');
      return;
    }
    input.focus();
    input.click();
    await sleep(50);
    setReactInputValue(input, query);
    await sleep(50);
    pressKey(input, 'Enter');
  }

  async function clearSearch() {
    const exit = firstVisible(document, ariaSel('button', L.exitSearch));
    if (exit) { exit.click(); return; }
    const input = firstVisible(document, ariaSel('input', L.search) + ', #topSearchInput');
    if (input) {
      input.focus();
      setReactInputValue(input, '');
      pressKey(input, 'Escape');
    }
  }

  function injectFilterBar() {
    if (!config.features.filterBar && !config.features.focusToggle) return;
    if (document.getElementById('owt-filterbar')) return;

    const list = firstVisible(document, '[data-app-section="MessageList"]');
    if (!list || !list.parentElement) return;

    const bar = el('div', { id: 'owt-filterbar', role: 'toolbar', 'aria-label': 'Snelfilters' });

    if (config.features.filterBar) {
      for (const label of config.labels || []) {
        bar.append(el('button', {
          class: 'owt-btn',
          type: 'button',
          title: `Toon alleen mails met categorie "${label.name}"`,
          onclick: () => runSearch(`category:"${label.name}"`)
        }, [el('span', { class: 'owt-dot', style: `background:${label.color || '#888'}` }), label.name]));
      }
      bar.append(el('button', { class: 'owt-btn', type: 'button', title: 'Filter wissen', text: '✕', onclick: clearSearch }));
    }

    if (config.features.focusToggle) {
      bar.append(el('button', {
        class: 'owt-btn owt-focus-btn',
        type: 'button',
        title: 'Focus-modus: navigatie in/uitklappen (Alt+Shift+F)',
        'aria-pressed': String(document.body.classList.contains('owt-focus')),
        text: '◧ Focus',
        onclick: () => toggleFocus()
      }));
    }

    list.parentElement.insertBefore(bar, list);
  }

  // ------------------------------------------------------------------
  // 3. Slimme templates in het opstelvenster
  // ------------------------------------------------------------------
  function parseRecipient(raw) {
    let text = (raw || '').replace(/[;,]+$/, '').trim();
    let email = '';
    const m = text.match(/<?([^\s<>]+@[^\s<>]+)>?/);
    if (m) {
      email = m[1];
      text = text.replace(m[0], '').replace(/["']/g, '').trim();
    }
    if (!text && email) {
      // jan.de.vries@x.nl -> Jan De Vries
      text = email.split('@')[0].split('+')[0].split(/[._-]+/).map((p) => p.charAt(0).toUpperCase() + p.slice(1)).join(' ');
    }
    // "Vries, Jan de" -> "Jan de Vries"
    if (/,/.test(text)) {
      const [last, first] = text.split(',').map((s) => s.trim());
      if (first) text = `${first} ${last}`;
    }
    const parts = text.split(/\s+/).filter(Boolean);
    return {
      naam: text,
      voornaam: parts[0] || '',
      achternaam: parts.slice(1).join(' '),
      email
    };
  }

  function readFirstRecipient(composeRoot) {
    const well = firstVisible(composeRoot, L.to.map((l) => `[aria-label="${cssEsc(l)}"]`).join(','));
    if (!well) return parseRecipient('');
    // Ontvanger-"pillen" hebben meestal een title of aria-label met naam/adres.
    const container = well.closest('[role="group"]') || well.parentElement || well;
    const chip = [...container.querySelectorAll('[role="button"], [role="listitem"], span[title]')]
      .map((n) => n.getAttribute('title') || n.textContent || '')
      .map((s) => s.trim())
      .find((s) => s && !L.to.includes(s) && !/^(cc|bcc)$/i.test(s));
    return parseRecipient(chip || (well.value || well.textContent || '').split(';')[0]);
  }

  function fillTemplate(body, vars) {
    return body.replace(/\{(\w+)\}/g, (all, key) => (key in vars ? vars[key] : all));
  }

  function insertTemplate(editor, template) {
    const composeRoot = editor.closest('[role="main"], [role="dialog"], form') || document;
    const recipient = readFirstRecipient(composeRoot);
    const vars = {
      ...recipient,
      datum: new Date().toLocaleDateString('nl-NL', { day: 'numeric', month: 'long', year: 'numeric' })
    };
    const text = fillTemplate(template.body, vars);
    const html = text.split('\n').map((line) => (line ? escapeHtml(line) : '')).join('<br>');

    editor.focus();
    // Cursor naar het begin, zodat bij antwoorden het citaat eronder blijft staan.
    const sel = window.getSelection();
    const range = document.createRange();
    range.setStart(editor, 0);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    document.execCommand('insertHTML', false, html + '<br>');

    if (/\{\w+\}/.test(text)) toast('Let op: niet alle variabelen konden worden ingevuld.');
  }

  function injectTemplateSelectors() {
    if (!config.features.templates || !(config.templates || []).length) return;

    const editors = [...document.querySelectorAll(ariaSel('div[contenteditable="true"]', L.body))].filter(isVisible);
    for (const editor of editors) {
      const host = editor.parentElement;
      if (!host || host.querySelector(':scope > .owt-template-bar')) continue;

      const select = el('select', { class: 'owt-template-select', 'aria-label': 'Template invoegen' }, [
        el('option', { value: '', text: '📝 Template…' }),
        ...config.templates.map((t, i) => el('option', { value: String(i), text: t.name }))
      ]);
      select.addEventListener('change', () => {
        const t = config.templates[Number(select.value)];
        select.value = '';
        if (t) insertTemplate(editor, t);
      });
      // Voorkom dat Outlook de klik als "focus op body" opvat.
      select.addEventListener('mousedown', (e) => e.stopPropagation());

      host.insertBefore(el('div', { class: 'owt-bar owt-template-bar' }, [select]), editor);
    }
  }

  // ------------------------------------------------------------------
  // Observer + init
  // ------------------------------------------------------------------
  let scheduled = false;
  function scan() {
    scheduled = false;
    if (!config) return;
    try { injectMessageBars(); } catch (e) { console.warn('[OWT] msgbar', e); }
    try { injectFilterBar(); } catch (e) { console.warn('[OWT] filterbar', e); }
    try { injectTemplateSelectors(); } catch (e) { console.warn('[OWT] templates', e); }
  }

  function scheduleScan() {
    if (scheduled) return;
    scheduled = true;
    setTimeout(scan, 150); // debounce: React muteert in bursts
  }

  function rebuild() {
    document.querySelectorAll('.owt-msgbar, #owt-filterbar, .owt-template-bar').forEach((n) => n.remove());
    applyDynamicStyles();
    scan();
  }

  async function init() {
    config = await loadConfig();
    applyDynamicStyles();

    try { if (sessionStorage.getItem('owt-focus') === '1') toggleFocus(true); } catch (_) { /* negeren */ }

    document.addEventListener('keydown', (e) => {
      if (config.features.focusToggle && e.altKey && e.shiftKey && (e.key === 'F' || e.key === 'f')) {
        e.preventDefault();
        toast(toggleFocus() ? 'Focus-modus aan' : 'Focus-modus uit', 1200);
      }
    });

    // Eén globale listener sluit alle open owt-menu's bij een klik elders.
    document.addEventListener('click', () => {
      document.querySelectorAll('.owt-menu').forEach((m) => { m.hidden = true; });
      document.querySelectorAll('.owt-todo-btn').forEach((b) => b.setAttribute('aria-expanded', 'false'));
    });

    new MutationObserver(scheduleScan).observe(document.body, { childList: true, subtree: true });
    onConfigChange((next) => { config = next; rebuild(); });
    scan();
  }

  // Voor debuggen in de console: window.OWT.deeplink() etc.
  window.OWT = { deeplink, currentItemId, applyCategory, runSearch, toggleFocus, rescan: rebuild };

  init();
})();
