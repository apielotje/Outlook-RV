/*
 * Outlook Web Tools – centrale configuratie.
 *
 * DEFAULT_CONFIG bevat de standaardwaarden. Alles wat je op de opties-pagina
 * opslaat komt in chrome.storage.local en overschrijft per sectie de default.
 *
 * Privacy: hier staan uitsluitend je eigen instellingen (borden, templates,
 * labelnamen). Er worden nooit afzenders, onderwerpen of berichtinhoud opgeslagen.
 */
(function (global) {
  'use strict';

  const DEFAULT_CONFIG = {
    // ---- 2. To-Do Router ------------------------------------------------
    // Adrespatroon: todo+{bord_id}-{lijst_id}@{domein}
    todo: {
      prefix: 'todo',
      domain: 'rubenkoops.nl',
      boards: [
        {
          id: 18,
          name: 'Voorbeeldbord',
          lists: [
            { id: 62, name: 'Backlog' },
            { id: 63, name: 'To-do' }
          ]
        }
      ]
    },

    // ---- 3. Templates ---------------------------------------------------
    // Variabelen: {naam}, {voornaam}, {achternaam}, {email}, {datum}
    templates: [
      {
        name: 'Bedankt, kom erop terug',
        body: 'Beste {voornaam},\n\nBedankt voor je bericht. Ik kom er zo snel mogelijk bij je op terug.\n\nMet vriendelijke groet,\nRuben'
      },
      {
        name: 'Afspraak bevestigen',
        body: 'Hoi {voornaam},\n\nHierbij bevestig ik onze afspraak. Tot dan!\n\nGroet,\nRuben'
      }
    ],

    // ---- 4. Snel labelen & filteren (native Outlook-categorieën) ------------
    // "name" moet exact overeenkomen met de categorienaam in Outlook.
    labels: [
      { name: 'SOB', color: '#2b7cd3' },
      { name: 'LD', color: '#c2410c' },
      { name: 'LesterBos', color: '#15803d' }
    ],

    // ---- 1. Interface opschonen ------------------------------------------
    // Extra CSS-selectors die verborgen worden (bovenop clean-ui.css).
    // Gebruik stabiele attributen: aria-label, role, data-app-section, id.
    hiddenSelectors: [
      // '[aria-label="Premium"]',
      // '[data-app-section="CopilotButton"]'
    ],

    // Selectors die de focus-toggle (Alt+Shift+F of de knop) in/uitklapt.
    focusSelectors: [
      '[data-app-section="NavigationPane"]',
      '#LeftRail'
    ],

    // Modules aan/uit
    features: {
      todoRouter: true,
      templates: true,
      labelButtons: true,
      filterBar: true,
      focusToggle: true
    }
  };

  const STORAGE_KEY = 'owtConfig';

  function hasChromeStorage() {
    return typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local;
  }

  /** Laadt de config: defaults, per sectie overschreven door opgeslagen waarden. */
  async function loadConfig() {
    if (!hasChromeStorage()) return structuredClone(DEFAULT_CONFIG);
    const stored = (await chrome.storage.local.get(STORAGE_KEY))[STORAGE_KEY] || {};
    return mergeConfig(stored);
  }

  function mergeConfig(stored) {
    const cfg = structuredClone(DEFAULT_CONFIG);
    for (const key of Object.keys(stored || {})) {
      if (!(key in cfg)) continue;
      const val = stored[key];
      if (cfg[key] && typeof cfg[key] === 'object' && !Array.isArray(cfg[key]) && val && typeof val === 'object' && !Array.isArray(val)) {
        cfg[key] = { ...cfg[key], ...val };
      } else {
        cfg[key] = val;
      }
    }
    return cfg;
  }

  async function saveConfig(partial) {
    const current = (await chrome.storage.local.get(STORAGE_KEY))[STORAGE_KEY] || {};
    await chrome.storage.local.set({ [STORAGE_KEY]: { ...current, ...partial } });
  }

  async function resetConfig() {
    await chrome.storage.local.remove(STORAGE_KEY);
  }

  function onConfigChange(cb) {
    if (!hasChromeStorage()) return;
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area === 'local' && changes[STORAGE_KEY]) loadConfig().then(cb);
    });
  }

  /** todo+18-62@rubenkoops.nl */
  function todoAddress(todo, boardId, listId) {
    return `${todo.prefix}+${boardId}-${listId}@${todo.domain}`;
  }

  global.OWT_CONFIG = {
    DEFAULT_CONFIG,
    STORAGE_KEY,
    loadConfig,
    saveConfig,
    resetConfig,
    onConfigChange,
    todoAddress
  };
})(typeof window !== 'undefined' ? window : globalThis);
