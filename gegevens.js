/* Zijpaneel, sectie Gegevens: borden, templates, labels en selectors als JSON bewerken.
 * Opslaan in chrome.storage.local `gegevens`; kern.js in de Outlook-tabbladen pakt het direct op. */
(() => {
  const $ = (id) => document.getElementById(id);
  const vakken = [...document.querySelectorAll('#gegevens details[data-sleutel]')];

  function melding(t, fout = false) { $('gg-melding').textContent = t; $('gg-melding').classList.toggle('fout', fout); }

  function voorbeeld(todo) {
    const r = [];
    for (const b of todo?.borden || []) for (const l of b.lijsten || []) r.push(`${b.naam} › ${l.naam}: ${todoAdres(todo, b.id, l.id)}`);
    $('todo-voorbeeld').textContent = r.join('\n');
  }

  async function vul() {
    const { gegevens } = await chrome.storage.local.get('gegevens');
    const g = { ...structuredClone(globalThis.GEGEVENS), ...(gegevens || {}) };
    for (const d of vakken) d.querySelector('textarea').value = JSON.stringify(g[d.dataset.sleutel], null, 2);
    voorbeeld(g.todo);
  }

  function lees() {
    const uit = {};
    for (const d of vakken) {
      const ta = d.querySelector('textarea');
      try { uit[d.dataset.sleutel] = JSON.parse(ta.value); ta.classList.remove('fout'); }
      catch (e) { ta.classList.add('fout'); d.open = true; throw new Error(`${d.querySelector('summary').textContent}: ${e.message}`); }
    }
    const t = uit.todo;
    if (!t?.prefix || !t?.domein || !Array.isArray(t.borden)) throw new Error('To-Do borden: prefix, domein en borden zijn nodig.');
    if (!Array.isArray(uit.templates) || uit.templates.some((x) => !x.naam || typeof x.tekst !== 'string')) throw new Error('Templates: elk item heeft naam en tekst.');
    if (!Array.isArray(uit.labels) || uit.labels.some((x) => !x.naam)) throw new Error('Labels: elk item heeft een naam.');
    for (const k of ['verbergen', 'focusSelectors']) if (!Array.isArray(uit[k])) throw new Error(`${k}: een lijst met selectors.`);
    return uit;
  }

  vakken.find((d) => d.dataset.sleutel === 'todo').querySelector('textarea')
    .addEventListener('input', (e) => { try { voorbeeld(JSON.parse(e.target.value)); } catch { /* tijdens typen */ } });

  $('gg-bewaar').addEventListener('click', async () => {
    try {
      const nieuw = lees();
      const { gegevens } = await chrome.storage.local.get('gegevens');
      await chrome.storage.local.set({ gegevens: { ...(gegevens || {}), ...nieuw } });   // ingelezen Outlook-categorieën blijven staan
      melding('Opgeslagen.');
    }
    catch (e) { melding(e.message, true); }
  });
  $('gg-standaard').addEventListener('click', async () => {
    if (!confirm('Alle gegevens (borden, templates, labels, selectors) terugzetten naar de standaard?')) return;
    await chrome.storage.local.remove('gegevens');
    await vul();
    melding('Standaard hersteld.');
  });

  vul();
})();
