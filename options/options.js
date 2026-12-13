(async function () {
  'use strict';
  const { loadConfig, saveConfig, resetConfig, todoAddress } = window.OWT_CONFIG;
  const sections = [...document.querySelectorAll('section[data-key]')];
  const status = document.getElementById('status');

  function setStatus(msg, isError = false) {
    status.textContent = msg;
    status.className = isError ? 'error' : '';
  }

  function renderTodoPreview(todo) {
    const lines = [];
    for (const b of (todo && todo.boards) || []) {
      for (const l of b.lists || []) lines.push(`${b.name} › ${l.name}  →  ${todoAddress(todo, b.id, l.id)}`);
    }
    document.getElementById('todo-preview').textContent = lines.join('\n');
  }

  async function fill() {
    const cfg = await loadConfig();
    for (const s of sections) s.querySelector('textarea').value = JSON.stringify(cfg[s.dataset.key], null, 2);
    renderTodoPreview(cfg.todo);
  }

  function collect() {
    const out = {};
    let ok = true;
    for (const s of sections) {
      const ta = s.querySelector('textarea');
      try {
        out[s.dataset.key] = JSON.parse(ta.value);
        ta.classList.remove('invalid');
      } catch (e) {
        ta.classList.add('invalid');
        ok = false;
        setStatus(`Ongeldige JSON in "${s.querySelector('h2').textContent}": ${e.message}`, true);
      }
    }
    if (!ok) return null;
    // Minimale validatie
    const t = out.todo;
    if (!t || !t.prefix || !t.domain || !Array.isArray(t.boards)) { setStatus('To-Do: prefix, domain en boards zijn verplicht.', true); return null; }
    if (!Array.isArray(out.templates) || out.templates.some((x) => !x.name || typeof x.body !== 'string')) { setStatus('Templates: elk item heeft name en body nodig.', true); return null; }
    if (!Array.isArray(out.labels) || out.labels.some((x) => !x.name)) { setStatus('Labels: elk item heeft een name nodig.', true); return null; }
    return out;
  }

  document.querySelector('section[data-key="todo"] textarea').addEventListener('input', (e) => {
    try { renderTodoPreview(JSON.parse(e.target.value)); } catch (_) { /* tijdens typen */ }
  });

  document.getElementById('save').addEventListener('click', async () => {
    const data = collect();
    if (!data) return;
    await saveConfig(data);
    setStatus('Opgeslagen ✓');
  });

  document.getElementById('reset').addEventListener('click', async () => {
    if (!confirm('Alle instellingen terugzetten naar de standaardwaarden?')) return;
    await resetConfig();
    await fill();
    setStatus('Standaardwaarden hersteld');
  });

  await fill();
})();
