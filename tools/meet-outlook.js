/* Meet de echte Outlook-pagina op voor docs/outlook-pagina.md. Geen onderdeel van de extensie.
 *
 * Gebruik: open Outlook Web, open een mail (of een opstelvenster), F12 > Console, plak dit bestand en druk Enter.
 * Het rapport staat daarna op het klembord (alleen structuur: secties, rollen, aria-labels van knoppen, id's,
 * selector-checks en thema-variabelen). Privé-dingen worden overgeslagen: berichtenlijst-items, mappen, velden waarin
 * je typt, labels met een @ en lange ID's. Lees het rapport toch even door voor je het ergens neerzet.
 */
(() => {
  const vis = (n) => n.getClientRects().length > 0;
  const priv = (n) => n.closest('[data-app-section="MessageList"] [role="option"], [role="tree"] [role="treeitem"], [contenteditable="true"]');
  const schoon = (s) => (s == null ? '' : /[A-Za-z0-9%+/=]{25,}|@/.test(s) ? '(privé)' : s.slice(0, 50));
  const rect = (n) => { const b = n.getBoundingClientRect(); return `${Math.round(b.x)},${Math.round(b.y)} ${Math.round(b.width)}x${Math.round(b.height)}`; };
  const desc = (n) => `${n.tagName.toLowerCase()}${n.getAttribute('role') ? `[role=${n.getAttribute('role')}]` : ''}`
    + `${n.getAttribute('contenteditable') ? `[contenteditable=${n.getAttribute('contenteditable')}]` : ''}`
    + `${n.getAttribute('aria-label') != null ? `[aria-label="${schoon(n.getAttribute('aria-label'))}"]` : ''}`
    + `${n.id && /^[A-Za-z_-]{3,40}$/.test(n.id) ? `#${n.id}` : ''}`;

  const uit = [`# Meting ${new Date().toISOString().slice(0, 10)} ${location.host} lang=${document.documentElement.lang} venster=${innerWidth}x${innerHeight}`];

  uit.push('\n## data-app-section');
  for (const n of document.querySelectorAll('[data-app-section]')) uit.push(`${n.dataset.appSection}: ${desc(n)} ${vis(n) ? rect(n) : 'verborgen'}`);

  uit.push('\n## Landmarks en toolbars');
  for (const n of document.querySelectorAll('[role=main],[role=navigation],[role=region],[role=complementary],[role=search],[role=toolbar],[role=tablist],[role=tabpanel],[role=tree],[role=listbox],[role=document],[role=menu],[role=dialog]')) {
    if (!priv(n) && vis(n)) uit.push(`${desc(n)} in=${n.parentElement?.closest('[data-app-section]')?.dataset.appSection || '-'} ${rect(n)}`);
  }

  uit.push('\n## Id\'s (alleen leesbare)');
  uit.push([...new Set([...document.querySelectorAll('[id]')].map((n) => n.id).filter((i) => /^[A-Za-z_-]{3,40}$/.test(i)))].join(' '));

  uit.push('\n## Lint-structuur');
  const lint = document.querySelector('[data-app-section="Ribbon"]') || document.getElementById('RibbonRoot');
  const toonBoom = (n, diep = 0) => {
    if (diep > 5) return;
    uit.push(`${'  '.repeat(diep)}${desc(n)}${n.id === 'tablist' ? ' [tablist]' : ''}`);
    for (const c of n.children) toonBoom(c, diep + 1);
  };
  if (lint) {
    toonBoom(lint);
    const tabs = [...document.querySelectorAll('#tablist [role=tab]')];
    uit.push(`tabs: ${tabs.map((t) => `${(t.textContent || '').trim()}${t.getAttribute('aria-selected') === 'true' ? '*' : ''}`).join(' | ')}`);
  } else uit.push('geen lint gevonden');

  uit.push('\n## Knoppen en velden per gebied');
  const groepen = {};
  for (const b of document.querySelectorAll('button[aria-label],[role=button][aria-label],[role=menuitem],[role=menuitemcheckbox],[role=tab],input,select,[contenteditable="true"]')) {
    if (!vis(b) || (priv(b) && !b.matches('[contenteditable="true"]'))) continue;
    const waar = b.closest('[data-app-section]')?.dataset.appSection || b.closest('[role=menu]') && 'menu' || '-';
    (groepen[waar] ||= new Set()).add(desc(b));
  }
  for (const [k, v] of Object.entries(groepen)) uit.push(`### ${k}\n${[...v].join('\n')}`);

  uit.push('\n## Selectors van de extensie');
  const checks = ['button[aria-label="Doorsturen"]', 'button[aria-label="Forward"]', 'button[aria-label="Categoriseren"]',
    'button[aria-label="Categorize"]', '#topSearchInput', '[data-app-section="MessageList"]', '[data-app-section="MailReadCompose"]',
    '[aria-label="Leesvenster"]', '[role="main"]', '[aria-label="Aan"]', '[aria-label="Berichttekst"]', '[aria-label="Mijn dag"]',
    '#owt-rv-tab', '#owt-rv-balk', '.owt-kopbalk', '.owt-templatebalk'];
  for (const s of checks) { const a = [...document.querySelectorAll(s)]; uit.push(`${s}: ${a.length} (zichtbaar ${a.filter(vis).length})${a[0] && vis(a[0]) ? ` eerste ${rect(a[0])}` : ''}`); }

  uit.push('\n## Thema');
  const cs = getComputedStyle(document.querySelector('.fui-FluentProvider') || document.body);
  for (const v of ['--colorNeutralBackground1', '--colorNeutralBackground2', '--colorNeutralBackground3', '--colorNeutralForeground1',
    '--colorNeutralForeground2', '--colorBrandBackground', '--colorBrandForeground1', '--colorNeutralStroke1', '--borderRadiusMedium',
    '--fontSizeBase300', '--fontFamilyBase']) uit.push(`${v}: ${cs.getPropertyValue(v).trim()}`);

  const tekst = uit.join('\n');
  if (typeof copy === 'function') { copy(tekst); console.log('Meting staat op het klembord.'); }
  console.log(tekst);
})();
