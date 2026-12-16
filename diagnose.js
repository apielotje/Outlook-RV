/* Diagnose in het zijpaneel: "Rapport kopiëren" maakt een rapport om aan Claude te geven als iets niet werkt.
 * Vraagt het open Outlook-tabblad om een zelftest (kern.js, type 'owt-diagnose': selectors, modules, brug) en voegt
 * de laatste regels uit het logboek (chrome.storage.local `owtLog`, geschreven door Hulp.log/Hulp.fout) toe.
 * Privacy: alleen versie, structuur, getallen en foutcodes; geen mailinhoud, namen, URL's of ID's (zie Hulp.log).
 * Foutcodes en wat ze betekenen: docs/foutcodes.md. */
globalThis.Diagnose = (() => {
  const $ = (id) => document.getElementById(id);
  const tijd = (t) => new Date(t).toLocaleString('nl-NL', { dateStyle: 'short', timeStyle: 'medium' });

  /* Het actieve tabblad als dat Outlook is, anders het laatst gemelde Outlook-tabblad (background.js houdt ze bij).
   * Alleen tabbladnummers; sendMessage naar een tabblad met onze content scripts kan zonder extra toestemming. */
  async function vraagTab() {
    const kandidaten = [];
    try { const [actief] = await chrome.tabs.query({ active: true, lastFocusedWindow: true }); if (actief?.id != null) kandidaten.push(actief.id); } catch { /* geen actief tabblad */ }
    const { outlookTabs = [] } = await chrome.storage.local.get('outlookTabs');
    for (const id of [...(Array.isArray(outlookTabs) ? outlookTabs : [])].reverse()) if (!kandidaten.includes(id)) kandidaten.push(id);
    for (const id of kandidaten) {
      try {
        const a = await chrome.tabs.sendMessage(Number(id), { type: 'owt-diagnose' });
        if (a) return a;
      } catch { /* geen Outlook of oude versie in dat tabblad */ }
    }
    return null;
  }

  async function rapport() {
    const m = chrome.runtime.getManifest();
    const { owtLog = [], bijgewerkt } = await chrome.storage.local.get(['owtLog', 'bijgewerkt']);
    const tab = await vraagTab();
    const r = [];
    r.push('## Outlook RV diagnose', '');
    r.push(`- versie: ${m.version}${bijgewerkt?.commit ? ` (bijgewerkt naar commit ${String(bijgewerkt.commit).slice(0, 7)} op ${tijd(bijgewerkt.tijd)})` : ''}`);
    r.push(`- browser: ${(navigator.userAgent.match(/Chrome\/[\d.]+/) || ['?'])[0]}`);
    r.push(`- gemaakt: ${tijd(Date.now())}`);
    if (!tab) {
      r.push('- Outlook-tabblad: niet bereikt (open Outlook, ververs het tabblad en probeer opnieuw)');
    } else if (tab.fout) {
      r.push(`- Outlook-tabblad: fout bij de zelftest: ${tab.fout}`);
    } else {
      const z = tab.zelftest;
      r.push(`- pagina: ${tab.host}${tab.app ? ' (als app/PWA)' : ''}, taal ${tab.taal || '?'}, mail open: ${z.context.mail ? 'ja' : 'nee'}, opstellen open: ${z.context.opstellen ? 'ja' : 'nee'}, RV-tab: ${tab.rvTab ? 'aan' : 'uit'}, focus: ${tab.focus ? 'aan' : 'uit'}`);
      r.push(`- brug: ${tab.brug?.fout ? `geen antwoord (${tab.brug.fout})` : `REST-sessie ${tab.brug?.rest ? 'ja' : 'nee'}, OWA-sessie ${tab.brug?.owa ? 'ja' : 'nee'}`}`);
      r.push(`- modules: ${tab.modules.map((x) => `${x.id} ${x.aan ? (x.actief ? 'aan' : 'AAN-MAAR-NIET-ACTIEF') : 'uit'}`).join(', ')}`);
      r.push('', '### Zelftest (selectors op de pagina)', '', '| naam | nodig | gevonden | zichtbaar | uitslag |', '|---|---|---|---|---|');
      for (const t of z.regels) r.push(`| ${t.naam} | ${t.wanneer} | ${t.n} | ${t.zichtbaar} | ${t.ok === null ? '–' : t.ok ? 'ok' : '**ONTBREEKT**'} |`);
      if (z.knopNamen.length) r.push('', `Knoppen in lint en werkbalken (aria-label): ${z.knopNamen.join(' · ')}`);
    }
    const laatste = owtLog.slice(-20).reverse();
    r.push('', `### Laatste fouten (${owtLog.length} in het logboek, nieuwste eerst)`, '');
    if (!laatste.length) r.push('Geen.');
    for (const l of laatste) {
      const { tijd: t, versie, module, code, niveau, aantal, tekst, ...rest } = l;
      const extra = Object.entries(rest).map(([k, v]) => `${k}=${v}`).join(', ');
      r.push(`- ${tijd(t)} v${versie} **${code}** (${module})${aantal > 1 ? ` ${aantal}x` : ''}${tekst ? `: ${tekst}` : ''}${extra ? ` [${extra}]` : ''}`);
    }
    r.push('', 'Foutcodes: docs/foutcodes.md. Dit rapport bevat geen mailinhoud, namen, URL\'s of ID\'s.');
    return r.join('\n');
  }

  async function toon() {
    const { owtLog = [] } = await chrome.storage.local.get('owtLog');
    const recent = owtLog.filter((l) => Date.now() - l.tijd < 24 * 3600 * 1000);
    $('dg-status').textContent = owtLog.length
      ? `${owtLog.length} melding(en) in het logboek, ${recent.length} in de laatste 24 uur. Laatste: ${owtLog[owtLog.length - 1].code} (${tijd(owtLog[owtLog.length - 1].tijd)}).`
      : 'Geen fouten in het logboek.';
  }

  $('dg-kopieer').addEventListener('click', async () => {
    const tekst = await rapport();
    $('dg-rapport').value = tekst;
    try { await navigator.clipboard.writeText(tekst); $('dg-melding').textContent = 'Rapport gekopieerd. Plak het bij Claude.'; }
    catch { $('dg-melding').textContent = 'Kopiëren lukte niet; selecteer het rapport hieronder en kopieer het zelf.'; }
    $('dg-rapport').hidden = false;
  });
  $('dg-wis').addEventListener('click', async () => {
    await chrome.storage.local.remove('owtLog');
    $('dg-melding').textContent = 'Logboek gewist.';
  });
  chrome.storage.onChanged.addListener((w, gebied) => { if (gebied === 'local' && w.owtLog) toon(); });
  toon();
  return { rapport };
})();
