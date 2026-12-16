/* Bijwerken in het zijpaneel: de extensie schrijft de nieuwe bestanden van GitHub in zijn eigen map en herlaadt.
 *
 * De extensiemap komt uit map.js (gekozen op welkom.html direct na installeren, of hier in het zijpaneel).
 * Chrome vraagt bij het bijwerken soms opnieuw om toestemming; dat is één klik.
 *
 * Eén knop doet eerst controleren; pas als er een hogere versie is, wordt die "Bijwerken naar <versie>". Daarnaast
 * "Geforceerd bijwerken": altijd, ook zonder nieuw versienummer (handig tijdens het ontwikkelen). Tak is altijd main.
 *
 * Werkwijze: laatste commit van main opvragen, de lijst met bestanden (git tree) ophalen (twee vragen aan de API),
 * per bestand de git-hash van het bestand op schijf vergelijken en alleen wat anders is downloaden (van
 * raw.githubusercontent.com, bij die commit). Pas als alles binnen is wordt er geschreven,
 * manifest.json als laatste, zodat een afgebroken download niets half achterlaat. Er wordt niets verwijderd.
 */
(() => {
  const $ = (id) => document.getElementById(id);
  const huidig = chrome.runtime.getManifest();
  let map = null;

  /* ---------- Bestanden ---------- */
  async function bestand(dir, pad, maken = false) {
    const delen = pad.split('/');
    const naam = delen.pop();
    let d = dir;
    for (const deel of delen) d = await d.getDirectoryHandle(deel, { create: maken });
    return d.getFileHandle(naam, { create: maken });
  }

  async function schrijf(dir, pad, data) {
    const w = await (await bestand(dir, pad, true)).createWritable();
    await w.write(data);
    await w.close();
  }

  /* Git-hash van een bestand op schijf (sha1 van "blob <lengte>\0<inhoud>"), of null als het er niet is. */
  async function gitHash(dir, pad) {
    let data;
    try { data = new Uint8Array(await (await (await bestand(dir, pad)).getFile()).arrayBuffer()); }
    catch { return null; }
    const kop = new TextEncoder().encode(`blob ${data.length}\0`);
    const alles = new Uint8Array(kop.length + data.length);
    alles.set(kop); alles.set(data, kop.length);
    const h = new Uint8Array(await crypto.subtle.digest('SHA-1', alles));
    return [...h].map((b) => b.toString(16).padStart(2, '0')).join('');
  }

  /* ---------- Bijwerken ---------- */
  async function bijwerken(geforceerd = false) {
    if (!map) { $('bw-instellen').open = true; throw new Error('Kies eerst de extensiemap (onder Meer). Dat hoeft maar één keer.'); }
    if (!(await ExtMap.toestemming(map))) throw new Error('Geen toestemming om in de extensiemap te schrijven.');
    await ExtMap.controleer(map);

    if (!geforceerd) {
      const { update } = await chrome.storage.local.get('update');
      if (!update?.beschikbaar) { melding(`Je hebt al de nieuwste versie (${huidig.version}).`); return; }
    }
    const tak = GH.TAK;
    melding(`Laatste versie van ${tak} opvragen…`);
    const sha = (await (await GH.api(`/commits/${encodeURIComponent(tak)}`, 'application/vnd.github.sha')).text()).trim();
    const boom = await (await GH.api(`/git/trees/${sha}?recursive=1`)).json();
    if (boom.truncated) throw new Error('De repo is te groot om zo bij te werken.');
    const lijst = boom.tree.filter((x) => x.type === 'blob' && !x.path.split('/').some((d) => d === '..' || d === ''));

    const nieuw = [];
    for (const [n, b] of lijst.entries()) {
      melding(`Vergelijken en ophalen: ${n + 1} van ${lijst.length}`);
      if ((await gitHash(map, b.path)) === b.sha) continue;   // al gelijk
      const data = new Uint8Array(await (await GH.raw(sha, b.path)).arrayBuffer());
      nieuw.push({ pad: b.path, data });
    }
    if (!nieuw.length) melding('Alle bestanden zijn al gelijk aan GitHub.');

    const m = nieuw.find((f) => f.pad === 'manifest.json');
    if (m && JSON.parse(new TextDecoder().decode(m.data)).name !== huidig.name) throw new Error('Het manifest op GitHub hoort bij een andere extensie; niets gewijzigd.');
    nieuw.sort((a, b) => (a.pad === 'manifest.json') - (b.pad === 'manifest.json'));   // manifest als laatste
    for (const [n, f] of nieuw.entries()) {
      melding(`Schrijven: ${n + 1} van ${nieuw.length}`);
      await schrijf(map, f.pad, f.data);
    }
    melding(`${nieuw.length} bestand(en) bijgewerkt vanaf ${tak} (${sha.slice(0, 7)}). Extensie herladen; je Outlook-tabbladen worden daarna ververst…`);
    await chrome.storage.local.set({ bijgewerkt: { tijd: Date.now(), bestanden: nieuw.length, tak, commit: sha }, herlaadTabs: true });
    setTimeout(() => Bijwerken.herlaad(), 1500);
  }

  /* ---------- Scherm ---------- */
  function melding(t, fout = false) {
    $('bw-melding').textContent = t;
    $('bw-melding').classList.toggle('fout', fout);
  }

  /* Lijn-iconen voor de statuskaart (currentColor). */
  const ICOON = {
    ok: '<path d="M5 12.5l4.5 4.5L19 7.5"/>',
    nieuw: '<path d="M12 19V5M5.5 11.5L12 5l6.5 6.5"/>',
    fout: '<path d="M12 6v8M12 18v.01"/>',
    onbekend: '<path d="M4 12a8 8 0 0 1 14-5.3M20 12a8 8 0 0 1-14 5.3M18 3v4h-4M6 21v-4h4"/>',
  };
  const tijd = (t) => {
    const d = new Date(t), uur = d.toLocaleTimeString('nl-NL', { timeStyle: 'short' });
    return d.toDateString() === new Date().toDateString() ? `vandaag ${uur}` : `${d.toLocaleDateString('nl-NL', { day: 'numeric', month: 'short' })} ${uur}`;
  };

  async function toon() {
    map = (await ExtMap.lees()) || null;
    const { update, bijgewerkt } = await chrome.storage.local.get(['update', 'bijgewerkt']);
    const staat = !update ? 'onbekend' : update.fout ? 'fout' : update.beschikbaar ? 'nieuw' : 'ok';
    $('bw-kaart').dataset.staat = staat;
    $('bw-kaart').querySelector('.bw-icoon').innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">${ICOON[staat]}</svg>`;
    $('bw-status').textContent = {
      onbekend: 'Nog niet gecontroleerd', fout: 'Controleren lukte niet', ok: 'Je bent bij',
      nieuw: `Versie ${update?.laatste} staat klaar`,
    }[staat];
    $('bw-sub').textContent = `Versie ${huidig.version}` + (update?.tijd ? ` · gecontroleerd ${tijd(update.tijd)}` : '');
    $('bw-sub').title = update?.fout || '';
    $('bw-doe').textContent = update?.beschikbaar ? `Bijwerken naar ${update.laatste}` : 'Controleren';
    $('bw-doe').classList.toggle('opvallend', !!update?.beschikbaar);
    $('bw-laatst').textContent = bijgewerkt?.commit ? `Laatst bijgewerkt: ${bijgewerkt.commit.slice(0, 7)}, ${tijd(bijgewerkt.tijd)}` : '';
    $('bw-map').textContent = map ? `Extensiemap: ${map.name}` : 'Nog geen extensiemap gekozen.';
    $('bw-kies').textContent = map ? 'Andere map kiezen' : 'Extensiemap kiezen';
    $('bw-vergeet').hidden = !map;
    if (!map) $('bw-instellen').open = true;
  }

  const knop = (id, f) => $(id).addEventListener('click', async () => {
    const knoppen = ['bw-doe', 'bw-forceer'].map((k) => $(k));
    knoppen.forEach((b) => { b.disabled = true; });
    try { await f(); } catch (e) { melding(e.message, true); }
    knoppen.forEach((b) => { b.disabled = false; });
    toon();
  });

  knop('bw-doe', async () => {
    const { update } = await chrome.storage.local.get('update');
    if (update?.beschikbaar) { await bijwerken(false); return; }
    melding('Controleren…');
    const s = await GH.controleer();
    if (s.fout) throw new Error(s.fout);
    melding(s.beschikbaar ? `Versie ${s.laatste} staat klaar.` : `Je hebt de nieuwste versie (${huidig.version}).`);
  });
  knop('bw-forceer', () => bijwerken(true));
  knop('bw-kies', async () => {
    let dir;
    try { dir = await ExtMap.kies(); }
    catch (e) {
      if (e.code !== 'kan-hier-niet') throw e;
      // In het zijpaneel mag kiezen soms niet: dan op de welkomstpagina, in een gewoon tabblad.
      chrome.tabs.create({ url: chrome.runtime.getURL('welkom.html') });
      throw new Error('Kiezen lukte hier niet; kies de map in het tabblad dat net is geopend.');
    }
    if (!dir) return;
    map = dir;
    melding('Map onthouden.');
  });
  knop('bw-vergeet', async () => { await ExtMap.vergeet(); map = null; await chrome.storage.local.set({ mapGewijzigd: Date.now() }); melding('Map vergeten.'); });
  chrome.storage.onChanged.addListener((_, gebied) => { if (gebied === 'local') toon(); });

  /* Voor de test (tools/test.js): een map instellen zonder kiesvenster, en herladen vervangen. */
  globalThis.Bijwerken = {
    herlaad: () => chrome.runtime.reload(),
    async zetMap(dir) { await ExtMap.bewaar(dir); map = dir; await toon(); },
  };

  (async () => {
    await toon();
    if (location.hash === '#bijwerken') $('bijwerken').scrollIntoView();
  })();
})();
