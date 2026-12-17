// Test: laadt de extensie in headless Chromium tegen een nagebootste Outlook Web en GitHub (geen echt netwerk, geen echte mail).
// Gebruik: node tools/test.js   (vereist Playwright met Chromium: npm i -D playwright && npx playwright install chromium)
const { chromium } = require('playwright');
const path = require('path');
const crypto = require('crypto');

const ext = path.resolve(__dirname, '..');

// Nep-Outlook, zoals gemeten in docs/outlook-pagina.md: lint, berichtenlijst met balk bovenaan, leesvenster met
// Berichtacties boven en Snelle acties onder, categoriseren met aria-label (tekst dubbel, geen title).
const OUTLOOK = `<!DOCTYPE html><html><head></head><body>
  <div id="LeftRail">rail</div>
  <!-- Zoals gemeten (2026-12-13): de breedte zit op de ouder (region, kolom), NavigationPane is een flex-kind daarvan;
       map-iconen zijn een teken uit een icoonlettertype in <i aria-hidden="true">, de mappen staan in een scroller. -->
  <div role="region" aria-label="Navigatiedeelvenster" style="display:flex;flex-direction:column;width:246px;height:300px">
    <div data-app-section="NavigationPane" style="display:flex;flex:1 1 auto">
      <div style="overflow:auto;padding-left:8px;flex:1 1 auto">
        <div role="tree">
          <div role="treeitem" id="kop-favorieten" aria-level="1" aria-expanded="true"><button aria-hidden="true"><i aria-hidden="true">&#xe488;</i></button><span>Favorieten</span></div>
          <div role="treeitem" aria-level="2" id="folder-inbox" data-folder-name="postvak in" title="Postvak IN - 12 items (0 ongelezen)" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" class="icoon">&#xf282;</i></div><span>Postvak IN</span><span><span id="inbox-getal">[12]</span><span>items</span></span></div>
          <div role="treeitem" aria-level="2" id="folder-archief" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" class="icoon">&#xf283;</i></div><span>Archiveren</span></div>
          <div role="treeitem" aria-level="2" id="folder-label" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" data-icon-name="TagIconBundle"><span role="presentation" aria-hidden="true"><i aria-hidden="true" style="color:rgb(63, 54, 130)">&#xf282;</i><i aria-hidden="true" style="color:rgb(167, 156, 241)">&#xf283;</i></span></i></div><span>LD</span></div>
          <div role="treeitem" aria-level="2" id="folder-label-sob" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" data-icon-name="TagIconBundle"><span role="presentation" aria-hidden="true"><i aria-hidden="true" style="color:rgb(0, 55, 58)">&#xf282;</i><i aria-hidden="true" style="color:rgb(88, 211, 219)">&#xf283;</i></span></i></div><span>SOB</span></div>
          <div role="treeitem" aria-level="2" id="folder-label-project" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" data-icon-name="TagIconBundle"><span role="presentation" aria-hidden="true"><i aria-hidden="true" style="color:rgb(58, 47, 0)">&#xf282;</i><i aria-hidden="true" style="color:rgb(193, 156, 0)">&#xf283;</i></span></i></div><span>Project</span></div>
          <!-- Gemeten 2026-12-16: accountregel in eigen omhulsels; mappen in een broer (role=group); Groepen in een volgende broer -->
          <div><div>
          <div><div role="treeitem" id="account" aria-level="1" aria-expanded="true"><span>r.koops@ma-web.nl</span></div></div>
          <div role="group">
          <div role="treeitem" aria-level="2" id="alle-inbox" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" class="icoon">&#xf282;</i></div><span>Postvak IN</span></div>
          <div role="treeitem" aria-level="2" id="alle-archief" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" class="icoon">&#xf283;</i></div><span>Archief</span></div>
          <div role="treeitem" aria-level="2" id="alle-label" style="display:flex"><div style="display:flex;width:54px;justify-content:center"><i aria-hidden="true" data-icon-name="TagIconBundle"><span role="presentation" aria-hidden="true"><i aria-hidden="true" style="color:rgb(1, 2, 3)">&#xf282;</i><i aria-hidden="true" style="color:rgb(4, 5, 6)">&#xf283;</i></span></i></div><span>Buitenfavoriet</span></div>
          </div>
          <div></div>
          <div><div role="treeitem" id="kop-groepen" aria-level="1"><span>Ga naar Groepen</span></div></div>
          <div></div>
          </div></div>
        </div>
      </div>
    </div>
  </div>
  <div id="RibbonRoot" data-app-section="Ribbon" role="region" aria-label="Lint">
    <div id="TopBar">
      <button id="bestand" role="button">Bestand</button>
      <div id="afspraak"><button role="menuitem" aria-label="Afspraak, 09:00">Afspraak</button></div>
      <div id="tablist" role="tablist">
        <button role="tab" class="oltab" aria-selected="true"><span>Start</span><span class="olvet">Start</span></button>
        <button role="tab" class="oltab" aria-selected="false"><span>Weergeven</span><span class="olvet">Weergeven</span></button>
        <button role="tab" class="oltab" aria-selected="false"><span>Help</span><span class="olvet">Help</span></button>
      </div>
      <style>
        /* Zoals Outlook (gemeten): TopBar lijnt op de basislijn uit; tab 27px, marge 2px; actief = streepje ::after. */
        #TopBar { display: flex; align-items: baseline; }
        #tablist { display: flex; }
        .oltab { all: unset; position: relative; display: inline-flex; flex-direction: column; height: 27px; padding: 6px; margin: 2px; box-sizing: border-box; font: 14px/20px sans-serif; }
        .oltab .olvet { visibility: hidden; height: 0; font-weight: 600; }
        .oltab[aria-selected="true"] > span:first-child { font-weight: 600; }
        .oltab[aria-selected="true"]::after { content: ""; position: absolute; left: 6px; right: 6px; bottom: 0; height: 2px; background: #479ef5; }
      </style>
    </div>
    <div id="BottomBar">
      <div><div><div role="toolbar">
        <div id="1-tabpanel" role="tabpanel"><div id="outerRibbonContainer">
          <div role="toolbar" aria-label="Lint">
            <!-- Gemeten 2026-12-16: de knop heet "Nieuwe e-mail" (niet "Nieuw") en opent een leeg opstelvenster. -->
            <button aria-label="Nieuwe e-mail" onclick="window.nieuw=(window.nieuw||0)+1;nieuwOpstellen()">Nieuwe e-mail</button>
            <button aria-label="Archiveren" onclick="window.gearchiveerd=(window.gearchiveerd||0)+1;history.replaceState({},'','/mail/inbox/id/VOLGENDE')">Archiveren</button>
            <button aria-label="Forward">Forward</button>
            <button aria-label="Categoriseren">Categoriseren</button>
            <button aria-label="Premium">Premium</button>
            <button aria-label="Viva Insights">Viva Insights</button>
            <button aria-label="Apps">Apps</button>
            <button id="samenvat" aria-label="Maak een samenvatting van dit e-mailbericht">Maak een samenvatting van dit e-mailbericht</button>
          </div>
        </div></div>
      </div></div></div>
    </div>
  </div>
  <div id="OwaTitleBar"><button id="searchScopeButtonId" type="button" style="display:none">sjablonen</button><input role="combobox" aria-label="Zoek naar e-mail, vergaderingen, bestanden en meer" id="topSearchInput"></div>
  <script>
    // Zoals gemeten: bij focus verschijnt het zoekbereik met de mapnaam; menu Alle mappen / Huidige map / Submappen.
    window.zoekLog = [];
    document.getElementById('topSearchInput').addEventListener('focus', () => { document.getElementById('searchScopeButtonId').style.display = ''; });
    document.getElementById('topSearchInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') zoekLog.push(document.getElementById('searchScopeButtonId').textContent + '|' + e.target.value); });
    // Zoals gemeten: bij typen verschijnen suggesties; een categorie heeft het tag-icoon en aria-label "Suggestie voor categorie - X".
    document.getElementById('topSearchInput').addEventListener('input', (e) => {
      document.getElementById('suggesties')?.remove();
      const v = e.target.value; if (!['SOB', 'LD', 'Project'].includes(v)) return;
      const lb = document.createElement('div'); lb.id = 'suggesties'; lb.setAttribute('role', 'listbox');
      lb.innerHTML = '<div role="option" id="searchSuggestion-0"><i data-icon-name="ContactCardRegular_OwaCtxMenuHoverBundle"></i><span>' + v + ' persoon</span></div>'
        + '<div role="option" id="searchSuggestion-1" aria-label="Suggestie voor categorie - ' + v + '"><i data-icon-name="TagIconBundle"></i><span>' + v + '</span></div>';
      lb.querySelector('#searchSuggestion-1').addEventListener('click', () => { zoekLog.push(document.getElementById('searchScopeButtonId').textContent + '|categorie-suggestie:' + v); e.target.value = ''; lb.remove(); });
      document.body.append(lb);
    });
    document.getElementById('searchScopeButtonId').addEventListener('click', () => {
      const m = document.createElement('div'); m.setAttribute('role', 'menu'); m.id = 'bereikmenu';
      for (const t of ['Alle mappen', 'Huidige map', 'Submappen']) {
        const o = document.createElement('div'); o.setAttribute('role', 'menuitemradio'); o.textContent = t;
        o.addEventListener('click', () => { window.bereikZicht = getComputedStyle(m).visibility; document.getElementById('searchScopeButtonId').textContent = t; m.remove(); });
        m.append(o);
      }
      document.body.append(m);
    });
    window.labelMapGeopend = 0;
    document.addEventListener('click', (e) => { if (e.target.closest('#folder-label, #folder-label-sob, #folder-label-project')) labelMapGeopend++; });
  </script>
  <div id="lijstgebied">
    <div data-app-section="MessageList"><div role="listbox" aria-label="Berichtenlijst">berichten</div></div>
    <div id="ReadingPaneContainerId"><div role="main" aria-label="Leesvenster">
      <div data-app-section="ItemContainer">
        <div id="kop"><span role="heading" id="CONV_test_SUBJECT" title="Onderwerp">Onderwerp</span></div>
        <!-- Gemeten 2026-12-16: in Berichtacties zijn Beantwoorden/Allen beantwoorden/Doorsturen div[role=menuitem], geen button. -->
        <div role="toolbar" aria-label="Berichtacties">
          <div role="menuitem" tabindex="0" aria-label="Beantwoorden"><i aria-hidden="true">↩</i><span>Beantwoorden</span></div>
          <div role="menuitem" tabindex="0" aria-label="Allen beantwoorden"><svg width="12" height="12" aria-hidden="true"></svg><span>Allen beantwoorden</span></div>
          <div role="menuitem" tabindex="0" aria-label="Doorsturen"><svg width="12" height="12" aria-hidden="true"></svg><span>Doorsturen</span></div>
        </div>
        <div role="document" aria-label="Berichttekst"><p>tekst</p></div>
        <div role="toolbar" aria-label="Snelle acties"><button role="menuitem" aria-label="Doorsturen">Doorsturen</button></div>
      </div>
      <div id="opstellen"></div>
    </div></div>
  </div>
  <div id="fluent-default-layer-host"></div>
  <script>
    // Zoals de echte Outlook (gemeten 2026-12-13): rechtsklik in het berichtveld = eigen menu, geen Chrome-menu.
    document.addEventListener('contextmenu', (e) => {
      if (!e.target.closest('[contenteditable="true"][aria-label="Berichttekst"]')) return;
      e.preventDefault();
      document.getElementById('olmenu')?.remove();
      const m = document.createElement('div');
      m.id = 'olmenu'; m.setAttribute('role', 'presentation');
      m.className = 'olpres';
      if (!document.getElementById('olstijl')) document.head.insertAdjacentHTML('beforeend', '<style id="olstijl">.olpres{background:#333;color:#fff}</style>');
      m.style.cssText = 'position:fixed;left:' + e.clientX + 'px;top:' + e.clientY + 'px';
      m.innerHTML = '<div role="menu"><div role="group"><div role="menuitem" aria-label="Emoji"><span><i>&#xe001;</i></span><span>Emoji</span></div>'
        + '<div role="menuitem" aria-label="Plakken"><span><i>&#xe002;</i></span><span>Plakken</span></div>'
        + '<div role="menuitem" aria-label="Plakopties" aria-haspopup="menu"><span></span><span>Plakopties</span><span><i>&#xe003;</i></span></div></div></div>';
      m.addEventListener('keydown', (k) => { if (k.key === 'Escape') m.remove(); });
      // Zoals Outlook: mousedown naast het menu sluit het (pas na de mousedown-afhandeling van het doel).
      setTimeout(() => document.addEventListener('mousedown', function weg(d) { if (!m.contains(d.target)) { setTimeout(() => m.remove()); document.removeEventListener('mousedown', weg); } }));
      document.body.append(m);
    });
    // Zoals de echte Outlook (gemeten 2026-12-15, owa.*.js): een message-luisteraar die elk bericht met JSON.parse leest.
    // Een object via window.postMessage geeft daar "[object Object] is not valid JSON".
    window.addEventListener('message', (e) => { JSON.parse(e.data); });
    /* Mail in een nieuw venster (gemeten 2026-12-16): Outlook opent window.open('about:blank') en vult dat venster
     * vanuit het hoofdvenster (onderwerp, Berichtacties met div[role=menuitem], een eigen lint met Categoriseren). */
    window.openLosVenster = () => {
      const w = window.open('about:blank', '_blank', 'width=900,height=700');
      // Gemeten: geen role=main; kop in #ItemReadingPaneContainer binnen Form_Content
      w.document.body.innerHTML = '<div id="appContainer"><div data-app-section="Form_Content"><div id="ItemReadingPaneContainer"><div data-app-section="ItemContainer">'
        + '<div><span role="heading" id="CONV_los_SUBJECT">Onderwerp</span></div>'
        + '<div role="toolbar" aria-label="Berichtacties"><div role="menuitem" aria-label="Beantwoorden"><i aria-hidden="true">↩</i><span>Beantwoorden</span></div>'
        + '<div role="menuitem" aria-label="Doorsturen"><i aria-hidden="true">→</i><span>Doorsturen</span></div></div>'
        + '<button id="samenvat" aria-label="Maak een samenvatting van dit e-mailbericht">Maak een samenvatting van dit e-mailbericht</button>'
        + '</div></div></div><button aria-label="Categoriseren">Categoriseren</button></div>';
      return true;
    };
    window.geklikt = [];
    window.nieuw = 0;
    window.verzonden = 0;
    window.gearchiveerd = 0;
    window.aanEnter = 0;
    window.verstuurdAan = '';
    window.verstuurdBody = '';
    window.verstuur = () => {
      window.verstuurdAan = document.querySelector('#opstellen [aria-label="Aan"]')?.textContent || '';
      window.verstuurdBody = document.querySelector('#opstellen [aria-label="Berichttekst"]')?.innerHTML || '';
      window.verzonden++;
      document.getElementById('opstellen').innerHTML = '';
    };
    /* Zoals gemeten (2026-12-16): Enter in Aan zet de ontvanger als pil IN het veld: span[aria-label="<naam> <adres>"].
     * window.autocomplete = '<ander adres>' bootst na dat de autocomplete een ander contact kiest. */
    /* Ook gemeten: na typen toont Outlook een suggestielijst (Aan-veld aria-controls -> listbox met role=option, ±180 ms;
     * hier 400 ms als trage server). Enter vóór die lijst er is, doet niets (geen pil); pas daarna kiest Enter de
     * bovenste suggestie. window.vroegeEnter telt Enters die te vroeg kwamen. */
    window.autocomplete = null;
    window.vroegeEnter = 0;
    document.addEventListener('input', (e) => {
      const veld = e.target;
      if (veld?.getAttribute?.('aria-label') !== 'Aan' || !veld.textContent.includes('@')) return;
      document.getElementById('sugg')?.remove();
      veld.setAttribute('aria-controls', 'sugg');
      setTimeout(() => {
        const l = document.createElement('div'); l.id = 'sugg'; l.setAttribute('role', 'listbox');
        l.innerHTML = '<div role="option">' + (window.autocomplete || veld.textContent.trim()) + '</div>';
        document.body.append(l);
      }, 400);
    });
    document.addEventListener('keydown', (e) => {
      if (e.key !== 'Enter' || e.target?.getAttribute?.('aria-label') !== 'Aan') return;
      window.aanEnter++;
      const veld = e.target;
      const getypt = veld.textContent.trim();
      if (!getypt.includes('@') || veld.querySelector('[aria-label*="@"]')) return;
      if (!document.querySelector('#sugg [role="option"]')) { window.vroegeEnter++; return; }
      document.getElementById('sugg').remove();
      const adres = window.autocomplete || getypt;
      veld.innerHTML = '<span aria-label="To-do : Test &lt;' + adres + '&gt;"><span><span>&#x200B;</span><span>' + adres + '</span></span></span>';
    });
    window.nieuwOpstellen = () => {
      document.getElementById('opstellen').innerHTML = '<div role="group"><div aria-label="Aan" contenteditable="true"></div></div>'
        + '<div aria-label="Berichttekst" role="textbox" contenteditable="true"><p><br></p></div>'
        + '<button aria-label="Verzenden" onclick="verstuur()">Verzenden</button>';
    };
    /* Native categoriepillen naast het onderwerp (zoals gemeten): per categorie een div met een Fluent InteractionTag.
     * Outlook ververst die kop met vertraging na een wijziging; dat bootsen we na met 400 ms. */
    window.opMail = new Set(['LD', 'HR']);   // HR staat wel op de mail, maar niet in het Categoriseren-menu
    window.tekenPillen = () => {
      const kop = document.getElementById('kop');
      kop.querySelectorAll(':scope > div:not(.owt-kopbalk)').forEach((n) => n.remove());
      for (const naam of opMail) {
        const d = document.createElement('div');
        d.innerHTML = '<div id="fui-InteractionTag-' + naam + '" style="background:rgb(34, 51, 11);color:rgb(229, 241, 211)">'
          + '<button><span>' + naam + '</span></button><button aria-label="' + naam + ' verwijderen"></button></div>';
        kop.append(d);
      }
    };
    tekenPillen();
    document.querySelector('[role="toolbar"][aria-label="Berichtacties"] [aria-label="Doorsturen"]').onclick = () => {
      document.getElementById('opstellen').innerHTML = '<div role="group"><span title="&#x2068;&#xE700;Vries, Jan de&#x200B;&#x2069;" role="button">Vries, Jan de</span>'
        + '<div aria-label="Aan" contenteditable="true"></div></div>'
        + '<div aria-label="Berichttekst" role="textbox" contenteditable="true"><p>citaat</p></div>'
        + '<button aria-label="Verzenden" onclick="verstuur()">Verzenden</button>';
    };
    /* Zoals de echte Outlook (gemeten 2026-12-13): het menu blijft na het sluiten in de DOM staan, de omlijsting met
     * zwarte achtergrond krijgt dan visibility:hidden; open/dicht staat in aria-expanded van de knop; een klik op een
     * categorie laat het menu open; nog een klik op de knop of Escape op het menu sluit het. */
    const knopCat = document.querySelector('[role="toolbar"][aria-label="Lint"] [aria-label="Categoriseren"]');
    knopCat.setAttribute('aria-expanded', 'false');
    let kader = null;
    const zetMenu = (open) => { kader.style.visibility = open ? 'visible' : 'hidden'; knopCat.setAttribute('aria-expanded', String(open)); };
    knopCat.onclick = () => {
      if (!kader) {
        kader = document.createElement('div');
        kader.style.background = '#000';
        const m = document.createElement('div'); m.setAttribute('role', 'menu'); m.setAttribute('aria-label', 'Categoriseren');
        m.innerHTML = '<div role="menuitemcheckbox" aria-checked="false" aria-label="SOB"><span>SOB</span><span>SOB</span></div>'
          + '<div role="menuitemcheckbox" aria-checked="true" aria-label="LD"><span>LD</span><span>LD</span></div>'
          + '<div role="menuitemcheckbox" aria-checked="false" aria-label="Project"><span>Project</span><span>Project</span></div>'
          + '<input aria-label="Categorie zoeken" type="text">';
        m.querySelectorAll('[role=menuitemcheckbox]').forEach((i) => {
          i.onclick = (e) => {
            e.stopPropagation();
            if (knopCat.getAttribute('aria-expanded') !== 'true') return;   // klik in een dicht menu doet niets (echte Outlook)
            geklikt.push({ naam: i.getAttribute('aria-label'), verborgen: getComputedStyle(kader).visibility === 'hidden' });
            i.setAttribute('aria-checked', String(i.getAttribute('aria-checked') !== 'true'));
            const naam = i.getAttribute('aria-label');
            if (i.getAttribute('aria-checked') === 'true') opMail.add(naam); else opMail.delete(naam);
            setTimeout(tekenPillen, 400);
          };
        });
        m.addEventListener('keydown', (e) => { if (e.key === 'Escape') zetMenu(false); });
        kader.append(m);
        document.getElementById('fluent-default-layer-host').append(kader);
      }
      zetMenu(knopCat.getAttribute('aria-expanded') !== 'true');
    };
  </script></body></html>`;

(async () => {
  const ctx = await chromium.launchPersistentContext('', {
    headless: true, channel: 'chromium',   // extensies laden alleen in de nieuwe headless-modus
    args: [`--disable-extensions-except=${ext}`, `--load-extension=${ext}`],
  });
  await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: 'https://outlook.cloud.microsoft' });
  /* Nagebootste server van Outlook voor brug.js, naar de meting van 2026-12-15 (docs/outlook-pagina.md "Verzoeken
   * naar de server"): REST-API voor het bericht en ID-omzetting, service.svc voor ApplyConversationAction. */
  const api = { log: [], fout: false };
  const apiJson = (r, obj) => r.fulfill({ contentType: 'application/json', body: JSON.stringify(obj) });
  await ctx.route('https://outlook.cloud.microsoft/**', (r) => {
    const u = new URL(r.request().url());
    const h = r.request().headers();
    if (u.pathname.startsWith('/api/v2.0/me/messages/')) {
      api.log.push({ soort: 'bericht', auth: h.authorization, pad: u.pathname });
      return apiJson(r, { ConversationId: 'AAQk-gesprek_1', ParentFolderId: 'AQMk-map_1' });
    }
    if (u.pathname === '/api/beta/me/translateExchangeIds') {
      const b = JSON.parse(r.request().postData() || '{}');
      api.log.push({ soort: 'vertaal', bron: b.SourceIdType, doel: b.TargetIdType });
      return apiJson(r, { value: (b.InputIds || []).map((i) => ({ SourceId: i, TargetId: 'EWS-MAP' })) });
    }
    if (u.pathname === '/owa/service.svc') {
      let inhoud = null;
      try { inhoud = JSON.parse(decodeURIComponent(h['x-owa-urlpostdata'] || '')); } catch { /* geen inhoud */ }
      api.log.push({ soort: 'owa', actie: u.searchParams.get('action'), kopActie: h.action, auth: h.authorization,
        sessie: h['x-owa-sessionid'], trace: h.traceparent, inhoud });
      const klasse = api.fout ? 'Error' : 'Success';
      // Tellers (brug.js labelTellers): FindItem op Postvak IN met alleen Categories en ConversationId (gemeten 2026-12-16)
      if (u.searchParams.get('action') === 'FindItem') {
        const mails = [['LD', 'g1'], ['LD', 'g1'], ['LD', 'g2'], ['Project', 'g3'], [null, 'g4']];
        return apiJson(r, { Body: { ResponseMessages: { Items: [{ ResponseClass: 'Success', ResponseCode: 'NoError', RootFolder: {
          TotalItemsInView: mails.length, IncludesLastItemInRange: true,
          Items: mails.map(([c, g], i) => ({ ItemId: { Id: 'i' + i }, ConversationId: { Id: g }, ...(c ? { Categories: [c] } : {}) })) } }] } } });
      }
      return apiJson(r, { Body: { ResponseMessages: { Items: [{ ResponseClass: klasse, ResponseCode: api.fout ? 'ErrorAccessDenied' : 'NoError' }] } } });
    }
    // Tellers (brug.js labelTellers): berichten in Postvak IN met een categorie, alleen ConversationId (gemeten 2026-12-16)
    if (u.pathname === '/api/v2.0/me/mailfolders/inbox/messages') {
      const naam = (/eq '(.*)'\)$/.exec(u.searchParams.get('$filter') || '') || [])[1];
      const gesprekken = { LD: ['g1', 'g1', 'g2'], Project: ['g3'] }[naam] || [];
      api.log.push({ soort: 'teller', naam, auth: h.authorization, select: u.searchParams.get('$select') });
      return apiJson(r, { value: gesprekken.map((c) => ({ ConversationId: c })) });
    }
    return r.fulfill({ contentType: 'text/html', body: OUTLOOK });
  });

  // Nagebootste GitHub (openbare repo): main heeft versie 9.9.9.
  const gitHash = (t) => crypto.createHash('sha1').update(`blob ${Buffer.byteLength(t)}\0${t}`).digest('hex');
  const MAIN = { 'manifest.json': JSON.stringify({ name: 'Outlook RV', version: '9.9.9' }), 'modules/nieuw.js': '// nieuw', 'README.md': 'zelfde' };
  const ghVragen = [];
  const tekst = (r, t) => r.fulfill({ contentType: 'text/plain', body: t });
  await ctx.route('https://raw.githubusercontent.com/**', (r) => {
    const m = new URL(r.request().url()).pathname.match(/^\/apielotje\/Outlook-RV\/([^/]+)\/(.+)$/);
    ghVragen.push(`raw ${m?.[1]} ${m?.[2]}`);
    const t = m && MAIN[decodeURIComponent(m[2])];
    return t == null ? r.fulfill({ status: 404, body: '404' }) : tekst(r, t);
  });
  await ctx.route('https://api.github.com/**', (r) => {
    const pad = new URL(r.request().url()).pathname.replace('/repos/apielotje/Outlook-RV', '');
    ghVragen.push(`api ${pad}`);
    if (pad === '/commits/main') return tekst(r, 'sha-main');
    if (pad === '/git/trees/sha-main') return r.fulfill({ contentType: 'application/json',
      body: JSON.stringify({ truncated: false, tree: Object.entries(MAIN).map(([p, t]) => ({ path: p, type: 'blob', sha: gitHash(t) })) }) });
    return r.fulfill({ status: 404, body: '{}' });
  });

  let fouten = 0;
  const check = (ok, t) => { console.log(`${ok ? 'OK  ' : 'FOUT'} ${t}`); if (!ok) fouten++; };
  const wacht = (ms) => new Promise((r) => setTimeout(r, ms));

  // ---------- Welkomstpagina direct na installeren ----------
  const zoekWelkom = () => ctx.pages().find((p) => p.url().endsWith('/welkom.html'));
  for (let i = 0; i < 50 && !zoekWelkom(); i++) await wacht(100);
  const welkom = zoekWelkom();
  check(!!welkom, 'welkomstpagina opent vanzelf na installeren');
  if (welkom) {
    welkom.on('pageerror', (e) => check(false, `scriptfout op de welkomstpagina: ${e.message}`));
    await welkom.waitForLoadState();
    check(await welkom.locator('#kies').isVisible(), 'welkomstpagina toont de knop Map kiezen');
    await welkom.evaluate(async () => {
      const d = await (await navigator.storage.getDirectory()).getDirectoryHandle('Outlook-RV-main', { create: true });
      const w = await (await d.getFileHandle('manifest.json', { create: true })).createWritable();
      await w.write(JSON.stringify({ name: 'Outlook RV', version: '0.2.0' })); await w.close();
      await Welkom.gekozen(d);
    });
    check(await welkom.evaluate(() => document.body.classList.contains('klaar')), 'welkomstpagina: map gekozen');
    await welkom.close();
  }

  let [sw] = ctx.serviceWorkers();
  if (!sw) sw = await ctx.waitForEvent('serviceworker');
  const id = new URL(sw.url()).host;
  await sw.evaluate(() => chrome.storage.local.set({ gegevens: {
    todo: {
      prefix: 'todo', domein: 'voorbeeld.nl',
      borden: [{ id: 18, naam: 'Werk', lijsten: [{ id: 62, naam: 'Backlog' }] }],
      links: [{ titel: 'Inbox', email: 'todo+99-1@voorbeeld.nl' }],
    },
    // Oude opgeslagen focusSelectors: die mogen de mappenlijst en app-balk niet meer verbergen.
    focusSelectors: ['[data-app-section="NavigationPane"]', '#LeftRail'],
    templates: [
      { naam: 'Standaard', tekst: 'Beste {voornaam},\n\nBedankt voor je bericht.' },
      { naam: 'Naam', tekst: 'Hoi [naam],' },
    ],
  } }));

  // ---------- Outlook ----------
  const page = await ctx.newPage();
  page.on('pageerror', (e) => check(false, `scriptfout in de pagina: ${e.message}`));
  await page.goto('https://outlook.cloud.microsoft/mail/inbox/id/AAMk%3D');
  await page.locator('.owt-sec-todo').waitFor({ timeout: 5000 }).catch(() => {});

  check(!(await page.locator('[aria-label="Premium"]').isVisible()), 'opschonen: Premium verborgen');
  check(!(await page.locator('[aria-label="Viva Insights"]').isVisible()), 'opschonen: Viva Insights verborgen');
  check(!(await page.locator('[aria-label="Apps"]').isVisible()), 'opschonen: Apps verborgen');
  for (const naam of ['Beantwoorden', 'Allen beantwoorden', 'Doorsturen']) {
    const knop = page.locator(`[role="toolbar"][aria-label="Berichtacties"] [aria-label="${naam}"]`);
    const tekst = await knop.innerText();
    check(!tekst.includes(naam) && await knop.locator('svg, i[aria-hidden="true"]').first().isVisible(),
      `opschonen: ${naam} toont alleen het icoon`);
  }
  check(await page.locator('[role="toolbar"][aria-label="Berichtacties"] .owt-icoon-only').count() === 3,
    'opschonen: antwoordknoppen hebben de icoon-only klasse');
  check(await page.evaluate(() => document.getElementById('samenvat')?.classList.contains('owt-verborgen')),
    'opschonen: losse samenvat-knop verborgen');

  // RV-linttab staat standaard aan en heeft de globale knoppen
  check(await page.evaluate(() => document.documentElement.hasAttribute('data-owt-rv')), 'RV-tab staat standaard aan');
  check(await page.evaluate(() => {
    const tab = document.getElementById('owt-rv-tab');
    const bestand = document.getElementById('bestand');
    return !!tab && tab.parentElement?.id === 'tablist' && tab.getAttribute('aria-selected') === 'true'
      && !!(bestand.compareDocumentPosition(tab) & Node.DOCUMENT_POSITION_FOLLOWING);
  }), 'RV-tab staat na Bestand en is geselecteerd');
  check(await page.locator('#owt-rv-balk .owt-sec-focus').count() === 1, 'focus staat in de RV-balk');
  check(await page.locator('#owt-rv-balk .owt-sec-instellingen').count() === 1, '⚙ staat in de RV-balk');
  check(await page.evaluate(() => {
    const inst = document.querySelector('.owt-sec-instellingen')?.getBoundingClientRect();
    if (!inst) return false;
    return [...document.querySelectorAll('#owt-rv-balk > .owt-sec:not(.owt-sec-instellingen)')]
      .every((s) => s.getBoundingClientRect().left < inst.left);
  }), '⚙ staat als laatste in de RV-balk');
  check(await page.evaluate(() => getComputedStyle(document.getElementById('outerRibbonContainer')).visibility === 'hidden'),
    'RV-tab verbergt de native lintinhoud');
  check(await page.evaluate(() => {
    const start = [...document.querySelectorAll('#tablist .oltab')][0];
    const rv = document.getElementById('owt-rv-tab');
    return start.getAttribute('aria-selected') === 'true'          // Outlooks eigen stand blijft (anders geen streepje meer)
      && getComputedStyle(start, '::after').display === 'none'
      && getComputedStyle(start.querySelector('span')).fontWeight === '400'
      && Math.abs(rv.getBoundingClientRect().top - start.getBoundingClientRect().top) < 1;
  }), `native tabs lijken niet actief op de RV-tab, aria-selected ongemoeid, RV op één lijn met Start (${await page.evaluate(() => Math.round(document.getElementById('owt-rv-tab').getBoundingClientRect().top) + '/' + Math.round(document.querySelector('#tablist .oltab').getBoundingClientRect().top))})`);
  check(await page.locator('#owt-rv-balk .owt-sec-nieuw').count() === 1, 'Nieuw-knop staat in de RV-balk');
  check(await page.evaluate(() => document.querySelector('#owt-rv-balk > .owt-sec')?.classList.contains('owt-sec-nieuw')),
    'Nieuw staat helemaal links in de RV-balk');
  await page.click('.owt-sec-nieuw .owt-btn');
  check(await page.evaluate(() => window.nieuw === 1), 'Nieuw-knop klikt de native knop "Nieuwe e-mail" (gemeten naam)');
  await page.evaluate(() => { document.getElementById('opstellen').innerHTML = ''; });

  // To-Do-beheer naast ⚙
  check(await page.locator('#owt-rv-balk .owt-sec-todo-beheer').count() === 1, 'To-Do-beheer staat in de RV-balk');
  check(await page.evaluate(() => {
    const b = document.querySelector('.owt-sec-todo-beheer')?.getBoundingClientRect();
    const i = document.querySelector('.owt-sec-instellingen')?.getBoundingClientRect();
    return !!b && !!i && b.left < i.left;
  }), 'To-Do-beheer staat naast en vóór ⚙');
  check(await page.evaluate(async () => {
    const img = document.querySelector('.owt-sec-todo-beheer img');
    if (!img) return false;
    if (!img.complete) await new Promise((r) => { img.addEventListener('load', r, { once: true }); img.addEventListener('error', r, { once: true }); setTimeout(r, 1000); });
    return img.naturalWidth > 0 && img.src.includes('todo-32x32.png');
  }), 'To-Do-icoon uit img/ geladen');
  await page.click('.owt-sec-todo-beheer .owt-btn');
  check(await page.evaluate(() => {
    const m = document.querySelector('.owt-beheer:not([hidden])');
    return !!m && m.textContent.includes('Werk › Backlog') && m.textContent.includes('Inbox')
      && m.textContent.includes('todo+99-1@voorbeeld.nl');
  }), 'To-Do-beheer toont bestaande borden en eigen linkjes');
  await page.fill('.owt-beheer input[placeholder="Titel"]', 'Testlink');
  await page.fill('.owt-beheer input[placeholder="E-mailadres"]', 'todo+1-2@voorbeeld.nl');
  await page.click('.owt-beheer .owt-beheer-toevoegen');
  await page.waitForTimeout(400);
  check(await sw.evaluate(async () => {
    const { gegevens } = await chrome.storage.local.get('gegevens');
    return gegevens?.todo?.links?.some((l) => l.titel === 'Testlink' && l.email === 'todo+1-2@voorbeeld.nl');
  }), 'To-Do-linkje toevoegen met titel en e-mailadres');
  await page.click('.owt-sec-todo-beheer .owt-btn');
  await page.waitForTimeout(100);
  await page.click('.owt-beheer button[aria-label="Verwijder Testlink"]');
  await page.waitForTimeout(400);
  check(await sw.evaluate(async () => {
    const { gegevens } = await chrome.storage.local.get('gegevens');
    return !gegevens?.todo?.links?.some((l) => l.titel === 'Testlink');
  }), 'To-Do-linkje verwijderen');

  // Tabwissel: Start toont de native lintinhoud, RV weer de slanke balk
  await page.click('#tablist [role="tab"]:has-text("Start")');
  check(await page.evaluate(() => !document.documentElement.hasAttribute('data-owt-rv')), 'Start-tab zet RV uit');
  check(await page.evaluate(() => getComputedStyle(document.getElementById('outerRibbonContainer')).visibility !== 'hidden'),
    'native lintinhoud weer zichtbaar op Start');
  await page.click('#owt-rv-tab');
  check(await page.evaluate(() => document.documentElement.hasAttribute('data-owt-rv')), 'RV-tab weer aan');

  // Labels: bij het laden uit Favorieten (volgorde LD, SOB, Project; het menu heeft SOB, LD, Project), niet daarbuiten
  await page.evaluate(() => { window.__sobHtml = document.getElementById('folder-label-sob').outerHTML; });
  await page.waitForFunction(() => document.querySelector('.owt-kopbalk .owt-pil[data-naam="Project"]'), null, { timeout: 5000 }).catch(() => {});
  const favStaat = await page.evaluate(() => {
    const pillen = [...document.querySelectorAll('.owt-kopbalk .owt-pil')].map((b) => b.dataset.naam);
    return { pillen, ld: pillen.indexOf('LD'), sob: pillen.indexOf('SOB'), project: pillen.includes('Project'),
      buiten: pillen.includes('Buitenfavoriet'), herlaad: [...document.querySelectorAll('.owt-kopbalk button')].some((b) => b.textContent === '↻') };
  });
  check(favStaat.ld === 0 && favStaat.sob === 1 && favStaat.project && !favStaat.buiten && !favStaat.herlaad,
    `labels: uit Favorieten in die volgorde, niets van buiten Favorieten, geen ↻-knop (${favStaat.pillen.join(',')})`);
  const randStaat = await page.evaluate(() => {
    const sob = document.querySelector('.owt-pil[data-naam="SOB"]');
    const ld = document.querySelector('.owt-pil[data-naam="LD"]');
    return { sobGrijs: getComputedStyle(sob).borderTopColor, sobAan: sob.getAttribute('aria-pressed'),
      ldRand: getComputedStyle(ld).borderTopColor, ldAan: ld.getAttribute('aria-pressed') };
  });
  check(randStaat.sobAan === 'false' && /rgba?\(128, 128, 128, 0\.35\)|color\(srgb 0\.5\d* 0\.5\d* 0\.5\d* \/ 0\.35\)/.test(randStaat.sobGrijs)
    && randStaat.ldAan === 'true' && randStaat.ldRand !== randStaat.sobGrijs,
    `labels: niet-geselecteerd grijs, geselecteerd in labelkleur (SOB ${randStaat.sobGrijs}, LD ${randStaat.ldRand})`);
  // Klik op een label in Favorieten: zoeken op die categorie in de huidige map, niet de categoriemap van Outlook openen
  await page.click('#folder-label-sob > span');
  await page.waitForFunction(() => zoekLog.length > 0, null, { timeout: 3000 }).catch(() => {});
  const zoek = await page.evaluate(() => ({ log: zoekLog.join(';'), map: labelMapGeopend }));
  check(zoek.log === 'Huidige map|category:"SOB"' && zoek.map === 0,
    `labels: klik op label in Favorieten zoekt category:"…" in Huidige map, Outlook-map niet geopend (${zoek.log}, map=${zoek.map})`);
  check(await page.evaluate(() => window.bereikZicht === 'hidden' && !document.getElementById('owt-bereik-stil')),
    `labels: menu Zoekbereik onzichtbaar tijdens de keuze, daarna weer normaal (zichtbaarheid bij klik: ${await page.evaluate(() => window.bereikZicht)})`);
  await page.click('#folder-inbox > span');
  check(await page.evaluate(() => labelMapGeopend === 0 && zoekLog.length === 1), 'labels: klik op een gewone map blijft gewoon werken');
  // Slepen in Favorieten (Project boven LD) en een label weghalen (SOB): pillen volgen zonder herladen
  const pillenNa = async (fn, verwacht) => {
    await page.evaluate(fn);
    await page.waitForFunction((v) => [...document.querySelectorAll('.owt-kopbalk .owt-pil')].map((b) => b.dataset.naam).join(',') === v, verwacht, { timeout: 5000 }).catch(() => {});
    return page.evaluate(() => [...document.querySelectorAll('.owt-kopbalk .owt-pil')].map((b) => b.dataset.naam).join(','));
  };
  const naSlepen = await pillenNa(() => { const p = document.getElementById('folder-label-project'); document.getElementById('folder-label').before(p); }, 'Project,LD,SOB');
  check(naSlepen === 'Project,LD,SOB', `labels: na slepen in Favorieten nieuwe volgorde opgeslagen (${naSlepen})`);
  const naWeg = await pillenNa(() => document.getElementById('folder-label-sob').remove(), 'Project,LD');
  check(naWeg === 'Project,LD', `labels: label uit Favorieten verwijderd = pil weg (${naWeg})`);
  // Terug zoals het was, voor de tests hierna
  await pillenNa(() => {
    const sob = document.createElement('div'); sob.innerHTML = window.__sobHtml; document.getElementById('folder-label').after(sob.firstElementChild);
    document.getElementById('folder-label-sob').after(document.getElementById('folder-label-project'));
  }, 'LD,SOB,Project');
  check(await page.evaluate(() => document.querySelector('[aria-label="Lint"] [aria-label="Categoriseren"]').getAttribute('aria-expanded') === 'false'),
    'labels: menu Categoriseren daarna weer dicht');
  check(await page.locator('.owt-kopbalk .owt-pil').count() >= 3, `labels: pillen voor eigen labels én Outlook-categorieën (${await page.locator('.owt-kopbalk .owt-pil').allTextContents()})`);
  check(await page.evaluate(() => {
    const balk = document.querySelector('.owt-kopbalk');
    return balk?.previousElementSibling?.id === 'CONV_test_SUBJECT' && !!balk.querySelector('.owt-sec-labels');
  }), 'labels: in de kop naast het onderwerp');
  check(await page.locator('.owt-kopbalk .owt-sec-todo').count() === 1, 'To-Do staat naast de labels');
  check(await page.locator('.owt-kopbalk .owt-sec-deeplink').count() === 1, 'Deeplink staat naast de labels');
  check(await page.evaluate(() => !document.querySelector('.owt-mailbalk') && !document.getElementById('owt-lijstbalk')),
    'geen losse balken boven de mail of berichtenlijst meer');
  check(await page.evaluate(() => {
    const native = document.querySelector('#kop > div:has(> [id^="fui-InteractionTag-"])');
    const ld = document.querySelector('.owt-pil[data-naam="LD"]');
    const sob = document.querySelector('.owt-pil[data-naam="SOB"]');
    return getComputedStyle(native).display === 'none' && ld.getAttribute('aria-pressed') === 'true'
      && getComputedStyle(ld).backgroundColor === 'rgb(34, 51, 11)' && sob.getAttribute('aria-pressed') === 'false';
  }), 'labels: native pillen verborgen; LD gekleurd in Outlook-kleur, SOB grijs');

  // Geen dubbele balken na wijzigingen in de pagina
  await page.evaluate(() => document.body.append(document.createElement('div')));
  await page.waitForTimeout(400);
  check(await page.locator('.owt-sec-todo').count() === 1 && await page.locator('#owt-rv-balk .owt-sec-focus').count() === 1, 'geen duplicaten na een DOM-wijziging');

  // Mail in een nieuw venster (about:blank, door Outlook gevuld): ook daar labels, To-Do, deeplink en opschonen
  // (match_origin_as_fallback), maar geen RV-balk (geen lint-tabs)
  const mailVensterBeloofd = page.waitForEvent('popup', { timeout: 5000 }).catch(() => null);
  await page.evaluate(() => window.openLosVenster());
  const mailVenster = await mailVensterBeloofd;
  if (mailVenster) await mailVenster.waitForFunction(() => document.querySelector('.owt-kopbalk .owt-sec-todo') && document.querySelector('.owt-kopbalk .owt-pil'), null, { timeout: 5000 }).catch(() => {});
  const losStaat = mailVenster ? await mailVenster.evaluate(() => ({
    pillen: document.querySelectorAll('.owt-kopbalk .owt-pil').length,
    todo: !!document.querySelector('.owt-kopbalk .owt-sec-todo'), deeplink: !!document.querySelector('.owt-kopbalk .owt-sec-deeplink'),
    samenvat: getComputedStyle(document.getElementById('samenvat')).display,
    beantwoorden: document.querySelector('[aria-label="Beantwoorden"]').innerText.trim(),
    rvBalk: !!document.getElementById('owt-rv-balk'),
  })) : null;
  check(!!losStaat && losStaat.pillen >= 3 && losStaat.todo && losStaat.deeplink && losStaat.samenvat === 'none'
    && !losStaat.beantwoorden.includes('Beantwoorden') && !losStaat.rvBalk,
    `mail in nieuw venster: labels, To-Do en deeplink in de kop, opschonen werkt, geen RV-balk (${JSON.stringify(losStaat)})`);
  if (mailVenster) await mailVenster.close();
  await page.bringToFront();

  // Templates in een vers doorstuurvenster
  await page.click('[role="toolbar"][aria-label="Berichtacties"] [aria-label="Doorsturen"]');
  await page.locator('#opstellen [aria-label="Berichttekst"]').waitFor({ timeout: 3000 }).catch(() => {});
  await page.waitForTimeout(300);
  check(await page.locator('.owt-templatebalk, .owt-template-select').count() === 0, 'geen keuzelijst boven het berichtveld (rechtermuisknop/RV-knop)');
  await page.click('.owt-sec-templates .owt-btn');
  await page.click('.owt-modal .owt-modal-item:has-text("Standaard")');
  await page.waitForTimeout(200);
  const body = await page.locator('#opstellen [aria-label="Berichttekst"]').innerHTML();
  check(body.startsWith('Beste Jan,') && body.includes('<p>citaat</p>'), `template ingevuld met voornaam, citaat blijft (${body.slice(0, 30)}…)`);

  // Templates vanuit de RV-balk: modal, [naam] wordt de ontvanger
  check(await page.evaluate(() => { const b = document.querySelector('#owt-rv-balk .owt-sec-templates .owt-btn'); return !!b && !!b.querySelector('svg') && /Templates/.test(b.textContent); }), 'Templates-knop staat met icoon én tekst in de RV-balk');
  await page.click('.owt-sec-templates .owt-btn');
  check(await page.evaluate(() => !!document.querySelector('.owt-modal')), 'Templates: modal opent');
  await page.click('.owt-modal .owt-modal-item:has-text("Naam")');
  await page.waitForTimeout(200);
  const body2 = await page.locator('#opstellen [aria-label="Berichttekst"]').innerHTML();
  check(body2.startsWith('Hoi Jan de Vries,'), `Templates: [naam] wordt de geadresseerde (${body2.slice(0, 30)}…)`);
  check(await page.evaluate(() => !document.querySelector('.owt-modal')), 'Templates: modal sluit na kiezen');

  // Templates zonder open opstelvenster: de modal start zelf een nieuw bericht via de knop "Nieuwe e-mail" (0.15.0;
  // tot 0.14.3 zocht templates.js alleen "Nieuw", die knop bestaat niet meer)
  await page.evaluate(() => { document.getElementById('opstellen').innerHTML = ''; window.nieuw = 0; });
  await page.click('.owt-sec-templates .owt-btn');
  await page.click('.owt-modal .owt-modal-item:has-text("Standaard")');
  await page.waitForFunction(() => document.querySelector('#opstellen [aria-label="Berichttekst"]')?.textContent.includes('Bedankt'), null, { timeout: 4000 }).catch(() => {});
  const bodyNieuw = await page.evaluate(() => ({ nieuw: window.nieuw, tekst: document.querySelector('#opstellen [aria-label="Berichttekst"]')?.textContent || '' }));
  check(bodyNieuw.nieuw === 1 && bodyNieuw.tekst.includes('Bedankt voor je bericht'),
    `Templates zonder opstelvenster: nieuw bericht via "Nieuwe e-mail" en template erin (nieuw=${bodyNieuw.nieuw}, ${bodyNieuw.tekst.slice(0, 30)}…)`);
  await page.click('[role="toolbar"][aria-label="Berichtacties"] [aria-label="Doorsturen"]');   // weer een doorstuurvenster voor de tests hierna
  await page.locator('#opstellen [aria-label="Berichttekst"]').waitFor({ timeout: 3000 }).catch(() => {});

  // Templatebeheer in de modal: aanmaken, bewerken, verwijderen (opgeslagen in chrome.storage.local)
  await page.click('.owt-sec-templates .owt-btn');
  await page.click('.owt-modal-nieuw');
  await page.fill('.owt-modal input[aria-label="Naam"]', 'Test');
  await page.fill('.owt-modal textarea', 'Groet {voornaam}');
  await page.click('.owt-modal-opslaan');
  await page.waitForTimeout(200);
  await page.click('.owt-modal [aria-label="Bewerk Test"]');
  await page.fill('.owt-modal input[aria-label="Naam"]', 'Test2');
  await page.click('.owt-modal-opslaan');
  await page.waitForTimeout(200);
  let opgeslagen = await sw.evaluate(async () => (await chrome.storage.local.get('gegevens')).gegevens.templates);
  check(opgeslagen.length === 3 && opgeslagen[2].naam === 'Test2' && opgeslagen[2].tekst === 'Groet {voornaam}',
    `templatebeheer: aanmaken en bewerken opgeslagen (${opgeslagen.map((t) => t.naam).join(', ')})`);
  page.once('dialog', (d) => d.accept());
  await page.click('.owt-modal [aria-label="Verwijder Test2"]');
  await page.waitForTimeout(200);
  opgeslagen = await sw.evaluate(async () => (await chrome.storage.local.get('gegevens')).gegevens.templates);
  check(opgeslagen.length === 2 && await page.locator('.owt-modal [aria-label="Verwijder Test2"]').count() === 0, 'templatebeheer: verwijderen');
  await page.keyboard.press('Escape');

  // Rechtermuisknop > Template plakken: menu-items in de achtergrond, plakken op de plek van de cursor
  check(await sw.evaluate(() => new Promise((ok) => chrome.contextMenus.update('owt-template-1', {}, () => ok(!chrome.runtime.lastError)))),
    'rechtermuisknop: menu "Template plakken" met de templates bestaat');
  await page.evaluate(() => {
    const v = document.querySelector('#opstellen [aria-label="Berichttekst"]');
    v.innerHTML = '<p>voor|na</p>';
    const t = v.querySelector('p').firstChild; const r = document.createRange(); r.setStart(t, 5); r.collapse(true);
    v.focus(); getSelection().removeAllRanges(); getSelection().addRange(r);
  });
  await sw.evaluate(async () => {
    const { outlookTabs = [] } = await chrome.storage.local.get('outlookTabs'); const tab = { id: outlookTabs[outlookTabs.length - 1] };
    await chrome.tabs.sendMessage(tab.id, { type: 'template-plakken', index: 1 });
  });
  await page.waitForTimeout(200);
  const body3 = await page.locator('#opstellen [aria-label="Berichttekst"]').innerText();
  check(body3.includes('voor|Hoi Jan de Vries,na'), `rechtermuisknop: template geplakt op de cursor (${body3.slice(0, 40)}…)`);

  // RV-tab en RV-balk in Outlooks eigen opmaak (gemeten): tab 27px met streepje onder, knoppen 32px met SVG-icoon
  check(await page.evaluate(() => {
    const tab = document.getElementById('owt-rv-tab');
    const na = getComputedStyle(tab, '::after');
    const knoppen = [...document.querySelectorAll('#owt-rv-balk .owt-btn')];
    const tekst = knoppen.map((b) => b.textContent).join('');
    return tab.getBoundingClientRect().height === 27 && na.height === '2px' && na.content !== 'none'
      && knoppen.length >= 4 && knoppen.every((b) => b.getBoundingClientRect().height === 32 && b.querySelector('svg, img'))
      && !/[✎◧⚙]/.test(tekst) && getComputedStyle(knoppen.find((b) => b.classList.contains('owt-icoon-knop') && b.querySelector('svg'))).width === '32px';
  }), `RV-tab 27px met streepje, balkknoppen 32px met icoon, zonder tekentjes (${await page.evaluate(() => [...document.querySelectorAll('#owt-rv-balk .owt-btn')].map((b) => Math.round(b.getBoundingClientRect().height) + (b.querySelector('svg, img') ? 'i' : '-') + b.closest('.owt-sec').className.replace('owt-sec owt-sec-', ':')).join(','))})`);

  // Outlooks eigen rechtsklikmenu: "Template plakken" erin, lijst ernaast, plakken op de plek van de rechtsklik
  await page.evaluate(() => { document.querySelector('#opstellen [aria-label="Berichttekst"]').innerHTML = '<p>aaaa bbbb</p>'; });
  const p = page.locator('#opstellen [aria-label="Berichttekst"] p');
  const pb = await p.boundingBox();
  await page.mouse.click(pb.x + 2, pb.y + pb.height / 2, { button: 'right' });
  await page.locator('#olmenu .owt-template-plak').waitFor({ timeout: 2000 }).catch(() => {});
  check(await page.evaluate(() => { const i = document.querySelector('#olmenu .owt-template-plak'); const sp = i?.querySelectorAll(':scope > span'); return !!i && sp[1]?.textContent.trim() === 'Template plakken' && !!i.querySelector('svg') && i.getAttribute('aria-haspopup') === 'menu' && sp.length === 3 && i.previousElementSibling?.getAttribute('aria-label') === 'Plakken'; }),
    'Outlook-rechtsklikmenu: "Template plakken" met icoon en pijltje (zoals Plakopties) onder Plakken');
  await page.hover('#olmenu .owt-template-plak');
  await page.waitForTimeout(200);
  check(await page.evaluate(() => { const s = document.querySelector('.owt-template-sub'); const i = document.querySelector('#olmenu .owt-template-plak').getBoundingClientRect(); const r = s?.getBoundingClientRect(); return !!s && !document.getElementById('olmenu').contains(s) && s.querySelectorAll('[role="menu"] [role="group"] .owt-template-keuze').length === 2 && Math.abs(r.left - i.right) < 2 && getComputedStyle(s).backgroundColor === 'rgb(51, 51, 51)'; }),
    'Outlook-rechtsklikmenu: hover toont submenu met de templates rechts ernaast, in Outlooks opmaak');
  await page.hover('#olmenu [aria-label="Plakken"]');
  await page.waitForTimeout(200);
  check(await page.locator('.owt-template-sub').count() === 0, 'Outlook-rechtsklikmenu: submenu dicht bij een ander item');
  await page.hover('#olmenu .owt-template-plak');
  await page.waitForTimeout(200);
  await page.click('.owt-template-sub .owt-template-keuze[aria-label="Naam"]');
  await page.waitForTimeout(400);
  const body4 = await page.locator('#opstellen [aria-label="Berichttekst"]').innerText();
  check(/^a{0,2}Hoi Jan de Vries,/.test(body4) && body4.includes('bbbb') && (await page.locator('.owt-template-sub, #olmenu').count()) === 0,
    `Outlook-rechtsklikmenu: kiezen plakt op de plek van de rechtsklik en sluit alles (${body4.slice(0, 40)}…)`);

  // To-Do router: kiest een lijst, vult Aan + deeplink/labels, verstuurt en archiveert
  await page.click('.owt-sec-todo .owt-btn');
  await page.click('.owt-menu-item:has-text("Backlog")');
  await page.waitForFunction(() => window.verzonden === 1 && window.gearchiveerd === 1, null, { timeout: 10000 }).catch(() => {});
  check(await page.evaluate(() => window.verstuurdAan.includes('todo+18-62@voorbeeld.nl')
    && !window.verstuurdAan.includes(';')), 'To-Do: adres in Aan zonder ;');
  check(await page.evaluate(() => window.aanEnter >= 1 && window.vroegeEnter === 0),
    `To-Do: ontvanger met Enter bevestigd pas nadat Outlook de suggesties toonde (Enter ${await page.evaluate(() => window.aanEnter)}, te vroeg ${await page.evaluate(() => window.vroegeEnter)})`);
  check(await page.evaluate(() => window.verstuurdBody.includes('Deeplink:')
    && window.verstuurdBody.includes('/mail/deeplink/read/AAMk%3D')), 'To-Do: deeplink in de body');
  check(await page.evaluate(() => window.verstuurdBody.includes('Labels: [')
    && window.verstuurdBody.includes('LD') && window.verstuurdBody.includes('HR')),
  'To-Do: labels uit de mail in de body (ook HR dat nog niet in de lijst stond)');
  check(await page.evaluate(() => window.verzonden === 1), 'To-Do: mail direct verzonden');
  check(await page.evaluate(() => window.gearchiveerd === 1), 'To-Do: originele mail daarna gearchiveerd');
  check(await page.evaluate(() => /gearchiveerd/.test(document.getElementById('owt-toast')?.textContent || '')
    && !document.getElementById('owt-toast').classList.contains('owt-toast-fout')),
  `To-Do: melding "verzonden en gearchiveerd" pas na bevestiging (${await page.evaluate(() => document.getElementById('owt-toast')?.textContent)})`);

  // To-Do: kiest de autocomplete een ander contact, dan wordt er NIETS verstuurd of gearchiveerd, met foutcode
  await page.evaluate(() => { history.replaceState({}, '', '/mail/inbox/id/AAMk%3D'); window.autocomplete = 'iemand@anders.nl'; });
  await page.click('.owt-sec-todo .owt-btn');
  await page.click('.owt-menu-item:has-text("Backlog")');
  await page.waitForFunction(() => /TODO-ONTVANGER/.test(document.getElementById('owt-toast')?.textContent || ''), null, { timeout: 8000 }).catch(() => {});
  const verkeerd = await page.evaluate(() => ({ verzonden: window.verzonden, gearchiveerd: window.gearchiveerd, melding: document.getElementById('owt-toast')?.textContent,
    fout: document.getElementById('owt-toast')?.classList.contains('owt-toast-fout') }));
  check(verkeerd.verzonden === 1 && verkeerd.gearchiveerd === 1 && /\[TODO-ONTVANGER\]/.test(verkeerd.melding) && verkeerd.fout,
    `To-Do: andere ontvanger door autocomplete = niet verzonden, niet gearchiveerd, melding met code (${JSON.stringify(verkeerd)})`);
  const logRegel = await sw.evaluate(async () => (await chrome.storage.local.get('owtLog')).owtLog?.find((l) => l.code === 'TODO-ONTVANGER'));
  check(!!logRegel && logRegel.module === 'todo' && logRegel.anders === 1 && !JSON.stringify(logRegel).includes('@') && !JSON.stringify(logRegel).includes('AAMk'),
    `To-Do: fout in het logboek, zonder adressen of ID's (${JSON.stringify(logRegel)})`);
  await page.evaluate(() => { window.autocomplete = null; document.getElementById('opstellen').innerHTML = ''; });

  // Labelen via native Categoriseren (menu blijft onzichtbaar voor de gebruiker)
  // Klik en meet in één keer: het labelen zelf loopt asynchroon, de kleur moet er al direct zijn
  check(await page.evaluate(() => {
    const pil = document.querySelector('.owt-pil[data-naam="SOB"]');
    pil.click();
    return pil.getAttribute('aria-pressed') === 'true' && !opMail.has('SOB');
  }), 'label: pil kleurt meteen, nog voordat Outlook de kop bijwerkt');
  await page.waitForTimeout(1200);
  check(await page.evaluate(() => geklikt.some((k) => k.naam === 'SOB' && k.verborgen)),
    'label: categorie SOB aangeklikt terwijl menu en omlijsting onzichtbaar bleven');
  check(await page.evaluate(() => document.querySelector('[aria-label="Lint"] [aria-label="Categoriseren"]').getAttribute('aria-expanded') === 'false'
      && !document.getElementById('owt-label-stil')),
    'label: menu daarna dicht (Outlook laat het zelf open) en weer gewoon zichtbaar te maken');
  check(await page.evaluate(() => opMail.has('SOB') && document.querySelector('.owt-pil[data-naam="SOB"]').getAttribute('aria-pressed') === 'true'),
    'label: SOB staat op de mail en de pil blijft gekleurd');

  // Meer labels: snel achter elkaar klikken (het dichte menu staat dan al in de DOM); geen klik mag wegvallen
  await page.evaluate(() => { geklikt.length = 0; });
  await page.click('.owt-pil[data-naam="Project"]');
  await page.click('.owt-pil[data-naam="LD"]');
  await page.waitForTimeout(1800);
  check(await page.evaluate(() => geklikt.map((k) => k.naam).join(',') === 'Project,LD'),
    `label: twee labels snel achter elkaar komen allebei aan (${await page.evaluate(() => geklikt.map((k) => k.naam).join(','))})`);
  check(await page.evaluate(() => opMail.has('Project') && !opMail.has('LD')
      && document.querySelector('.owt-pil[data-naam="Project"]').getAttribute('aria-pressed') === 'true'
      && document.querySelector('.owt-pil[data-naam="LD"]').getAttribute('aria-pressed') === 'false'),
    'label: Project erop, LD eraf (gekleurd = erop, grijs = eraf)');
  check(await page.evaluate(() => document.querySelector('[aria-label="Lint"] [aria-label="Categoriseren"]').getAttribute('aria-expanded') === 'false'
      && !document.getElementById('owt-label-stil')), 'label: menu na meerdere labels dicht');

  // Labels gaan bewust via het menu, niet via brug.js (via de server toonde de berichtenlijst het label pas na
  // seconden; 0.14.3). Ook als de brug al een sessie heeft gezien.
  await page.evaluate(() => Promise.all([
    fetch('/api/beta/me/translateExchangeIds', { method: 'POST', headers: { authorization: 'Bearer nep', 'content-type': 'application/json' }, body: '{}' }),
    fetch('/owa/service.svc?action=FindCategoryDetails&app=Mail', { method: 'POST', headers: { authorization: 'Bearer nep', action: 'FindCategoryDetails', 'x-owa-sessionid': 's1' } }),
  ]));
  // Eerste REST-sessie gezien: de tellers komen meteen (event owt-brug-sessie), niet pas na de 10 s-herhaling.
  const t0 = Date.now();
  await page.waitForFunction(() => document.getElementById('folder-label')?.getAttribute('data-owt-teller') === '2', null, { timeout: 5000 }).catch(() => {});
  const tellerMs = Date.now() - t0;
  check(tellerMs < 1500, `tellers: meteen geteld zodra de brug een sessie ziet (event owt-brug-sessie) (${tellerMs} ms)`);
  const eersteTellerVragen = api.log.filter((x) => x.soort === 'teller' || x.actie === 'FindItem');
  api.log.length = 0;
  await page.evaluate(() => { geklikt.length = 0; });
  await page.click('.owt-pil[data-naam="LD"]');
  await page.waitForTimeout(1500);
  check(await page.evaluate(() => geklikt.some((k) => k.naam === 'LD' && k.verborgen) && opMail.has('LD'))
      && !api.log.some((l) => l.actie === 'ApplyConversationAction'),
    `label: via het (onzichtbare) menu, niet via de server (server-verzoeken: ${api.log.map((l) => l.actie || l.soort).join(',') || 'geen'})`);
  // De brug zelf antwoordt op eigen events (geen window.postMessage; Outlook leest die met JSON.parse)
  const brugAntwoord = await page.evaluate(() => new Promise((klaar) => {
    document.addEventListener('owt-api-antwoord', (e) => klaar(JSON.parse(e.detail)), { once: true });
    document.dispatchEvent(new CustomEvent('owt-api', { detail: JSON.stringify({ id: 't1', soort: 'bestaatniet' }) }));
    setTimeout(() => klaar(null), 2000);
  }));
  check(brugAntwoord?.id === 't1' && brugAntwoord.ok === false && /onbekend/.test(brugAntwoord.fout),
    `brug: antwoordt via eigen event (${JSON.stringify(brugAntwoord)})`);

  // ---------- Tellers: gesprekken per label in Favorieten, rood Postvak IN boven 30, opruimmelding ----------
  {
    await page.waitForFunction(() => document.getElementById('folder-label')?.getAttribute('data-owt-teller') === '2', null, { timeout: 15000 }).catch(() => {});
    const t = await page.evaluate(() => {
      const l = document.getElementById('folder-label');
      const na = getComputedStyle(l, '::after');
      return { ld: l.getAttribute('data-owt-teller'), sob: document.getElementById('folder-label-sob').getAttribute('data-owt-teller'),
        project: document.getElementById('folder-label-project').getAttribute('data-owt-teller'), inhoud: na.content, kleur: na.color };
    });
    const isTel = (x) => x.soort === 'teller' || x.actie === 'FindItem';
    const vragen = [...eersteTellerVragen, ...api.log.filter(isTel)];
    const velden = (x) => (x.inhoud?.Body?.ItemShape?.AdditionalProperties || []).map((v) => v.FieldURI).join(',');
    check(t.ld === '2' && t.sob === null && t.project === '1' && t.inhoud === '"2"'
      && vragen.length > 0 && vragen.every((x) => x.actie === 'FindItem' && x.inhoud?.Body?.ItemShape?.BaseShape === 'IdOnly'
        && velden(x) === 'item:Categories,item:ConversationId' && x.inhoud?.Body?.ParentFolderIds?.[0]?.Id === 'inbox' && x.auth === 'Bearer nep'),
      `tellers: gesprekken per label naast Favorieten via één FindItem (LD 3 mails = 2 gesprekken, SOB 0 = niets; ${JSON.stringify(t)}, ${vragen.length} vragen, ${vragen.map(velden)[0]})`);
    // Outlook tekent een label opnieuw (hover): het getal komt terug
    await page.evaluate(() => { const l = document.getElementById('folder-label'); l.replaceWith(l.cloneNode(true)); document.getElementById('folder-label').removeAttribute('data-owt-teller'); });
    await page.waitForFunction(() => document.getElementById('folder-label').getAttribute('data-owt-teller') === '2', null, { timeout: 3000 }).catch(() => {});
    check(await page.evaluate(() => document.getElementById('folder-label').getAttribute('data-owt-teller')) === '2', 'tellers: getal komt terug na opnieuw tekenen');
    // Label op de open mail gezet: binnen een paar seconden opnieuw tellen (zonder URL-wissel)
    {
      const tel = () => api.log.filter((x) => x.soort === 'teller' || x.actie === 'FindItem').length;
      const n0 = tel();
      await page.locator('.owt-kopbalk .owt-pil', { hasText: 'SOB' }).first().click();
      for (let i = 0; i < 40 && tel() === n0; i++) await wacht(100);
      const n1 = tel();
      check(n1 > n0, `tellers: na labelen opnieuw geteld zonder URL-wissel (${n0} -> ${n1} vragen)`);
      await page.locator('.owt-kopbalk .owt-pil', { hasText: 'SOB' }).first().click();   // terugzetten
      await wacht(600);
    }
    const rechtsVoor = await page.evaluate(() => getComputedStyle(document.getElementById('folder-label'), '::after').right);
    await page.hover('#folder-label');
    const rechtsHover = await page.evaluate(() => getComputedStyle(document.getElementById('folder-label'), '::after').right);
    await page.mouse.move(800, 600);
    check(rechtsVoor === '12px' && rechtsHover === '44px', `tellers: bij hover schuift het getal links van de knop "…" (${rechtsVoor} -> ${rechtsHover})`);

    const rood = () => page.evaluate(() => getComputedStyle(document.getElementById('inbox-getal')).color);
    const voor = await rood();
    await page.evaluate(() => { const i = document.getElementById('folder-inbox'); i.title = 'Postvak IN - 52 items (0 ongelezen)'; document.getElementById('inbox-getal').textContent = '[52]'; });
    await page.waitForSelector('#owt-opruim', { timeout: 3000 }).catch(() => {});
    const na = await rood();
    const melding = await page.evaluate(() => document.getElementById('owt-opruim')?.innerText || '');
    check(voor !== 'rgb(224, 85, 85)' && na === 'rgb(224, 85, 85)' && melding.split('\n').filter(Boolean).length >= 3 && /\d/.test(melding) && !/\{/.test(melding),
      `tellers: Postvak IN boven 30 rood met opruimmelding (kleur ${voor} -> ${na}; "${melding.replace(/\n/g, ' / ')}")`);
    await page.click('#owt-opruim .owt-opruim-knop');
    await page.evaluate(() => { document.getElementById('folder-inbox').title = 'Postvak IN - 53 items (0 ongelezen)'; });
    await wacht(500);
    check(await page.locator('#owt-opruim').count() === 0, 'tellers: melding sluit met de knop en komt niet meteen terug');
    await page.evaluate(() => { const i = document.getElementById('folder-inbox'); i.title = 'Postvak IN - 12 items (0 ongelezen)'; document.getElementById('inbox-getal').textContent = '[12]'; });
    await wacht(300);
    check(await rood() === voor, 'tellers: onder 30 weer de gewone kleur');

    // Instellingen staan in het zijpaneel (wens gebruiker), niet in de RV-balk
    check(await page.locator('#owt-rv-balk .owt-sec-teller, .owt-inbox-knop').count() === 0, 'inbox-instellingen: geen knop in de RV-balk');
  }

  // Focus-modus: smaller met alleen iconen, account verborgen
  await page.click('.owt-sec-focus .owt-btn');
  await page.waitForTimeout(300);
  check(await page.evaluate(() => {
    const l = document.getElementById('folder-label');
    const inbox = document.getElementById('folder-inbox');
    const x = (n) => Math.round(n.getBoundingClientRect().x);
    const labelIcoon = l.querySelector('[data-icon-name="TagIconBundle"]');
    const naam = l.querySelector(':scope > span');
    const inboxNaam = inbox.querySelector(':scope > span');
    return naam.innerText.trim() === 'LD' && naam.getClientRects().length > 0
      && labelIcoon.getBoundingClientRect().width > 0
      && x(labelIcoon) === x(inbox.querySelector('i'))
      && inboxNaam.innerText.includes('Postvak IN') && inboxNaam.getClientRects().length > 0
      && getComputedStyle(document.getElementById('afspraak')).display === 'none';
  }), 'focus-modus: labels én mappen met icoon + naam, alles links gelijk; afspraak rechtsboven weg');
  check(await page.evaluate(() => getComputedStyle(document.getElementById('TopBar')).display === 'none'
    && document.getElementById('owt-rv-balk').getBoundingClientRect().height > 20
    && document.querySelector('.owt-sec-focus .owt-btn').getBoundingClientRect().width > 0
    && document.getElementById('owt-rv-balk').getBoundingClientRect().top - document.getElementById('RibbonRoot').getBoundingClientRect().top >= 8),
    `focus-modus op de RV-tab: tabrij (#TopBar) weg, RV-balk met Focus-knop zichtbaar, 8px ruimte boven (${await page.evaluate(() => [getComputedStyle(document.getElementById('TopBar')).display, Math.round(document.getElementById('owt-rv-balk').getBoundingClientRect().height), Math.round(document.getElementById('owt-rv-balk').getBoundingClientRect().top - document.getElementById('RibbonRoot').getBoundingClientRect().top)].join('|'))})`);
  // Outlook tekent een map bij hover opnieuw: het resultaat mag daar niet van afhangen
  await page.evaluate(() => { const l = document.getElementById('folder-label'); l.outerHTML = l.outerHTML; });
  await page.waitForTimeout(300);
  check(await page.evaluate(() => {
    const l = document.getElementById('folder-label');
    return l.querySelector(':scope > span').getClientRects().length > 0
      && l.querySelector('[data-icon-name="TagIconBundle"]').getBoundingClientRect().width > 0;
  }), 'focus-modus: na opnieuw tekenen (hover) blijven icoon en naam van het label staan');
  check(await page.evaluate(() => {
    const nav = document.querySelector('[data-app-section="NavigationPane"]');
    const regio = nav.parentElement.getBoundingClientRect();
    const inbox = document.getElementById('folder-inbox');
    const icoon = inbox.querySelector('i');
    return regio.width >= 190 && regio.width <= 210 && nav.getBoundingClientRect().height > 200
      && inbox.querySelector(':scope > span').innerText.includes('Postvak IN')
      && inbox.querySelector(':scope > span').getClientRects().length > 0
      && icoon.getBoundingClientRect().width > 0 && icoon.textContent === '\uf282'
      && getComputedStyle(document.getElementById('account')).display === 'none'
      && document.getElementById('alle-inbox').getClientRects().length === 0
      && document.getElementById('alle-archief').getClientRects().length === 0
      && getComputedStyle(document.getElementById('LeftRail')).display === 'none'
      && getComputedStyle(document.getElementById('kop-favorieten')).display === 'none';
  }), `focus-modus: mappenkolom 200px (op de ouder), volle hoogte, icoon + naam zichtbaar; account, app-balk en kopregel Favorieten weg (${await page.evaluate(() => { const nav = document.querySelector('[data-app-section="NavigationPane"]'); const inbox = document.getElementById('folder-inbox'); const i = inbox.querySelector('i'); return [Math.round(nav.parentElement.getBoundingClientRect().width), Math.round(nav.getBoundingClientRect().height), JSON.stringify(inbox.querySelector(':scope > span').innerText), Math.round(i.getBoundingClientRect().width), i.textContent.charCodeAt(0).toString(16), getComputedStyle(document.getElementById('account')).display, getComputedStyle(document.getElementById('LeftRail')).display].join('|'); })})`);
  await page.keyboard.press('Alt+Shift+F');
  check(await page.evaluate(() => getComputedStyle(document.getElementById('TopBar')).display !== 'none'
    && document.getElementById('owt-rv-tab').getBoundingClientRect().height > 0), 'focus-modus uit: tabrij met RV-tab weer zichtbaar');
  check(await page.evaluate(() => {
    const nav = document.querySelector('[data-app-section="NavigationPane"]');
    return !!nav && nav.parentElement.getBoundingClientRect().width > 200
      && document.getElementById('folder-inbox').innerText.includes('Postvak IN')
      && document.getElementById('account').innerText.includes('@')
      && document.getElementById('alle-inbox').getClientRects().length > 0
      && document.getElementById('alle-archief').getClientRects().length > 0;
  }), 'Alt+Shift+F zet hem weer uit');

  // Deeplink
  await page.evaluate(() => history.replaceState({}, '', '/mail/inbox/id/AAMk%3D'));
  await page.click('.owt-sec-deeplink .owt-btn');
  await page.waitForTimeout(200);
  check((await page.evaluate(() => navigator.clipboard.readText())) === 'https://outlook.cloud.microsoft/mail/deeplink/read/AAMk%3D', 'deeplink gekopieerd');

  // Zonder deeplink (geen /id/ in de URL) mag er nog steeds verstuurd worden, maar niet gearchiveerd
  await page.evaluate(() => history.replaceState({}, '', '/mail/inbox'));
  await page.click('.owt-sec-todo .owt-btn');
  await page.click('.owt-menu-item:has-text("Inbox")');
  await page.waitForFunction(() => window.verzonden === 2, null, { timeout: 10000 }).catch(() => {});
  check(await page.evaluate(() => window.verzonden === 2), 'To-Do zonder deeplink: mail toch verzonden');
  check(await page.evaluate(() => !window.verstuurdBody.includes('Deeplink:') && window.verstuurdBody.includes('Labels: [')),
    'To-Do zonder deeplink: labels wel meegestuurd');
  check(await page.evaluate(() => window.gearchiveerd === 1), 'To-Do zonder deeplink: niets gearchiveerd');

  // Modules uitzetten (zoals het zijpaneel doet)
  await sw.evaluate(() => chrome.storage.sync.set({ todo: false, opschonen: false }));
  await page.waitForTimeout(400);
  check(await page.locator('.owt-sec-todo').count() === 0, 'To-Do uit: menu weg');
  check(await page.evaluate(() => getComputedStyle(document.querySelector('[aria-label="Premium"]')).display !== 'none'),
    'opschonen uit: Premium niet meer door de extensie verborgen');
  check(await page.evaluate(() => !document.getElementById('samenvat').classList.contains('owt-verborgen')),
    'opschonen uit: samenvat-knop niet meer verborgen');
  check((await page.locator('[role="toolbar"][aria-label="Berichtacties"] [aria-label="Beantwoorden"]').innerText()).includes('Beantwoorden'), 'opschonen uit: knopteksten weer zichtbaar');
  await sw.evaluate(() => chrome.storage.sync.set({ todo: true, opschonen: true }));
  await page.waitForTimeout(400);
  check(await page.locator('.owt-sec-todo').count() === 1, 'To-Do weer aan: menu terug');
  check(await page.evaluate(() => document.getElementById('samenvat').classList.contains('owt-verborgen')),
    'opschonen weer aan: samenvat-knop weer verborgen');
  check(!(await page.locator('[role="toolbar"][aria-label="Berichtacties"] [aria-label="Beantwoorden"]').innerText()).includes('Beantwoorden'), 'opschonen weer aan: weer icoon-only');

  // Klik op ⚙: zijpaneel, of als Chrome dat weigert het paneel als tabblad
  const nieuw = ctx.waitForEvent('page', { timeout: 3000 }).catch(() => null);
  await page.click('.owt-sec-instellingen .owt-btn');
  const tab = await nieuw;
  if (tab) { await tab.waitForLoadState(); check(tab.url().endsWith('/paneel.html'), 'klik op ⚙ opent het paneel als venster'); await tab.close(); }
  else console.log('INFO klik opende geen venster: Chrome opende het zijpaneel zelf');
  await wacht(300);

  // Outlook als app (PWA): geen zijpaneel. Dan opent ⚙ het paneel als klein los venster (popup) rechts in het
  // Outlook-venster, en een tweede klik sluit het weer. Zoals bij de gebruiker (0.15.1): sidePanel.open meldt in een
  // appvenster "gelukt" maar toont niets. App-weergave nagebootst met sessionStorage owt-test-app (zie Hulp.alsApp).
  if (await sw.evaluate(() => openPanelen.size)) {   // het zijpaneel van hierboven staat nog open: eerst dicht
    await page.click('.owt-sec-instellingen .owt-btn');
    for (let i = 0; i < 30 && await sw.evaluate(() => openPanelen.size); i++) await wacht(100);
  }
  await sw.evaluate(() => { globalThis.__zijOpen = 0; chrome.sidePanel.open = () => { globalThis.__zijOpen++; return Promise.resolve(); }; });
  await page.evaluate(() => sessionStorage.setItem('owt-test-app', '1'));
  const isApp = true;
  const losVenster = ctx.waitForEvent('page', { timeout: 3000 }).catch(() => null);
  await page.click('.owt-sec-instellingen .owt-btn');
  const los = await losVenster;
  if (los) await los.waitForLoadState();
  const vensters = await sw.evaluate(async () => {
    const { paneelVenster } = await chrome.storage.session.get('paneelVenster');
    const w = paneelVenster != null ? await chrome.windows.get(paneelVenster).catch(() => null) : null;
    return { type: w?.type, breed: w?.width };
  });
  check(!!los && los.url().endsWith('/paneel.html') && vensters.type === 'popup',
    `PWA: ⚙ opent het paneel als los venster (app-weergave ${isApp}, ${los?.url().split('/').pop()}, type ${vensters.type}, breedte ${vensters.breed}, sidePanel.open ${await sw.evaluate(() => __zijOpen)}x)`);
  await page.bringToFront();
  await page.click('.owt-sec-instellingen .owt-btn');
  await wacht(500);
  check(los?.isClosed() && !(await sw.evaluate(() => chrome.storage.session.get('paneelVenster').then((x) => x.paneelVenster))),
    'PWA: tweede klik op ⚙ sluit het losse paneelvenster');
  await page.evaluate(() => sessionStorage.removeItem('owt-test-app'));

  // ---------- Zijpaneel ----------
  const pn = await ctx.newPage();
  pn.on('pageerror', (e) => check(false, `scriptfout in het paneel: ${e.message}`));
  await pn.goto(`chrome-extension://${id}/paneel.html`);
  const tekstVan = (sel) => pn.locator(sel).textContent();
  const wachtOp = async (sel, stuk) => { await pn.waitForFunction(([s, t]) => document.querySelector(s).textContent.includes(t), [sel, stuk], { timeout: 5000 }).catch(() => {}); return (await tekstVan(sel)).includes(stuk); };
  check(await pn.locator('#lijst input[type=checkbox]').count() === 7, 'zijpaneel: een schakelaar per module');
  check(await pn.locator('#lijst details.ext-groep').count() === 3, 'zijpaneel: drie groepen');

  // Gegevens-sectie is weg (gebruiker: overbodig); opgeslagen gegevens blijven werken
  check(await pn.locator('#gegevens').count() === 0, 'zijpaneel: geen sectie Gegevens meer');

  // Schakelaar per groep: alles in één keer uit en weer aan, zonder de groep in te klappen
  {
    const g = pn.locator('#lijst details.ext-groep').first();
    const sch = g.locator(':scope > summary .ext-schakel');
    const staat = () => g.evaluate((d) => ({ open: d.open, sch: d.querySelector(':scope > summary .ext-schakel').getAttribute('aria-checked'),
      aan: [...d.querySelectorAll('label input')].filter((v) => v.checked).length, n: d.querySelectorAll('label input').length }));
    const voor = await staat();
    await sch.click();
    const na1 = await staat();
    const sync1 = await pn.evaluate(() => chrome.storage.sync.get(null));
    await sch.click();
    const na2 = await staat();
    check(voor.sch === 'true' && na1.aan === 0 && na1.sch === 'false' && na2.aan === na2.n && na2.sch === 'true' && na1.open === voor.open
      && Object.values(sync1).filter((v) => v === false).length >= na1.n,
      `zijpaneel: groepsschakelaar zet alles uit en weer aan (${JSON.stringify({ voor, na1, na2 })})`);
    await g.evaluate((d) => d.querySelector('label input').click());
    check((await staat()).sch === 'mixed', 'zijpaneel: groep half aan = schakelaar in tussenstand');
    await g.evaluate((d) => d.querySelector('label input').click());
  }

  // ---------- Inbox-instellingen onder Tellers: drempel en herinnering, direct toegepast in Outlook ----------
  {
    const zetInbox = (n) => page.evaluate((n) => { const i = document.getElementById('folder-inbox'); i.title = `Postvak IN - ${n} items (0 ongelezen)`; document.getElementById('inbox-getal').textContent = `[${n}]`; }, n);
    const rood = () => page.evaluate(() => getComputedStyle(document.getElementById('inbox-getal')).color);
    const gewoon = await rood();
    await pn.evaluate(() => { for (const d of document.querySelectorAll('#lijst details')) d.open = true; });
    const blok = pn.locator('#inbox-instellingen');
    const onderTellers = await pn.evaluate(() => document.getElementById('inbox-instellingen')?.previousElementSibling?.querySelector('input')?.dataset.sleutel);
    const standaard = await pn.evaluate(() => [document.getElementById('inbox-drempel').value, document.getElementById('inbox-meld').value]);
    check(await blok.isVisible() && onderTellers === 'teller' && standaard.join('|') === '30|120',
      `inbox-instellingen: in het zijpaneel direct onder Tellers (standaard ${standaard.join('/')})`);
    await pn.fill('#inbox-drempel', '10');
    await pn.locator('#inbox-drempel').dispatchEvent('change');
    await pn.selectOption('#inbox-meld', '0');
    await wacht(300);
    await page.evaluate(() => chrome.storage.local.remove('opruimMelding')).catch(() => {});
    await zetInbox(20);
    await wacht(600);
    check(await rood() === 'rgb(224, 85, 85)' && await page.locator('#owt-opruim').count() === 0,
      'inbox-instellingen: drempel 10 maakt 20 rood in Outlook, herinnering "Nooit" geeft geen melding');
    await pn.fill('#inbox-drempel', '0');
    await pn.locator('#inbox-drempel').dispatchEvent('change');
    await wacht(200);
    const st = await pn.evaluate(() => chrome.storage.local.get('inboxInstellingen').then((x) => x.inboxInstellingen));
    check(st?.drempel === 10 && /1 tot 9999/.test(await pn.locator('#inbox-instellingen .ext-extra-melding').textContent()),
      'inbox-instellingen: drempel 0 geweigerd met uitleg, oude waarde blijft');
    const titels = [];
    for (let k = 0; k < 4; k++) {
      await pn.click('#inbox-voorbeeld');
      await page.waitForSelector('#owt-opruim', { timeout: 3000 }).catch(() => {});
      titels.push(await page.locator('#owt-opruim .owt-opruim-titel').textContent().catch(() => ''));
      await page.evaluate(() => document.querySelector('#owt-opruim .owt-opruim-knop')?.click());
    }
    check(titels.every(Boolean) && titels.every((t, k) => k === 0 || t !== titels[k - 1]) && titels.every((t) => !/\{/.test(t)),
      `inbox-instellingen: Voorbeeld toont in Outlook wisselende meldingen, nooit twee keer dezelfde achter elkaar (${titels.join(' | ')})`);
    await pn.evaluate(() => document.querySelector('#lijst label input[data-sleutel="teller"]').click());
    check(!(await blok.isVisible()), 'inbox-instellingen: verborgen als Tellers uit staat');
    await pn.evaluate(() => document.querySelector('#lijst label input[data-sleutel="teller"]').click());
    await pn.fill('#inbox-drempel', '30');
    await pn.locator('#inbox-drempel').dispatchEvent('change');
    await pn.selectOption('#inbox-meld', '120');
    await zetInbox(12);
    await wacht(800);
    check(await rood() === gewoon, 'inbox-instellingen: terug naar standaard');
  }

  // ---------- Diagnose: rapport voor Claude (zelftest, modules, logboek), zonder adressen of ID's ----------
  check(await wachtOp('#dg-status', 'in het logboek'), 'diagnose: paneel toont het aantal meldingen in het logboek');
  await pn.click('#dg-kopieer');
  await pn.waitForFunction(() => document.getElementById('dg-rapport').value.includes('### Laatste fouten'), null, { timeout: 5000 }).catch(() => {});
  const rapport = await pn.locator('#dg-rapport').inputValue();
  const versieNu = await pn.evaluate(() => chrome.runtime.getManifest().version);
  check(rapport.includes(`versie: ${versieNu}`) && /\| lint-nieuw \| altijd \| 1 \|/.test(rapport) && /\| mail-doorsturen \| mail \| [1-9]/.test(rapport)
    && rapport.includes('TODO-ONTVANGER') && /modules: .*todo aan/.test(rapport) && rapport.includes('Nieuwe e-mail'),
    `diagnose: rapport met versie, zelftest, modules, knopnamen en foutcodes (${rapport.split('\n').slice(0, 8).join(' / ')})`);
  check(!/@|AAMk|voorbeeld\.nl|outlook\.cloud\.microsoft\/mail/.test(rapport),
    `diagnose: geen adressen, ID's of URL's in het rapport (${(rapport.match(/.{0,30}(@|AAMk|voorbeeld\.nl).{0,30}/) || ['-'])[0]})`);
  // Zelftest vangt een hernoemde knop: haal "Nieuwe e-mail" weg en het rapport zegt ONTBREEKT
  await page.evaluate(() => document.querySelector('[aria-label="Nieuwe e-mail"]').setAttribute('aria-label', 'Hernoemd'));
  await pn.click('#dg-kopieer');
  await pn.waitForFunction(() => /lint-nieuw .*ONTBREEKT/.test(document.getElementById('dg-rapport').value), null, { timeout: 5000 }).catch(() => {});
  check(/\| lint-nieuw \| altijd \| 0 \| 0 \| \*\*ONTBREEKT\*\* \|/.test(await pn.locator('#dg-rapport').inputValue()), 'diagnose: hernoemde knop staat als ONTBREEKT in de zelftest');
  await page.evaluate(() => document.querySelector('[aria-label="Hernoemd"]').setAttribute('aria-label', 'Nieuwe e-mail'));

  // ---------- Bijwerken ----------
  await pn.evaluate(() => chrome.storage.local.remove('update'));
  await pn.waitForFunction(() => document.getElementById('bw-doe').textContent === 'Controleren', null, { timeout: 3000 }).catch(() => {});
  check(await wachtOp('#bw-map', 'Outlook-RV-main'), 'zijpaneel kent de map van de welkomstpagina');
  ghVragen.length = 0;
  await pn.click('#bw-doe');
  check(await wachtOp('#bw-status', 'Versie 9.9.9 staat klaar'), 'nieuwe versie gevonden');
  check(await pn.locator('#bw-kop').getAttribute('data-staat') === 'nieuw' && await pn.locator('#bw-kop .bw-icoon svg').count() === 1,
    'bijwerken: oranje pijl-icoon bij een nieuwe versie');
  check(ghVragen.length === 1 && ghVragen[0] === 'raw main manifest.json', 'controleren gebruikt de API niet');
  check((await pn.evaluate(() => chrome.action.getBadgeText({}))) === '↑', 'badge op het icoon bij een nieuwe versie');

  await pn.evaluate(async () => {
    const wortel = await navigator.storage.getDirectory();
    await wortel.removeEntry('ext', { recursive: true }).catch(() => {});
    const d = await wortel.getDirectoryHandle('ext', { create: true });
    for (const [p, t] of Object.entries({ 'manifest.json': JSON.stringify({ name: 'Outlook RV', version: '0.2.0' }), 'README.md': 'zelfde' })) {
      const w = await (await d.getFileHandle(p, { create: true })).createWritable(); await w.write(t); await w.close();
    }
    Bijwerken.herlaad = () => { document.documentElement.dataset.herladen = 'ja'; };
    await Bijwerken.zetMap(d);
  });
  const tabs = await pn.evaluate(() => chrome.storage.local.get('outlookTabs').then((x) => x.outlookTabs));
  check(Array.isArray(tabs) && tabs.length > 0, 'achtergrond onthoudt Outlook-tabbladen voor verversen na update');
  ghVragen.length = 0;
  await pn.click('#bw-doe');
  const herladen = await pn.waitForFunction(() => document.documentElement.dataset.herladen === 'ja', null, { timeout: 8000 }).then(() => true, () => false);
  check(herladen, 'bijwerken eindigt met herladen van de extensie');
  const leesMap = (pad) => pn.evaluate(async (pad) => {
    let d = await (await navigator.storage.getDirectory()).getDirectoryHandle('ext');
    const delen = pad.split('/'); const f = delen.pop();
    for (const x of delen) d = await d.getDirectoryHandle(x);
    return (await (await d.getFileHandle(f)).getFile()).text();
  }, pad).catch(() => null);
  check(JSON.parse(await leesMap('manifest.json')).version === '9.9.9', 'manifest.json bijgewerkt naar 9.9.9');
  check((await leesMap('modules/nieuw.js')) === '// nieuw', 'nieuw bestand in een submap geschreven');
  check(!ghVragen.some((v) => v.endsWith(' README.md')), 'ongewijzigd bestand niet opnieuw gedownload');

  await ctx.close();
  console.log(fouten ? `\n${fouten} fout(en)` : '\nAlles goed');
  process.exit(fouten ? 1 : 0);
})();
