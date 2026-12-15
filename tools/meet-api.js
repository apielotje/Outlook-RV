/* Meet hoe Outlook Web met zijn eigen server praat, voor docs/outlook-pagina.md. Geen onderdeel van de extensie.
 *
 * Waarom: we willen labels zetten, doorsturen en archiveren "achter de schermen" doen (zoals brug.js in Simulise-RV)
 * in plaats van knoppen na te klikken. Daarvoor moeten we weten welke verzoeken Outlook zelf stuurt: adres, actienaam,
 * welke headers (namen, geen waarden) en hoe de inhoud is opgebouwd. Gokken doen we niet.
 *
 * Gebruik (alleen in de map "sjablonen", nooit in Postvak IN of een andere map):
 *   1. Open Outlook Web, ga naar de map sjablonen en open een mail.
 *   2. F12 > Console, plak dit bestand en druk Enter. Het luistert nu mee.
 *   3. Doe met de hand, en typ vóór elke stap de regel die erbij staat in de console:
 *        meetApi.stap('label aan')     klik Categoriseren en zet één label AAN
 *        meetApi.stap('label uit')     zet datzelfde label weer UIT
 *        meetApi.stap('archiveren')    klik Archiveren
 *        meetApi.stap('terugzetten')   zet de mail terug naar sjablonen (map Archief > slepen of Verplaatsen)
 *      Optioneel, alleen als je een echte test-To-Do wilt maken:
 *        meetApi.stap('doorsturen')    Doorsturen naar een eigen To-Do-adres en Verzenden
 *      Na elke stap hoort er in de console "meetApi gezien [stap]: ..." te staan.
 *   4. meetApi.klaar()  -> het rapport staat op het klembord en het meeluisteren stopt.
 *
 * Staat er na een stap NIETS "gezien"? Dan stuurt Outlook die verzoeken waarschijnlijk vanuit een worker (eigen
 * script naast de pagina; de wrapper in de pagina ziet die niet; eerste meting 2026-12-15: wel FindCategoryDetails,
 * geen UpdateItem/MoveItem). Kies dan bovenin de console, in de keuzelijst waar "top" staat, een worker van Outlook,
 * plak het script daar nog eens en herhaal de stappen. Het script werkt in de pagina en in een worker.
 *
 * Wat er NIET in het rapport komt: tokens, cookies, e-mailadressen, onderwerpen, namen, berichttekst en labelnamen.
 * Teksten worden vervangen door (tekst, lengte N); alleen korte technische woorden (zoals "SendAndSaveCopy" of
 * "item:Categories") blijven staan. Lange ID's worden (id, lengte N) en er staat bij of het het ID uit de adresbalk is.
 * Lees het rapport toch even door voor je het ergens neerzet.
 */
(() => {
  const G = globalThis;            // pagina (window) of een worker van Outlook (zie hieronder)
  if (G.meetApi) { console.log('meetApi draait al. meetApi.klaar() om te stoppen.'); return; }
  const inPagina = typeof document !== 'undefined';

  const MAX_TEKST = 2e6;          // grotere antwoorden niet ontleden
  const DIEPTE = 12;               // zo diep de opbouw van JSON tonen
  const WIJZIGT = /update|create|move|send|delete|archive|apply|mark|set|copy|forward|categor|flag|translate/i;
  const ALLEEN_LEZEN = /^(find|get|subscribe|search|fetch|query)/i;   // FindCategoryDetails e.d. niet in detail
  const PRIVE_SLEUTEL = /subject|body|preview|name|address|mail|display|from|to$|cc$|bcc$|sender|recipient|attendee|text|html|content|categor|token|password|auth|canary|cookie|query/i;
  const VEILIGE_HEADERS = /^(action|content-type|accept|prefer|x-owa-actionname|x-req-source|x-owa-hosted-ux|ms-cv|client-request-id|x-owa-correlationid|x-ms-appname|x-ms-client-request-id)$/i;
  const regels = [];
  const telling = {};
  let stap = '(voor de eerste stap)';
  let nr = 0;

  /* De ID uit de adresbalk in verschillende schrijfwijzen, om te zien welke vorm de server verwacht. */
  function urlIds() {
    if (!inPagina) return [];
    const m = location.pathname.match(/\/id\/([^/?#]+)/);
    if (!m) return [];
    const ruw = m[1];
    let dec = ruw;
    try { dec = decodeURIComponent(ruw); } catch { /* laten */ }
    const ews = dec.replace(/-/g, '/').replace(/_/g, '+');
    return [['url-ruw', ruw], ['url-decoded', dec], ['url-als-ews (-→/ _→+)', ews]];
  }
  function beschrijfId(s) {
    const gevonden = urlIds().find(([, v]) => v === s);
    const begin = s.slice(0, 4).replace(/[^A-Za-z]/g, '?');
    return `(id, lengte ${s.length}, begint "${begin}"${gevonden ? `, = ${gevonden[0]}` : ''})`;
  }

  function schoonTekst(s, sleutel) {
    if (typeof s !== 'string') return s;
    if (/^[A-Za-z0-9+/=_%-]{30,}$/.test(s) || (/^[A-Za-z0-9+/=_%-]{16,}$/.test(s) && /[\d+/=]/.test(s))) return beschrijfId(s);
    if (/@/.test(s)) return '(privé: adres)';
    if (/^\d{4}-\d\d-\d\dT/.test(s)) return '(datum)';
    if (PRIVE_SLEUTEL.test(sleutel || '') && !/^(__type|FieldURI|BodyType|DistinguishedFolderId)$/i.test(sleutel)) {
      return /^(HTML|Text|Best)$/.test(s) ? s : `(tekst, lengte ${s.length})`;
    }
    if (/^[A-Za-z][A-Za-z0-9_.:#]{0,59}$/.test(s)) return s;   // technisch woord, ook "UpdateItemJsonRequest:#Exchange"
    return `(tekst, lengte ${s.length})`;
  }

  /* Opbouw van een JSON-waarde: sleutels en types; arrays alleen het eerste element plus de lengte. */
  function opbouw(v, sleutel = '', diep = 0) {
    if (v == null || typeof v === 'number' || typeof v === 'boolean') return v;
    if (typeof v === 'string') return schoonTekst(v, sleutel);
    if (Array.isArray(v) && /categor/i.test(sleutel)) return `(lijst van ${v.length} labelnamen)`;
    if (diep >= DIEPTE) return Array.isArray(v) ? `[${v.length}]` : '{…}';
    if (Array.isArray(v)) {
      return v.length ? [opbouw(v[0], sleutel, diep + 1), ...(v.length > 1 ? [`… ${v.length} totaal`] : [])] : [];
    }
    const uit = {};
    for (const [k, w] of Object.entries(v)) uit[k] = opbouw(w, k, diep + 1);
    return uit;
  }

  function leesJson(tekst) {
    if (!tekst || tekst.length > MAX_TEKST) return tekst ? `(groot: ${tekst.length} tekens)` : null;
    try { return opbouw(JSON.parse(tekst)); } catch { return `(geen JSON, ${tekst.length} tekens)`; }
  }

  function headersNaarLijst(h) {
    const paren = [];
    if (!h) return paren;
    if (h instanceof Headers) h.forEach((w, n) => paren.push([n, w]));
    else if (Array.isArray(h)) paren.push(...h);
    else for (const [n, w] of Object.entries(h)) paren.push([n, w]);
    return paren.map(([n, w]) => {
      const naam = n.toLowerCase();
      if (naam === 'authorization') return `${naam}: ${String(w).split(' ')[0]} (lengte ${String(w).length})`;
      if (naam === 'x-owa-urlpostdata') {   // OWA zet de inhoud soms in deze header (URL-gecodeerde JSON)
        let d = null;
        try { d = leesJson(decodeURIComponent(w)); } catch { /* laten */ }
        return `${naam}: ${JSON.stringify(d)}`;
      }
      return VEILIGE_HEADERS.test(naam) ? `${naam}: ${String(w).slice(0, 60)}` : `${naam}: (aanwezig)`;
    });
  }

  /* Pad zonder e-mailadressen (bijv. /users/naam%40school.nl/image) en zonder lange ID's. */
  function schoonPad(pad) {
    return pad.split('/').map((d) => (/@|%40/i.test(d) ? '(adres)' : d)).join('/')
      .replace(/[A-Za-z0-9+=_%-]{30,}/g, '(id)');
  }

  function interessant(url) {
    try {
      const u = new URL(url, location.href);
      return /(^|\.)(microsoft|office|office365|live|outlook|microsoftonline|substrate)\.(com|net)$|cloud\.microsoft$/i.test(u.hostname);
    } catch { return false; }
  }

  function noteer({ methode, url, headers, body, status, antwoord, via }) {
    if (!interessant(url)) return;
    const u = new URL(url, location.href);
    const actie = u.searchParams.get('action') || headers.find((h) => /^(action|x-owa-actionname):/i.test(h))?.split(': ')[1] || '';
    let opdracht = '';
    let inhoud = null;
    if (typeof body === 'string') {
      inhoud = leesJson(body);
      if (inhoud && typeof inhoud === 'object' && typeof inhoud.operationName === 'string') opdracht = inhoud.operationName;
    } else if (body != null) inhoud = `(${Object.prototype.toString.call(body).slice(8, -1)})`;
    const pad = schoonPad(u.pathname);
    const sleutel = `${methode} ${u.host}${pad} ${actie || opdracht}`.trim();
    telling[sleutel] = (telling[sleutel] || 0) + 1;
    const naam = actie || opdracht;
    const rest = methode !== 'GET' && !naam && /\/api\/(v\d\.\d|beta)\/me\/(messages|mailfolders)/i.test(u.pathname);   // REST-API
    const detail = methode !== 'GET' && ((WIJZIGT.test(naam) && !ALLEEN_LEZEN.test(naam)) || rest || /translateExchangeIds/i.test(u.pathname));
    if (!detail) return;
    nr += 1;
    console.log(`meetApi gezien [${stap}]: ${methode} ${pad} ${naam}`);   // meteen terugkoppeling in de console
    regels.push([
      `\n### ${nr}. [${stap}] ${methode} ${u.host}${pad}  actie=${actie || '-'}${opdracht ? `  operationName=${opdracht}` : ''}  status=${status}  via=${via}`,
      `query-parameters: ${[...u.searchParams.keys()].join(', ') || '-'}`,
      `headers:\n  ${headers.join('\n  ') || '-'}`,
      `verzoek:\n${JSON.stringify(inhoud, null, 1)}`,
      `antwoord:\n${JSON.stringify(antwoord, null, 1)}`,
    ].join('\n'));
  }

  /* fetch */
  const echteFetch = G.fetch;
  G.fetch = function (input, init = {}) {
    const p = echteFetch.apply(this, arguments);
    try {
      const url = typeof input === 'string' ? input : input?.url || String(input);
      const methode = (init.method || input?.method || 'GET').toUpperCase();
      const headers = headersNaarLijst(init.headers || input?.headers);
      const body = init.body;
      p.then((res) => res.clone().text().then((t) => noteer({ methode, url, headers, body, status: res.status, antwoord: leesJson(t), via: 'fetch' })))
        .catch(() => noteer({ methode, url, headers, body, status: 'fout', antwoord: null, via: 'fetch' }));
    } catch { /* nooit de pagina breken */ }
    return p;
  };

  /* XMLHttpRequest */
  const XO = typeof XMLHttpRequest !== 'undefined' ? XMLHttpRequest.prototype : {};
  const echt = { open: XO.open, set: XO.setRequestHeader, send: XO.send };
  if (G.XMLHttpRequest) XO.open = function (methode, url) { this.__meet = { methode: String(methode).toUpperCase(), url: String(url), h: [] }; return echt.open.apply(this, arguments); };
  if (G.XMLHttpRequest) XO.setRequestHeader = function (n, w) { this.__meet?.h.push([n, w]); return echt.set.apply(this, arguments); };
  if (G.XMLHttpRequest) XO.send = function (body) {
    const m = this.__meet;
    if (m) {
      this.addEventListener('loadend', () => {
        let t = null;
        try { t = this.responseType === '' || this.responseType === 'text' ? this.responseText : null; } catch { /* laten */ }
        try { noteer({ methode: m.methode, url: m.url, headers: headersNaarLijst(m.h), body, status: this.status, antwoord: leesJson(t), via: 'xhr' }); } catch { /* laten */ }
      });
    }
    return echt.send.apply(this, arguments);
  };

  /* Vangnet: heeft Outlook fetch al vastgepakt voordat dit script draaide, dan ziet de wrapper niets. De lijst
   * van de browser (Performance) heeft dan nog wel de adressen, zonder headers of inhoud. */
  const begin = performance.now();
  const gezienPerf = [];
  // De buffer staat standaard op 250 regels en zit bij Outlook al vol (eerste meting: lege lijst). Groter maken en
  // zelf meelezen met een observer.
  try { performance.setResourceTimingBufferSize?.(100000); } catch { /* laten */ }
  let waarnemer = null;
  try {
    waarnemer = new PerformanceObserver((l) => gezienPerf.push(...l.getEntries()));
    waarnemer.observe({ type: 'resource' });
  } catch { /* laten */ }

  G.meetApi = {
    stap(naam) { stap = String(naam); console.log(`Stap: ${stap}. Doe het nu met de hand.`); },
    klaar() {
      G.fetch = echteFetch;
      if (G.XMLHttpRequest) Object.assign(XO, { open: echt.open, setRequestHeader: echt.set, send: echt.send });
      waarnemer?.disconnect();
      delete G.meetApi;
      const kop = [
        `# API-meting ${new Date().toISOString().slice(0, 10)} ${location.host} ${inPagina ? `pagina lang=${document.documentElement.lang}` : `WORKER ${schoonPad(location.pathname)}`}`,
        `adres nu: ${inPagina ? schoonPad(location.pathname.replace(/\/id\/[^/?#]+/, '/id/(id)')) : '(worker)'}`,
        `ID in adresbalk: ${urlIds().length ? beschrijfId(urlIds()[0][1]) : 'geen'}`,
        '\n## Alle verzoeken naar Microsoft (aantal)',
        ...Object.entries(telling).sort((a, b) => b[1] - a[1]).map(([k, n]) => `${n}x ${k}`),
        '\n## Volgens de browser (Performance, ook als de wrapper ze miste)',
        ...Object.entries([...new Set([...performance.getEntriesByType('resource'), ...gezienPerf])]
          .filter((e) => e.startTime >= begin && /fetch|xmlhttprequest|beacon/.test(e.initiatorType) && interessant(e.name))
          .reduce((t, e) => {
            const u = new URL(e.name);
            const k = `${e.initiatorType} ${u.host}${schoonPad(u.pathname)} ${u.searchParams.get('action') || ''}`.trim();
            t[k] = (t[k] || 0) + 1;
            return t;
          }, {})).sort((a, b) => b[1] - a[1]).map(([k, n]) => `${n}x ${k}`),
        '\n## Verzoeken die iets wijzigen (in detail)',
      ];
      const tekst = [...kop, ...(regels.length ? regels : ['(geen gezien)'])].join('\n');
      if (typeof copy === 'function') { copy(tekst); console.log('API-meting staat op het klembord. Meeluisteren gestopt.'); }
      console.log(tekst);
    },
  };
  console.log('meetApi luistert mee. Typ meetApi.stap(\'label aan\') en zet een label; zie de uitleg bovenin het bestand. Klaar: meetApi.klaar()');
})();
