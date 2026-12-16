/* Brug naar de server van Outlook. Draait in de pagina zelf (world MAIN), niet in de extensie; zelfde idee als
 * brug.js in Simulise-RV.
 *
 * Waarom: knoppen naklikken (menu Categoriseren openen, verbergen, item zoeken) is traag en breekt als Microsoft de
 * pagina wijzigt. Outlook stuurt zelf gewone verzoeken naar zijn eigen server (gemeten 2026-12-15 met
 * tools/meet-api.js, zie docs/outlook-pagina.md "Verzoeken naar de server"). Dit script kijkt mee met de verzoeken
 * van Outlook, onthoudt alleen de headers (met het token van de sessie, alleen in het geheugen) en stuurt daarmee
 * precies hetzelfde verzoek als Outlook:
 *   event 'owt-api' { id, soort, … } -> event 'owt-api-antwoord' { id, ok, fout }
 * Eigen CustomEvents op document met een JSON-tekst als detail, GEEN window.postMessage: Outlook heeft een
 * message-luisteraar die elk bericht met JSON.parse leest en gaf dan "[object Object] is not valid JSON" (0.14.0).
 * Een tekst komt ook heel tussen de wereld van de extensie en die van de pagina (een object niet).
 * Niets wordt bewaard; niets gaat naar een andere server dan die van Outlook zelf.
 */
(() => {
  if (window.__owtBrug) return;
  window.__owtBrug = true;
  const echteFetch = window.fetch;
  let rest = null;   // headers van Outlooks laatste /api/(v2.0|beta)/me/-verzoek
  let owa = null;    // headers van Outlooks laatste /owa/service.svc-verzoek
  // Per verzoek anders of alleen voor Outlooks eigen verzoek; die nemen we niet over.
  const NIET_OVER = /^(action|x-owa-urlpostdata|content-length|x-owa-correlationid|ms-cv|traceparent|tracestate|x-owa-actionsource)$/i;

  function headersVan(input, init) {
    const bron = init?.headers || (input instanceof Request ? input.headers : null);
    const h = {};
    if (!bron) return h;
    if (bron instanceof Headers) bron.forEach((w, n) => { h[n.toLowerCase()] = w; });
    else if (Array.isArray(bron)) for (const [n, w] of bron) h[String(n).toLowerCase()] = w;
    else for (const [n, w] of Object.entries(bron)) h[n.toLowerCase()] = w;
    return h;
  }

  window.fetch = function (input, init) {
    try {
      const url = typeof input === 'string' ? input : input?.url || String(input);
      if (url.includes('/api/') || url.includes('/owa/service.svc')) {
        const h = headersVan(input, init);
        if (h.authorization) {
          const u = new URL(url, location.href);
          if (u.origin === location.origin && /^\/api\/(v2\.0|beta)\/me\//.test(u.pathname)) rest = h;
          if (u.origin === location.origin && u.pathname.endsWith('/owa/service.svc')) {
            owa = Object.fromEntries(Object.entries(h).filter(([n]) => !NIET_OVER.test(n)));
          }
        }
      }
    } catch { /* nooit de pagina breken */ }
    return echteFetch.apply(this, arguments);
  };

  async function json(res) {
    try { return await res.json(); } catch { return null; }
  }

  /* REST-ID (URL-veilig: - en _) naar EWS-schrijfwijze (/ en +). Lengte blijft gelijk (gemeten: ConversationId 80
   * tekens in beide). */
  const alsEws = (id) => String(id).replace(/-/g, '/').replace(/_/g, '+');

  async function restGet(pad) {
    const h = { ...rest };
    delete h['content-type'];
    const res = await echteFetch(location.origin + pad, { headers: h, credentials: 'include' });
    if (!res.ok) throw new Error(`REST ${res.status}`);
    return json(res);
  }

  /* Map-ID's: zoals Outlook zelf met translateExchangeIds (restId -> ewsId). Lukt dat niet, dan de schrijfwijze
   * omzetten. */
  async function mapAlsEws(id) {
    try {
      const res = await echteFetch(`${location.origin}/api/beta/me/translateExchangeIds`, {
        method: 'POST', credentials: 'include',
        headers: { ...rest, 'content-type': 'application/json' },
        body: JSON.stringify({ InputIds: [id], SourceIdType: 'restId', TargetIdType: 'ewsId' }),
      });
      const j = res.ok ? await json(res) : null;
      const doel = j?.value?.[0]?.TargetId;
      if (doel) return doel;
    } catch { /* terugval hieronder */ }
    return alsEws(id);
  }

  /* Hetzelfde verzoek als Outlook (gemeten in de DataWorker): inhoud URL-gecodeerd in de header x-owa-urlpostdata. */
  async function owaActie(actie, inhoud) {
    const res = await echteFetch(`${location.origin}/owa/service.svc?action=${actie}&app=Mail`, {
      method: 'POST', credentials: 'include',
      headers: {
        ...owa, action: actie, 'content-type': 'application/json; charset=utf-8',
        'x-owa-correlationid': crypto.randomUUID(), 'x-owa-urlpostdata': encodeURIComponent(JSON.stringify(inhoud)),
      },
    });
    const j = await json(res);
    const item = j?.Body?.ResponseMessages?.Items?.[0];
    if (!res.ok || item?.ResponseClass !== 'Success') throw new Error(`${actie} ${res.status} ${item?.ResponseCode || ''}`.trim());
    return j;
  }

  /* Labels zetten gaat bewust via het menu (zie labels.js). Hier alleen lezen. */
  const SOORTEN = {
    /* Aantal gesprekken per categorie in Postvak IN (modules/teller.js). Vraagt alleen ConversationId op, geen inhoud.
     * Gemeten 2026-12-16: REST-filter Categories/any werkt, ±80 ms per label; telt unieke ConversationId's (een
     * gesprek kan meer mails hebben). Hooguit 4 pagina's van 500 mails per label; meer = "meer: true". */
    async labelTellers({ namen }) {
      if (!rest) throw new Error('geen-rest');
      const uit = {};
      for (const naam of (Array.isArray(namen) ? namen : []).slice(0, 30)) {
        const filter = `Categories/any(c:c eq '${String(naam).replace(/'/g, "''")}')`;
        let pad = `/api/v2.0/me/mailfolders/inbox/messages?$filter=${encodeURIComponent(filter)}&$select=ConversationId&$top=500`;
        const ids = new Set();
        let paginas = 0;
        while (pad && paginas < 4) {
          const j = await restGet(pad);
          for (const m of j?.value || []) ids.add(m.ConversationId);
          paginas++;
          const volgende = j?.['@odata.nextLink'];
          pad = volgende ? (() => { const u = new URL(volgende, location.origin); return u.pathname + u.search; })() : null;
        }
        uit[naam] = { n: ids.size, meer: !!pad };
      }
      return uit;
    },
  };

  document.addEventListener('owt-api', async (e) => {
    let v = null;
    try { v = JSON.parse(e.detail); } catch { return; }
    const { id, soort } = v || {};
    const terug = (x) => document.dispatchEvent(new CustomEvent('owt-api-antwoord', { detail: JSON.stringify({ id, ...x }) }));
    try {
      // Voor het diagnoserapport: heeft de brug al headers van Outlook gezien? (Alleen ja/nee, nooit de headers zelf.)
      if (soort === 'status') { terug({ ok: true, data: { rest: !!rest, owa: !!owa } }); return; }
      if (!SOORTEN[soort]) throw new Error(`onbekend: ${soort}`);
      const data = await SOORTEN[soort](v);
      terug({ ok: true, data: data ?? null });
    } catch (fout) {
      terug({ ok: false, fout: String(fout?.message || fout) });
    }
  });
})();
