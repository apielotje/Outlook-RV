/* Brug naar de server van Outlook. Draait in de pagina zelf (world MAIN), niet in de extensie; zelfde idee als
 * brug.js in Simulise-RV.
 *
 * Waarom: knoppen naklikken (menu Categoriseren openen, verbergen, item zoeken) is traag en breekt als Microsoft de
 * pagina wijzigt. Outlook stuurt zelf gewone verzoeken naar zijn eigen server (gemeten 2026-12-15 met
 * tools/meet-api.js, zie docs/outlook-pagina.md "Verzoeken naar de server"). Dit script kijkt mee met de verzoeken
 * van Outlook, onthoudt alleen de headers (met het token van de sessie, alleen in het geheugen) en stuurt daarmee
 * precies hetzelfde verzoek als Outlook:
 *   event 'owt-api' { id, soort: 'categorie', mailId, naam, aan } -> event 'owt-api-antwoord' { id, ok, fout }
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

  /* Label aan/uit op het gesprek, precies zoals Outlook: ApplyConversationAction met UpdateAlwaysCategorizeRule. */
  async function categorie({ mailId, naam, aan }) {
    if (!rest || !owa) throw new Error('nog geen sessie gezien');
    const id = decodeURIComponent(mailId);
    const m = await restGet(`/api/v2.0/me/messages/${encodeURIComponent(id)}?$select=ConversationId,ParentFolderId`);
    if (!m?.ConversationId) throw new Error('geen ConversationId');
    const actie = {
      __type: 'ConversationAction:#Exchange',
      Action: 'UpdateAlwaysCategorizeRule',
      ConversationId: { __type: 'ItemId:#Exchange', Id: alsEws(m.ConversationId) },
      ConversationLastSyncTime: new Date().toISOString(),
      [aan ? 'Categories' : 'CategoriesToRemove']: [naam],
      ClearCategories: false,
      ProcessRightAway: true,
    };
    if (m.ParentFolderId) {
      actie.ContextFolderId = { __type: 'TargetFolderId:#Exchange',
        BaseFolderId: { __type: 'FolderId:#Exchange', Id: await mapAlsEws(m.ParentFolderId) } };
    }
    await owaActie('ApplyConversationAction', {
      __type: 'ApplyConversationActionJsonRequest:#Exchange',
      Header: { __type: 'JsonRequestHeaders:#Exchange', RequestServerVersion: 'V2018_01_08',
        TimeZoneContext: { __type: 'TimeZoneContext:#Exchange', TimeZoneDefinition: { __type: 'TimeZoneDefinitionType:#Exchange', Id: 'UTC' } } },
      Body: { __type: 'ApplyConversationActionRequest:#Exchange', ConversationActions: [actie], ReturnMovedItemIds: false },
    });
  }

  const SOORTEN = { categorie };

  document.addEventListener('owt-api', async (e) => {
    let v = null;
    try { v = JSON.parse(e.detail); } catch { return; }
    const { id, soort } = v || {};
    const terug = (x) => document.dispatchEvent(new CustomEvent('owt-api-antwoord', { detail: JSON.stringify({ id, ...x }) }));
    try {
      if (!SOORTEN[soort]) throw new Error(`onbekend: ${soort}`);
      await SOORTEN[soort](v);
      terug({ ok: true });
    } catch (fout) {
      terug({ ok: false, fout: String(fout?.message || fout) });
    }
  });
})();
