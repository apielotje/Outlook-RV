/* Tellers in de mappenlijst.
 * - Rechts naast elk label in Favorieten: het aantal GESPREKKEN met dat label in Postvak IN (wens gebruiker: wat je in
 *   de lijst ziet, niet de losse mails). Via brug.js (soort labelTellers: één FindItem via service.svc, anders REST;
 *   alleen categorieën en ConversationId's, geen inhoud, niets bewaard). Het getal staat als attribuut data-owt-teller op de treeitem en
 *   stijl.css toont het met ::after (overleeft het opnieuw tekenen bij hover beter dan een eigen span).
 * - Postvak IN met meer dan `drempel` items: Outlooks eigen getal ("[52]", gemeten 2026-12-16; het aantal staat ook in
 *   de title "Postvak IN - 52 items (0 ongelezen)") wordt rood, en hooguit eens per `meldMin` minuten een melding om op te
 *   ruimen, elke keer een andere grap (MELDINGEN, niet twee keer dezelfde achter elkaar).
 * - Drempel en herinnering stel je in het zijpaneel in, onder Tellers (paneel.js; chrome.storage.local
 *   `inboxInstellingen` { drempel, meldMin }, standaard INBOX in modules.js). Knop Voorbeeld daar stuurt
 *   `owt-opruim-voorbeeld` naar dit tabblad.
 * Ververst bij het laden, 2 s na elke andere URL (mail/map gewisseld, gearchiveerd), na een wijziging van de labels op
 * de open mail (via de pillen of Outlooks menu; 1,5 s en nog eens na 5 s, de server loopt soms even achter) en elke minuut. */
Ext.register({
  id: 'teller',
  STANDAARD: globalThis.INBOX?.standaard || { drempel: 30, meldMin: 120 },

  /* {aantal} = mails in Postvak IN, {drempel} = grens, {teveel} = aantal - drempel. Op verzoek van de gebruiker:
   * met zijn voornaam en een knipoog. */
  MELDINGEN: [
    ['Ruben, je inbox heeft meer dan {drempel} mails!', 'Er staan er nu {aantal} in Postvak IN. Je moet opruimen!', 'Oké, ik ga opruimen'],
    ['Inbox-alarm 🚨', '{aantal} mails in Postvak IN. Dit is geen oefening.', 'Begrepen, ik ga'],
    ['Ruben, je inbox ontploft bijna 💥', '{aantal} mails. Zelfs Outlook begint te zweten.', 'Ik blus hem'],
    ['Hé Ruben, even serieus…', '{aantal} mails? Marie Kondo zou huilen.', 'Sorry Marie'],
    ['Breaking news 📰', 'Postvak IN bereikt {aantal} mails. Ruben weigert commentaar.', 'Geen commentaar'],
    ['Ruben, gozer…', '{aantal} mails. Archiveren is ook een vorm van zelfzorg.', 'Ik ga zelfzorgen'],
    ['Je inbox belde net ☎️', 'Hij voelt zich wat vol: {teveel} mails boven je eigen grens van {drempel}.', 'Ik bel hem terug'],
    ['Opruimtijd! 🧹', '{aantal} mails wachten op een besluit: archiveren, To-Do of weg ermee.', 'Bezem erin'],
    ['Inbox Zero vraagt waar je blijft', 'Je zit op {aantal}. Hij wacht nog even, maar niet eeuwig.', 'Ik kom eraan'],
    ['Ruben, je inbox is voller dan de Ikea op zondag', '{aantal} mails. Tijd om er een paar de deur uit te doen.', 'Naar de uitgang'],
    ['Weetje van de dag 💡', 'Een mail die je archiveert, kan je niet meer stressen. Je hebt er nu {aantal} in Postvak IN.', 'Goed weetje'],
    ['Ruben, de mails vermenigvuldigen zich', 'Ze zijn al met {aantal}. Grijp in voor ze een vakbond oprichten.', 'Ik grijp in'],
  ],

  init(Ext) {
    this._inst = { ...this.STANDAARD };
    chrome.storage.local.get('inboxInstellingen').then(({ inboxInstellingen }) => { this._inst = { ...this.STANDAARD, ...(inboxInstellingen || {}) }; this.zet(); }).catch(() => {});
    this._wijz = (w, gebied) => {
      if (gebied !== 'local' || !w.inboxInstellingen) return;
      this._inst = { ...this.STANDAARD, ...(w.inboxInstellingen.newValue || {}) };
      this.zet();
    };
    chrome.storage.onChanged.addListener(this._wijz);
    // Knop Voorbeeld in het zijpaneel.
    this._voorbeeld = (b, _afzender, antwoord) => {
      if (b?.type !== 'owt-opruim-voorbeeld' || window.top !== window || window.opener) return;
      this.toonMelding(Math.max(this._aantal || 0, this._inst.drempel + 1));
      antwoord({ ok: true });
    };
    chrome.runtime.onMessage.addListener(this._voorbeeld);
    this._tel = {};
    this._url = location.href;
    this._stop = Ext.volg(() => this.zet());
    this._interval = setInterval(() => this.haal(), 60 * 1000);
    // brug.js meldt de eerste sessie: meteen tellen (zie haal(), 'geen-sessie').
    this._sessie = () => this.straks(0);
    document.addEventListener('owt-brug-sessie', this._sessie);
    this.haal();
  },

  /* Getallen en rood op de (mogelijk opnieuw getekende) elementen zetten; alleen schrijven wat verandert. */
  zet() {
    if (location.href !== this._url) { this._url = location.href; this._labels = null; this.straks(2000); }
    // Labels op de open mail veranderd (zelfde mail): opnieuw tellen. Alleen namen vergelijken, niets bewaren.
    const labels = Hulp.categorieen().map((n) => n.toLowerCase()).sort().join('|');
    if (this._labels != null && labels !== this._labels) {
      this.straks(1500);
      clearTimeout(this._nog); this._nog = setTimeout(() => this.haal(), 5000);
    }
    this._labels = labels;
    for (const { item, naam } of Hulp.favorietLabels()) {
      const w = this._tel[naam.toLowerCase()];
      if (w) { if (item.getAttribute('data-owt-teller') !== w) item.setAttribute('data-owt-teller', w); }
      else if (item.hasAttribute('data-owt-teller')) item.removeAttribute('data-owt-teller');
    }
    let max = 0;
    for (const t of document.querySelectorAll('[data-app-section="NavigationPane"] [role="treeitem"][title]')) {
      const m = /^(Postvak IN|Inbox) - (\d+) items?\b/i.exec(t.title || '');
      const getal = m ? Number(m[2]) : 0;
      max = Math.max(max, getal);
      const vol = getal > this._inst.drempel;
      for (const s of t.querySelectorAll('span')) {
        if (s.children.length || !/^\[?\d+\]?$/.test(s.textContent.trim())) continue;
        if (vol && !s.hasAttribute('data-owt-vol')) s.setAttribute('data-owt-vol', '');
        if (!vol && s.hasAttribute('data-owt-vol')) s.removeAttribute('data-owt-vol');
      }
    }
    if (max > this._inst.drempel) this.misschienMelden(max);
    this._aantal = max;
  },

  async misschienMelden(aantal) {
    if (this._meldBezig || !this._inst.meldMin || document.getElementById('owt-opruim')) return;
    this._meldBezig = true;
    try {
      const { opruimMelding = 0 } = await chrome.storage.local.get('opruimMelding');
      if (Date.now() - opruimMelding < this._inst.meldMin * 60 * 1000) return;
      await chrome.storage.local.set({ opruimMelding: Date.now() });
      this.toonMelding(aantal);
    } catch { /* extensie herladen */ } finally { this._meldBezig = false; }
  },

  /* Andere melding dan de vorige keer (index in chrome.storage.local `opruimLaatste`). */
  async kiesMelding() {
    let vorige = -1;
    try { ({ opruimLaatste: vorige = -1 } = await chrome.storage.local.get('opruimLaatste')); } catch { /* herladen */ }
    let i = Math.floor(Math.random() * this.MELDINGEN.length);
    if (i === vorige) i = (i + 1 + Math.floor(Math.random() * (this.MELDINGEN.length - 1))) % this.MELDINGEN.length;
    chrome.storage.local.set({ opruimLaatste: i }).catch(() => {});
    return this.MELDINGEN[i];
  },

  async toonMelding(aantal) {
    const { el } = Hulp;
    document.getElementById('owt-opruim')?.remove();
    const vul = (t) => t.replace(/\{aantal\}/g, aantal).replace(/\{drempel\}/g, this._inst.drempel)
      .replace(/\{teveel\}/g, Math.max(0, aantal - this._inst.drempel));
    const [titel, tekst, knopTekst] = await this.kiesMelding();
    const sluit = () => doos.remove();
    const knop = el('button', { class: 'owt-opruim-knop', type: 'button', text: knopTekst });
    knop.addEventListener('click', sluit);
    const doos = el('div', { id: 'owt-opruim', role: 'alertdialog', 'aria-label': 'Inbox opruimen' });
    const kaart = el('div', { class: 'owt-opruim-kaart' });
    kaart.append(
      el('div', { class: 'owt-opruim-titel', text: vul(titel) }),
      el('div', { class: 'owt-opruim-tekst', text: vul(tekst) }),
      knop,
    );
    doos.append(kaart);
    doos.addEventListener('click', (e) => { if (e.target === doos) sluit(); });
    document.body.append(doos);
    knop.focus();
  },

  straks(ms) { clearTimeout(this._straks); this._straks = setTimeout(() => this.haal(), ms); },

  async haal() {
    if (this._bezig) return;
    const namen = Hulp.favorietLabels().map((x) => x.naam);
    if (!namen.length) { this.straks(5000); return; }   // mappenlijst nog niet getekend
    this._bezig = true;
    const a = await Hulp.api('labelTellers', { namen }, 15000);
    this._bezig = false;
    if (!a.ok) {
      // Nog geen verzoek van Outlook gezien (geen sessie): dan kan de brug nog niet vragen; straks nog eens.
      if (a.fout === 'geen-sessie') { this.straks(10000); return; }
      Hulp.log('teller', 'TELLER-OPHALEN', { fout: String(a.fout).slice(0, 40) });
      return;
    }
    const tel = {};
    for (const [naam, r] of Object.entries(a.data?.tellers || {})) if (r?.n) tel[naam.toLowerCase()] = r.meer ? `${r.n}+` : String(r.n);
    this._tel = tel;
    this.zet();
  },

  destroy() {
    this._stop?.();
    clearInterval(this._interval);
    clearTimeout(this._straks);
    clearTimeout(this._nog);
    document.removeEventListener('owt-brug-sessie', this._sessie);
    chrome.storage.onChanged.removeListener(this._wijz);
    chrome.runtime.onMessage.removeListener(this._voorbeeld);
    document.querySelectorAll('[data-owt-teller]').forEach((n) => n.removeAttribute('data-owt-teller'));
    document.querySelectorAll('[data-owt-vol]').forEach((n) => n.removeAttribute('data-owt-vol'));
    document.getElementById('owt-opruim')?.remove();
  },
});
