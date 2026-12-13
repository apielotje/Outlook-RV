/* Interface opschonen. De vaste verberg-lijst staat in stijl.css en geldt al vanaf het laden (geen flikkering);
 * staat de module uit, dan zet deze module html[data-owt-schoon-uit] en toont stijl.css alles weer.
 * Eigen extra selectors (Gegevens > verbergen) komen in een <style> die deze module bijhoudt. */
Ext.register({
  id: 'opschonen',
  init(Ext) { Ext.root.removeAttribute('data-owt-schoon-uit'); this.update(Ext); },
  update(Ext) {
    const sels = (Ext.gegevens.verbergen || []).filter(Boolean);
    let st = document.getElementById('owt-verbergen');
    if (!st) { st = document.createElement('style'); st.id = 'owt-verbergen'; (document.head || Ext.root).append(st); }
    st.textContent = sels.length ? `${sels.join(',\n')} { display: none !important; }` : '';
  },
  destroy(Ext) {
    Ext.root.setAttribute('data-owt-schoon-uit', '');
    document.getElementById('owt-verbergen')?.remove();
  },
});
// Standaard aan: pas als de instellingen zeggen dat hij uit staat, gaat het attribuut erop (zie destroy).
