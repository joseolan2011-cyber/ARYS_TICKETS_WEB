/** Piloto independiente: no consulta ventas reales. */
function doGet() {
  const ticket = {
    folio: 'PRUEBA-001',
    date: Utilities.formatDate(new Date(), 'America/Mexico_City', 'dd/MM/yyyy HH:mm'),
    customer: 'Público General',
    items: [
      {name: 'Agua 20 Litros', qty: 2, unitCents: 2500},
      {name: 'SuperIce', qty: 5, unitCents: 500}
    ],
    isDemo: true
  };
  ticket.totalCents = ticket.items.reduce((total, item) => total + item.qty * item.unitCents, 0);
  const tpl = HtmlService.createTemplateFromFile('Ticket');
  tpl.ticket = ticket;
  tpl.publicUrl = ScriptApp.getService().getUrl() || '';
  return tpl.evaluate().setTitle('ARYS | Ticket de venta - Prueba')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
