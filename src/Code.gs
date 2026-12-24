/**
 * Ticket de venta real. Solo consulta, nunca modifica la hoja.
 * El folio y el token deben coincidir con exactamente una fila.
 */
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const id = String(p.venta || '').trim();
    const token = String(p.token || '').trim().toLowerCase();
    if (!/^[A-Za-z0-9_-]{1,100}$/.test(id) || !validToken_(token)) {
      return unavailable_();
    }
    const sheetId = PropertiesService.getScriptProperties().getProperty('REPARTO_SPREADSHEET_ID');
    if (!sheetId) return unavailable_();
    const ticket = loadTicket_(sheetId, id, token);
    if (!ticket) return unavailable_();
    const tpl = HtmlService.createTemplateFromFile('Ticket');
    tpl.ticket = ticket;
    const base = ScriptApp.getService().getUrl();
    tpl.publicUrl = base ? base + '?venta=' + encodeURIComponent(id) + '&token=' + encodeURIComponent(token) : '';
    return tpl.evaluate().setTitle('ARYS | Ticket de venta')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    console.error('No fue posible generar un ticket de venta.');
    return unavailable_();
  }
}

function unavailable_() {
  return HtmlService.createHtmlOutput(
    '<!doctype html><html lang="es"><head><meta name="robots" content="noindex,nofollow">' +
    '<meta name="referrer" content="no-referrer"><style>body{font:16px Arial,sans-serif;max-width:420px;margin:36px auto;padding:20px;color:#172b45}p{line-height:1.5}</style></head>' +
    '<body><h2>Ticket no disponible</h2><p>Si acabas de registrar la venta, sincroniza AppSheet y vuelve a abrir el enlace original.</p></body></html>'
  ).setTitle('ARYS | Ticket no disponible').addMetaTag('viewport','width=device-width, initial-scale=1');
}

function validToken_(token) {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/.test(token);
}

function sameToken_(a,b) {
  if(a.length!==b.length) return false;
  let diff=0;
  for(let i=0;i<a.length;i++) diff |= a.charCodeAt(i)^b.charCodeAt(i);
  return diff===0;
}

function indexHeaders_(header) {
  const result = Object.create(null);
  header.forEach((name,i) => {const key=String(name).trim().toLowerCase(); if(key) result[key]=i;});
  return result;
}

function loadTicket_(sheetId, id, token) {
  const header = Sheets.Spreadsheets.Values.get(sheetId, 'VENTAS!1:1').values || [];
  const columns = indexHeaders_(header[0] || []);
  const required = ['id_venta','cliente','fecha_hora','agua 20 litros','superice','importe','token_ticket','precio_agua_ticket','precio_superice_ticket'];
  if (required.some(name => columns[name] === undefined)) return null;
  // Una lectura de la columna de claves y una única fila. No se transfieren los demás registros.
  const keyColumn = a1Column_(columns.id_venta);
  const list = Sheets.Spreadsheets.Values.get(sheetId, 'VENTAS!'+keyColumn+'2:'+keyColumn, {
    valueRenderOption:'UNFORMATTED_VALUE'
  }).values || [];
  const hits = [];
  list.forEach((r,i) => { if(String(r[0] || '').trim() === id) hits.push(i+2); });
  if(hits.length!==1) return null;
  const end = a1Column_(Math.max(...required.map(n=>columns[n]), columns.telefono_cliente ?? 0));
  const cells = Sheets.Spreadsheets.Values.get(sheetId, 'VENTAS!A'+hits[0]+':'+end+hits[0],{
    valueRenderOption:'UNFORMATTED_VALUE',dateTimeRenderOption:'FORMATTED_STRING'
  }).values || [];
  return buildTicket_(columns, cells[0] || [], id, token);
}

function a1Column_(i){
  let n=i+1,s='';
  while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}
  return s;
}

function cents_(v) {
  if(v === '' || v === undefined || v === null || typeof v==='boolean') return null;
  if(typeof v==='string' && !/^\s*-?\d+(?:\.\d+)?\s*$/.test(v)) return null;
  const n=Number(v);
  return Number.isFinite(n) && n>=0 && n<10000000 ? Math.round(n*100) : null;
}
function quantity_(v) {
  if(v === '' || v === undefined || v === null) return 0;
  const n=Number(v);
  return Number.isInteger(n) && n>=0 && n<=100000? n : null;
}
// El teléfono de la venta es la clave del cliente registrado. Nunca usar otro contacto.
function whatsappPhone_(value) {
  const raw=String(value ?? '').trim();
  if(!/^[+\d()\s-]+$/.test(raw)) return '';
  const digits=raw.replace(/\D/g,'');
  if(/^[2-9]\d{9}$/.test(digits)) return '52'+digits;
  if(/^52[2-9]\d{9}$/.test(digits)) return digits;
  return '';
}
function buildTicket_(columns,row,id,token) {
  const get=k=>row[columns[k]];
  const stored=String(get('token_ticket') || '').trim().toLowerCase();
  if(!validToken_(stored) || !sameToken_(stored,token) || String(get('id_venta')||'').trim()!==id) return null;
  const items=[];
  for(const [name,qtyKey,priceKey] of [
    ['Agua 20 Litros','agua 20 litros','precio_agua_ticket'],
    ['SuperIce','superice','precio_superice_ticket']
  ]){
    const qty=quantity_(get(qtyKey));
    if(qty===null) return null;
    if(!qty) continue;
    const unitCents=cents_(get(priceKey));
    if(unitCents===null) return null;
    items.push({name,qty,unitCents});
  }
  const totalCents=cents_(get('importe'));
  if(!items.length || totalCents===null || totalCents<=0 ||
     items.reduce((sum,item)=>sum+item.qty*item.unitCents,0)!==totalCents) return null;
  return {folio:id,date:String(get('fecha_hora')||'').trim()||'Sin fecha',
    customer:String(get('cliente')||'Cliente').trim().slice(0,200)||'Cliente',
    whatsappPhone:whatsappPhone_(get('telefono_cliente')),
    items,totalCents};
}

/** Ejecutar una sola vez desde el editor bajo la cuenta propietaria. */
function autorizarVentas() {
  const sheetId=PropertiesService.getScriptProperties().getProperty('REPARTO_SPREADSHEET_ID');
  if(!sheetId) throw new Error('Configura la propiedad REPARTO_SPREADSHEET_ID.');
  const headers=Sheets.Spreadsheets.Values.get(sheetId,'VENTAS!1:1').values || [];
  const cols=indexHeaders_(headers[0]||[]);
  if(['id_venta','token_ticket','precio_agua_ticket','precio_superice_ticket'].some(k=>cols[k]===undefined))
    throw new Error('Faltan los encabezados del ticket en VENTAS.');
  console.log('Autorización y encabezados de VENTAS correctos.');
  return true;
}
