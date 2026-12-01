/**
 * NEBLINA · Pedidos por QR — backend en Google Apps Script (API con respuestas JSON)
 *
 * Las páginas (index.html y caja.html) viven en Netlify y llaman a esta
 * Web App con fetch(). Este script solo guarda datos y responde JSON.
 *
 * Debe crearse DESDE la hoja de cálculo: Extensiones → Apps Script.
 * Pestañas que usa: Menu, Pedidos y Mesas (se crean con la función configurar).
 *
 * Propiedades del script (Configuración del proyecto → Propiedades del script):
 *   CAJA_PASS        → contraseña de la caja (nunca va en el código)
 *   MP_ACCESS_TOKEN  → Access Token de Mercado Pago (opcional)
 *   SITIO_URL        → dirección de tu sitio en Netlify, ej. https://neblina.netlify.app
 *                      (a donde regresa el cliente después de pagar en Mercado Pago)
 *
 * Implementación: Implementar → Nueva implementación → Aplicación web
 *   Ejecutar como:      Yo
 *   Quién tiene acceso: Cualquier persona      <- importante
 *
 * Importante: las páginas mandan las peticiones como texto plano (sin el
 * encabezado application/json). Así el navegador no hace "preflight" y no
 * falla por CORS. No agregues ese encabezado en el fetch.
 */

const TZ = 'America/Mexico_City';
const TOTAL_MESAS = 15;
const MAX_ITEMS = 40;

// Los nombres de las columnas no se deben cambiar en la hoja.
const H_MENU = ['Categoria', 'Producto', 'Precio', 'Disponible'];
const H_PED = ['ID', 'Fecha', 'Mesa', 'Cliente', 'WhatsApp', 'Pedido', 'Total', 'Metodo', 'Pago', 'Estado', 'Sesion', 'ItemsJSON'];
const H_MESAS = ['Mesa', 'Sesion', 'Clientes', 'Desde'];
const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

/* ───────────── Entrada de la Web App (JSON) ───────────── */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// GET: solo lecturas públicas.
//   .../exec                              → comprobación de que el servicio está en línea
//   .../exec?accion=inicio                → menú, mesas ocupadas y datos básicos
//   .../exec?accion=estadoPedido&id=..&w=.. → estado de un pedido
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (!p.accion) return json_({ ok: true, data: { servicio: 'Neblina · Pedidos por QR', estado: 'en línea' } });
    if (p.accion === 'inicio') return json_({ ok: true, data: api_inicio() });
    if (p.accion === 'estadoPedido') return json_({ ok: true, data: api_estadoPedido(p.id, p.w) });
    throw new Error('Esta acción solo funciona con POST');
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

// POST: todas las acciones. Cuerpo: {"accion":"...", ...datos}
function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    return json_({ ok: true, data: ruta_(d) });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function ruta_(d) {
  switch (d.accion) {
    // Cliente
    case 'inicio':          return api_inicio();
    case 'registrar':       return api_registrar(d.n, d.w, d.mesa, d.anterior);
    case 'crearPedido':     return api_crearPedido(d.pedido);
    case 'estadoPedido':    return api_estadoPedido(d.id, d.w);
    // Caja (todas piden la contraseña en d.pass)
    case 'cajaDatos':       return caja_datos(d.pass);
    case 'cajaPago':        return caja_pago(d.pass, d.id, !!d.pagado);
    case 'cajaEstado':      return caja_estado(d.pass, d.id, d.estado);
    case 'cajaCancelar':    return caja_cancelar(d.pass, d.id);
    case 'cajaLiberar':     return caja_liberar(d.pass, d.mesa);
    case 'cajaDisponible':  return caja_disponible(d.pass, d.fila, !!d.disponible);
    default: throw new Error('Acción desconocida');
  }
}

/* ───────────── Preparación (ejecutar UNA vez) ───────────── */

function configurar() {
  const menu = hoja_('Menu', H_MENU);
  if (menu.getLastRow() < 2) {
    menu.getRange(2, 1, 8, 4).setValues([
      ['Bebidas', 'Michelada Neblina', 95, 'SI'],
      ['Bebidas', 'Mezcal sunrise', 130, 'SI'],
      ['Bebidas', 'Limonada de pepino', 55, 'SI'],
      ['Comida', 'Tacos de cochinita', 120, 'SI'],
      ['Comida', 'Alitas Neblina', 140, 'SI'],
      ['Comida', 'Nachos con queso', 110, 'SI'],
      ['Postres', 'Helado de vainilla', 70, 'SI'],
      ['Postres', 'Pastel de elote', 85, 'SI']
    ]);
  }
  menu.getRange('D2:D500').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['SI', 'NO'], true).setAllowInvalid(false).build()
  );
  menu.setColumnWidth(2, 240);

  const ped = hoja_('Pedidos', H_PED);
  ['B:B', 'E:E', 'K:K'].forEach(r => ped.getRange(r).setNumberFormat('@'));
  const mes = hoja_('Mesas', H_MESAS);
  ['B:B', 'D:D'].forEach(r => mes.getRange(r).setNumberFormat('@'));

  if (!PropertiesService.getScriptProperties().getProperty('CAJA_PASS')) {
    Logger.log('Falta crear la propiedad CAJA_PASS (contraseña de caja) en Propiedades del script.');
  } else {
    Logger.log('Listo: hojas creadas y contraseña de caja configurada.');
  }
}

/* ───────────── Utilidades ───────────── */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function hoja_(nombre, cab) {
  let h = ss_().getSheetByName(nombre);
  if (!h) h = ss_().insertSheet(nombre);
  if (h.getLastRow() === 0) {
    h.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

function filas_(h) {
  const v = h.getDataRange().getValues();
  const cab = v.shift().map(c => String(c).trim());
  const out = [];
  v.forEach((r, i) => {
    if (r.every(c => String(c).trim() === '')) return;
    const o = { _fila: i + 2 };
    cab.forEach((c, j) => { o[c] = r[j]; });
    out.push(o);
  });
  return out;
}

function conLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

function stamp_() {
  const d = new Date();
  const mes = MESES[Number(Utilities.formatDate(d, TZ, 'M')) - 1];
  return Utilities.formatDate(d, TZ, 'd') + ' ' + mes + ', ' + Utilities.formatDate(d, TZ, 'h:mm a');
}

function siguiente_() {
  const p = PropertiesService.getScriptProperties();
  const n = Number(p.getProperty('SEQ') || 100) + 1;
  p.setProperty('SEQ', String(n));
  return n;
}

function colPed_(nombre) { return H_PED.indexOf(nombre) + 1; }

/* ───────────── Lectura de datos ───────────── */

function menu_(incluirAgotados) {
  return filas_(hoja_('Menu', H_MENU))
    .map(o => ({
      fila: o._fila,
      cat: String(o.Categoria).trim(),
      n: String(o.Producto).trim(),
      p: Number(String(o.Precio).replace(',', '.')),
      ok: String(o.Disponible).trim().toUpperCase() !== 'NO'
    }))
    .filter(i => i.n && i.cat && !isNaN(i.p) && (incluirAgotados || i.ok));
}

function pedidos_() {
  return filas_(hoja_('Pedidos', H_PED)).map(o => ({
    fila: o._fila,
    id: String(o.ID),
    f: String(o.Fecha),
    mesa: String(o.Mesa),
    n: String(o.Cliente),
    w: String(o.WhatsApp),
    txt: String(o.Pedido),
    total: Number(o.Total),
    metodo: String(o.Metodo),
    pago: String(o.Pago),
    estado: String(o.Estado),
    sid: String(o.Sesion),
    items: JSON.parse(o.ItemsJSON || '[]')
  }));
}

function mesas_() {
  return filas_(hoja_('Mesas', H_MESAS)).map(o => ({
    fila: o._fila,
    mesa: String(o.Mesa),
    sid: String(o.Sesion),
    cl: JSON.parse(o.Clientes || '[]')
  }));
}

/* ───────────── Mesas ───────────── */

function ocupar_(mesa, n, w) {
  const h = hoja_('Mesas', H_MESAS);
  const x = mesas_().find(m => m.mesa === mesa);
  if (!x) {
    h.appendRow([mesa, String(Date.now()), JSON.stringify([{ n: n, w: w }]), stamp_()]);
    return;
  }
  if (!x.cl.some(c => c.w === w)) {
    x.cl.push({ n: n, w: w });
    h.getRange(x.fila, 3).setValue(JSON.stringify(x.cl));
  }
}

function salir_(mesa, w) {
  const x = mesas_().find(m => m.mesa === mesa);
  if (!x) return;
  if (pedidos_().some(p => p.sid === x.sid && p.w === w)) return; // ya pidió: se queda en la mesa
  x.cl = x.cl.filter(c => c.w !== w);
  const h = hoja_('Mesas', H_MESAS);
  if (!x.cl.length) h.deleteRow(x.fila);
  else h.getRange(x.fila, 3).setValue(JSON.stringify(x.cl));
}

function porLiberar_(x, ps) {
  return ps.length > 0 &&
    ps.every(p => p.pago !== 'Pendiente') &&
    x.cl.every(c => ps.some(p => p.w === c.w));
}

function checkLiberar_(mesa) {
  const x = mesas_().find(m => m.mesa === mesa);
  if (!x) return;
  const ps = pedidos_().filter(p => p.sid === x.sid && p.estado !== 'Cancelado');
  if (porLiberar_(x, ps)) hoja_('Mesas', H_MESAS).deleteRow(x.fila);
}

/* ───────────── Validaciones ───────────── */

function validarCliente_(n, w, mesa) {
  n = String(n || '').trim();
  w = String(w || '').replace(/\D/g, '');
  mesa = String(mesa || '');
  if (n.length < 2 || n.length > 40) throw new Error('Escribe tu nombre');
  if (!/^\d{10}$/.test(w)) throw new Error('Tu WhatsApp debe tener 10 dígitos');
  const num = Number(mesa.slice(1));
  if (!/^M\d{1,2}$/.test(mesa) || num < 1 || num > TOTAL_MESAS) throw new Error('Elige tu mesa');
  return { n: n, w: w, mesa: mesa };
}

/* ───────────── API del cliente ───────────── */

function api_inicio() {
  const ocupadas = {};
  mesas_().forEach(m => { ocupadas[m.mesa] = m.cl.length; });
  return {
    menu: menu_(false).map(i => ({ cat: i.cat, n: i.n, p: i.p })),
    ocupadas: ocupadas,
    totalMesas: TOTAL_MESAS,
    mp: !!mpToken_() && !!sitio_()
  };
}

function api_registrar(n, w, mesa, anterior) {
  return conLock_(() => {
    const c = validarCliente_(n, w, mesa);
    if (anterior && anterior.m && anterior.w && anterior.m !== c.mesa) {
      salir_(String(anterior.m), String(anterior.w));
    }
    ocupar_(c.mesa, c.n, c.w);
    return { ok: true };
  });
}

function api_crearPedido(d) {
  return conLock_(() => {
    const c = validarCliente_(d && d.n, d && d.w, d && d.m);
    const menu = menu_(true);
    const items = [];
    const pedidos = (d && d.items) || [];
    if (!pedidos.length || pedidos.length > MAX_ITEMS) throw new Error('Tu pedido está vacío');

    pedidos.forEach(it => {
      const q = Math.floor(Number(it.q));
      const prod = menu.find(x => x.n.toLowerCase() === String(it.n).trim().toLowerCase());
      if (!prod || !prod.ok) throw new Error('"' + it.n + '" ya no está disponible. Vuelve al menú y revisa tu pedido.');
      if (!(q > 0 && q <= 20)) throw new Error('Cantidad no válida en "' + prod.n + '"');
      items.push({ n: prod.n, q: q, p: prod.p }); // el precio sale de la hoja, no del celular
    });

    const linea = d.metodo === 'linea';
    const total = items.reduce((a, i) => a + i.q * i.p, 0);
    const id = 'NB-' + siguiente_();
    const fecha = stamp_();
    const link = linea ? crearPreferencia_(id, items) : ''; // si falla, el pedido no se guarda
    const metodo = linea ? 'Mercado Pago' : 'Pagar en caja';

    ocupar_(c.mesa, c.n, c.w);
    const x = mesas_().find(m => m.mesa === c.mesa);

    hoja_('Pedidos', H_PED).appendRow([
      id, fecha, c.mesa, c.n, c.w,
      items.map(i => i.q + ' × ' + i.n).join('; '),
      total, metodo, 'Pendiente', 'Esperando pago',
      x.sid, JSON.stringify(items)
    ]);
    if (linea) CacheService.getScriptCache().put('mpv_' + id, '1', 5400); // se revisa su pago por 90 min

    return { id: id, f: fecha, mesa: c.mesa, n: c.n, w: c.w, items: items, total: total,
             metodo: metodo, link: link, estado: 'Esperando pago', pago: 'Pendiente' };
  });
}

function api_estadoPedido(id, w) {
  let p = pedidos_().find(x => x.id === String(id) && x.w === String(w));
  if (p && p.metodo === 'Mercado Pago' && p.pago === 'Pendiente') {
    verificarPago_(p);
    p = pedidos_().find(x => x.id === String(id) && x.w === String(w));
  }
  return p ? { estado: p.estado, pago: p.pago } : null;
}

/* ───────────── Mercado Pago ───────────── */

function mpToken_() { return PropertiesService.getScriptProperties().getProperty('MP_ACCESS_TOKEN'); }
function sitio_() { return (PropertiesService.getScriptProperties().getProperty('SITIO_URL') || '').trim().replace(/\/+$/, ''); }

function mp_(url, opciones) {
  const t = mpToken_();
  if (!t) throw new Error('El pago en línea no está disponible por ahora. Paga en caja.');
  const o = Object.assign({ muteHttpExceptions: true, headers: {} }, opciones || {});
  o.headers.Authorization = 'Bearer ' + t;
  const r = UrlFetchApp.fetch(url, o);
  const codigo = r.getResponseCode();
  let cuerpo = {};
  try { cuerpo = JSON.parse(r.getContentText() || '{}'); } catch (e) {}
  if (codigo < 200 || codigo >= 300) {
    console.error('Mercado Pago ' + codigo + ': ' + r.getContentText());
    throw new Error('No se pudo conectar con Mercado Pago. Intenta de nuevo o paga en caja.');
  }
  return cuerpo;
}

// Ejecútala una vez desde el editor: autoriza el acceso externo y prueba tu Access Token.
function probarMercadoPago() {
  const u = mp_('https://api.mercadopago.com/users/me');
  Logger.log('Conectado a Mercado Pago como: ' + u.nickname + ' (' + u.site_id + ')');
}

function crearPreferencia_(id, items) {
  const base = sitio_();
  if (!base) {
    console.error('Falta la propiedad SITIO_URL (dirección de tu sitio en Netlify)');
    throw new Error('El pago en línea no está disponible por ahora. Paga en caja.');
  }
  const pref = mp_('https://api.mercadopago.com/checkout/preferences', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      items: items.map(i => ({ title: i.n, quantity: i.q, unit_price: i.p, currency_id: 'MXN' })),
      external_reference: id,
      statement_descriptor: 'NEBLINA',
      binary_mode: true, // el pago se aprueba o se rechaza; nunca queda "pendiente"
      payment_methods: { excluded_payment_types: [{ id: 'ticket' }, { id: 'atm' }] },
      back_urls: { success: base + '/?pago=ok', failure: base + '/?pago=error', pending: base + '/?pago=pendiente' },
      auto_return: 'approved'
    })
  });
  if (!pref.init_point) throw new Error('No se pudo generar el enlace de pago');
  return pref.init_point;
}

// Pregunta a Mercado Pago si el pedido ya tiene un pago aprobado por el monto correcto.
function verificarPago_(p) {
  if (p.metodo !== 'Mercado Pago' || p.pago !== 'Pendiente' || p.estado === 'Cancelado') return;
  const cache = CacheService.getScriptCache();
  if (!cache.get('mpv_' + p.id)) return;      // solo pedidos recientes
  if (cache.get('mpc_' + p.id)) return;       // máximo una consulta cada 12 s por pedido
  cache.put('mpc_' + p.id, '1', 12);
  let res;
  try {
    res = mp_('https://api.mercadopago.com/v1/payments/search?sort=date_created&criteria=desc&external_reference=' + encodeURIComponent(p.id));
  } catch (e) { return; }
  const aprobado = (res.results || []).some(x =>
    x.external_reference === p.id && x.status === 'approved' && Number(x.transaction_amount) >= p.total);
  if (!aprobado) return;
  conLock_(() => {
    const q = pedidos_().find(x => x.id === p.id);
    if (!q || q.pago !== 'Pendiente') return;
    const h = hoja_('Pedidos', H_PED);
    h.getRange(q.fila, colPed_('Pago')).setValue('Pagado en línea');
    if (q.estado === 'Esperando pago') h.getRange(q.fila, colPed_('Estado')).setValue('En preparación');
    checkLiberar_(q.mesa);
  });
}

function verificarPendientes_() {
  if (!mpToken_()) return;
  pedidos_().filter(p => p.metodo === 'Mercado Pago' && p.pago === 'Pendiente').slice(-8).forEach(verificarPago_);
}

/* ───────────── API de caja (todas piden contraseña) ───────────── */

function auth_(pass) {
  const real = PropertiesService.getScriptProperties().getProperty('CAJA_PASS');
  if (!real) throw new Error('Falta configurar CAJA_PASS en las propiedades del script');
  if (String(pass) !== real) {
    Utilities.sleep(1500); // frena los intentos de adivinar la contraseña
    throw new Error('Contraseña incorrecta');
  }
}

function datos_() {
  const peds = pedidos_();
  const mesas = mesas_().map(x => {
    const ps = peds.filter(p => p.sid === x.sid && p.estado !== 'Cancelado');
    return {
      mesa: x.mesa,
      nombres: x.cl.map(c => c.n),
      personas: x.cl.length,
      saldo: ps.filter(p => p.pago === 'Pendiente').reduce((a, p) => a + p.total, 0),
      porLiberar: porLiberar_(x, ps)
    };
  });
  return {
    pedidos: peds.reverse().slice(0, 150),
    mesas: mesas,
    menu: menu_(true),
    hoja: ss_().getUrl(),
    totalMesas: TOTAL_MESAS
  };
}

function caja_datos(pass) {
  auth_(pass);
  verificarPendientes_();
  return datos_();
}

function caja_pago(pass, id, pagado) {
  auth_(pass);
  return conLock_(() => {
    const p = pedidos_().find(x => x.id === String(id));
    if (!p) throw new Error('No encontré el pedido ' + id);
    if (p.estado === 'Cancelado') throw new Error('Este pedido está cancelado');
    const h = hoja_('Pedidos', H_PED);
    if (pagado) {
      h.getRange(p.fila, colPed_('Pago')).setValue('Pagado');
      if (p.estado === 'Esperando pago') h.getRange(p.fila, colPed_('Estado')).setValue('En preparación');
      checkLiberar_(p.mesa);
    } else {
      if (p.pago === 'Pagado en línea') throw new Error('Este pago se hizo con Mercado Pago y no se puede quitar desde aquí');
      h.getRange(p.fila, colPed_('Pago')).setValue('Pendiente');
      if (p.estado === 'En preparación') h.getRange(p.fila, colPed_('Estado')).setValue('Esperando pago');
      if (!mesas_().some(m => m.mesa === p.mesa)) { // si se liberó la mesa, se vuelve a ocupar
        hoja_('Mesas', H_MESAS).appendRow([p.mesa, p.sid, JSON.stringify([{ n: p.n, w: p.w }]), stamp_()]);
      }
    }
    return datos_();
  });
}

function caja_estado(pass, id, estado) {
  auth_(pass);
  return conLock_(() => {
    if (['En preparación', 'Listo', 'Entregado'].indexOf(estado) < 0) throw new Error('Estado no válido');
    const p = pedidos_().find(x => x.id === String(id));
    if (!p) throw new Error('No encontré el pedido ' + id);
    if (p.pago === 'Pendiente') throw new Error('Primero registra el pago de este pedido');
    hoja_('Pedidos', H_PED).getRange(p.fila, colPed_('Estado')).setValue(estado);
    return datos_();
  });
}

function caja_cancelar(pass, id) {
  auth_(pass);
  return conLock_(() => {
    const p = pedidos_().find(x => x.id === String(id));
    if (!p) throw new Error('No encontré el pedido ' + id);
    if (p.pago !== 'Pendiente') throw new Error('Un pedido pagado no se puede cancelar');
    hoja_('Pedidos', H_PED).getRange(p.fila, colPed_('Estado')).setValue('Cancelado');
    checkLiberar_(p.mesa);
    return datos_();
  });
}

function caja_liberar(pass, mesa) {
  auth_(pass);
  return conLock_(() => {
    const x = mesas_().find(m => m.mesa === String(mesa));
    if (x) hoja_('Mesas', H_MESAS).deleteRow(x.fila);
    return datos_();
  });
}

function caja_disponible(pass, fila, disponible) {
  auth_(pass);
  return conLock_(() => {
    const h = hoja_('Menu', H_MENU);
    fila = Number(fila);
    if (!(fila >= 2 && fila <= h.getLastRow())) throw new Error('Producto no encontrado');
    h.getRange(fila, 4).setValue(disponible ? 'SI' : 'NO');
    return datos_();
  });
}
