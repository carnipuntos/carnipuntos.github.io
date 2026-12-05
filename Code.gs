/**
 * CLUB DEL CORTE — Club de puntos para carnicerías (Google Sheets + Apps Script)
 * ----------------------------------------------------
 * 1) Crear una planilla de Google nueva (una por carnicería).
 * 2) Extensiones > Apps Script > pegar TODO este código.
 * 3) Ejecutar la función "configurarPlanilla" una vez (acepta los permisos).
 * 4) Implementar > Nueva implementación > Aplicación web
 *      Ejecutar como: Yo   |   Quién tiene acceso: Cualquier usuario
 * 5) Copiar la URL que termina en /exec y pegarla en index.html (API_URL).
 */

var HOJAS = {
  config: ['Clave', 'Valor'],
  clientes: ['Nro', 'Nombre', 'DNI', 'Telefono', 'Email', 'Puntos', 'TotalGastado', 'Alta', 'UltimoMovimiento'],
  movimientos: ['Fecha', 'Nro', 'Nombre', 'Tipo', 'Monto', 'Puntos', 'Detalle', 'SaldoPuntos'],
  premios: ['Id', 'Premio', 'Puntos', 'Activo']
};
var NOMBRES = { config: 'Config', clientes: 'Clientes', movimientos: 'Movimientos', premios: 'Premios' };

function configurarPlanilla() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(function (k) {
    var sh = ss.getSheetByName(NOMBRES[k]) || ss.insertSheet(NOMBRES[k]);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HOJAS[k]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HOJAS[k].length).setFontWeight('bold').setBackground('#b3261e').setFontColor('#ffffff');
    }
  });
  var cfg = ss.getSheetByName('Config');
  if (cfg.getLastRow() === 1) {
    cfg.getRange(2, 1, 4, 2).setValues([
      ['nombre', 'Carnicería Demo'],
      ['pesosPorPunto', 1000],
      ['pin', '1234'],
      ['primerNro', 1001]
    ]);
  }
  var pr = ss.getSheetByName('Premios');
  if (pr.getLastRow() === 1) {
    pr.getRange(2, 1, 5, 4).setValues([
      [1, '1 kg de chorizo', 30, true],
      [2, '1 kg de milanesas', 60, true],
      [3, '1 kg de vacío', 90, true],
      [4, 'Kit parrillero (asado + chori + morcilla)', 150, true],
      [5, '2 kg de asado', 220, true]
    ]);
  }
  var hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 4 && hoja1.getLastRow() === 0) ss.deleteSheet(hoja1);
  MailApp.getRemainingDailyQuota();
}

/* ---------- Entrada web ---------- */
function doGet(e) {
  return salida({ ok: true, app: 'Club del Corte' });
}

function doPost(e) {
  var r;
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    r = enrutar(body.accion, body.datos || {});
  } catch (err) {
    r = { ok: false, error: String(err.message || err) };
  }
  return salida(r);
}

function salida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function enrutar(accion, d) {
  var publicas = { info: info, registrar: registrar, consultar: consultar };
  if (publicas[accion]) return publicas[accion](d);
  var admin = {
    login: function () { return { ok: true }; },
    clientes: listarClientes, sumar: sumar, canjear: canjear,
    movimientos: movimientosCliente, guardarPremios: guardarPremios,
    guardarConfig: guardarConfig, editarCliente: editarCliente,
    cuotaMail: cuotaMail, mailMasivo: mailMasivo
  };
  if (!admin[accion]) return { ok: false, error: 'Acción desconocida' };
  if (String(d.pin || '') !== String(cfg().pin)) return { ok: false, error: 'PIN incorrecto' };
  return admin[accion](d);
}

/* ---------- Utilidades ---------- */
function hoja(k) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRES[k]); }
function filas(k) {
  var v = hoja(k).getDataRange().getValues();
  var h = v.shift();
  return v.map(function (f, i) {
    var o = { _fila: i + 2 };
    h.forEach(function (c, j) { o[c] = f[j]; });
    return o;
  });
}
function cfg() {
  var o = {};
  filas('config').forEach(function (r) { o[r.Clave] = r.Valor; });
  o.pesosPorPunto = Number(o.pesosPorPunto) || 1000;
  return o;
}
function setCfg(clave, valor) {
  var sh = hoja('config');
  var r = filas('config').filter(function (x) { return x.Clave === clave; })[0];
  if (r) sh.getRange(r._fila, 2).setValue(valor); else sh.appendRow([clave, valor]);
}
function soloNum(s) { return String(s || '').replace(/\D/g, ''); }
function premiosActivos() {
  return filas('premios')
    .filter(function (p) { return p.Premio && (p.Activo === true || String(p.Activo).toUpperCase() === 'TRUE' || p.Activo === 'SI'); })
    .map(function (p) { return { id: p.Id, premio: p.Premio, puntos: Number(p.Puntos) || 0 }; })
    .sort(function (a, b) { return a.puntos - b.puntos; });
}
function clientePublico(c) {
  return { nro: c.Nro, nombre: c.Nombre, puntos: Number(c.Puntos) || 0 };
}
function clienteCompleto(c) {
  return {
    nro: c.Nro, nombre: c.Nombre, dni: String(c.DNI || ''), telefono: String(c.Telefono || ''),
    email: c.Email, puntos: Number(c.Puntos) || 0, gastado: Number(c.TotalGastado) || 0,
    alta: c.Alta ? Utilities.formatDate(new Date(c.Alta), 'America/Argentina/Buenos_Aires', 'dd/MM/yyyy') : '',
    ultimo: c.UltimoMovimiento ? Utilities.formatDate(new Date(c.UltimoMovimiento), 'America/Argentina/Buenos_Aires', 'dd/MM/yyyy') : ''
  };
}
function buscar(q) {
  q = String(q || '').trim().toLowerCase();
  if (q.indexOf('@') > 0) {
    return filas('clientes').filter(function (c) { return String(c.Email).toLowerCase() === q; })[0] || null;
  }
  var n = soloNum(q);
  if (!n) return null;
  return filas('clientes').filter(function (c) {
    return String(c.Nro) === n || soloNum(c.Telefono) === n || (soloNum(c.DNI) && soloNum(c.DNI) === n);
  })[0] || null;
}
function registrarMov(c, tipo, monto, puntos, detalle, saldo) {
  hoja('movimientos').appendRow([new Date(), c.Nro, c.Nombre, tipo, monto, puntos, detalle || '', saldo]);
}

/* ---------- Públicas ---------- */
function info() {
  var c = cfg();
  return { ok: true, nombre: c.nombre, pesosPorPunto: c.pesosPorPunto, premios: premiosActivos() };
}

function registrar(d) {
  var nombre = String(d.nombre || '').trim();
  var tel = soloNum(d.telefono);
  var email = String(d.email || '').trim().toLowerCase();
  var dni = soloNum(d.dni);
  if (nombre.length < 2) return { ok: false, error: 'Falta el nombre' };
  if (tel.length < 8) return { ok: false, error: 'Revisá el teléfono' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: 'Revisá el mail' };

  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var todos = filas('clientes');
    var ya = todos.filter(function (c) {
      return soloNum(c.Telefono) === tel || String(c.Email).toLowerCase() === email || (dni && soloNum(c.DNI) === dni);
    })[0];
    if (ya) return { ok: true, existente: true, cliente: clientePublico(ya), premios: premiosActivos() };

    var conf = cfg();
    var max = todos.reduce(function (m, c) { return Math.max(m, Number(c.Nro) || 0); }, (Number(conf.primerNro) || 1001) - 1);
    var nro = max + 1;
    var ahora = new Date();
    hoja('clientes').appendRow([nro, nombre, "'" + dni, "'" + tel, email, 0, 0, ahora, ahora]);
    var c = { Nro: nro, Nombre: nombre, Puntos: 0 };
    mail(email, '¡Bienvenido/a a los puntos de ' + conf.nombre + '!',
      '<p>Hola <b>' + esc(nombre) + '</b>, ya estás registrado/a.</p>' +
      '<p style="font-size:22px">Tu número de cliente es <b>' + nro + '</b></p>' +
      '<p>Decilo en el mostrador en cada compra (o tu teléfono) y sumás puntos: cada $' +
      conf.pesosPorPunto.toLocaleString('es-AR') + ' = 1 punto.</p>' + tablaPremiosHtml());
    return { ok: true, cliente: clientePublico(c), premios: premiosActivos() };
  } finally { lock.releaseLock(); }
}

function consultar(d) {
  var c = buscar(d.q);
  if (!c) return { ok: false, error: 'No encontramos ese cliente' };
  return { ok: true, cliente: clientePublico(c), premios: premiosActivos(), nombreLocal: cfg().nombre };
}

/* ---------- Carnicería (con PIN) ---------- */
function listarClientes() {
  return { ok: true, clientes: filas('clientes').filter(function (c) { return c.Nro; }).map(clienteCompleto), premios: premiosActivos(), config: { nombre: cfg().nombre, pesosPorPunto: cfg().pesosPorPunto } };
}

function sumar(d) {
  var monto = Math.round(Number(d.monto));
  if (!(monto > 0)) return { ok: false, error: 'Monto inválido' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var c = buscar(d.nro);
    if (!c) return { ok: false, error: 'Cliente no encontrado' };
    var conf = cfg();
    var pts = Math.floor(monto / conf.pesosPorPunto);
    var saldo = (Number(c.Puntos) || 0) + pts;
    var sh = hoja('clientes');
    sh.getRange(c._fila, 6, 1, 2).setValues([[saldo, (Number(c.TotalGastado) || 0) + monto]]);
    sh.getRange(c._fila, 9).setValue(new Date());
    registrarMov(c, 'SUMA', monto, pts, d.detalle, saldo);
    var siguiente = premiosActivos().filter(function (p) { return p.puntos > saldo; })[0];
    var canjeables = premiosActivos().filter(function (p) { return p.puntos <= saldo; });
    mail(c.Email, '¡Sumaste ' + pts + ' puntos en ' + conf.nombre + '!',
      '<p>Hola <b>' + esc(c.Nombre) + '</b>, gracias por tu compra de <b>$' + monto.toLocaleString('es-AR') + '</b>.</p>' +
      '<p style="font-size:20px">Sumaste <b>' + pts + ' puntos</b>.<br>Ahora tenés <b>' + saldo + ' puntos</b>.</p>' +
      (canjeables.length ? '<p>🎁 Ya podés canjear: <b>' + esc(canjeables[canjeables.length - 1].premio) + '</b> (o cualquiera de menos puntos).</p>' : '') +
      (siguiente ? '<p>Te faltan <b>' + (siguiente.puntos - saldo) + ' puntos</b> para: ' + esc(siguiente.premio) + '.</p>' : '') +
      '<p style="color:#777">Cliente N° ' + c.Nro + '</p>');
    return { ok: true, puntosSumados: pts, saldo: saldo };
  } finally { lock.releaseLock(); }
}

function canjear(d) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var c = buscar(d.nro);
    if (!c) return { ok: false, error: 'Cliente no encontrado' };
    var p = premiosActivos().filter(function (x) { return String(x.id) === String(d.premioId); })[0];
    if (!p) return { ok: false, error: 'Premio no encontrado' };
    var actual = Number(c.Puntos) || 0;
    if (actual < p.puntos) return { ok: false, error: 'No le alcanzan los puntos' };
    var saldo = actual - p.puntos;
    hoja('clientes').getRange(c._fila, 6).setValue(saldo);
    hoja('clientes').getRange(c._fila, 9).setValue(new Date());
    registrarMov(c, 'CANJE', 0, -p.puntos, p.premio, saldo);
    mail(c.Email, 'Canjeaste un premio en ' + cfg().nombre,
      '<p>Hola <b>' + esc(c.Nombre) + '</b>, canjeaste <b>' + esc(p.premio) + '</b> por ' + p.puntos + ' puntos. ¡Que lo disfrutes!</p>' +
      '<p>Te quedan <b>' + saldo + ' puntos</b>.</p>');
    return { ok: true, saldo: saldo };
  } finally { lock.releaseLock(); }
}

function movimientosCliente(d) {
  var tz = 'America/Argentina/Buenos_Aires';
  var m = filas('movimientos').filter(function (x) { return String(x.Nro) === String(d.nro); })
    .map(function (x) {
      return { fecha: Utilities.formatDate(new Date(x.Fecha), tz, 'dd/MM/yy HH:mm'), tipo: x.Tipo, monto: Number(x.Monto) || 0, puntos: Number(x.Puntos) || 0, detalle: x.Detalle };
    });
  return { ok: true, movimientos: m.reverse().slice(0, 30) };
}

function editarCliente(d) {
  var c = buscar(d.nro);
  if (!c) return { ok: false, error: 'Cliente no encontrado' };
  var sh = hoja('clientes');
  sh.getRange(c._fila, 2, 1, 4).setValues([[String(d.nombre || c.Nombre), "'" + soloNum(d.dni), "'" + (soloNum(d.telefono) || c.Telefono), String(d.email || c.Email).toLowerCase()]]);
  return { ok: true };
}

function guardarPremios(d) {
  var lista = (d.premios || []).filter(function (p) { return String(p.premio || '').trim(); });
  var sh = hoja('premios');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  if (lista.length) {
    sh.getRange(2, 1, lista.length, 4).setValues(lista.map(function (p, i) {
      return [i + 1, String(p.premio).trim(), Math.max(1, Math.round(Number(p.puntos) || 1)), p.activo !== false];
    }));
  }
  return { ok: true, premios: premiosActivos() };
}

function guardarConfig(d) {
  if (d.nombre) setCfg('nombre', String(d.nombre).trim());
  if (Number(d.pesosPorPunto) > 0) setCfg('pesosPorPunto', Number(d.pesosPorPunto));
  if (d.nuevoPin && String(d.nuevoPin).length >= 4) setCfg('pin', String(d.nuevoPin));
  return { ok: true };
}

/* ---------- Mail a todos los clientes ---------- */
function cuotaMail() {
  return { ok: true, restantes: MailApp.getRemainingDailyQuota() };
}
function mailMasivo(d) {
  var asunto = String(d.asunto || '').trim();
  var mensaje = String(d.mensaje || '').trim();
  if (asunto.length < 2) return { ok: false, error: 'Falta el asunto' };
  if (mensaje.length < 2) return { ok: false, error: 'Falta el mensaje' };
  var filtro = (d.nros || []).map(String);
  var lista = filas('clientes').filter(function (c) {
    return c.Nro && /@/.test(String(c.Email)) && (!filtro.length || filtro.indexOf(String(c.Nro)) >= 0);
  });
  var cupo = MailApp.getRemainingDailyQuota();
  var enviados = 0, fallidos = 0;
  var cuerpo = esc(mensaje).replace(/\n/g, '<br>');
  for (var i = 0; i < lista.length && enviados < cupo; i++) {
    var c = lista[i];
    try {
      mail(c.Email, asunto, '<p>Hola <b>' + esc(c.Nombre) + '</b>,</p><p>' + cuerpo + '</p>' +
        '<p style="color:#777;font-size:13px">Tenés <b>' + (Number(c.Puntos) || 0) + ' puntos</b> · Cliente N° ' + c.Nro + '</p>', true);
      enviados++;
    } catch (e) { fallidos++; }
  }
  hoja('movimientos').appendRow([new Date(), '-', 'TODOS', 'MAIL', 0, 0, asunto + ' (' + enviados + ' enviados)', '']);
  return { ok: true, enviados: enviados, total: lista.length, sinCupo: Math.max(0, lista.length - enviados - fallidos), fallidos: fallidos, restantes: MailApp.getRemainingDailyQuota() };
}

/* ---------- Mails ---------- */
function tablaPremiosHtml() {
  var filasHtml = premiosActivos().map(function (p) {
    return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee">' + esc(p.premio) + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee;text-align:right"><b>' + p.puntos + '</b> pts</td></tr>';
  }).join('');
  return '<table style="border-collapse:collapse;margin-top:8px">' + filasHtml + '</table>';
}
function mail(dest, asunto, html, lanzar) {
  if (!dest) return;
  var nom = cfg().nombre;
  try {
    MailApp.sendEmail({
      to: dest, subject: asunto, name: nom,
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:480px;color:#222">' +
        '<div style="background:#8f1d1a;color:#fff;padding:14px 18px;font-size:18px;font-weight:bold">' + esc(nom) +
        '<div style="font-size:12px;font-weight:normal;opacity:.85">Club del Corte · club de puntos</div></div>' +
        '<div style="padding:16px 18px;border:1px solid #eee;border-top:0">' + html + '</div></div>'
    });
  } catch (e) { console.log('No se pudo mandar el mail: ' + e); if (lanzar) throw e; }
}
function esc(s) { return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
