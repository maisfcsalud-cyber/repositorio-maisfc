/**
 * Repositorio MAIS-FC · servidor (Google Apps Script, ligado a una hoja de cálculo)
 * API JSON para la página estática (index.html en GitHub Pages).
 * Ingreso: correo autorizado + código de 6 dígitos enviado al correo.
 * La pauta y los enlaces viven en la hoja; la página pública no los contiene.
 */
var H_IND = 'Indicadores', H_PRI = 'Principios', H_ENL = 'Enlaces', H_AUT = 'Autorizados', H_LOG = 'Registro';
var MIN_CODIGO = 10, HORAS_SESION = 6, MAX_INTENTOS = 5, MAX_SOLICITUDES = 3;

function doGet() { return json_({ ok: true, servicio: 'repositorio-maisfc' }); }

function doPost(e) {
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (b.accion) {
      case 'pedirCodigo': return json_(pedirCodigo_(b.email));
      case 'verificarCodigo': return json_(verificarCodigo_(b.email, b.codigo));
      case 'datos': return json_(datos_(b.token));
      case 'abrio': return json_(abrio_(b.token, b.id));
      case 'agregar': return json_(agregar_(b.token, b.enlace || {}));
      case 'quitar': return json_(quitar_(b.token, b.id));
      case 'salir': return json_(salir_(b.token));
      default: return json_({ ok: false, error: 'Acción no válida.' });
    }
  } catch (err) {
    var m = String(err && err.message || err);
    return json_({ ok: false, error: m === 'SESION' ? 'La sesión terminó. Ingrese de nuevo.' : m, sesion: m === 'SESION' });
  }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Ejecute UNA vez desde el editor: crea las hojas que falten y la clave interna. */
function configurar() {
  var ss = SpreadsheetApp.getActive();
  function hoja(n, cab) {
    var h = ss.getSheetByName(n) || ss.insertSheet(n);
    if (h.getLastRow() === 0) { h.appendRow(cab); h.setFrozenRows(1); h.getRange(1, 1, 1, cab.length).setFontWeight('bold'); }
  }
  hoja(H_ENL, ['id', 'indicador', 'nombre', 'url', 'restringido', 'descarga_bloqueada', 'fecha', 'agregado_por']);
  hoja(H_AUT, ['correo', 'nombre', 'rol', 'ver_restringidos', 'vence']);
  hoja(H_LOG, ['fecha', 'correo', 'accion', 'detalle']);
  var a = ss.getSheetByName(H_AUT);
  if (a.getLastRow() === 1) a.appendRow([Session.getEffectiveUser().getEmail(), 'Encargado/a MAIS-FC', 'admin', 'SI', '']);
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PEPPER')) p.setProperty('PEPPER', Utilities.getUuid() + Utilities.getUuid());
  return 'Listo';
}

/* ---------- utilidades ---------- */
function norm_(e) { return String(e || '').trim().toLowerCase(); }
function hash_(s) {
  var pep = PropertiesService.getScriptProperties().getProperty('PEPPER') || '';
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pep + '|' + s, Utilities.Charset.UTF_8);
  return d.map(function (x) { return ('0' + ((x < 0 ? x + 256 : x)).toString(16)).slice(-2); }).join('');
}
function log_(c, a, d) { try { SpreadsheetApp.getActive().getSheetByName(H_LOG).appendRow([new Date(), c || '', a, d || '']); } catch (e) {} }
function usuario_(email) {
  var v = SpreadsheetApp.getActive().getSheetByName(H_AUT).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (norm_(v[i][0]) === email) {
      var ven = v[i][4];
      if (ven instanceof Date) { var f = new Date(ven.getTime()); f.setHours(23, 59, 59, 999); if (f < new Date()) return null; }
      return { correo: email, nombre: String(v[i][1] || ''), rol: norm_(v[i][2]) || 'equipo', ver: String(v[i][3]).toUpperCase() === 'SI' };
    }
  }
  return null;
}
function sesion_(token) {
  var email = token ? CacheService.getScriptCache().get('ses:' + hash_(token)) : null;
  if (!email) throw new Error('SESION');
  var u = usuario_(email);
  if (!u) throw new Error('SESION');
  return u;
}

/* ---------- ingreso con código ---------- */
function pedirCodigo_(email) {
  email = norm_(email);
  var msg = 'Si el correo está autorizado, recibirá un código de 6 dígitos. Vale por ' + MIN_CODIGO + ' minutos.';
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: true, mensaje: msg };
  var c = CacheService.getScriptCache(), kr = 'req:' + hash_(email), n = Number(c.get(kr) || 0);
  if (n >= MAX_SOLICITUDES) return { ok: false, error: 'Pidió demasiados códigos. Espere 10 minutos.' };
  c.put(kr, String(n + 1), 600);
  var u = usuario_(email);
  if (!u) { log_(email, 'codigo_rechazado', 'correo no autorizado'); return { ok: true, mensaje: msg }; }
  var r = parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 1000000;
  var code = ('000000' + r).slice(-6);
  c.put('otp:' + hash_(email), hash_(code + '|' + email), MIN_CODIGO * 60);
  c.put('try:' + hash_(email), '0', MIN_CODIGO * 60);
  MailApp.sendEmail({ to: email, name: 'Repositorio MAIS-FC', subject: 'Código de acceso: ' + code,
    body: 'Su código de acceso al Repositorio MAIS-FC es ' + code + '.\nVale por ' + MIN_CODIGO + ' minutos. Si usted no lo pidió, ignore este correo y avise al encargado/a.' });
  log_(email, 'codigo_enviado', '');
  return { ok: true, mensaje: msg };
}

function verificarCodigo_(email, codigo) {
  email = norm_(email); codigo = String(codigo || '').trim();
  var c = CacheService.getScriptCache(), kt = 'try:' + hash_(email), t = Number(c.get(kt) || 0), g = c.get('otp:' + hash_(email));
  if (!g || t >= MAX_INTENTOS) return { ok: false, error: 'Código vencido o con demasiados intentos. Pida uno nuevo.' };
  if (hash_(codigo + '|' + email) !== g) { c.put(kt, String(t + 1), MIN_CODIGO * 60); log_(email, 'codigo_incorrecto', 'intento ' + (t + 1)); return { ok: false, error: 'Código incorrecto.' }; }
  c.remove('otp:' + hash_(email));
  var u = usuario_(email);
  if (!u) return { ok: false, error: 'Acceso no autorizado.' };
  var token = Utilities.getUuid() + Utilities.getUuid();
  c.put('ses:' + hash_(token), email, HORAS_SESION * 3600);
  log_(email, 'ingreso', u.rol + (u.ver ? ' · ve restringidos' : ''));
  return { ok: true, token: token, exp: Date.now() + HORAS_SESION * 3600 * 1000, usuario: { nombre: u.nombre, rol: u.rol, ver: u.ver, correo: u.correo } };
}

function salir_(token) {
  try { log_(sesion_(token).correo, 'salida', ''); } catch (e) {}
  if (token) CacheService.getScriptCache().remove('ses:' + hash_(token));
  return { ok: true };
}

/* ---------- datos ---------- */
function filas_(nombre) { var v = SpreadsheetApp.getActive().getSheetByName(nombre).getDataRange().getValues(); return { cab: v[0].map(String), filas: v.slice(1) }; }
function objetos_(nombre) {
  var t = filas_(nombre);
  return t.filas.filter(function (f) { return f[0] !== ''; }).map(function (f) { var o = {}; t.cab.forEach(function (k, i) { o[k] = f[i] instanceof Date ? f[i].toISOString() : String(f[i]); }); return o; });
}
function datos_(token) {
  var u = sesion_(token);
  var ind = objetos_(H_IND).map(function (o) { o.obligatorio = o.obligatorio.toUpperCase() === 'SI'; o.sensible = o.sensible.toUpperCase() === 'SI'; return o; });
  var enl = [], oc = {};
  objetos_(H_ENL).forEach(function (o) {
    var r = String(o.restringido).toUpperCase() === 'SI';
    if (r && !u.ver) { oc[o.indicador] = (oc[o.indicador] || 0) + 1; return; }
    enl.push({ id: o.id, indicador: o.indicador, nombre: o.nombre, url: o.url, restringido: r, bloqueado: String(o.descarga_bloqueada).toUpperCase() === 'SI' });
  });
  return { ok: true, principios: objetos_(H_PRI), indicadores: ind, enlaces: enl, ocultos: oc, usuario: { nombre: u.nombre, rol: u.rol, ver: u.ver, correo: u.correo } };
}
function abrio_(token, id) { var u = sesion_(token); log_(u.correo, 'abrio_enlace', String(id).slice(0, 60)); return { ok: true }; }

function agregar_(token, o) {
  var u = sesion_(token);
  if (u.rol !== 'admin') throw new Error('Solo el administrador puede agregar enlaces.');
  var ind = String(o.indicador || ''), nom = String(o.nombre || '').trim(), url = String(o.url || '').trim();
  if (!/^(PC|IN|CO) \d\.\d$/.test(ind)) throw new Error('Indicador no válido.');
  if (!nom || nom.length > 150) throw new Error('Escriba un nombre de hasta 150 caracteres.');
  if (!/^https:\/\/[^\s]+$/.test(url)) throw new Error('El enlace debe comenzar con https://');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    SpreadsheetApp.getActive().getSheetByName(H_ENL).appendRow([Utilities.getUuid(), ind, nom, url, o.restringido ? 'SI' : 'NO', o.bloqueado ? 'SI' : 'NO', new Date(), u.correo]);
    log_(u.correo, 'agrego_enlace', ind + ' · ' + nom);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
function quitar_(token, id) {
  var u = sesion_(token);
  if (u.rol !== 'admin') throw new Error('Solo el administrador puede quitar enlaces.');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var h = SpreadsheetApp.getActive().getSheetByName(H_ENL), v = h.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) { h.deleteRow(i + 1); log_(u.correo, 'quito_enlace', v[i][1] + ' · ' + v[i][2]); return { ok: true }; }
  } finally { lock.releaseLock(); }
  return { ok: false, error: 'No se encontró el enlace.' };
}
