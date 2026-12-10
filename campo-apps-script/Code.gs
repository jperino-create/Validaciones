/**
 * TT Campo — backend (Google Apps Script vinculado a la planilla "TT Campo - Base").
 * Instalación: ver GUIA_INSTALACION.md. Ejecutar setup() una sola vez.
 * Publicar como Aplicación web: Ejecutar como "Yo" / Acceso "Cualquier persona de tt-global.net".
 * Quién puede entrar lo decide SOLO la hoja "Usuarios" (la administra Joaquin).
 */
var HOJAS = {EQ:'Equipos', NV:'Novedades', MN:'Manuales', US:'Usuarios'};
var ESTADOS = ['Pendiente','En proceso','En espera','Resuelto','Cerrado'];
var TIPOS = ['Falla','Mantenimiento','Puesta en marcha','Seguimiento','Consulta técnica','Otro'];
var CAB = {
  Equipos:['serial','modelo','cliente','pais','manual_archivo','contacto','comentario','anio','lote','serie_original'],
  Novedades:['id','fecha','serial','tipo','estado','descripcion','descripcion_en','usuario','fotos','lat','lng','actualizado'],
  Manuales:['modelo','url'],
  Usuarios:['email','nombre','rol','activo']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('TT Campo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- utilidades ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(n) { var s = ss_().getSheetByName(n); if (!s) throw new Error('Falta la hoja ' + n); return s; }
function read_(n) {
  var v = sheet_(n).getDataRange().getValues();
  if (v.length < 2) return [];
  var h = v[0].map(String), tz = Session.getScriptTimeZone();
  return v.slice(1).filter(function (r) { return r.join('') !== ''; }).map(function (r) {
    var o = {};
    h.forEach(function (k, i) { var x = r[i]; o[k] = (x instanceof Date) ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : x; });
    return o;
  });
}
function pad5_(s) { s = String(s == null ? '' : s).replace(/\D/g, ''); return s ? ('00000' + s).slice(-5) : ''; }
function clean_(s) {
  s = String(s == null ? '' : s).trim().slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;          // evita fórmulas inyectadas en la planilla
}
function num_(v) { var n = Number(v); return (v === '' || v == null || isNaN(n)) ? '' : n; }

/* ---------- acceso ---------- */
function requireUser_(roles) {
  var email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  var u = email ? read_(HOJAS.US).filter(function (r) {
    return String(r.email).toLowerCase() === email && String(r.activo || 'SI').toUpperCase() !== 'NO';
  })[0] : null;
  if (!u) throw new Error('SIN_ACCESO:' + email);
  var rol = String(u.rol || 'tecnico').toLowerCase();
  if (roles && roles.indexOf(rol) < 0) throw new Error('SIN_PERMISO');
  return {email: email, nombre: String(u.nombre || email), rol: rol};
}

/* ---------- API para la app ---------- */
function getAll() {
  var u = requireUser_();
  var man = {};
  read_(HOJAS.MN).forEach(function (r) { if (r.modelo && r.url) man[String(r.modelo)] = String(r.url); });
  return {user: u, equipos: read_(HOJAS.EQ), novedades: read_(HOJAS.NV), manuales: man};
}

function addNovedad(p) {
  var u = requireUser_();
  p = p || {};
  var tipo = String(p.tipo || '');
  if (TIPOS.indexOf(tipo) < 0) throw new Error('Tipo inválido');
  var serial = pad5_(p.serial);
  if (!serial) throw new Error('Serie inválida');
  var existe = read_(HOJAS.EQ).some(function (r) { return pad5_(r.serial) === serial; });
  if (!existe) throw new Error('Esa serie no está en el registro');
  var desc = clean_(p.descripcion);
  if (!desc) throw new Error('Falta la descripción');
  var lat = num_(p.lat), lng = num_(p.lng);
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  var id, fecha;
  try {
    id = 'N' + Utilities.formatDate(new Date(), 'UTC', 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    sheet_(HOJAS.NV).appendRow([id, fecha, serial, tipo, 'Pendiente', desc, '', u.nombre, 0, lat, lng, fecha]);
  } finally { lock.releaseLock(); }
  return {id: id, fecha: fecha, serial: serial, tipo: tipo, estado: 'Pendiente', descripcion: desc,
          descripcion_en: '', usuario: u.nombre, fotos: 0, lat: lat, lng: lng};
}

function updateEstado(id, estado) {
  requireUser_(['gerencia', 'coordinador']);
  if (ESTADOS.indexOf(estado) < 0) throw new Error('Estado inválido');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var s = sheet_(HOJAS.NV), ids = s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        s.getRange(i + 2, 5).setValue(estado);
        s.getRange(i + 2, 12).setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'));
        return true;
      }
    }
  } finally { lock.releaseLock(); }
  throw new Error('No se encontró la novedad');
}

function saveManuales(map) {
  requireUser_(['gerencia', 'coordinador']);
  var rows = [];
  Object.keys(map || {}).slice(0, 200).forEach(function (k) {
    var url = String(map[k] || '').trim();
    if (!url) return;
    if (!/^https:\/\//i.test(url) || url.length > 500) throw new Error('URL inválida para ' + k);
    rows.push([String(k).slice(0, 100), url]);
  });
  var s = sheet_(HOJAS.MN);
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, 2).setValues(rows);
  return true;
}

/* ---------- instalación (ejecutar una vez desde el editor) ---------- */
function setup() {
  var libro = ss_();
  Object.keys(CAB).forEach(function (n) {
    var s = libro.getSheetByName(n) || libro.insertSheet(n);
    if (s.getLastRow() === 0) s.getRange(1, 1, 1, CAB[n].length).setValues([CAB[n]]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  libro.getSheetByName('Equipos').getRange('A:A').setNumberFormat('@');
  libro.getSheetByName('Novedades').getRange('C:C').setNumberFormat('@');
  var nv = libro.getSheetByName('Novedades');
  nv.getRange('D2:D2000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TIPOS, true).build());
  nv.getRange('E2:E2000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).build());
  var us = libro.getSheetByName('Usuarios');
  us.getRange('C2:C200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['gerencia', 'coordinador', 'tecnico'], true).build());
  if (us.getLastRow() < 2) {
    var yo = Session.getEffectiveUser().getEmail();
    us.appendRow([yo, 'Joaquin', 'gerencia', 'SI']);
  }
  return 'Listo. Hojas verificadas y usuario administrador cargado.';
}
