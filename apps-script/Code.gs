/** @OnlyCurrentDoc */
/* =====================================================================
   VACACIONES Y TURNOS · Backend (Apps Script + Google Sheet)
   Frontend: GitHub Pages (index.html) · API: doPost con JSON
   1) Ejecuta preparar() una vez (crea las pestañas y pide permisos)
   2) Implementar → Aplicación web → Ejecutar como: yo · Acceso: cualquier usuario
   El administrador es la cuenta que ejecuta preparar() (propiedad ADMIN).
   Las llaves NFC van en la propiedad LLAVES (lista JSON); si está vacía,
   la primera llave que se pase queda guardada.
   Subpaneles (clientes con licencia): cada uno tiene sus pestañas
   «id · usuarios», «id · turnos»… en esta misma hoja; se crean desde la
   consola de la app y su licencia vive en el programa de Licencias.
   ===================================================================== */
const APP_URL_DEF = 'https://puntofibra.github.io/vacaciones/';
const SESION_DIAS = 30;

const HOJAS = {
  usuarios:   ['id', 'nombre', 'email', 'telefono', 'hash', 'sal', 'rol', 'estado', 'diasAnio', 'color', 'patron', 'creado'],
  vacaciones: ['id', 'uid', 'desde', 'hasta', 'estado', 'nota', 'creadaPor', 'creado', 'resueltoPor', 'resuelto', 'motivo'],
  turnos:     ['fecha', 'uid', 'tipo', 'nota'],
  tipos:      ['id', 'nombre', 'abrev', 'inicio', 'fin', 'inicio2', 'fin2', 'color', 'orden'],
  festivos:   ['fecha', 'nombre'],
  config:     ['clave', 'valor'],
  sesiones:   ['hash', 'uid', 'expira'],
  paneles:    ['id', 'nombre', 'licencia', 'estado', 'creado', 'tipo', 'precio'],
  cambios:    ['id', 'de', 'fecha1', 'a', 'fecha2', 'estado', 'nota', 'creado', 'resuelto']
};
// pestañas que cada subpanel tiene por separado
const PROPIAS = { usuarios: 1, vacaciones: 1, turnos: 1, tipos: 1, festivos: 1, config: 1, cambios: 1 };
const TIPOS_DEF = [
  ['M', 'Mañana', 'M', '10:00', '14:00', '', '', '#fbbf24', 1],
  ['T', 'Tarde', 'T', '17:00', '20:30', '', '', '#a78bfa', 2],
  ['P', 'Partido', 'P', '10:00', '14:00', '17:00', '20:30', '#22d3ee', 3],
  ['L', 'Libre', 'L', '', '', '', '', '#64748b', 4]
];
const CONFIG_DEF = { empresa: 'FuturMovil', diasAnio: 30, computo: 'naturales', appUrl: APP_URL_DEF, turnosVis: 'todos', cambios: 'no' };
const COLORES = ['#22d3ee', '#a78bfa', '#fb7185', '#34d399', '#fbbf24', '#f472b6', '#60a5fa', '#fb923c'];

/* ---------------- entrada ---------------- */
function doGet(e) {
  return out_({ ok: true, data: { app: 'Vacaciones y turnos', hora: new Date() } });
}
function doPost(e) {
  let d = {};
  try { d = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'Petición no válida' }); }
  const cache = CacheService.getScriptCache();
  const lectura = LECTURA[d.action] === true;
  // las escrituras llevan rid: si el cliente reintenta, se devuelve la misma respuesta sin repetir la acción
  if (!lectura && d.rid) { const prev = cache.get('rid_' + d.rid); if (prev) return ContentService.createTextOutput(prev).setMimeType(ContentService.MimeType.JSON); }
  const lock = LockService.getScriptLock();
  let res;
  try {
    if (!lectura) lock.waitLock(25000);
    const fn = ACCIONES[d.action];
    if (!fn) throw new Error('Acción desconocida');
    res = { ok: true, data: fn(d) };
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  } finally { try { lock.releaseLock(); } catch (e2) {} }
  const json = JSON.stringify(res);
  if (!lectura && d.rid && json.length < 90000) cache.put('rid_' + d.rid, json, 600);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

const LECTURA = { me: true, ver: true, turnosGet: true, totpStatus: true, llaveEstado: true, llaves: true, licEstado: true, panLista: true };
const ACCIONES = {
  login: login_, register: register_, forgot: forgot_, reset: reset_, logout: logout_,
  me: me_, ver: d => ({ v: ver_() }),
  passCambiar: passCambiar_, perfil: perfil_,
  vacPedir: vacPedir_, vacCrear: vacCrear_, vacEditar: vacEditar_, vacResolver: vacResolver_, vacCancelar: vacCancelar_, vacBorrar: vacBorrar_,
  turnosGet: turnosGet_, turnoSet: turnoSet_, turnosLote: turnosLote_, turnosAvisar: turnosAvisar_,
  empGuardar: empGuardar_, empEstado: empEstado_, empBorrar: empBorrar_, empReenviar: empReenviar_,
  tipoGuardar: tipoGuardar_, tipoBorrar: tipoBorrar_, festivoGuardar: festivoGuardar_, festivoBorrar: festivoBorrar_,
  configGuardar: configGuardar_,
  totpStatus: totpStatus_, totpStart: totpStart_, totpConfirm: totpConfirm_, totpDisable: totpDisable_,
  llaveNfc: llaveNfc_, llavePar: llavePar_, llaveParLeer: llaveParLeer_, llaveEstado: llaveEstado_,
  llaves: llaves_, llaveBorrar: llaveBorrar_, llaveAnadir: llaveAnadir_,
  licEstado: licEstado_, licAlta: licAlta_, licAltaPon: licAltaPon_, conAbrir: conAbrir_, panLista: panLista_, panCrear: panCrear_, panEstado: panEstado_,
  panEntrar: panEntrar_, panLicPide: panLicPide_, panLicPon: panLicPon_, licVincula: licVincula_,
  cambioPedir: cambioPedir_, cambioResponder: cambioResponder_, cambioResolver: cambioResolver_, cambioCancelar: cambioCancelar_
};

/* ---------------- preparar ---------------- */
function preparar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(n => hoja_(n));
  const t = hoja_('tipos'); if (t.getLastRow() < 2) t.getRange(2, 1, TIPOS_DEF.length, TIPOS_DEF[0].length).setValues(TIPOS_DEF);
  const c = hoja_('config'); if (c.getLastRow() < 2) { const f = Object.keys(CONFIG_DEF).map(k => [k, CONFIG_DEF[k]]); c.getRange(2, 1, f.length, 2).setValues(f); }
  const P = PropertiesService.getScriptProperties();
  if (!P.getProperty('ADMIN')) P.setProperty('ADMIN', String(Session.getEffectiveUser().getEmail()).toLowerCase());
  if (P.getProperty('LLAVES') === null) P.setProperty('LLAVES', '[]');
  const admin = P.getProperty('ADMIN');
  if (!filas_('usuarios').some(u => u.email === admin)) {
    anade_('usuarios', { id: id_(), nombre: 'Administrador', email: admin, telefono: '', hash: '', sal: '', rol: 'admin', estado: 'activo', diasAnio: 0, color: COLORES[0], patron: '', creado: new Date() });
  }
  const h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1'); if (h1 && ss.getSheets().length > 1 && h1.getLastRow() === 0) ss.deleteSheet(h1);
  MailApp.getRemainingDailyQuota();
  toca_();
  return 'Listo';
}

/* ---------------- hojas ---------------- */
let _ss = null, _memo = {}, _pan = '';      // _pan: subpanel de esta petición ('' = panel principal)
function tab_(n) { return _pan && PROPIAS[n] ? _pan + ' · ' + n : n; }
function ss_() { return _ss || (_ss = SpreadsheetApp.getActiveSpreadsheet()); }
function hoja_(n) {
  const nom = tab_(n);
  let h = ss_().getSheetByName(nom);
  if (!h) {
    h = ss_().insertSheet(nom, ss_().getNumSheets());
    h.getRange(1, 1, 1, HOJAS[n].length).setValues([HOJAS[n]]).setFontWeight('bold');
    h.setFrozenRows(1);
    if (n === 'usuarios') h.getRange('D:D').setNumberFormat('@');
    if (n === 'vacaciones') h.getRange('C:D').setNumberFormat('@');
    if (n === 'turnos' || n === 'festivos') h.getRange('A:A').setNumberFormat('@');
    if (n === 'tipos') h.getRange('D:G').setNumberFormat('@');
    if (n === 'paneles') h.getRange('A:C').setNumberFormat('@');
    if (n === 'cambios') h.getRange('B:E').setNumberFormat('@');
    try { const sob = h.getMaxColumns() - HOJAS[n].length; if (sob > 0) h.deleteColumns(HOJAS[n].length + 1, sob); } catch (e) {}   // sin columnas vacías: el libro aguanta muchos más paneles
  }
  return h;
}
function filas_(n) {
  const m = tab_(n);
  if (_memo[m]) return _memo[m];
  const h = hoja_(n), ult = h.getLastRow(), cols = HOJAS[n];
  if (ult < 2) return (_memo[m] = []);
  const v = h.getRange(2, 1, ult - 1, cols.length).getValues();
  return (_memo[m] = v.map((r, i) => { const o = { _f: i + 2 }; cols.forEach((c, j) => o[c] = r[j] instanceof Date ? (c === 'desde' || c === 'hasta' || c === 'fecha' ? ymd_(r[j]) : r[j].toISOString()) : r[j]); return o; }).filter(o => o[cols[0]] !== ''));
}
function anade_(n, o) { hoja_(n).appendRow(HOJAS[n].map(c => o[c] === undefined ? '' : o[c])); delete _memo[tab_(n)]; }
function guarda_(n, o) { hoja_(n).getRange(o._f, 1, 1, HOJAS[n].length).setValues([HOJAS[n].map(c => o[c] === undefined ? '' : o[c])]); delete _memo[tab_(n)]; }
function borra_(n, o) { hoja_(n).deleteRow(o._f); delete _memo[tab_(n)]; }
function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function ymd_(d) { return Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd'); }
function hoy_() { return ymd_(new Date()); }
function esFecha_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s)) && !isNaN(new Date(s + 'T12:00:00Z')); }
function suma_(s, n) { const d = new Date(s + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function dsem_(s) { return (new Date(s + 'T12:00:00Z').getUTCDay() + 6) % 7; }   // 0 = lunes

function verK_() { return _pan ? 'VER_' + _pan : 'VER'; }
function ver_() { return Number(PropertiesService.getScriptProperties().getProperty(verK_()) || 1); }
function toca_() { const P = PropertiesService.getScriptProperties(), k = verK_(); P.setProperty(k, String(Number(P.getProperty(k) || 1) + 1)); }
function admin_() {
  if (_pan) { const a = filas_('usuarios').filter(u => u.rol === 'admin' && u.estado === 'activo')[0]; return a ? a.email : ''; }
  return PropertiesService.getScriptProperties().getProperty('ADMIN') || '';
}
function conf_() {
  const c = Object.assign({}, CONFIG_DEF);
  filas_('config').forEach(r => c[r.clave] = r.valor);
  c.diasAnio = Number(c.diasAnio) || 30;
  return c;
}

/* ---------------- seguridad ---------------- */
function sha_(t) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function hash_(pw, sal) { let h = sal + ':' + pw; for (let i = 0; i < 400; i++) h = sha_(h + sal); return h; }
function freno_(clave, max) {
  const c = CacheService.getScriptCache(), k = 'fr_' + sha_(clave).slice(0, 24), n = Number(c.get(k) || 0);
  if (n >= max) throw new Error('Demasiados intentos. Espera 15 minutos y vuelve a probar');
  c.put(k, String(n + 1), 900);
  return () => c.remove(k);
}
function sesion_(uid) {
  const tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  anade_('sesiones', { hash: sha_(tok), uid: _pan ? _pan + '|' + uid : uid, expira: Date.now() + SESION_DIAS * 864e5 });
  return tok;
}
function yo_(d, soloAdmin) {
  if (!d.token) throw new Error('Sesión caducada');
  const h = sha_(d.token), c = CacheService.getScriptCache();
  let uid = c.get('s_' + h);
  if (!uid) {
    const s = filas_('sesiones').filter(x => x.hash === h)[0];
    if (!s || Number(s.expira) < Date.now()) throw new Error('Sesión caducada');
    uid = String(s.uid); c.put('s_' + h, uid, 1800);
  }
  const corte = uid.indexOf('|');
  _pan = corte > 0 ? uid.slice(0, corte) : ''; if (corte > 0) uid = uid.slice(corte + 1);
  if (_pan && !_sinLic) licExige_();
  const u = filas_('usuarios').filter(x => x.id === uid)[0];
  if (!u || u.estado !== 'activo') { c.remove('s_' + h); throw new Error('Sesión caducada'); }
  if (soloAdmin && u.rol !== 'admin') throw new Error('Solo el administrador puede hacer esto');
  return u;
}
function logout_(d) {
  if (!d.token) return {};
  const h = sha_(d.token), s = filas_('sesiones').filter(x => x.hash === h)[0];
  if (s) borra_('sesiones', s);
  CacheService.getScriptCache().remove('s_' + h);
  return {};
}
function limpiaSesiones_() {
  const viejas = filas_('sesiones').filter(s => Number(s.expira) < Date.now()).sort((a, b) => b._f - a._f);
  viejas.forEach(s => hoja_('sesiones').deleteRow(s._f)); delete _memo.sesiones;
}
function email_(s) { s = String(s || '').trim().toLowerCase(); if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(s)) throw new Error('El correo no es válido'); return s; }
function nombre_(s) { s = String(s || '').trim().replace(/\s+/g, ' ').slice(0, 80); if (s.length < 2) throw new Error('Escribe el nombre'); return s.toLowerCase().replace(/(^|[\s\-'])([a-záéíóúüñ])/g, (m, a, b) => a + b.toUpperCase()); }
function tel_(s) { return String(s || '').replace(/[^\d+]/g, '').slice(0, 15); }
function pw_(s) { s = String(s || ''); if (s.length < 8) throw new Error('La contraseña debe tener al menos 8 caracteres'); return s; }
function publico_(u) { return { id: u.id, nombre: u.nombre, email: u.email, telefono: String(u.telefono || ''), rol: u.rol, estado: u.estado, diasAnio: Number(u.diasAnio) || 0, color: u.color || COLORES[0], patron: patron_(u), sinClave: !u.hash }; }
function patron_(u) { try { const p = JSON.parse(u.patron || '[]'); return Array.isArray(p) ? p : []; } catch (e) { return []; } }

/* ---------------- acceso ---------------- */
function login_(d) {
  const pw = String(d.password || ''), em = String(d.email || '').trim().toLowerCase();
  // administrador: correo vacío + código de 6 cifras de Google Authenticator
  if (!em && /^\d{6}$/.test(pw)) {
    const libre = freno_('totp', 6);
    const sec = PropertiesService.getScriptProperties().getProperty('TOTP');
    if (!sec || !totpOk_(sec, pw)) throw new Error('Código incorrecto');
    libre();
    const a = filas_('usuarios').filter(u => u.rol === 'admin' && u.estado === 'activo')[0];
    if (!a) throw new Error('No hay administrador');
    return { token: sesion_(a.id) };
  }
  const mail = email_(em), libre = freno_('lg_' + mail, 8);
  const u = buscaMail_(mail);
  if (!u || !u.hash || hash_(pw, u.sal) !== u.hash) throw new Error(u && !u.hash ? 'Esta cuenta aún no tiene contraseña: pulsa «¿Olvidaste tu contraseña?» para crearla' : 'Correo o contraseña incorrectos');
  if (u.estado === 'pendiente') throw new Error('Tu cuenta está pendiente de que el administrador la apruebe');
  if (u.estado !== 'activo') throw new Error('Esta cuenta está desactivada');
  libre();
  if (Math.random() < .05) limpiaSesiones_();
  return { token: sesion_(u.id) };
}
/* Alta pública: quien se registra crea el panel de SU empresa y queda como su administrador.
   Los empleados no se registran: los da de alta el administrador de su panel, desde Equipo. */
function register_(d) {
  if (d.web) return { email: '' };                       // trampa para robots
  freno_('reg', 8);
  if (!licKey_()) throw new Error('Las altas no están disponibles en este momento');
  const P = PropertiesService.getScriptProperties(), kd = hoy_(), reg = String(P.getProperty('ALTAS') || '').split('|'), hoy = reg[0] === kd ? Number(reg[1]) || 0 : 0;
  if (hoy >= 25) throw new Error('Hoy ya no se pueden crear más paneles. Vuelve a intentarlo mañana');
  const id = panNuevo_(d.empresa, d.nombre, d.email, d.telefono, 'empleados');
  P.setProperty('ALTAS', kd + '|' + (hoy + 1));
  const a = panPub_(panel_(id));
  try { correo_(admin_(), 'Nuevo panel: ' + a.nombre, 'Se ha dado de alta el panel <b>' + limpia_(a.nombre) + '</b> (' + a.admin + '). Empieza con ' + PRUEBA_DIAS + ' días de prueba y tarifa por empleado.', conf_()); } catch (e) {}
  return { email: a.admin };
}
function forgot_(d) {
  const mail = email_(d.email); freno_('fg_' + mail, 5);
  const u = buscaMail_(mail);
  if (u && u.estado !== 'baja') {
    const cod = ('000000' + Math.floor(Math.random() * 1e6)).slice(-6);
    CacheService.getScriptCache().put('rc_' + sha_(mail).slice(0, 24), cod, 900);
    correo_(mail, 'Tu código: ' + cod, 'Tu código para crear una contraseña nueva es:<div style="font-size:34px;font-weight:800;letter-spacing:8px;margin:18px 0">' + cod + '</div>Caduca en 15 minutos. Si no lo has pedido tú, ignora este correo.', conf_());
  }
  return {};
}
function reset_(d) {
  const mail = email_(d.email), libre = freno_('rs_' + mail, 6), c = CacheService.getScriptCache(), k = 'rc_' + sha_(mail).slice(0, 24);
  const cod = c.get(k);
  if (!cod || cod !== String(d.code || '').trim()) throw new Error('El código no es correcto o ha caducado');
  const pw = pw_(d.password), u = buscaMail_(mail);
  if (!u) throw new Error('Cuenta no encontrada');
  u.sal = id_(); u.hash = hash_(pw, u.sal); guarda_('usuarios', u);
  c.remove(k); libre();
  return {};
}
function passCambiar_(d) {
  const u = yo_(d), pw = pw_(d.nueva);
  if (u.hash && hash_(String(d.actual || ''), u.sal) !== u.hash) throw new Error('La contraseña actual no es correcta');
  u.sal = id_(); u.hash = hash_(pw, u.sal); guarda_('usuarios', u);
  return {};
}
function perfil_(d) {
  const u = yo_(d);
  u.nombre = nombre_(d.nombre); u.telefono = tel_(d.telefono); guarda_('usuarios', u); toca_();
  return publico_(u);
}

/* ---------------- correo ---------------- */
function correo_(para, asunto, html, c) {
  try {
    c = c || conf_();
    const cuerpo = '<div style="font-family:system-ui,Segoe UI,Roboto,sans-serif;background:#070b16;padding:28px 14px"><div style="max-width:480px;margin:0 auto;background:#111a2e;border:1px solid #22304f;border-radius:20px;padding:28px;color:#e8eefc">'
      + '<div style="font-weight:800;font-size:18px;margin-bottom:16px;color:#22d3ee">' + c.empresa + ' · Vacaciones y turnos</div>'
      + '<div style="font-size:15px;line-height:1.6">' + html + '</div>'
      + '<a href="' + c.appUrl + '" style="display:inline-block;margin-top:22px;padding:13px 22px;border-radius:12px;background:#22d3ee;color:#04121a;font-weight:800;text-decoration:none">Abrir la app</a></div></div>';
    MailApp.sendEmail({ to: para, subject: asunto, htmlBody: cuerpo, name: c.empresa });
  } catch (e) {}
}

/* ---------------- estado general ---------------- */
function festSet_() { const s = {}; filas_('festivos').forEach(f => s[f.fecha] = f.nombre || 'Festivo'); return s; }
/* días de una solicitud, repartidos por año */
function diasPorAnio_(desde, hasta, c, fest) {
  const r = {}; let d = desde, n = 0;
  while (d <= hasta && n++ < 400) {
    const lab = c.computo !== 'laborables' || (dsem_(d) < 5 && !fest[d]);
    if (lab) { const a = d.slice(0, 4); r[a] = (r[a] || 0) + 1; }
    d = suma_(d, 1);
  }
  return r;
}
function totalDias_(o) { return Object.keys(o).reduce((s, k) => s + o[k], 0); }
function vacPub_(v, c, fest) { const pa = diasPorAnio_(v.desde, v.hasta, c, fest); return { id: v.id, uid: v.uid, desde: v.desde, hasta: v.hasta, estado: v.estado, nota: v.nota, creadaPor: v.creadaPor, creado: v.creado, resuelto: v.resuelto, motivo: v.motivo, dias: totalDias_(pa), porAnio: pa }; }
function tipos_() { return filas_('tipos').map(t => ({ id: String(t.id), nombre: t.nombre, abrev: String(t.abrev || t.id), inicio: String(t.inicio || ''), fin: String(t.fin || ''), inicio2: String(t.inicio2 || ''), fin2: String(t.fin2 || ''), color: t.color || '#64748b', orden: Number(t.orden) || 0 })).sort((a, b) => a.orden - b.orden); }
function me_(d) {
  const u = yo_(d), c = conf_(), fest = festSet_(), adm = u.rol === 'admin';
  const us = filas_('usuarios').filter(x => x.estado !== 'baja');
  const vac = filas_('vacaciones');
  const r = {
    role: adm ? 'admin' : 'empleado', user: publico_(u), v: ver_(), hoy: hoy_(), sub: !!_pan, lic: _pan && adm ? licInfo_() : null,
    config: { empresa: c.empresa, diasAnio: c.diasAnio, computo: c.computo, appUrl: c.appUrl, turnosVis: c.turnosVis === 'propios' ? 'propios' : 'todos', cambios: cambioModo_() },
    cambios: cambiosPara_(u),
    tipos: tipos_(), festivos: filas_('festivos').map(f => ({ fecha: f.fecha, nombre: f.nombre })).sort((a, b) => a.fecha < b.fecha ? -1 : 1)
  };
  if (adm) {
    r.equipo = us.filter(x => x.rol !== 'admin').map(publico_);
    r.vacaciones = vac.map(v => vacPub_(v, c, fest));
  } else {
    r.equipo = us.filter(x => x.rol !== 'admin' && x.estado === 'activo').map(x => ({ id: x.id, nombre: x.nombre, color: x.color }));
    // lo suyo completo + las aprobadas del equipo (para ver quién falta)
    r.vacaciones = vac.filter(v => v.uid === u.id || v.estado === 'aprobada').map(v => { const p = vacPub_(v, c, fest); if (v.uid !== u.id) { p.nota = ''; p.motivo = ''; } return p; });
  }
  return r;
}

/* ---------------- vacaciones ---------------- */
function usados_(uid, anio, c, fest, salvoId) {
  let ap = 0, pe = 0;
  filas_('vacaciones').forEach(v => {
    if (v.uid !== uid || v.id === salvoId || (v.estado !== 'aprobada' && v.estado !== 'pendiente')) return;
    const n = diasPorAnio_(v.desde, v.hasta, c, fest)[anio] || 0;
    if (v.estado === 'aprobada') ap += n; else pe += n;
  });
  return { ap: ap, pe: pe };
}
function vacValida_(u, desde, hasta, estricta, salvoId) {
  if (!esFecha_(desde) || !esFecha_(hasta)) throw new Error('Elige las fechas');
  if (hasta < desde) throw new Error('La fecha de vuelta no puede ser anterior a la de salida');
  if (suma_(desde, 370) < hasta) throw new Error('El periodo es demasiado largo');
  const c = conf_(), fest = festSet_(), pa = diasPorAnio_(desde, hasta, c, fest);
  if (!totalDias_(pa)) throw new Error('En esas fechas no hay ningún día que cuente como vacaciones');
  const choca = filas_('vacaciones').some(v => v.uid === u.id && v.id !== salvoId && (v.estado === 'aprobada' || v.estado === 'pendiente') && v.desde <= hasta && v.hasta >= desde);
  if (choca) throw new Error('Esas fechas se pisan con otras vacaciones ya pedidas o aprobadas');
  if (estricta) Object.keys(pa).forEach(a => {
    const us = usados_(u.id, a, c, fest, salvoId), tot = Number(u.diasAnio) || 0;
    if (us.ap + us.pe + pa[a] > tot) throw new Error('No quedan días suficientes en ' + a + ': quedan ' + Math.max(0, tot - us.ap - us.pe) + ' y estás pidiendo ' + pa[a]);
  });
  return { c: c, fest: fest, dias: totalDias_(pa) };
}
function fTxt_(s) { const p = s.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function vacPedir_(d) {
  const u = yo_(d);
  if (u.rol === 'admin') throw new Error('Usa «Apuntar vacaciones» para añadirlas a un empleado');
  if (d.desde < hoy_()) throw new Error('No se pueden pedir vacaciones en fechas pasadas');
  const k = vacValida_(u, d.desde, d.hasta, true);
  const v = { id: id_(), uid: u.id, desde: d.desde, hasta: d.hasta, estado: 'pendiente', nota: String(d.nota || '').slice(0, 300), creadaPor: 'empleado', creado: new Date(), resueltoPor: '', resuelto: '', motivo: '' };
  anade_('vacaciones', v); toca_();
  correo_(admin_(), u.nombre + ' pide vacaciones', '<b>' + u.nombre + '</b> pide vacaciones del <b>' + fTxt_(d.desde) + '</b> al <b>' + fTxt_(d.hasta) + '</b> (' + k.dias + ' días).' + (v.nota ? '<br><i>' + limpia_(v.nota) + '</i>' : '') + '<br>Entra en la app para aprobarlas o rechazarlas.', k.c);
  return {};
}
function limpia_(s) { return String(s).replace(/[<>&]/g, ''); }
function vacCrear_(d) {
  const a = yo_(d, true), u = filas_('usuarios').filter(x => x.id === d.uid && x.rol !== 'admin')[0];
  if (!u) throw new Error('Elige un empleado');
  const k = vacValida_(u, d.desde, d.hasta, !d.forzar);
  anade_('vacaciones', { id: id_(), uid: u.id, desde: d.desde, hasta: d.hasta, estado: 'aprobada', nota: String(d.nota || '').slice(0, 300), creadaPor: 'admin', creado: new Date(), resueltoPor: a.nombre, resuelto: new Date(), motivo: '' });
  quitaTurnos_(u.id, d.desde, d.hasta); toca_();
  if (d.avisar) correo_(u.email, 'Vacaciones apuntadas', 'Te han apuntado vacaciones del <b>' + fTxt_(d.desde) + '</b> al <b>' + fTxt_(d.hasta) + '</b> (' + k.dias + ' días).', k.c);
  return {};
}
/* el administrador corrige unas vacaciones ya aprobadas: fechas o nota */
function vacEditar_(d) {
  yo_(d, true);
  const v = filas_('vacaciones').filter(x => x.id === d.id && x.estado === 'aprobada')[0];
  if (!v) throw new Error('Esas vacaciones ya no están aprobadas');
  const u = filas_('usuarios').filter(x => x.id === v.uid)[0];
  if (!u) throw new Error('Empleado no encontrado');
  const k = vacValida_(u, d.desde, d.hasta, !d.forzar, v.id), antes = fTxt_(v.desde) + ' al ' + fTxt_(v.hasta), cambian = v.desde !== d.desde || v.hasta !== d.hasta;
  v.desde = d.desde; v.hasta = d.hasta; v.nota = String(d.nota || '').slice(0, 300);
  guarda_('vacaciones', v);
  if (cambian) quitaTurnos_(u.id, v.desde, v.hasta);
  toca_();
  if (d.avisar && cambian) correo_(u.email, 'Cambio en tus vacaciones', 'Tus vacaciones del ' + antes + ' pasan a ser del <b>' + fTxt_(v.desde) + '</b> al <b>' + fTxt_(v.hasta) + '</b> (' + k.dias + ' días).', k.c);
  return {};
}
function vacResolver_(d) {
  const a = yo_(d, true), v = filas_('vacaciones').filter(x => x.id === d.id)[0];
  if (!v) throw new Error('Solicitud no encontrada');
  if (v.estado !== 'pendiente') throw new Error('Esta solicitud ya estaba resuelta');
  const u = filas_('usuarios').filter(x => x.id === v.uid)[0], c = conf_();
  v.estado = d.ok ? 'aprobada' : 'rechazada'; v.resueltoPor = a.nombre; v.resuelto = new Date(); v.motivo = d.ok ? '' : String(d.motivo || '').slice(0, 300);
  guarda_('vacaciones', v);
  if (d.ok) quitaTurnos_(v.uid, v.desde, v.hasta);
  toca_();
  if (u) correo_(u.email, d.ok ? '¡Vacaciones aprobadas! 🌴' : 'Vacaciones no aprobadas',
    'Tus vacaciones del <b>' + fTxt_(v.desde) + '</b> al <b>' + fTxt_(v.hasta) + '</b> han sido <b>' + (d.ok ? 'aprobadas' : 'rechazadas') + '</b>.' + (v.motivo ? '<br>Motivo: <i>' + limpia_(v.motivo) + '</i>' : ''), c);
  return {};
}
function vacCancelar_(d) {
  const u = yo_(d), v = filas_('vacaciones').filter(x => x.id === d.id && x.uid === u.id)[0];
  if (!v) throw new Error('Solicitud no encontrada');
  if (v.estado !== 'pendiente') throw new Error('Solo puedes cancelar solicitudes pendientes. Para cambiar unas ya aprobadas, habla con tu responsable');
  v.estado = 'cancelada'; v.resuelto = new Date(); guarda_('vacaciones', v); toca_();
  return {};
}
function vacBorrar_(d) {
  yo_(d, true);
  const v = filas_('vacaciones').filter(x => x.id === d.id)[0];
  if (!v) throw new Error('No encontrada');
  borra_('vacaciones', v); toca_();
  return {};
}

/* ---------------- turnos ---------------- */
function turnosGet_(d) {
  const u = yo_(d), priv = u.rol !== 'admin' && conf_().turnosVis === 'propios';   // cuadrante privado: cada empleado solo recibe lo suyo
  if (!esFecha_(d.desde) || !esFecha_(d.hasta)) throw new Error('Fechas no válidas');
  return { v: ver_(), turnos: filas_('turnos').filter(t => t.fecha >= d.desde && t.fecha <= d.hasta && (!priv || t.uid === u.id)).map(t => ({ fecha: t.fecha, uid: t.uid, tipo: String(t.tipo), nota: t.nota })) };
}
function quitaTurnos_(uid, desde, hasta) {
  const fs = filas_('turnos').filter(t => t.uid === uid && t.fecha >= desde && t.fecha <= hasta).sort((a, b) => b._f - a._f);
  fs.forEach(t => hoja_('turnos').deleteRow(t._f)); delete _memo[tab_('turnos')];
}
function ponTurnos_(items) {
  const us = {}; filas_('usuarios').forEach(u => us[u.id] = 1);
  const ts = {}; filas_('tipos').forEach(t => ts[String(t.id)] = 1);
  const ex = {}; filas_('turnos').forEach(t => ex[t.fecha + '|' + t.uid] = t);
  const h = hoja_('turnos'), nuevos = [], borrar = [];
  items.slice(0, 400).forEach(it => {
    if (!esFecha_(it.fecha) || !us[it.uid]) return;
    const tipo = String(it.tipo || ''), nota = String(it.nota || '').slice(0, 120), e = ex[it.fecha + '|' + it.uid];
    if (tipo && !ts[tipo]) return;
    if (!tipo && !nota) { if (e) borrar.push(e._f); return; }
    if (e) h.getRange(e._f, 3, 1, 2).setValues([[tipo, nota]]);
    else nuevos.push([it.fecha, it.uid, tipo, nota]);
  });
  if (nuevos.length) h.getRange(h.getLastRow() + 1, 1, nuevos.length, 4).setValues(nuevos);
  borrar.sort((a, b) => b - a).forEach(f => h.deleteRow(f));
  delete _memo[tab_('turnos')];
}
function turnoSet_(d) { yo_(d, true); ponTurnos_([{ fecha: d.fecha, uid: d.uid, tipo: d.tipo, nota: d.nota }]); toca_(); return {}; }
function turnosLote_(d) { yo_(d, true); if (!Array.isArray(d.items)) throw new Error('Nada que guardar'); ponTurnos_(d.items); toca_(); return {}; }
function turnosAvisar_(d) {
  yo_(d, true);
  if (!esFecha_(d.lunes)) throw new Error('Semana no válida');
  freno_('av_' + d.lunes, 4);
  const c = conf_(), tp = {}; tipos_().forEach(t => tp[t.id] = t);
  const dom = suma_(d.lunes, 6), ts = filas_('turnos').filter(t => t.fecha >= d.lunes && t.fecha <= dom);
  const vac = filas_('vacaciones').filter(v => v.estado === 'aprobada' && v.desde <= dom && v.hasta >= d.lunes);
  const D = ['Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb', 'Dom'];
  let n = 0;
  filas_('usuarios').filter(u => u.rol !== 'admin' && u.estado === 'activo').forEach(u => {
    let filas = '';
    for (let i = 0; i < 7; i++) {
      const f = suma_(d.lunes, i), t = ts.filter(x => x.uid === u.id && x.fecha === f)[0], enVac = vac.some(v => v.uid === u.id && v.desde <= f && v.hasta >= f);
      const tt = t && tp[String(t.tipo)];
      const txt = enVac ? '🌴 Vacaciones' : tt ? '<b>' + tt.nombre + '</b>' + (tt.inicio ? ' · ' + tt.inicio + '–' + tt.fin + (tt.inicio2 ? ' y ' + tt.inicio2 + '–' + tt.fin2 : '') : '') : '—';
      filas += '<tr><td style="padding:7px 12px 7px 0;color:#9fb0d0">' + D[i] + ' ' + f.slice(8) + '/' + f.slice(5, 7) + '</td><td style="padding:7px 0">' + txt + (t && t.nota ? ' <i style="color:#9fb0d0">(' + limpia_(t.nota) + ')</i>' : '') + '</td></tr>';
    }
    correo_(u.email, 'Tu cuadrante: semana del ' + fTxt_(d.lunes), 'Hola ' + u.nombre.split(' ')[0] + ', este es tu horario de la semana del <b>' + fTxt_(d.lunes) + '</b>:<table style="margin-top:12px;border-collapse:collapse;font-size:15px">' + filas + '</table>', c);
    n++;
  });
  return { enviados: n };
}

/* ---------------- equipo (admin) ---------------- */
function empGuardar_(d) {
  yo_(d, true);
  const c = conf_(), mail = email_(d.email), nom = nombre_(d.nombre);
  const dias = Math.max(0, Math.min(366, Number(d.diasAnio) || 0));
  const pat = JSON.stringify((Array.isArray(d.patron) ? d.patron : []).slice(0, 7).map(x => String(x || '')));
  if (d.id) {
    const u = filas_('usuarios').filter(x => x.id === d.id && x.rol !== 'admin')[0];
    if (!u) throw new Error('Empleado no encontrado');
    if (mailOcupado_(mail, u.id)) throw new Error('Ya hay una cuenta con ese correo');
    u.nombre = nom; u.email = mail; u.telefono = tel_(d.telefono); u.diasAnio = dias; u.color = String(d.color || u.color); u.patron = pat;
    guarda_('usuarios', u); toca_();
    return {};
  }
  if (mailOcupado_(mail, '')) throw new Error('Ya hay una cuenta con ese correo');
  const tmp = claveTemp_(), sal = id_();
  anade_('usuarios', { id: id_(), nombre: nom, email: mail, telefono: tel_(d.telefono), hash: hash_(tmp, sal), sal: sal, rol: 'empleado', estado: 'activo', diasAnio: dias, color: String(d.color || COLORES[filas_('usuarios').length % COLORES.length]), patron: pat, creado: new Date() });
  toca_();
  bienvenida_(nom, mail, tmp, c);
  return {};
}
function claveTemp_() { const a = 'abcdefghjkmnpqrstuvwxyz23456789'; let s = ''; for (let i = 0; i < 10; i++) s += a.charAt(Math.floor(Math.random() * a.length)); return s; }
function bienvenida_(nom, mail, tmp, c) {
  const enl = c.appUrl + '#entrar=' + Utilities.base64EncodeWebSafe(mail + '\n' + tmp).replace(/=+$/, '');
  correo_(mail, 'Tu acceso a ' + c.empresa, 'Hola ' + nom.split(' ')[0] + ', ya tienes cuenta para ver tus turnos y pedir tus vacaciones.<br><br>Correo: <b>' + mail + '</b><br>Contraseña temporal: <b style="font-family:monospace;font-size:17px">' + tmp + '</b><br><br><a href="' + enl + '" style="color:#22d3ee;font-weight:700">Entrar ahora directamente</a><br><span style="color:#9fb0d0;font-size:13px">Después podrás cambiar la contraseña en Ajustes.</span>', c);
}
function empReenviar_(d) {
  yo_(d, true);
  const u = filas_('usuarios').filter(x => x.id === d.id && x.rol !== 'admin')[0];
  if (!u) throw new Error('Empleado no encontrado');
  const tmp = claveTemp_(); u.sal = id_(); u.hash = hash_(tmp, u.sal); guarda_('usuarios', u);
  bienvenida_(u.nombre, u.email, tmp, conf_());
  return {};
}
function empEstado_(d) {
  yo_(d, true);
  const u = filas_('usuarios').filter(x => x.id === d.id && x.rol !== 'admin')[0];
  if (!u) throw new Error('Empleado no encontrado');
  if (['activo', 'inactivo'].indexOf(d.estado) < 0) throw new Error('Estado no válido');
  const antes = u.estado; u.estado = d.estado; guarda_('usuarios', u); toca_();
  if (antes === 'pendiente' && d.estado === 'activo') correo_(u.email, '¡Cuenta aprobada!', 'Hola ' + u.nombre.split(' ')[0] + ', tu cuenta ya está activa. Entra con tu correo y la contraseña que elegiste.', conf_());
  return {};
}
function empBorrar_(d) {
  yo_(d, true);
  const u = filas_('usuarios').filter(x => x.id === d.id && x.rol !== 'admin')[0];
  if (!u) throw new Error('Empleado no encontrado');
  u.estado = 'baja'; u.email = 'baja-' + u.id + '-' + u.email; u.hash = ''; guarda_('usuarios', u); toca_();
  return {};
}

/* ---------------- ajustes (admin) ---------------- */
function tipoGuardar_(d) {
  yo_(d, true);
  const hh = s => { s = String(s || '').trim(); if (s && !/^\d{1,2}:\d{2}$/.test(s)) throw new Error('Las horas van como 09:30'); return s ? ('0' + s).slice(-5) : ''; };
  const nom = String(d.nombre || '').trim().slice(0, 30); if (!nom) throw new Error('Pon un nombre al turno');
  const o = { nombre: nom, abrev: String(d.abrev || nom.charAt(0)).trim().slice(0, 3).toUpperCase(), inicio: hh(d.inicio), fin: hh(d.fin), inicio2: hh(d.inicio2), fin2: hh(d.fin2), color: /^#[0-9a-f]{6}$/i.test(d.color) ? d.color : '#22d3ee' };
  const t = d.id && filas_('tipos').filter(x => String(x.id) === String(d.id))[0];
  if (t) { Object.assign(t, o); guarda_('tipos', t); }
  else { o.id = 'T' + id_().slice(0, 5); o.orden = filas_('tipos').length + 1; anade_('tipos', o); }
  toca_(); return {};
}
function tipoBorrar_(d) {
  yo_(d, true);
  const t = filas_('tipos').filter(x => String(x.id) === String(d.id))[0];
  if (!t) throw new Error('Turno no encontrado');
  if (filas_('turnos').some(x => String(x.tipo) === String(t.id) && x.fecha >= hoy_())) throw new Error('Ese turno está puesto en el cuadrante de hoy en adelante. Quítalo de ahí primero');
  borra_('tipos', t); toca_(); return {};
}
function festivoGuardar_(d) {
  yo_(d, true);
  if (!esFecha_(d.fecha)) throw new Error('Elige la fecha');
  if (filas_('festivos').some(f => f.fecha === d.fecha)) throw new Error('Ese día ya está como festivo');
  anade_('festivos', { fecha: d.fecha, nombre: String(d.nombre || 'Festivo').slice(0, 40) }); toca_(); return {};
}
function festivoBorrar_(d) {
  yo_(d, true);
  const f = filas_('festivos').filter(x => x.fecha === d.fecha)[0];
  if (f) { borra_('festivos', f); toca_(); }
  return {};
}
function configGuardar_(d) {
  yo_(d, true);
  const nv = {};
  if (d.empresa !== undefined) { nv.empresa = String(d.empresa).trim().slice(0, 40); if (!nv.empresa) throw new Error('Pon el nombre de la empresa'); }
  if (d.diasAnio !== undefined) nv.diasAnio = Math.max(0, Math.min(366, Number(d.diasAnio) || 0));
  if (d.computo !== undefined) nv.computo = d.computo === 'laborables' ? 'laborables' : 'naturales';
  if (d.turnosVis !== undefined) nv.turnosVis = d.turnosVis === 'propios' ? 'propios' : 'todos';
  if (d.cambios !== undefined) nv.cambios = ['libre', 'admin'].indexOf(d.cambios) >= 0 ? d.cambios : 'no';
  const fs = filas_('config');
  Object.keys(nv).forEach(k => { const f = fs.filter(x => x.clave === k)[0]; if (f) { f.valor = nv[k]; guarda_('config', f); } else anade_('config', { clave: k, valor: nv[k] }); });
  if (d.aplicarDias && nv.diasAnio !== undefined) filas_('usuarios').filter(u => u.rol !== 'admin' && u.estado !== 'baja').forEach(u => { u.diasAnio = nv.diasAnio; guarda_('usuarios', u); });
  toca_(); return {};
}

/* ---------------- Google Authenticator ---------------- */
const B32 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
function b32dec_(s) { let bits = '', out = []; s.replace(/=+$/, '').split('').forEach(ch => { bits += ('00000' + B32.indexOf(ch).toString(2)).slice(-5); }); for (let i = 0; i + 8 <= bits.length; i += 8) { let b = parseInt(bits.substr(i, 8), 2); out.push(b > 127 ? b - 256 : b); } return out; }
function totpEn_(sec, paso) {
  const msg = []; let n = paso; for (let i = 7; i >= 0; i--) { msg[i] = n & 255; if (msg[i] > 127) msg[i] -= 256; n = Math.floor(n / 256); }
  const h = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_1, msg, b32dec_(sec)).map(b => b & 255);
  const o = h[19] & 15, bin = ((h[o] & 127) << 24) | (h[o + 1] << 16) | (h[o + 2] << 8) | h[o + 3];
  return ('000000' + (bin % 1e6)).slice(-6);
}
function totpOk_(sec, cod) { const p = Math.floor(Date.now() / 30000); for (let i = -1; i <= 1; i++) if (totpEn_(sec, p + i) === String(cod)) return true; return false; }
function totpStatus_(d) { yo_(d, true); soloPrincipal_(); return { activo: !!PropertiesService.getScriptProperties().getProperty('TOTP') }; }
function totpStart_(d) {
  yo_(d, true); soloPrincipal_();
  let s = ''; for (let i = 0; i < 32; i++) s += B32.charAt(Math.floor(Math.random() * 32));
  CacheService.getScriptCache().put('totp_new', s, 900);
  const c = conf_(), et = encodeURIComponent(c.empresa + ' Vacaciones');
  return { secret: s, uri: 'otpauth://totp/' + et + ':admin?secret=' + s + '&issuer=' + et };
}
function totpConfirm_(d) {
  yo_(d, true); soloPrincipal_();
  const s = CacheService.getScriptCache().get('totp_new');
  if (!s) throw new Error('Ha caducado. Vuelve a empezar');
  if (!totpOk_(s, String(d.code || '').trim())) throw new Error('El código no coincide. Revisa la hora del móvil y prueba otra vez');
  PropertiesService.getScriptProperties().setProperty('TOTP', s); return {};
}
function totpDisable_(d) { yo_(d, true); soloPrincipal_(); PropertiesService.getScriptProperties().deleteProperty('TOTP'); return {}; }

/* ---------------- llave NFC (la guarda esta app) ---------------- */
function llaveN_(s) { s = String(s || '').replace(/[^0-9a-f]/gi, '').toUpperCase(); if (s.length < 8 || s.length > 20) throw new Error('Llave no válida'); return s; }
function llavesLee_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('LLAVES') || '[]'); } catch (e) { return []; } }
function llaveComprueba_(sn) {
  const libre = freno_('nfc', 10), k = llaveN_(sn), ls = llavesLee_();
  let nueva = false;
  if (!ls.length) { PropertiesService.getScriptProperties().setProperty('LLAVES', JSON.stringify([k])); nueva = true; }   // la primera llave queda guardada
  else if (ls.indexOf(k) < 0) throw new Error('Esta llave no está autorizada');
  libre();
  const a = filas_('usuarios').filter(u => u.rol === 'admin' && u.estado === 'activo')[0];
  if (!a) throw new Error('No hay administrador');
  return { uid: a.id, nueva: nueva };
}
function llaveNfc_(d) { const r = llaveComprueba_(d.llave); return { token: sesion_(r.uid), nueva: r.nueva }; }
function llavePar_(d) {
  freno_('par', 40);
  const cod = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 24);
  CacheService.getScriptCache().put('par_' + cod, JSON.stringify({ estado: 'espera' }), 300);
  return { codigo: cod };
}
function llaveParLeer_(d) {
  const c = CacheService.getScriptCache(), k = 'par_' + String(d.codigo || '');
  if (!/^par_[0-9a-f]{24}$/.test(k) || !c.get(k)) throw new Error('El código ha caducado. Genera otro en el otro dispositivo');
  try {
    const r = llaveComprueba_(d.llave);
    c.put(k, JSON.stringify({ estado: 'ok', uid: r.uid, nueva: r.nueva }), 120);
    return { nueva: r.nueva };
  } catch (e) { c.put(k, JSON.stringify({ estado: 'denegado', motivo: e.message }), 120); throw e; }
}
function llaveEstado_(d) {
  const c = CacheService.getScriptCache(), k = 'par_' + String(d.codigo || '');
  if (!/^par_[0-9a-f]{24}$/.test(k)) throw new Error('Código no válido');
  const v = c.get(k); if (!v) return { estado: 'caducado' };
  const o = JSON.parse(v);
  if (o.estado === 'ok') { c.remove(k); return { estado: 'ok', token: sesion_(o.uid), nueva: o.nueva }; }
  return o;
}
function llaves_(d) { yo_(d, true); soloPrincipal_(); return { llaves: llavesLee_().map(k => '••••' + k.slice(-6)) }; }
function llaveBorrar_(d) {
  yo_(d, true); soloPrincipal_();
  const ls = llavesLee_(), i = Number(d.i);
  if (!(i >= 0 && i < ls.length)) throw new Error('Llave no encontrada');
  ls.splice(i, 1); PropertiesService.getScriptProperties().setProperty('LLAVES', JSON.stringify(ls)); return {};
}
function llaveAnadir_(d) {
  yo_(d, true); soloPrincipal_();
  const k = llaveN_(d.llave), ls = llavesLee_();
  if (ls.indexOf(k) >= 0) throw new Error('Esa llave ya estaba guardada');
  ls.push(k); PropertiesService.getScriptProperties().setProperty('LLAVES', JSON.stringify(ls)); return {};
}

/* =====================================================================
   SUBPANELES · clientes con licencia
   Cada subpanel guarda sus datos en pestañas «id · …» de esta misma hoja.
   A qué subpanel pertenece cada persona lo decide su correo.
   La licencia vive en el programa de Licencias; este script no sale a
   internet: el navegador hace de mensajero y todo va firmado (HMAC) con
   la clave LIC_KEY, que se vincula una sola vez desde la consola.
   ===================================================================== */
function paneles_() { const p = _pan; _pan = ''; const r = filas_('paneles'); _pan = p; return r; }
function panel_(id) { return paneles_().filter(x => String(x.id) === String(id))[0]; }
function soloPrincipal_() { if (_pan) throw new Error('No disponible en este panel'); }
/* busca el correo en el panel principal y en todos los subpaneles; deja _pan apuntando a donde esté */
function buscaMail_(mail) {
  const sitios = [''].concat(paneles_().map(p => String(p.id)));
  for (let i = 0; i < sitios.length; i++) { _pan = sitios[i]; const u = filas_('usuarios').filter(x => x.email === mail)[0]; if (u) return u; }
  _pan = ''; return null;
}
function mailOcupado_(mail, salvoId) {
  const aqui = _pan, sitios = [''].concat(paneles_().map(p => String(p.id)));
  let hay = false;
  sitios.forEach(pn => { _pan = pn; if (filas_('usuarios').some(x => x.email === mail && !(pn === aqui && x.id === salvoId))) hay = true; });
  _pan = aqui; return hay;
}

/* ---------------- licencia del subpanel ---------------- */
/* Tarifa por empleado: 1 € al mes cada uno de los tres primeros y 0,50 € cada uno desde el cuarto.
   La cuota se recalcula con los empleados que hay al renovar: el que se da de alta a mitad
   de un periodo ya pagado no se cobra hasta la renovación siguiente. */
const PRUEBA_DIAS = 15;
function tarifa_(n) { n = Math.max(1, Number(n) || 0); return n <= 3 ? n : 3 + (n - 3) * 0.5; }
function empleadosDe_(id) { const p = _pan; _pan = String(id); const n = filas_('usuarios').filter(u => u.rol !== 'admin' && u.estado !== 'baja').length; _pan = p; return n; }
function licOrden_(p, o) {
  const body = JSON.stringify(Object.assign({ ts: Date.now(), subpanel: String(p.id), codigo: String(p.licencia || '') }, o));
  return { body: body, firma: hmac_(licKey_(), body) };
}
function licKey_() { return PropertiesService.getScriptProperties().getProperty('LIC_KEY') || ''; }
function hmac_(k, t) { return Utilities.computeHmacSha256Signature(String(t), String(k), Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
const LIC_MAL = { vencida: 1, bloqueada: 1, inexistente: 1 };
/* se llama en cada petición de un subpanel: sin un estado de licencia reciente y firmado, no se sirve nada */
function licExige_() {
  const p = panel_(_pan);
  if (!p) throw new Error('Sesión caducada');
  if (p.estado === 'suspendido') throw new Error('SUSP|');
  if (!p.licencia && p.tipo === 'empleados' && licKey_()) throw new Error('LICNEW|');   // alta pública: falta registrar su licencia
  if (!p.licencia || !licKey_()) return;
  const v = CacheService.getScriptCache().get('lic_' + p.licencia);
  if (v) { const o = JSON.parse(v); if (o.exp > Date.now()) { if (o.mal) throw new Error('LIC|' + p.licencia + '|mal'); return; } }
  throw new Error('LIC|' + p.licencia);
}
/* el navegador trae el estado firmado por el programa de Licencias */
function licEstado_(d) {
  const k = licKey_(), e = d.est || {};
  const base = ['estado', e.codigo, e.estado, e.vence || '', e.tipo || '', e.exp].join('|');
  if (!k || !e.firma || hmac_(k, base) !== String(e.firma)) throw new Error('Estado de licencia no válido');
  if (Number(e.exp) < Date.now()) throw new Error('Estado de licencia caducado');
  const mal = !!LIC_MAL[e.estado];
  CacheService.getScriptCache().put('lic_' + e.codigo, JSON.stringify({ exp: mal ? Date.now() + 60000 : Number(e.exp), mal: mal, estado: e.estado, vence: e.vence || '', tipo: e.tipo || '' }), mal ? 60 : 21600);
  const r = { mal: mal }, p = paneles_().filter(x => String(x.licencia) === String(e.codigo))[0];
  /* tarifa por empleado: si la cuota registrada en Licencias no es la que toca, se manda la orden de ponerla al día */
  if (p && p.tipo === 'empleados' && e.tipo !== 'vitalicia' && e.estado !== 'inexistente' && e.precio !== undefined) {
    const t = tarifa_(empleadosDe_(p.id));
    if (Math.abs(Number(e.precio) - t) > 0.001) r.sync = licOrden_(p, { tipo: '', precio: t, descuento: 0 });
  }
  return r;
}
/* panel recién dado de alta: el navegador registra su licencia de prueba en Licencias y trae la respuesta firmada */
var _sinLic = false;
function licAlta_(d) {
  _sinLic = true; yo_(d);
  const p = panel_(_pan); if (!p) throw new Error('Sesión caducada');
  if (p.licencia) return { hecha: true };
  const id = String(p.id), pub = panPub_(p); _pan = id;
  return licOrden_(p, { cliente: pub.nombre, email: pub.admin, tipo: 'mensual', precio: tarifa_(pub.empleados), descuento: 0, prueba: PRUEBA_DIAS });
}
function licAltaPon_(d) {
  _sinLic = true; yo_(d);
  const p = panel_(_pan), k = licKey_(), r = d.res || {}; if (!p) throw new Error('Sesión caducada');
  if (p.licencia) return {};
  if (!k || hmac_(k, ['crear', r.codigo, String(p.id), r.ts].join('|')) !== String(r.firma)) throw new Error('La respuesta de Licencias no es válida');
  p.licencia = String(r.codigo); p.tipo = 'empleados'; p.precio = ''; guarda_('paneles', p);
  return {};
}
function licInfo_() {
  const p = panel_(_pan); if (!p || !p.licencia) return null;
  const v = CacheService.getScriptCache().get('lic_' + p.licencia), o = v ? JSON.parse(v) : {};
  const r = { codigo: String(p.licencia), vence: o.vence || '', tipo: o.tipo || (p.tipo === 'vitalicia' ? 'vitalicia' : 'mensual') };
  if (p.tipo === 'empleados' && r.tipo !== 'vitalicia') { const n = empleadosDe_(p.id); r.plan = { empleados: n, cuota: tarifa_(n), siguiente: tarifa_(Math.max(1, n) + 1) }; }
  return r;
}

/* ---------------- consola (solo el administrador del panel principal) ---------------- */
function conAbrir_(d) {
  yo_(d, true); soloPrincipal_();
  const libre = freno_('con', 6), sec = PropertiesService.getScriptProperties().getProperty('TOTP');
  if (!sec) throw new Error('SIN_TOTP');
  if (!totpOk_(sec, String(d.code || ''))) throw new Error('Código incorrecto');
  libre();
  CacheService.getScriptCache().put('con_' + sha_(d.token), '1', 7200);
  return {};
}
function con_(d) {
  yo_(d, true); soloPrincipal_();
  if (!CacheService.getScriptCache().get('con_' + sha_(d.token))) throw new Error('CON_CERRADA');
}
function panPub_(p) {
  _pan = String(p.id);
  const us = filas_('usuarios'), a = us.filter(u => u.rol === 'admin')[0];
  _pan = '';
  const n = us.filter(u => u.rol !== 'admin' && u.estado !== 'baja').length;
  return { id: String(p.id), nombre: p.nombre, licencia: String(p.licencia || ''), estado: p.estado || 'activo', tipo: String(p.tipo || ''), precio: p.tipo === 'empleados' ? String(tarifa_(n)) : String(p.precio || ''),
           admin: a ? a.email : '', empleados: n, creado: p.creado };
}
function panLista_(d) { con_(d); return { paneles: paneles_().map(panPub_), vinculada: !!licKey_() }; }
function panCrear_(d) {
  con_(d);
  return { item: panPub_(panel_(panNuevo_(d.nombre, d.adminNombre, d.adminEmail, d.telefono, ''))) };
}
/* crea el panel de un cliente con su administrador; tipo 'empleados' = licencia por empleado con días de prueba */
function panNuevo_(nom0, adm0, mail0, tel0, tipo) {
  const nombre = String(nom0 || '').trim().replace(/\s+/g, ' ').slice(0, 40);
  if (nombre.length < 2) throw new Error('Escribe el nombre de la empresa');
  const mail = email_(mail0), nomAdm = nombre_(adm0), d = { telefono: tel0 };
  _pan = '';
  if (mailOcupado_(mail, '')) throw new Error('Ya hay una cuenta con ese correo');
  let base = nombre.toLowerCase().normalize('NFD').replace(/[^a-z0-9]/g, '').slice(0, 16) || 'panel', id = base, n = 2;
  while (panel_(id) || HOJAS[id]) id = base + (n++);
  anade_('paneles', { id: id, nombre: nombre, licencia: '', estado: 'activo', creado: new Date(), tipo: tipo || '', precio: '' });
  _pan = id;
  Object.keys(PROPIAS).forEach(h => hoja_(h));
  hoja_('tipos').getRange(2, 1, TIPOS_DEF.length, TIPOS_DEF[0].length).setValues(TIPOS_DEF);
  const cf = { empresa: nombre, diasAnio: 30, computo: 'naturales', appUrl: conf0_().appUrl };
  hoja_('config').getRange(2, 1, 4, 2).setValues(Object.keys(cf).map(k => [k, cf[k]]));
  const tmp = claveTemp_(), sal = id_();
  anade_('usuarios', { id: id_(), nombre: nomAdm, email: mail, telefono: tel_(d.telefono), hash: hash_(tmp, sal), sal: sal, rol: 'admin', estado: 'activo', diasAnio: 0, color: COLORES[0], patron: '', creado: new Date() });
  toca_();
  const c = conf_(), enl = c.appUrl + '#entrar=' + Utilities.base64EncodeWebSafe(mail + '\n' + tmp).replace(/=+$/, '');
  correo_(mail, 'Tu panel de Vacaciones y turnos ya está listo', 'Hola ' + nomAdm.split(' ')[0] + ', ya tienes tu panel de <b>' + limpia_(nombre) + '</b> para organizar las vacaciones y los turnos de tu equipo.<br><br>Correo: <b>' + mail + '</b><br>Contraseña temporal: <b style="font-family:monospace;font-size:17px">' + tmp + '</b><br><br><a href="' + enl + '" style="color:#22d3ee;font-weight:700">Entrar ahora</a><br><br>Cámbiala en <b>Ajustes</b> en cuanto entres. Desde <b>Equipo</b> puedes dar de alta a tus empleados.' + (tipo === 'empleados' ? '<br><br>Tienes <b>' + PRUEBA_DIAS + ' días de prueba gratis</b>. Después pagas según tu equipo: 1 € al mes por empleado los tres primeros y 0,50 € por cada uno a partir del cuarto. Lo tienes todo en <b>Ajustes › Licencia del panel</b>.' : ''), c);
  _pan = '';
  return id;
}
function conf0_() { const p = _pan; _pan = ''; const c = conf_(); _pan = p; return c; }
function panEstado_(d) {
  con_(d);
  const p = panel_(d.id); if (!p) throw new Error('Panel no encontrado');
  if (['activo', 'suspendido'].indexOf(d.estado) < 0) throw new Error('Estado no válido');
  p.estado = d.estado; guarda_('paneles', p);
  return { item: panPub_(p) };
}
/* para verlo tal y como lo ve el cliente */
function panEntrar_(d) {
  con_(d);
  const p = panel_(d.id); if (!p) throw new Error('Panel no encontrado');
  _pan = String(p.id);
  const a = filas_('usuarios').filter(u => u.rol === 'admin' && u.estado === 'activo')[0];
  if (!a) { _pan = ''; throw new Error('Ese panel no tiene administrador'); }
  const t = sesion_(a.id); _pan = '';
  return { token: t };
}
/* vínculo con el programa de Licencias: la clave se genera aquí y solo viaja una vez */
function licVincula_(d) {
  con_(d);
  const P = PropertiesService.getScriptProperties();
  if (d.hecho) { P.setProperty('LIC_KEY', String(P.getProperty('LIC_KEY_N') || '')); P.deleteProperty('LIC_KEY_N'); return {}; }
  const k = (Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  P.setProperty('LIC_KEY_N', k);
  return { clave: k };
}
/* prepara la orden firmada para crear o cambiar la licencia de un subpanel */
function panLicPide_(d) {
  con_(d);
  const p = panel_(d.id), k = licKey_(); if (!p) throw new Error('Panel no encontrado');
  if (!k) throw new Error('SIN_VINCULO');
  const pub = panPub_(p), o = { ts: Date.now(), subpanel: pub.id, codigo: pub.licencia, cliente: pub.nombre, email: pub.admin, tipo: d.tipo === 'vitalicia' ? 'vitalicia' : d.tipo === 'mensual' || d.tipo === 'empleados' ? 'mensual' : '' };
  if (d.tipo === 'empleados') { o.precio = tarifa_(pub.empleados); o.descuento = 0; if (!pub.licencia) o.prueba = PRUEBA_DIAS; }
  else if (d.precio !== undefined && d.precio !== '') { o.precio = Number(String(d.precio).replace(',', '.')) || 0; o.descuento = Number(String(d.descuento || 0).replace(',', '.')) || 0; }
  const body = JSON.stringify(o);
  return { body: body, firma: hmac_(k, body) };
}
function panLicPon_(d) {
  con_(d);
  const p = panel_(d.id), k = licKey_(), r = d.res || {}; if (!p) throw new Error('Panel no encontrado');
  if (!k || hmac_(k, ['crear', r.codigo, String(p.id), r.ts].join('|')) !== String(r.firma)) throw new Error('La respuesta de Licencias no es válida');
  p.licencia = String(r.codigo); if (d.tipo) p.tipo = d.tipo; if (d.tipo === 'empleados') p.precio = ''; else if (d.precio !== undefined && d.precio !== '') p.precio = String(d.precio);
  guarda_('paneles', p);
  CacheService.getScriptCache().remove('lic_' + p.licencia);
  return { item: panPub_(p) };
}

/* =====================================================================
   CAMBIOS DE TURNO entre compañeros
   Ajuste «cambios» de cada panel: no · libre (basta con que el compañero
   acepte) · admin (además lo autoriza el administrador). Solo con el
   cuadrante público. Un cambio intercambia los turnos de los dos en las
   fechas indicadas.
   ===================================================================== */
function cambioModo_() { const c = conf_(); return c.turnosVis === 'propios' ? 'no' : (['libre', 'admin'].indexOf(c.cambios) >= 0 ? c.cambios : 'no'); }
function cambioVivo_(x) { return x.estado === 'pendiente' || x.estado === 'aceptado'; }
function cambiosPara_(u) {
  const lim = Date.now() - 14 * 864e5;
  return filas_('cambios').filter(x => (u.rol === 'admin' || x.de === u.id || x.a === u.id) && (cambioVivo_(x) || new Date(x.resuelto || x.creado).getTime() > lim))
    .map(x => ({ id: x.id, de: x.de, fecha1: x.fecha1, a: x.a, fecha2: x.fecha2, estado: x.estado, nota: x.nota, creado: x.creado }));
}
function turnoDe_(uid, f) { return filas_('turnos').filter(t => t.uid === uid && t.fecha === f)[0] || { tipo: '', nota: '' }; }
function deVac_(uid, f) { return filas_('vacaciones').some(v => v.uid === uid && v.estado === 'aprobada' && v.desde <= f && v.hasta >= f); }
function usr_(id) { return filas_('usuarios').filter(x => x.id === id)[0] || { nombre: 'Empleado', email: '' }; }
function cambioTxt_(x) { return x.fecha1 === x.fecha2 ? 'los turnos del <b>' + fTxt_(x.fecha1) + '</b>' : 'los turnos del <b>' + fTxt_(x.fecha1) + '</b> y del <b>' + fTxt_(x.fecha2) + '</b>'; }
function cambioPedir_(d) {
  const u = yo_(d), modo = cambioModo_();
  if (u.rol === 'admin') throw new Error('El administrador cambia los turnos directamente en el cuadrante');
  if (modo === 'no') throw new Error('Los cambios de turno no están activados');
  const f1 = String(d.fecha1 || ''), f2 = String(d.fecha2 || d.fecha1 || '');
  if (!esFecha_(f1) || !esFecha_(f2)) throw new Error('Fechas no válidas');
  if (f1 < hoy_() || f2 < hoy_()) throw new Error('No se pueden cambiar turnos de días pasados');
  const b = filas_('usuarios').filter(x => x.id === d.con && x.rol !== 'admin' && x.estado === 'activo')[0];
  if (!b || b.id === u.id) throw new Error('Elige un compañero');
  [f1, f2].forEach(f => { if (deVac_(u.id, f) || deVac_(b.id, f)) throw new Error('Uno de los dos está de vacaciones el ' + fTxt_(f)); });
  if (![f1, f2].some(f => turnoDe_(u.id, f).tipo || turnoDe_(b.id, f).tipo)) throw new Error('No hay ningún turno asignado en esas fechas');
  if (filas_('cambios').some(x => cambioVivo_(x) && x.de === u.id && x.a === b.id && x.fecha1 === f1 && x.fecha2 === f2)) throw new Error('Ya tienes una propuesta igual en curso');
  const x = { id: id_(), de: u.id, fecha1: f1, a: b.id, fecha2: f2, estado: 'pendiente', nota: limpia_(String(d.nota || '')).slice(0, 120), creado: new Date(), resuelto: '' };
  anade_('cambios', x); toca_();
  correo_(b.email, u.nombre + ' te propone un cambio de turno', '<b>' + u.nombre + '</b> te propone intercambiar ' + cambioTxt_(x) + '.' + (x.nota ? '<br>«' + x.nota + '»' : '') + '<br><br>Entra en la app, sección <b>Turnos</b>, para aceptarlo o rechazarlo.');
  return {};
}
function cambioHacer_(x) {
  const fs = x.fecha1 === x.fecha2 ? [x.fecha1] : [x.fecha1, x.fecha2], items = [];
  fs.forEach(f => {
    if (deVac_(x.de, f) || deVac_(x.a, f)) throw new Error('Uno de los dos está de vacaciones el ' + fTxt_(f) + ': el cambio ya no se puede aplicar');
    const ta = turnoDe_(x.de, f), tb = turnoDe_(x.a, f);
    items.push({ fecha: f, uid: x.de, tipo: tb.tipo, nota: tb.nota }, { fecha: f, uid: x.a, tipo: ta.tipo, nota: ta.nota });
  });
  ponTurnos_(items);
}
function cambioCierra_(x, estado) { x.estado = estado; x.resuelto = new Date(); guarda_('cambios', x); toca_(); }
function cambioResponder_(d) {
  const u = yo_(d), x = filas_('cambios').filter(c => c.id === d.id && c.a === u.id && c.estado === 'pendiente')[0];
  if (!x) throw new Error('Esa propuesta ya no está pendiente');
  const de = usr_(x.de), c = conf_();
  if (!d.ok) { cambioCierra_(x, 'rechazado'); correo_(de.email, 'Cambio de turno rechazado', '<b>' + u.nombre + '</b> no ha aceptado intercambiar ' + cambioTxt_(x) + '.', c); return {}; }
  const modo = cambioModo_();
  if (modo === 'no') throw new Error('Los cambios de turno ya no están activados');
  if (modo === 'admin') {
    cambioCierra_(x, 'aceptado');
    correo_(admin_(), 'Cambio de turno pendiente de autorizar', '<b>' + de.nombre + '</b> y <b>' + u.nombre + '</b> quieren intercambiar ' + cambioTxt_(x) + '.<br>Entra en la app, sección <b>Turnos</b>, para autorizarlo o denegarlo.', c);
    return {};
  }
  cambioHacer_(x); cambioCierra_(x, 'hecho');
  correo_(de.email, 'Cambio de turno confirmado', '<b>' + u.nombre + '</b> ha aceptado: ya están intercambiados ' + cambioTxt_(x) + '.', c);
  return {};
}
function cambioResolver_(d) {
  yo_(d, true);
  const x = filas_('cambios').filter(c => c.id === d.id && c.estado === 'aceptado')[0];
  if (!x) throw new Error('Ese cambio ya no está pendiente de autorizar');
  const de = usr_(x.de), a = usr_(x.a), c = conf_();
  if (d.ok) cambioHacer_(x);
  cambioCierra_(x, d.ok ? 'hecho' : 'rechazado');
  [de, a].forEach(p => correo_(p.email, d.ok ? 'Cambio de turno autorizado' : 'Cambio de turno denegado', d.ok ? 'Ya están intercambiados ' + cambioTxt_(x) + ' entre <b>' + de.nombre + '</b> y <b>' + a.nombre + '</b>.' : 'No se ha autorizado intercambiar ' + cambioTxt_(x) + ' entre <b>' + de.nombre + '</b> y <b>' + a.nombre + '</b>.', c));
  return {};
}
function cambioCancelar_(d) {
  const u = yo_(d), x = filas_('cambios').filter(c => c.id === d.id && c.de === u.id && cambioVivo_(c))[0];
  if (!x) throw new Error('Esa propuesta ya no se puede cancelar');
  cambioCierra_(x, 'cancelado');
  return {};
}
