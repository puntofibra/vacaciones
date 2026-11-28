
/* ---------------- subpaneles de otras apps (Vacaciones y turnos…) ----------------
   La app no llama a este script desde su servidor: el navegador hace de mensajero y
   todo va firmado (HMAC) con una clave propia de cada app, que se vincula una vez:
   ejecuta abrirVinculo() aquí y, antes de 15 minutos, VINCULAR en la consola de la app. */
var SUB_APPS = { vacaciones: { nombre: 'Vacaciones y turnos', url: 'https://puntofibra.github.io/vacaciones/', notas: 'Subpaneles de Vacaciones y turnos' } };
function hmac_(k, t) { return hex_(Utilities.computeHmacSha256Signature(String(t), String(k), Utilities.Charset.UTF_8)); }
function masDias_(n) { var f = new Date(); f.setDate(f.getDate() + n); return Utilities.formatDate(f, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function abrirVinculo() { props_().setProperty('SUBVINC_HASTA', String(Date.now() + 15 * 60000)); return 'Vínculo abierto durante 15 minutos'; }
function sub_(p) {
  var app = String(p.app || ''), def = SUB_APPS[app];
  if (!def) return { ok: false, error: 'App no válida' };
  var P = props_(), op = String(p.op || 'estado'), key = P.getProperty('SUBKEY_' + app) || '';
  if (op === 'vincular') {
    var k = String(p.clave || '');
    if (Number(P.getProperty('SUBVINC_HASTA') || 0) < Date.now()) return { ok: false, error: 'VINCULO_CERRADO' };
    if (k.length < 32) return { ok: false, error: 'Clave no válida' };
    P.setProperty('SUBKEY_' + app, k); P.deleteProperty('SUBVINC_HASTA');
    return { ok: true };
  }
  if (!key) return { ok: false, error: 'SIN_VINCULO' };
  /* la app vinculada aparece en Aplicaciones desde el primer momento, aunque aún no tenga licencias */
  if (!filas_('APPS').some(function (a) { return a.id === app; })) {
    var lk = LockService.getScriptLock(); lk.waitLock(20000);
    try { if (!filas_('APPS').some(function (a) { return a.id === app; })) alta_('APPS', { id: app, nombre: def.nombre, tipo: 'web', precio: '1', url: def.url, notas: def.notas, creado: ahora_(), estado: '' }); } finally { lk.releaseLock(); }
  }
  var cf = cfg_();
  if (op === 'estado') {
    var cod = String(p.codigo || '').toUpperCase().replace(/\s/g, ''), l = cod ? lic_(cod) : null, exp = Date.now() + 6 * 3600000, r;
    if (!l || l.app !== app) r = { ok: true, existe: false, codigo: cod, estado: 'inexistente', vence: '', tipo: '', soporte: String(cf.whatsapp || ''), pagos: [] };
    else {
      var e = estado_(l, cf), pr = num_(l.precio, 0), vit = l.tipo === 'vitalicia';
      if (String(l.ultimoUso || '').slice(0, 10) !== hoy_()) { l.ultimoUso = ahora_(); cambia_('LICENCIAS', l); }
      r = { ok: true, existe: true, codigo: l.codigo, cliente: l.cliente, tipo: vit ? 'vitalicia' : 'mensual', estado: e.ef, vence: l.vence || '', dias: e.dias, enGracia: e.enGracia,
            precio: pr, descuento: num_(l.descuento, 0), soporte: String(cf.whatsapp || ''),
            pagos: !vit && pr > 0 ? [1, 3, 12].map(function (mm) { var im = Math.round(pr * mm * 100) / 100; return { meses: mm, importe: im, url: enlacePago_(cf, im) }; }) : [] };
    }
    r.exp = exp; r.firma = hmac_(key, ['estado', r.codigo, r.estado, r.vence, r.tipo, exp].join('|'));
    return r;
  }
  if (op !== 'crear') return { ok: false, error: 'Operación no válida' };
  var body = String(p.body || ''), d;
  if (!p.firma || hmac_(key, body) !== String(p.firma)) return { ok: false, error: 'Firma no válida' };
  try { d = JSON.parse(body); } catch (err) { return { ok: false, error: 'Petición no válida' }; }
  if (Math.abs(Date.now() - Number(d.ts)) > 600000) return { ok: false, error: 'Petición caducada' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var tipo = String(d.tipo || ''), datos = {}, sub = String(d.subpanel || '');
    ['cliente', 'telefono', 'email'].forEach(function (c) { var v = String(d[c] || '').trim(); if (v) datos[c] = v; });
    if (String(d.precio == null ? '' : d.precio) !== '') {
      var precio = num_(d.precio, 0), dto = Math.max(0, num_(d.descuento, 0)); if (dto >= precio) dto = 0;
      datos.precio = String(Math.round((precio - dto) * 100) / 100); datos.descuento = dto ? String(dto) : '';
    }
    var cod2 = String(d.codigo || '').toUpperCase().replace(/\s/g, ''), ex = cod2 ? lic_(cod2) : null, ahoraMs = Date.now(), cFin, nueva = false;
    /* un subpanel solo tiene una licencia: si la orden se repite, se devuelve la que ya tiene (no se regala otra prueba) */
    if (!ex && !cod2 && sub) ex = filas_('LICENCIAS').filter(function (x) { return x.app === app && x.notas === 'Subpanel ' + sub; })[0] || null;
    if (ex && ex.app === app) {
      Object.keys(datos).forEach(function (c) { ex[c] = datos[c]; });
      if (tipo === 'vitalicia') { ex.tipo = 'vitalicia'; ex.vence = ''; if (ex.estado !== 'bloqueada') ex.estado = 'activa'; }
      else if (tipo === 'mensual') { ex.tipo = ''; if (!ex.vence) ex.vence = sumaMeses_(hoy_(), 1); }
      cambia_('LICENCIAS', ex); log_(ex.codigo, app, '', 'licencia del subpanel ' + sub + ' actualizada desde ' + def.nombre);
      cFin = ex.codigo;
    } else {
      var lics = filas_('LICENCIAS'), c2;
      do { c2 = azar_(4) + '-' + azar_(4) + '-' + azar_(4); } while (lics.some(function (x) { return x.codigo === c2; }));
      var vit2 = tipo === 'vitalicia', prueba = Math.max(0, Math.min(60, Math.floor(num_(d.prueba, 0))));
      alta_('LICENCIAS', { codigo: c2, app: app, cliente: datos.cliente || sub || 'Subpanel', telefono: datos.telefono || '', email: datos.email || '', estado: 'activa',
        vence: vit2 ? '' : (prueba > 0 ? masDias_(prueba) : sumaMeses_(hoy_(), 1)), precio: datos.precio || '0', descuento: datos.descuento || '', maxDisp: '0', gracia: '',
        notas: 'Subpanel ' + sub, creado: ahora_(), usos: '0', tipo: vit2 ? 'vitalicia' : '', origen: app });
      log_(c2, app, '', 'licencia ' + (vit2 ? 'vitalicia ' : prueba > 0 ? 'con ' + prueba + ' días de prueba ' : '') + 'creada desde ' + def.nombre + ' (subpanel ' + sub + ')');
      cFin = c2; nueva = true;
    }
    return { ok: true, codigo: cFin, nueva: nueva, ts: ahoraMs, firma: hmac_(key, ['crear', cFin, sub, ahoraMs].join('|')) };
  } finally { lock.releaseLock(); }
}
