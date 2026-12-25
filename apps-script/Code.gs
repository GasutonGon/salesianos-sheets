/* ==========================================================================
   SALESIANOS FORMOSA BASQUET · Backend en Google Apps Script + Google Sheets
   Reemplaza a la API Node/PostgreSQL: mismas rutas y mismas respuestas, así
   las páginas (sitio, aportes y administración) casi no cambian.
   Datos: hojas de este Google Sheet · Comprobantes: carpeta privada de Drive.
   ========================================================================== */
const TZ = 'America/Argentina/Buenos_Aires';
const COLS = {
  Config: ['clave', 'valor'],
  Categorias: ['id', 'nombre', 'aporte_sugerido', 'orden', 'activa'],
  Subcategorias: ['id', 'nombre', 'orden', 'activa'],
  Jugadores: ['id', 'codigo', 'apellido_nombre', 'dni', 'whatsapp', 'email', 'categoria_id', 'subcategoria_ids', 'estado', 'fecha_alta', 'consentimiento', 'consentimiento_at', 'creado_at'],
  Pagos: ['id', 'jugador_id', 'fecha_pago', 'forma_pago', 'importe_total', 'estado', 'comprobante_id', 'comprobante_mime', 'nota', 'origen', 'revisado_por', 'revisado_at', 'creado_at', 'periodos'],
  Torneos: ['id', 'evento', 'categoria', 'fecha', 'participantes'],
  Viajes: ['id', 'jugador_id', 'viaje', 'pago_adicional'],
  Indumentaria: ['id', 'jugador_id', 'remera', 'short', 'talle'],
  Admins: ['id', 'usuario', 'nombre', 'salt', 'hash', 'activo', 'creado_at'],
  Auditoria: ['id', 'at', 'admin', 'accion', 'detalle']
};
const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

/* ---------- utilidades ---------- */
const err = (status, msg) => ({ status: status, msg: msg });
const bad = (m) => err(400, m);
const hoy = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const ahora = () => Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss");
const mesActual = () => hoy().slice(0, 7);
const addMes = (m, n) => { let y = +m.slice(0, 4), k = +m.slice(5) - 1 + n; y += Math.floor(k / 12); k = ((k % 12) + 12) % 12; return y + '-' + String(k + 1).padStart(2, '0'); };
const esPeriodo = (m) => /^\d{4}-(0[1-9]|1[0-2])$/.test(String(m));
const esFecha = (d) => /^\d{4}-\d{2}-\d{2}$/.test(String(d)) && !isNaN(Date.parse(d));
const nombrePeriodo = (m) => MESES[+m.slice(5) - 1] + ' ' + m.slice(0, 4);
const sd = (v) => String(v == null ? '' : v).replace(/\D/g, '');
const limpio = (v, max) => String(v == null ? '' : v).trim().replace(/^[=+\-@\s]+/, '').slice(0, max || 200);
const esTrue = (v) => v === true || String(v) === 'true';
const porNombre = (a, b) => String(a.apellido_nombre).localeCompare(String(b.apellido_nombre), 'es');
const porOrden = (a, b) => (Number(a.orden) - Number(b.orden)) || String(a.nombre).localeCompare(String(b.nombre), 'es');
function vDni(v) { const d = sd(v); if (!/^\d{7,9}$/.test(d)) throw bad('El DNI debe tener entre 7 y 9 números, sin puntos'); return d; }
function vWa(v, obl, estricto) {
  let t = sd(v); if (!t && !obl) return '';
  const m = 'El WhatsApp debe tener 10 números, sin 0, 15 ni +54 (ej: 3704508819)';
  if (estricto && (t.length !== 10 || /^(0|54|15)/.test(t))) throw bad(m);
  if (t.indexOf('549') === 0 && t.length === 13) t = t.slice(3); else if (t.indexOf('54') === 0 && t.length === 12) t = t.slice(2);
  t = t.replace(/^0+/, ''); if (!/^\d{10}$/.test(t) || /^(0|54|15)/.test(t)) throw bad(m); return t;
}
function vMail(v, obl) { const e = String(v == null ? '' : v).trim(); if (!e) { if (obl) throw bad('El email es obligatorio'); return ''; } if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e) || e.length > 120) throw bad('Email inválido'); return e; }
function vNombre(v) { const n = limpio(String(v == null ? '' : v).replace(/\s+/g, ' '), 100); if (n.length < 3) throw bad('Ingresá apellido y nombre'); return n; }
function mascara(n) { const p = String(n).split(','), ap = p.shift(); return p.length ? ap.trim() + ', ' + p.join(',').trim().charAt(0) + '.' : ap.trim().split(' ')[0] + ' ' + ap.trim().charAt(0) + '.'; }
function periodosDisponibles(inicio) { const fin = addMes(mesActual(), 1), out = []; for (let m = inicio; m <= fin; m = addMes(m, 1)) out.push(m); return out; }
function limite(clave, max, seg) { const c = CacheService.getScriptCache(), n = Number(c.get(clave) || 0) + 1; c.put(clave, String(n), seg); if (n > max) throw err(429, 'Demasiados intentos. Probá de nuevo en unos minutos.'); }

/* ---------- acceso a las hojas (todo se guarda como texto) ---------- */
const hoja = (n) => { const s = SpreadsheetApp.getActive().getSheetByName(n); if (!s) throw err(500, 'Falta la hoja ' + n + '. Ejecutá Salesianos > Configurar sistema.'); return s; };
function leer(n) {
  const s = hoja(n), ks = COLS[n], last = s.getLastRow(); if (last < 2) return [];
  return s.getRange(2, 1, last - 1, ks.length).getValues().map((r, i) => { const o = { _f: i + 2 }; ks.forEach((k, j) => { o[k] = r[j]; }); return o; });
}
const fila = (n, o) => COLS[n].map((k) => (o[k] == null ? '' : String(o[k])));
function insertar(n, o) { const s = hoja(n), f = s.getLastRow() + 1; if (f > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 500); s.getRange(f, 1, 1, COLS[n].length).setNumberFormat('@').setValues([fila(n, o)]); return o; }
function guardar(n, o) { hoja(n).getRange(o._f, 1, 1, COLS[n].length).setNumberFormat('@').setValues([fila(n, o)]); return o; }
function borrar(n, o) { hoja(n).deleteRow(o._f); }
const nuevoId = (n) => leer(n).reduce((m, x) => Math.max(m, Number(x.id) || 0), 0) + 1;
function cfg() {
  const o = {}; leer('Config').forEach((r) => { o[r.clave] = r.valor; });
  return { titular: o.titular || '', alias: o.alias || '', cbu: o.cbu || '', inicio: o.inicio || '2026-10', max_periodo: Number(o.max_periodo || 5000), url_publica: o.url_publica || '' };
}
function setCfg(k, v) { const r = leer('Config').filter((x) => x.clave === k)[0]; if (r) { r.valor = v; guardar('Config', r); } else insertar('Config', { clave: k, valor: v }); }
function audit(accion, detalle, usuario) { try { insertar('Auditoria', { id: hoja('Auditoria').getLastRow(), at: ahora(), admin: usuario || '', accion: accion, detalle: JSON.stringify(detalle || null) }); } catch (e) { /* no frena la operación */ } }

/* ---------- contraseñas y sesiones ---------- */
const secreto = () => PropertiesService.getScriptProperties().getProperty('SECRET');
function hashear(pw, salt) { let h = salt + '|' + pw; for (let i = 0; i < 1500; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt)); return h; }
const iguales = (a, b) => { a = String(a); b = String(b); if (a.length !== b.length) return false; let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; };
const firma = (s) => Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secreto()));
function emitir(a) { const p = Utilities.base64EncodeWebSafe(JSON.stringify({ sub: Number(a.id), usr: a.usuario, pv: String(a.hash).slice(0, 12), exp: Date.now() + 8 * 3600e3 })); return p + '.' + firma(p); }
function auth(t) {
  const x = String(t || '').split('.'); if (x.length !== 2 || !iguales(firma(x[0]), x[1])) throw err(401, 'No autorizado');
  let d; try { d = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(x[0])).getDataAsString()); } catch (e) { throw err(401, 'No autorizado'); }
  const a = leer('Admins').filter((r) => Number(r.id) === d.sub)[0];
  if (d.exp < Date.now() || !a || !esTrue(a.activo) || String(a.hash).slice(0, 12) !== d.pv) throw err(401, 'Sesión vencida');
  return a;
}
function pwValida(p) { if (String(p || '').length < 10) throw bad('La contraseña debe tener al menos 10 caracteres'); return String(p); }
function crearAdmin(usuario, nombre, pw) {
  const u = String(usuario).trim().toLowerCase(); pwValida(pw);
  if (!/^[a-z0-9._-]{3,30}$/.test(u)) throw bad('Usuario inválido (3 a 30 letras, números, punto o guion)');
  const salt = Utilities.getUuid(), h = hashear(pw, salt), ex = leer('Admins').filter((r) => r.usuario === u)[0];
  if (ex) { ex.salt = salt; ex.hash = h; ex.activo = 'true'; guardar('Admins', ex); return ex; }
  return insertar('Admins', { id: nuevoId('Admins'), usuario: u, nombre: limpio(nombre, 80), salt: salt, hash: h, activo: 'true', creado_at: ahora() });
}

/* ---------- archivos (comprobantes en Drive) ---------- */
const FORMATOS = [
  { mime: 'image/jpeg', ext: 'jpg', ok: (b) => b[0] === 255 && b[1] === 216 && b[2] === 255 },
  { mime: 'image/png', ext: 'png', ok: (b) => b[0] === 137 && b[1] === 80 && b[2] === 78 && b[3] === 71 },
  { mime: 'image/webp', ext: 'webp', ok: (b) => b[0] === 82 && b[1] === 73 && b[2] === 70 && b[3] === 70 && b[8] === 87 && b[9] === 69 && b[10] === 66 && b[11] === 80 },
  { mime: 'application/pdf', ext: 'pdf', ok: (b) => b[0] === 37 && b[1] === 80 && b[2] === 68 && b[3] === 70 }
];
function leerArchivo(dataUrl) {
  const m = /^data:([\w/+.-]+);base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl == null ? '' : dataUrl));
  if (!m) throw bad('Subí una imagen (JPG, PNG) o un PDF');
  const bytes = Utilities.base64Decode(m[2]); if (bytes.length > 2500000) throw bad('El archivo es demasiado grande (máximo 2,5 MB)');
  const b = bytes.map((x) => x & 255), f = FORMATOS.filter((x) => x.ok(b))[0];
  if (!f) throw bad('Subí una imagen (JPG, PNG) o un PDF');
  return { bytes: bytes, ext: f.ext, mime: f.mime };
}
const carpeta = () => DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('CARPETA'));

/* ---------- lógica de pagos ---------- */
function validarPeriodos(lista, c) {
  if (!Array.isArray(lista) || !lista.length) throw bad('Elegí al menos un período');
  if (lista.length > 12) throw bad('Elegí hasta 12 períodos por pago');
  const vistos = {};
  return lista.map((x) => {
    const periodo = String((x && (x.periodo || x.mes)) || ''), importe = Number(x && x.importe);
    if (!esPeriodo(periodo) || periodo < c.inicio) throw bad('Período inválido');
    if (vistos[periodo]) throw bad('Período repetido'); vistos[periodo] = 1;
    if (!Number.isInteger(importe) || importe < 1 || importe > c.max_periodo) throw bad('El importe de ' + nombrePeriodo(periodo) + ' debe ser un número entero entre $1 y $' + c.max_periodo);
    return { periodo: periodo, importe: importe };
  });
}
const periodosDe = (p) => { try { return JSON.parse(p.periodos || '[]'); } catch (e) { return []; } };
function crearPago(o) {
  let periodos = o.periodos;
  const ocupados = {}; leer('Pagos').filter((p) => String(p.jugador_id) === String(o.jugadorId) && (p.estado === 'Aprobado' || p.estado === 'Pendiente')).forEach((p) => periodosDe(p).forEach((x) => { ocupados[x.periodo] = 1; }));
  const ya = periodos.filter((x) => ocupados[x.periodo]);
  if (ya.length) {
    if (!o.omitirDuplicados) throw bad('Ya hay un pago registrado para: ' + ya.map((x) => nombrePeriodo(x.periodo)).join(', '));
    periodos = periodos.filter((x) => !ocupados[x.periodo]); if (!periodos.length) return null;
  }
  const id = nuevoId('Pagos'), total = periodos.reduce((a, x) => a + x.importe, 0);
  let cid = '', mime = '';
  if (o.archivo) { const f = carpeta().createFile(Utilities.newBlob(o.archivo.bytes, o.archivo.mime, 'comprobante-' + id + '-' + Utilities.getUuid().slice(0, 8) + '.' + o.archivo.ext)); cid = f.getId(); mime = o.archivo.mime; }
  insertar('Pagos', { id: id, jugador_id: o.jugadorId, fecha_pago: o.fecha, forma_pago: o.forma, importe_total: total, estado: o.estado || 'Pendiente', comprobante_id: cid, comprobante_mime: mime, nota: o.nota || '', origen: o.origen || 'web', revisado_por: o.revisadoPor || '', revisado_at: o.revisadoPor ? ahora() : '', creado_at: ahora(), periodos: JSON.stringify(periodos) });
  return { id: id, total: total, periodos: periodos.length };
}
function borrarComprobante(p) { if (p.comprobante_id) { try { DriveApp.getFileById(p.comprobante_id).setTrashed(true); } catch (e) { /* ya no existe */ } } }
function historial(p, j) {
  const per = periodosDe(p);
  return { pago_id: Number(p.id), fecha_pago: p.fecha_pago, jugador_id: Number(p.jugador_id), codigo: j.codigo, apellido_nombre: j.apellido_nombre, dni: j.dni, whatsapp: j.whatsapp || null, forma_pago: p.forma_pago, estado: p.estado, importe_total: Number(p.importe_total), nota: p.nota || null, origen: p.origen, tiene_comprobante: !!p.comprobante_id, periodos: per.map((x) => x.periodo), detalle: per };
}
const mapaPor = (filas, k) => { const m = {}; filas.forEach((x) => { m[x[k]] = x; }); return m; };
const subIds = (j) => String(j.subcategoria_ids || '').split(',').filter(Boolean).map(Number);
function deudores(mes) {
  const c = cfg(); if (mes < c.inicio) return [];
  const ocupados = {}; leer('Pagos').filter((p) => p.estado === 'Aprobado' || p.estado === 'Pendiente').forEach((p) => periodosDe(p).forEach((x) => { if (x.periodo === mes) ocupados[p.jugador_id] = 1; }));
  const cats = mapaPor(leer('Categorias'), 'id');
  return leer('Jugadores').filter((j) => j.estado === 'Activo' && !ocupados[j.id]).sort(porNombre).map((j) => ({ id: Number(j.id), codigo: j.codigo, apellido_nombre: j.apellido_nombre, dni: j.dni, whatsapp: j.whatsapp || null, email: j.email || null, categoria: cats[j.categoria_id] ? cats[j.categoria_id].nombre : null }));
}
function enviarRecordatorios(mes) {
  const due = deudores(mes), c = cfg(); let enviados = 0;
  due.forEach((j) => {
    if (!j.email || MailApp.getRemainingDailyQuota() < 1) return;
    const nombre = String(j.apellido_nombre).split(',').pop().trim();
    try { MailApp.sendEmail(j.email, 'Salesianos Formosa Basquet · aporte solidario', 'Hola ' + nombre + '! Te recordamos tu aporte solidario de ' + nombrePeriodo(mes) + '. Podés transferir y subir el comprobante en ' + c.url_publica + '/aportes/\n\nSi ya lo hiciste, ignorá este mensaje. ¡Gracias!'); enviados++; } catch (e) { console.error('Email no enviado a ' + j.id + ': ' + e); }
  });
  return { due: due.length, enviados: enviados };
}
function datosJugador(b, c) {
  const catId = b.categoria_id ? Number(b.categoria_id) : null, ids = Array.from(new Set((Array.isArray(b.subcategoria_ids) ? b.subcategoria_ids : []).map(Number)));
  if ((catId !== null && (!Number.isInteger(catId) || catId < 1)) || ids.some((x) => !Number.isInteger(x) || x < 1)) throw bad('Datos inválidos');
  if (!catId && !ids.length) throw bad('Elegí una categoría, una subcategoría o ambas');
  if (catId && !leer('Categorias').some((x) => Number(x.id) === catId && (!c.soloActivas || esTrue(x.activa)))) throw bad('Categoría inválida');
  const subs = leer('Subcategorias').filter((x) => !c.soloActivas || esTrue(x.activa)).map((x) => Number(x.id));
  if (ids.some((x) => subs.indexOf(x) < 0)) throw bad('Subcategoría inválida');
  return { catId: catId, ids: ids };
}

/* ---------- rutas ---------- */
const R = [];
const ruta = (m, p, f) => R.push([m, new RegExp('^' + p + '$'), f]);

ruta('GET', '/public/config', () => {
  const c = cfg();
  return { banco: { titular: c.titular, alias: c.alias, cbu: c.cbu }, inicio: c.inicio, max_periodo: c.max_periodo, periodos: periodosDisponibles(c.inicio), hoy: hoy(),
    categorias: leer('Categorias').filter((x) => esTrue(x.activa)).sort(porOrden).map((x) => ({ id: Number(x.id), nombre: x.nombre, aporte_sugerido: Number(x.aporte_sugerido) })),
    subcategorias: leer('Subcategorias').filter((x) => esTrue(x.activa)).sort(porOrden).map((x) => ({ id: Number(x.id), nombre: x.nombre })) };
});
ruta('POST', '/public/jugadores', (c) => {
  const b = c.b; limite('reg', 60, 3600);
  if (!b.consentimiento) throw bad('Falta el consentimiento de datos');
  const nombre = vNombre(b.apellido_nombre), dni = vDni(b.dni), wa = vWa(b.whatsapp, true, true), email = vMail(b.email, true), d = datosJugador(b, { soloActivas: true });
  if (leer('Jugadores').some((j) => j.dni === dni)) throw err(409, 'Ese DNI ya está registrado: entrá a "Mis aportes"');
  const id = nuevoId('Jugadores'), codigo = String(id).padStart(4, '0');
  insertar('Jugadores', { id: id, codigo: codigo, apellido_nombre: nombre, dni: dni, whatsapp: wa, email: email, categoria_id: d.catId || '', subcategoria_ids: d.ids.join(','), estado: 'Activo', fecha_alta: hoy(), consentimiento: 'true', consentimiento_at: ahora(), creado_at: ahora() });
  return { status: 201, codigo: codigo };
});
ruta('POST', '/public/estado', (c) => {
  const dni = sd(c.b.dni); if (!/^\d{7,9}$/.test(dni)) throw bad('Ingresá un DNI válido');
  limite('est-' + dni, 10, 600); limite('est-global-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmm'), 60, 120);
  const j = leer('Jugadores').filter((x) => x.dni === dni)[0]; if (!j) throw err(404, 'DNI no encontrado');
  const cat = leer('Categorias').filter((x) => String(x.id) === String(j.categoria_id))[0], subs = mapaPor(leer('Subcategorias'), 'id');
  const pagos = leer('Pagos').filter((p) => String(p.jugador_id) === String(j.id)).sort((a, b) => (b.fecha_pago.localeCompare(a.fecha_pago)) || (Number(b.id) - Number(a.id)));
  return { nombre: mascara(j.apellido_nombre), categoria: cat ? cat.nombre : null, subcategorias: subIds(j).map((x) => subs[x] && subs[x].nombre).filter(Boolean), aporte_sugerido: cat ? Number(cat.aporte_sugerido) : 1500,
    pagos: pagos.map((p) => ({ id: Number(p.id), fecha_pago: p.fecha_pago, forma_pago: p.forma_pago, estado: p.estado, importe_total: Number(p.importe_total), nota: p.nota || null, periodos: periodosDe(p) })) };
});
ruta('POST', '/public/pagos', (c) => {
  const dni = sd(c.b.dni), cf = cfg(); limite('pag-' + dni, 10, 3600);
  const periodos = validarPeriodos(c.b.periodos, cf), archivo = leerArchivo(c.b.archivo);
  const j = leer('Jugadores').filter((x) => x.dni === dni && x.estado === 'Activo')[0]; if (!j) throw err(404, 'DNI no encontrado');
  const p = crearPago({ jugadorId: j.id, fecha: hoy(), forma: 'Transferencia', estado: 'Pendiente', origen: 'web', periodos: periodos, archivo: archivo });
  return { status: 201, total: p.total };
});

ruta('POST', '/admin/login', (c) => {
  const usuario = String(c.b.usuario == null ? '' : c.b.usuario).trim().toLowerCase().slice(0, 50), clave = 'lf-' + usuario;
  if (Number(CacheService.getScriptCache().get(clave) || 0) >= 8) throw err(429, 'Demasiados intentos. Esperá 15 minutos.');
  const a = leer('Admins').filter((r) => r.usuario === usuario && esTrue(r.activo))[0];
  if (!a || !iguales(hashear(String(c.b.password == null ? '' : c.b.password), a.salt), a.hash)) {
    const k = CacheService.getScriptCache(); k.put(clave, String(Number(k.get(clave) || 0) + 1), 900);
    audit('login_fallido', { usuario: usuario }, usuario); throw err(401, 'Usuario o contraseña incorrectos');
  }
  CacheService.getScriptCache().remove(clave); audit('login', null, a.usuario);
  return { token: emitir(a), usuario: a.usuario, nombre: a.nombre, expira_horas: 8 };
});
ruta('GET', '/admin/me', (c) => ({ usuario: c.u.usuario, nombre: c.u.nombre }));

ruta('GET', '/admin/categorias', () => {
  const js = leer('Jugadores'), ct = (id) => js.filter((j) => String(j.categoria_id) === String(id)).length, st = (id) => js.filter((j) => subIds(j).indexOf(Number(id)) >= 0).length;
  return { categorias: leer('Categorias').sort(porOrden).map((x) => ({ id: Number(x.id), nombre: x.nombre, aporte_sugerido: Number(x.aporte_sugerido), orden: Number(x.orden), activa: esTrue(x.activa), jugadores: ct(x.id) })),
    subcategorias: leer('Subcategorias').sort(porOrden).map((x) => ({ id: Number(x.id), nombre: x.nombre, orden: Number(x.orden), activa: esTrue(x.activa), jugadores: st(x.id) })) };
});
[['categorias', 'Categorias', true], ['subcategorias', 'Subcategorias', false]].forEach((d) => {
  const tabla = d[1], conAporte = d[2];
  const campos = (b) => { const n = limpio(String(b.nombre == null ? '' : b.nombre).replace(/\s+/g, ' '), 60); if (n.length < 2) throw bad('El nombre debe tener entre 2 y 60 letras'); const o = { nombre: n, activa: b.activa !== false ? 'true' : 'false' }; if (conAporte) { const a = Number(b.aporte_sugerido == null ? 1500 : b.aporte_sugerido); if (!(a >= 1 && a <= 5000)) throw bad('El aporte sugerido debe estar entre $1 y $5.000'); o.aporte_sugerido = a; } return o; };
  const dup = (o, id) => { if (leer(tabla).some((x) => String(x.nombre).toLowerCase() === o.nombre.toLowerCase() && String(x.id) !== String(id))) throw err(409, 'Ya existe una con ese nombre'); };
  ruta('POST', '/admin/' + d[0], (c) => { const o = campos(c.b); dup(o, 0); o.id = nuevoId(tabla); o.orden = leer(tabla).reduce((m, x) => Math.max(m, Number(x.orden) || 0), 0) + 1; insertar(tabla, o); audit(d[0] + '_crear', o, c.u.usuario); return { status: 201, item: o }; });
  ruta('PUT', '/admin/' + d[0] + '/(\\d+)', (c) => { const x = leer(tabla).filter((r) => String(r.id) === c.g[0])[0]; if (!x) throw err(404, 'No encontrada'); const o = campos(c.b); dup(o, x.id); Object.assign(x, o); guardar(tabla, x); audit(d[0] + '_editar', o, c.u.usuario); return { item: x }; });
  ruta('DELETE', '/admin/' + d[0] + '/(\\d+)', (c) => {
    const x = leer(tabla).filter((r) => String(r.id) === c.g[0])[0]; if (!x) throw err(404, 'No encontrada'); let n = 0;
    leer('Jugadores').forEach((j) => {
      if (conAporte && String(j.categoria_id) === c.g[0]) { j.categoria_id = ''; guardar('Jugadores', j); n++; }
      if (!conAporte && subIds(j).indexOf(Number(c.g[0])) >= 0) { j.subcategoria_ids = subIds(j).filter((s) => s !== Number(c.g[0])).join(','); guardar('Jugadores', j); n++; }
    });
    borrar(tabla, x); audit(d[0] + '_eliminar', { nombre: x.nombre, jugadores_afectados: n }, c.u.usuario); return { jugadores_afectados: n };
  });
});

ruta('GET', '/admin/jugadores', (c) => {
  const cats = mapaPor(leer('Categorias'), 'id'), subs = mapaPor(leer('Subcategorias'), 'id'), pagos = leer('Pagos').filter((p) => p.estado === 'Aprobado');
  const t = String(c.q.q || '').trim().toLowerCase();
  return { jugadores: leer('Jugadores').filter((j) => {
    if (t && String(j.apellido_nombre).toLowerCase().indexOf(t) < 0 && j.dni.indexOf(t) < 0 && String(j.whatsapp).indexOf(t) < 0) return false;
    if (c.q.estado && j.estado !== c.q.estado) return false;
    if (c.q.categoria_id === 'none') { if (j.categoria_id) return false; } else if (c.q.categoria_id && String(j.categoria_id) !== c.q.categoria_id) return false;
    if (c.q.subcategoria_id && subIds(j).indexOf(Number(c.q.subcategoria_id)) < 0) return false; return true;
  }).sort(porNombre).map((j) => {
    const mios = pagos.filter((p) => String(p.jugador_id) === String(j.id)), per = {}; mios.forEach((p) => periodosDe(p).forEach((x) => { per[x.periodo] = 1; }));
    const fechas = mios.map((p) => p.fecha_pago).sort();
    return { id: Number(j.id), codigo: j.codigo, apellido_nombre: j.apellido_nombre, dni: j.dni, whatsapp: j.whatsapp || null, email: j.email || null, categoria_id: j.categoria_id ? Number(j.categoria_id) : null, categoria: cats[j.categoria_id] ? cats[j.categoria_id].nombre : null, estado: j.estado, fecha_alta: j.fecha_alta, consentimiento: esTrue(j.consentimiento),
      subcategorias: subIds(j).filter((s) => subs[s]).map((s) => ({ id: s, nombre: subs[s].nombre })), primer_pago: fechas[0] || null, ultimo_pago: fechas[fechas.length - 1] || null, total_abonado: mios.reduce((a, p) => a + Number(p.importe_total), 0), periodos_abonados: Object.keys(per).length };
  }) };
});
function camposJugador(b, id) {
  const d = datosJugador(b, {}), dni = vDni(b.dni);
  if (leer('Jugadores').some((j) => j.dni === dni && String(j.id) !== String(id))) throw err(409, 'Ese DNI ya está registrado');
  if (b.fecha_alta && !esFecha(b.fecha_alta)) throw bad('Fecha de alta inválida');
  return { apellido_nombre: vNombre(b.apellido_nombre), dni: dni, whatsapp: vWa(b.whatsapp, false), email: vMail(b.email), categoria_id: d.catId || '', subcategoria_ids: d.ids.join(','), estado: b.estado === 'Baja' ? 'Baja' : 'Activo', fecha_alta: b.fecha_alta || hoy() };
}
ruta('POST', '/admin/jugadores', (c) => { const o = camposJugador(c.b, 0); o.id = nuevoId('Jugadores'); o.codigo = String(o.id).padStart(4, '0'); o.consentimiento = 'false'; o.creado_at = ahora(); insertar('Jugadores', o); audit('jugador_crear', { id: o.id }, c.u.usuario); return { status: 201, id: o.id }; });
ruta('PUT', '/admin/jugadores/(\\d+)', (c) => { const j = leer('Jugadores').filter((r) => String(r.id) === c.g[0])[0]; if (!j) throw err(404, 'Jugador no encontrado'); Object.assign(j, camposJugador(c.b, j.id)); guardar('Jugadores', j); audit('jugador_editar', { id: Number(j.id) }, c.u.usuario); return {}; });
ruta('DELETE', '/admin/jugadores/(\\d+)', (c) => {
  const j = leer('Jugadores').filter((r) => String(r.id) === c.g[0])[0]; if (!j) throw err(404, 'Jugador no encontrado');
  if (String(c.q.confirmar || '') !== j.dni) throw bad('Para eliminar, confirmá escribiendo el DNI del jugador');
  leer('Pagos').filter((p) => String(p.jugador_id) === c.g[0]).reverse().forEach((p) => { borrarComprobante(p); borrar('Pagos', p); });
  ['Viajes', 'Indumentaria'].forEach((n) => leer(n).filter((x) => String(x.jugador_id) === c.g[0]).reverse().forEach((x) => borrar(n, x)));
  borrar('Jugadores', j); audit('jugador_eliminar', { id: Number(j.id), dni: j.dni, nombre: j.apellido_nombre }, c.u.usuario); return {};
});

ruta('GET', '/admin/pagos', (c) => {
  const js = mapaPor(leer('Jugadores'), 'id'), t = String(c.q.q || '').trim().toLowerCase();
  return { pagos: leer('Pagos').filter((p) => js[p.jugador_id]).map((p) => historial(p, js[p.jugador_id])).filter((p) => {
    if (t && String(p.apellido_nombre).toLowerCase().indexOf(t) < 0 && p.dni.indexOf(t) < 0 && String(p.whatsapp || '').indexOf(t) < 0) return false;
    if (c.q.forma && p.forma_pago !== c.q.forma) return false; if (c.q.estado && p.estado !== c.q.estado) return false;
    if (c.q.desde && esFecha(c.q.desde) && p.fecha_pago < c.q.desde) return false; if (c.q.hasta && esFecha(c.q.hasta) && p.fecha_pago > c.q.hasta) return false;
    if (c.q.jugador_id && String(p.jugador_id) !== c.q.jugador_id) return false; return true;
  }).sort((a, b) => b.fecha_pago.localeCompare(a.fecha_pago) || b.pago_id - a.pago_id).slice(0, 2000) };
});
ruta('POST', '/admin/pagos', (c) => {
  const b = c.b, cf = cfg(), periodos = validarPeriodos(b.periodos, cf);
  if (['Efectivo', 'Transferencia'].indexOf(b.forma_pago) < 0) throw bad('Elegí la forma de pago');
  const estado = ['Aprobado', 'Pendiente', 'Rechazado'].indexOf(b.estado) >= 0 ? b.estado : 'Aprobado';
  if (b.fecha_pago && !esFecha(b.fecha_pago)) throw bad('Fecha de pago inválida');
  if (!leer('Jugadores').some((j) => String(j.id) === String(b.jugador_id))) throw err(404, 'Jugador no encontrado');
  const p = crearPago({ jugadorId: Number(b.jugador_id), fecha: b.fecha_pago || hoy(), forma: b.forma_pago, estado: estado, origen: 'admin', periodos: periodos, revisadoPor: estado === 'Pendiente' ? '' : c.u.usuario });
  audit('pago_crear', { pago: p.id, jugador: b.jugador_id, total: p.total, estado: estado }, c.u.usuario); return { status: 201, id: p.id, total: p.total };
});
ruta('PUT', '/admin/pagos/(\\d+)/revision', (c) => {
  const estado = c.b.estado, nota = limpio(c.b.nota, 300); if (['Aprobado', 'Rechazado'].indexOf(estado) < 0) throw bad('Estado inválido');
  const p = leer('Pagos').filter((r) => String(r.id) === c.g[0])[0]; if (!p) throw err(404, 'Pago no encontrado');
  if (estado === 'Aprobado') {
    const mios = periodosDe(p).map((x) => x.periodo), dup = {};
    leer('Pagos').filter((o) => o.jugador_id === p.jugador_id && o.id !== p.id && o.estado === 'Aprobado').forEach((o) => periodosDe(o).forEach((x) => { if (mios.indexOf(x.periodo) >= 0) dup[x.periodo] = 1; }));
    if (Object.keys(dup).length) throw bad('Ya hay otro pago aprobado para: ' + Object.keys(dup).join(', '));
  }
  p.estado = estado; p.nota = estado === 'Rechazado' ? nota : ''; p.revisado_por = c.u.usuario; p.revisado_at = ahora(); guardar('Pagos', p);
  audit(estado === 'Aprobado' ? 'pago_aprobar' : 'pago_rechazar', { pago: Number(p.id), nota: nota }, c.u.usuario); return {};
});
ruta('DELETE', '/admin/pagos/(\\d+)', (c) => { const p = leer('Pagos').filter((r) => String(r.id) === c.g[0])[0]; if (!p) throw err(404, 'Pago no encontrado'); borrarComprobante(p); borrar('Pagos', p); audit('pago_eliminar', { pago: Number(p.id), jugador: Number(p.jugador_id), total: Number(p.importe_total) }, c.u.usuario); return {}; });
ruta('GET', '/admin/pagos/(\\d+)/comprobante', (c) => {
  const p = leer('Pagos').filter((r) => String(r.id) === c.g[0])[0]; if (!p || !p.comprobante_id) throw err(404, 'Sin comprobante');
  let f; try { f = DriveApp.getFileById(p.comprobante_id); } catch (e) { throw err(404, 'Archivo no encontrado'); }
  return { mime: p.comprobante_mime || f.getBlob().getContentType(), data: Utilities.base64Encode(f.getBlob().getBytes()) };
});

ruta('GET', '/admin/tablero', (c) => {
  const cf = cfg(), cur = mesActual(), desde = esPeriodo(c.q.desde) ? c.q.desde : (addMes(cur, -2) > cf.inicio ? addMes(cur, -2) : cf.inicio);
  const n = Math.min(12, Math.max(1, Number(c.q.meses) || 6)), meses = Array.from({ length: n }, (_, i) => addMes(desde, i));
  const pagos = leer('Pagos'), cats = mapaPor(leer('Categorias'), 'id'), subs = mapaPor(leer('Subcategorias'), 'id'), mapa = {};
  pagos.forEach((p) => periodosDe(p).forEach((x) => { if (meses.indexOf(x.periodo) < 0) return; const k = p.jugador_id + '|' + x.periodo, a = mapa[k]; if (p.estado === 'Aprobado' || !a || (p.estado === 'Pendiente' && a !== 'Aprobado')) mapa[k] = p.estado; }));
  const est = (id, m) => { const e = mapa[id + '|' + m]; return e === 'Aprobado' ? 'Pagado' : e === 'Pendiente' ? 'En revisión' : e === 'Rechazado' ? 'Rechazado' : (m >= cf.inicio && m <= cur ? 'Debe' : '-'); };
  const filas = leer('Jugadores').filter((j) => j.estado === 'Activo').sort(porNombre).map((j) => { const e = {}; meses.forEach((m) => { e[m] = est(j.id, m); }); return { id: Number(j.id), codigo: j.codigo, apellido_nombre: j.apellido_nombre, categoria: cats[j.categoria_id] ? cats[j.categoria_id].nombre : null, subcategorias: subIds(j).filter((s) => subs[s]).map((s) => subs[s].nombre), estados: e }; });
  const cm = cur > cf.inicio ? cur : cf.inicio;
  return { meses: meses, mes_actual: cm, filas: filas, resumen: { activos: filas.length, confirmados: filas.filter((f) => f.id && est(f.id, cm) === 'Pagado').length, por_confirmar: pagos.filter((p) => p.estado === 'Pendiente').length,
    con_deuda: filas.filter((f) => ['Debe', 'Rechazado'].indexOf(est(f.id, cm)) >= 0).length, total_confirmado: pagos.filter((p) => p.estado === 'Aprobado').reduce((a, p) => a + Number(p.importe_total), 0) } };
});
ruta('GET', '/admin/recordatorios', (c) => { const mes = esPeriodo(c.q.mes) ? c.q.mes : mesActual(); return { mes: mes, jugadores: deudores(mes) }; });
ruta('POST', '/admin/recordatorios/enviar', (c) => { const mes = esPeriodo(c.b.mes) ? c.b.mes : mesActual(), o = enviarRecordatorios(mes); audit('recordatorios_enviar', Object.assign({ mes: mes }, o), c.u.usuario); return o; });

ruta('POST', '/admin/importar', (c) => {
  const filas = Array.isArray(c.b.filas) ? c.b.filas.slice(0, 1000) : []; if (!filas.length) throw bad('No hay filas para importar');
  const cf = cfg(), cats = leer('Categorias'), subs = leer('Subcategorias'), out = { nuevos: 0, existentes: 0, pagos: 0, periodos: 0, errores: [] };
  const norm = (s) => String(s == null ? '' : s).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, '');
  filas.forEach((f, i) => {
    try {
      const nombre = vNombre(f.apellido_nombre), dni = vDni(f.dni), wa = vWa(f.whatsapp, false), email = vMail(f.email);
      const cat = f.categoria ? cats.filter((x) => norm(x.nombre) === norm(f.categoria))[0] : null; if (f.categoria && !cat) throw bad('Categoría no reconocida: ' + f.categoria);
      const sids = (Array.isArray(f.subcategorias) ? f.subcategorias : []).map((nm) => { const s = subs.filter((x) => norm(x.nombre) === norm(nm))[0]; if (!s) throw bad('Subcategoría no reconocida: ' + nm); return Number(s.id); });
      let j = leer('Jugadores').filter((x) => x.dni === dni)[0];
      if (j) out.existentes++;
      else {
        if (!cat && !sids.length) throw bad('Falta la categoría o una subcategoría'); if (f.fecha_alta && !esFecha(f.fecha_alta)) throw bad('Fecha de alta inválida');
        const id = nuevoId('Jugadores'); j = insertar('Jugadores', { id: id, codigo: String(id).padStart(4, '0'), apellido_nombre: nombre, dni: dni, whatsapp: wa, email: email, categoria_id: cat ? cat.id : '', subcategoria_ids: Array.from(new Set(sids)).join(','), estado: f.estado === 'Baja' ? 'Baja' : 'Activo', fecha_alta: f.fecha_alta || hoy(), consentimiento: 'false', creado_at: ahora() }); out.nuevos++;
      }
      const meses = Array.from(new Set((Array.isArray(f.meses) ? f.meses : []).map(String)));
      if (meses.length) {
        const imp = f.importe ? Number(f.importe) : (cat ? Number(cat.aporte_sugerido) : 1500);
        const per = validarPeriodos(meses.map((m) => ({ periodo: m, importe: imp })), { inicio: '2000-01', max_periodo: cf.max_periodo });
        const p = crearPago({ jugadorId: j.id, fecha: f.fecha_pago && esFecha(f.fecha_pago) ? f.fecha_pago : hoy(), forma: f.medio === 'Efectivo' ? 'Efectivo' : 'Transferencia', estado: 'Aprobado', origen: 'importacion', periodos: per, revisadoPor: c.u.usuario, omitirDuplicados: true });
        if (p) { out.pagos++; out.periodos += p.periodos; }
      }
    } catch (e) { out.errores.push({ fila: f.fila || i + 2, error: e && e.status ? e.msg : 'Error al importar la fila' }); }
  });
  audit('importar', { nuevos: out.nuevos, existentes: out.existentes, pagos: out.pagos, errores: out.errores.length }, c.u.usuario); return out;
});

const ACT = {
  torneos: { hoja: 'Torneos', campos: { evento: 't', categoria: 't?', fecha: 'd?', participantes: 'i?' } },
  viajes: { hoja: 'Viajes', campos: { jugador_id: 'i', viaje: 't', pago_adicional: 'b' } },
  indumentaria: { hoja: 'Indumentaria', campos: { jugador_id: 'i', remera: 't?', short: 't?', talle: 't?' } }
};
function tipar(def, v, k) {
  const opc = def.slice(-1) === '?', t = def[0];
  if (v === undefined || v === null || v === '') { if (opc) return ''; throw bad('Falta ' + k); }
  if (t === 't') return limpio(v, 120); if (t === 'i') { const n = Number(v); if (!Number.isInteger(n)) throw bad(k + ' inválido'); return n; }
  if (t === 'd') { if (!esFecha(v)) throw bad(k + ' inválida'); return v; } return esTrue(v) || v === 1 ? 'true' : 'false';
}
Object.keys(ACT).forEach((nombre) => {
  const def = ACT[nombre], cols = Object.keys(def.campos), vals = (b) => { const o = {}; cols.forEach((k) => { o[k] = tipar(def.campos[k], b[k], k); }); return o; };
  ruta('GET', '/admin/' + nombre, () => {
    const js = mapaPor(leer('Jugadores'), 'id'); let items = leer(def.hoja).map((x) => { const o = { id: Number(x.id) }; cols.forEach((k) => { o[k] = (k === 'jugador_id' || k === 'participantes') ? (x[k] === '' ? null : Number(x[k])) : (k === 'pago_adicional' ? esTrue(x[k]) : (x[k] === '' ? null : x[k])); }); if (k0(nombre)) o.apellido_nombre = js[x.jugador_id] ? js[x.jugador_id].apellido_nombre : null; return o; });
    items = nombre === 'torneos' ? items.sort((a, b) => String(b.fecha || '').localeCompare(String(a.fecha || '')) || b.id - a.id) : items.sort((a, b) => b.id - a.id); return { items: items };
  });
  ruta('POST', '/admin/' + nombre, (c) => { const o = vals(c.b); o.id = nuevoId(def.hoja); insertar(def.hoja, o); return { status: 201, id: o.id }; });
  ruta('PUT', '/admin/' + nombre + '/(\\d+)', (c) => { const x = leer(def.hoja).filter((r) => String(r.id) === c.g[0])[0]; if (!x) throw err(404, 'No encontrado'); Object.assign(x, vals(c.b)); guardar(def.hoja, x); return {}; });
  ruta('DELETE', '/admin/' + nombre + '/(\\d+)', (c) => { const x = leer(def.hoja).filter((r) => String(r.id) === c.g[0])[0]; if (x) borrar(def.hoja, x); return {}; });
});
const k0 = (n) => n === 'viajes' || n === 'indumentaria';

ruta('GET', '/admin/config', () => { const c = cfg(); return { config: { titular: c.titular, alias: c.alias, cbu: c.cbu, inicio: c.inicio, max_periodo: c.max_periodo }, periodos: periodosDisponibles(c.inicio), hoy: hoy(), url_publica: c.url_publica }; });
ruta('PUT', '/admin/config', (c) => {
  const b = c.b, o = {};
  if (b.titular !== undefined) o.titular = limpio(b.titular, 80);
  if (b.alias !== undefined) { const a = String(b.alias).trim(); if (a && !/^[A-Za-z0-9.\-]{6,20}$/.test(a)) throw bad('Alias inválido (6 a 20 letras, números, punto o guion)'); o.alias = a; }
  if (b.cbu !== undefined) { const x = String(b.cbu).replace(/\s/g, ''); if (x && !/^\d{22}$/.test(x)) throw bad('El CBU debe tener 22 números'); o.cbu = x; }
  if (b.inicio !== undefined) { if (!esPeriodo(b.inicio)) throw bad('Período de inicio inválido (AAAA-MM)'); o.inicio = b.inicio; }
  if (b.max_periodo !== undefined) { const m = Number(b.max_periodo); if (!Number.isInteger(m) || m < 1 || m > 100000) throw bad('Importe máximo inválido'); o.max_periodo = String(m); }
  Object.keys(o).forEach((k) => setCfg(k, o[k])); audit('config_editar', o, c.u.usuario); const x = cfg(); return { config: { titular: x.titular, alias: x.alias, cbu: x.cbu, inicio: x.inicio, max_periodo: x.max_periodo } };
});
ruta('GET', '/admin/usuarios', () => ({ usuarios: leer('Admins').map((a) => ({ id: Number(a.id), usuario: a.usuario, nombre: a.nombre, activo: esTrue(a.activo), creado_at: a.creado_at })) }));
ruta('POST', '/admin/usuarios', (c) => {
  const u = String(c.b.usuario == null ? '' : c.b.usuario).trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(u)) throw bad('Usuario inválido (3 a 30 letras, números, punto, guion)');
  if (leer('Admins').some((a) => a.usuario === u)) throw err(409, 'Ese usuario ya existe');
  const a = crearAdmin(u, c.b.nombre, c.b.password); audit('usuario_crear', { usuario: u }, c.u.usuario); return { status: 201, id: Number(a.id) };
});
ruta('PUT', '/admin/usuarios/(\\d+)', (c) => {
  if (Number(c.g[0]) === Number(c.u.id)) throw bad('No podés desactivar tu propio usuario');
  const a = leer('Admins').filter((r) => String(r.id) === c.g[0])[0]; if (!a) throw err(404, 'No encontrado');
  a.activo = c.b.activo === true ? 'true' : 'false'; guardar('Admins', a); audit('usuario_estado', { id: Number(a.id), activo: c.b.activo === true }, c.u.usuario); return {};
});
ruta('POST', '/admin/me/password', (c) => {
  if (!iguales(hashear(String(c.b.actual == null ? '' : c.b.actual), c.u.salt), c.u.hash)) throw bad('La contraseña actual no es correcta');
  pwValida(c.b.nueva); const salt = Utilities.getUuid(); c.u.salt = salt; c.u.hash = hashear(String(c.b.nueva), salt); guardar('Admins', c.u); audit('password_cambiar', null, c.u.usuario); return {};
});
function ultimas(n, max) { const s = hoja(n), last = s.getLastRow(), ini = Math.max(2, last - max + 1); if (last < 2) return []; return s.getRange(ini, 1, last - ini + 1, COLS[n].length).getValues().map((r) => { const o = {}; COLS[n].forEach((k, j) => { o[k] = r[j]; }); return o; }); }
ruta('GET', '/admin/auditoria', (c) => ({ items: ultimas('Auditoria', Math.min(500, Number(c.q.limit) || 100)).reverse().map((x) => { let d = null; try { d = JSON.parse(x.detalle); } catch (e) { /* texto libre */ } return { id: Number(x.id), admin: x.admin || null, accion: x.accion, detalle: d, ip: null, at: x.at }; }) }));

/* ---------- punto de entrada (la web llama siempre por POST) ---------- */
function despachar(req) {
  const metodo = String(req.method || 'GET').toUpperCase(), partes = String(req.path || '').replace(/^\/api/, '').split('?'), path = partes[0], q = {};
  (partes[1] || '').split('&').filter(Boolean).forEach((p) => { const i = p.indexOf('='); q[decodeURIComponent(i < 0 ? p : p.slice(0, i))] = i < 0 ? '' : decodeURIComponent(p.slice(i + 1).replace(/\+/g, ' ')); });
  for (let i = 0; i < R.length; i++) {
    if (R[i][0] !== metodo) continue; const g = R[i][1].exec(path); if (!g) continue;
    const ctx = { g: g.slice(1), q: q, b: (req.body && typeof req.body === 'object') ? req.body : {} };
    const lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) throw err(503, 'El sistema está ocupado. Probá de nuevo en unos segundos.');
    try { if (path.indexOf('/admin/') === 0 && path !== '/admin/login') ctx.u = auth(req.token); return Object.assign({ status: 200 }, R[i][2](ctx)); } finally { lock.releaseLock(); }
  }
  throw err(404, 'No encontrado');
}
function doPost(e) {
  let out;
  try { out = despachar(JSON.parse(e.postData.contents)); out.ok = true; }
  catch (x) { if (x && x.status) out = { status: x.status, ok: false, error: x.msg }; else { console.error(x && x.stack ? x.stack : x); out = { status: 500, ok: false, error: 'Error interno' }; } }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput(JSON.stringify({ ok: true, servicio: 'Salesianos Formosa Basquet' })).setMimeType(ContentService.MimeType.JSON); }

/* ---------- instalación y menú del Google Sheet ---------- */
/* Muestra un aviso; si se ejecuta desde el editor sin la hoja abierta, no falla */
function avisar(msg) { try { SpreadsheetApp.getUi().alert(msg); } catch (e) { try { SpreadsheetApp.getActive().toast(msg, 'Salesianos', 20); } catch (e2) { console.log(msg); } } }

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Salesianos').addItem('1) Configurar sistema (primera vez)', 'configurarSistema').addItem('2) Crear o cambiar administrador', 'menuAdmin').addItem('Enviar recordatorios del mes', 'menuRecordatorios').addToUi();
}
function configurarSistema() {
  const ss = SpreadsheetApp.getActive(), props = PropertiesService.getScriptProperties();
  if (!ss) throw new Error('Este script no está dentro de un Google Sheet. Abrí tu hoja y entrá por Extensiones > Apps Script.');
  Object.keys(COLS).forEach((n) => {
    let s = ss.getSheetByName(n); if (!s) s = ss.insertSheet(n);
    s.getRange(1, 1, s.getMaxRows(), COLS[n].length).setNumberFormat('@');
    s.getRange(1, 1, 1, COLS[n].length).setValues([COLS[n]]).setFontWeight('bold'); s.setFrozenRows(1);
  });
  const hojaInicial = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1'); if (hojaInicial && ss.getSheets().length > 1) ss.deleteSheet(hojaInicial);
  if (!props.getProperty('SECRET')) props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!props.getProperty('CARPETA')) props.setProperty('CARPETA', DriveApp.createFolder('Salesianos - Comprobantes (privado)').getId());
  if (!leer('Categorias').length) [['Salesianos', 1], ['Salesianos +30', 2], ['Salesianos B', 3]].forEach((c) => insertar('Categorias', { id: c[1], nombre: c[0], aporte_sugerido: 1500, orden: c[1], activa: 'true' }));
  if (!leer('Subcategorias').length) ['Superliga', 'Maxi', 'Comisión Directiva', 'Liga Formoseña', 'Otros'].forEach((n, i) => insertar('Subcategorias', { id: i + 1, nombre: n, orden: i + 1, activa: 'true' }));
  if (!leer('Config').length) [['titular', ''], ['alias', ''], ['cbu', ''], ['inicio', '2026-10'], ['max_periodo', '5000'], ['url_publica', 'https://salesianosbasquetformosa.com']].forEach((c) => insertar('Config', { clave: c[0], valor: c[1] }));
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'recordatorioMensual').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('recordatorioMensual').timeBased().onMonthDay(1).atHour(9).create();
  avisar('Listo. Hojas creadas, carpeta privada de comprobantes y recordatorio mensual configurados.\n\nSiguiente paso: crear el administrador (menú Salesianos > 2, o la función crearAdministradorManual).');
}
function menuAdmin() {
  const ui = SpreadsheetApp.getUi(), u = ui.prompt('Usuario administrador (ej: tesorero)'); if (u.getSelectedButton() !== ui.Button.OK) return;
  const n = ui.prompt('Nombre y apellido'); if (n.getSelectedButton() !== ui.Button.OK) return;
  const p = ui.prompt('Contraseña (mínimo 10 caracteres). Escribila en privado.'); if (p.getSelectedButton() !== ui.Button.OK) return;
  try { const a = crearAdmin(u.getResponseText(), n.getResponseText(), p.getResponseText()); ui.alert('Listo: usuario ' + a.usuario + '. Ya podés ingresar al panel de administración.'); } catch (e) { ui.alert(e && e.msg ? e.msg : 'No se pudo crear el administrador'); }
}
function menuRecordatorios() { const r = enviarRecordatorios(mesActual()); avisar('Sin aporte este mes: ' + r.due + '. Emails enviados: ' + r.enviados + '.'); }
/* Alternativa SIN menú: completá los 3 datos, ejecutá esta función UNA vez y después BORRÁ la contraseña de acá. */
function crearAdministradorManual() {
  const USUARIO = 'tesorero', NOMBRE = 'Tesorería Salesianos', CLAVE = 'CAMBIAR-POR-UNA-CLAVE-LARGA';
  if (CLAVE.indexOf('CAMBIAR') === 0) throw new Error('Primero editá CLAVE (mínimo 10 caracteres) y volvé a ejecutar.');
  try { const a = crearAdmin(USUARIO, NOMBRE, CLAVE); avisar('Listo: usuario ' + a.usuario + '. Ahora BORRÁ la contraseña de este código y guardá.'); }
  catch (e) { throw new Error(e && e.msg ? e.msg : String(e)); }
}
function recordatorioMensual() { enviarRecordatorios(mesActual()); }

/* ==========================================================================
   TIENDA (agregado): productos, precios, talles y disponibilidad
   Hoja nueva "Tienda" (se crea desde Administración > Tienda). No toca nada de lo anterior.
   ========================================================================== */
const TALLES = ['6', '8', '10', '12', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL'];
COLS.Tienda = ['id', 'nombre', 'categoria', 'precio', 'descripcion', 'talles', 'agotados', 'guia', 'imagenes', 'destacado', 'numero', 'disponible', 'visible', 'orden'];
const lista = (v) => String(v == null ? '' : v).split(',').map((s) => s.trim()).filter(Boolean);
const tiendaObj = (x) => ({ id: Number(x.id), nombre: x.nombre, categoria: x.categoria, precio: Number(x.precio), descripcion: x.descripcion, talles: lista(x.talles), agotados: lista(x.agotados), guia: x.guia || '', imagenes: String(x.imagenes || '').split('|').map((s) => s.trim()).filter(Boolean), destacado: x.destacado || '', numero: esTrue(x.numero), disponible: esTrue(x.disponible), visible: esTrue(x.visible), orden: Number(x.orden) || 0 });
/* La tienda está "iniciada" cuando existe la hoja Tienda Y se marcó en Config (así, volver a ejecutar configurarSistema no la vacía ni la rompe) */
const tiendaIniciada = () => !!SpreadsheetApp.getActive().getSheetByName('Tienda') && leer('Config').some((r) => r.clave === 'tienda_iniciada' && r.valor === '1');
const tiendaOrden = (a, b) => (a.orden - b.orden) || (a.id - b.id);
function camposTienda(b) {
  const nombre = limpio(b.nombre, 80); if (nombre.length < 2) throw bad('El nombre debe tener entre 2 y 80 letras');
  const categoria = limpio(b.categoria, 30); if (categoria.length < 2) throw bad('Escribí la categoría (por ejemplo: Camisetas)');
  const precio = Number(b.precio); if (!Number.isInteger(precio) || precio < 1 || precio > 1000000) throw bad('El precio debe ser un número entero entre $1 y $1.000.000');
  const pedidos = (Array.isArray(b.talles) ? b.talles : []).map(String), talles = TALLES.filter((t) => pedidos.indexOf(t) >= 0);
  if (!talles.length) throw bad('Elegí al menos un talle');
  const ago = (Array.isArray(b.agotados) ? b.agotados : []).map(String), agotados = talles.filter((t) => ago.indexOf(t) >= 0);
  const guia = String(b.guia || ''); if (['', 'cam', 'cam4', 'short'].indexOf(guia) < 0) throw bad('Guía de talles inválida');
  const imgs = (Array.isArray(b.imagenes) ? b.imagenes : []).map((s) => String(s).trim()).filter(Boolean);
  if (imgs.length > 6) throw bad('Hasta 6 imágenes por producto');
  imgs.forEach((u) => { if (u.indexOf('..') >= 0 || !/^(@[A-Za-z0-9_-]{1,30}|assets\/[A-Za-z0-9._\/-]{1,120}|https:\/\/[^\s|]{4,300})$/.test(u)) throw bad('Imagen inválida: ' + u.slice(0, 40)); });
  const orden = Number(b.orden);
  return { nombre: nombre, categoria: categoria, precio: precio, descripcion: limpio(b.descripcion, 500), talles: talles.join(','), agotados: agotados.join(','), guia: guia, imagenes: imgs.join('|'), destacado: limpio(b.destacado, 30), numero: b.numero === false ? 'false' : 'true', disponible: b.disponible === false ? 'false' : 'true', visible: b.visible === false ? 'false' : 'true', orden: Number.isInteger(orden) && orden >= 0 && orden <= 999 ? orden : 99 };
}
function hojaTienda() { if (!tiendaIniciada()) throw bad('Primero cargá los productos actuales desde Administración > Tienda'); }
ruta('GET', '/public/tienda', () => (tiendaIniciada() ? { iniciada: true, productos: leer('Tienda').map(tiendaObj).filter((p) => p.visible).sort(tiendaOrden) } : { iniciada: false, productos: [] }));
ruta('GET', '/admin/tienda', () => (tiendaIniciada() ? { iniciada: true, productos: leer('Tienda').map(tiendaObj).sort(tiendaOrden) } : { iniciada: false, productos: [] }));
ruta('POST', '/admin/tienda/iniciar', (c) => {
  const ss = SpreadsheetApp.getActive(); let s = ss.getSheetByName('Tienda');
  if (!s) { s = ss.insertSheet('Tienda'); s.getRange(1, 1, s.getMaxRows(), COLS.Tienda.length).setNumberFormat('@'); s.getRange(1, 1, 1, COLS.Tienda.length).setValues([COLS.Tienda]).setFontWeight('bold'); s.setFrozenRows(1); }
  if (s.getLastRow() > 1) { setCfg('tienda_iniciada', '1'); return { cargados: 0 }; }
  const base = '6,8,10,12,S,M,L,XL,2XL,3XL';
  [['Camiseta Salesianos Blanca', 'Camisetas', 33000, 'Camiseta oficial de juego en blanco, con el escudo de Salesianos. Podés pedirla con tu nombre y número de camiseta.', base, 'cam', '@blanca', '★ MÁS ELEGIDA', 'true', 1],
    ['Short Salesianos', 'Shorts', 29000, 'Short oficial de juego en negro, con detalles en rosa y azul y el escudo de Salesianos. Podés pedirlo con número.', base, 'short', '@short', '', 'true', 2],
    ['Camiseta Salesianos Premach', 'Camisetas', 20000, 'Camiseta Premach en negro, con el escudo de Salesianos y la frase “Más que un equipo, una comunidad” en la espalda. Podés pedirla con tu nombre.', base + ',4XL', 'cam4', '@premach', '', 'false', 3]
  ].forEach((p, i) => insertar('Tienda', { id: i + 1, nombre: p[0], categoria: p[1], precio: p[2], descripcion: p[3], talles: p[4], agotados: '', guia: p[5], imagenes: p[6], destacado: p[7], numero: p[8], disponible: 'true', visible: 'true', orden: p[9] }));
  setCfg('tienda_iniciada', '1'); audit('tienda_iniciar', null, c.u.usuario); return { cargados: 3 };
});
ruta('POST', '/admin/tienda', (c) => { hojaTienda(); const o = camposTienda(c.b); o.id = nuevoId('Tienda'); insertar('Tienda', o); audit('tienda_crear', { id: o.id, nombre: o.nombre }, c.u.usuario); return { status: 201, id: o.id }; });
ruta('PUT', '/admin/tienda/(\\d+)', (c) => {
  hojaTienda(); const x = leer('Tienda').filter((r) => String(r.id) === c.g[0])[0]; if (!x) throw err(404, 'Producto no encontrado');
  const antes = tiendaObj(x), o = camposTienda(c.b); Object.assign(x, o); guardar('Tienda', x);
  audit('tienda_editar', { id: antes.id, nombre: o.nombre, precio_antes: antes.precio, precio: o.precio, disponible: o.disponible === 'true', visible: o.visible === 'true' }, c.u.usuario); return {};
});
ruta('DELETE', '/admin/tienda/(\\d+)', (c) => { hojaTienda(); const x = leer('Tienda').filter((r) => String(r.id) === c.g[0])[0]; if (!x) throw err(404, 'Producto no encontrado'); borrar('Tienda', x); audit('tienda_eliminar', { id: Number(x.id), nombre: x.nombre }, c.u.usuario); return {}; });
