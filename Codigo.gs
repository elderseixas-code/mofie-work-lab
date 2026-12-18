/**
 * Depósito · Pedidos Mercado Livre — Proyecto Color
 * Panel con login, usuarios, permisos y control para preparar los pedidos de Mercado Livre Brasil.
 *
 * Instalación (una sola vez):
 *   1. Ejecutá la función `instalar` desde el editor y aceptá los permisos.
 *      En el "Registro de ejecución" aparece el CÓDIGO DE INSTALACIÓN.
 *   2. Implementar → Nueva implementación → Aplicación web
 *      Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 *   3. Abrí el link /exec, creá tu usuario administrador con el código,
 *      y en "Conexión" cargá el Client ID y el Secret de Mercado Livre.
 *
 * Los datos (usuarios, estados, actividad y caché de pedidos) quedan en la planilla
 * "Depósito ML · Datos" de tu Google Drive. Las claves quedan en las Propiedades del script.
 */

const TZ = 'America/Sao_Paulo';
const DIAS_ATRAS = 15;
const API_ML = 'https://api.mercadolibre.com';
const AUTH_ML = 'https://auth.mercadolivre.com.br/authorization';
const SESION_SEG = 6 * 3600;
const TIPOS_LOG = ['cross_docking', 'self_service', 'drop_off', 'xd_drop_off', 'fulfillment'];
const ATRIBUTOS = ['BRAND', 'LINE', 'MODEL', 'MATERIAL', 'FILAMENT_TYPE', 'COLOR', 'DIAMETER', 'NET_WEIGHT', 'UNITS_PER_PACK'];
const ESTADOS = ['pendiente', 'armando', 'controlado', 'despachado'];

const COLS_U = ['id', 'usuario', 'nombre', 'salt', 'hash', 'rol', 'permisos', 'activo', 'idioma', 'creado', 'ultimoAcceso', 'foto'];
const COLS_E = ['id', 'estado', 'checks', 'asignado', 'historial', 'armadoPor', 'armadoEn', 'conferidoPor', 'conferidoEn', 'despachadoPor', 'despachadoEn', 'limite', 'logistica', 'unidades', 'actualizado'];
const COLS_A = ['fecha', 'usuarioId', 'usuario', 'accion', 'pedido', 'detalle'];

const PERMISOS_BASE = {
  tabs: { pedidos: true, hoy: true, manana: true, picking: true, mensajes: false, whatsapp: false },
  logistica: [], // vacío = todos los tipos de envío
  acciones: { tomar: true, armar: true, conferir: true, despachar: false, reiniciar: false, etiqueta: true, imprimir: true, verValores: false, verComprador: true, responder: false, exportar: false },
  soloAsignados: false
};
const PERMISOS_ADMIN = {
  tabs: { pedidos: true, hoy: true, manana: true, picking: true, mensajes: true, whatsapp: true },
  logistica: [],
  acciones: { tomar: true, armar: true, conferir: true, despachar: true, reiniciar: true, etiqueta: true, imprimir: true, verValores: true, verComprador: true, responder: true, exportar: true },
  soloAsignados: false
};

const props = () => PropertiesService.getScriptProperties();
const cache = () => CacheService.getScriptCache();

// =====================================================================
// Instalación y web app
// =====================================================================

function instalar() {
  const ss = planilla_();
  hoja_('Usuarios', COLS_U); hoja_('Estados', COLS_E); hoja_('Actividad', COLS_A); hoja_('Cache');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sincronizarAuto').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizarAuto').timeBased().everyMinutes(10).create();
  if (!usuarios_().length) {
    let cod = props().getProperty('SETUP_CODE');
    if (!cod) { cod = aleatorio_(8).toUpperCase(); props().setProperty('SETUP_CODE', cod); }
    Logger.log('CÓDIGO DE INSTALACIÓN: ' + cod);
  }
  Logger.log('Planilla de datos: ' + ss.getUrl());
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.code) return callbackML_(p.code, p.state);
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Depósito · Pedidos Mercado Livre')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// =====================================================================
// Planilla de datos
// =====================================================================

function planilla_() {
  const id = props().getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('Depósito ML · Datos');
  ss.setSpreadsheetTimeZone(TZ);
  props().setProperty('SHEET_ID', ss.getId());
  return ss;
}
function hoja_(nombre, cols) {
  const ss = planilla_();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, sh.getMaxRows(), Math.max(1, cols ? cols.length : 1)).setNumberFormat('@');
    if (cols) { sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold'); sh.setFrozenRows(1); }
    const s1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Página1');
    if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  }
  return sh;
}
const JSON_COLS = { permisos: 1, checks: 1, historial: 1 };
function leerTabla_(nombre, cols, ultimas) {
  const sh = hoja_(nombre, cols);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const ini = ultimas && n > ultimas ? n - ultimas + 2 : 2;
  return sh.getRange(ini, 1, sh.getLastRow() - ini + 1, cols.length).getValues().map((r, i) => {
    const o = { _row: i + ini };
    cols.forEach((c, j) => {
      let v = r[j];
      if (JSON_COLS[c]) { try { v = v ? JSON.parse(v) : null; } catch (e) { v = null; } }
      if (v instanceof Date) v = v.toISOString();
      o[c] = v;
    });
    return o;
  });
}
// Todo se guarda como texto (formato @) para que la planilla no convierta IDs en números ni fechas.
function texto_(v) { const s = v == null ? '' : String(v); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function filaDe_(o, cols) { return cols.map(c => texto_(JSON_COLS[c] ? JSON.stringify(o[c] == null ? null : o[c]) : o[c])); }
function agregarFilas_(sh, filas) {
  if (!filas.length) return 0;
  const ini = sh.getLastRow() + 1, fin = ini + filas.length - 1;
  if (fin > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), fin - sh.getMaxRows() + 100);
  sh.getRange(ini, 1, filas.length, filas[0].length).setNumberFormat('@').setValues(filas);
  return ini;
}
function guardarFila_(nombre, cols, o) {
  const sh = hoja_(nombre, cols);
  const fila = filaDe_(o, cols);
  if (o._row) sh.getRange(o._row, 1, 1, cols.length).setNumberFormat('@').setValues([fila]);
  else o._row = agregarFilas_(sh, [fila]);
}

// Caché de datos de ML: JSON grande partido en celdas de la hoja "Cache".
const VACIO = { cuenta: null, ordenes: {}, envios: {}, sla: {}, items: {}, agenda: {}, ultimaSync: null, errorSync: null };
function leerDatos_() {
  const sh = hoja_('Cache');
  const n = sh.getLastRow();
  if (!n) return JSON.parse(JSON.stringify(VACIO));
  try { return Object.assign(JSON.parse(JSON.stringify(VACIO)), JSON.parse(sh.getRange(1, 1, n, 1).getValues().map(r => String(r[0]).slice(1)).join(''))); }
  catch (e) { return JSON.parse(JSON.stringify(VACIO)); }
}
function guardarDatos_(d) {
  const sh = hoja_('Cache');
  const s = JSON.stringify(d), partes = [];
  for (let i = 0; i < s.length; i += 40000) partes.push(['|' + s.slice(i, i + 40000)]);
  sh.clearContents();
  if (partes.length) sh.getRange(1, 1, partes.length, 1).setNumberFormat('@').setValues(partes);
}

// =====================================================================
// Usuarios, sesiones y auditoría
// =====================================================================

function usuarios_() {
  const c = cache().get('usuarios');
  if (c) return JSON.parse(c);
  const u = leerTabla_('Usuarios', COLS_U);
  try { cache().put('usuarios', JSON.stringify(u), 60); } catch (e) {}
  return u;
}
function limpiarCacheUsuarios_() { cache().remove('usuarios'); }
// Contraseñas: SHA-256 con sal y muchas rondas. La cantidad de rondas va dentro de la sal ("k5000:…"),
// así las contraseñas viejas (300 rondas, sin prefijo) siguen funcionando y se mejoran al entrar.
const RONDAS = 5000;
function nuevaSal_() { return 'k' + RONDAS + ':' + aleatorio_(16); }
function hash_(salt, clave) {
  const m = /^k(\d+):/.exec(salt);
  const rondas = m ? Number(m[1]) : 300;
  let h = salt + '|' + clave;
  for (let i = 0; i < rondas; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt));
  return h;
}
function igualSeguro_(a, b) {
  a = String(a); b = String(b);
  let d = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}
function aleatorio_(n) { let s = ''; while (s.length < n) s += Utilities.getUuid().replace(/-/g, ''); return s.slice(0, n); }
function permisosDe_(u) {
  if (u.rol === 'admin') return PERMISOS_ADMIN;
  const p = u.permisos || {};
  return {
    tabs: Object.assign({}, PERMISOS_BASE.tabs, p.tabs || {}),
    logistica: Array.isArray(p.logistica) ? p.logistica : [],
    acciones: Object.assign({}, PERMISOS_BASE.acciones, p.acciones || {}),
    soloAsignados: !!p.soloAsignados
  };
}
function publico_(u) {
  return { id: u.id, usuario: u.usuario, nombre: u.nombre, rol: u.rol, activo: u.activo === true || u.activo === 'true', idioma: u.idioma || 'pt', permisos: permisosDe_(u), creado: u.creado, ultimoAcceso: u.ultimoAcceso, foto: u.foto || '' };
}
function auth_(token, soloAdmin) {
  const s = token && cache().get('s_' + token);
  if (!s) throw new Error('NO_SESION');
  const uid = JSON.parse(s).uid;
  const u = usuarios_().find(x => x.id === uid);
  if (!u || !(u.activo === true || u.activo === 'true')) { cache().remove('s_' + token); throw new Error('NO_SESION'); }
  if (soloAdmin && u.rol !== 'admin') throw new Error('SIN_PERMISO');
  cache().put('s_' + token, s, SESION_SEG);
  return publico_(u);
}
function registrar_(u, accion, pedido, detalle) {
  try {
    agregarFilas_(hoja_('Actividad', COLS_A), [[new Date().toISOString(), u ? u.id : '', u ? u.nombre || u.usuario : '', accion, pedido || '', detalle || ''].map(texto_)]);
  } catch (e) {}
}
function conLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('OCUPADO');
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------- API pública (antes del login) ----------

function api_inicio() {
  return { setup: !usuarios_().length };
}

function api_crearAdmin(codigo, usuario, nombre, clave, idioma) {
  conLock_(() => {
    if (usuarios_().length) throw new Error('YA_CONFIGURADO');
    const cod = props().getProperty('SETUP_CODE');
    if (!cod || !igualSeguro_(String(codigo || '').trim().toUpperCase(), cod.toUpperCase())) throw new Error('CODIGO');
    validarCredenciales_(usuario, clave);
    const salt = nuevaSal_();
    const u = { id: 'u' + aleatorio_(10), usuario: String(usuario).trim().toLowerCase(), nombre: String(nombre || usuario).trim(), salt, hash: hash_(salt, clave), rol: 'admin', permisos: null, activo: 'true', idioma: idioma || 'pt', creado: new Date().toISOString(), ultimoAcceso: '' };
    guardarFila_('Usuarios', COLS_U, u);
    limpiarCacheUsuarios_();
    props().deleteProperty('SETUP_CODE');
    registrar_(u, 'usuario_creado', '', 'admin');
  });
  return api_login(usuario, clave);
}

function validarCredenciales_(usuario, clave) {
  if (!/^[a-zA-Z0-9._-]{3,30}$/.test(String(usuario || '').trim())) throw new Error('USUARIO_INVALIDO');
  if (String(clave || '').length < 6) throw new Error('CLAVE_CORTA');
}

function api_login(usuario, clave) {
  const nombre = String(usuario || '').trim().toLowerCase();
  const kf = 'f_' + nombre;
  const fallos = Number(cache().get(kf) || 0);
  if (fallos >= 5) throw new Error('BLOQUEADO');
  const u = usuarios_().find(x => x.usuario === nombre);
  const ok = u && (u.activo === true || u.activo === 'true') && igualSeguro_(hash_(u.salt, String(clave || '')), u.hash);
  if (!ok) {
    cache().put(kf, String(fallos + 1), 900);
    registrar_(u || { id: '', usuario: nombre }, 'login_fallido', '', '');
    throw new Error('LOGIN');
  }
  cache().remove(kf);
  const token = aleatorio_(40);
  cache().put('s_' + token, JSON.stringify({ uid: u.id }), SESION_SEG);
  conLock_(() => {
    u.ultimoAcceso = new Date().toISOString();
    if (!/^k\d+:/.test(u.salt) || Number(/^k(\d+):/.exec(u.salt)[1]) < RONDAS) { u.salt = nuevaSal_(); u.hash = hash_(u.salt, String(clave)); }
    guardarFila_('Usuarios', COLS_U, u); limpiarCacheUsuarios_();
  });
  registrar_(u, 'login', '', '');
  return { token, usuario: publico_(u) };
}

function api_logout(token) {
  try { const u = auth_(token); registrar_(u, 'logout', '', ''); } catch (e) {}
  cache().remove('s_' + token);
  return true;
}

function api_setIdioma(token, idioma) {
  const u = auth_(token);
  if (!['pt', 'es', 'en'].includes(idioma)) return false;
  conLock_(() => { const raw = leerTabla_('Usuarios', COLS_U).find(x => x.id === u.id); raw.idioma = idioma; guardarFila_('Usuarios', COLS_U, raw); limpiarCacheUsuarios_(); });
  return true;
}

// =====================================================================
// Mercado Livre: OAuth y llamadas
// =====================================================================

function tokensML_() { try { return JSON.parse(props().getProperty('ML_TOKENS') || 'null'); } catch (e) { return null; } }
function pedirTokenML_(params) {
  const p = props();
  const r = UrlFetchApp.fetch(API_ML + '/oauth/token', {
    method: 'post', muteHttpExceptions: true, headers: { Accept: 'application/json' },
    payload: Object.assign({ client_id: p.getProperty('ML_CLIENT_ID'), client_secret: p.getProperty('ML_CLIENT_SECRET') }, params)
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() !== 200) throw new Error('OAuth ' + r.getResponseCode() + ': ' + (j.message || j.error || ''));
  const t = { access_token: j.access_token, refresh_token: j.refresh_token, user_id: j.user_id, expires_at: Date.now() + (j.expires_in || 21600) * 1000 };
  p.setProperty('ML_TOKENS', JSON.stringify(t));
  return t;
}
function tokenVigente_(forzar) {
  let t = tokensML_();
  if (!t || !t.refresh_token) throw new Error('SIN_CONEXION');
  if (!forzar && Date.now() < t.expires_at - 5 * 60 * 1000) return t.access_token;
  // Los refresh tokens de ML son de un solo uso: un refresh a la vez.
  const lock = LockService.getScriptLock();
  const yaTenia = lock.hasLock();
  if (!yaTenia && !lock.tryLock(30000)) throw new Error('OCUPADO');
  try {
    const t2 = tokensML_();
    if (t2.access_token !== t.access_token && Date.now() < t2.expires_at - 5 * 60 * 1000) return t2.access_token;
    return pedirTokenML_({ grant_type: 'refresh_token', refresh_token: t2.refresh_token }).access_token;
  } finally { if (!yaTenia) lock.releaseLock(); }
}
function mlGet_(ruta, crudo) { return mlVarios_([ruta], crudo)[0]; }
// Varias llamadas en paralelo (UrlFetchApp.fetchAll), con refresh automático y reintento.
function mlVarios_(rutas, crudo) {
  const out = new Array(rutas.length);
  let pend = rutas.map((r, i) => i);
  for (let intento = 0; intento < 3 && pend.length; intento++) {
    const token = tokenVigente_(intento > 0 && pend.some(i => out[i] && out[i]._401));
    const res = UrlFetchApp.fetchAll(pend.map(i => ({ url: API_ML + rutas[i], muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token, Accept: 'application/json' } })));
    const sig = [];
    res.forEach((r, k) => {
      const i = pend[k], code = r.getResponseCode();
      if (code === 200) out[i] = crudo ? r : JSON.parse(r.getContentText());
      else if (code === 401 || code === 429 || code >= 500) { out[i] = { _error: code, _401: code === 401 }; sig.push(i); }
      else out[i] = { _error: code, _msg: r.getContentText().slice(0, 200) };
    });
    pend = sig;
    if (pend.length) Utilities.sleep(1000 * (intento + 1));
  }
  return out;
}

function callbackML_(code, state) {
  const ok = state && cache().get('oa_' + state);
  let titulo = '✓ Mercado Livre conectado / conectado / connected', txt = '';
  if (!ok) { titulo = 'Link vencido · Link vencido · Expired link'; txt = 'Volte ao painel e toque em "Conectar" de novo. · Volvé al panel y tocá "Conectar" otra vez. · Go back to the panel and tap "Connect" again.'; }
  else {
    try {
      cache().remove('oa_' + state);
      pedirTokenML_({ grant_type: 'authorization_code', code, redirect_uri: ScriptApp.getService().getUrl() });
      const d = leerDatos_(); d.cuenta = null; guardarDatos_(d);
      const u = usuarios_().find(x => x.id === JSON.parse(ok).uid);
      registrar_(u, 'ml_conectado', '', '');
      try { sincronizar_(); } catch (e) {}
      txt = 'Pode fechar esta aba e voltar ao painel. · Podés cerrar esta pestaña y volver al panel. · You can close this tab and go back to the panel.';
    } catch (e) { titulo = 'Erro · Error'; txt = String(e.message); }
  }
  const t = HtmlService.createHtmlOutput(
    '<div style="font:18px/1.5 system-ui,sans-serif;background:#06080c;color:#edf2fa;min-height:100vh;display:grid;place-items:center;padding:24px"><div style="max-width:520px;text-align:center"><h1 style="font-size:26px">' +
    titulo.replace(/</g, '&lt;') + '</h1><p style="color:#8d99ad">' + txt.replace(/</g, '&lt;') + '</p><p><a style="color:#ff6b7f" href="' + ScriptApp.getService().getUrl() + '" target="_top">Abrir o painel · Abrir el panel · Open the panel</a></p></div></div>');
  return t.setTitle('Mercado Livre');
}

// =====================================================================
// Sincronización con Mercado Livre
// =====================================================================

function sincronizarAuto() { try { sincronizar_(); } catch (e) { console.error(e); } }

function sincronizar_() {
  const d = leerDatos_();
  try { ecomSync_(d); } catch (e) { d.ecom = Object.assign(d.ecom || { ordenes: [] }, { error: String(e.message || e).slice(0, 200) }); }
  try {
    if (!tokensML_()) throw new Error('SIN_CONEXION');
    if (!d.cuenta) { const me = mlGet_('/users/me'); if (me._error) throw new Error('ML ' + me._error); d.cuenta = { id: me.id, nickname: me.nickname, site: me.site_id }; }
    const desde = Utilities.formatDate(new Date(Date.now() - DIAS_ATRAS * 864e5), 'UTC', "yyyy-MM-dd'T'HH:mm:ss.000-00:00");

    // 1) Órdenes pagadas de la ventana.
    const ordenes = {};
    const q = off => '/orders/search?seller=' + d.cuenta.id + '&order.status=paid&order.date_created.from=' + encodeURIComponent(desde) + '&sort=date_desc&limit=50&offset=' + off;
    const r0 = mlGet_(q(0));
    if (r0._error) throw new Error('ML ' + r0._error + ' ' + (r0._msg || ''));
    const total = Math.min(r0.paging ? r0.paging.total : 0, 3000);
    const resto = [];
    for (let off = 50; off < total; off += 50) resto.push(q(off));
    [r0].concat(resto.length ? mlVarios_(resto) : []).forEach(r => (r.results || []).forEach(o => { ordenes[o.id] = recortarOrden_(o); }));
    d.ordenes = ordenes;

    // 2) Envíos: nuevos, activos (cada 20 min) o sin datos.
    const finales = { delivered: 1, not_delivered: 1, cancelled: 1, shipped: 1 };
    const ahora = Date.now();
    const envIds = Array.from(new Set(Object.values(ordenes).map(o => o.shipping && o.shipping.id).filter(Boolean).map(String)));
    const aPedir = envIds.filter(id => { const e = d.envios[id]; return !e || (!finales[e.status] && ahora - (e._t || 0) > 20 * 60e3) || (e.status === 'shipped' && ahora - (e._t || 0) > 3 * 3600e3); });
    const envs = aPedir.length ? mlVarios_(aPedir.map(id => '/shipments/' + id)) : [];
    aPedir.forEach((id, i) => { if (!envs[i]._error) d.envios[id] = recortarEnvio_(envs[i]); });
    const vig = {}; envIds.forEach(id => vig[id] = 1);
    Object.keys(d.envios).forEach(id => { if (!vig[id]) delete d.envios[id]; });

    // 3) Prazo exacto (SLA) de los envíos activos que lo necesitan.
    const activos = Object.values(d.envios).filter(e => ['pending', 'handling', 'ready_to_ship'].includes(e.status)).map(e => String(e.id));
    const slaPedir = activos.filter(id => !d.sla[id] || ahora - (d.sla[id]._t || 0) > 60 * 60e3 || d.sla[id]._st !== d.envios[id].status);
    const slas = slaPedir.length ? mlVarios_(slaPedir.map(id => '/shipments/' + id + '/sla')) : [];
    slaPedir.forEach((id, i) => { if (!slas[i]._error) d.sla[id] = { expected_date: slas[i].expected_date || null, status: slas[i].status || '', _t: ahora, _st: d.envios[id].status }; });
    Object.keys(d.sla).forEach(id => { if (!d.envios[id]) delete d.sla[id]; });

    // 4) Publicaciones (foto, SKU de variación, atributos), caché de 24 h.
    const itemIds = Array.from(new Set(Object.values(ordenes).reduce((a, o) => a.concat((o.order_items || []).map(it => it.item.id)), []).filter(Boolean)))
      .filter(id => !d.items[id] || ahora - (d.items[id]._t || 0) > 24 * 3600e3);
    const lotes = [];
    for (let i = 0; i < itemIds.length; i += 20) lotes.push('/items?ids=' + itemIds.slice(i, i + 20).join(',') + '&attributes=id,title,secure_thumbnail,thumbnail,pictures,variations,attributes,seller_custom_field');
    (lotes.length ? mlVarios_(lotes) : []).forEach(r => { if (Array.isArray(r)) r.forEach(x => { if (x.code === 200 && x.body) d.items[x.body.id] = recortarItem_(x.body); }); });

    // 5) Horarios de corte y retiro de la cuenta (cada 1 h).
    const tipos = Array.from(new Set(Object.values(d.envios).map(e => e.logistic_type).filter(t => t && t !== 'fulfillment')));
    const tPedir = tipos.filter(t => !d.agenda[t] || ahora - (d.agenda[t]._t || 0) > 3600e3);
    const ags = tPedir.length ? mlVarios_(tPedir.map(t => '/users/' + d.cuenta.id + '/shipping/schedule/' + t)) : [];
    tPedir.forEach((t, i) => { d.agenda[t] = ags[i]._error ? { _t: ahora, _error: ags[i]._error } : Object.assign({}, ags[i], { _t: ahora }); });

    try { mlMensajesSync_(d); } catch (e) { console.error(e); }
    d.ultimaSync = new Date().toISOString();
    d.errorSync = null;
  } catch (e) {
    d.errorSync = String(e.message || e);
  }
  conLock_(() => {
    guardarDatos_(d);
    actualizarEstadosDesdeML_(d);
  });
  return { ok: !d.errorSync, error: d.errorSync, ultimaSync: d.ultimaSync };
}

function recortarOrden_(o) {
  return {
    id: o.id, date_created: o.date_created, pack_id: o.pack_id || null, total_amount: o.total_amount, currency_id: o.currency_id,
    buyer: o.buyer ? { id: o.buyer.id, nickname: o.buyer.nickname, first_name: o.buyer.first_name, last_name: o.buyer.last_name } : {},
    shipping: o.shipping && o.shipping.id ? { id: o.shipping.id } : null,
    buyer_comment: o.buyer_comment || '',
    order_items: (o.order_items || []).map(it => ({
      item: { id: it.item.id, title: it.item.title, seller_sku: it.item.seller_sku || '', seller_custom_field: it.item.seller_custom_field || '', variation_id: it.item.variation_id || null, variation_attributes: (it.item.variation_attributes || []).map(a => ({ name: a.name, value_name: a.value_name })) },
      quantity: it.quantity, unit_price: it.unit_price
    }))
  };
}
function recortarEnvio_(s) {
  const ra = s.receiver_address || (s.destination && s.destination.shipping_address) || {};
  const so = s.shipping_option || {};
  const lt = s.lead_time || {};
  return {
    id: s.id, status: s.status, substatus: s.substatus, logistic_type: s.logistic_type || (s.logistic && s.logistic.type) || '',
    tracking_number: s.tracking_number || '',
    metodo: so.name || (lt.shipping_method && lt.shipping_method.name) || '',
    handling: (so.estimated_handling_limit && so.estimated_handling_limit.date) || (lt.estimated_handling_limit && lt.estimated_handling_limit.date) || null,
    entrega: (so.estimated_delivery_time && so.estimated_delivery_time.date) || (lt.estimated_delivery_time && lt.estimated_delivery_time.date) || null,
    shipped: (s.status_history && s.status_history.date_shipped) || null,
    dest: {
      nombre: ra.receiver_name || (s.destination && s.destination.receiver_name) || '', tel: ra.receiver_phone || (s.destination && s.destination.receiver_phone) || '',
      calle: ra.street_name || ra.address_line || '', numero: ra.street_number || '', comp: ra.comment || '',
      barrio: (ra.neighborhood && ra.neighborhood.name) || '', ciudad: (ra.city && ra.city.name) || '', uf: (ra.state && ra.state.name) || '', cep: ra.zip_code || ''
    },
    _t: Date.now()
  };
}
function recortarItem_(b) {
  return {
    id: b.id, title: b.title, thumb: b.secure_thumbnail || b.thumbnail || '', sku: b.seller_custom_field || attrSku_(b.attributes),
    pics: (b.pictures || []).slice(0, 30).map(p => ({ id: p.id, url: p.secure_url })),
    vars: (b.variations || []).map(v => ({ id: v.id, sku: v.seller_custom_field || attrSku_(v.attributes), pic: (v.picture_ids || [])[0] || null })),
    attrs: (b.attributes || []).filter(a => ATRIBUTOS.indexOf(a.id) >= 0 && a.value_name).map(a => ({ id: a.id, n: a.name, v: a.value_name })),
    _t: Date.now()
  };
}
function attrSku_(arr) { const a = (arr || []).find(x => x.id === 'SELLER_SKU'); return a ? a.value_name : ''; }

// Paquete = un envío. Las compras de carrito (pack_id) se agrupan.
function armarPaquetes_(d) {
  return unirEcom_(d, armarPaquetesML_(d));
}
function armarPaquetesML_(d) {
  const grupos = {};
  Object.values(d.ordenes).forEach(o => {
    if (!o.shipping || !o.shipping.id) return;
    const k = String(o.pack_id || o.id);
    (grupos[k] = grupos[k] || []).push(o);
  });
  const out = [];
  Object.keys(grupos).forEach(id => {
    const ords = grupos[id].sort((a, b) => String(a.date_created).localeCompare(String(b.date_created)));
    const sId = String(ords[0].shipping.id);
    const s = d.envios[sId] || { dest: {} };
    if (s.logistic_type === 'fulfillment') return; // Full: lo despacha Mercado Livre
    const sla = d.sla[sId];
    const lineas = [];
    ords.forEach(o => (o.order_items || []).forEach((it, i) => lineas.push(lineaDe_(d, o, it, i))));
    const b = ords[0].buyer || {};
    out.push({
      id, packId: ords[0].pack_id ? String(ords[0].pack_id) : null, ventas: ords.map(o => String(o.id)), fecha: ords[0].date_created,
      comprador: { nick: b.nickname || '', nombre: [b.first_name, b.last_name].filter(Boolean).join(' ') },
      envio: {
        id: s.id || sId, estado: s.status || '', subestado: s.substatus || '', logistica: s.logistic_type || '', metodo: s.metodo || '', seguimiento: s.tracking_number || '',
        limiteDespacho: (sla && sla.expected_date) || s.handling || null, entregaEstimada: s.entrega || null, despachadoML: s.shipped || null,
        destinatario: s.dest.nombre || '', telefono: s.dest.tel || '', direccion: s.dest.calle || '', numero: s.dest.numero || '', complemento: s.dest.comp || '',
        barrio: s.dest.barrio || '', ciudad: s.dest.ciudad || '', uf: s.dest.uf || '', cep: s.dest.cep || ''
      },
      lineas, unidades: lineas.reduce((a, l) => a + l.cantidad, 0), total: ords.reduce((a, o) => a + (o.total_amount || 0), 0),
      moneda: ords[0].currency_id || 'BRL', notas: ords.map(o => o.buyer_comment).filter(Boolean), origen: 'ml', ecom: null
    });
  });
  return out.sort((a, b) => String(a.envio.limiteDespacho || a.fecha).localeCompare(String(b.envio.limiteDespacho || b.fecha)));
}
function lineaDe_(d, o, it, idx) {
  const pub = d.items[it.item.id] || {};
  const v = (pub.vars || []).find(x => String(x.id) === String(it.item.variation_id));
  const sku = it.item.seller_sku || (v && v.sku) || it.item.seller_custom_field || pub.sku || '';
  const foto = (v && v.pic && ((pub.pics || []).find(p => p.id === v.pic) || {}).url) || pub.thumb || '';
  const variacion = (it.item.variation_attributes || []).map(a => ({ n: a.name, v: a.value_name }));
  const ya = {}; variacion.forEach(a => ya[String(a.n).toLowerCase()] = 1);
  const atributos = (pub.attrs || []).filter(a => !ya[String(a.n).toLowerCase()]).sort((a, b) => ATRIBUTOS.indexOf(a.id) - ATRIBUTOS.indexOf(b.id)).map(a => ({ n: a.n, v: a.v }));
  return { id: o.id + '-' + idx, venta: String(o.id), itemId: it.item.id, titulo: it.item.title || pub.title || '', sku, variacion, atributos, cantidad: it.quantity, precio: it.unit_price, foto };
}

// Guarda prazo/tipo de cada paquete (para métricas) y marca despachados por ML.
function actualizarEstadosDesdeML_(d) {
  const paqs = armarPaquetes_(d);
  const est = {}; leerTabla_('Estados', COLS_E).forEach(e => est[e.id] = e);
  const nuevos = [];
  const ahora = new Date().toISOString();
  paqs.forEach(p => {
    let e = est[p.id];
    const enviado = ['shipped', 'delivered'].indexOf(p.envio.estado) >= 0;
    if (!e) { e = vacioEstado_(p.id); nuevos.push(e); }
    let cambio = !e._row;
    if (String(e.limite || '') !== String(p.envio.limiteDespacho || '')) { e.limite = p.envio.limiteDespacho || ''; cambio = true; }
    if (e.logistica !== p.envio.logistica) { e.logistica = p.envio.logistica; cambio = true; }
    if (Number(e.unidades) !== p.unidades) { e.unidades = p.unidades; cambio = true; }
    if (enviado && e.estado !== 'despachado') {
      e.estado = 'despachado'; e.despachadoPor = 'Mercado Livre'; e.despachadoEn = p.envio.despachadoML || ahora;
      e.historial = (e.historial || []).concat([{ estado: 'despachado', por: 'Mercado Livre', en: e.despachadoEn }]);
      cambio = true;
    } else if (enviado && p.envio.despachadoML && e.despachadoPor === 'Mercado Livre' && e.despachadoEn !== p.envio.despachadoML) { e.despachadoEn = p.envio.despachadoML; cambio = true; }
    if (cambio && e._row) { e.actualizado = ahora; guardarFila_('Estados', COLS_E, e); }
  });
  // Pedidos de Ecom que ya no están pendientes de envío en Ecom: despachados (o cancelados) allá
  if (d.ecom && !d.ecom.error && d.ecom.t) {
    const vivos = {}; paqs.forEach(p => vivos[p.id] = 1);
    Object.values(est).forEach(e => {
      if (String(e.id).charAt(0) !== 'E' || vivos[e.id] || e.estado === 'despachado' || !e._row) return;
      e.estado = 'despachado'; e.despachadoPor = 'Ecom'; e.despachadoEn = ahora; e.actualizado = ahora;
      e.historial = (e.historial || []).concat([{ estado: 'despachado', por: 'Ecom', en: ahora }]);
      guardarFila_('Estados', COLS_E, e);
    });
  }
  if (nuevos.length) {
    nuevos.forEach(e => e.actualizado = ahora);
    agregarFilas_(hoja_('Estados', COLS_E), nuevos.map(e => filaDe_(e, COLS_E)));
  }
}
function vacioEstado_(id) { return { id, estado: 'pendiente', checks: {}, asignado: '', historial: [], armadoPor: '', armadoEn: '', conferidoPor: '', conferidoEn: '', despachadoPor: '', despachadoEn: '', limite: '', logistica: '', unidades: 0, actualizado: '' }; }

// =====================================================================
// API del panel (requiere sesión)
// =====================================================================

function api_estado(token) {
  const u = auth_(token);
  const d = leerDatos_();
  return { usuario: u, conectado: !!tokensML_(), cuenta: d.cuenta, ultimaSync: d.ultimaSync, errorSync: d.errorSync, dias: DIAS_ATRAS, maxToma: maxToma_(), ecom: d.ecom ? { t: d.ecom.t || null, error: d.ecom.error || null, pedidos: (d.ecom.ordenes || []).length } : null };
}

function puedeVer_(u, p, e) {
  const per = u.permisos;
  if (per.logistica.length && per.logistica.indexOf(p.envio.logistica) < 0) return false;
  if (per.soloAsignados && (!e || e.asignado !== u.id)) return false;
  return true;
}
function paquetesPara_(u) {
  const d = leerDatos_();
  const est = {}; leerTabla_('Estados', COLS_E).forEach(e => est[e.id] = e);
  const nombres = {}; usuarios_().forEach(x => nombres[x.id] = x.nombre || x.usuario);
  const ac = u.permisos.acciones;
  const lista = armarPaquetes_(d).filter(p => puedeVer_(u, p, est[p.id])).map(p => {
    const e = est[p.id] || vacioEstado_(p.id);
    p.deposito = { estado: e.estado || 'pendiente', checks: e.checks || {}, historial: e.historial || [], asignado: e.asignado || '', asignadoNombre: nombres[e.asignado] || '' };
    if (!ac.verValores) { p.total = null; p.lineas.forEach(l => l.precio = null); }
    if (!ac.verComprador) { p.comprador = { nick: '', nombre: '' }; p.envio.telefono = ''; if (p.ecom) p.ecom.cliente = null; }
    return p;
  });
  return { paquetes: lista, d };
}

function api_paquetes(token) {
  const u = auth_(token);
  const r = paquetesPara_(u);
  const out = { paquetes: r.paquetes, agenda: agendaNormal_(r.d), ultimaSync: r.d.ultimaSync, errorSync: r.d.errorSync };
  if (u.rol === 'admin') out.equipo = usuarios_().filter(x => x.activo === true || x.activo === 'true').map(x => ({ id: x.id, nombre: x.nombre || x.usuario }));
  return out;
}

function api_sync(token) {
  const u = auth_(token);
  const d = leerDatos_();
  if (d.ultimaSync && Date.now() - new Date(d.ultimaSync).getTime() < 30e3) return { ok: true, ultimaSync: d.ultimaSync, reciente: true };
  registrar_(u, 'actualizar', '', '');
  return sincronizar_();
}

function estadoParaAccion_(u, id, sinBloqueo) {
  const r = paquetesPara_(u);
  const p = r.paquetes.find(x => x.id === String(id));
  if (!p) throw new Error('NO_PEDIDO');
  const tabla = leerTabla_('Estados', COLS_E);
  let e = tabla.find(x => x.id === p.id);
  if (!e) e = Object.assign(vacioEstado_(p.id), { limite: p.envio.limiteDespacho || '', logistica: p.envio.logistica, unidades: p.unidades });
  e.checks = e.checks || {}; e.historial = e.historial || [];
  if (!sinBloqueo && e.asignado && e.asignado !== u.id && u.rol !== 'admin') throw new Error('TOMADO');
  return { p, e, d: r.d };
}
function salidaEstado_(e) {
  const n = {}; usuarios_().forEach(x => n[x.id] = x.nombre || x.usuario);
  return { estado: e.estado, checks: e.checks, historial: e.historial, asignado: e.asignado || '', asignadoNombre: n[e.asignado] || '' };
}

function api_check(token, id, linea, cantidad) {
  const u = auth_(token);
  if (!u.permisos.acciones.armar && !u.permisos.acciones.conferir) throw new Error('SIN_PERMISO');
  return conLock_(() => {
    const r = estadoParaAccion_(u, id), p = r.p, e = r.e;
    const l = p.lineas.find(x => x.id === linea);
    if (!l) throw new Error('NO_PRODUCTO');
    if (e.estado === 'despachado') throw new Error('YA_DESPACHADO');
    const n = Math.max(0, Math.min(l.cantidad, Number(cantidad) || 0));
    e.checks[l.id] = n;
    const ahora = new Date().toISOString();
    if (e.estado === 'pendiente') {
      e.estado = 'armando'; e.armadoPor = u.id; e.armadoEn = ahora;
      e.historial.push({ estado: 'armando', por: u.nombre, en: ahora });
    }
    e.actualizado = ahora;
    guardarFila_('Estados', COLS_E, e);
    registrar_(u, 'check', p.id, (l.sku || l.titulo) + ' ' + n + '/' + l.cantidad);
    return salidaEstado_(e);
  });
}

function api_setEstado(token, id, estado) {
  const u = auth_(token);
  if (ESTADOS.indexOf(estado) < 0) throw new Error('ESTADO');
  const req = { armando: 'armar', controlado: 'conferir', despachado: 'despachar', pendiente: 'reiniciar' }[estado];
  if (!u.permisos.acciones[req]) throw new Error('SIN_PERMISO');
  return conLock_(() => {
    const r = estadoParaAccion_(u, id, estado === 'despachado'), p = r.p, e = r.e;
    const ahora = new Date().toISOString();
    if (estado === 'controlado') {
      if (p.lineas.some(l => (e.checks[l.id] || 0) < l.cantidad)) throw new Error('FALTAN');
      e.conferidoPor = u.id; e.conferidoEn = ahora;
      if (!e.armadoEn) { e.armadoPor = u.id; e.armadoEn = ahora; }
      registrarPreparado_(r.d || leerDatos_(), p, e);
    }
    if (estado === 'despachado') {
      if (e.estado !== 'controlado') throw new Error('NO_CONFERIDO');
      e.despachadoPor = u.id; e.despachadoEn = ahora;
    }
    if (estado === 'pendiente') { e.checks = {}; e.armadoPor = e.armadoEn = e.conferidoPor = e.conferidoEn = e.despachadoPor = e.despachadoEn = ''; }
    e.estado = estado; e.actualizado = ahora;
    e.historial.push({ estado, por: u.nombre, en: ahora });
    guardarFila_('Estados', COLS_E, e);
    registrar_(u, 'estado', p.id, estado);
    return salidaEstado_(e);
  });
}

function api_etiqueta(token, id) {
  const u = auth_(token);
  if (!u.permisos.acciones.etiqueta) throw new Error('SIN_PERMISO');
  const p = paquetesPara_(u).paquetes.find(x => x.id === String(id));
  if (!p) throw new Error('NO_PEDIDO');
  const r = mlGet_('/shipment_labels?shipment_ids=' + p.envio.id + '&response_type=pdf', true);
  if (r._error) throw new Error('ETIQUETA');
  registrar_(u, 'etiqueta', p.id, '');
  return Utilities.base64Encode(r.getBlob().getBytes());
}

function api_registrarImpresion(token, ids, tipo) {
  const u = auth_(token);
  if (!u.permisos.acciones.imprimir) throw new Error('SIN_PERMISO');
  registrar_(u, tipo === 'picking' ? 'imprimir_picking' : 'imprimir_hoja', (ids || []).slice(0, 50).join(','), '');
  return true;
}

// =====================================================================
// Admin: equipo, asignación, conexión y control
// =====================================================================

function api_usuarios(token) {
  auth_(token, true);
  return usuarios_().map(publico_);
}

function api_guardarUsuario(token, datos) {
  const adm = auth_(token, true);
  return conLock_(() => {
    const todos = leerTabla_('Usuarios', COLS_U);
    const nombreUsuario = String(datos.usuario || '').trim().toLowerCase();
    let u = datos.id ? todos.find(x => x.id === datos.id) : null;
    if (datos.id && !u) throw new Error('NO_USUARIO');
    if (!u) {
      validarCredenciales_(nombreUsuario, datos.clave);
      if (todos.some(x => x.usuario === nombreUsuario)) throw new Error('USUARIO_EXISTE');
      u = { id: 'u' + aleatorio_(10), usuario: nombreUsuario, rol: 'colaborador', activo: 'true', idioma: ['pt', 'es', 'en'].includes(datos.idioma) ? datos.idioma : 'pt', creado: new Date().toISOString(), ultimoAcceso: '' };
    } else if (nombreUsuario && nombreUsuario !== u.usuario) {
      validarCredenciales_(nombreUsuario, 'xxxxxx');
      if (todos.some(x => x.usuario === nombreUsuario && x.id !== u.id)) throw new Error('USUARIO_EXISTE');
      u.usuario = nombreUsuario;
    }
    if (datos.clave) { if (String(datos.clave).length < 6) throw new Error('CLAVE_CORTA'); u.salt = nuevaSal_(); u.hash = hash_(u.salt, datos.clave); }
    u.nombre = String(datos.nombre || u.nombre || u.usuario).trim().slice(0, 40);
    if (u.rol !== 'admin') {
      const p = datos.permisos || u.permisos || {};
      u.permisos = {
        tabs: pick_(p.tabs, PERMISOS_BASE.tabs), acciones: pick_(p.acciones, PERMISOS_BASE.acciones),
        logistica: (p.logistica || []).filter(t => TIPOS_LOG.indexOf(t) >= 0), soloAsignados: !!p.soloAsignados
      };
      if (typeof datos.activo === 'boolean') u.activo = String(datos.activo);
    }
    if (['pt', 'es', 'en'].includes(datos.idioma)) u.idioma = datos.idioma;
    const nuevo = !u._row;
    guardarFila_('Usuarios', COLS_U, u);
    limpiarCacheUsuarios_();
    registrar_(adm, nuevo ? 'usuario_creado' : 'usuario_editado', '', u.usuario + (datos.clave && !nuevo ? ' (clave)' : '') + (u.activo === 'false' ? ' (inactivo)' : ''));
    return publico_(u);
  });
}
function pick_(src, base) { const o = {}; Object.keys(base).forEach(k => o[k] = src && k in src ? !!src[k] : base[k]); return o; }

function api_asignar(token, ids, uid) {
  const adm = auth_(token, true);
  return conLock_(() => {
    const tabla = leerTabla_('Estados', COLS_E);
    const paqs = paquetesPara_(adm).paquetes;
    const nombre = uid ? ((usuarios_().find(x => x.id === uid) || {}).nombre || '') : '';
    (ids || []).forEach(id => {
      const p = paqs.find(x => x.id === String(id)); if (!p) return;
      let e = tabla.find(x => x.id === p.id);
      if (!e) e = Object.assign(vacioEstado_(p.id), { limite: p.envio.limiteDespacho || '', logistica: p.envio.logistica, unidades: p.unidades });
      e.asignado = uid || ''; e.actualizado = new Date().toISOString();
      guardarFila_('Estados', COLS_E, e);
      if (!e._row) tabla.push(e);
    });
    registrar_(adm, 'asignar', (ids || []).slice(0, 50).join(','), nombre || '—');
    return true;
  });
}

function api_conexion(token) {
  auth_(token, true);
  const p = props(), d = leerDatos_();
  return { ciudad: p.getProperty('CLIMA_CIUDAD') || 'Buenos Aires', tieneCredenciales: !!(p.getProperty('ML_CLIENT_ID') && p.getProperty('ML_CLIENT_SECRET')), clientId: p.getProperty('ML_CLIENT_ID') || '', redirectUri: ScriptApp.getService().getUrl(), conectado: !!tokensML_(), cuenta: d.cuenta, ultimaSync: d.ultimaSync, errorSync: d.errorSync };
}
function api_guardarCredenciales(token, clientId, secret) {
  const adm = auth_(token, true);
  if (!/^\d{4,}$/.test(String(clientId || '').trim())) throw new Error('CLIENT_ID');
  const p = props();
  p.setProperty('ML_CLIENT_ID', String(clientId).trim());
  if (secret) p.setProperty('ML_CLIENT_SECRET', String(secret).trim());
  registrar_(adm, 'ml_credenciales', '', '');
  return api_conexion(token);
}
function api_urlLoginML(token) {
  const adm = auth_(token, true);
  const p = props();
  if (!p.getProperty('ML_CLIENT_ID')) throw new Error('CLIENT_ID');
  const state = aleatorio_(24);
  cache().put('oa_' + state, JSON.stringify({ uid: adm.id }), 900);
  return AUTH_ML + '?response_type=code&client_id=' + encodeURIComponent(p.getProperty('ML_CLIENT_ID')) + '&redirect_uri=' + encodeURIComponent(ScriptApp.getService().getUrl()) + '&state=' + state;
}
function api_desconectarML(token) {
  const adm = auth_(token, true);
  props().deleteProperty('ML_TOKENS');
  registrar_(adm, 'ml_desconectado', '', '');
  return true;
}

// Control: resumen del día, rendimiento por persona, alertas y registro.
function api_control(token, desde, hasta, filtroUsuario) {
  auth_(token, true);
  const dia = iso => iso ? Utilities.formatDate(new Date(iso), TZ, 'yyyy-MM-dd') : '';
  const enRango = iso => { const x = dia(iso); return x && x >= desde && x <= hasta; };
  const usuarios = usuarios_();
  const nom = {}; usuarios.forEach(u => nom[u.id] = u.nombre || u.usuario);
  const ahora = new Date();
  const estados = leerTabla_('Estados', COLS_E).filter(e => e.logistica !== 'fulfillment');
  const tarde = (en, lim) => en && lim && new Date(en) > new Date(lim);

  const delPeriodo = estados.filter(e => enRango(e.limite));
  const r = { total: delPeriodo.length, despachados: 0, aTiempo: 0, despachadoTarde: 0, conferidoTarde: 0, conferidos: 0, enArmado: 0, pendientes: 0, vencidos: 0, unidades: 0 };
  delPeriodo.forEach(e => {
    r.unidades += Number(e.unidades) || 0;
    if (tarde(e.conferidoEn, e.limite)) r.conferidoTarde++;
    if (e.estado === 'despachado') { r.despachados++; tarde(e.despachadoEn, e.limite) ? r.despachadoTarde++ : r.aTiempo++; }
    else if (new Date(e.limite) < ahora) r.vencidos++;
    else if (e.estado === 'controlado') r.conferidos++;
    else if (e.estado === 'armando') r.enArmado++;
    else r.pendientes++;
  });

  const rend = {};
  const fila = id => rend[id] = rend[id] || { id, nombre: nom[id] || id, armados: 0, conferidos: 0, despachados: 0, unidades: 0, conferidoTarde: 0, despachadoTarde: 0, minutos: [], checks: 0, logins: 0 };
  estados.forEach(e => {
    if (e.armadoPor && nom[e.armadoPor] && enRango(e.armadoEn)) fila(e.armadoPor).armados++;
    if (e.conferidoPor && nom[e.conferidoPor] && enRango(e.conferidoEn)) {
      const f = fila(e.conferidoPor); f.conferidos++; f.unidades += Number(e.unidades) || 0;
      if (tarde(e.conferidoEn, e.limite)) f.conferidoTarde++;
      if (e.armadoEn) f.minutos.push((new Date(e.conferidoEn) - new Date(e.armadoEn)) / 60000);
    }
    if (e.despachadoPor && nom[e.despachadoPor] && enRango(e.despachadoEn)) { const f = fila(e.despachadoPor); f.despachados++; if (tarde(e.despachadoEn, e.limite)) f.despachadoTarde++; }
  });

  const act = leerTabla_('Actividad', COLS_A, 30000).filter(a => enRango(a.fecha));
  act.forEach(a => { if (!nom[a.usuarioId]) return; if (a.accion === 'check') fila(a.usuarioId).checks++; if (a.accion === 'login') fila(a.usuarioId).logins++; });
  usuarios.forEach(u => { if (u.rol !== 'admin' || rend[u.id]) fila(u.id).ultimoAcceso = u.ultimoAcceso; });
  const rendimiento = Object.values(rend).map(f => Object.assign({}, f, { ultimoAcceso: (usuarios.find(u => u.id === f.id) || {}).ultimoAcceso || '', minutosMedio: f.minutos.length ? Math.round(f.minutos.reduce((a, b) => a + b, 0) / f.minutos.length) : null, minutos: undefined }))
    .sort((a, b) => b.conferidos - a.conferidos);

  // Alertas en vivo: cerca del corte sin conferir, o vencidos sin despachar.
  const paqs = armarPaquetes_(leerDatos_());
  const est = {}; estados.forEach(e => est[e.id] = e);
  const alertas = [];
  paqs.forEach(p => {
    const e = est[p.id] || {}, lim = p.envio.limiteDespacho;
    if (!lim || e.estado === 'despachado') return;
    const min = (new Date(lim) - ahora) / 60000;
    const tipo = min < 0 ? 'vencido' : (min <= 90 && e.estado !== 'controlado') ? 'proximo' : null;
    if (!tipo) return;
    alertas.push({ id: p.id, packId: p.packId, venta: p.ventas[0], tipo, minutos: Math.round(min), limite: lim, estado: e.estado || 'pendiente', logistica: p.envio.logistica, asignado: nom[e.asignado] || '', unidades: p.unidades });
  });
  alertas.sort((a, b) => a.minutos - b.minutos);

  const actividad = act.filter(a => !filtroUsuario || a.usuarioId === filtroUsuario).slice(-400).reverse().map(a => ({ fecha: a.fecha, usuario: a.usuario, usuarioId: a.usuarioId, accion: a.accion, pedido: a.pedido, detalle: a.detalle }));
  rendimiento.forEach(f => f.foto = (usuarios.find(u => u.id === f.id) || {}).foto || '');
  return { resumen: r, rendimiento, alertas, actividad, desde, hasta, usuarios: usuarios.map(u => ({ id: u.id, nombre: u.nombre || u.usuario, foto: u.foto || '' })) };
}

// =====================================================================
// Horarios de corte / retiro (hoy y mañana) desde /users/{id}/shipping/schedule/{tipo}
// =====================================================================

const DIAS_EN = ['', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];
function hhmm_(v) { const m = String(v || '').match(/(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : null; }
function buscarHorarios_(nodo) {
  const r = { corte: null, desde: null, hasta: null };
  (function rec(o) {
    if (!o || typeof o !== 'object') return;
    Object.keys(o).forEach(k => {
      const v = o[k], kl = k.toLowerCase();
      if (typeof v === 'string' || typeof v === 'number') {
        if (!r.corte && /cut_?off/.test(kl)) r.corte = hhmm_(v);
        else if (!r.desde && /^(from|start|pickup_from|time_from)$/.test(kl)) r.desde = hhmm_(v);
        else if (!r.hasta && /^(to|end|pickup_to|time_to)$/.test(kl)) r.hasta = hhmm_(v);
      } else rec(v);
    });
  })(nodo);
  return r;
}
function agendaNormal_(d) {
  const out = { hoy: {}, manana: {} };
  const dias = { hoy: new Date(), manana: new Date(Date.now() + 864e5) };
  Object.keys(d.agenda || {}).forEach(tipo => {
    const ag = d.agenda[tipo];
    if (!ag || ag._error) return;
    const sched = ag.schedule || ag;
    Object.keys(dias).forEach(clave => {
      const dia = sched[DIAS_EN[Number(Utilities.formatDate(dias[clave], TZ, 'u'))]];
      if (!dia) return;
      if (dia.work === false || dia.active === false) { out[clave][tipo] = { cerrado: true }; return; }
      const h = buscarHorarios_(dia);
      if (h.corte || h.desde || h.hasta) out[clave][tipo] = h;
    });
  });
  return out;
}

// =====================================================================
// Clima del Inicio (Open-Meteo, sin clave). Ciudad configurable por el admin.
// =====================================================================
function api_clima(token) {
  auth_(token);
  const c = cache().get('clima');
  if (c) return JSON.parse(c);
  const p = props();
  const lat = p.getProperty('CLIMA_LAT') || '-34.61', lon = p.getProperty('CLIMA_LON') || '-58.38', ciudad = p.getProperty('CLIMA_CIUDAD') || 'Buenos Aires';
  try {
    const r = UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude=' + lat + '&longitude=' + lon + '&current=temperature_2m,relative_humidity_2m,weather_code,wind_speed_10m,is_day&timezone=auto', { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    const j = JSON.parse(r.getContentText()).current;
    const out = { ciudad, temp: Math.round(j.temperature_2m), hum: j.relative_humidity_2m, viento: Math.round(j.wind_speed_10m), code: j.weather_code, dia: j.is_day };
    cache().put('clima', JSON.stringify(out), 1200);
    return out;
  } catch (e) { return null; }
}
function api_guardarCiudad(token, nombre) {
  auth_(token, true);
  const r = UrlFetchApp.fetch('https://geocoding-api.open-meteo.com/v1/search?count=1&name=' + encodeURIComponent(String(nombre || '').trim()), { muteHttpExceptions: true });
  const j = r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : {};
  const x = (j.results || [])[0];
  if (!x) throw new Error('CIUDAD');
  const p = props();
  p.setProperty('CLIMA_LAT', String(x.latitude)); p.setProperty('CLIMA_LON', String(x.longitude)); p.setProperty('CLIMA_CIUDAD', x.name);
  cache().remove('clima');
  return { ciudad: x.name };
}

// =====================================================================
// Foto de perfil: cada uno cambia la suya; el admin, la de cualquiera.
// La imagen llega ya recortada y comprimida (JPEG pequeño) desde la página.
// =====================================================================
function asegurarColumnas_(nombre, cols) {
  const sh = hoja_(nombre, cols);
  const h = sh.getRange(1, 1, 1, cols.length).getValues()[0];
  if (h.some((x, i) => x !== cols[i])) sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
}
function api_guardarFoto(token, uid, dataUrl) {
  const yo = auth_(token);
  const objetivo = uid || yo.id;
  if (objetivo !== yo.id && yo.rol !== 'admin') throw new Error('SIN_PERMISO');
  const v = String(dataUrl || '');
  if (v && (!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(v) || v.length > 45000)) throw new Error('FOTO');
  return conLock_(() => {
    asegurarColumnas_('Usuarios', COLS_U);
    const u = leerTabla_('Usuarios', COLS_U).find(x => x.id === objetivo);
    if (!u) throw new Error('NO_USUARIO');
    u.foto = v;
    guardarFila_('Usuarios', COLS_U, u);
    limpiarCacheUsuarios_();
    registrar_(yo, 'foto', '', u.usuario);
    return publico_(u);
  });
}

// =====================================================================
// WhatsApp Business (API oficial de Meta / Cloud API)
// Recibir: Meta → relé (Cloudflare Worker, ver whatsapp-relay.js) → doPost(?wa=CLAVE)
// Enviar: api_waEnviar → graph.facebook.com/{phone_number_id}/messages
// =====================================================================
const GRAPH = 'https://graph.facebook.com/v21.0';
const COLS_WM = ['id', 'chat', 'dir', 'tipo', 'texto', 'fecha', 'estado', 'por', 'porNombre'];
const COLS_WC = ['chat', 'nombre', 'ultimo', 'ultimoTexto', 'noLeidos', 'ultimaEntrada', 'pedido', 'asignado'];

function doPost(e) {
  const p = (e && e.parameter) || {};
  const clave = props().getProperty('WA_RELAY_KEY');
  if (!clave || !igualSeguro_(p.wa || '', clave)) return ContentService.createTextOutput('forbidden');
  try { recibirWhatsapp_(JSON.parse((e.postData && e.postData.contents) || '{}')); } catch (err) { console.error(err); }
  return ContentService.createTextOutput('ok');
}

function textoDe_(m) {
  const t = m.type;
  if (t === 'text') return (m.text && m.text.body) || '';
  if (t === 'button') return (m.button && m.button.text) || '';
  if (t === 'interactive') { const i = m.interactive || {}; return ((i.button_reply || i.list_reply || {}).title) || ''; }
  const media = m[t] || {};
  return '[' + t + ']' + (media.caption ? ' ' + media.caption : '') + (t === 'location' && media.latitude ? ' ' + media.latitude + ',' + media.longitude : '');
}

function recibirWhatsapp_(body) {
  conLock_(() => {
    const chats = {}; leerTabla_('WA_Chats', COLS_WC).forEach(c => chats[c.chat] = c);
    const msgs = [], estados = [];
    (body.entry || []).forEach(en => (en.changes || []).forEach(ch => {
      const v = ch.value || {};
      const nombres = {}; (v.contacts || []).forEach(c => nombres[c.wa_id] = (c.profile && c.profile.name) || '');
      (v.messages || []).forEach(m => {
        msgs.push({ id: m.id, chat: m.from, dir: 'in', tipo: m.type, texto: textoDe_(m), fecha: new Date(Number(m.timestamp) * 1000).toISOString(), estado: 'recibido', por: '', porNombre: nombres[m.from] || '' });
      });
      (v.statuses || []).forEach(s => estados.push({ id: s.id, estado: s.status }));
    }));
    if (msgs.length) {
      const ya = {}; leerTabla_('WA_Mensajes', COLS_WM, 3000).forEach(m => ya[m.id] = 1);
      const nuevos = msgs.filter(m => !ya[m.id] && (ya[m.id] = 1));
      if (nuevos.length) agregarFilas_(hoja_('WA_Mensajes', COLS_WM), nuevos.map(m => filaDe_(m, COLS_WM)));
      nuevos.forEach(m => {
        const c = chats[m.chat] || { chat: m.chat, nombre: '', noLeidos: 0, pedido: '', asignado: '' };
        c.nombre = m.porNombre || c.nombre; c.ultimo = m.fecha; c.ultimoTexto = m.texto.slice(0, 120); c.ultimaEntrada = m.fecha;
        c.noLeidos = (Number(c.noLeidos) || 0) + 1; c._cambio = true; chats[m.chat] = c;
      });
      Object.values(chats).filter(c => c._cambio).forEach(c => { delete c._cambio; guardarFila_('WA_Chats', COLS_WC, c); });
    }
    if (estados.length) {
      const orden = { sent: 1, delivered: 2, read: 3, failed: 4 };
      const tabla = leerTabla_('WA_Mensajes', COLS_WM, 3000);
      estados.forEach(s => { const m = tabla.find(x => x.id === s.id); if (m && (orden[s.estado] || 0) > (orden[m.estado] || 0)) { m.estado = s.estado; guardarFila_('WA_Mensajes', COLS_WM, m); } });
    }
  });
}

function puedeWhats_(u, responder) {
  if (!u.permisos.tabs.whatsapp) throw new Error('SIN_PERMISO');
  if (responder && !u.permisos.acciones.responder) throw new Error('SIN_PERMISO');
}
function puedeWA_(u, responder) {
  if (!u.permisos.tabs.mensajes) throw new Error('SIN_PERMISO');
  if (responder && !u.permisos.acciones.responder) throw new Error('SIN_PERMISO');
}

function api_waChats(token) {
  const u = auth_(token); puedeWhats_(u);
  const nombres = {}; usuarios_().forEach(x => nombres[x.id] = x.nombre || x.usuario);
  const chats = leerTabla_('WA_Chats', COLS_WC).map(c => ({ chat: c.chat, nombre: c.nombre, ultimo: c.ultimo, ultimoTexto: c.ultimoTexto, noLeidos: Number(c.noLeidos) || 0, ultimaEntrada: c.ultimaEntrada, pedido: c.pedido, asignado: c.asignado, asignadoNombre: nombres[c.asignado] || '' }))
    .sort((a, b) => String(b.ultimo).localeCompare(String(a.ultimo)));
  return { configurado: !!props().getProperty('WA_TOKEN'), chats };
}

function api_waMensajes(token, chat) {
  const u = auth_(token); puedeWhats_(u);
  const fotos = {}; usuarios_().forEach(x => fotos[x.id] = x.foto || '');
  const lista = leerTabla_('WA_Mensajes', COLS_WM, 20000).filter(m => m.chat === String(chat)).slice(-300)
    .map(m => ({ id: m.id, dir: m.dir, tipo: m.tipo, texto: m.texto, fecha: m.fecha, estado: m.estado, por: m.por, porNombre: m.porNombre, foto: m.dir === 'out' ? fotos[m.por] || '' : '' }));
  conLock_(() => { const c = leerTabla_('WA_Chats', COLS_WC).find(x => x.chat === String(chat)); if (c && Number(c.noLeidos)) { c.noLeidos = 0; guardarFila_('WA_Chats', COLS_WC, c); } });
  return lista;
}

function api_waEnviar(token, chat, texto) {
  const u = auth_(token); puedeWhats_(u, true);
  const txt = String(texto || '').trim();
  if (!txt || txt.length > 4000) throw new Error('WA_TEXTO');
  const p = props(), tk = p.getProperty('WA_TOKEN'), phoneId = p.getProperty('WA_PHONE_ID');
  if (!tk || !phoneId) throw new Error('WA_SIN_CONFIG');
  const c = leerTabla_('WA_Chats', COLS_WC).find(x => x.chat === String(chat));
  if (!c) throw new Error('WA_CHAT');
  if (!c.ultimaEntrada || Date.now() - new Date(c.ultimaEntrada).getTime() > 24 * 3600e3) throw new Error('WA_VENTANA');
  const r = UrlFetchApp.fetch(GRAPH + '/' + phoneId + '/messages', {
    method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: 'Bearer ' + tk },
    payload: JSON.stringify({ messaging_product: 'whatsapp', recipient_type: 'individual', to: String(chat), type: 'text', text: { preview_url: false, body: txt } })
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() !== 200 || !j.messages) throw new Error('WA_ERROR ' + ((j.error && j.error.message) || r.getResponseCode()));
  const m = { id: j.messages[0].id, chat: String(chat), dir: 'out', tipo: 'text', texto: txt, fecha: new Date().toISOString(), estado: 'sent', por: u.id, porNombre: u.nombre };
  conLock_(() => {
    agregarFilas_(hoja_('WA_Mensajes', COLS_WM), [filaDe_(m, COLS_WM)]);
    const cc = leerTabla_('WA_Chats', COLS_WC).find(x => x.chat === String(chat));
    cc.ultimo = m.fecha; cc.ultimoTexto = txt.slice(0, 120); guardarFila_('WA_Chats', COLS_WC, cc);
  });
  registrar_(u, 'wa_enviar', '', '+' + chat);
  return Object.assign({}, m, { foto: u.foto || '' });
}

function api_waVincular(token, chat, pedido, asignado) {
  const u = auth_(token); puedeWhats_(u, true);
  if (asignado !== undefined && asignado !== null && u.rol !== 'admin') throw new Error('SIN_PERMISO');
  return conLock_(() => {
    const c = leerTabla_('WA_Chats', COLS_WC).find(x => x.chat === String(chat));
    if (!c) throw new Error('WA_CHAT');
    if (pedido !== undefined && pedido !== null) c.pedido = String(pedido);
    if (asignado !== undefined && asignado !== null) c.asignado = String(asignado);
    guardarFila_('WA_Chats', COLS_WC, c);
    registrar_(u, 'wa_vincular', c.pedido, '+' + chat);
    return true;
  });
}

function api_waConfig(token) {
  auth_(token, true);
  const p = props();
  let clave = p.getProperty('WA_RELAY_KEY');
  if (!clave) { clave = aleatorio_(32); p.setProperty('WA_RELAY_KEY', clave); }
  return { phoneId: p.getProperty('WA_PHONE_ID') || '', wabaId: p.getProperty('WA_WABA_ID') || '', numero: p.getProperty('WA_NUMERO') || '', tieneToken: !!p.getProperty('WA_TOKEN'), relayUrl: ScriptApp.getService().getUrl() + '?wa=' + clave };
}
function api_waGuardarConfig(token, d) {
  const adm = auth_(token, true);
  const p = props();
  if (d.phoneId) { if (!/^\d{6,}$/.test(String(d.phoneId).trim())) throw new Error('WA_ID'); p.setProperty('WA_PHONE_ID', String(d.phoneId).trim()); }
  if (d.wabaId) p.setProperty('WA_WABA_ID', String(d.wabaId).trim());
  if (d.numero) p.setProperty('WA_NUMERO', String(d.numero).trim());
  if (d.token) p.setProperty('WA_TOKEN', String(d.token).trim());
  registrar_(adm, 'wa_config', '', '');
  return api_waConfig(token);
}


// =====================================================================
// Mercado Livre: mensajes de posventa y preguntas
// Posventa:  GET  /messages/unread?role=seller&tag=post_sale
//            GET  /messages/packs/{pack}/sellers/{seller}?tag=post_sale&mark_as_read=false
//            POST /messages/packs/{pack}/sellers/{seller}?tag=post_sale
// Preguntas: GET  /questions/search?seller_id=X&status=UNANSWERED&api_version=4
//            POST /answers
// =====================================================================
const COLS_MC = ['pack', 'comprador', 'compradorId', 'ultimo', 'ultimoTexto', 'noLeidos', 'actualizado'];

function mlMensajesSync_(d) {
  // Conversaciones con mensajes sin leer (las guarda en ML_Chats) y preguntas sin responder.
  const out = { chats: 0, preguntas: 0 };
  if (!d.cuenta) return out;
  const r = mlGet_('/messages/unread?role=seller&tag=post_sale');
  if (!r._error) {
    const chats = {}; leerTabla_('ML_Chats', COLS_MC).forEach(c => chats[c.pack] = c);
    (r.results || []).forEach(x => {
      const m = String(x.resource || '').match(/packs\/(\d+)/); if (!m) return;
      const c = chats[m[1]] || { pack: m[1], comprador: '', compradorId: '', ultimo: '', ultimoTexto: '', noLeidos: 0 };
      if (Number(c.noLeidos) !== Number(x.count || 1)) { c.noLeidos = Number(x.count || 1); c.actualizado = new Date().toISOString(); guardarFila_('ML_Chats', COLS_MC, c); }
      out.chats++;
    });
  }
  const q = mlGet_('/questions/search?seller_id=' + d.cuenta.id + '&status=UNANSWERED&api_version=4&sort_fields=date_created&sort_types=DESC&limit=50');
  if (!q._error) {
    d.preguntas = (q.questions || []).map(x => ({ id: x.id, texto: x.text, item: x.item_id, fecha: x.date_created, de: (x.from && x.from.id) || '' }));
    const ids = Array.from(new Set(d.preguntas.map(x => x.item))).filter(id => !d.items[id]);
    for (let i = 0; i < ids.length; i += 20) {
      const rr = mlGet_('/items?ids=' + ids.slice(i, i + 20).join(',') + '&attributes=id,title,secure_thumbnail,thumbnail,pictures,variations,attributes,seller_custom_field');
      if (Array.isArray(rr)) rr.forEach(x => { if (x.code === 200 && x.body) d.items[x.body.id] = recortarItem_(x.body); });
    }
    out.preguntas = d.preguntas.length;
  }
  // Reclamos abiertos donde el vendedor es la parte que responde.
  const rc = mlGet_('/post-purchase/v1/claims/search?player_role=respondent&player_user_id=' + d.cuenta.id + '&status=opened&sort=last_updated:desc&limit=50');
  if (!rc._error) {
    d.reclamos = (rc.data || []).map(c => ({ id: String(c.id), orden: String(c.resource_id || ''), motivo: c.reason_id || '', etapa: c.stage || '', estado: c.status || '', fecha: c.date_created || '', actualizado: c.last_updated || c.date_created || '' }));
    out.reclamos = d.reclamos.length;
  }
  return out;
}

function api_mlReclamos(token) {
  const u = auth_(token); puedeWA_(u);
  const d = leerDatos_();
  const paqs = armarPaquetes_(d);
  return (d.reclamos || []).map(c => { const p = paqs.find(x => x.ventas.indexOf(c.orden) >= 0); return Object.assign({}, c, { pedido: p ? p.id : '', comprador: p ? p.comprador.nick : '' }); });
}
function api_mlReclamoMensajes(token, id) {
  const u = auth_(token); puedeWA_(u);
  const r = mlGet_('/post-purchase/v1/claims/' + encodeURIComponent(id) + '/messages');
  if (r._error) throw new Error('ML_MENSAJES');
  const lista = Array.isArray(r) ? r : (r.data || r.messages || []);
  const quien = {}; leerTabla_('Actividad', COLS_A, 5000).filter(a => a.accion === 'ml_reclamo' && a.pedido === String(id)).forEach(a => quien[a.detalle] = a.usuarioId);
  const us = {}; usuarios_().forEach(x => us[x.id] = x);
  return lista.map((m, i) => {
    const rol = String(m.sender_role || (m.from && m.from.role) || '');
    const out = rol === 'respondent';
    const uid = out ? quien[String(m.message || m.text || '').slice(0, 60)] : '';
    return { id: String(m.id || i), dir: out ? 'out' : 'in', texto: m.message || m.text || '', fecha: m.date_created || m.date || '', estado: 'delivered', rol, porNombre: uid ? (us[uid].nombre || us[uid].usuario) : (rol === 'mediator' ? 'Mercado Livre' : ''), foto: uid ? us[uid].foto || '' : '' };
  }).sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
}
function api_mlReclamoEnviar(token, id, texto) {
  const u = auth_(token); puedeWA_(u, true);
  const txt = String(texto || '').trim();
  if (!txt || txt.length > 2000) throw new Error('ML_TEXTO');
  const tk = tokenVigente_();
  const r = UrlFetchApp.fetch(API_ML + '/post-purchase/v1/claims/' + encodeURIComponent(id) + '/actions/send-message', {
    method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: 'Bearer ' + tk },
    payload: JSON.stringify({ receiver_role: 'complainant', message: txt })
  });
  if (r.getResponseCode() >= 300) { const j = JSON.parse(r.getContentText() || '{}'); throw new Error('ML_ERROR ' + (j.message || r.getResponseCode())); }
  registrar_(u, 'ml_reclamo', String(id), txt.slice(0, 60));
  return { id: 'n' + Date.now(), dir: 'out', texto: txt, fecha: new Date().toISOString(), estado: 'delivered', porNombre: u.nombre, foto: u.foto || '' };
}

function api_mlChats(token) {
  const u = auth_(token); puedeWA_(u);
  const d = leerDatos_();
  const paqs = {}; armarPaquetes_(d).forEach(p => paqs[p.id] = p);
  const chats = leerTabla_('ML_Chats', COLS_MC).map(c => {
    const p = paqs[c.pack] || Object.values(paqs).find(x => x.ventas.indexOf(String(c.pack)) >= 0);
    return { pack: c.pack, pedido: p ? p.id : '', comprador: c.comprador || (p ? p.comprador.nick : ''), ultimo: c.ultimo || c.actualizado, ultimoTexto: c.ultimoTexto, noLeidos: Number(c.noLeidos) || 0 };
  }).sort((a, b) => String(b.ultimo).localeCompare(String(a.ultimo)));
  const preguntas = (d.preguntas || []).map(x => Object.assign({}, x, { titulo: x.titulo || (d.items[x.item] || {}).title || x.item, foto: x.foto || (d.items[x.item] || {}).thumb || '' }));
  return { conectado: !!tokensML_() || !!(d.ecom && d.ecom.t), ecom: !tokensML_() && !!(d.ecom && d.ecom.t), chats, preguntas };
}

function api_mlMensajes(token, pack) {
  const u = auth_(token); puedeWA_(u);
  const d = leerDatos_();
  if (!d.cuenta) throw new Error('SIN_CONEXION');
  const r = mlGet_('/messages/packs/' + encodeURIComponent(pack) + '/sellers/' + d.cuenta.id + '?tag=post_sale&mark_as_read=true&limit=100');
  if (r._error) throw new Error('ML_MENSAJES');
  const quien = {}; leerTabla_('Actividad', COLS_A, 5000).filter(a => a.accion === 'ml_enviar' && a.pedido === String(pack)).forEach(a => quien[a.detalle] = a.usuarioId);
  const us = {}; usuarios_().forEach(x => us[x.id] = x);
  const lista = (r.messages || []).map(m => {
    const out = String(m.from && m.from.user_id) === String(d.cuenta.id);
    const uid = out ? quien[m.id] : '';
    return { id: m.id, dir: out ? 'out' : 'in', texto: m.text || '', fecha: (m.message_date && (m.message_date.created || m.message_date.received)) || m.date_created || '', estado: m.message_date && m.message_date.read ? 'read' : 'delivered', porNombre: uid ? (us[uid].nombre || us[uid].usuario) : '', foto: uid ? us[uid].foto || '' : '', comprador: out ? '' : (m.from && m.from.user_id) };
  }).sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
  conLock_(() => {
    const c = leerTabla_('ML_Chats', COLS_MC).find(x => x.pack === String(pack)) || { pack: String(pack) };
    const ult = lista[lista.length - 1];
    const comp = lista.find(m => m.dir === 'in');
    c.noLeidos = 0; c.ultimo = ult ? ult.fecha : c.ultimo || ''; c.ultimoTexto = ult ? String(ult.texto).slice(0, 120) : c.ultimoTexto || '';
    if (comp) c.compradorId = String(comp.comprador);
    c.actualizado = new Date().toISOString();
    guardarFila_('ML_Chats', COLS_MC, c);
  });
  return { mensajes: lista, estado: (r.conversation_status && r.conversation_status.status) || '' };
}

function api_mlEnviar(token, pack, texto) {
  const u = auth_(token); puedeWA_(u, true);
  const txt = String(texto || '').trim();
  if (!txt || txt.length > 350) throw new Error('ML_TEXTO');
  const d = leerDatos_();
  if (!d.cuenta) throw new Error('SIN_CONEXION');
  const c = leerTabla_('ML_Chats', COLS_MC).find(x => x.pack === String(pack));
  let buyer = c && c.compradorId;
  if (!buyer) { const o = Object.values(d.ordenes).find(x => String(x.pack_id || x.id) === String(pack)); buyer = o && o.buyer && o.buyer.id; }
  if (!buyer) throw new Error('ML_COMPRADOR');
  const tk = tokenVigente_();
  const r = UrlFetchApp.fetch(API_ML + '/messages/packs/' + encodeURIComponent(pack) + '/sellers/' + d.cuenta.id + '?tag=post_sale', {
    method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: 'Bearer ' + tk },
    payload: JSON.stringify({ from: { user_id: String(d.cuenta.id) }, to: { user_id: String(buyer) }, text: txt })
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (r.getResponseCode() >= 300) throw new Error('ML_ERROR ' + (j.message || r.getResponseCode()));
  registrar_(u, 'ml_enviar', String(pack), j.id || '');
  return { id: j.id || '', dir: 'out', texto: txt, fecha: new Date().toISOString(), estado: 'delivered', porNombre: u.nombre, foto: u.foto || '' };
}

function api_mlResponderPregunta(token, id, texto) {
  const u = auth_(token); puedeWA_(u, true);
  const txt = String(texto || '').trim();
  if (!txt || txt.length > 2000) throw new Error('ML_TEXTO');
  if (/^EQ/.test(String(id))) { // pregunta que llegó por Ecom: se responde por Ecom
    const r = ecomGQL_('mutation($id:ID,$a:String){ mlQuestions { answer(id:$id, answer:$a) } }', { id: String(id).slice(2), a: txt });
    if (!r || !r.mlQuestions || r.mlQuestions.answer !== true) throw new Error('ECOM_ERROR respuesta');
    conLock_(() => { const d = leerDatos_(); d.preguntas = (d.preguntas || []).filter(q => String(q.id) !== String(id)); guardarDatos_(d); });
    registrar_(u, 'ml_pregunta', '', 'ecom ' + id);
    return true;
  }
  const tk = tokenVigente_();
  const r = UrlFetchApp.fetch(API_ML + '/answers', { method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: 'Bearer ' + tk }, payload: JSON.stringify({ question_id: Number(id), text: txt }) });
  if (r.getResponseCode() >= 300) { const j = JSON.parse(r.getContentText() || '{}'); throw new Error('ML_ERROR ' + (j.message || r.getResponseCode())); }
  conLock_(() => { const d = leerDatos_(); d.preguntas = (d.preguntas || []).filter(q => String(q.id) !== String(id)); guardarDatos_(d); });
  registrar_(u, 'ml_pregunta', '', String(id));
  return true;
}

// Contador de no leídos para la barra lateral (WhatsApp + Mercado Livre + preguntas).
function api_mensajesResumen(token) {
  const u = auth_(token);
  const t = u.permisos.tabs, d = t.mensajes ? leerDatos_() : null;
  return {
    reclamos: t.mensajes ? (d.reclamos || []).length : 0,
    wa: t.whatsapp ? leerTabla_('WA_Chats', COLS_WC).reduce((a, c) => a + (Number(c.noLeidos) || 0), 0) : 0,
    ml: t.mensajes ? leerTabla_('ML_Chats', COLS_MC).reduce((a, c) => a + (Number(c.noLeidos) || 0), 0) : 0,
    preguntas: t.mensajes ? (d.preguntas || []).length : 0
  };
}

// ---------- MOFIE LAB · soporte interno (colaborador ⇄ admin) ----------
const COLS_S = ['id', 'hilo', 'de', 'deNombre', 'esAdmin', 'texto', 'fecha'];
function soporteMsgs_() { return leerTabla_('Soporte', COLS_S, 5000); }
function soporteLeido_(clave) { return props().getProperty(clave) || ''; }
function soporteMarcar_(clave) { props().setProperty(clave, new Date().toISOString()); }
function esAdm_(m) { return m.esAdmin === true || m.esAdmin === 'true'; }
function salidaSoporte_(m, fotos) { return { id: m.id, de: m.de, deNombre: m.deNombre, esAdmin: esAdm_(m), texto: m.texto, fecha: m.fecha, foto: fotos[m.de] || '' }; }

// Colaborador: su propia conversación. Admin: la conversación del colaborador indicado.
function api_soporte(token, hilo) {
  const u = auth_(token);
  const h = u.rol === 'admin' ? String(hilo || '') : u.id;
  if (!h) throw new Error('SOPORTE_HILO');
  const fotos = {}; usuarios_().forEach(x => fotos[x.id] = x.foto || '');
  const lista = soporteMsgs_().filter(m => m.hilo === h).slice(-200).map(m => salidaSoporte_(m, fotos));
  soporteMarcar_(u.rol === 'admin' ? 'SOP_A_' + h : 'SOP_U_' + u.id);
  return lista;
}

// Admin: lista de conversaciones con mensajes sin leer.
function api_soporteHilos(token) {
  auth_(token, true);
  const us = {}; usuarios_().forEach(x => us[x.id] = x);
  const hilos = {}, leidos = {};
  soporteMsgs_().forEach(m => {
    const h = hilos[m.hilo] || (hilos[m.hilo] = { hilo: m.hilo, ultimo: '', ultimoTexto: '', noLeidos: 0 });
    if (leidos[m.hilo] === undefined) leidos[m.hilo] = soporteLeido_('SOP_A_' + m.hilo);
    h.ultimo = m.fecha; h.ultimoTexto = String(m.texto).slice(0, 120); h.ultimoAdmin = esAdm_(m);
    if (!esAdm_(m) && m.fecha > leidos[m.hilo]) h.noLeidos++;
  });
  return Object.values(hilos).map(h => { const x = us[h.hilo] || {}; return Object.assign(h, { nombre: x.nombre || x.usuario || h.hilo, usuario: x.usuario || '', foto: x.foto || '' }); })
    .sort((a, b) => String(b.ultimo).localeCompare(String(a.ultimo)));
}

function api_soporteEnviar(token, texto, hilo) {
  const u = auth_(token);
  const txt = String(texto || '').trim();
  if (!txt || txt.length > 2000) throw new Error('SOPORTE_TEXTO');
  let h = u.id;
  if (u.rol === 'admin') {
    h = String(hilo || '');
    const dest = usuarios_().find(x => x.id === h);
    if (!dest || dest.rol === 'admin') throw new Error('SOPORTE_HILO');
  }
  const m = { id: 's' + Date.now() + aleatorio_(4), hilo: h, de: u.id, deNombre: u.nombre || u.usuario, esAdmin: u.rol === 'admin', texto: txt, fecha: new Date().toISOString() };
  conLock_(() => agregarFilas_(hoja_('Soporte', COLS_S), [filaDe_(m, COLS_S)]));
  soporteMarcar_(u.rol === 'admin' ? 'SOP_A_' + h : 'SOP_U_' + u.id);
  registrar_(u, 'soporte', '', u.rol === 'admin' ? 'resp → ' + h : '');
  return Object.assign(salidaSoporte_(m, {}), { foto: u.foto || '' });
}

// Contador para el botón flotante.
function api_soporteNoLeidos(token) {
  const u = auth_(token);
  const msgs = soporteMsgs_();
  if (u.rol !== 'admin') {
    const leido = soporteLeido_('SOP_U_' + u.id);
    return msgs.filter(m => m.hilo === u.id && esAdm_(m) && m.fecha > leido).length;
  }
  const leidos = {};
  return msgs.filter(m => !esAdm_(m) && m.fecha > (leidos[m.hilo] !== undefined ? leidos[m.hilo] : (leidos[m.hilo] = soporteLeido_('SOP_A_' + m.hilo)))).length;
}


// ---------- Tomar pedidos (cada colaborador elige los suyos) ----------
function maxToma_() { return Math.max(1, Math.min(200, Number(props().getProperty('MAX_TOMA')) || 20)); }

// Marca los pedidos elegidos a nombre del colaborador. Nadie más los puede tomar ni armar.
// Devuelve los tomados ordenados por urgencia (límite de despacho), listos para imprimir.
function api_tomar(token, ids) {
  const u = auth_(token);
  if (!u.permisos.acciones.tomar) throw new Error('SIN_PERMISO');
  const pedidos = {}; (ids || []).slice(0, 300).forEach(id => pedidos[String(id)] = 1);
  return conLock_(() => {
    const paqs = paquetesPara_(u).paquetes;
    const tabla = leerTabla_('Estados', COLS_E);
    const nombres = {}; usuarios_().forEach(x => nombres[x.id] = x.nombre || x.usuario);
    const visibles = {}; paqs.forEach(p => visibles[p.id] = p);
    const max = maxToma_();
    const activos = tabla.filter(e => e.asignado === u.id && e.estado !== 'despachado' && e.estado !== 'controlado' && visibles[e.id]).length;
    let cupo = u.rol === 'admin' ? Infinity : max - activos;
    const tomados = [], ocupados = [], sinCupo = [], ahora = new Date().toISOString();
    paqs.filter(p => pedidos[p.id]).forEach(p => {
      if (['despachado', 'controlado'].indexOf(p.deposito.estado) >= 0) return;
      let e = tabla.find(x => x.id === p.id);
      if (e && e.asignado && e.asignado !== u.id) { ocupados.push({ id: p.id, nombre: nombres[e.asignado] || '' }); return; }
      if (e && e.asignado === u.id) { tomados.push(p.id); return; }
      if (cupo <= 0) { sinCupo.push(p.id); return; }
      if (!e) { e = Object.assign(vacioEstado_(p.id), { limite: p.envio.limiteDespacho || '', logistica: p.envio.logistica, unidades: p.unidades }); tabla.push(e); }
      e.asignado = u.id; e.actualizado = ahora;
      guardarFila_('Estados', COLS_E, e);
      cupo--; tomados.push(p.id);
    });
    if (tomados.length) registrar_(u, 'tomar', tomados.slice(0, 50).join(','), String(tomados.length));
    return { tomados, ocupados, sinCupo, max };
  });
}

// Suelta pedidos propios que todavía no se conferieron (el admin puede soltar cualquiera).
function api_soltar(token, ids) {
  const u = auth_(token);
  const pedidos = {}; (ids || []).slice(0, 300).forEach(id => pedidos[String(id)] = 1);
  return conLock_(() => {
    const sueltos = [];
    leerTabla_('Estados', COLS_E).forEach(e => {
      if (!pedidos[e.id] || !e.asignado) return;
      if (e.asignado !== u.id && u.rol !== 'admin') return;
      if (['despachado', 'controlado'].indexOf(e.estado) >= 0) return;
      e.asignado = ''; e.actualizado = new Date().toISOString();
      guardarFila_('Estados', COLS_E, e); sueltos.push(e.id);
    });
    if (sueltos.length) registrar_(u, 'soltar', sueltos.slice(0, 50).join(','), String(sueltos.length));
    return { sueltos };
  });
}

function api_ajustes(token) { auth_(token, true); return { maxToma: maxToma_() }; }
function api_guardarAjustes(token, a) {
  const adm = auth_(token, true);
  const n = Math.round(Number(a && a.maxToma));
  if (!(n >= 1 && n <= 200)) throw new Error('AJUSTE');
  props().setProperty('MAX_TOMA', String(n));
  registrar_(adm, 'ajustes', '', 'maxToma=' + n);
  return { maxToma: n };
}

// ---------- Registro permanente de lo preparado (para informes) ----------
const COLS_P = ['clave', 'fecha', 'paquete', 'venta', 'pack', 'linea', 'cliente', 'contaML', 'ordenEcom', 'sku', 'producto', 'variacion', 'cantidad', 'logistica', 'limite', 'armadoPor', 'armadoEn', 'conferidoPor', 'conferidoEn', 'origen'];
function filasPreparado_(p, e, nombres) {
  return p.lineas.map(l => ({
    clave: p.id + '|' + l.id, fecha: p.fecha, paquete: p.id, venta: l.venta, pack: p.packId || '', linea: l.id,
    cliente: (p.comprador && p.comprador.nombre) || p.envio.destinatario || '', contaML: (p.comprador && p.comprador.nick) || '',
    ordenEcom: (p.ecom && p.ecom.orden) || '', sku: l.sku || '', producto: l.titulo || '', variacion: (l.variacion || []).map(a => a.n + ': ' + a.v).join(' · '),
    cantidad: l.cantidad, logistica: p.envio.logistica || '', limite: p.envio.limiteDespacho || '',
    armadoPor: nombres[e.armadoPor] || e.armadoPor || '', armadoEn: e.armadoEn || '', conferidoPor: nombres[e.conferidoPor] || e.conferidoPor || '', conferidoEn: e.conferidoEn || '', origen: p.origen || 'ml'
  }));
}
function registrarPreparado_(d, p, e) {
  try {
    const nombres = {}; usuarios_().forEach(x => nombres[x.id] = x.nombre || x.usuario);
    // p viene filtrado por permisos del usuario: tomo los datos completos del pedido
    const full = armarPaquetes_(d).find(x => x.id === p.id) || p;
    agregarFilas_(hoja_('Preparados', COLS_P), filasPreparado_(full, e, nombres).map(f => filaDe_(f, COLS_P)));
  } catch (err) { console.error('registrarPreparado_', err); }
}

// Informe para Excel: líneas preparadas (conferidas) entre dos fechas (YYYY-MM-DD, hora de Brasil).
function api_informe(token, desde, hasta) {
  const u = auth_(token);
  if (!u.permisos.acciones.exportar) throw new Error('SIN_PERMISO');
  const re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(desde) || !re.test(hasta) || desde > hasta) throw new Error('FECHAS');
  const dia = iso => iso ? Utilities.formatDate(new Date(iso), TZ, 'yyyy-MM-dd') : '';
  const enRango = iso => { const x = dia(iso); return x && x >= desde && x <= hasta; };
  const filas = {};
  leerTabla_('Preparados', COLS_P, 50000).forEach(f => { if (enRango(f.conferidoEn)) filas[f.clave] = f; });
  // pedidos conferidos antes de existir el registro y que siguen en la caché de Mercado Livre
  const d = leerDatos_();
  const est = {}; leerTabla_('Estados', COLS_E).forEach(e => est[e.id] = e);
  const nombres = {}; usuarios_().forEach(x => nombres[x.id] = x.nombre || x.usuario);
  armarPaquetes_(d).forEach(p => {
    const e = est[p.id];
    if (!e || !e.conferidoEn || !enRango(e.conferidoEn)) return;
    filasPreparado_(p, e, nombres).forEach(f => { if (!filas[f.clave]) filas[f.clave] = f; });
  });
  const verCliente = u.permisos.acciones.verComprador;
  const salida = Object.values(filas).map(f => {
    const e = est[f.paquete] || {};
    const o = {}; COLS_P.forEach(c => o[c] = f[c] === undefined ? '' : f[c]);
    o.cantidad = Number(o.cantidad) || 0;
    o.estado = e.estado || 'controlado';
    o.despachadoEn = e.despachadoEn || '';
    o.despachadoPor = nombres[e.despachadoPor] || e.despachadoPor || '';
    if (!verCliente) { o.cliente = ''; o.contaML = ''; }
    return o;
  }).sort((a, b) => String(a.conferidoEn).localeCompare(String(b.conferidoEn)));
  registrar_(u, 'informe', '', desde + ' → ' + hasta + ' (' + salida.length + ')');
  return { desde, hasta, filas: salida, cuenta: (d.cuenta && d.cuenta.nickname) || '' };
}

// ---------- Ecom (EcomExperts): credenciales, solo admin ----------
// La clave nunca vuelve al navegador: solo se informa si está guardada.
function api_ecomConfig(token) {
  auth_(token, true);
  const p = props();
  return { tieneKey: !!p.getProperty('ECOM_API_KEY'), usuario: p.getProperty('ECOM_USUARIO') || '', guardada: p.getProperty('ECOM_GUARDADA') || '' };
}
function api_ecomGuardar(token, datos) {
  const adm = auth_(token, true);
  const p = props();
  const key = String((datos && datos.key) || '').trim();
  const usuario = String((datos && datos.usuario) || '').trim().slice(0, 120);
  if (key && (key.length < 4 || key.length > 4000 || /[\r\n]/.test(key))) throw new Error('ECOM_KEY');
  if (key) { p.setProperty('ECOM_API_KEY', key); p.setProperty('ECOM_GUARDADA', new Date().toISOString()); }
  if (datos && 'usuario' in datos) p.setProperty('ECOM_USUARIO', usuario);
  p.deleteProperty('ECOM_COOKIE');
  registrar_(adm, 'ecom_config', '', key ? 'clave actualizada' : 'datos');
  return api_ecomConfig(token);
}
function api_ecomBorrar(token) {
  const adm = auth_(token, true);
  ['ECOM_API_KEY', 'ECOM_GUARDADA'].forEach(k => props().deleteProperty(k));
  registrar_(adm, 'ecom_config', '', 'clave borrada');
  return api_ecomConfig(token);
}

// ---------- Ecom (EcomExperts) · conexión ----------
// Login con el usuario operador (email + contraseña) → cookie CAKEPHP (vence todos los días 00:06 UTC).
const ECOM_API = 'https://api.ecomexperts.com';
function ecomCookie_(forzar) {
  const p = props();
  const guardada = p.getProperty('ECOM_COOKIE'), vence = Number(p.getProperty('ECOM_COOKIE_VENCE') || 0);
  if (!forzar && guardada && Date.now() < vence) return guardada;
  const email = p.getProperty('ECOM_USUARIO'), clave = p.getProperty('ECOM_API_KEY');
  if (!email || !clave) throw new Error('ECOM_SIN_CONFIG');
  const r = UrlFetchApp.fetch(ECOM_API + '/users/users/doLogin.json', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, followRedirects: false,
    payload: JSON.stringify({ User: { email_address: email, password: clave } })
  });
  const h = r.getAllHeaders();
  let sc = h['Set-Cookie'] || h['set-cookie'] || [];
  if (!Array.isArray(sc)) sc = [sc];
  const cakes = sc.map(c => /CAKEPHP=([^;]+)/.exec(String(c))).filter(Boolean).map(m => m[1]).filter(v => v && v !== 'deleted');
  if (!cakes.length) throw new Error('ECOM_LOGIN ' + r.getResponseCode());
  const cookie = cakes[cakes.length - 1];
  // vence a las 00:06 UTC del día siguiente; renovamos un poco antes
  const v = new Date(); v.setUTCHours(24, 0, 0, 0);
  p.setProperty('ECOM_COOKIE', cookie); p.setProperty('ECOM_COOKIE_VENCE', String(v.getTime()));
  return cookie;
}
function ecomGQL_(query, variables) {
  for (let intento = 0; intento < 2; intento++) {
    const r = UrlFetchApp.fetch(ECOM_API + '/graphql', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Cookie: 'CAKEPHP=' + ecomCookie_(intento > 0) },
      payload: JSON.stringify({ query, variables: variables || {} })
    });
    const code = r.getResponseCode();
    let j = {}; try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) {}
    const noAuth = code === 401 || code === 403 || (j.errors && /auth|login|sesi|permis/i.test(JSON.stringify(j.errors)));
    if (noAuth && intento === 0) continue;
    if (code >= 300) throw new Error('ECOM_ERROR ' + code);
    if (j.errors && !j.data) throw new Error('ECOM_ERROR ' + String((j.errors[0] && j.errors[0].message) || '').slice(0, 160));
    return j.data;
  }
  throw new Error('ECOM_LOGIN');
}
// Botón "Probar conexión" (admin): login + cuántas órdenes pagadas hay. No devuelve datos de clientes.
function api_ecomProbar(token) {
  const adm = auth_(token, true);
  props().deleteProperty('ECOM_COOKIE');
  try {
    const me = ecomGQL_('query Me { mtClients { me { id } } }');
    const ord = ecomGQL_('query { orders { find(filters: [{ filter: "payment", values: ["paid"] }]) { data { id } } } }');
    registrar_(adm, 'ecom_prueba', '', 'ok');
    return { ok: true, cliente: me && me.mtClients && me.mtClients.me && me.mtClients.me.id, pagadas: ((ord.orders.find.data || []).length) };
  } catch (e) {
    registrar_(adm, 'ecom_prueba', '', 'error');
    return { ok: false, error: String(e.message).slice(0, 200) };
  }
}
// Diagnóstico para el desarrollador (se corre desde el editor): solo nombres de campos y filtros, sin datos de clientes.
function ecomDiagnostico() {
  const campos = n => { try { const d = ecomGQL_('query($n:String!){ __type(name:$n){ fields { name type { name kind ofType { name kind } } } } }', { n }); return (d.__type && d.__type.fields || []).map(f => f.name + ':' + (f.type.name || (f.type.ofType && f.type.ofType.name) || f.type.kind)); } catch (e) { return 'error ' + e.message; } };
  const raiz = ecomGQL_('{ __schema { queryType { name fields { name type { name } } } } }');
  Logger.log('RAIZ ' + JSON.stringify(raiz.__schema.queryType.fields.map(f => f.name + ':' + f.type.name)));
  const tOrders = (raiz.__schema.queryType.fields.find(f => f.name === 'orders') || {}).type || {};
  Logger.log('ORDERS ' + JSON.stringify(campos(tOrders.name)));
  const fs = ecomGQL_('query { orders { findSettings { filters { id name multi options { id name } } } } }');
  Logger.log('FILTROS ' + JSON.stringify(fs.orders.findSettings.filters.map(f => ({ id: f.id, name: f.name, op: (f.options || []).slice(0, 12).map(o => o.id + '=' + o.name) }))));
  ['Order', 'MtOrder', 'OrderList', 'Contact', 'PageInfo', 'Account'].forEach(n => Logger.log(n + ' ' + JSON.stringify(campos(n))));
}



// ---------- Ecom (EcomExperts) · pedidos y preguntas ----------
const ECOM_CAMPOS = 'id created owner ownerId customOrderId status paymentStatus shippingStatus account { id userName channel } productWarehouse { title typeFull } ' +
  'contact { firstName lastName email phone docNumber addressCity addressState zipCode adress } ' +
  'shipping { mode status subStatus shippingTag receiverName receiverPhone trackingNumber contactAddress { streetName streetNumber addressLine neighborhood city state zipCode comment } } ' +
  'orderLists { id quantity title unitPrice variant { sku variantAttributes { name options } } product { sku title thumbnail } }';
const ECOM_CAMPOS_MIN = 'id created owner ownerId customOrderId status paymentStatus shippingStatus account { id userName channel } productWarehouse { title typeFull } orderLists { id quantity title unitPrice product { sku title } }';
function ecomConfigurado_() { const p = props(); return !!(p.getProperty('ECOM_USUARIO') && p.getProperty('ECOM_API_KEY')); }
function ecomSync_(d) {
  if (!ecomConfigurado_()) { d.ecom = null; return; }
  const filtros = '[{ filter: "payment", values: ["paid"] }, { filter: "shipping", values: ["not_shipped","pending","handling","ready_to_ship"] }]';
  const traer = campos => {
    const lista = [];
    for (let page = 1; page <= 20; page++) {
      const r = ecomGQL_('query($p:Int){ orders { find(page: $p, filters: ' + filtros + ') { data { ' + campos + ' } pageInfo { nextPage } } } }', { p: page });
      const f = r.orders.find;
      (f.data || []).forEach(o => lista.push(o));
      if (!f.pageInfo || !f.pageInfo.nextPage) break;
    }
    return lista;
  };
  let lista = traer(ECOM_CAMPOS);
  if (lista.some(o => !o)) lista = traer(ECOM_CAMPOS_MIN); // algún campo falló: versión mínima
  d.ecom = { ordenes: lista.filter(Boolean).map(ecomRecortar_), t: new Date().toISOString(), error: null };
  // Preguntas de Mercado Livre sin responder (vía Ecom) mientras no haya API directa de ML
  if (!tokensML_()) {
    try {
      const q = ecomGQL_('query { mlQuestions { find(filters: [{ filter: "status", values: ["unanswered"] }]) { data { id text mlCreated chAccount { username } mlItem { title thumbnail permalink } mlUser { nickname } } } } }');
      d.preguntas = (q.mlQuestions.find.data || []).filter(Boolean).map(x => ({
        id: 'EQ' + x.id, texto: x.text || '', item: '', fecha: ecomFecha_(x.mlCreated), de: (x.mlUser && x.mlUser.nickname) || '',
        titulo: (x.mlItem && x.mlItem.title) || '', foto: (x.mlItem && x.mlItem.thumbnail) || '', link: (x.mlItem && x.mlItem.permalink) || '', cuenta: (x.chAccount && x.chAccount.username) || ''
      }));
    } catch (e) { console.error('preguntas ecom', e); }
  }
}
// Ecom devuelve "2026-12-18 09:58:41" en hora UTC-3
function ecomFecha_(t) { if (!t) return null; const s = String(t); return /T/.test(s) ? s : s.replace(' ', 'T') + '-03:00'; }
function ecomRecortar_(o) {
  const ac = o.account || {}, c = o.contact || {}, sh = o.shipping || {}, ad = sh.contactAddress || {};
  const canal = String(ac.channel || '').toLowerCase();
  const origen = canal === 'mercadolibre' || /^Ml/.test(o.owner || '') ? 'ml' : (o.owner === 'ChChannelOrder' || /woo|nube|shop|web/.test(canal) ? 'web' : 'otro');
  return {
    id: String(o.id), orden: String(o.customOrderId || o.id), origen, owner: o.owner || '', ownerId: o.ownerId ? String(o.ownerId) : '', fecha: ecomFecha_(o.created),
    pago: o.paymentStatus || '', estadoEnvio: (sh.status || o.shippingStatus || ''), subestado: sh.subStatus || '', modo: sh.mode || '', seguimiento: sh.trackingNumber || '',
    cuenta: ac.userName || '', full: !!(o.productWarehouse && o.productWarehouse.typeFull), deposito: (o.productWarehouse && o.productWarehouse.title) || '',
    cliente: { nombre: [c.firstName, c.lastName].filter(Boolean).join(' '), doc: c.docNumber || '', email: c.email || '', tel: c.phone || '', ciudad: c.addressCity || '', uf: c.addressState || '', cep: c.zipCode || '', direccion: c.adress || '' },
    envio: { nombre: sh.receiverName || '', tel: sh.receiverPhone || '', calle: ad.streetName || ad.addressLine || '', numero: ad.streetNumber || '', comp: ad.comment || '', barrio: ad.neighborhood || '', ciudad: ad.city || '', uf: ad.state || '', cep: ad.zipCode || '' },
    lineas: (o.orderLists || []).filter(l => l && Number(l.quantity) > 0 && Number(l.unitPrice) >= 0).map((l, i) => {
      const v = l.variant || {}, pr = l.product || {};
      return { id: String(l.id || i), titulo: l.title || pr.title || '', sku: v.sku || pr.sku || '', cantidad: Number(l.quantity) || 0, precio: Number(l.unitPrice) || 0, foto: pr.thumbnail || '', variacion: (v.variantAttributes || []).filter(a => a && a.name).map(a => ({ n: a.name, v: a.options })) };
    })
  };
}
function datosEcom_(e) { return { id: e.id, orden: e.orden, origen: e.origen, pago: e.pago, estadoEnvio: e.estadoEnvio, cuenta: e.cuenta, deposito: e.deposito, cliente: e.cliente, fecha: e.fecha }; }
// Suma los pedidos de Ecom a la lista y cruza los de ML (API directa) con su orden de Ecom.
function unirEcom_(d, paqsML) {
  const ec = (d.ecom && d.ecom.ordenes) || [];
  if (!ec.length) return paqsML;
  const porML = {};
  ec.forEach(e => { if (e.origen === 'ml' && e.ownerId) porML[e.ownerId] = e; });
  const usados = {};
  paqsML.forEach(p => {
    const e = porML[p.id] || p.ventas.map(v => porML[v]).find(Boolean) || porML[String(p.envio.id)];
    if (e) { p.ecom = datosEcom_(e); usados[e.id] = 1; }
  });
  const conML = !!tokensML_();
  const extra = ec.filter(e => !usados[e.id] && !e.full && !(conML && e.origen === 'ml') && e.lineas.length).map(e => {
    const n = e.cliente.nombre || e.envio.nombre;
    const lineas = e.lineas.map((l, i) => ({ id: 'E' + e.id + '-' + i, venta: e.orden, itemId: '', titulo: l.titulo, sku: l.sku, variacion: l.variacion, atributos: [], cantidad: l.cantidad, precio: l.precio, foto: l.foto }));
    return {
      id: 'E' + e.id, packId: null, ventas: [e.origen === 'ml' && e.ownerId ? e.ownerId : e.orden], fecha: e.fecha, origen: e.origen, ecom: datosEcom_(e),
      comprador: { nick: e.origen === 'ml' ? e.cuenta : '', nombre: n },
      envio: {
        id: '', estado: e.estadoEnvio, subestado: e.subestado, logistica: e.origen === 'ml' ? 'ecom_ml' : 'web', metodo: e.modo === 'me2' ? 'Mercado Envios' : (e.modo || ''), seguimiento: e.seguimiento,
        limiteDespacho: null, entregaEstimada: null, despachadoML: null,
        destinatario: e.envio.nombre || n, telefono: e.envio.tel || e.cliente.tel, direccion: e.envio.calle || e.cliente.direccion, numero: e.envio.numero, complemento: e.envio.comp,
        barrio: e.envio.barrio, ciudad: e.envio.ciudad || e.cliente.ciudad, uf: e.envio.uf || e.cliente.uf, cep: e.envio.cep || e.cliente.cep
      },
      lineas, unidades: lineas.reduce((a, l) => a + l.cantidad, 0), total: lineas.reduce((a, l) => a + l.cantidad * l.precio, 0), moneda: 'BRL', notas: []
    };
  });
  return paqsML.concat(extra).sort((a, b) => String(a.envio.limiteDespacho || a.fecha).localeCompare(String(b.envio.limiteDespacho || b.fecha)));
}

// Revisión rápida (se corre desde el editor): sincroniza y cuenta pedidos por origen. Sin datos personales.
function revisarEcom() {
  const r = sincronizar_();
  const d = leerDatos_(), ps = armarPaquetes_(d), cuenta = {};
  ps.forEach(p => { cuenta[p.origen] = (cuenta[p.origen] || 0) + 1; });
  Logger.log('sync=' + JSON.stringify(r) + ' ecom=' + JSON.stringify(d.ecom ? { t: d.ecom.t, error: d.ecom.error, ordenes: d.ecom.ordenes.length } : null));
  Logger.log('pedidos en Mofie por origen: ' + JSON.stringify(cuenta) + ' · preguntas: ' + (d.preguntas || []).length);
  Logger.log('ejemplo: ' + JSON.stringify(ps.slice(0, 2).map(p => ({ id: p.id, origen: p.origen, ordenEcom: p.ecom && p.ecom.orden, lineas: p.lineas.length, sku: p.lineas[0] && p.lineas[0].sku, conCliente: !!(p.ecom && p.ecom.cliente && p.ecom.cliente.nombre) }))));
}
