/**
 * Catálogo CPT · Seguimiento de pagos de honorarios médicos
 * Grupo Saint Luke's Hospitals · Capital Humano
 *
 * Web App independiente del Apps Script del catálogo. Guarda los registros en la
 * pestaña PAGOS_HONORARIOS de la hoja de cálculo donde se crea este script.
 *
 * Instalación:
 *  1. Crea (o abre) una hoja de Google Sheets → Extensiones → Apps Script.
 *  2. Pega este archivo completo y guarda.
 *  3. Cambia CLAVE_INICIAL por la clave que usará el equipo y ejecuta configurar() una vez
 *     (autoriza los permisos). La clave queda en Propiedades del script → CLAVE_PAGOS.
 *  4. Implementar → Nueva implementación → Aplicación web.
 *     Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 *  5. Copia la URL que termina en /exec y pégala en PAGOS_API_URL dentro de index.html.
 *
 * No cambies el orden de las columnas de la pestaña PAGOS_HONORARIOS.
 */

const HOJA = 'PAGOS_HONORARIOS';
const CLAVE_INICIAL = 'cambia-esta-clave';
const COLS = ['id','caso','creado','actualizado','creado_por','fecha_cirugia','paciente','expediente','medico','rol','cpt','descripcion','aseguradora','autorizacion','calculado','importe','estatus','factura','fecha_factura','fecha_pago','metodo','referencia','notas','historial'];

function configurar(){
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CLAVE_PAGOS')) props.setProperty('CLAVE_PAGOS', CLAVE_INICIAL);
  hoja_();
  Logger.log('Listo. Hoja ' + HOJA + ' creada. Clave actual: ' + props.getProperty('CLAVE_PAGOS'));
}

function doGet(){
  return salida_({ ok: true, servicio: 'Pagos de honorarios · Catálogo CPT' });
}

function doPost(e){
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return salida_({ ok: false, error: 'Solicitud inválida' }); }
  const clave = PropertiesService.getScriptProperties().getProperty('CLAVE_PAGOS');
  if (clave && p.clave !== clave) return salida_({ ok: false, code: 'clave', error: 'Clave de acceso incorrecta' });
  const action = String(p.action || 'listar');
  const lock = LockService.getScriptLock();
  try {
    if (action !== 'listar') lock.waitLock(20000);
    let list = leer_();
    if (action !== 'listar'){ list = aplicarPagos(list, action, p); escribir_(list); }
    return salida_({ ok: true, registros: list, servidor: new Date().toISOString() });
  } catch (err) {
    return salida_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function salida_(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hoja_(){
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Crea el script desde la hoja de cálculo o agrega la propiedad SHEET_ID');
  let sh = ss.getSheetByName(HOJA);
  if (!sh){
    sh = ss.insertSheet(HOJA);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#0B3553').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    formato_(sh, sh.getMaxRows() - 1);
  }
  return sh;
}

function formato_(sh, n){
  if (n < 1) return;
  sh.getRange(2, 1, n, COLS.length).setNumberFormat('@');
  ['calculado','importe'].forEach(k => sh.getRange(2, COLS.indexOf(k) + 1, n, 1).setNumberFormat('#,##0.00'));
}

function leer_(){
  const sh = hoja_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const vals = sh.getRange(2, 1, n, COLS.length).getValues();
  const tz = Session.getScriptTimeZone();
  return vals.filter(r => r[0]).map(r => {
    const o = {};
    COLS.forEach((k, i) => {
      let v = r[i];
      if (v instanceof Date) v = /^(creado|actualizado)$/.test(k) ? v.toISOString() : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      if (k === 'historial'){ try { v = v ? JSON.parse(v) : []; } catch (e) { v = []; } }
      else if (k === 'importe' || k === 'calculado') v = v === '' ? '' : Number(v);
      else v = String(v);
      o[k] = v;
    });
    return o;
  });
}

function escribir_(list){
  const sh = hoja_();
  const prev = Math.max(sh.getLastRow() - 1, 0);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  const rows = list.map(o => COLS.map(k => k === 'historial' ? JSON.stringify(o.historial || []) : (o[k] === undefined || o[k] === null ? '' : o[k])));
  if (rows.length){
    formato_(sh, rows.length);
    sh.getRange(2, 1, rows.length, COLS.length).setValues(rows);
  }
  if (prev > rows.length) sh.getRange(2 + rows.length, 1, prev - rows.length, COLS.length).clearContent();
}

// ---------------------------------------------------------------------------
// Lógica compartida (navegador en modo local y Apps Script): aplica una acción a la lista de registros.
const PAGO_CAMPOS = ['fecha_cirugia','paciente','expediente','medico','rol','cpt','descripcion','aseguradora','autorizacion','calculado','importe','estatus','factura','fecha_factura','fecha_pago','metodo','referencia','notas'];
const ESTATUS_LBL = { pendiente:'Pendiente de factura', factura:'Factura recibida', autorizado:'Autorizado para pago', pagado:'Pagado', cancelado:'Cancelado' };
function aplicarPagos(list, action, p){
  const now = new Date().toISOString();
  const u = String(p.usuario || '').trim().slice(0, 80);
  const lbl = e => ESTATUS_LBL[e] || e;
  const limpia = r => {
    const o = {};
    PAGO_CAMPOS.forEach(k => {
      if (r[k] === undefined) return;
      if (k === 'importe' || k === 'calculado'){
        const n = Number(r[k]);
        o[k] = (r[k] === '' || r[k] === null || !isFinite(n)) ? '' : Math.round(n * 100) / 100;
      } else o[k] = String(r[k] === null ? '' : r[k]).trim().slice(0, k === 'notas' ? 1000 : 200);
    });
    if (o.estatus !== undefined && !ESTATUS_LBL[o.estatus]) o.estatus = 'pendiente';
    return o;
  };
  const hist = (r, n) => { const h = Array.isArray(r.historial) ? r.historial.slice() : []; h.push({ f: now, u: u, e: r.estatus, n: n }); return h; };
  if (action === 'guardar'){
    let caso = null;
    (p.registros || []).forEach(r => {
      const i = r.id ? list.findIndex(x => x.id === r.id) : -1;
      const c = limpia(r);
      if (i >= 0){
        const old = list[i];
        const nuevo = Object.assign({}, old, c, { actualizado: now });
        if (nuevo.estatus === 'pagado' && !nuevo.fecha_pago) nuevo.fecha_pago = now.slice(0, 10);
        nuevo.historial = hist(nuevo, old.estatus !== nuevo.estatus ? lbl(old.estatus) + ' → ' + lbl(nuevo.estatus) : 'Datos editados');
        list[i] = nuevo;
      } else {
        if (!caso) caso = siguienteCaso(list);
        const nuevo = Object.assign({ estatus: 'pendiente' }, c, {
          id: 'P' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7),
          caso: caso, creado: now, actualizado: now, creado_por: u
        });
        nuevo.historial = hist(nuevo, 'Registro creado');
        list.push(nuevo);
      }
    });
  } else if (action === 'estatus'){
    const ids = new Set(p.ids || []);
    const est = ESTATUS_LBL[p.estatus] ? p.estatus : null;
    if (!est) throw new Error('Estatus inválido');
    list = list.map(r => {
      if (!ids.has(r.id)) return r;
      const n = Object.assign({}, r, { estatus: est, actualizado: now });
      ['fecha_pago','metodo','referencia'].forEach(k => { if (p[k]) n[k] = String(p[k]).trim().slice(0, 200); });
      if (est === 'pagado' && !n.fecha_pago) n.fecha_pago = now.slice(0, 10);
      n.historial = hist(n, (r.estatus !== est ? lbl(r.estatus) + ' → ' + lbl(est) : 'Actualizado') + ' (en lote)');
      return n;
    });
  } else if (action === 'eliminar'){
    const ids = new Set(p.ids || []);
    list = list.filter(r => !ids.has(r.id));
  } else if (action !== 'listar') throw new Error('Acción desconocida');
  return list;
}
function siguienteCaso(list){
  let max = 0;
  list.forEach(r => { const m = /^HON-(\d+)$/.exec(String(r.caso || '')); if (m) max = Math.max(max, Number(m[1])); });
  return 'HON-' + String(max + 1).padStart(5, '0');
}
