/**
 * Cochera: backend en Google Apps Script.
 * La planilla es el panel del dueño:
 *   - "Reservas": una fila por reserva. Cambiá "Estado" a confirmada / cancelada.
 *   - "Config": precios, link de Mercado Pago, alias, WhatsApp, etc.
 *   - "Escala por día": precio por día según la cantidad de días.
 * Menú "Cochera" > "Ficha para portería" arma el texto para el encargado.
 *
 * Publicar: Implementar > Nueva implementación > Aplicación web,
 * Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 *
 * Seguridad:
 *  - @OnlyCurrentDoc: el script solo puede tocar ESTA planilla, no el resto de tu Drive.
 *  - La página pública nunca recibe datos personales: solo los horarios ocupados.
 *  - Límites contra reservas falsas: pocas pendientes por persona, tope general y freno por minuto.
 *
 * @OnlyCurrentDoc
 */

const TZ = 'America/Argentina/Buenos_Aires';
const HOJA_RES = 'Reservas';
const HOJA_CFG = 'Config';
const HOJA_ESC = 'Escala por día';
const COLS = ['Código', 'Estado', 'Tipo', 'Entrada', 'Salida', 'Monto', 'Detalle', 'Paga hasta', 'Creada',
  'Nombre', 'DNI', 'Teléfono', 'Email', 'Patente', 'Vehículo', 'Color', 'Notas'];
const ESTADOS = ['pendiente', 'confirmada', 'cancelada', 'vencida'];
const CFG_DEFAULT = [
  ['nombre', 'Cochera', 'Nombre que se ve en la página'],
  ['direccion', '', 'Dirección que se ve en la página'],
  ['precioHora', 1500, '$ por hora'],
  ['topeDiario', 'SI', 'SI = por hora nunca se cobra más que un día'],
  ['precioMes', 120000, '$ por mes'],
  ['mpLink', '', 'Link de pago de Mercado Pago (empieza con https://)'],
  ['alias', '', 'Alias para transferir'],
  ['cbu', '', 'CBU o CVU'],
  ['titular', '', 'Titular de la cuenta'],
  ['whatsapp', '', 'Tu WhatsApp con código de país, sin + ni espacios. Ej.: 5491122334455'],
  ['horasRetencion', 24, 'Horas que tiene el inquilino para pagar antes de que se liberen las fechas'],
  ['porteria', '', 'Indicaciones de ingreso que ve el inquilino al reservar'],
  ['avisarPorMail', 'SI', 'SI = te llega un mail con cada reserva nueva'],
];
const ESCALA_DEFAULT = [[1, 9000], [4, 8000], [8, 7000], [15, 6000]];
const LIMITES = {
  pendientesPorPersona: 2,   // reservas sin pagar a la vez con el mismo DNI, teléfono o patente
  pendientesTotales: 15,     // reservas sin pagar a la vez en toda la cochera
  reservasPor10Min: 8,       // freno general ante envíos masivos
  diasAnticipacion: 365,     // hasta cuándo se puede reservar
  tamanoPedido: 4000,        // caracteres máximos del pedido
};

/* ---------------- menú y preparación ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Cochera')
    .addItem('Ficha para portería (fila elegida)', 'fichaPorteria')
    .addItem('Preparar planilla', 'setup')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  let res = ss.getSheetByName(HOJA_RES) || ss.insertSheet(HOJA_RES, 0);
  if (res.getLastRow() === 0) {
    res.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#e2ebf9');
    res.setFrozenRows(1);
  }
  res.getRange(2, 1, res.getMaxRows() - 1, COLS.length).setNumberFormat('@');
  res.getRange(2, 6, res.getMaxRows() - 1, 1).setNumberFormat('$ #,##0');
  const estado = res.getRange(2, 2, res.getMaxRows() - 1, 1);
  estado.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).build());
  const colores = { pendiente: '#fdefd3', confirmada: '#dcf2e4', cancelada: '#eeeeee', vencida: '#eeeeee' };
  res.setConditionalFormatRules(Object.keys(colores).map(k =>
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(colores[k]).setRanges([estado]).build()));
  res.setColumnWidths(1, COLS.length, 110);

  let cfg = ss.getSheetByName(HOJA_CFG) || ss.insertSheet(HOJA_CFG);
  if (cfg.getLastRow() === 0) {
    cfg.getRange(1, 1, 1, 3).setValues([['Clave', 'Valor', 'Para qué sirve']]).setFontWeight('bold').setBackground('#e2ebf9');
    cfg.getRange(2, 1, CFG_DEFAULT.length, 3).setValues(CFG_DEFAULT);
    cfg.getRange(2, 2, CFG_DEFAULT.length, 1).setNumberFormat('@');
    cfg.setFrozenRows(1);
    cfg.setColumnWidth(1, 130); cfg.setColumnWidth(2, 260); cfg.setColumnWidth(3, 420);
  }

  let esc = ss.getSheetByName(HOJA_ESC) || ss.insertSheet(HOJA_ESC);
  if (esc.getLastRow() === 0) {
    esc.getRange(1, 1, 1, 2).setValues([['Desde (días)', '$ por día']]).setFontWeight('bold').setBackground('#e2ebf9');
    esc.getRange(2, 1, ESCALA_DEFAULT.length, 2).setValues(ESCALA_DEFAULT);
    esc.setFrozenRows(1);
    esc.getRange('D1').setValue('Cada fila vale desde esa cantidad de días en adelante. Ej.: 4 días o más se cobran a $8.000 cada día.');
  }

  ['Hoja 1', 'Sheet1', 'Hoja1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
}

/* ---------------- lectura ---------------- */

function leerConfig() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_CFG);
  const out = {};
  CFG_DEFAULT.forEach(([k, v]) => out[k] = v);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([k, v]) => { if (k) out[String(k).trim()] = v; });
  }
  ['precioHora', 'precioMes', 'horasRetencion'].forEach(k => out[k] = Number(String(out[k]).replace(/[^\d.]/g, '')) || 0);
  if (!out.horasRetencion) out.horasRetencion = 24;
  ['topeDiario', 'avisarPorMail'].forEach(k => out[k] = /^(si|sí|true|1)$/i.test(String(out[k]).trim()));
  ['nombre', 'direccion', 'mpLink', 'alias', 'cbu', 'titular', 'whatsapp', 'porteria'].forEach(k => out[k] = String(out[k] || '').trim());
  if (!/^https:\/\//.test(out.mpLink)) out.mpLink = '';
  out.whatsapp = out.whatsapp.replace(/\D/g, '');
  return out;
}

function leerEscala() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_ESC);
  if (!sh || sh.getLastRow() < 2) return ESCALA_DEFAULT;
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(([d, p]) => [Number(d), Number(String(p).replace(/[^\d.]/g, ''))])
    .filter(([d, p]) => d >= 1 && p > 0)
    .sort((a, b) => a[0] - b[0]);
}

function leerReservas() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_RES);
  if (!sh || sh.getLastRow() < 2) return [];
  // getValues: Sheets puede convertir "2027-03-15 03:00" en fecha; normFecha lo vuelve a texto comparable
  return sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues().map((r, i) => ({
    fila: i + 2, codigo: String(r[0]).trim(), estado: String(r[1]).trim().toLowerCase(), tipo: String(r[2]),
    inicio: normFecha(r[3]), fin: normFecha(r[4]), vence: normFecha(r[7]),
    dni: soloDigitos(r[10]), tel: soloDigitos(r[11]), patente: normPatente(r[13]),
  })).filter(r => r.codigo);
}

function normFecha(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  const m = String(v).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})[ T]+(\d{1,2}):(\d{2})/);
  const p = x => ('0' + x).slice(-2);
  return m ? `${m[1]}-${p(m[2])}-${p(m[3])} ${p(m[4])}:${m[5]}` : String(v).trim();
}

const soloDigitos = v => String(v == null ? '' : v).replace(/\D/g, '');
const normPatente = v => String(v == null ? '' : v).toUpperCase().replace(/[^A-Z0-9]/g, '');
function fechaReal(s) { // "2027-02-31" no existe: se rechaza
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(aMs(s));
  return deMs(+d).slice(0, 10) === s;
}

const activa = (r, ahora) => r.estado === 'confirmada' || (r.estado === 'pendiente' && r.vence > ahora);

/* ---------------- fechas (texto "yyyy-MM-dd HH:mm", hora de Argentina) ---------------- */

const pad = n => String(n).padStart(2, '0');
const ahoraTxt = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
function aMs(s) { const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/); if (!m) return NaN; return Date.UTC(+m[1], m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0)); }
function deMs(ms) { const d = new Date(ms); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`; }
function sumarMeses(s, n) {
  const d = new Date(aMs(s)); const y = d.getUTCFullYear(), m = d.getUTCMonth() + n;
  const ultimo = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return deMs(Date.UTC(y, m, Math.min(d.getUTCDate(), ultimo)));
}

/* ---------------- precio ---------------- */

function tarifaDia(n, escala) {
  let t = escala.length ? escala[0][1] : 0;
  escala.forEach(([d, p]) => { if (n >= d) t = p; });
  return t;
}
function calcular(tipo, n, cfg, escala) {
  if (tipo === 'hora') {
    const base = n * cfg.precioHora, tope = tarifaDia(1, escala);
    if (cfg.topeDiario && tope > 0 && base > tope) return { total: tope, detalle: `${n} h (tope de un día)` };
    return { total: base, detalle: `${n} h × $${cfg.precioHora}` };
  }
  if (tipo === 'dia') { const t = tarifaDia(n, escala); return { total: n * t, detalle: `${n} días × $${t}` }; }
  return { total: n * cfg.precioMes, detalle: `${n} ${n === 1 ? 'mes' : 'meses'} × $${cfg.precioMes}` };
}

/* ---------------- API ---------------- */

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Nunca devolver el detalle de un error interno a la página pública.
function doGet() {
  try { return estado_(); } catch (err) { console.error(err); return json({ ok: false, error: 'No se pudo leer la disponibilidad.' }); }
}
function doPost(e) {
  try { return reservar_(e); } catch (err) { console.error(err); return json({ ok: false, error: 'No se pudo guardar la reserva. Probá de nuevo.' }); }
}

function estado_() {
  const cfg = leerConfig(), ahora = ahoraTxt();
  const pub = {};
  ['nombre', 'direccion', 'precioHora', 'topeDiario', 'precioMes', 'mpLink', 'alias', 'cbu', 'titular', 'whatsapp', 'horasRetencion', 'porteria']
    .forEach(k => pub[k] = cfg[k]);
  const ocupados = leerReservas().filter(r => activa(r, ahora)).map(r => ({ inicio: r.inicio, fin: r.fin, estado: r.estado }));
  return json({ ok: true, ahora, config: pub, escala: leerEscala(), ocupados });
}

function limpiar(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 120);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function reservar_(e) {
  const crudo = e && e.postData && e.postData.contents || '';
  if (!crudo || crudo.length > LIMITES.tamanoPedido) return json({ ok: false, error: 'Pedido inválido.' });
  let b;
  try { b = JSON.parse(crudo); } catch (err) { return json({ ok: false, error: 'Pedido inválido.' }); }
  if (!b || typeof b !== 'object' || Array.isArray(b)) return json({ ok: false, error: 'Pedido inválido.' });
  if (b.web) return json({ ok: false, error: 'Pedido inválido.' }); // trampa para bots

  const d = b.datos || {};
  const datos = {
    nombre: limpiar(d.nombre), dni: limpiar(d.dni, 20), tel: limpiar(d.tel, 30), email: limpiar(d.email),
    patente: limpiar(d.patente, 15).toUpperCase(), vehiculo: limpiar(d.vehiculo), color: limpiar(d.color, 40), notas: limpiar(d.notas, 400),
  };
  for (const k of ['nombre', 'dni', 'tel', 'patente', 'vehiculo']) if (!datos[k]) return json({ ok: false, error: 'Faltan datos para portería.' });
  if (!/^\d{6,10}$/.test(soloDigitos(datos.dni)) || /[^\d .\-]/.test(datos.dni)) return json({ ok: false, error: 'Revisá el DNI: solo números.' });
  if (!/^\+?[\d\s().\-]{8,30}$/.test(datos.tel.replace(/^'/, '')) || soloDigitos(datos.tel).length < 8) return json({ ok: false, error: 'Revisá el teléfono.' });
  if (datos.email && !/^[^\s@<>"']+@[^\s@<>"']+\.[a-z]{2,}$/i.test(datos.email)) return json({ ok: false, error: 'Revisá el email.' });
  if (!/^[A-Z0-9]{5,10}$/.test(normPatente(datos.patente)) || /[^A-Z0-9 \-]/.test(datos.patente)) return json({ ok: false, error: 'Revisá la patente: solo letras y números.' });
  if (b.acepto !== true) return json({ ok: false, error: 'Falta aceptar que la reserva queda pendiente hasta el pago.' });

  const fecha = String(b.fecha || '');
  if (!fechaReal(fecha)) return json({ ok: false, error: 'Fecha inválida.' });
  const ahora = ahoraTxt(), hoy = ahora.slice(0, 10);
  if (aMs(fecha) > aMs(hoy) + LIMITES.diasAnticipacion * 864e5) return json({ ok: false, error: `Se puede reservar hasta ${LIMITES.diasAnticipacion} días antes.` });
  let inicio, fin, n;
  if (b.tipo === 'hora') {
    const h = Math.floor(Number(b.hora)); n = Math.floor(Number(b.horas));
    if (!(h >= 0 && h <= 23 && n >= 1 && n <= 24)) return json({ ok: false, error: 'Horario inválido.' });
    inicio = `${fecha} ${pad(h)}:00`; fin = deMs(aMs(inicio) + n * 3600e3);
    if (aMs(inicio) + 3600e3 <= aMs(ahora)) return json({ ok: false, error: 'Ese horario ya pasó.' });
  } else if (b.tipo === 'dia') {
    const hasta = String(b.fechaFin || fecha);
    if (!fechaReal(hasta) || hasta < fecha) return json({ ok: false, error: 'Fechas inválidas.' });
    inicio = `${fecha} 00:00`; fin = deMs(aMs(`${hasta} 00:00`) + 864e5);
    n = Math.round((aMs(fin) - aMs(inicio)) / 864e5);
    if (n > 90) return json({ ok: false, error: 'Para más de 90 días usá el alquiler por mes.' });
  } else if (b.tipo === 'mes') {
    n = Math.floor(Number(b.meses));
    if (!(n >= 1 && n <= 12)) return json({ ok: false, error: 'Cantidad de meses inválida.' });
    inicio = `${fecha} 00:00`; fin = sumarMeses(inicio, n);
  } else return json({ ok: false, error: 'Tipo de alquiler inválido.' });
  if (fecha < hoy) return json({ ok: false, error: 'Esa fecha ya pasó.' });

  const cfg = leerConfig(), escala = leerEscala();
  const p = calcular(b.tipo, n, cfg, escala);
  if (!(p.total > 0)) return json({ ok: false, error: 'El dueño todavía no cargó el precio de este tipo de alquiler.' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ ok: false, error: 'Hay otra reserva en curso. Probá de nuevo en unos segundos.' });
  let fila;
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_RES);
    const lista = leerReservas();
    lista.filter(r => r.estado === 'pendiente' && r.vence && r.vence <= ahora)
      .forEach(r => sh.getRange(r.fila, 2).setValue('vencida'));
    const choque = lista.find(r => activa(r, ahora) && r.inicio < fin && r.fin > inicio);
    if (choque) return json({ ok: false, error: 'Esas fechas se acaban de ocupar. Elegí otras.', choque: true });

    // límites contra reservas falsas que bloqueen el calendario
    const pendientes = lista.filter(r => r.estado === 'pendiente' && r.vence > ahora);
    const dni = soloDigitos(datos.dni), tel = soloDigitos(datos.tel), pat = normPatente(datos.patente);
    const mias = pendientes.filter(r => r.dni === dni || r.tel === tel || r.patente === pat).length;
    if (mias >= LIMITES.pendientesPorPersona)
      return json({ ok: false, error: `Ya tenés ${mias} reservas sin pagar. Pagá o esperá a que venzan antes de hacer otra.` });
    if (pendientes.length >= LIMITES.pendientesTotales)
      return json({ ok: false, error: 'Hay demasiadas reservas sin pagar. Escribile al dueño por WhatsApp.' });
    const cache = CacheService.getScriptCache(), clave = 'res_' + Math.floor(Date.now() / 6e5);
    const recientes = Number(cache.get(clave) || 0);
    if (recientes >= LIMITES.reservasPor10Min) return json({ ok: false, error: 'Hay muchas reservas en este momento. Probá de nuevo en unos minutos.' });
    cache.put(clave, String(recientes + 1), 900);
    const usados = new Set(lista.map(r => r.codigo));
    let codigo; do { codigo = 'C-' + Math.floor(1000 + Math.random() * 9000); } while (usados.has(codigo));
    const vence = deMs(aMs(ahora) + cfg.horasRetencion * 3600e3);
    const tipoTxt = { hora: 'Por hora', dia: 'Por día', mes: 'Por mes' }[b.tipo];
    // el apóstrofo obliga a Sheets a guardarlo como texto (sin convertir fechas ni perder ceros del DNI/teléfono)
    const tx = s => (s === '' || String(s).startsWith("'")) ? s : "'" + s;
    fila = [codigo, 'pendiente', tipoTxt, tx(inicio), tx(fin), p.total, p.detalle, tx(vence), tx(ahora),
      datos.nombre, tx(datos.dni), tx(datos.tel), datos.email, datos.patente, datos.vehiculo, datos.color, datos.notas];
    sh.appendRow(fila);
    SpreadsheetApp.flush();
    var resp = { ok: true, codigo, tipo: b.tipo, inicio, fin, monto: p.total, detalle: p.detalle, vence };
  } finally {
    lock.releaseLock();
  }

  if (cfg.avisarPorMail) {
    try {
      const ss = SpreadsheetApp.getActive();
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
        `Nueva reserva ${resp.codigo}: ${fila[2]} ${inicio} – $${p.total}`,
        `Reserva ${resp.codigo} (pendiente de pago)\n${fila[2]}: ${inicio} a ${fin}\nMonto: $${p.total} (${p.detalle})\nPaga hasta: ${resp.vence}\n\n` +
        `${datos.nombre} · DNI ${datos.dni} · Tel ${datos.tel}\n${datos.vehiculo} ${datos.color} · Patente ${datos.patente}\n${datos.notas}\n\n` +
        `Cuando te pague, cambiá el Estado a "confirmada" en la planilla:\n${ss.getUrl()}`);
    } catch (err) { /* el mail es opcional */ }
  }
  return json(resp);
}

/* ---------------- ficha para portería ---------------- */

function fichaPorteria() {
  const ss = SpreadsheetApp.getActive(), sh = ss.getActiveSheet(), ui = SpreadsheetApp.getUi();
  const fila = sh.getActiveRange().getRow();
  if (sh.getName() !== HOJA_RES || fila < 2) { ui.alert('Elegí una fila de la hoja "Reservas".'); return; }
  const r = sh.getRange(fila, 1, 1, COLS.length).getDisplayValues()[0];
  const cfg = leerConfig();
  const txt = `${cfg.nombre}${cfg.direccion ? ' – ' + cfg.direccion : ''}\nAutorización de ingreso ${r[0]}${r[1] !== 'confirmada' ? ' (' + r[1] + ')' : ''}\n` +
    `Desde: ${r[3]}\nHasta: ${r[4]}\nTitular: ${r[9]} (DNI ${r[10]})\nTeléfono: ${r[11]}\n` +
    `Vehículo: ${[r[14], r[15]].filter(String).join(', ')}\nPatente: ${r[13]}${r[16] ? '\nNotas: ' + r[16] : ''}`;
  const esc = s => s.replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  ui.showModalDialog(HtmlService.createHtmlOutput(
    `<textarea id="t" style="width:100%;height:200px;font:14px sans-serif">${esc(txt)}</textarea>` +
    `<p style="font:13px sans-serif">Seleccioná el texto, copialo y mandáselo al encargado.</p>` +
    `<script>document.getElementById('t').select()</script>`).setWidth(460).setHeight(300), 'Ficha para portería');
}
