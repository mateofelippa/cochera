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
const TIPO_TXT = { hora: 'Por hora', dia: 'Por día', mes: 'Por mes' };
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
    monto: Number(r[5]) || 0, nombre: String(r[9]), telTxt: String(r[11]),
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
function doGet(e) {
  if (e && e.parameter && 'panel' in e.parameter) return panel_();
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

// Calcula entrada y salida desde lo que eligió la persona. Lo usan la página pública y el panel del dueño.
function intervalo_(b, ahora) {
  const hoy = ahora.slice(0, 10), fecha = String(b.fecha || '');
  if (!fechaReal(fecha)) return { error: 'Fecha inválida.' };
  if (fecha < hoy) return { error: 'Esa fecha ya pasó.' };
  if (aMs(fecha) > aMs(hoy) + LIMITES.diasAnticipacion * 864e5) return { error: `Se puede reservar hasta ${LIMITES.diasAnticipacion} días antes.` };
  let inicio, fin, n;
  if (b.tipo === 'hora') {
    const h = Math.floor(Number(b.hora)); n = Math.floor(Number(b.horas));
    if (!(h >= 0 && h <= 23 && n >= 1 && n <= 24)) return { error: 'Horario inválido.' };
    inicio = `${fecha} ${pad(h)}:00`; fin = deMs(aMs(inicio) + n * 3600e3);
    if (aMs(inicio) + 3600e3 <= aMs(ahora)) return { error: 'Ese horario ya pasó.' };
  } else if (b.tipo === 'dia') {
    const hasta = String(b.fechaFin || fecha);
    if (!fechaReal(hasta) || hasta < fecha) return { error: 'Fechas inválidas.' };
    inicio = `${fecha} 00:00`; fin = deMs(aMs(`${hasta} 00:00`) + 864e5);
    n = Math.round((aMs(fin) - aMs(inicio)) / 864e5);
    if (n > 90) return { error: 'Para más de 90 días usá el alquiler por mes.' };
  } else if (b.tipo === 'mes') {
    n = Math.floor(Number(b.meses));
    if (!(n >= 1 && n <= 12)) return { error: 'Cantidad de meses inválida.' };
    inicio = `${fecha} 00:00`; fin = sumarMeses(inicio, n);
  } else return { error: 'Tipo de alquiler inválido.' };
  return { inicio, fin, n };
}

function nuevoCodigo_(lista) {
  const usados = new Set(lista.map(r => r.codigo));
  let codigo; do { codigo = 'C-' + Math.floor(1000 + Math.random() * 9000); } while (usados.has(codigo));
  return codigo;
}

// el apóstrofo obliga a Sheets a guardarlo como texto (sin convertir fechas ni perder ceros del DNI/teléfono)
const tx = s => (s === '' || String(s).startsWith("'")) ? s : "'" + s;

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

  const ahora = ahoraTxt();
  const iv = intervalo_(b, ahora);
  if (iv.error) return json({ ok: false, error: iv.error });
  const { inicio, fin, n } = iv;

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
    const codigo = nuevoCodigo_(lista);
    const vence = deMs(aMs(ahora) + cfg.horasRetencion * 3600e3);
    const tipoTxt = TIPO_TXT[b.tipo];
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

/* ---------------- panel del dueño ----------------
 * Se abre desde una implementación aparte con acceso "Solo yo": Google pide iniciar sesión
 * y solo deja pasar al dueño. Además cada función vuelve a comprobar que sea el dueño.
 */

function esDueno_() {
  const activo = Session.getActiveUser().getEmail();
  return !!activo && activo === Session.getEffectiveUser().getEmail();
}
function soloDueno_() { if (!esDueno_()) throw new Error('Solo el dueño puede usar el panel.'); }

function panel_() {
  if (!esDueno_()) return HtmlService.createHtmlOutput(
    '<p style="font:16px sans-serif;margin:24px">Este panel solo lo puede abrir el dueño, desde su link privado.</p>').setTitle('Panel de la cochera');
  return HtmlService.createHtmlOutput(PANEL_HTML).setTitle('Panel de la cochera')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function panelDatos() {
  soloDueno_();
  const ahora = ahoraTxt();
  const proximas = leerReservas().filter(r => activa(r, ahora) && r.fin > ahora)
    .sort((a, b) => a.inicio < b.inicio ? -1 : 1)
    .map(r => ({ codigo: r.codigo, estado: r.estado, tipo: r.tipo, inicio: r.inicio, fin: r.fin, vence: r.vence,
      nombre: r.nombre, tel: r.telTxt, patente: r.patente, monto: r.monto }));
  return { ahora, proximas, planilla: SpreadsheetApp.getActive().getUrl() };
}

function panelReservar(b) {
  soloDueno_();
  b = b || {};
  const ahora = ahoraTxt();
  const iv = intervalo_(b, ahora);
  if (iv.error) return { ok: false, error: iv.error };
  const cfg = leerConfig(), p = calcular(b.tipo, iv.n, cfg, leerEscala());
  const sinCargo = b.sinCargo !== false;
  const estado = b.estado === 'pendiente' ? 'pendiente' : 'confirmada';
  const nombre = limpiar(b.nombre) || 'Uso propio (dueño)';
  const monto = sinCargo ? 0 : p.total;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'Hay otra reserva en curso. Probá de nuevo.' };
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_RES);
    const lista = leerReservas();
    const choque = lista.find(r => activa(r, ahora) && r.inicio < iv.fin && r.fin > iv.inicio);
    if (choque) return { ok: false, error: `Se superpone con la reserva ${choque.codigo} (${choque.nombre}, ${choque.estado}). Cancelala primero si querés esas fechas.` };
    const codigo = nuevoCodigo_(lista);
    const vence = estado === 'pendiente' ? deMs(aMs(ahora) + cfg.horasRetencion * 3600e3) : '';
    sh.appendRow([codigo, estado, TIPO_TXT[b.tipo], tx(iv.inicio), tx(iv.fin), monto,
      sinCargo ? 'Cargada por el dueño, sin cargo' : `${p.detalle} (cargada por el dueño)`, tx(vence), tx(ahora),
      nombre, '', tx(limpiar(b.tel, 30)), '', limpiar(b.patente, 15).toUpperCase(), '', '', limpiar(b.notas, 400)]);
    SpreadsheetApp.flush();
    return { ok: true, codigo, estado, inicio: iv.inicio, fin: iv.fin, monto };
  } finally {
    lock.releaseLock();
  }
}

function panelEstado(codigo, estado) {
  soloDueno_();
  if (['confirmada', 'cancelada'].indexOf(estado) < 0) return { ok: false, error: 'Estado inválido.' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'Probá de nuevo en unos segundos.' };
  try {
    const r = leerReservas().find(x => x.codigo === String(codigo));
    if (!r) return { ok: false, error: 'No encontré esa reserva.' };
    SpreadsheetApp.getActive().getSheetByName(HOJA_RES).getRange(r.fila, 2).setValue(estado);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

const PANEL_HTML = `<!doctype html><html lang="es"><head><meta charset="utf-8">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Barlow:wght@400;500;600&family=Barlow+Semi+Condensed:wght@600;700&display=swap">
<style>
:root{--bg:#eef1f5;--s:#fff;--s2:#f4f6f9;--line:#d8dde5;--fg:#152030;--mu:#5a6575;--ac:#1c5cc0;--acs:#e2ebf9;--warn:#9a5b00;--warns:#fdefd3;--ok:#18733f;--oks:#dcf2e4;--bad:#b0232b;--bads:#fae2e3;color-scheme:light}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.4 Barlow,system-ui,sans-serif}
.wrap{max-width:1040px;margin:0 auto;padding:12px}
header{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:baseline;gap:4px 10px;margin:2px 2px 12px}
h1,h2{font-family:"Barlow Semi Condensed",system-ui,sans-serif;margin:0}h1{font-size:22px}h2{font-size:18px;margin-bottom:10px}
header a{color:var(--ac);font-weight:500}
.grid{display:grid;gap:12px}@media(min-width:820px){.grid{grid-template-columns:minmax(0,1fr) minmax(0,1fr);align-items:start}}
.card{background:var(--s);border:1px solid var(--line);border-radius:8px;padding:14px}
.seg{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:6px;margin-bottom:10px}
.seg button{font:inherit;font-weight:600;padding:8px;border:1px solid var(--line);border-radius:6px;background:var(--s2);color:var(--fg);cursor:pointer}
.seg button[aria-pressed=true]{background:var(--acs);border-color:var(--ac);color:var(--ac)}
.row{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:0 10px}@media(max-width:380px){.row{grid-template-columns:minmax(0,1fr)}}
label.f{display:flex;flex-direction:column;gap:3px;font-size:13px;color:var(--mu);margin-bottom:10px;min-width:0}
label.f input,label.f select,label.f textarea{font:inherit;color:var(--fg);padding:7px 8px;border:1px solid var(--line);border-radius:6px;background:var(--s);width:100%;min-width:0}
textarea{min-height:56px;resize:vertical}
.opts{display:flex;flex-wrap:wrap;gap:6px 16px;margin:2px 0 10px}.opts label{display:flex;gap:6px;align-items:center}
.btn{font:inherit;font-weight:600;border-radius:6px;padding:9px 14px;border:1px solid var(--line);background:var(--s);color:var(--fg);cursor:pointer}
.btn.pri{background:var(--ac);border-color:var(--ac);color:#fff;width:100%}.btn:disabled{opacity:.5;cursor:default}
.btn.sm{padding:4px 10px;font-size:13px}
.msg{border-radius:6px;padding:8px 10px;margin-top:10px}.msg.ok{background:var(--oks);color:var(--ok)}.msg.err{background:var(--bads);color:var(--bad)}
.hint{color:var(--mu);font-size:13px}
.btn.sm.danger{background:var(--bads);border-color:var(--bad);color:var(--bad)}
.item{border-top:1px solid var(--line);padding:9px 0;display:grid;grid-template-columns:minmax(0,1fr) auto;gap:4px 10px}.item:first-child{border-top:0}
.item .t{font-weight:600}.item .d{color:var(--mu);font-size:13px}.item .acts{display:flex;gap:6px;align-items:start}
.pill{display:inline-block;border-radius:99px;padding:0 8px;font-size:12px;font-weight:600;margin-left:6px}
.pill.confirmada{background:var(--oks);color:var(--ok)}.pill.pendiente{background:var(--warns);color:var(--warn)}
[hidden]{display:none!important}
</style></head><body><div class="wrap">
<header><h1>Panel de la cochera</h1><a id="planilla" target="_blank" rel="noopener noreferrer" hidden>Abrir planilla</a></header>
<div class="grid">
<section class="card">
  <h2>Reservar o bloquear fechas</h2>
  <div class="seg" id="seg"><button type="button" data-t="hora">Por hora</button><button type="button" data-t="dia" aria-pressed="true">Por día</button><button type="button" data-t="mes">Por mes</button></div>
  <div class="row">
    <label class="f"><span id="l-desde">Desde</span><input type="date" id="desde"></label>
    <label class="f" id="w-hasta">Hasta (inclusive)<input type="date" id="hasta"></label>
    <label class="f" id="w-hora" hidden>Hora de entrada<select id="hora"></select></label>
    <label class="f" id="w-meses" hidden>Meses<input type="number" id="meses" min="1" max="12" value="1"></label>
  </div>
  <label class="f" id="w-horas" hidden>Cantidad de horas<input type="number" id="horas" min="1" max="24" value="2"></label>
  <div class="row">
    <label class="f">Para quién<input id="nombre" maxlength="120" placeholder="Uso propio"></label>
    <label class="f">Teléfono<input id="tel" maxlength="30" type="tel"></label>
  </div>
  <div class="row">
    <label class="f">Patente<input id="patente" maxlength="15"></label>
    <label class="f">Notas<input id="notas" maxlength="400"></label>
  </div>
  <div class="opts">
    <label><input type="radio" name="estado" value="confirmada" checked>Confirmada</label>
    <label><input type="radio" name="estado" value="pendiente">Pendiente de pago</label>
    <label><input type="checkbox" id="sincargo" checked>Sin cargo</label>
  </div>
  <button class="btn pri" id="reservar" type="button">Reservar</button>
  <div id="res"></div>
  <p class="hint">Tus reservas no tienen límites ni pasan por el pago. En la página pública esas fechas se ven ocupadas.</p>
</section>
<section class="card">
  <h2>Próximas reservas</h2>
  <div id="lista-msg"></div>
  <div id="lista" class="hint">Cargando…</div>
</section>
</div></div>
<script>
var tipo = 'dia';
function $(id){ return document.getElementById(id); }
function money(n){ return new Intl.NumberFormat('es-AR',{style:'currency',currency:'ARS',maximumFractionDigits:0}).format(n||0); }
function aFecha(s){ var p = String(s).split(/[- :]/); return new Date(+p[0], p[1]-1, +p[2], +(p[3]||0), +(p[4]||0)); }
function dia(d){ return d.toLocaleDateString('es-AR',{weekday:'short',day:'numeric',month:'short'}); }
function hhmm(d){ return ('0'+d.getHours()).slice(-2) + ':' + ('0'+d.getMinutes()).slice(-2); }
function rango(r){
  var a = aFecha(r.inicio), b = aFecha(r.fin);
  if (r.tipo === 'Por hora') return dia(a) + ', ' + hhmm(a) + ' a ' + (a.toDateString() === b.toDateString() ? '' : dia(b) + ', ') + hhmm(b);
  var u = new Date(b.getFullYear(), b.getMonth(), b.getDate() - 1);
  return a.toDateString() === u.toDateString() ? dia(a) : 'del ' + dia(a) + ' al ' + dia(u);
}
function hoyTxt(){ var d = new Date(); return d.getFullYear() + '-' + ('0'+(d.getMonth()+1)).slice(-2) + '-' + ('0'+d.getDate()).slice(-2); }
function mostrar(){
  document.querySelectorAll('#seg button').forEach(function(b){ b.setAttribute('aria-pressed', String(b.dataset.t === tipo)); });
  $('w-hasta').hidden = tipo !== 'dia'; $('w-hora').hidden = tipo !== 'hora'; $('w-horas').hidden = tipo !== 'hora'; $('w-meses').hidden = tipo !== 'mes';
  $('l-desde').textContent = tipo === 'hora' ? 'Día' : 'Desde';
}
function aviso(el, txt, ok){ el.innerHTML = ''; var d = document.createElement('div'); d.className = 'msg ' + (ok ? 'ok' : 'err'); d.textContent = txt; el.appendChild(d); }
function cargar(){
  google.script.run.withSuccessHandler(function(r){
    if (r.planilla){ $('planilla').href = r.planilla; $('planilla').hidden = false; }
    var L = $('lista'); L.innerHTML = ''; L.className = '';
    if (!r.proximas.length){ L.className = 'hint'; L.textContent = 'No hay reservas próximas.'; return; }
    r.proximas.forEach(function(x){
      var it = document.createElement('div'); it.className = 'item';
      var info = document.createElement('div');
      var t = document.createElement('div'); t.className = 't'; t.textContent = x.codigo + ' · ' + rango(x);
      var p = document.createElement('span'); p.className = 'pill ' + x.estado; p.textContent = x.estado; t.appendChild(p);
      var d = document.createElement('div'); d.className = 'd';
      d.textContent = [x.tipo, x.nombre, x.patente, x.tel, x.monto ? money(x.monto) : 'sin cargo', x.estado === 'pendiente' && x.vence ? 'paga hasta ' + x.vence.slice(5) : ''].filter(Boolean).join(' · ');
      info.appendChild(t); info.appendChild(d); it.appendChild(info);
      var acts = document.createElement('div'); acts.className = 'acts';
      if (x.estado === 'pendiente') acts.appendChild(boton('Confirmar', function(){ estado(x.codigo, 'confirmada'); }));
      // Google bloquea confirm() en estas páginas: se confirma con un segundo toque
      acts.appendChild(boton('Cancelar', function(){
        if (this.dataset.seguro){ this.disabled = true; estado(x.codigo, 'cancelada'); return; }
        this.dataset.seguro = '1'; this.textContent = '¿Seguro? Tocá de nuevo'; this.className = 'btn sm danger';
        var b = this; setTimeout(function(){ if (!b.disabled){ delete b.dataset.seguro; b.textContent = 'Cancelar'; b.className = 'btn sm'; } }, 4000);
      }));
      it.appendChild(acts); L.appendChild(it);
    });
  }).withFailureHandler(function(e){ aviso($('lista'), e.message, false); }).panelDatos();
}
function boton(txt, fn){ var b = document.createElement('button'); b.type = 'button'; b.className = 'btn sm'; b.textContent = txt; b.onclick = fn; return b; }
function estado(codigo, est){
  var M = $('lista-msg');
  google.script.run.withSuccessHandler(function(r){
    if (!r.ok) aviso(M, r.error, false); else aviso(M, 'Reserva ' + codigo + (est === 'cancelada' ? ' cancelada: las fechas quedaron libres.' : ' confirmada.'), true);
    cargar();
  }).withFailureHandler(function(e){ aviso(M, e.message, false); cargar(); }).panelEstado(codigo, est);
}
$('seg').onclick = function(e){ var b = e.target.closest('button[data-t]'); if (!b) return; tipo = b.dataset.t; mostrar(); };
$('reservar').onclick = function(){
  var btn = this, out = $('res');
  var body = { tipo: tipo, fecha: $('desde').value, fechaFin: $('hasta').value || $('desde').value, hora: +$('hora').value, horas: +$('horas').value,
    meses: +$('meses').value, nombre: $('nombre').value, tel: $('tel').value, patente: $('patente').value, notas: $('notas').value,
    estado: document.querySelector('input[name=estado]:checked').value, sinCargo: $('sincargo').checked };
  if (!body.fecha){ aviso(out, 'Elegí la fecha.', false); return; }
  btn.disabled = true; btn.textContent = 'Reservando…';
  google.script.run.withSuccessHandler(function(r){
    btn.disabled = false; btn.textContent = 'Reservar';
    if (!r.ok){ aviso(out, r.error, false); return; }
    aviso(out, 'Listo: ' + r.codigo + ', ' + rango({tipo: tipo === 'hora' ? 'Por hora' : '', inicio: r.inicio, fin: r.fin}) + ' (' + r.estado + (r.monto ? ', ' + money(r.monto) : ', sin cargo') + ').', true);
    cargar();
  }).withFailureHandler(function(e){ btn.disabled = false; btn.textContent = 'Reservar'; aviso(out, e.message, false); }).panelReservar(body);
};
(function(){
  var h = $('hora'); for (var i = 0; i < 24; i++){ var o = document.createElement('option'); o.value = i; o.textContent = ('0'+i).slice(-2) + ':00'; h.appendChild(o); }
  h.value = 9; $('desde').min = $('hasta').min = $('desde').value = hoyTxt();
  $('desde').onchange = function(){ if (!$('hasta').value || $('hasta').value < this.value) $('hasta').value = this.value; $('hasta').min = this.value; };
  $('hasta').value = $('desde').value;
  mostrar(); cargar();
})();
</script></body></html>`;
