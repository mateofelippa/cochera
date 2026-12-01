/* Pegá acá la URL de la aplicación web de Apps Script (termina en /exec). */
const API_URL = "https://script.google.com/macros/s/AKfycbyITW7DQeqMmgfYJNLb0IumP5WFMvHexTPlVSrZjJJ0hlvMg6rToWIe_ezoRZ8EtMTT/exec";

(() => {
"use strict";
if (window.top !== window.self) { document.body.textContent = "Abrí esta página directamente: " + location.href; return; }
const $ = s => document.querySelector(s);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const pad = n => String(n).padStart(2, "0");
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
const parse = s => { const [a, b="00:00"] = String(s).split(/[ T]/); const [y,m,d] = a.split("-").map(Number); const [h,mi] = b.split(":").map(Number); return new Date(y, m-1, d, h||0, mi||0); };
const day0 = d => new Date(d.getFullYear(), d.getMonth(), d.getDate());
const addDays = (d, n) => new Date(d.getFullYear(), d.getMonth(), d.getDate()+n, d.getHours(), d.getMinutes());
const addMonths = (d, n) => { const last = new Date(d.getFullYear(), d.getMonth()+n+1, 0).getDate(); return new Date(d.getFullYear(), d.getMonth()+n, Math.min(d.getDate(), last)); };
const money = n => new Intl.NumberFormat("es-AR", {style:"currency", currency:"ARS", maximumFractionDigits:0}).format(Math.round(n||0));
const fDay = d => d.toLocaleDateString("es-AR", {weekday:"short", day:"numeric", month:"short"});
const fDT = d => `${fDay(d)}, ${pad(d.getHours())}:${pad(d.getMinutes())}`;
const TIPO = {hora:"Por hora", dia:"Por día", mes:"Por mes"};
const DEMO = !/^https:\/\/script\.google\.com\//.test(API_URL);

const S = {
  loaded:false, error:"", cfg:{nombre:"Cochera", direccion:"", precioHora:1500, topeDiario:true, precioMes:120000, mpLink:"", alias:"", cbu:"", titular:"", whatsapp:"", horasRetencion:24, porteria:""},
  escala:[[1,9000],[4,8000],[8,7000],[15,6000]], ocupados:[],
  tipo:"dia", month:new Date(new Date().getFullYear(), new Date().getMonth(), 1),
  sel:{start:null, end:null}, horaIni:null, horas:2, meses:1, tried:false, busy:false, done:null
};

/* ---------- precios y disponibilidad ---------- */
const tarifaDia = n => { let t = S.escala.length ? S.escala[0][1] : 0; for (const [d,p] of S.escala) if (n >= d) t = p; return t; };
function interval(){
  const s = S.sel.start; if (!s) return null;
  if (S.tipo === "hora"){ if (S.horaIni == null) return null; const ini = new Date(s.getFullYear(), s.getMonth(), s.getDate(), S.horaIni); return {ini, fin:new Date(+ini + S.horas*3600e3)}; }
  if (S.tipo === "dia") return {ini:day0(s), fin:addDays(day0(S.sel.end || s), 1)};
  const ini = day0(s); return {ini, fin:addMonths(ini, S.meses)};
}
function pricing(iv){
  const c = S.cfg, lines = [], notes = []; let total = 0;
  if (S.tipo === "hora"){
    const base = S.horas * c.precioHora, tope = tarifaDia(1);
    lines.push({l:`${S.horas} ${S.horas===1?"hora":"horas"} × ${money(c.precioHora)}`, v:base}); total = base;
    if (c.topeDiario && tope > 0 && base > tope){ lines.push({l:"Tope de un día", v:tope-base, disc:true}); total = tope; notes.push("Se aplicó el tope: nunca pagás más que un día."); }
  } else if (S.tipo === "dia"){
    const n = Math.round((iv.fin - iv.ini) / 864e5), t = tarifaDia(n), t1 = tarifaDia(1);
    total = n * t;
    lines.push({l:`${n} ${n===1?"día":"días"} × ${money(t)}`, v:total});
    if (t < t1) notes.push(`Por reservar ${n} días pagás ${money(t)} por día en vez de ${money(t1)}. Ahorrás ${money((t1-t)*n)}.`);
    const next = S.escala.find(([d]) => d > n);
    if (next && next[0] - n <= 2) notes.push(`Desde ${next[0]} días el día baja a ${money(next[1])}.`);
    if (n >= 10 && c.precioMes > 0 && c.precioMes < total) notes.push(`Por mes te sale ${money(c.precioMes)}. Te conviene el alquiler mensual.`);
  } else { total = S.meses * c.precioMes; lines.push({l:`${S.meses} ${S.meses===1?"mes":"meses"} × ${money(c.precioMes)}`, v:total}); }
  return {lines, total, notes};
}
const busy = () => S.ocupados.map(o => ({ini:parse(o.inicio), fin:parse(o.fin), pend:o.estado === "pendiente"}));
const overlaps = iv => busy().filter(o => o.ini < iv.fin && o.fin > iv.ini);
function dayInfo(d){
  const a = day0(d), b = addDays(a, 1), hits = overlaps({ini:a, fin:b});
  if (!hits.length) return {st:"libre", pend:false};
  const segs = hits.map(o => [Math.max(+o.ini, +a), Math.min(+o.fin, +b)]).sort((x,y) => x[0]-y[0]);
  let cov = 0, cur = null;
  for (const [s,e] of segs){ if (!cur || s > cur[1]){ if (cur) cov += cur[1]-cur[0]; cur = [s,e]; } else cur[1] = Math.max(cur[1], e); }
  if (cur) cov += cur[1]-cur[0];
  return {st: cov >= b - a ? "ocupado" : "parcial", pend: hits.every(o => o.pend)};
}

/* ---------- render ---------- */
function renderHeader(){
  document.title = S.cfg.nombre && S.cfg.nombre !== "Cochera" ? `${S.cfg.nombre} · Reservas` : "Alquiler de Cochera";
  $("#t-nombre").textContent = S.cfg.nombre || "Cochera";
  $("#t-dir").textContent = S.cfg.direccion || "";
  $("#p-hora").textContent = money(S.cfg.precioHora) + " / hora";
  const min = S.escala.length ? Math.min(...S.escala.map(e => e[1])) : 0;
  $("#p-dia").textContent = (S.escala.length > 1 ? "desde " : "") + money(min) + " / día";
  $("#p-mes").textContent = money(S.cfg.precioMes) + " / mes";
  const b = [];
  if (DEMO) b.push(`<div class="banner warn">Vista previa: todavía no está conectada a la planilla, así que las reservas no se guardan.</div>`);
  if (S.error) b.push(`<div class="banner err">${esc(S.error)}</div>`);
  $("#banners").innerHTML = b.join("");
}
function renderSeg(){
  document.querySelectorAll("#seg button").forEach(btn => btn.setAttribute("aria-pressed", String(btn.dataset.t === S.tipo)));
  $("#sub-hora").hidden = S.tipo !== "hora"; $("#sub-mes").hidden = S.tipo !== "mes"; $("#sub-dia").hidden = S.tipo !== "dia";
  $("#cal-hint").textContent = !S.loaded ? "Cargando disponibilidad…" :
    S.tipo === "dia" ? (S.sel.start && !S.sel.end ? "Ahora tocá el último día (o el mismo día para uno solo)." : "Tocá el primer día y después el último.") :
    S.tipo === "hora" ? "Tocá el día y después la hora de entrada." : "Tocá el día en que empieza el alquiler.";
  const iv = interval(), n = iv && S.tipo === "dia" ? Math.round((iv.fin - iv.ini)/864e5) : 0;
  $("#scale").innerHTML = S.escala.map(([d,p], i) => {
    const hasta = S.escala[i+1] ? S.escala[i+1][0] - 1 : null;
    const on = n && n >= d && (hasta == null || n <= hasta);
    const lbl = hasta == null ? `${d} días o más` : d === hasta ? `${d} ${d===1?"día":"días"}` : `${d} a ${hasta} días`;
    return `<span class="${on?"on":""}">${esc(lbl)}: ${money(p)}/día</span>`;
  }).join("");
}
function renderCal(){
  const m = S.month, today = day0(new Date());
  $("#cal-title").textContent = m.toLocaleDateString("es-AR", {month:"long", year:"numeric"});
  $("#prev").disabled = m <= new Date(today.getFullYear(), today.getMonth(), 1);
  const iv = interval(), selA = S.sel.start ? day0(S.sel.start) : null;
  const selB = S.tipo === "dia" ? (S.sel.end ? day0(S.sel.end) : selA) : (iv && S.tipo === "mes" ? addDays(iv.fin, -1) : selA);
  const html = ["L","M","M","J","V","S","D"].map(w => `<div class="wd">${w}</div>`);
  for (let i = 0; i < (m.getDay()+6)%7; i++) html.push("<div></div>");
  const days = new Date(m.getFullYear(), m.getMonth()+1, 0).getDate();
  for (let n = 1; n <= days; n++){
    const d = new Date(m.getFullYear(), m.getMonth(), n), past = d < today;
    const info = past ? {st:"libre"} : dayInfo(d), cls = ["day"];
    if (!past){ if (info.st !== "libre") cls.push(info.st); if (info.pend) cls.push("pend"); }
    if (+d === +today) cls.push("today");
    if (selA && d >= selA && d <= selB) cls.push(+d === +selA || +d === +selB ? "edge" : "insel");
    const lbl = d.toLocaleDateString("es-AR", {weekday:"long", day:"numeric", month:"long"}) + (info.st === "ocupado" ? ", ocupado" : info.st === "parcial" ? ", algunas horas tomadas" : "");
    html.push(`<button type="button" class="${cls.join(" ")}" data-d="${ymd(d)}" ${past || info.st === "ocupado" ? "disabled" : ""} aria-label="${esc(lbl)}">${n}</button>`);
  }
  $("#cal").innerHTML = html.join("");
}
function renderHours(){
  if (S.tipo !== "hora") return;
  $("#h-cant").textContent = `${S.horas} h`;
  const s = S.sel.start;
  if (!s){ $("#hora-dia").textContent = "Primero elegí el día"; $("#hours").innerHTML = ""; return; }
  $("#hora-dia").textContent = `Entrada el ${fDay(s)}`;
  const out = [], now = Date.now();
  for (let h = 0; h < 24; h++){
    const a = new Date(s.getFullYear(), s.getMonth(), s.getDate(), h), hits = overlaps({ini:a, fin:new Date(+a + 3600e3)});
    const cls = ["hr"];
    if (hits.length){ cls.push("busy"); if (hits.every(o => o.pend)) cls.push("pend"); }
    if (S.horaIni != null && h >= S.horaIni && h < S.horaIni + S.horas) cls.push(h === S.horaIni ? "edge" : "insel");
    out.push(`<button type="button" class="${cls.join(" ")}" data-h="${h}" ${+a + 3600e3 <= now || hits.length ? "disabled" : ""} aria-label="${pad(h)}:00${hits.length ? " ocupado" : ""}">${pad(h)}</button>`);
  }
  $("#hours").innerHTML = out.join("");
}
const renderMes = () => { $("#m-cant").textContent = `${S.meses} ${S.meses === 1 ? "mes" : "meses"}`; };

const FIELDS = ["nombre","dni","tel","email","patente","color","vehiculo","notas"];
const REQUIRED = {nombre:"nombre", dni:"DNI", tel:"teléfono", patente:"patente", vehiculo:"marca y modelo"};
const formData = () => Object.fromEntries(FIELDS.map(k => [k, $("#f-"+k).value.trim()]));
function formErrors(show){
  const d = formData(), miss = Object.keys(REQUIRED).filter(k => !d[k]), ok = $("#f-acepto").checked;
  Object.keys(REQUIRED).forEach(k => $("#f-"+k).setAttribute("aria-invalid", String(show && !d[k])));
  $("#chk-wrap").classList.toggle("invalid", show && !ok);
  return {miss, ok};
}
function renderSummary(){
  const iv = interval(), kv = [["Tipo", TIPO[S.tipo]]], msgs = [];
  let canGo = false;
  if (iv){
    kv.push(["Entrada", S.tipo === "hora" ? fDT(iv.ini) : fDay(iv.ini)]);
    kv.push(["Salida", S.tipo === "hora" ? fDT(iv.fin) : `${fDay(addDays(iv.fin, -1))} (inclusive)`]);
    const p = pricing(iv);
    $("#calc").hidden = false;
    $("#calc").innerHTML = p.lines.map(x => `<div class="ln ${x.disc?"disc":""}"><span>${esc(x.l)}</span><span class="v">${x.v<0?"− ":""}${money(Math.abs(x.v))}</span></div>`).join("")
      + `<div class="tot"><span>Total a pagar</span><strong>${money(p.total)}</strong></div>`;
    p.notes.forEach(n => msgs.push(`<div class="msg note">${esc(n)}</div>`));
    const clash = overlaps(iv);
    if (S.tipo === "hora" && +iv.ini + 3600e3 <= Date.now()) msgs.push(`<div class="msg err">Ese horario ya pasó. Elegí otra hora.</div>`);
    else if (clash.length) msgs.push(`<div class="msg err">Se superpone con otra reserva (${esc(fDT(clash[0].ini))} a ${esc(fDT(clash[0].fin))}). Cambiá las fechas.</div>`);
    else canGo = p.total > 0;
    if (p.total <= 0) msgs.push(`<div class="msg warn">Todavía no hay precio cargado para este tipo de alquiler.</div>`);
  } else {
    $("#calc").hidden = true;
    msgs.push(`<div class="empty">Elegí ${S.tipo === "hora" ? "el día y la hora" : "las fechas"} en el calendario para ver el precio.</div>`);
  }
  if (S.tried){
    const fe = formErrors(true);
    if (fe.miss.length) msgs.push(`<div class="msg err">Faltan datos para portería: ${esc(fe.miss.map(k => REQUIRED[k]).join(", "))}.</div>`);
    if (!fe.ok) msgs.push(`<div class="msg err">Marcá la casilla de que la reserva queda pendiente hasta el pago.</div>`);
  }
  $("#sum-kv").innerHTML = kv.map(([k,v]) => `<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join("");
  $("#sum-msgs").innerHTML = msgs.join("");
  const btn = $("#btn-reservar");
  btn.textContent = S.busy ? "Reservando…" : "Reservar y bloquear fechas";
  btn.disabled = !canGo || S.busy || !S.loaded;
  $("#sum-foot").textContent = `Al reservar, las fechas quedan bloqueadas ${S.cfg.horasRetencion} h para que pagues. Si no se acredita el pago, se liberan.`;
}
function render(){
  renderHeader();
  if (S.done){ $("#book").hidden = true; $("#done").hidden = false; renderDone(); return; }
  $("#book").hidden = false; $("#done").hidden = true;
  renderSeg(); renderCal(); renderHours(); renderMes(); renderSummary();
}

/* ---------- reserva hecha ---------- */
const waLink = text => S.cfg.whatsapp ? `https://wa.me/${S.cfg.whatsapp.replace(/\D/g, "")}?text=${encodeURIComponent(text)}` : "";
const copyRow = (label, value, shown) => `<div class="copyrow"><span>${esc(label)}</span><b>${esc(shown || value)}</b><button type="button" class="btn ghost small" data-copy="${esc(value)}">Copiar</button></div>`;
function renderDone(){
  const r = S.done, c = S.cfg, ini = parse(r.inicio), fin = parse(r.fin), d = r.datos;
  const salida = r.tipo === "hora" ? fDT(fin) : fDay(addDays(fin, -1)) + " (inclusive)";
  const rango = r.tipo === "hora" ? `${fDT(ini)} a ${fDT(fin)}` : `${fDay(ini)} al ${fDay(addDays(fin, -1))}`;
  const pay = [];
  if (/^https:\/\/[^\s"<>]+$/.test(c.mpLink || "")) pay.push(`<a class="btn mp" href="${esc(c.mpLink)}" target="_blank" rel="noopener noreferrer">Pagar ${money(r.monto)} con Mercado Pago</a>`);
  if (c.alias) pay.push(copyRow("Alias", c.alias));
  if (c.cbu) pay.push(copyRow("CBU/CVU", c.cbu));
  if (c.titular) pay.push(`<div class="hint">Titular: ${esc(c.titular)}</div>`);
  pay.push(copyRow("Monto", String(Math.round(r.monto)), money(r.monto)));
  if (!c.mpLink && !c.alias && !c.cbu) pay.unshift(`<div class="msg warn">Los datos de pago te los pasa el dueño por WhatsApp.</div>`);
  const wa = waLink(`Hola, hice la reserva ${r.codigo} de la cochera (${rango}) por ${money(r.monto)}. Te paso el comprobante.`);
  $("#done").innerHTML = `
  <div class="done">
    <div class="col">
      <div class="status-box">
        <h2>${DEMO ? "Reserva de prueba (no se guardó)" : "Reserva pendiente de pago"}</h2>
        <div>Tu reserva <b>no queda validada hasta que se acredite la transferencia</b>. Tenés hasta el <b>${esc(fDT(parse(r.vence)))}</b> para pagar. Si no, las fechas se liberan.</div>
      </div>
      <div class="card">
        <h2>Pagá ${money(r.monto)}</h2>
        <div class="pay">${pay.join("")}</div>
        <ol class="steps">
          <li>Pagá el monto exacto por Mercado Pago o por transferencia.</li>
          <li>Mandá el comprobante por WhatsApp con tu código <b>${esc(r.codigo)}</b>.</li>
          <li>Cuando el dueño lo valide, la reserva queda <b>confirmada</b> y se avisa a portería.</li>
        </ol>
        ${wa ? `<a class="btn wa block" href="${esc(wa)}" target="_blank" rel="noopener noreferrer">Enviar comprobante por WhatsApp</a>` : ""}
      </div>
    </div>
    <div class="col">
      <div class="card">
        <h2>Resumen</h2>
        <dl class="kv">
          <dt>Código</dt><dd class="code">${esc(r.codigo)}</dd>
          <dt>Estado</dt><dd><span class="pill">Pendiente de pago</span></dd>
          <dt>Tipo</dt><dd>${esc(TIPO[r.tipo])}</dd>
          <dt>Entrada</dt><dd>${esc(r.tipo === "hora" ? fDT(ini) : fDay(ini))}</dd>
          <dt>Salida</dt><dd>${esc(salida)}</dd>
          <dt>Cálculo</dt><dd>${esc(r.detalle || "")}</dd>
          <dt>Total</dt><dd><b>${money(r.monto)}</b></dd>
        </dl>
        <p class="hint after">Guardá el código o sacale captura a esta pantalla.</p>
      </div>
      <div class="card">
        <h2>Datos que van a portería</h2>
        <dl class="kv">
          <dt>Nombre</dt><dd>${esc(d.nombre)}</dd><dt>DNI</dt><dd>${esc(d.dni)}</dd><dt>Teléfono</dt><dd>${esc(d.tel)}</dd>
          <dt>Vehículo</dt><dd>${esc([d.vehiculo, d.color].filter(Boolean).join(", "))}</dd><dt>Patente</dt><dd>${esc(d.patente)}</dd>
        </dl>
        ${c.porteria ? `<div class="msg note">${esc(c.porteria)}</div>` : ""}
      </div>
      <button class="btn ghost" type="button" id="btn-otra">Hacer otra reserva</button>
    </div>
  </div>`;
  $("#btn-otra").onclick = () => { S.done = null; S.sel = {start:null, end:null}; S.horaIni = null; S.tried = false; render(); scrollTo(0, 0); };
}

/* ---------- eventos ---------- */
document.addEventListener("click", async e => {
  const b = e.target.closest("[data-copy]"); if (!b) return;
  try { await navigator.clipboard.writeText(b.dataset.copy); b.textContent = "Copiado"; }
  catch { const r = document.createRange(); r.selectNodeContents(b.previousElementSibling || b); getSelection().removeAllRanges(); getSelection().addRange(r); b.textContent = "Seleccionado"; }
  setTimeout(() => { b.textContent = "Copiar"; }, 1600);
});
$("#seg").addEventListener("click", e => { const b = e.target.closest("button[data-t]"); if (!b) return; S.tipo = b.dataset.t; S.sel = {start:null, end:null}; S.horaIni = null; render(); });
$("#prev").onclick = () => { S.month = new Date(S.month.getFullYear(), S.month.getMonth()-1, 1); renderCal(); };
$("#next").onclick = () => { S.month = new Date(S.month.getFullYear(), S.month.getMonth()+1, 1); renderCal(); };
$("#cal").addEventListener("click", e => {
  const b = e.target.closest("button[data-d]"); if (!b || b.disabled) return;
  const d = parse(b.dataset.d);
  if (S.tipo === "dia"){ if (!S.sel.start || S.sel.end || d < S.sel.start) S.sel = {start:d, end:null}; else S.sel.end = d; }
  else { S.sel = {start:d, end:null}; S.horaIni = null; }
  render();
});
$("#hours").addEventListener("click", e => { const b = e.target.closest("button[data-h]"); if (!b || b.disabled) return; S.horaIni = +b.dataset.h; renderHours(); renderSummary(); });
$("#h-menos").onclick = () => { S.horas = Math.max(1, S.horas-1); renderHours(); renderSummary(); };
$("#h-mas").onclick = () => { S.horas = Math.min(24, S.horas+1); renderHours(); renderSummary(); };
$("#m-menos").onclick = () => { S.meses = Math.max(1, S.meses-1); renderMes(); renderCal(); renderSummary(); };
$("#m-mas").onclick = () => { S.meses = Math.min(12, S.meses+1); renderMes(); renderCal(); renderSummary(); };
$("#form").addEventListener("input", () => { if (S.tried) renderSummary(); });
$("#form").addEventListener("submit", e => e.preventDefault());
$("#btn-reservar").onclick = reservar;

async function reservar(){
  S.tried = true;
  const iv = interval(), fe = formErrors(true);
  renderSummary();
  if (!iv || fe.miss.length || !fe.ok) return;
  const datos = formData(), p = pricing(iv);
  const body = {tipo:S.tipo, fecha:ymd(S.sel.start), fechaFin:ymd(S.sel.end || S.sel.start), hora:S.horaIni, horas:S.horas, meses:S.meses, datos, acepto:true, web:$("#f-web").value};
  S.busy = true; renderSummary();
  let r;
  try {
    if (DEMO){
      const v = new Date(Date.now() + S.cfg.horasRetencion*3600e3);
      const f = x => `${ymd(x)} ${pad(x.getHours())}:${pad(x.getMinutes())}`;
      r = {ok:true, codigo:"C-" + Math.floor(1000 + Math.random()*9000), tipo:S.tipo, inicio:f(iv.ini), fin:f(iv.fin), monto:p.total, detalle:p.lines[0].l, vence:f(v)};
    } else {
      const res = await fetch(API_URL, {method:"POST", body:JSON.stringify(body)});
      r = await res.json();
    }
  } catch { r = {ok:false, error:"No se pudo enviar la reserva. Revisá la conexión y probá de nuevo."}; }
  S.busy = false;
  if (!r.ok){
    if (r.choque) await cargar();
    render();
    $("#sum-msgs").insertAdjacentHTML("beforeend", `<div class="msg err">${esc(r.error || "No se pudo guardar la reserva.")}</div>`);
    return;
  }
  if (DEMO) S.ocupados = [...S.ocupados, {inicio:r.inicio, fin:r.fin, estado:"pendiente"}];
  S.done = {...r, datos};
  render(); scrollTo(0, 0);
  if (!DEMO) cargar();
}

/* ---------- datos de la planilla ---------- */
async function cargar(){
  if (DEMO){ S.loaded = true; return; }
  try {
    const r = await (await fetch(API_URL, {cache:"no-store"})).json();
    if (!r.ok) throw 0;
    S.cfg = {...S.cfg, ...r.config}; S.escala = r.escala && r.escala.length ? r.escala : S.escala; S.ocupados = r.ocupados || [];
    S.loaded = true; S.error = "";
  } catch {
    S.error = S.loaded ? "No se pudo actualizar la disponibilidad. Puede estar desactualizada." : "No se pudo cargar la disponibilidad. Revisá la conexión y recargá la página.";
  }
}
render();
cargar().then(render);
setInterval(() => { if (!S.done && !S.busy) cargar().then(() => { if (!S.done) render(); }); }, 60000);
})();
