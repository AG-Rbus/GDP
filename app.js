'use strict';
/* App de evaluación de gestión de piso.
   No envía datos a ningún servidor: genera archivos (CSV + fotos) que el evaluador guarda
   en OneDrive / GESTION DE PISO / EVIDENCIAS. La macro ImportarEvaluaciones los carga al Excel. */

// ---------- Estructura de evaluación (igual que la hoja "Interfaz" del Excel) ----------
const ESC_STD = [0, 10, 25, 'NA'];
const ESC_SEG = [0, 10, 20, 'NA'];
const P_MISION = [
  { id: 'kpi', t: 'KPIs actualizados (mes en curso)', h: 'Formularios y KPI de la misión al día' },
  { id: 'desv_reg', t: 'Desvíos registrados', h: 'Los desvíos están evidenciados' },
  { id: 'desv_gest', t: 'Desvíos y hallazgos gestionados', h: 'Con acción y seguimiento' },
  { id: 'a4', t: 'Formato A4 o reporte de accidente en curso', h: 'Si hubo accidente de personal a cargo: estado del A4' }
];
const MISIONES = [
  { id: 'seguridad', n: 'Seguridad', arch: 'Seguridad', esc: ESC_SEG,
    d: 'Cruz de seguridad · Registro de accidentes/incidentes · Patrullas',
    preg: [...P_MISION, { id: 'ult_acc', t: 'Último accidente en cartelera', h: 'Comunicado vigente publicado y lectura confirmada', sino: true }] },
  { id: 'rrhh', n: 'RRHH', arch: 'RRHH', esc: ESC_STD, d: 'KPI ausentismo · Registro y seguimiento', preg: P_MISION },
  { id: 'calidad', n: 'Calidad', arch: 'Calidad', esc: ESC_STD, d: 'Retrabajo correctivo y preventivo · Detección surtidor', preg: P_MISION },
  { id: 'productividad', n: 'Productividad', arch: 'Productividad', esc: ESC_STD, d: 'KPI y registro de productividad', preg: P_MISION },
  { id: 'costos', n: 'Costos', arch: 'Costos', esc: ESC_STD, d: 'Próximamente: viene en NA', preg: P_MISION, defNA: true },
  { id: 'resolucion', n: 'Resolución de problemas', arch: 'ResolucionProblemas', esc: ESC_STD, d: 'Formato A4', preg: [
    { id: 'rp1', t: 'Descripción del problema hasta objetivo', h: 'Brecha clara; objetivo con qué, cuánto y para cuándo' },
    { id: 'rp2', t: 'Análisis de las causas', h: 'Orden lógico, confirmado yendo a mirar' },
    { id: 'rp3', t: 'Contramedidas', h: 'Acción inmediata para contener, en tiempo razonable' },
    { id: 'rp4', t: 'Resultados y estandarización', h: 'Resultados sostenidos y documentados' }] },
  { id: 'mapa', n: 'Mapa de habilidades', arch: 'MapaHabilidades', esc: ESC_STD, d: 'Estandarización', preg: [
    { id: 'mh1', t: 'Datos del documento completos', h: 'Completos y en forma correcta' },
    { id: 'mh2', t: 'Actualizado al mes en curso', h: '' },
    { id: 'mh3', t: 'Entrenamientos planificados', h: '' },
    { id: 'mh4', t: 'Entrenamientos ejecutados según plan', h: '' }] },
  { id: 'charla', n: 'Charla 5 min', arch: 'Charla5min', esc: ESC_STD, d: 'Reunión diaria del equipo', preg: [
    { id: 'ch1', t: 'Lugar de reunión y registro de firmas', h: 'Al frente de la pizarra; registro diario de firmas' },
    { id: 'ch2', t: 'Orden del flujo de la información', h: 'Empieza por Seguridad y termina en Costos' },
    { id: 'ch3', t: 'Tratamiento de temas específicos', h: 'Desvíos del día anterior; sin temas personales' },
    { id: 'ch4', t: 'Calidad oratoria', h: 'Pausada, en voz alta; confirma la atención' }] }
];
const CSV_ENCABEZADO = 'fecha;taller;hoja;seguridad;rrhh;calidad;productividad;costos;resolucion_problemas;mapa_habilidades;charla_5min;ultimo_accidente_cartelera';

// ---------- Datos guardados en el celular ----------
const LS = { cfg: 'gp_config_v1', hist: 'gp_historial_v1', borr: 'gp_borrador_v1', taller: 'gp_taller_v1' };
const leer = (k, def) => { try { const v = JSON.parse(localStorage.getItem(k)); return v ?? def; } catch { return def; } };
const guardar = (k, v) => localStorage.setItem(k, JSON.stringify(v));

let cfg = leer(LS.cfg, null) || JSON.parse(JSON.stringify(window.CONFIG || { talleres: [] }));
let hist = leer(LS.hist, []);
const S = { vista: 'inicio', taller: leer(LS.taller, cfg.talleres[0]?.id), ev: null, tab: 0, verErrores: false, archivos: null, hojaEvo: null };

// ---------- Utilidades ----------
const $app = document.getElementById('app');
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const hoyISO = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
const fmtFecha = iso => iso ? iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4) : '';
const pct = v => v == null ? '—' : Math.round(v) + '%';
const clase = v => v == null ? 'na' : v >= 85 ? 'ok' : v >= 60 ? 'mid' : 'bad';
const slug = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^A-Za-z0-9]/g, '');
const tallerActual = () => cfg.talleres.find(t => t.id === S.taller) || cfg.talleres[0];
function toast(msg) { const t = document.getElementById('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove('show'), 2600); }

// ---------- Puntaje ----------
// Misión = puntos obtenidos / puntos posibles de las preguntas que aplican, en %.
// Las NA no cuentan: 20+20+20+NA+20 = 80 de 80 posibles = 100 %. Todo NA -> misión vacía.
const maxPreg = (m, p) => p.sino ? 'SI' : m.esc[2];
const maxPuntos = (m, p) => p.sino ? 20 : m.esc[2];
function puntajeMision(m, ev) {
  let suma = 0, posible = 0;
  for (const p of m.preg) {
    const v = ev.resp[m.id][p.id].v;
    if (v == null || v === 'NA') continue;
    suma += p.sino ? (v === 'SI' ? 20 : 0) : v;
    posible += maxPuntos(m, p);
  }
  return posible ? Math.round(suma / posible * 1000) / 10 : null;
}
const puntajes = ev => MISIONES.map(m => puntajeMision(m, ev));
function total(ps) { const n = ps.filter(x => x != null); return n.length ? n.reduce((a, b) => a + b, 0) / n.length : null; }
function necesitaComentario(m, p, r) { return r.v != null && r.v !== 'NA' && r.v !== maxPreg(m, p); }
function erroresPregunta(m, p, ev) {
  const r = ev.resp[m.id][p.id];
  if (r.v == null) return 'Sin calificar';
  if (necesitaComentario(m, p, r) && !r.c.trim()) return 'Falta comentario del desvío';
  return null;
}
function erroresMision(m, ev) { return m.preg.map(p => erroresPregunta(m, p, ev)).filter(Boolean).length; }
const estadoMision = (m, ev) => m.preg.every(p => ev.resp[m.id][p.id].v == null) ? '' : erroresMision(m, ev) ? 'err' : 'done';

// ---------- Evaluación nueva / borrador ----------
function nuevaEvaluacion(enc) {
  const resp = {};
  for (const m of MISIONES) { resp[m.id] = {}; for (const p of m.preg) resp[m.id][p.id] = { v: m.defNA ? 'NA' : null, c: '', fotos: [] }; }
  return { fecha: hoyISO(), taller: S.taller, hoja: enc.hoja, nombre: enc.nombre, resp };
}
function guardarBorrador() {
  if (!S.ev) { localStorage.removeItem(LS.borr); return; }
  const copia = JSON.parse(JSON.stringify(S.ev, (k, v) => k === 'fotos' ? [] : v)); // las fotos no se guardan
  guardar(LS.borr, copia);
}

// ---------- Vistas ----------
function render() {
  const v = { inicio: vInicio, eval: vEval, resumen: vResumen, archivos: vArchivos, evolucion: vEvolucion, ajustes: vAjustes }[S.vista];
  $app.innerHTML = v();
  window.scrollTo(0, 0);
}

function vInicio() {
  const t = tallerActual();
  if (!t) return `<div class="top"><h1>Gestión de piso</h1><button class="ico" data-act="ir" data-v="ajustes" aria-label="Ajustes">⚙</button></div><div class="pad">No hay talleres cargados. Agregá uno en Ajustes.</div>`;
  const delTaller = hist.filter(h => h.taller === t.id);
  const ultimos = t.encargados.map(e => delTaller.filter(h => h.hoja === e.hoja).sort((a, b) => a.fecha < b.fecha ? 1 : -1)[0]);
  const prom = total(ultimos.filter(Boolean).map(h => h.total));
  const ultFecha = delTaller.map(h => h.fecha).sort().pop();
  const borr = leer(LS.borr, null);
  return `
  <div class="top"><h1>Gestión de piso</h1><button class="ico" data-act="ir" data-v="ajustes" aria-label="Ajustes">⚙</button></div>
  <div class="pad">
    <label class="sr" for="selTaller">Taller</label>
    <select id="selTaller" class="sel" data-act="taller">${cfg.talleres.map(x => `<option value="${esc(x.id)}" ${x.id === t.id ? 'selected' : ''}>Taller ${esc(x.id)} · ${esc(x.nombre)}</option>`).join('')}</select>
    <div class="stats"><div class="stat"><span class="muted">Promedio taller</span><b>${pct(prom)}</b></div>
      <div class="stat"><span class="muted">Último relevo</span><b>${ultFecha ? fmtFecha(ultFecha).slice(0, 5) : '—'}</b></div></div>
    ${borr ? `<div class="banner mid">Tenés una evaluación sin terminar de ${esc(borr.nombre)} (${fmtFecha(borr.fecha)}).
      <div class="row2" style="margin-top:8px"><button class="btn" data-act="seguirBorr">Continuar</button><button class="btn" data-act="descartarBorr">Descartar</button></div></div>` : ''}
    <div class="muted">Tocá un encargado para evaluarlo o ver su evolución</div>
  </div>
  <div class="list">${t.encargados.map((e, i) => { const u = ultimos[i];
    return `<button class="item" data-act="encargado" data-hoja="${esc(e.hoja)}"><span class="grow"><span class="nm">${esc(e.nombre)}</span><br>
      <span class="muted">${u ? 'Último: ' + fmtFecha(u.fecha) : 'Sin evaluaciones en este celular'}</span></span>
      <span class="pill ${clase(u?.total)}">${pct(u?.total)}</span></button>`; }).join('') || '<div class="pad muted">Este taller no tiene encargados. Agregalos en Ajustes.</div>'}</div>`;
}

function vEncargadoMenu(e) {
  return `<div class="foot"><button class="btn pri" data-act="nueva" data-hoja="${esc(e.hoja)}">Nueva evaluación</button></div>`;
}

function vEval() {
  const ev = S.ev, m = MISIONES[S.tab], ps = puntajes(ev), tot = total(ps);
  return `
  <div class="top"><button class="ico" data-act="salirEval" aria-label="Volver">←</button>
    <div style="flex:1;text-align:center"><div style="font-weight:600">${esc(ev.nombre)}</div><div class="sub">${esc(ev.taller)} · ${fmtFecha(ev.fecha)}</div></div>
    <span class="pill ${clase(tot)}">${pct(tot)}</span></div>
  <nav class="tabs" aria-label="Misiones">${MISIONES.map((x, i) => `<button class="tab ${i === S.tab ? 'on' : ''}" data-act="tab" data-i="${i}"><span class="dot ${estadoMision(x, ev)}"></span>${esc(x.n)}</button>`).join('')}</nav>
  <div class="pad" style="padding-bottom:4px"><div class="muted">${esc(m.d)}</div>
    <div class="muted">Escala por pregunta: ${m.esc.filter(x => x !== 'NA').join(' / ')} % o NA</div>
    <button class="btn" style="height:36px;margin-top:8px;font-size:13px" data-act="misionNA">Marcar toda la misión como NA</button></div>
  ${m.preg.map((p, qi) => vPregunta(m, p, qi, ev)).join('')}
  <div class="subt"><span>Subtotal ${esc(m.n)}</span><span class="pill ${clase(ps[S.tab])}">${pct(ps[S.tab])}</span></div>
  <div class="foot">${S.tab > 0 ? `<button class="btn" data-act="tab" data-i="${S.tab - 1}">Anterior</button>` : ''}
    ${S.tab < MISIONES.length - 1 ? `<button class="btn pri" data-act="tab" data-i="${S.tab + 1}">Siguiente</button>` : `<button class="btn pri" data-act="ir" data-v="resumen">Ver resumen</button>`}</div>`;
}

function vPregunta(m, p, qi, ev) {
  const r = ev.resp[m.id][p.id];
  const opciones = p.sino ? [['SI', 'Sí · 20%'], ['NO', 'No · 0%']] : m.esc.map(o => [o, o === 'NA' ? 'NA' : o + '%']);
  const err = S.verErrores ? erroresPregunta(m, p, ev) : null;
  const pide = necesitaComentario(m, p, r);
  return `<div class="q ${p.sino ? 'nuevo' : ''}" id="q-${m.id}-${p.id}">
    <div class="t">${qi + 1}. ${esc(p.t)}</div>${p.h ? `<div class="muted">${esc(p.h)}</div>` : ''}
    <div class="seg" style="grid-template-columns:repeat(${opciones.length},1fr)">${opciones.map(([val, lab]) =>
      `<button class="${r.v === val ? 'on' : ''}" data-act="val" data-m="${m.id}" data-p="${p.id}" data-val="${val}" aria-pressed="${r.v === val}">${lab}</button>`).join('')}</div>
    <div class="ev">
      <textarea class="${pide && !r.c.trim() ? 'req' : ''}" data-act="com" data-m="${m.id}" data-p="${p.id}" placeholder="${pide ? 'Describí el desvío (obligatorio)' : 'Comentario (opcional)'}" aria-label="Comentario">${esc(r.c)}</textarea>
      <div class="fotos">${r.fotos.map((f, k) => `<div class="th"><img src="${f.url}" alt="Foto ${k + 1}"><button data-act="quitarFoto" data-m="${m.id}" data-p="${p.id}" data-k="${k}" aria-label="Quitar foto">×</button></div>`).join('')}
        <label class="addf" style="display:inline-flex;align-items:center">+ Foto<input type="file" accept="image/*" multiple class="sr" data-act="foto" data-m="${m.id}" data-p="${p.id}"></label></div>
    </div>${err ? `<div class="warn">${esc(err)}</div>` : ''}</div>`;
}

function vResumen() {
  const ev = S.ev, ps = puntajes(ev), tot = total(ps);
  const errs = MISIONES.map(m => erroresMision(m, ev));
  const totalErr = errs.reduce((a, b) => a + b, 0);
  const nFotos = MISIONES.reduce((a, m) => a + m.preg.reduce((b, p) => b + ev.resp[m.id][p.id].fotos.length, 0), 0);
  const dup = hist.some(h => h.hoja === ev.hoja && h.fecha === ev.fecha && h.taller === ev.taller);
  const ua = ev.resp.seguridad.ult_acc.v;
  return `
  <div class="top"><button class="ico" data-act="ir" data-v="eval" aria-label="Volver">←</button><h1>Resumen</h1></div>
  <div class="pad">
    <div class="muted" style="text-align:center">${esc(ev.nombre)}</div>
    <div class="big">${pct(tot)}</div>
    <div class="muted" style="text-align:center;margin-bottom:12px">Promedio de las misiones evaluadas (sin NA)</div>
    <label class="lbl" for="fecha">Fecha de relevo</label><input type="date" id="fecha" data-act="fecha" value="${ev.fecha}" max="${hoyISO()}">
    ${dup ? `<div class="banner mid" style="margin-top:10px">Ya generaste una evaluación de ${esc(ev.nombre)} con esta fecha. La macro va a rechazar la segunda.</div>` : ''}
    ${totalErr ? `<div class="banner bad" style="margin-top:10px">Faltan ${totalErr} ${totalErr === 1 ? 'dato' : 'datos'}: preguntas sin calificar o desvíos sin comentario. Tocá la misión para completarla.</div>` : ''}
    <div style="margin-top:12px">${MISIONES.map((m, i) => `<button class="mis" data-act="tab" data-i="${i}">
      <div style="display:flex;justify-content:space-between;gap:8px"><span>${esc(m.n)}${errs[i] ? ` <span class="pill bad">${errs[i]} pendiente${errs[i] > 1 ? 's' : ''}</span>` : ''}</span><span class="pill ${clase(ps[i])}">${ps[i] == null ? 'NA' : pct(ps[i])}</span></div>
      ${ps[i] != null ? `<div class="track"><div class="fill" style="width:${ps[i]}%"></div></div>` : ''}
      ${m.id === 'seguridad' && ua ? `<div class="muted" style="margin-top:4px">Último accidente en cartelera: ${ua === 'SI' ? 'Sí' : 'No'}</div>` : ''}</button>`).join('')}</div>
    <div class="muted">${nFotos} ${nFotos === 1 ? 'foto' : 'fotos'} de evidencia</div>
  </div>
  <div class="foot"><button class="btn pri" data-act="generar">Generar archivos</button></div>`;
}

function vArchivos() {
  const a = S.archivos;
  return `
  <div class="top"><h1>Evaluación lista</h1><button class="ico" data-act="terminar" aria-label="Cerrar">×</button></div>
  <div class="pad">
    <div class="banner ok">${a.files.length} ${a.files.length === 1 ? 'archivo listo' : 'archivos listos'} para guardar</div>
    <div class="muted">Guardalos en OneDrive › GESTION DE PISO › EVIDENCIAS</div>
    ${a.files.map(f => `<div class="file">${f.name.endsWith('.csv') ? '📄' : '🖼'} ${esc(f.name)}</div>`).join('')}
    ${a.puedeCompartir ? `<div class="banner mid" style="margin-top:14px"><b>Si OneDrive queda en negro</b><br>
      Es la protección de la cuenta de la empresa, que no recibe archivos desde este navegador. Tocá <b>Descargar</b> y después, en la app de OneDrive (cuenta de la empresa): <b>+ › Subir</b> y elegí los archivos de Descargas. No los guardes en una cuenta personal.</div>` : ''}
    <div class="banner" style="background:var(--bg);margin-top:14px"><b>Después, en la PC</b><br>
      1. Abrí el Excel y corré la macro ImportarEvaluaciones.<br>2. Revisá la vista previa.<br>3. Confirmá: se agrega a la hoja Evaluaciones y el CSV pasa a PROCESADAS.</div>
  </div>
  <div class="foot">${a.puedeCompartir ? `<button class="btn pri" data-act="compartir">Compartir a OneDrive</button>` : ''}
    <button class="btn ${a.puedeCompartir ? '' : 'pri'}" data-act="descargar">Descargar</button></div>`;
}

function vEvolucion() {
  const t = tallerActual(), e = t.encargados.find(x => x.hoja === S.hojaEvo) || { nombre: S.hojaEvo, hoja: S.hojaEvo };
  const h = hist.filter(x => x.hoja === e.hoja && x.taller === t.id).sort((a, b) => a.fecha < b.fecha ? -1 : 1);
  const prom = MISIONES.map((m, i) => total(h.map(x => x.puntajes[i])));
  let chart = '<div class="muted">Todavía no hay evaluaciones de este encargado en este celular.</div>';
  if (h.length) {
    const W = 320, H = 120, n = h.length, x = i => n === 1 ? W / 2 : 14 + i * (W - 28) / (n - 1), y = v => 10 + (100 - (v ?? 0)) * (H - 20) / 100;
    chart = `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="Evolución del promedio por relevo">
      <line x1="0" y1="${y(100)}" x2="${W}" y2="${y(100)}" stroke="var(--bd2)" stroke-dasharray="4 4"/>
      <line x1="0" y1="${y(0)}" x2="${W}" y2="${y(0)}" stroke="var(--bd2)"/>
      <polyline fill="none" stroke="var(--acc)" stroke-width="2.5" points="${h.map((p, i) => x(i) + ',' + y(p.total)).join(' ')}"/>
      ${h.map((p, i) => `<circle cx="${x(i)}" cy="${y(p.total)}" r="3.5" fill="var(--acc)"/>`).join('')}</svg>
      <div style="display:flex;justify-content:space-between" class="muted"><span>${fmtFecha(h[0].fecha)}</span><span>Objetivo 100%</span><span>${fmtFecha(h[n - 1].fecha)}</span></div>`;
  }
  return `
  <div class="top"><button class="ico" data-act="ir" data-v="inicio" aria-label="Volver">←</button><h1>${esc(e.nombre)}</h1></div>
  <div class="pad"><div class="muted">Promedio por relevo (evaluaciones hechas en este celular)</div>${chart}</div>
  <div class="pad muted" style="padding-bottom:4px">Promedio por misión</div>
  <div class="list">${MISIONES.map((m, i) => `<div class="item" style="min-height:48px"><span class="grow">${esc(m.n)}</span><span class="pill ${clase(prom[i])}">${prom[i] == null ? 'NA' : pct(prom[i])}</span></div>`).join('')}</div>
  <div class="pad muted">El histórico completo está en el Excel. Acá solo se ven las evaluaciones generadas desde este celular.</div>
  ${vEncargadoMenu(e)}`;
}

function vAjustes() {
  return `
  <div class="top"><button class="ico" data-act="ir" data-v="inicio" aria-label="Volver">←</button><h1>Talleres y encargados</h1></div>
  <div class="pad">
    <div class="muted">El nombre de hoja tiene que coincidir exacto con la hoja del encargado en el Excel.</div>
    ${cfg.talleres.map((t, ti) => `
      <h2 style="font-size:16px;margin:20px 0 6px">Taller ${esc(t.id)} · ${esc(t.nombre)}</h2>
      ${t.encargados.map((e, ei) => `<div class="item" style="padding:8px 0"><span class="grow"><span class="nm">${esc(e.nombre)}</span><br><span class="muted">Hoja: ${esc(e.hoja)}</span></span>
        <button class="btn" style="height:36px" data-act="quitarEnc" data-t="${ti}" data-e="${ei}">Quitar</button></div>`).join('')}
      <div class="row2" style="margin-top:8px"><input placeholder="Apellido, Nombre" id="nn-${ti}" aria-label="Nombre del encargado"><input placeholder="HOJA" id="nh-${ti}" aria-label="Nombre de la hoja" style="max-width:110px;text-transform:uppercase"></div>
      <button class="btn full" style="margin-top:6px" data-act="agregarEnc" data-t="${ti}">Agregar encargado</button>`).join('')}
    <h2 style="font-size:16px;margin:24px 0 6px">Nuevo taller</h2>
    <div class="row2"><input placeholder="Código (STE)" id="nt-id" aria-label="Código del taller" style="max-width:120px;text-transform:uppercase"><input placeholder="Nombre" id="nt-n" aria-label="Nombre del taller"></div>
    <button class="btn full" style="margin-top:6px" data-act="agregarTaller">Agregar taller</button>
    <button class="btn full" style="margin-top:24px" data-act="restaurar">Volver a la configuración original</button>
  </div>`;
}

// ---------- Fotos: se achican a 1600 px para que los archivos no pesen de más ----------
function comprimir(file) {
  return new Promise((ok, fail) => {
    const img = new Image(), url = URL.createObjectURL(file);
    img.onload = () => {
      const k = Math.min(1, 1600 / Math.max(img.width, img.height));
      const c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      c.toBlob(b => b ? ok(b) : fail(new Error('No se pudo procesar la foto')), 'image/jpeg', 0.8);
    };
    img.onerror = () => { URL.revokeObjectURL(url); fail(new Error('Formato de foto no soportado')); };
    img.src = url;
  });
}

// ---------- Archivos de salida ----------
const csvCampo = s => /[;"\r\n]/.test(s) ? '"' + String(s).replace(/"/g, '""') + '"' : String(s);
const BOM = '﻿';
function generarArchivos(ev) {
  const ps = puntajes(ev), base = `${ev.fecha}_${slug(ev.hoja)}`, files = [];
  const valores = ps.map(p => p == null ? '' : String(+(p / 100).toFixed(2)));
  const filaEval = [ev.fecha, ev.taller, ev.hoja, ...valores, ev.resp.seguridad.ult_acc.v === 'SI' ? 'SI' : 'NO'].join(';');
  files.push(new File([BOM + CSV_ENCABEZADO + '\r\n' + filaEval + '\r\n'], `${base}_evaluacion.csv`, { type: 'text/csv' }));
  const det = ['fecha;taller;hoja;mision;pregunta;valor;comentario;fotos'];
  for (const m of MISIONES) m.preg.forEach((p, qi) => {
    const r = ev.resp[m.id][p.id], nombresF = r.fotos.map((f, k) => `${base}_${m.arch}_Q${qi + 1}_${k + 1}.jpg`);
    nombresF.forEach((n, k) => files.push(new File([r.fotos[k].blob], n, { type: 'image/jpeg' })));
    det.push([ev.fecha, ev.taller, ev.hoja, m.n, p.t, r.v ?? '', r.c.trim(), nombresF.join(' ')].map(csvCampo).join(';'));
  });
  files.splice(1, 0, new File([BOM + det.join('\r\n') + '\r\n'], `${base}_detalle.csv`, { type: 'text/csv' }));
  return files;
}
function descargar(files) {
  files.forEach((f, i) => setTimeout(() => {
    const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = f.name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }, i * 350));
}

// ---------- Acciones ----------
function ir(v) { S.vista = v; render(); }
const ACC = {
  ir: d => ir(d.v),
  taller: (d, el) => { S.taller = el.value; guardar(LS.taller, S.taller); render(); },
  encargado: d => { S.hojaEvo = d.hoja; ir('evolucion'); },
  evolucion: d => { S.hojaEvo = d.hoja; ir('evolucion'); },
  nueva: d => {
    if (leer(LS.borr, null) && !S.archivos && !confirm('Hay una evaluación sin terminar. ¿Descartarla y empezar otra?')) return;
    const e = tallerActual().encargados.find(x => x.hoja === d.hoja);
    S.ev = nuevaEvaluacion(e); S.tab = 0; S.verErrores = false; guardarBorrador(); ir('eval');
  },
  seguirBorr: () => {
    if (!S.ev) { S.ev = leer(LS.borr, null); S.tab = 0; toast('Las fotos no se guardan en el borrador: volvé a sacarlas'); }
    S.verErrores = false; S.taller = S.ev.taller; ir('eval');
  },
  descartarBorr: () => { if (confirm('¿Descartar la evaluación sin terminar?')) { S.ev = null; localStorage.removeItem(LS.borr); render(); } },
  salirEval: () => ir('inicio'),
  tab: d => { S.tab = +d.i; ir('eval'); },
  val: d => {
    const r = S.ev.resp[d.m][d.p]; r.v = (d.val === 'NA' || d.val === 'SI' || d.val === 'NO') ? d.val : +d.val;
    guardarBorrador(); const y = window.scrollY; render(); window.scrollTo(0, y);
  },
  misionNA: () => {
    const m = MISIONES[S.tab]; if (m.preg.some(p => p.sino)) { toast('Seguridad no admite NA en "Último accidente"'); }
    m.preg.forEach(p => { if (!p.sino) S.ev.resp[m.id][p.id].v = 'NA'; }); guardarBorrador(); render();
  },
  quitarFoto: d => { const f = S.ev.resp[d.m][d.p].fotos.splice(+d.k, 1)[0]; URL.revokeObjectURL(f.url); const y = window.scrollY; render(); window.scrollTo(0, y); },
  fecha: (d, el) => { if (el.value) { S.ev.fecha = el.value; guardarBorrador(); render(); } },
  generar: () => {
    S.verErrores = true;
    const iErr = MISIONES.findIndex(m => erroresMision(m, S.ev));
    if (iErr >= 0) { S.tab = iErr; ir('eval'); toast('Completá lo marcado en rojo'); return; }
    if (S.ev.fecha > hoyISO()) { toast('La fecha no puede ser futura'); return; }
    const files = generarArchivos(S.ev), ps = puntajes(S.ev);
    hist = hist.filter(h => !(h.hoja === S.ev.hoja && h.fecha === S.ev.fecha && h.taller === S.ev.taller));
    hist.push({ fecha: S.ev.fecha, taller: S.ev.taller, hoja: S.ev.hoja, puntajes: ps, total: total(ps), ultAcc: S.ev.resp.seguridad.ult_acc.v });
    guardar(LS.hist, hist);
    S.archivos = { files, puedeCompartir: !!(navigator.canShare && navigator.canShare({ files })) };
    ir('archivos');
  },
  compartir: async () => {
    try { await navigator.share({ files: S.archivos.files }); toast('Archivos compartidos'); }
    catch (e) { if (e.name !== 'AbortError') { toast('No se pudo compartir. Usá Descargar.'); } }
  },
  descargar: () => { descargar(S.archivos.files); toast('Descargando ' + S.archivos.files.length + ' archivos'); },
  terminar: () => {
    if (!confirm('¿Ya guardaste los archivos en OneDrive? Al cerrar se borran de la app.')) return;
    MISIONES.forEach(m => m.preg.forEach(p => S.ev.resp[m.id][p.id].fotos.forEach(f => URL.revokeObjectURL(f.url))));
    S.ev = null; S.archivos = null; guardarBorrador(); ir('inicio');
  },
  quitarEnc: d => { const t = cfg.talleres[+d.t], e = t.encargados[+d.e];
    if (confirm(`¿Quitar a ${e.nombre} del taller ${t.id}? Su historial en el Excel no se toca.`)) { t.encargados.splice(+d.e, 1); guardar(LS.cfg, cfg); render(); } },
  agregarEnc: d => {
    const n = document.getElementById('nn-' + d.t).value.trim(), h = document.getElementById('nh-' + d.t).value.trim().toUpperCase();
    if (!n || !h) { toast('Completá nombre y hoja'); return; }
    if (cfg.talleres.some(t => t.encargados.some(e => e.hoja === h))) { toast('Esa hoja ya está asignada'); return; }
    cfg.talleres[+d.t].encargados.push({ hoja: h, nombre: n }); guardar(LS.cfg, cfg); render(); toast('Encargado agregado');
  },
  agregarTaller: () => {
    const id = document.getElementById('nt-id').value.trim().toUpperCase(), n = document.getElementById('nt-n').value.trim();
    if (!id || !n) { toast('Completá código y nombre'); return; }
    if (cfg.talleres.some(t => t.id === id)) { toast('Ese código ya existe'); return; }
    cfg.talleres.push({ id, nombre: n, encargados: [] }); guardar(LS.cfg, cfg); render();
  },
  restaurar: () => { if (confirm('¿Volver a los talleres y encargados del archivo de configuración?')) { localStorage.removeItem(LS.cfg); cfg = JSON.parse(JSON.stringify(window.CONFIG)); render(); } }
};

$app.addEventListener('click', e => {
  const el = e.target.closest('[data-act]'); if (!el || el.tagName === 'SELECT' || el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') return;
  const f = ACC[el.dataset.act]; if (f) f(el.dataset, el);
});
$app.addEventListener('change', e => {
  const el = e.target;
  if (el.dataset.act === 'taller' || el.dataset.act === 'fecha') return ACC[el.dataset.act](el.dataset, el);
  if (el.dataset.act === 'foto' && el.files.length) {
    const r = S.ev.resp[el.dataset.m][el.dataset.p], y = window.scrollY;
    Promise.all([...el.files].map(f => comprimir(f).then(blob => r.fotos.push({ blob, url: URL.createObjectURL(blob) }))))
      .catch(err => toast(err.message)).finally(() => { render(); window.scrollTo(0, y); });
  }
});
$app.addEventListener('input', e => {
  const el = e.target; if (el.dataset.act !== 'com') return;
  const r = S.ev.resp[el.dataset.m][el.dataset.p]; r.c = el.value;
  el.classList.toggle('req', necesitaComentario(MISIONES.find(m => m.id === el.dataset.m), MISIONES.find(m => m.id === el.dataset.m).preg.find(p => p.id === el.dataset.p), r) && !r.c.trim());
  clearTimeout(guardarBorrador._t); guardarBorrador._t = setTimeout(guardarBorrador, 400);
});
window.addEventListener('beforeunload', e => { if (S.archivos) { e.preventDefault(); e.returnValue = ''; } });

render();
