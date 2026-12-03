/**
 * Guardias de feria · Agencia de Comunicación Judicial (Poder Judicial del Chubut)
 * Web app de Apps Script sobre la planilla "Prioridades de feria".
 */

const SHEET_ID = '1rOl8C7bHpcQXcYO4COoUkRmpqdFGRQeifIAhzmGa33k';
const MESES = ['Enero', 'Julio'];
const PERIODOS = {
  Enero: ['1ª quincena (1 al 15)', '2ª quincena (16 al 31)'],
  Julio: ['1ª semana', '2ª semana']
};
const CORTO = { Enero: ['1ª quincena', '2ª quincena'], Julio: ['1ª semana', '2ª semana'] };
const PREF_AMBOS = { Enero: 'Mes completo', Julio: 'Cualquiera de las dos' };
const ASIG_AMBOS = { Enero: 'Mes completo', Julio: 'Las dos semanas' };
const MAX_POR_PERIODO = 2; // Art. 20 a: 1/3 de la dotación (7) => 2
const FILA_CUPOS = 3, FILA_HEAD = 5, FILA_PRIORIDAD = 7, FILA_HIST = 12;

const H_INT = ['Nombre', 'Email', 'Rol', 'Apellido'];
const H_SOL = ['Feria', 'Nombre', '¿Quiere trabajar?', 'Período preferido', 'Fecha de carga', 'Asignado'];
const H_SORT = ['Feria', 'Fecha', 'Participantes', 'Ganadores', 'Hecho por'];
const HOJA_RRHH = 'Feria Anual Ordinaria';

/** Ejecutar UNA vez desde el editor (botón ▶ Ejecutar) para dar permisos a la cuenta dueña. */
function autorizar() {
  SpreadsheetApp.openById(SHEET_ID).getName();
}

/* ---------- Web app ---------- */

function doGet(e) {
  if (e && e.parameter && e.parameter.accion) return api_(e.parameter.accion, e.parameter.args);
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Feria ACJ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- API para la página de GitHub (acj2026.github.io/feria-acj) ---------- */

const API_ = {
  getData: getData, guardarPedido: guardarPedido, cambiarInscripcion: cambiarInscripcion,
  asignarGuardia: asignarGuardia, sortear: sortear, cerrarFeria: cerrarFeria,
  planillaRRHH: planillaRRHH, probarClave: probarClave
};

function api_(accion, argsJson) {
  let out;
  try {
    const fn = API_[accion];
    if (!fn) throw new Error('Acción desconocida: ' + accion);
    const args = argsJson ? JSON.parse(argsJson) : [];
    out = { ok: true, data: fn.apply(null, args) };
  } catch (err) {
    out = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Helpers ---------- */

function ss_() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function hoja_(nombre, encabezados) {
  const ss = ss_();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, encabezados.length).setValues([encabezados]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function tabla_(nombre, encabezados) {
  const vals = hoja_(nombre, encabezados).getDataRange().getValues();
  const head = vals[0].map(h => String(h).trim());
  const col = h => head.indexOf(h);
  return { vals, col };
}

function integrantes_() {
  const t = tabla_('Integrantes', H_INT);
  const cN = t.col('Nombre'), cE = t.col('Email'), cR = t.col('Rol'), cA = t.col('Apellido');
  return t.vals.slice(1).filter(r => String(r[cN]).trim()).map(r => ({
    nombre: String(r[cN]).trim(),
    emails: cE >= 0 ? String(r[cE]).toLowerCase().split(/[\s,;]+/).filter(String) : [],
    rol: cR >= 0 ? String(r[cR]).trim().toLowerCase() : '',
    apellido: cA >= 0 ? String(r[cA]).trim() : ''
  }));
}

/* ---------- Clave de admin (celda "Clave admin" en la pestaña Integrantes) ---------- */

function claveAdmin_() {
  const t = tabla_('Integrantes', H_INT);
  const c = t.col('Clave admin');
  return c >= 0 && t.vals.length > 1 ? String(t.vals[1][c]).trim() : '';
}

function esAdmin_(clave) {
  const buena = claveAdmin_();
  return !!buena && String(clave || '').trim().toLowerCase() === buena.toLowerCase();
}

function admin_(clave) {
  if (!esAdmin_(clave)) throw new Error('Clave de admin incorrecta.');
  return { nombre: 'Admin' };
}

/** Para la pantalla: ¿la clave es correcta? */
function probarClave(clave) {
  if (!esAdmin_(clave)) throw new Error('Clave incorrecta.');
  return true;
}

function conLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

const MESES_ES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];

/** "Enero 2028" aunque la planilla lo haya convertido en fecha. */
function textoFeria_(v) {
  if (v instanceof Date) {
    const d = new Date(Utilities.formatDate(v, 'America/Argentina/Buenos_Aires', "yyyy-MM-dd'T'12:00:00"));
    return MESES_ES[d.getMonth()] + ' ' + d.getFullYear();
  }
  return String(v || '').trim();
}

/** Agrega una fila al final, con la primera columna (Feria) guardada como texto. */
function agregarFila_(sh, fila) {
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1).setNumberFormat('@');
  sh.getRange(r, 1, 1, fila.length).setValues([fila]);
}

function fmtFecha_(d) {
  if (!(d instanceof Date)) return String(d || '');
  return Utilities.formatDate(d, 'America/Argentina/Buenos_Aires', 'dd/MM/yyyy HH:mm');
}

function infoMes_(mes) {
  const sh = ss_().getSheetByName(mes);
  if (!sh) throw new Error('No encuentro la pestaña "' + mes + '".');
  const head = sh.getRange(FILA_HEAD, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const nombres = [];
  for (let c = 1; c < head.length; c++) {
    const h = head[c].trim();
    if (!h || /^notas$/i.test(h)) break;
    nombres.push(h);
  }
  const ancho = nombres.length + 2; // Feria + personas + Notas
  const cupos = Number(sh.getRange(FILA_CUPOS, 2).getValue()) || 4;
  const prio = sh.getRange(FILA_PRIORIDAD, 2, 1, nombres.length).getDisplayValues()[0];
  const prioridad = {};
  nombres.forEach((n, i) => { prioridad[n] = /^s[ií]/i.test(String(prio[i]).trim()); });

  const ultimaFila = Math.max(sh.getLastRow(), FILA_HIST);
  const crudo = sh.getRange(FILA_HIST, 1, ultimaFila - FILA_HIST + 1, ancho).getDisplayValues();
  let ultimaConDatos = FILA_HIST - 1;
  const historial = [];
  crudo.forEach((r, i) => {
    if (String(r[0]).trim()) {
      ultimaConDatos = FILA_HIST + i;
      historial.push({ feria: r[0], vals: r.slice(1, nombres.length + 1), notas: r[nombres.length + 1] });
    }
  });
  const ult = historial.length ? historial[historial.length - 1].feria : '';
  const m = ult.match(/(\d{4})/);
  const anio = m ? Number(m[1]) + 1 : new Date().getFullYear() + 1;

  return { sh, nombres, ancho, cupos, prioridad, historial, ultimaConDatos, feria: mes + ' ' + anio };
}

function estado_(feria) {
  return PropertiesService.getScriptProperties().getProperty('estado|' + feria) || 'abierta';
}
function setEstado_(feria, estado) {
  PropertiesService.getScriptProperties().setProperty('estado|' + feria, estado);
}

function decodePref_(mes, txt) {
  txt = String(txt || '').trim();
  if (!txt) return [false, false];
  if (txt === PREF_AMBOS[mes]) return [true, true];
  return [txt === CORTO[mes][0], txt === CORTO[mes][1]];
}
function encodePref_(mes, a, b) {
  return a && b ? PREF_AMBOS[mes] : a ? CORTO[mes][0] : b ? CORTO[mes][1] : '';
}
function decodeAsig_(mes, txt) {
  txt = String(txt || '').trim();
  if (!txt) return [false, false];
  if (txt === ASIG_AMBOS[mes]) return [true, true];
  return [txt === CORTO[mes][0], txt === CORTO[mes][1]];
}
function encodeAsig_(mes, a, b) {
  return a && b ? ASIG_AMBOS[mes] : a ? CORTO[mes][0] : b ? CORTO[mes][1] : '';
}

function solicitudes_(feria) {
  const t = tabla_('Solicitudes', H_SOL);
  const out = {};
  for (let i = 1; i < t.vals.length; i++) {
    const r = t.vals[i];
    if (textoFeria_(r[0]) === feria) {
      out[String(r[1]).trim()] = { fila: i + 1, quiere: String(r[2]), pref: r[3], fecha: r[4], asignado: r[5] };
    }
  }
  return out;
}

function sorteos_() {
  const t = tabla_('Sorteos', H_SORT);
  return t.vals.slice(1).filter(r => String(r[0]).trim()).map(r => ({
    feria: textoFeria_(r[0]), fecha: fmtFecha_(r[1]), participantes: String(r[2]),
    ganadores: String(r[3]), hechoPor: String(r[4])
  }));
}

function lista_(arr) {
  if (!arr.length) return '';
  if (arr.length === 1) return arr[0];
  return arr.slice(0, -1).join(', ') + ' y ' + arr[arr.length - 1];
}

function mezclar_(arr) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const tmp = a[i]; a[i] = a[j]; a[j] = tmp;
  }
  return a;
}

function estadoMes_(mes) {
  const inf = infoMes_(mes);
  const sol = solicitudes_(inf.feria);
  const pedidos = {}, guardias = {}, cargado = {};
  inf.nombres.forEach(n => {
    const s = sol[n];
    pedidos[n] = s ? decodePref_(mes, s.pref) : [false, false];
    guardias[n] = s ? decodeAsig_(mes, s.asignado) : [false, false];
    cargado[n] = s ? fmtFecha_(s.fecha) : '';
  });
  return { inf, sol, pedidos, guardias, cargado };
}

/* ---------- API para la página ---------- */

function getData(clave) {
  const usuario = { admin: esAdmin_(clave) };
  const sorteos = sorteos_();
  const meses = {};
  MESES.forEach(mes => {
    const e = estadoMes_(mes);
    meses[mes] = {
      feria: e.inf.feria,
      estado: estado_(e.inf.feria),
      cupos: e.inf.cupos,
      max: MAX_POR_PERIODO,
      nombres: e.inf.nombres,
      prioridad: e.inf.prioridad,
      pedidos: e.pedidos,
      guardias: e.guardias,
      cargado: e.cargado,
      periodos: PERIODOS[mes],
      sorteado: sorteos.some(s => s.feria === e.inf.feria),
      historial: e.inf.historial
    };
  });
  const apellidos = {};
  integrantes_().forEach(i => { apellidos[i.nombre] = i.apellido; });
  return { usuario, meses, sorteos, apellidos, planilla: ss_().getUrl() };
}

/** Cada integrante tilda/destilda sus períodos. Los admins pueden cargar por otros. */
function guardarPedido(clave, mes, nombre, p1, p2) {
  conLock_(() => {
    const e = estadoMes_(mes);
    if (e.inf.nombres.indexOf(nombre) < 0) throw new Error('No encuentro a ' + nombre + '.');
    if (estado_(e.inf.feria) !== 'abierta') throw new Error('La inscripción de ' + e.inf.feria + ' ya está cerrada.');
    const sh = hoja_('Solicitudes', H_SOL);
    const fila = [e.inf.feria, nombre, (p1 || p2) ? 'Sí' : 'No', encodePref_(mes, !!p1, !!p2), new Date()];
    const s = e.sol[nombre];
    if (s) { sh.getRange(s.fila, 1).setNumberFormat('@'); sh.getRange(s.fila, 1, 1, 5).setValues([fila]); }
    else agregarFila_(sh, fila.concat(['']));
  });
  return getData(clave);
}

/** Admin: abrir o cerrar la inscripción. */
function cambiarInscripcion(clave, mes, abrir) {
  admin_(clave);
  conLock_(() => {
    const inf = infoMes_(mes);
    const est = estado_(inf.feria);
    if (est === 'finalizada') throw new Error(inf.feria + ' ya está cerrada en el historial.');
    setEstado_(inf.feria, abrir ? 'abierta' : 'cerrada');
  });
  return getData(clave);
}

/** Admin: tildar/destildar una guardia a mano (nunca más de 2 por período). */
function asignarGuardia(clave, mes, nombre, k, on) {
  admin_(clave);
  conLock_(() => {
    const e = estadoMes_(mes);
    if (estado_(e.inf.feria) !== 'cerrada') throw new Error('Para asignar guardias primero cerrá la inscripción.');
    if (on) {
      const ocupados = e.inf.nombres.filter(n => n !== nombre && e.guardias[n][k]).length;
      if (ocupados >= MAX_POR_PERIODO) {
        throw new Error('Ya hay ' + MAX_POR_PERIODO + ' personas en ' + PERIODOS[mes][k] + '. Es el máximo (1/3 de la dotación).');
      }
    }
    const g = (e.guardias[nombre] || [false, false]).slice();
    g[k] = !!on;
    const sh = hoja_('Solicitudes', H_SOL);
    const s = e.sol[nombre];
    if (s) sh.getRange(s.fila, 6).setValue(encodeAsig_(mes, g[0], g[1]));
    else agregarFila_(sh, [e.inf.feria, nombre, 'No', '', new Date(), encodeAsig_(mes, g[0], g[1])]);
  });
  return getData(clave);
}

/** Admin: sorteo + asignación automática de períodos. Se guarda en "Sorteos". */
function sortear(clave, mes) {
  const u = admin_(clave);
  conLock_(() => {
    const e = estadoMes_(mes);
    const inf = e.inf, feria = inf.feria;
    if (estado_(feria) !== 'cerrada') throw new Error('Primero cerrá la inscripción.');
    if (sorteos_().some(s => s.feria === feria)) throw new Error('El sorteo de ' + feria + ' ya se hizo. Si hace falta corregir, tocá las casillas.');
    if (inf.nombres.some(n => e.guardias[n][0] || e.guardias[n][1])) throw new Error('Ya hay guardias cargadas a mano. Destildalas para sortear.');

    const P = e.pedidos;
    const interes = inf.nombres.filter(n => P[n][0] || P[n][1]);
    if (!interes.length) throw new Error('Nadie se anotó para ' + feria + '.');

    // 1) Quién entra: primero los que tienen prioridad, después el resto (orden al azar dentro de cada grupo).
    const conP = mezclar_(interes.filter(n => inf.prioridad[n]));
    const sinP = mezclar_(interes.filter(n => !inf.prioridad[n]));
    const orden = conP.concat(sinP);
    const ganadores = orden.slice(0, inf.cupos);
    const afuera = orden.slice(inf.cupos);

    // 2) Períodos: un lugar por persona, máximo 2 por período; primero los que eligieron un período fijo.
    const cnt = [0, 0], asig = {};
    inf.nombres.forEach(n => { asig[n] = [false, false]; });
    const fijos = ganadores.filter(n => P[n][0] !== P[n][1]);
    const flex = ganadores.filter(n => P[n][0] && P[n][1]);
    fijos.concat(flex).forEach(n => {
      const pref = (P[n][0] && !P[n][1]) ? 0 : (!P[n][0] && P[n][1]) ? 1 : (cnt[0] <= cnt[1] ? 0 : 1);
      const k = cnt[pref] < MAX_POR_PERIODO ? pref : 1 - pref;
      if (cnt[k] < MAX_POR_PERIODO) { asig[n][k] = true; cnt[k]++; }
    });
    // 3) Enero: si sobra lugar, quien pidió mes completo se queda también con la otra quincena.
    if (mes === 'Enero') {
      flex.forEach(n => {
        const k = asig[n][0] ? 1 : 0;
        if (!asig[n][k] && cnt[k] < MAX_POR_PERIODO) { asig[n][k] = true; cnt[k]++; }
      });
    }

    // Guardar asignaciones
    const sh = hoja_('Solicitudes', H_SOL);
    inf.nombres.forEach(n => {
      const txt = encodeAsig_(mes, asig[n][0], asig[n][1]);
      const s = e.sol[n];
      if (s) sh.getRange(s.fila, 6).setValue(txt);
      else if (txt) agregarFila_(sh, [feria, n, 'No', '', new Date(), txt]);
    });

    // Registro del sorteo
    const huboSorteo = conP.length > inf.cupos || interes.length > inf.cupos;
    let part = 'Con prioridad: ' + (lista_(interes.filter(n => inf.prioridad[n])) || 'nadie') +
      '. Sin prioridad: ' + (lista_(interes.filter(n => !inf.prioridad[n])) || 'nadie') +
      '. Lugares: ' + inf.cupos + '.';
    if (!huboSorteo) part += ' Alcanzó para todos (sin sorteo de lugares).';
    let gan = [0, 1].map(k => CORTO[mes][k] + ': ' + (lista_(inf.nombres.filter(n => asig[n][k])) || 'nadie')).join('. ') + '.';
    if (afuera.length) gan += ' No entraron: ' + lista_(afuera) + '.';
    agregarFila_(hoja_('Sorteos', H_SORT), [feria, new Date(), part, gan, u.nombre]);
  });
  return getData(clave);
}

/** Admin: cierra la feria y agrega la fila T/N al historial de Enero o Julio. */
function cerrarFeria(clave, mes) {
  admin_(clave);
  conLock_(() => {
    const e = estadoMes_(mes);
    const inf = e.inf, feria = inf.feria;
    if (estado_(feria) !== 'cerrada') throw new Error('Primero cerrá la inscripción y asigná las guardias.');
    const trabaja = n => e.guardias[n][0] || e.guardias[n][1];
    if (!inf.nombres.some(trabaja)) throw new Error('No hay guardias asignadas para ' + feria + '.');
    for (let k = 0; k < 2; k++) {
      if (inf.nombres.filter(n => e.guardias[n][k]).length > MAX_POR_PERIODO) {
        throw new Error('Hay más de ' + MAX_POR_PERIODO + ' personas en ' + PERIODOS[mes][k] + '.');
      }
    }
    const notas = [0, 1].map(k => CORTO[mes][k] + ': ' + (lista_(inf.nombres.filter(n => e.guardias[n][k])) || 'nadie')).join('. ') + '.';
    const quisieron = inf.nombres.filter(n => !trabaja(n) && (e.pedidos[n][0] || e.pedidos[n][1]));
    const noQuisieron = inf.nombres.filter(n => !trabaja(n) && !(e.pedidos[n][0] || e.pedidos[n][1]));
    let txt = notas;
    if (quisieron.length) txt += ' No entraron: ' + lista_(quisieron) + '.';
    if (noQuisieron.length) txt += ' No se anotaron: ' + lista_(noQuisieron) + '.';

    const fila = [feria].concat(inf.nombres.map(n => trabaja(n) ? 'T' : 'N')).concat([txt]);
    const destino = inf.ultimaConDatos + 1;
    if (inf.ultimaConDatos >= FILA_HIST) {
      inf.sh.getRange(inf.ultimaConDatos, 1, 1, inf.ancho)
        .copyTo(inf.sh.getRange(destino, 1, 1, inf.ancho), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }
    inf.sh.getRange(destino, 1).setNumberFormat('@');
    inf.sh.getRange(destino, 1, 1, inf.ancho).setValues([fila]);
    setEstado_(feria, 'finalizada');
  });
  return getData(clave);
}

/** Admin: genera la planilla oficial de RRHH para la feria de enero. */
function planillaRRHH(clave) {
  admin_(clave);
  return conLock_(() => {
    const e = estadoMes_('Enero');
    const inf = e.inf;
    if (!inf.nombres.some(n => e.guardias[n][0] || e.guardias[n][1])) {
      throw new Error('Todavía no hay guardias asignadas para ' + inf.feria + '.');
    }
    const ints = integrantes_();
    const ss = ss_();
    let sh = ss.getSheetByName(HOJA_RRHH);
    if (!sh) sh = ss.insertSheet(HOJA_RRHH);
    sh.clear();
    sh.getRange(1, 1).setValue('Feria Anual Ordinaria · ' + inf.feria + ' · Agencia de Comunicación Judicial').setFontWeight('bold');
    const head = ['Apellido', 'Nombre', PERIODOS.Enero[0], PERIODOS.Enero[1]];
    const rows = inf.nombres.map(n => {
      const i = ints.find(x => x.nombre === n);
      return [i ? i.apellido : '', n, e.guardias[n][0] ? 'SÍ' : 'NO', e.guardias[n][1] ? 'SÍ' : 'NO'];
    });
    sh.getRange(3, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8eef7');
    sh.getRange(4, 1, rows.length, head.length).setValues(rows);
    sh.getRange(3, 1, rows.length + 1, head.length).setBorder(true, true, true, true, true, true);
    sh.autoResizeColumns(1, head.length);
    const faltan = rows.filter(r => !r[0]).map(r => r[1]);
    return {
      url: ss.getUrl() + '#gid=' + sh.getSheetId(),
      aviso: faltan.length ? 'Falta el apellido de ' + lista_(faltan) + ' en la pestaña Integrantes.' : ''
    };
  });
}
