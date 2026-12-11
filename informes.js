// Informes RDAE: calcula los informes de un período con lo guardado en Drive
// y arma un Excel organizado (índice + formatos oficiales + análisis).
// Reglas acordadas con Nelson (11-12-2026):
// - Consulta = cita con Estado «VI». Asegurado = Pagador «CAJA DEL SEGURO SOCIAL».
// - Medicina general = todas las consultas de medicina general.
// - Programas = controles («Indicador Cierre» con «Control …») de medicina general + enfermería.
// - Enfermería = consultas de enfermería sin las de vacunación.
// - PAI = dosis de vacuna (procedimientos MA9047…, MV…). Inyectable = procedimientos MH963…
// - Lo que los Excel no traen (rayos X, laboratorio, farmacia…) sale en 0.

const CSS = 'CAJA DEL SEGURO SOCIAL';
const MG = 'MEDICINA GENERAL', ENF = 'ENFERMERIA', ODO = 'ODONTOLOGIA', EST = 'ESTIMULACION TEMPRANA';
const GRUPOS = ['<1', '1-4', '5-9', '10-14', '15-19', '20-24', '25-34', '35-49', '50-59', '60-64', '65+'];
const LIMITES = [0, 1, 5, 10, 15, 20, 25, 35, 50, 60, 65];
const PAGADORES = ['ASEGURADO (CSS)', 'MINSA', 'PRIVADO'];
const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
const DIAS = ['DOM', 'LUN', 'MAR', 'MIÉ', 'JUE', 'VIE', 'SÁB'];
const INSTALACIONES = { '0702210801': 'C.S. DR. RODRIGO JAÉN M.' };

// Paleta MINSA: verde, amarillo y blanco.
const VERDE = 'FF006B3F', VERDE_CLARO = 'FFE3F1E8', AMARILLO = 'FFFFD100', AMARILLO_CLARO = 'FFFFF6CC', BLANCO = 'FFFFFFFF';

const PREVENTIVAS = ['SB00007', 'SB00010', 'SB00017', 'SB00015', 'SB00060', 'SB00061'];
const CURATIVAS = ['SB00047', 'SB00048', 'SB00052', 'SB00053', 'SB00055', 'SB00024', 'SB00014', 'SB00021', 'SB00022', 'SB00023'];
const CURACIONES = ['E0073', 'E0085', 'E0086', 'E0087', 'CS19500'];

// A qué programa del informe de producción va cada procedimiento.
function programaDe(cod) {
  if (cod === 'E0163') return 'Detección del cáncer cérvico uterino';
  if (/^(MA9047|MV)/.test(cod)) return 'Programa ampliado de inmunizaciones';
  if (PREVENTIVAS.includes(cod)) return 'Salud bucal (preventiva en sillón)';
  if (CURATIVAS.includes(cod)) return 'Actividades de odontología (curativa)';
  if (cod === 'E0072') return 'Corte de puntos';
  if (CURACIONES.includes(cod)) return 'Curaciones';
  if (/^MH963/.test(cod)) return 'Inyectable';
  if (cod === 'E0164') return 'Toma de presión';
  if (cod === 'E0106') return 'Inhaloterapia';
  if (cod === 'E0055') return 'Canalizados';
  return '';
}

const COLUMNAS = {
  citas: ['Episodio', 'Fecha Cita', 'Servicio', 'Estado', 'Pagador', 'Edad Años', 'Sexo', 'Indicador Cierre',
    'Tipo_Cupo_Descripcion', 'GRUPO_POBLACIONAL', 'Cod_Inst', 'Prof_Aten_Nombre', 'Prof_Aten_Apellido1', 'Nom_Profe_Citado'],
  diagnosticos: ['Episodio', 'Fecha Cita', 'Servicio', 'ICD Cod', 'Diagnóstico', 'Frecuencia', 'Sexo', 'Edad Años'],
  procedimientos: ['Episodio', 'Fecha Cita', 'Servicio', 'Cod Procedimiento', 'Procedimiento', 'Sexo', 'Edad Años'],
};

// ---------- Período ----------
const iso = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
const dmy = s => s.slice(8, 10) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4);

function periodo(tipo, ref) {
  const d = new Date(ref + 'T12:00:00');
  const a = d.getFullYear(), m = d.getMonth();
  let desde, hasta, etiqueta;
  if (tipo === 'semana') {
    const dia = (d.getDay() + 6) % 7; // lunes = 0
    desde = new Date(d); desde.setDate(d.getDate() - dia);
    hasta = new Date(desde); hasta.setDate(desde.getDate() + 6);
  } else if (tipo === 'quincena') {
    desde = new Date(a, m, d.getDate() <= 15 ? 1 : 16);
    hasta = d.getDate() <= 15 ? new Date(a, m, 15) : new Date(a, m + 1, 0);
  } else if (tipo === 'mes') {
    desde = new Date(a, m, 1); hasta = new Date(a, m + 1, 0);
    etiqueta = MESES[m] + ' ' + a;
  } else if (tipo === 'trimestre') {
    const q = Math.floor(m / 3);
    desde = new Date(a, q * 3, 1); hasta = new Date(a, q * 3 + 3, 0);
    etiqueta = 'TRIMESTRE ' + ['I', 'II', 'III', 'IV'][q] + ' AÑO ' + a;
  } else if (tipo === 'semestre') {
    const s = m < 6 ? 0 : 1;
    desde = new Date(a, s * 6, 1); hasta = new Date(a, s * 6 + 6, 0);
    etiqueta = (s ? 'JULIO A DICIEMBRE ' : 'ENERO A JUNIO ') + a;
  } else {
    desde = new Date(a, 0, 1); hasta = new Date(a, 11, 31);
    etiqueta = 'AÑO ' + a;
  }
  const r = { desde: iso(desde), hasta: iso(hasta) };
  r.etiqueta = etiqueta || ('DEL ' + dmy(r.desde) + ' AL ' + dmy(r.hasta));
  return r;
}

// ---------- Datos ----------
function aObjetos(tabla) {
  const c = tabla.columnas;
  return tabla.filas.map(f => { const o = {}; c.forEach((k, i) => { o[k] = String(f[i] ?? '').trim(); }); return o; });
}

function grupoEdad(edad) {
  const e = Number(edad);
  if (!Number.isFinite(e)) return '';
  let g = GRUPOS[0];
  LIMITES.forEach((l, i) => { if (e >= l) g = GRUPOS[i]; });
  return g;
}

const pagadorCorto = p => (p === CSS ? PAGADORES[0] : p === 'FINANCIADOR PRIVADO' ? PAGADORES[2] : PAGADORES[1]);
const limpiar = s => String(s || '').replace(/\s+/g, ' ').replace(/\s\.$/, '').trim();

function preparar(datos) {
  const citas = aObjetos(datos.citas).map(c => ({
    epi: c['Episodio'], fecha: c['Fecha Cita'].slice(0, 10), serv: c['Servicio'], vi: c['Estado'] === 'VI',
    aseg: c['Pagador'] === CSS, pag: pagadorCorto(c['Pagador']), edad: Number(c['Edad Años']), sexo: c['Sexo'],
    ind: c['Indicador Cierre'] || '(sin indicador)', cupo: c['Tipo_Cupo_Descripcion'], grupoPob: c['GRUPO_POBLACIONAL'] || '(sin grupo)',
    codInst: c['Cod_Inst'],
    prof: limpiar(c['Prof_Aten_Nombre'] ? c['Prof_Aten_Nombre'] + ' ' + c['Prof_Aten_Apellido1'] : c['Nom_Profe_Citado']) || '(sin profesional)',
  }));
  const porEpi = {};
  citas.forEach(c => { if (c.epi && !porEpi[c.epi]) porEpi[c.epi] = c; });
  const proc = aObjetos(datos.procedimientos).map(p => {
    const c = porEpi[p['Episodio']] || {};
    return { epi: p['Episodio'], cod: p['Cod Procedimiento'], nombre: limpiar(p['Procedimiento']), serv: p['Servicio'],
      aseg: !!c.aseg, pag: c.pag || PAGADORES[1], prof: c.prof || '(sin profesional)',
      edad: Number(p['Edad Años']), sexo: p['Sexo'] };
  });
  const diag = aObjetos(datos.diagnosticos).map(d => {
    const c = porEpi[d['Episodio']] || {};
    return { cie: d['ICD Cod'], nombre: limpiar(d['Diagnóstico']), serv: d['Servicio'], frec: d['Frecuencia'],
      aseg: !!c.aseg, pag: c.pag || PAGADORES[1], vi: c.epi ? c.vi : true, morb: c.ind === 'Morbilidad',
      edad: Number(d['Edad Años']), sexo: d['Sexo'] };
  });
  return { citas, proc, diag };
}

const cuenta = lista => { const t = lista.length, a = lista.filter(x => x.aseg).length; return [t, a, t - a]; };
const morb15 = lista => lista.filter(c => c.edad >= 15 && c.cupo === 'MORBILIDAD').length;
const sinSDM = s => String(s).replace(/^SDM\s+/, '').replace(/\s+AP$/, '');

// Cuadro agrupado: grupos (p. ej. servicio) con filas (p. ej. procedimiento) y columnas (p. ej. edad).
// Devuelve [{ grupo, total: [...], filas: [[etiqueta..., ...valores, total]] }]
function agrupar(lista, grupoDe, filaDe, columnas, columnaDe, orden = 'total') {
  const g = {};
  lista.forEach(x => {
    const kg = grupoDe(x), kf = filaDe(x);
    if (!g[kg]) g[kg] = {};
    if (!g[kg][kf]) g[kg][kf] = [];
    g[kg][kf].push(x);
  });
  return Object.keys(g).sort().map(kg => {
    const filas = Object.keys(g[kg]).map(kf => {
      const l = g[kg][kf];
      const vals = columnas.map(c => l.filter(x => columnaDe(x) === c).length);
      return [...kf.split('\u0001'), ...vals, l.length];
    });
    if (orden === 'total') filas.sort((a, b) => b[b.length - 1] - a[a.length - 1]);
    else filas.sort((a, b) => String(a[0]).localeCompare(String(b[0])));
    const nEtiq = filas[0].length - columnas.length - 1;
    const total = columnas.map((_, j) => filas.reduce((s, f) => s + f[nEtiq + j], 0));
    return { grupo: kg, total: [...total, total.reduce((s, v) => s + v, 0)], filas };
  });
}
const sexoDe = x => (x.sexo === 'HOMBRE' ? 'H' : x.sexo === 'MUJER' ? 'M' : '');

// ---------- Cálculo ----------
function calcular(d) {
  const vi = d.citas.filter(c => c.vi);
  const serv = s => vi.filter(c => c.serv === s);
  const mgEnf = vi.filter(c => c.serv === MG || c.serv === ENF);
  const control = (palabra, extra) => mgEnf.filter(c => c.ind.includes('Control') && c.ind.includes(palabra) && (!extra || extra(c)));
  const proc = f => d.proc.filter(p => f(p.cod));
  const urg = vi.filter(c => c.ind === 'Urgencia');
  const enfermeria = serv(ENF).filter(c => !c.ind.startsWith('Vacunaci'));
  const cero = () => [];

  const produccion = [
    ['20001', 'MEDICINA GENERAL', 'C. DE MORBILIDAD', serv(MG)],
    ['21009', 'PROGRAMA DE CRECIMIENTO Y DESARROLLO INFANTIL', 'consultas y actividades', control('Infantil')],
    ['21004', 'PROGRAMA DE SALUD ESCOLAR', 'consultas y actividades', control('Escolar')],
    ['21003', 'PROGRAMA DE SALUD DEL ADOLESCENTE', 'consultas y actividades', control('Adolescente')],
    ['21007', 'PROGRAMA MATERNAL (CONTROL PRENATAL)', 'consultas y actividades', control('Maternal')],
    ['30104', '*** PROGRAMA DE PLANIFICACION FAMILIAR', 'consultas y actividades', control('Planificaci')],
    ['30105', '*** CONTROL DE PUERPERIO', 'consultas y actividades', control('Puerperio')],
    ['30106', 'PROGRAMA DETECCION DEL CANCER CERVICO UTERINO', 'papanicolau tomados', proc(c => c === 'E0163')],
    ['21005', 'PROGRAMA CONTROL DE SALUD DE ADULTO DE 20 A 59 AÑOS (MANIPULADORES DE ALIMENTO, HIGIENE SOCIAL Y OTROS)', 'consultas y actividades', control('Adulto', c => c.edad >= 20 && c.edad <= 59)],
    ['21006', 'PROGRAMA DE CONTROL DE SALUD DE 60 AÑOS Y MAS (MANIPULADORES DE ALIMENTO, HIGIENE SOCIAL Y OTROS)', 'consultas y actividades', control('Adulto', c => c.edad >= 60)],
    ['30109', 'PROGRAMA AMPLIADO DE INMUNIZACIONES', 'dosis aplicadas', proc(c => /^(MA9047|MV)/.test(c))],
    ['21008', 'PROGRAMA DE SALUD BUCAL (EN SILLON)', 'actividades preventivas en sillon', proc(c => PREVENTIVAS.includes(c))],
    ['91001', 'CORTE DE PUNTOS', 'casos', proc(c => c === 'E0072')],
    ['91003', 'CURACIONES', 'casos', proc(c => CURACIONES.includes(c))],
    ['', 'ENFERMERIA (INCLUYE LA ATENCION DE MORBILIDAD Y OTRAS ACTIVIDADES)', 'consultas y actividades', enfermeria],
    ['30005', 'ESTIMULACION PRECOZ', 'sesion', serv(EST)],
    ['91002', 'INYECTABLE', 'inyecciones aplicadas', proc(c => /^MH963/.test(c))],
    ['91115', 'TOMA DE PRESIÓN', 'Consultas', proc(c => c === 'E0164')],
    ['30008', 'TRABAJO SOCIAL', 'casos', cero()],
    ['30002', 'ELECTROCARDIOGRAMA', 'consultas y actividades', cero()],
    ['40001', 'URGENCIAS GENERALES', 'CONSULTAS', urg],
    ['50001', 'CONSULTAS DE ODONTOLOGIA', 'CONSULTAS', serv(ODO)],
    ['50110', 'ACTIVIDADES DE ODONTOLOGIA (INCLUYE ODONTOLOGOS Y ASISTENTES)', 'actividades curativas en sillon', proc(c => CURATIVAS.includes(c))],
    ['50113', 'PLACAS DE RAYOS X DE ODONTOLOGIA UTILIZADA', 'placas', cero()],
    ['80700', 'RAYOS X', 'placas', cero()],
    ['81800', 'INHALOTERAPIA', 'nebulizaciones', proc(c => c === 'E0106')],
    ['81300', 'LABORATORIOS CLINICOS (ANALISIS)', 'pruebas', cero()],
    ['81300', 'LABORATORIOS CLINICOS (ESTUDIOS)', 'estudios', cero()],
    ['82101', 'FARMACIA', 'medicamentos dispensados', cero()],
    ['91004', 'PROCEDIMIENTOS MEDICO QUIRURGICOS (SUTURAS, GRAPAS Y OTROS)', 'pacientes atendidos', cero()],
    ['80500', 'FISIOTERAPIA', 'Sesiones', cero()],
    ['81000', 'COLPOSCOPIA', 'estudios', cero()],
    ['81500', 'MAMOGRAFIAS', 'estudios', cero()],
    ['91113', 'CANALIZADOS', 'Casos', proc(c => c === 'E0055')],
  ].map(([cod, centro, producto, lista]) => [cod, centro, producto, ...cuenta(lista)]);

  // Consultas, técnicas, enfermería y servicios intermedios (formato del Depto. Regional de Planificación).
  const fila = (nombre, lista, nivel, conMorb = true) => [nombre, nivel, ...cuenta(lista), conMorb ? morb15(lista) : 0];
  const nada = (nombre, nivel) => fila(nombre, [], nivel);
  const mg = fila('MEDICINA GENERAL', serv(MG), 2);
  const esp = [nada('PEDIATRIA', 2), nada('GINECOLOGIA', 2), nada('SALUD OCUPACIONAL', 2)];
  const sumar = (nombre, nivel, partes) => [nombre, nivel, ...[2, 3, 4, 5].map(i => partes.reduce((s, p) => s + p[i], 0))];
  const espTotal = sumar('CONSULTAS EXTERNAS POR ESPECIALIDAD', 1, esp);
  const medicas = sumar('CONSULTAS MEDICAS', 0, [mg, espTotal]);
  const urgencia = fila('CONSULTAS MEDICAS DE URGENCIA', urg, 0);
  const odonto = fila('CONSULTA DE ODONTOLOGIA', serv(ODO), 0);
  const tecnicas = [nada('TRABAJO SOCIAL', 1), nada('PSICOLOGIA', 1), fila('ESTIMULACIÓN PRECOZ', serv(EST), 1),
    nada('SALUD MENTAL', 1), nada('FISIOTERAPIA', 1), nada('NUTRICION', 1), nada('TERAPIA OCUPACIONAL', 1)];
  const tecTotal = sumar('CONSULTA TECNICAS:', 0, tecnicas);
  const enf = fila('CONSULTA DE ENFERMERIA', enfermeria, 0);
  const total = sumar('TOTAL DE CONSULTAS', 0, [medicas, urgencia, odonto, tecTotal, enf]);
  const conProc = (nombre, f) => fila(nombre, proc(f), 0, false);
  const vacia = ['', 0, '', '', '', ''];
  const consultas = [
    total, medicas, mg, espTotal, ...esp, urgencia, odonto, tecTotal, ...tecnicas, enf, vacia,
    ['SERVICIO INTERMEDIO', 0, '', '', '', ''], nada('MEDICAMENTOS DISPENSADOS', 1), nada('RECETAS DISPENSADAS', 1), vacia,
    ['LABORATORIO:', 0, 0, 0, 0, 0], nada('ANALISIS', 1), nada('PRUEBAS', 1),
    conProc('INYECCIONES APLICADAS', c => /^MH963/.test(c)), nada('COLPOSCOPIAS', 0), vacia,
    conProc('CURACIONES DE HERIDAS', c => CURACIONES.includes(c)),
    nada('CAMBIO DE SONDAS URINARIAS', 0), nada('CAMBIO DE BOLSAS DE COLOSTOMIA', 0),
  ];

  const S = x => sinSDM(x.serv);
  const pagDe = x => x.pag;
  const edadDe = x => grupoEdad(x.edad);

  // Actividades (todos los procedimientos) con código, programa y pagador.
  const actividades = agrupar(d.proc, S, x => x.cod + '\u0001' + x.nombre + '\u0001' + (programaDe(x.cod) || '—'), PAGADORES, pagDe);

  // Consultas por día (filas = días con atención; columnas = servicios).
  const servicios = [...new Set(vi.map(S))].sort();
  const fechas = [...new Set(vi.map(c => c.fecha))].sort();
  const porDia = fechas.map(f => {
    const l = vi.filter(c => c.fecha === f);
    const dia = DIAS[new Date(f + 'T12:00:00').getDay()];
    return [dmy(f), dia, ...servicios.map(s => l.filter(c => S(c) === s).length), l.length];
  });

  return {
    produccion, consultas, actividades, servicios, porDia,
    consultasPagador: agrupar(vi, () => 'CONSULTAS ATENDIDAS', S, PAGADORES, pagDe, 'nombre'),
    edadTotal: agrupar(vi, () => 'TOTAL', S, GRUPOS, edadDe, 'nombre'),
    edadAseg: agrupar(vi.filter(c => c.aseg), () => 'ASEGURADOS (CSS)', S, GRUPOS, edadDe, 'nombre'),
    edadNoAseg: agrupar(vi.filter(c => !c.aseg), () => 'NO ASEGURADOS', S, GRUPOS, edadDe, 'nombre'),
    indicadorEdad: agrupar(vi, S, x => x.ind, GRUPOS, edadDe),
    indicadorPagador: agrupar(vi, S, x => x.ind, PAGADORES, pagDe),
    crecimiento: agrupar(control('Infantil'), S, x => x.ind + '\u0001' + (x.cupo || '—'), ['<1', '1-4', '5-9'], edadDe),
    grupoPoblacional: agrupar(vi, S, x => x.grupoPob, PAGADORES, pagDe),
    procEdad: agrupar(d.proc, S, x => x.cod + '\u0001' + x.nombre, GRUPOS, edadDe),
    procProfesional: agrupar(d.proc, x => S(x) + ' · ' + x.prof, x => x.cod + '\u0001' + x.nombre, GRUPOS, edadDe),
    consultasProfesional: agrupar(vi, S, x => x.prof, PAGADORES, pagDe),
    diagPagador: agrupar(d.diag.filter(x => x.vi), S, x => x.cie + '\u0001' + x.nombre, PAGADORES, pagDe),
    diagEdad: agrupar(d.diag.filter(x => x.vi), S, x => x.cie + '\u0001' + x.nombre, GRUPOS, edadDe),
    diagEdadSexo: agrupar(d.diag.filter(x => x.vi), S, x => x.cie + '\u0001' + x.nombre,
      GRUPOS.flatMap(g => [g + ' H', g + ' M']), x => edadDe(x) + ' ' + sexoDe(x)),
    morbilidad: agrupar(d.diag.filter(x => x.vi && x.morb), () => 'PRIMERAS CAUSAS DE MORBILIDAD',
      x => x.cie + '\u0001' + x.nombre, ['H', 'M'], sexoDe),
    codInst: (d.citas.find(c => c.codInst) || {}).codInst || '',
    nCitas: d.citas.length,
  };
}

// ---------- Excel ----------
const BORDE = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
const relleno = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });

function titulo(ws, lineas, ancho) {
  lineas.forEach((t, i) => {
    const c = ws.getRow(i + 1).getCell(1);
    c.value = t;
    c.font = { bold: true, size: i === 0 ? 14 : 11, color: { argb: i === 0 ? BLANCO : VERDE } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    if (i === 0) c.fill = relleno(VERDE);
    ws.mergeCells(i + 1, 1, i + 1, ancho);
  });
  ws.getRow(1).height = 24;
  const r = ws.getRow(lineas.length + 1);
  for (let j = 1; j <= ancho; j++) r.getCell(j).fill = relleno(AMARILLO);
  r.height = 5;
  return lineas.length + 3;
}

function cabecera(ws, fila, textos) {
  const r = ws.getRow(fila);
  textos.forEach((t, j) => {
    const c = r.getCell(j + 1);
    c.value = t; c.border = BORDE; c.fill = relleno(VERDE);
    c.font = { bold: true, color: { argb: BLANCO } };
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });
  r.height = 30;
}

function escribirFila(ws, fila, valores, estilo = {}) {
  const r = ws.getRow(fila);
  valores.forEach((v, j) => {
    const c = r.getCell(j + 1);
    c.value = v; c.border = BORDE;
    c.alignment = { vertical: 'middle', wrapText: typeof v === 'string', indent: j === 0 ? (estilo.sangria || 0) : 0, horizontal: typeof v === 'number' ? 'center' : 'left' };
    if (estilo.negrita) c.font = { bold: true, color: { argb: estilo.color || 'FF000000' } };
    if (estilo.fondo) c.fill = relleno(estilo.fondo);
  });
}

// Escribe el resultado de agrupar(): fila de grupo (con subtotal) y sus filas debajo.
function escribirAgrupado(ws, fila, cab, grupos, nEtiq, conTotalGeneral = true) {
  cabecera(ws, fila++, cab);
  const nVal = cab.length - nEtiq;
  const general = new Array(nVal).fill(0);
  grupos.forEach(g => {
    escribirFila(ws, fila++, [g.grupo, ...new Array(nEtiq - 1).fill(''), ...g.total], { negrita: true, fondo: AMARILLO_CLARO });
    g.filas.forEach(f => escribirFila(ws, fila++, f, { sangria: 1 }));
    g.total.forEach((v, j) => { general[j] += v; });
  });
  if (conTotalGeneral && grupos.length > 1) {
    escribirFila(ws, fila++, ['TOTAL GENERAL', ...new Array(nEtiq - 1).fill(''), ...general], { negrita: true, fondo: VERDE_CLARO });
  }
  return fila + 1;
}

function hoja(wb, nombre, anchos, horizontal) {
  const ws = wb.addWorksheet(nombre, {
    properties: { tabColor: { argb: VERDE } },
    pageSetup: { paperSize: 9, orientation: horizontal ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    views: [{ showGridLines: false }],
  });
  ws.columns = anchos.map(w => ({ width: w }));
  return ws;
}

// Lista de hojas del Excel, en orden, con su sección (para el índice y la pantalla).
const HOJAS = [
  ['Formatos oficiales', 'Producción', 'Resumen estadístico de producción por centro de producción (MINSA, Región de Los Santos)'],
  ['Formatos oficiales', 'Consultas y serv. interm.', 'Consultas médicas, odontología, técnicas, enfermería y servicios intermedios'],
  ['Consultas', 'Consultas por pagador', 'Consultas atendidas por servicio: asegurados (CSS), MINSA y privado'],
  ['Consultas', 'Consultas por día', 'Consultas atendidas cada día, por servicio'],
  ['Consultas', 'Consultas por edad', 'Consultas por servicio y grupo de edad: total, asegurados y no asegurados'],
  ['Consultas', 'Tipo de consulta por edad', 'Indicador de cierre (control, morbilidad, vacunación…) por grupo de edad'],
  ['Consultas', 'Tipo de consulta por pagador', 'Indicador de cierre por servicio y pagador'],
  ['Consultas', 'Crecimiento y desarrollo', 'Controles infantiles por tipo de cupo y edad'],
  ['Consultas', 'Grupo poblacional', 'Consultas por grupo poblacional y pagador'],
  ['Consultas', 'Consultas por profesional', 'Consultas atendidas por cada profesional y pagador'],
  ['Procedimientos', 'Actividades', 'Todas las actividades con su código, programa y pagador'],
  ['Procedimientos', 'Procedimientos por edad', 'Procedimientos por servicio y grupo de edad'],
  ['Procedimientos', 'Procedimientos por profesional', 'Procedimientos de cada profesional por grupo de edad'],
  ['Diagnósticos', 'Diagnósticos por pagador', 'Diagnósticos (CIE-10) por servicio y pagador'],
  ['Diagnósticos', 'Diagnósticos por edad', 'Diagnósticos (CIE-10) por servicio y grupo de edad'],
  ['Diagnósticos', 'Diagnósticos edad y sexo', 'Diagnósticos por grupo de edad y sexo (tipo ENO)'],
  ['Diagnósticos', 'Causas de morbilidad', 'Primeras causas de consulta de morbilidad, por sexo'],
];

async function armarExcel(res, per, inst, responsable, elegidas) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Informes RDAE';
  const sub = inst + ' · ' + per.etiqueta;
  const quiere = n => !elegidas || elegidas.includes(n);
  const usadas = HOJAS.filter(h => quiere(h[1]));

  // Índice
  let ws = hoja(wb, 'Índice', [26, 34, 80]);
  let f = titulo(ws, ['INFORMES RDAE · CONSULTA EXTERNA', sub, 'Datos del ' + dmy(per.desde) + ' al ' + dmy(per.hasta)], 3);
  cabecera(ws, f++, ['SECCIÓN', 'HOJA', 'QUÉ TRAE']);
  usadas.forEach(([sec, nom, desc]) => {
    escribirFila(ws, f, [sec, nom, desc]);
    const c = ws.getRow(f).getCell(2);
    c.value = { text: nom, hyperlink: "#'" + nom + "'!A1" };
    c.font = { color: { argb: VERDE }, underline: true, bold: true };
    f++;
  });

  if (quiere('Producción')) {
    ws = hoja(wb, 'Producción', [9, 60, 28, 10, 10, 10]);
    f = titulo(ws, ['MINISTERIO DE SALUD', 'DIRECCION NACIONAL DE POLITICAS DE SALUD / DIRECCION DE ADMINISTRACION',
      'REGION DE SALUD DE LOS SANTOS', 'RESUMEN ESTADISTICO DE PRODUCCION DE CENTROS DE SALUD, SEGÚN CARTERA DE SERVICIOS', 'POR TIPO DE PACIENTES'], 6);
    ws.getCell('A' + f).value = 'INSTALACION: ' + inst; ws.getCell('A' + f).font = { bold: true };
    ws.getCell('D' + f).value = 'FECHA: ' + per.etiqueta; ws.getCell('D' + f).font = { bold: true };
    ws.getCell('A' + (f + 1)).value = 'CODIGO: ' + res.codInst; ws.getCell('A' + (f + 1)).font = { bold: true };
    f += 3;
    cabecera(ws, f++, ['CODIGO', 'CENTRO DE PRODUCCION', 'PRODUCTO', 'TOTAL', 'ASEG.', 'NO ASEG.']);
    res.produccion.forEach(r => escribirFila(ws, f++, r));
    ws.getCell('A' + (f + 2)).value = 'RESPONSABLE ______________________   ' + responsable;
  }

  if (quiere('Consultas y serv. interm.')) {
    ws = hoja(wb, 'Consultas y serv. interm.', [46, 11, 13, 15, 16]);
    f = titulo(ws, ['DEPARTAMENTO REGIONAL DE PLANIFICACION', 'SECCION REGISTROS ESTADISTICA DE SALUD',
      'CONSULTA MEDICAS, ODONTOLOGIA, TECNICAS, ENFERMERIA SERVICIOS INTERMEDIOS'], 5);
    ws.getCell('A' + f).value = 'CENTRO DE SALUD/SUB CENTRO ' + inst + '     ' + per.etiqueta; ws.getCell('A' + f).font = { bold: true };
    f += 2;
    cabecera(ws, f++, ['ACTIVIDAD', 'TOTAL', 'ASEGURADO', 'NO ASEGURADO', 'TOTAL DE 15 AÑOS Y + MORBILIDAD']);
    res.consultas.forEach(r => escribirFila(ws, f++, [r[0], r[2], r[3], r[4], r[5]],
      { sangria: r[1] * 2, negrita: r[1] === 0 && r[0] !== '', fondo: r[0] === 'TOTAL DE CONSULTAS' ? AMARILLO_CLARO : null }));
    ws.getCell('A' + (f + 1)).value = 'El Total de Consultas incluye el total de las Consultas, Urgencia, Odontología, Técnicas y Enfermería';
    ws.getCell('A' + (f + 2)).value = 'este total tiene que ser el mismo en productos, control de pacientes y S.I.E.S.';
  }

  const simple = (nombre, tituloHoja, anchos, cab, grupos, nEtiq, horizontal) => {
    if (!quiere(nombre)) return;
    const w = hoja(wb, nombre, anchos, horizontal);
    const fi = titulo(w, [tituloHoja, sub], cab.length);
    escribirAgrupado(w, fi, cab, grupos, nEtiq);
  };
  const colsEdad = GRUPOS.map(() => 7);

  simple('Consultas por pagador', 'CONSULTAS ATENDIDAS POR SERVICIO Y PAGADOR', [32, 16, 12, 12, 10],
    ['SERVICIO', ...PAGADORES, 'TOTAL'], res.consultasPagador, 1);

  if (quiere('Consultas por día')) {
    ws = hoja(wb, 'Consultas por día', [12, 7, ...res.servicios.map(() => 16), 10]);
    f = titulo(ws, ['CONSULTAS ATENDIDAS POR DÍA', sub], res.servicios.length + 3);
    cabecera(ws, f++, ['FECHA', 'DÍA', ...res.servicios, 'TOTAL']);
    res.porDia.forEach(r => escribirFila(ws, f++, r));
    const tot = res.servicios.map((_, j) => res.porDia.reduce((s, r) => s + r[2 + j], 0));
    escribirFila(ws, f++, ['TOTAL', '', ...tot, tot.reduce((s, v) => s + v, 0)], { negrita: true, fondo: VERDE_CLARO });
    escribirFila(ws, f++, ['PROMEDIO DIARIO', '', ...tot.map(v => Math.round(v / Math.max(res.porDia.length, 1) * 10) / 10),
      Math.round(tot.reduce((s, v) => s + v, 0) / Math.max(res.porDia.length, 1) * 10) / 10], { negrita: true });
  }

  if (quiere('Consultas por edad')) {
    ws = hoja(wb, 'Consultas por edad', [30, ...colsEdad, 9], true);
    f = titulo(ws, ['CONSULTAS ATENDIDAS POR GRUPO DE EDAD', sub], GRUPOS.length + 2);
    [res.edadTotal, res.edadAseg, res.edadNoAseg].forEach(g => {
      f = escribirAgrupado(ws, f, ['SERVICIO', ...GRUPOS, 'TOTAL'], g, 1);
    });
  }

  simple('Tipo de consulta por edad', 'TIPO DE CONSULTA (INDICADOR DE CIERRE) POR GRUPO DE EDAD', [36, ...colsEdad, 9],
    ['SERVICIO / INDICADOR', ...GRUPOS, 'TOTAL'], res.indicadorEdad, 1, true);
  simple('Tipo de consulta por pagador', 'TIPO DE CONSULTA (INDICADOR DE CIERRE) POR PAGADOR', [36, 16, 12, 12, 10],
    ['SERVICIO / INDICADOR', ...PAGADORES, 'TOTAL'], res.indicadorPagador, 1);
  simple('Crecimiento y desarrollo', 'CRECIMIENTO Y DESARROLLO: CONTROLES INFANTILES', [30, 24, 8, 8, 8, 9],
    ['SERVICIO / CONTROL', 'TIPO DE CUPO', '<1', '1-4', '5-9', 'TOTAL'], res.crecimiento, 2);
  simple('Grupo poblacional', 'CONSULTAS POR GRUPO POBLACIONAL Y PAGADOR', [30, 16, 12, 12, 10],
    ['SERVICIO / GRUPO', ...PAGADORES, 'TOTAL'], res.grupoPoblacional, 1);
  simple('Consultas por profesional', 'CONSULTAS ATENDIDAS POR PROFESIONAL', [36, 16, 12, 12, 10],
    ['SERVICIO / PROFESIONAL', ...PAGADORES, 'TOTAL'], res.consultasProfesional, 1);
  simple('Actividades', 'ACTIVIDADES Y PROCEDIMIENTOS: CÓDIGO, PROGRAMA Y PAGADOR', [24, 60, 34, 14, 10, 10, 9],
    ['SERVICIO / CÓDIGO', 'ACTIVIDAD', 'PROGRAMA (INFORME DE PRODUCCIÓN)', ...PAGADORES, 'TOTAL'], res.actividades, 3, true);
  simple('Procedimientos por edad', 'PROCEDIMIENTOS POR GRUPO DE EDAD', [24, 50, ...colsEdad, 9],
    ['SERVICIO / CÓDIGO', 'PROCEDIMIENTO', ...GRUPOS, 'TOTAL'], res.procEdad, 2, true);
  simple('Procedimientos por profesional', 'PROCEDIMIENTOS POR PROFESIONAL Y GRUPO DE EDAD', [34, 50, ...colsEdad, 9],
    ['PROFESIONAL / CÓDIGO', 'PROCEDIMIENTO', ...GRUPOS, 'TOTAL'], res.procProfesional, 2, true);
  simple('Diagnósticos por pagador', 'DIAGNÓSTICOS POR SERVICIO Y PAGADOR', [24, 56, 16, 12, 12, 10],
    ['SERVICIO / CIE-10', 'DIAGNÓSTICO', ...PAGADORES, 'TOTAL'], res.diagPagador, 2);
  simple('Diagnósticos por edad', 'DIAGNÓSTICOS POR GRUPO DE EDAD', [24, 50, ...colsEdad, 9],
    ['SERVICIO / CIE-10', 'DIAGNÓSTICO', ...GRUPOS, 'TOTAL'], res.diagEdad, 2, true);

  if (quiere('Diagnósticos edad y sexo')) {
    const cols = GRUPOS.flatMap(g => [g + ' H', g + ' M']);
    ws = hoja(wb, 'Diagnósticos edad y sexo', [22, 46, ...cols.map(() => 5), 8], true);
    f = titulo(ws, ['DIAGNÓSTICOS POR GRUPO DE EDAD Y SEXO', sub], cols.length + 3);
    const r = ws.getRow(f);
    GRUPOS.forEach((g, i) => {
      const col = 3 + i * 2;
      const c = r.getCell(col);
      c.value = g; ws.mergeCells(f, col, f, col + 1);
      c.alignment = { horizontal: 'center' }; c.font = { bold: true, color: { argb: VERDE } }; c.fill = relleno(AMARILLO_CLARO);
    });
    escribirAgrupado(ws, f + 1, ['SERVICIO / CIE-10', 'DIAGNÓSTICO', ...GRUPOS.flatMap(() => ['H', 'M']), 'TOTAL'], res.diagEdadSexo, 2);
  }

  if (quiere('Causas de morbilidad')) {
    ws = hoja(wb, 'Causas de morbilidad', [6, 10, 56, 10, 10, 10]);
    f = titulo(ws, ['PRIMERAS CAUSAS DE CONSULTA DE MORBILIDAD', sub], 6);
    cabecera(ws, f++, ['N.º', 'CIE-10', 'DIAGNÓSTICO', 'HOMBRES', 'MUJERES', 'TOTAL']);
    const filas = (res.morbilidad[0] || { filas: [] }).filas;
    filas.slice(0, 30).forEach((r, i) => escribirFila(ws, f++, [i + 1, ...r]));
    const resto = filas.slice(30);
    if (resto.length) escribirFila(ws, f++, ['', '', 'DEMÁS CAUSAS (' + resto.length + ')', ...[2, 3, 4].map(j => resto.reduce((s, r) => s + r[j], 0))]);
    const tot = [2, 3, 4].map(j => filas.reduce((s, r) => s + r[j], 0));
    escribirFila(ws, f++, ['', '', 'TOTAL', ...tot], { negrita: true, fondo: VERDE_CLARO });
  }

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function bajarArchivo(blob, nombre) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = nombre;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
