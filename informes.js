// Informes RDAE: calcula los informes de un período con lo guardado en Drive
// y los descarga en un Excel con varias hojas.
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
const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
const INSTALACIONES = { '0702210801': 'C.S. DR. RODRIGO JAÉN M.' };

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
  citas: ['Episodio', 'Fecha Cita', 'Servicio', 'Estado', 'Pagador', 'Edad Años', 'Sexo', 'Indicador Cierre', 'Tipo_Cupo_Descripcion', 'Cod_Inst'],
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

function preparar(datos) {
  const citas = aObjetos(datos.citas).map(c => ({
    epi: c['Episodio'], fecha: c['Fecha Cita'], serv: c['Servicio'], vi: c['Estado'] === 'VI',
    aseg: c['Pagador'] === CSS, edad: Number(c['Edad Años']), sexo: c['Sexo'],
    ind: c['Indicador Cierre'], cupo: c['Tipo_Cupo_Descripcion'], codInst: c['Cod_Inst'],
  }));
  const porEpi = {};
  citas.forEach(c => { if (c.epi && !porEpi[c.epi]) porEpi[c.epi] = c; });
  const proc = aObjetos(datos.procedimientos).map(p => {
    const c = porEpi[p['Episodio']];
    return { epi: p['Episodio'], cod: p['Cod Procedimiento'], nombre: p['Procedimiento'], serv: p['Servicio'],
      aseg: c ? c.aseg : false, edad: Number(p['Edad Años']), sexo: p['Sexo'] };
  });
  const diag = aObjetos(datos.diagnosticos).map(d => {
    const c = porEpi[d['Episodio']];
    return { cie: d['ICD Cod'], nombre: d['Diagnóstico'], serv: d['Servicio'], frec: d['Frecuencia'],
      aseg: c ? c.aseg : false, vi: c ? c.vi : true, edad: Number(d['Edad Años']), sexo: d['Sexo'] };
  });
  return { citas, proc, diag };
}

const cuenta = lista => { const t = lista.length, a = lista.filter(x => x.aseg).length; return [t, a, t - a]; };
const morb15 = lista => lista.filter(c => c.edad >= 15 && c.cupo === 'MORBILIDAD').length;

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

  // Consultas, técnicas, enfermería y servicios intermedios (formato trimestral).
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
  const consultas = [
    total, medicas, mg, espTotal, ...esp, urgencia, odonto, tecTotal, ...tecnicas, enf,
    ['', 0, '', '', '', ''],
    ['SERVICIO INTERMEDIO', 0, '', '', '', ''],
    nada('MEDICAMENTOS DISPENSADOS', 1), nada('RECETAS DISPENSADAS', 1),
    ['', 0, '', '', '', ''],
    ['LABORATORIO:', 0, 0, 0, 0, 0], nada('ANALISIS', 1), nada('PRUEBAS', 1),
    conProc('INYECCIONES APLICADAS', c => /^MH963/.test(c)),
    nada('COLPOSCOPIAS', 0),
    ['', 0, '', '', '', ''],
    conProc('CURACIONES DE HERIDAS', c => CURACIONES.includes(c)),
    nada('CAMBIO DE SONDAS URINARIAS', 0), nada('CAMBIO DE BOLSAS DE COLOSTOMIA', 0),
  ];

  // Todas las actividades (procedimientos) con su código, servicio y programa.
  const act = {};
  d.proc.forEach(p => {
    const k = p.serv + '|' + p.cod;
    if (!act[k]) act[k] = { serv: p.serv, cod: p.cod, nombre: p.nombre, prog: programaDe(p.cod), lista: [] };
    act[k].lista.push(p);
  });
  const actividades = Object.values(act)
    .map(a => [a.serv, a.prog, a.cod, a.nombre, ...cuenta(a.lista)])
    .sort((x, y) => x[0].localeCompare(y[0]) || y[4] - x[4]);

  // Consultas por grupo de edad (total, asegurados, no asegurados).
  const servicios = [...new Set(vi.map(c => c.serv))].sort();
  const porEdad = filtro => servicios.map(s => {
    const l = vi.filter(c => c.serv === s && filtro(c));
    return [s, ...GRUPOS.map(g => l.filter(c => grupoEdad(c.edad) === g).length), l.length];
  });
  const edad = { total: porEdad(() => true), aseg: porEdad(c => c.aseg), noAseg: porEdad(c => !c.aseg) };

  // Diagnósticos de consultas atendidas por edad y sexo.
  const dg = {};
  d.diag.filter(x => x.vi).forEach(x => {
    const k = x.serv + '|' + x.cie;
    if (!dg[k]) dg[k] = { serv: x.serv, cie: x.cie, nombre: x.nombre, l: [] };
    dg[k].l.push(x);
  });
  const diagnosticos = Object.values(dg).map(x => {
    const celdas = [];
    GRUPOS.forEach(g => ['HOMBRE', 'MUJER'].forEach(s => celdas.push(x.l.filter(y => grupoEdad(y.edad) === g && y.sexo === s).length)));
    return [x.serv, x.cie, x.nombre, ...celdas, x.l.length];
  }).sort((a, b) => a[0].localeCompare(b[0]) || b[b.length - 1] - a[a.length - 1]);

  const codInst = (d.citas.find(c => c.codInst) || {}).codInst || '';
  return { produccion, consultas, actividades, edad, diagnosticos, codInst, nCitas: d.citas.length };
}

// ---------- Excel ----------
const BORDE = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };

function encabezado(ws, lineas, ancho) {
  lineas.forEach((t, i) => {
    const r = ws.getRow(i + 1);
    r.getCell(1).value = t;
    r.getCell(1).font = { bold: true, size: i === 0 ? 13 : 11 };
    r.getCell(1).alignment = { horizontal: 'center' };
    ws.mergeCells(i + 1, 1, i + 1, ancho);
  });
}

function tabla(ws, filaIni, cabecera, filas, opciones = {}) {
  const r0 = ws.getRow(filaIni);
  cabecera.forEach((t, j) => {
    const c = r0.getCell(j + 1);
    c.value = t; c.font = { bold: true }; c.border = BORDE;
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8EDF5' } };
  });
  filas.forEach((f, i) => {
    const r = ws.getRow(filaIni + 1 + i);
    f.forEach((v, j) => {
      const c = r.getCell(j + 1);
      c.value = v; c.border = BORDE;
      c.alignment = { vertical: 'middle', wrapText: j < (opciones.textoHasta || 1), indent: j === 0 && opciones.sangria ? opciones.sangria(i) : 0 };
      if (opciones.negrita && opciones.negrita(i)) c.font = { bold: true };
    });
  });
  return filaIni + filas.length + 1;
}

async function armarExcel(res, per, inst, responsable) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Informes RDAE';

  // 1. Producción
  let ws = wb.addWorksheet('Produccion', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
  ws.columns = [{ width: 9 }, { width: 62 }, { width: 30 }, { width: 10 }, { width: 10 }, { width: 10 }];
  encabezado(ws, ['MINISTERIO DE SALUD', 'DIRECCION NACIONAL DE POLITICAS DE SALUD / DIRECCION DE ADMINISTRACION',
    'REGION DE SALUD DE LOS SANTOS', 'RESUMEN ESTADISTICO DE PRODUCCION DE CENTROS DE SALUD, SEGÚN CARTERA DE SERVICIOS', 'POR TIPO DE PACIENTES'], 6);
  ws.getCell('A7').value = 'INSTALACION: ' + inst; ws.getCell('A7').font = { bold: true };
  ws.getCell('D7').value = 'FECHA: ' + per.etiqueta; ws.getCell('D7').font = { bold: true };
  ws.getCell('A8').value = 'CODIGO: ' + res.codInst; ws.getCell('A8').font = { bold: true };
  let fin = tabla(ws, 10, ['CODIGO', 'CENTRO DE PRODUCCION', 'PRODUCTO', 'TOTAL', 'ASEG.', 'NO ASEG.'], res.produccion, { textoHasta: 3 });
  ws.getCell('A' + (fin + 2)).value = 'RESPONSABLE ____________________   ' + responsable;

  // 2. Consultas y servicios intermedios
  ws = wb.addWorksheet('Consultas y serv. intermedios', { pageSetup: { paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
  ws.columns = [{ width: 46 }, { width: 11 }, { width: 13 }, { width: 15 }, { width: 16 }];
  encabezado(ws, ['DEPARTAMENTO REGIONAL DE PLANIFICACION', 'SECCION REGISTROS ESTADISTICA DE SALUD',
    'CONSULTA MEDICAS, ODONTOLOGIA, TECNICAS, ENFERMERIA SERVICIOS INTERMEDIOS'], 5);
  ws.getCell('A5').value = 'CENTRO DE SALUD/SUB CENTRO ' + inst + '     ' + per.etiqueta; ws.getCell('A5').font = { bold: true };
  const filasC = res.consultas.map(f => [f[0], f[2], f[3], f[4], f[5]]);
  fin = tabla(ws, 7, ['ACTIVIDAD', 'TOTAL', 'ASEGURADO', 'NO ASEGURADO', 'TOTAL DE 15 AÑOS Y + MORBILIDAD'], filasC,
    { sangria: i => res.consultas[i][1] * 2, negrita: i => res.consultas[i][1] === 0 && res.consultas[i][0] !== '' });
  ws.getCell('A' + (fin + 1)).value = 'El Total de Consultas incluye el total de las Consultas, Urgencia, Odontología, Técnicas y Enfermería';
  ws.getCell('A' + (fin + 2)).value = 'este total tiene que ser el mismo en productos, control de pacientes y S.I.E.S.';

  // 3. Todas las actividades
  ws = wb.addWorksheet('Actividades');
  ws.columns = [{ width: 30 }, { width: 36 }, { width: 11 }, { width: 70 }, { width: 9 }, { width: 9 }, { width: 10 }];
  encabezado(ws, ['ACTIVIDADES Y PROCEDIMIENTOS POR SERVICIO', inst + ' · ' + per.etiqueta], 7);
  const totalAct = res.actividades.reduce((s, f) => [s[0] + f[4], s[1] + f[5], s[2] + f[6]], [0, 0, 0]);
  tabla(ws, 4, ['SERVICIO', 'PROGRAMA (INFORME DE PRODUCCIÓN)', 'CÓDIGO', 'ACTIVIDAD', 'TOTAL', 'ASEG.', 'NO ASEG.'],
    [...res.actividades, ['TOTAL', '', '', '', ...totalAct]], { textoHasta: 4, negrita: i => i === res.actividades.length });

  // 4. Consultas por grupo de edad
  ws = wb.addWorksheet('Consultas por edad');
  ws.columns = [{ width: 26 }, ...GRUPOS.map(() => ({ width: 8 })), { width: 9 }];
  encabezado(ws, ['CONSULTAS ATENDIDAS POR GRUPO DE EDAD', inst + ' · ' + per.etiqueta], GRUPOS.length + 2);
  let f0 = 4;
  [['TOTAL', res.edad.total], ['ASEGURADOS (CSS)', res.edad.aseg], ['NO ASEGURADOS', res.edad.noAseg]].forEach(([titulo, filas]) => {
    ws.getCell('A' + f0).value = titulo; ws.getCell('A' + f0).font = { bold: true };
    const tot = ['TOTAL', ...GRUPOS.map((_, j) => filas.reduce((s, f) => s + f[j + 1], 0)), filas.reduce((s, f) => s + f[f.length - 1], 0)];
    f0 = tabla(ws, f0 + 1, ['SERVICIO', ...GRUPOS, 'TOTAL'], [...filas, tot], { negrita: i => i === filas.length }) + 1;
  });

  // 5. Diagnósticos por edad y sexo
  ws = wb.addWorksheet('Diagnosticos edad y sexo');
  ws.columns = [{ width: 22 }, { width: 9 }, { width: 46 }, ...GRUPOS.flatMap(() => [{ width: 5 }, { width: 5 }]), { width: 8 }];
  const ancho = 3 + GRUPOS.length * 2 + 1;
  encabezado(ws, ['DIAGNÓSTICOS DE CONSULTAS ATENDIDAS POR EDAD Y SEXO', inst + ' · ' + per.etiqueta], ancho);
  const r4 = ws.getRow(4);
  GRUPOS.forEach((g, i) => {
    const col = 4 + i * 2;
    r4.getCell(col).value = g; ws.mergeCells(4, col, 4, col + 1);
    r4.getCell(col).alignment = { horizontal: 'center' }; r4.getCell(col).font = { bold: true };
  });
  tabla(ws, 5, ['SERVICIO', 'CIE-10', 'DIAGNÓSTICO', ...GRUPOS.flatMap(() => ['H', 'M']), 'TOTAL'], res.diagnosticos, { textoHasta: 3 });

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'Informes ' + per.etiqueta.replace(/\//g, '-') + '.xlsx';
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}

// ---------- Pantalla ----------
function vistaProduccion(res, per) {
  const caja = document.getElementById('vistaProduccion');
  caja.innerHTML = '';
  const t = document.createElement('table');
  t.innerHTML = '<thead><tr><th>Código</th><th>Centro de producción</th><th class="num">Total</th><th class="num">Aseg.</th><th class="num">No aseg.</th></tr></thead><tbody></tbody>';
  res.produccion.forEach(f => {
    const tr = document.createElement('tr');
    [f[0], f[1], f[3], f[4], f[5]].forEach((v, j) => {
      const td = document.createElement('td');
      td.textContent = v;
      if (j > 1) td.className = 'num';
      tr.appendChild(td);
    });
    t.querySelector('tbody').appendChild(tr);
  });
  const h = document.createElement('p');
  h.className = 'sub'; h.style.margin = '16px 0 0';
  h.textContent = 'Producción · ' + per.etiqueta;
  caja.append(h, t);
}

function guardarCampo(id, def) {
  const el = document.getElementById(id);
  el.value = localStorage.getItem('informes-' + id) || def || '';
  el.addEventListener('change', () => localStorage.setItem('informes-' + id, el.value));
}

function mostrarRango() {
  const ref = document.getElementById('fechaRef').value;
  if (!ref) return;
  const p = periodo(document.getElementById('tipo').value, ref);
  document.getElementById('rangoTexto').textContent = 'Del ' + dmy(p.desde) + ' al ' + dmy(p.hasta) + ' · ' + p.etiqueta;
}

async function descargarInformes() {
  const reg = document.getElementById('registroInf');
  const boton = document.getElementById('descargar');
  const clave = document.getElementById('clave').value;
  reg.innerHTML = '';
  if (!clave) { reg.innerHTML = '<div class="mal">Escribe la clave primero.</div>'; return; }
  const ref = document.getElementById('fechaRef').value;
  if (!ref) { reg.innerHTML = '<div class="mal">Elige un día del período.</div>'; return; }
  const per = periodo(document.getElementById('tipo').value, ref);
  boton.disabled = true;
  reg.textContent = 'Trayendo los datos de Drive…';
  try {
    const r = await llamar({ accion: 'datos', clave, desde: per.desde, hasta: per.hasta, columnas: COLUMNAS });
    const res = calcular(preparar(r.datos));
    if (!res.nCitas) throw new Error('No hay citas guardadas en ese período.');
    let inst = document.getElementById('instalacion').value.trim();
    if (!inst) { inst = INSTALACIONES[res.codInst] || ''; document.getElementById('instalacion').value = inst; }
    vistaProduccion(res, per);
    await armarExcel(res, per, inst, document.getElementById('responsable').value.trim());
    reg.innerHTML = '<div class="ok"></div>';
    reg.firstChild.textContent = 'Listo: se descargó «Informes ' + per.etiqueta + '.xlsx» con 5 hojas.';
    window.ultimoInforme = res;
  } catch (e) {
    reg.innerHTML = '<div class="mal"></div>';
    reg.firstChild.textContent = e.message;
  } finally {
    boton.disabled = false;
  }
}

guardarCampo('instalacion', INSTALACIONES['0702210801']);
guardarCampo('responsable', 'TEC. ALEYDA BARRIOS');
document.getElementById('fechaRef').value = iso(new Date());
document.getElementById('tipo').addEventListener('change', mostrarRango);
document.getElementById('fechaRef').addEventListener('change', e => { e.target.dataset.tocado = '1'; mostrarRango(); });
document.getElementById('descargar').addEventListener('click', descargarInformes);
mostrarRango();
