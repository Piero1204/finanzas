/* Ajustes para la versión local (se ejecuta DESPUÉS del código del sistema) */
CONFIG.CUENTAS_POR_MONEDA = { PEN: ['Efectivo'], USD: [], EUR: [] };
CONFIG.CENTROS_COSTO = ['Personal'];
CONFIG.API_TIPO_CAMBIO_URL = 'https://open.er-api.com/v6/latest/PEN';

function poblarReglasCategorizacionIniciales(ss) {
  ss = ss || getSS_();
  const hoja = ss.getSheetByName('ReglasCategorizacion');
  if (hoja.getLastRow() > 1) return;
  const reglas = [
    ['taxi', 'Transporte', 'Taxi', 'Personal', 2], ['uber', 'Transporte', 'Uber', 'Personal', 2], ['bus', 'Transporte', 'Bus', 'Personal', 2],
    ['gasolina', 'Transporte', 'Combustible', 'Personal', 2], ['almuerzo', 'Alimentacion', 'Almuerzo', 'Personal', 2], ['cena', 'Alimentacion', 'Cena', 'Personal', 2],
    ['desayuno', 'Alimentacion', 'Desayuno', 'Personal', 2], ['mercado', 'Alimentacion', 'Mercado', 'Personal', 2], ['supermercado', 'Alimentacion', 'Supermercado', 'Personal', 2],
    ['delivery', 'Alimentacion', 'Delivery', 'Personal', 1], ['pedidosya', 'Alimentacion', 'Delivery', 'Personal', 1], ['rappi', 'Alimentacion', 'Delivery', 'Personal', 1],
    ['netflix', 'Entretenimiento', 'Netflix', 'Personal', 1], ['spotify', 'Entretenimiento', 'Spotify', 'Personal', 1], ['luz', 'Servicios', 'Luz', 'Personal', 2],
    ['agua', 'Servicios', 'Agua', 'Personal', 3], ['internet', 'Servicios', 'Internet', 'Personal', 2], ['celular', 'Servicios', 'Celular', 'Personal', 2],
    ['farmacia', 'Salud', 'Farmacia', 'Personal', 2], ['doctor', 'Salud', 'Consulta', 'Personal', 2], ['gym', 'Salud', 'Gimnasio', 'Personal', 1],
    ['sueldo', 'Sueldo', '', 'Personal', 1]
  ];
  hoja.getRange(2, 1, reglas.length, 6).setValues(reglas.map(function (r, i) { return [i + 1].concat(r); }));
}

function migrarTarjetasLegado_(h) { /* sin tarjeta por defecto: cada persona crea la suya */ }

SYSTEM_ASESOR_ = 'Eres el asesor financiero personal de un usuario que vive en Perú y maneja soles, dólares y euros. ' + SYSTEM_ASESOR_.replace(/^[^.]*\.[^.]*\.\s*/, '');

(function () {
  const original = actualizarTipoCambioReferencial;
  const urls = ['https://open.er-api.com/v6/latest/PEN', 'https://api.exchangerate-api.com/v4/latest/PEN'];
  actualizarTipoCambioReferencial = function () {
    for (let i = 0; i < urls.length; i++) {
      CONFIG.API_TIPO_CAMBIO_URL = urls[i];
      const antes = getHoja_('TipoCambioReferencial').getLastRow();
      original();
      if (getHoja_('TipoCambioReferencial').getLastRow() > antes) return true;
    }
    return false;
  };
})();

/** Tareas del día al abrir la app (en la nube las hacían los disparadores automáticos) */
function tareasLocales_() {
  asegurarEstructura_();
  const hoy = Utilities.formatDate(new Date(), '', 'yyyy-MM-dd');
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('LOCAL_TAREAS_DIA') === hoy) return false;
  ejecutarSeguro_('Recurrentes', procesarRecurrentesDelDia);
  ejecutarSeguro_('TipoCambio', actualizarTipoCambioReferencial);
  p.setProperty('LOCAL_TAREAS_DIA', hoy);
  return true;
}

function medioGastoPorDefecto_(moneda) {
  const m = String(getAjuste_('medio.gasto.' + moneda, 'Efectivo'));
  return ['Tarjeta', 'Efectivo', 'Debito'].indexOf(m) !== -1 ? m : 'Efectivo';
}
function medioIngresoPorDefecto_(moneda) {
  return getAjuste_('medio.ingreso.' + moneda, 'Efectivo') === 'Debito' ? 'Debito' : 'Efectivo';
}

// ---------------- datos para reportes, avisos y exportación a Google Sheets ----------------
function dmy_(d) { return d.getDate() + '/' + (d.getMonth() + 1); }

function api_datosReporte(a) {
  const ref = a.fecha ? fecha_(a.fecha) : new Date();
  const movs = leerMovimientos_();
  const anual = a.tipo === 'anual';
  const rango = obtenerRangoFecha_(anual ? 'Anual' : 'Mensual', ref);
  const an = analizarPeriodo_(rango, movs);
  const capIni = capitalAntesDe_(rango.inicio, movs), capFin = capitalAntesDe_(new Date(rango.fin.getTime() + 1), movs);
  const out = { tipo: anual ? 'anual' : 'mensual', titulo: anual ? 'Año ' + ref.getFullYear() : nombreMes_(ref) + ' ' + ref.getFullYear(), capIni: capIni, capFin: capFin, ingresos: an.ingresos, egresos: an.egresos, totales: an.totales, porCategoria: an.porCategoria };
  const tasa = obtenerUltimaTasaReferencial_();
  if (!anual) {
    out.metas = {}; out.faltan = {};
    CONFIG.MONEDAS.forEach(function (k) { const p = calcularProgresoMeta('Mensual', k, ref, movs); out.metas[k] = p.meta; out.faltan[k] = p.meta > 0 ? p.falta : 0; });
    out.secciones = {};
    Object.keys(an.secciones).forEach(function (s) {
      out.secciones[s] = an.secciones[s].map(function (m) { return { f: dmy_(m.efectiva), d: m.descripcion || '(sin descripción)', m: m.moneda, v: m.monto }; });
    });
  } else {
    out.meses = [];
    for (let mes = 0; mes < 12; mes++) {
      const x = analizarPeriodo_(obtenerRangoFecha_('Mensual', new Date(ref.getFullYear(), mes, 15)), movs);
      out.meses.push({ mes: MESES_ES[mes].charAt(0).toUpperCase() + MESES_ES[mes].slice(1), ing: x.ingresos, egr: x.egresos });
    }
    out.distribucion = ['Gastos personales', 'Inversión', 'Gastos fijos'].map(function (s) {
      return { s: s, v: redondear_(CONFIG.MONEDAS.reduce(function (acc, k) { return acc + convertirAPEN_(an.totales[s][k], k, tasa); }, 0)) };
    });
  }
  return out;
}

function api_datosAvisos() {
  const prog = listarProgramados_('Pendiente').concat(proximosRecurrentes_()).map(function (p) {
    return { fecha: fechaISO_(p.fecha), descripcion: p.descripcion || p.categoria || '', monto: p.monto, moneda: p.moneda, tipo: p.tipo, atrasado: !!p.atrasado };
  });
  const tj = leerTarjetas_().filter(function (t) { return t.activa; }).map(function (t) { return { banco: t.banco, cierre: t.cierre, cobro: t.cobro }; });
  return { programados: prog, tarjetas: tj, hoy: fechaISO_(new Date()) };
}

const HOJAS_EXPORTAR_ = ['Movimientos', 'Cuentas', 'Presupuestos', 'MetasAhorro', 'Programados', 'Recurrentes', 'PrestamosOtorgados', 'Deudas', 'CronogramaCuotas', 'Inversiones', 'Tarjetas', 'Categorias'];
function api_datosHoja() {
  const ss = getSS_(), out = [];
  HOJAS_EXPORTAR_.forEach(function (n) {
    const h = ss.getSheetByName(n);
    if (!h || h.getLastRow() < 1) return;
    const w = h.getLastColumn();
    const v = h.getRange(1, 1, h.getLastRow(), w).getValues().map(function (f) {
      return f.map(function (c) {
        if (c instanceof Date) return Utilities.formatDate(c, '', 'yyyy-MM-dd HH:mm');
        return c === null || c === undefined ? '' : c;
      });
    });
    out.push({ nombre: n, valores: v });
  });
  return out;
}


/* El historial muestra el cargo completo; los reportes conservan el monto personal. */
(function () {
  const original = movimientoParaApp_;
  movimientoParaApp_ = function (m, nombres) {
    const r = original(m, nombres);
    if (compraReembolsable_(m)) r.reembolsable = true;
    const division = String(m.notas || '').match(RE_DIVIDIDO_);
    if (division) r.totalDividido = numero_(division[2]);
    const salida = m.tipo === 'Transferencia' && m.monto < 0 &&
      String(m.notas || '').match(/Ref\. PrestamoOtorgado #(\d+)(?:\D|$)/);
    if (salida) {
      const deuda = buscarFilaPorId_('PrestamosOtorgados', salida[1]);
      if (deuda && deuda.fila[13]) r.cargoDeDivision = deuda.fila[13];
    }
    return r;
  };
})();


/* Inicio usa las cotizaciones guardadas. La pantalla Bolsa actualiza sus precios al abrirla. */
(function () {
  const dashboard = api_dashboard;
  api_dashboard = function (args, usuario) {
    const refrescar = actualizarCotizaciones_;
    actualizarCotizaciones_ = leerCotizaciones_;
    try {
      const datos = dashboard(args, usuario);
      const hoy = new Date();
      const inicio = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate() - 89);
      const tasa = obtenerUltimaTasaReferencial_();
      const totales = { ingresos: 0, gastos: 0 };
      leerMovimientos_().forEach(function (m) {
        if (m.fecha < inicio || m.fecha > hoy || compraReembolsable_(m)) return;
        if (esIngreso_(m.tipo)) totales.ingresos += convertirAPEN_(m.monto, m.moneda, tasa);
        if (esGasto_(m.tipo)) totales.gastos += convertirAPEN_(m.monto, m.moneda, tasa);
      });
      datos.promedios90 = totales;
      return datos;
    } finally {
      actualizarCotizaciones_ = refrescar;
    }
  };
})();


/* El resumen de hábitos se puede leer sin esperar a la IA. */
(function () {
  const perfil = api_perfil;
  api_perfil = function (args) {
    if (!args || !args.soloDatos) return perfil(args);
    const proveedor = iaProveedor_;
    const disponible = !!proveedor();
    iaProveedor_ = function () { return null; };
    try {
      const datos = perfil(args);
      datos.iaDisponible = disponible;
      return datos;
    } finally {
      iaProveedor_ = proveedor;
    }
  };
})();

perfilNarrativa_ = function (o, arquetipo, hallazgos) {
  let psico = null;
  try { const ana = ANA_; psico = psicoParaIA_(); ANA_ = ana; } catch (e) { /* sin psicología se analiza igual */ }
  const instrucciones = 'Eres un analista de psicología del dinero. Interpreta en español peruano, de tú, con calidez y franqueza, los hábitos y creencias de una persona a partir de datos. ' +
    'No diagnostiques, no uses etiquetas clínicas ni presentes emociones o causas como hechos: di "puede ser" y da siempre otra explicación posible. ' +
    'No recites los indicadores: conéctalos. Busca qué necesidad (seguridad, libertad, reconocimiento, cuidado de otros, disfrute) une los patrones, y dónde lo que la persona cree choca con lo que hace. ' +
    'Si no hay cuestionario, dilo en una frase y apóyate solo en la conducta. Usa solo cifras que estén en los datos. No recomiendes inversiones concretas. ' +
    'Responde solo JSON: {"titulo":"una frase propia, no genérica","resumen":"4 a 6 frases","motor":"qué parece moverte, con su evidencia y una explicación alternativa",' +
    '"tensiones":["hasta 3: creencia o hábito contra otro, con evidencia"],"punto_ciego":"algo que los datos sugieren y la persona quizá no ve","fortaleza":"algo que ya hace bien y cómo usarlo",' +
    '"preguntas":["2 preguntas abiertas para reflexionar"],"siguiente_paso":"experimento de una semana, concreto y medible"}. Todos los valores son texto.';
  const evidencia = { arquetipo: arquetipo, indicadores: o.indicadores, mensual: o.mensual, psicologia: psico };
  return iaJSON_(instrucciones, JSON.stringify(evidencia), 2600);
};

/* Los detalles abiertos desde el resumen usan la fecha contable del mismo resumen. */
(function () {
  const movimientos = api_movimientos, categoria = api_categoria;
  api_movimientos = function (args) {
    if (args.criterioFecha !== 'efectiva' && !args.soloIngresosGastos && args.tipo !== 'Gastos') return movimientos(args);
    const leer = leerMovimientos_;
    const desde = args.criterioFecha === 'efectiva' ? fecha_(args.desde) : null;
    const hasta = args.criterioFecha === 'efectiva' ? fecha_(args.hasta) : null;
    if (hasta) hasta.setHours(23, 59, 59, 999);
    leerMovimientos_ = function () { return leer().filter(function (m) {
      return (!(args.soloIngresosGastos || args.tipo === 'Gastos') || !compraReembolsable_(m)) &&
        (!args.soloIngresosGastos || esIngreso_(m.tipo) || esGasto_(m.tipo)) &&
        (!args.subcategoria || (String(m.subcategoria || '').trim() || 'Sin subcategoría') === args.subcategoria) &&
        (!desde || m.efectiva >= desde) && (!hasta || m.efectiva <= hasta);
    }); };
    try {
      return movimientos(Object.assign({}, args, { subcategoria: '' }, args.criterioFecha === 'efectiva' ? { desde: '', hasta: '' } : {}));
    } finally { leerMovimientos_ = leer; }
  };
  api_categoria = function (args) {
    const leer = leerMovimientos_;
    leerMovimientos_ = function () { return leer().filter(function (m) { return !compraReembolsable_(m) && (!args.moneda || m.moneda === args.moneda); }); };
    try {
      return categoria(args);
    } finally { leerMovimientos_ = leer; }
  };
})();


/* Desglose local con el mismo corte contable que usa el resumen principal. */
function api_detalleResumen(a) {
  const desde = fecha_(a.desde), hasta = fecha_(a.hasta);
  if (desde) desde.setHours(0, 0, 0, 0);
  if (hasta) hasta.setHours(23, 59, 59, 999);
  const ahora = new Date(), tasa = obtenerUltimaTasaReferencial_();
  let ingresos = 0, gastos = 0;
  const subcategorias = Object.create(null);
  const filas = leerMovimientos_().filter(function (m) {
    const ingreso = esIngreso_(m.tipo), gasto = esGasto_(m.tipo);
    if (compraReembolsable_(m) || (!ingreso && !gasto) || !CONFIG.MONEDAS.includes(m.moneda) || (a.moneda && m.moneda !== a.moneda)) return false;
    if (a.tipo === 'Gastos' && !gasto || a.tipo === 'Ingresos' && !ingreso ||
        a.tipo === 'Ingreso Activo' && (!ingreso || m.tipo === 'Ingreso Pasivo') ||
        a.tipo === 'Ingreso Pasivo' && m.tipo !== 'Ingreso Pasivo') return false;
    const fecha = a.rango === '90' ? m.fecha : m.efectiva;
    if ((desde && fecha < desde) || (hasta && fecha > hasta) || (a.rango === '90' && fecha > ahora)) return false;
    if (a.categoria && (m.categoria || 'Sin categoría') !== a.categoria) return false;
    const sub = String(m.subcategoria || '').trim() || 'Sin subcategoría';
    if (a.subcategoria && sub !== a.subcategoria) return false;
    const valor = a.moneda ? m.monto : convertirAPEN_(m.monto, m.moneda, tasa);
    if (ingreso) ingresos += valor; else gastos += valor;
    const x = subcategorias[sub] || (subcategorias[sub] = { sub: sub, total: 0, n: 0 });
    x.total += valor; x.n++;
    return true;
  });
  const nombres = mapaNombresCuentas_();
  return {
    ingresos: redondear_(ingresos), gastos: redondear_(gastos),
    subcategorias: Object.values(subcategorias).sort(function (a, b) { return b.total - a.total; }),
    items: filas.sort(function (a, b) { return b.efectiva - a.efectiva || numero_(b.id) - numero_(a.id); })
      .map(function (m) { return movimientoParaApp_(m, nombres); })
  };
}

/** El cargo de tarjeta permanece en el historial. Solo se excluye del gasto personal. */
function compraReembolsable_(m) {
  return esGasto_(m.tipo) && !RE_DIVIDIDO_.test(String(m.notas || '')) && esCompraParaOtro_(m);   // misma regla que la hoja (los intereses sí son gasto tuyo)
}

(function () {
  const personales = function (movs) { return (movs || leerMovimientos_()).filter(function (m) { return !compraReembolsable_(m); }); };
  const resumen = resumenPeriodo_, series = seriesMensuales_, distribucion = distribucionIngresos_;
  resumenPeriodo_ = function (periodo, fecha, movs, tasa) { return resumen(periodo, fecha, personales(movs), tasa); };
  seriesMensuales_ = function (movs, tasa, n) { return series(personales(movs), tasa, n); };
  distribucionIngresos_ = function (periodo, fecha, movs, tasa) { return distribucion(periodo, fecha, personales(movs), tasa); };
  const presupuesto = obtenerEstadoPresupuestos_, fondo = fondoEmergencia_;
  obtenerEstadoPresupuestos_ = function (fecha, movs) { return presupuesto(fecha, personales(movs)); };
  fondoEmergencia_ = function (movs, tasa) { return fondo(personales(movs), tasa); };
  const sinReembolsables = function (fn) { return function (args) {
    const leer = leerMovimientos_;
    leerMovimientos_ = function () { return personales(leer()); };
    try { return fn(args); } finally { leerMovimientos_ = leer; }
  }; };
  api_plan = sinReembolsables(api_plan);
  api_datosReporte = sinReembolsables(api_datosReporte);
  api_recomendaciones = sinReembolsables(api_recomendaciones);
  api_perfil = sinReembolsables(api_perfil);
  api_analista = sinReembolsables(api_analista);
  const detalle = api_detalleMovimiento;
  api_detalleMovimiento = function (args) {
    const m = detalle(args);
    if (compraReembolsable_({ medio: m.medio, tipo: m.tipo, notas: m.notas })) m.reembolsable = true;
    return m;
  };
})();


/* Flash-Lite es una alternativa temprana si el modelo configurado está saturado. */
(function () {
  const modelos = geminiModelos_;
  geminiModelos_ = function () {
    const lista = modelos();
    const preferido = lista[0] || geminiModelo_();
    const ligero = lista.find(function (nombre) { return /flash-lite/.test(nombre); }) || 'gemini-flash-lite-latest';
    return Array.from(new Set([preferido, ligero].concat(lista))).slice(0, 5);
  };
})();
