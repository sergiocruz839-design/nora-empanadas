/**
 * NORA EMPANADAS — Google Apps Script para pedidos y configuración editable
 *
 * SI YA TENÍAS LA VERSIÓN ANTERIOR:
 * 1. Reemplazá todo el contenido de Code.gs por este código y tocá Guardar.
 * 2. Elegí "inicializarPlanilla" y tocá "Ejecutar" una vez (agrega las columnas
 *    de Mondongo, Matambre, Osobuco, Forma de pago y la pestaña "Configuracion"
 *    sin borrar tus pedidos anteriores).
 * 3. Tocá "Implementar" → "Administrar implementaciones" → lápiz (Editar) →
 *    Versión: "Nueva versión" → Quién tiene acceso: "Cualquier persona" → "Implementar".
 *    (Tu URL y tu clave de dueño siguen siendo exactamente las mismas.)
 *
 * PRIVACIDAD:
 * - La planilla queda privada en tu Drive.
 * - doGet devuelve SOLO la configuración pública (precios, sabores activos, si
 *   hay envío y alias/titular de transferencia). Nunca lee ni expone pedidos.
 * - Los clientes solo pueden AGREGAR pedidos nuevos (validados en el servidor).
 * - Ver pedidos, cambiar estados o editar configuración exige tu clave de dueño
 *   verificada en el servidor (hash con sal en ScriptProperties).
 */

const CONFIG = {
  HOJA_PEDIDOS: 'Pedidos',
  HOJA_RESUMEN: 'Resumen',
  HOJA_CONFIG: 'Configuracion',
  ZONA_HORARIA: 'America/Argentina/Buenos_Aires',
  PRECIO_UNIDAD_DEFAULT: 1000,
  PRECIO_DOCENA_DEFAULT: 12000,
  HORARIO_INICIO: 10,
  HORARIO_FIN: 17,
  MAX_UNIDADES_POR_SABOR: 300,
  ESTADOS: ['Pendiente', 'Confirmado', 'En camino', 'Entregado', 'Cancelado'],
  PAGADO_OPCIONES: ['No', 'Sí'],
  FORMAS_PAGO: ['Efectivo', 'Transferencia'],
  SABORES_IDS: ['pollo', 'carne', 'queso', 'mondongo', 'matambre', 'osobuco'],
  ALIAS_DEFAULT: 'ncruz294.ppay',
  TITULAR_DEFAULT: 'Nora Isabel Cruz',
};

/**
 * Ejecutar una vez para crear o actualizar las hojas "Pedidos", "Resumen"
 * y "Configuracion" sin perder los pedidos existentes.
 */
function inicializarPlanilla() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(CONFIG.ZONA_HORARIA);

  // ----- Hoja "Pedidos" (se mantienen A–O y se agregan P–S) -----
  let pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
  if (!pedidos) {
    pedidos = ss.insertSheet(CONFIG.HOJA_PEDIDOS);
  }

  const encabezados = [
    'Número de pedido', // A (1)
    'Fecha de carga',   // B (2)
    'Cliente',          // C (3)
    'Fecha de entrega', // D (4)
    'Horario',          // E (5)
    'Pollo (u)',        // F (6)
    'Carne (u)',        // G (7)
    'Queso (u)',        // H (8)
    'Ají',              // I (9)
    'Envío',            // J (10)
    'Dirección',        // K (11)
    'Total',            // L (12)
    'Estado',           // M (13)
    'Pagado',           // N (14)
    'Observaciones',    // O (15)
    'Mondongo (u)',     // P (16)
    'Matambre (u)',     // Q (17)
    'Osobuco (u)',      // R (18)
    'Forma de pago',    // S (19)
    'Teléfono',         // T (20)
  ];

  pedidos.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
  pedidos
    .getRange(1, 1, 1, encabezados.length)
    .setFontWeight('bold')
    .setBackground('#1C1917')
    .setFontColor('#FFFFFF')
    .setVerticalAlignment('middle');
  pedidos.setFrozenRows(1);
  pedidos.setRowHeight(1, 34);

  const maxFilas = Math.max(pedidos.getMaxRows(), 500);
  if (pedidos.getMaxRows() < 500) {
    pedidos.insertRowsAfter(pedidos.getMaxRows(), 500 - pedidos.getMaxRows());
  }

  const reglaEstado = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.ESTADOS, true)
    .setAllowInvalid(false)
    .build();
  pedidos.getRange(2, 13, maxFilas - 1, 1).setDataValidation(reglaEstado);

  const reglaPagado = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.PAGADO_OPCIONES, true)
    .setAllowInvalid(false)
    .build();
  pedidos.getRange(2, 14, maxFilas - 1, 1).setDataValidation(reglaPagado);

  const reglaPago = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.FORMAS_PAGO, true)
    .setAllowInvalid(false)
    .build();
  pedidos.getRange(2, 19, maxFilas - 1, 1).setDataValidation(reglaPago);

  pedidos.getRange(2, 2, maxFilas - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  pedidos.getRange(2, 4, maxFilas - 1, 1).setNumberFormat('yyyy-mm-dd');
  pedidos.getRange(2, 6, maxFilas - 1, 3).setNumberFormat('0');
  pedidos.getRange(2, 12, maxFilas - 1, 1).setNumberFormat('$#,##0');
  pedidos.getRange(2, 16, maxFilas - 1, 3).setNumberFormat('0');
  pedidos.getRange(2, 20, maxFilas - 1, 1).setNumberFormat('@');

  const anchos = [145, 135, 180, 125, 185, 85, 85, 85, 90, 70, 220, 110, 120, 85, 240, 100, 100, 95, 125, 150];
  anchos.forEach((ancho, i) => pedidos.setColumnWidth(i + 1, ancho));

  const rangoEstado = pedidos.getRange(2, 13, maxFilas - 1, 1);
  pedidos.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Pendiente')
      .setBackground('#FCF6EB')
      .setFontColor('#7A4100')
      .setRanges([rangoEstado])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Confirmado')
      .setBackground('#EFF6FF')
      .setFontColor('#1E40AF')
      .setRanges([rangoEstado])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('En camino')
      .setBackground('#F3E8FF')
      .setFontColor('#6B21A8')
      .setRanges([rangoEstado])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Entregado')
      .setBackground('#EDF7F1')
      .setFontColor('#145334')
      .setRanges([rangoEstado])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Cancelado')
      .setBackground('#FEF3F2')
      .setFontColor('#B42318')
      .setRanges([rangoEstado])
      .build(),
  ]);

  // ----- Hoja "Configuracion" (conserva valores existentes) -----
  asegurarHojaConfig(ss);

  // ----- Hoja "Resumen" -----
  let resumen = ss.getSheetByName(CONFIG.HOJA_RESUMEN);
  if (!resumen) {
    resumen = ss.insertSheet(CONFIG.HOJA_RESUMEN);
  }
  resumen.clear();

  resumen.getRange('A1:F1').merge().setValue('NORA EMPANADAS — Resumen de pedidos (sin cancelados)');
  resumen
    .getRange('A1:F1')
    .setFontWeight('bold')
    .setFontSize(13)
    .setBackground('#1C1917')
    .setFontColor('#FFFFFF');
  resumen.setRowHeight(1, 36);

  resumen.getRange('A3:B3').setValues([['Indicador', 'Valor']]).setFontWeight('bold').setBackground('#EFECE6');
  resumen.getRange('A4:A8').setValues([
    ['Pedidos activos (sin cancelados)'],
    ['Pedidos pendientes (cantidad)'],
    ['Pedidos pendientes (monto)'],
    ['Total cobrado (Pagado = Sí)'],
    ['Total por cobrar (Pagado = No)'],
  ]);

  resumen.getRange('B4').setFormula('=COUNTIFS(Pedidos!A2:A,"<>",Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B5').setFormula('=COUNTIFS(Pedidos!M2:M,"Pendiente")');
  resumen.getRange('B6').setFormula('=SUMIFS(Pedidos!L2:L,Pedidos!M2:M,"Pendiente")');
  resumen.getRange('B7').setFormula('=SUMIFS(Pedidos!L2:L,Pedidos!N2:N,"Sí",Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B8').setFormula('=SUMIFS(Pedidos!L2:L,Pedidos!N2:N,"<>Sí",Pedidos!M2:M,"<>Cancelado",Pedidos!A2:A,"<>")');
  resumen.getRange('B4:B5').setNumberFormat('0');
  resumen.getRange('B6:B8').setNumberFormat('$#,##0');

  resumen.getRange('A10:C10').setValues([['Sabor', 'Unidades', 'Docenas (equiv.)']]).setFontWeight('bold').setBackground('#EFECE6');
  resumen.getRange('A11:A17').setValues([
    ['Pollo'],
    ['Carne'],
    ['Queso'],
    ['Mondongo'],
    ['Matambre'],
    ['Osobuco'],
    ['TOTAL'],
  ]);
  resumen.getRange('B11').setFormula('=SUMIFS(Pedidos!F2:F,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B12').setFormula('=SUMIFS(Pedidos!G2:G,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B13').setFormula('=SUMIFS(Pedidos!H2:H,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B14').setFormula('=SUMIFS(Pedidos!P2:P,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B15').setFormula('=SUMIFS(Pedidos!Q2:Q,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B16').setFormula('=SUMIFS(Pedidos!R2:R,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B17').setFormula('=SUM(B11:B16)');
  for (let r = 11; r <= 17; r++) {
    resumen.getRange('C' + r).setFormula('=ROUND(B' + r + '/12,2)');
  }
  resumen.getRange('A17:C17').setFontWeight('bold').setBackground('#F7F6F3');
  resumen.getRange('B11:B17').setNumberFormat('0');
  resumen.getRange('C11:C17').setNumberFormat('0.00');

  resumen.getRange('A19:I19').merge().setValue('Ventas por fecha de entrega (sin cancelados)').setFontWeight('bold').setBackground('#EFECE6');
  resumen.getRange('A20').setFormula(
    '=IFERROR(QUERY(Pedidos!A1:S,"SELECT D, COUNT(A), SUM(F), SUM(G), SUM(H), SUM(P), SUM(Q), SUM(R), SUM(L) WHERE A IS NOT NULL AND M <> \'Cancelado\' GROUP BY D ORDER BY D ASC LABEL D \'Fecha\', COUNT(A) \'Pedidos\', SUM(F) \'Pollo\', SUM(G) \'Carne\', SUM(H) \'Queso\', SUM(P) \'Mondongo\', SUM(Q) \'Matambre\', SUM(R) \'Osobuco\', SUM(L) \'Total $\'",1),"Sin pedidos registrados aún")'
  );
  resumen.getRange('A21:A500').setNumberFormat('yyyy-mm-dd');
  resumen.getRange('B21:H500').setNumberFormat('0');
  resumen.getRange('I21:I500').setNumberFormat('$#,##0');

  [240, 120, 100, 90, 90, 95, 95, 95, 120].forEach((ancho, i) => resumen.setColumnWidth(i + 1, ancho));
}

function asegurarHojaConfig(ss) {
  let hoja = ss.getSheetByName(CONFIG.HOJA_CONFIG);
  if (!hoja) {
    hoja = ss.insertSheet(CONFIG.HOJA_CONFIG);
  }

  const defaults = [
    ['precioUnidad', CONFIG.PRECIO_UNIDAD_DEFAULT],
    ['precioDocena', CONFIG.PRECIO_DOCENA_DEFAULT],
    ['envioHabilitado', 'Sí'],
    ['aliasTransferencia', CONFIG.ALIAS_DEFAULT],
    ['titularTransferencia', CONFIG.TITULAR_DEFAULT],
    ['sabor_pollo', 'Sí'],
    ['sabor_carne', 'Sí'],
    ['sabor_queso', 'Sí'],
    ['sabor_mondongo', 'Sí'],
    ['sabor_matambre', 'Sí'],
    ['sabor_osobuco', 'Sí'],
  ];

  hoja.getRange(1, 1, 1, 2).setValues([['Clave', 'Valor']]).setFontWeight('bold').setBackground('#1C1917').setFontColor('#FFFFFF');
  hoja.setFrozenRows(1);

  const existentes = {};
  const lastRow = hoja.getLastRow();
  if (lastRow >= 2) {
    const vals = hoja.getRange(2, 1, lastRow - 1, 2).getValues();
    vals.forEach(function (row) {
      const k = String(row[0] || '').trim();
      if (k) existentes[k] = row[1];
    });
  }

  const faltantes = [];
  defaults.forEach(function (pair) {
    if (!Object.prototype.hasOwnProperty.call(existentes, pair[0])) {
      faltantes.push(pair);
    }
  });

  if (faltantes.length > 0) {
    const start = Math.max(lastRow + 1, 2);
    hoja.getRange(start, 1, faltantes.length, 2).setValues(faltantes);
  }

  hoja.setColumnWidth(1, 190);
  hoja.setColumnWidth(2, 240);
  return hoja;
}

function obtenerConfigPublica() {
  const config = {
    precioUnidad: CONFIG.PRECIO_UNIDAD_DEFAULT,
    precioDocena: CONFIG.PRECIO_DOCENA_DEFAULT,
    envioHabilitado: true,
    aliasTransferencia: CONFIG.ALIAS_DEFAULT,
    titularTransferencia: CONFIG.TITULAR_DEFAULT,
    saboresActivos: {
      pollo: true,
      carne: true,
      queso: true,
      mondongo: true,
      matambre: true,
      osobuco: true,
    },
  };

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = ss.getSheetByName(CONFIG.HOJA_CONFIG);
    if (!hoja || hoja.getLastRow() < 2) {
      return config;
    }

    const vals = hoja.getRange(2, 1, hoja.getLastRow() - 1, 2).getValues();
    const map = {};
    vals.forEach(function (row) {
      const k = String(row[0] || '').trim();
      if (k) map[k] = row[1];
    });

    const pUni = Number(map.precioUnidad);
    if (Number.isFinite(pUni) && pUni > 0) config.precioUnidad = Math.round(pUni);

    const pDoc = Number(map.precioDocena);
    if (Number.isFinite(pDoc) && pDoc > 0) config.precioDocena = Math.round(pDoc);

    if (map.envioHabilitado !== undefined) {
      config.envioHabilitado = esSi(map.envioHabilitado);
    }

    const alias = limpiarTexto(map.aliasTransferencia, 80);
    if (alias) config.aliasTransferencia = alias;

    const titular = limpiarTexto(map.titularTransferencia, 100);
    if (titular) config.titularTransferencia = titular;

    CONFIG.SABORES_IDS.forEach(function (id) {
      const k = 'sabor_' + id;
      if (map[k] !== undefined) {
        config.saboresActivos[id] = esSi(map[k]);
      }
    });
  } catch (err) {
    // Si la hoja aún no se creó, devuelve valores por defecto
  }

  return config;
}

function esSi(valor) {
  const v = String(valor || '').trim().toLowerCase();
  return v === 'sí' || v === 'si' || v === 'true' || v === '1';
}

/**
 * Endpoint GET público: devuelve SOLO configuración pública (precios, sabores,
 * envío y datos de cobro). Nunca lee ni expone los pedidos.
 */
function doGet() {
  return responderJSON({
    ok: true,
    servicio: 'Nora Empanadas - Registro de pedidos',
    config: obtenerConfigPublica(),
  });
}

/**
 * Ejecutar una sola vez desde el editor de Apps Script para guardar la clave
 * del panel de dueño como hash con sal en ScriptProperties.
 */
function configurarClaveDueno(nuevaClave) {
  const clave = String(nuevaClave || '').trim();
  if (clave.length < 6) {
    throw new Error('La clave de dueño debe tener al menos 6 caracteres.');
  }
  const salt = Utilities.getUuid().replace(/-/g, '');
  const hash = calcularHashClave(clave, salt);
  const props = PropertiesService.getScriptProperties();
  props.setProperty('OWNER_PASSWORD_SALT', salt);
  props.setProperty('OWNER_PASSWORD_HASH', hash);
}

/**
 * Atajo para ejecutar desde el botón "Ejecutar" del editor de Apps Script:
 * 1. Cambiá ESCRIBI_TU_CLAVE_AQUI por tu clave (mínimo 6 caracteres).
 * 2. Elegí "guardarMiClaveDesdeAca" arriba y tocá "Ejecutar" una vez.
 * 3. Volvé a dejar ESCRIBI_TU_CLAVE_AQUI y guardá.
 */
function guardarMiClaveDesdeAca() {
  const miClave = 'ESCRIBI_TU_CLAVE_AQUI';
  if (!miClave || miClave === 'ESCRIBI_TU_CLAVE_AQUI') {
    throw new Error('Primero reemplazá ESCRIBI_TU_CLAVE_AQUI por tu clave real.');
  }
  configurarClaveDueno(miClave);
}

/**
 * Endpoint POST:
 * - crearPedido (público)
 * - obtenerConfig (público, solo lee Configuracion)
 * - listarPedidos (clave de dueño)
 * - actualizarPedido (clave de dueño)
 * - guardarConfiguracion (clave de dueño)
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return responderJSON({ ok: false, error: 'Solicitud vacía.' });
    }

    let data;
    try {
      data = JSON.parse(e.postData.contents);
    } catch (err) {
      return responderJSON({ ok: false, error: 'Formato de datos inválido.' });
    }

    const action = String(data.action || 'crearPedido').trim();

    if (action === 'obtenerConfig') {
      return responderJSON({ ok: true, config: obtenerConfigPublica() });
    }
    if (action === 'listarPedidos') {
      return manejarListarPedidos(data);
    }
    if (action === 'actualizarPedido') {
      return manejarActualizarPedido(data);
    }
    if (action === 'guardarConfiguracion') {
      return manejarGuardarConfiguracion(data);
    }
    if (action !== 'crearPedido') {
      return responderJSON({ ok: false, error: 'Acción no permitida.' });
    }

    return manejarCrearPedido(data);
  } catch (err) {
    return responderJSON({ ok: false, error: 'Error interno del servidor.' });
  }
}

function manejarCrearPedido(data) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return responderJSON({ ok: false, error: 'El servidor está ocupado, intentá nuevamente.' });
  }

  try {
    const cfg = obtenerConfigPublica();

    const cliente = limpiarTexto(data.cliente, 100);
    if (!cliente) {
      return responderJSON({ ok: false, error: 'El nombre del cliente es obligatorio.' });
    }

    // Fecha siempre fijada al día de hoy en el servidor (sin selector manual)
    const fechaEntrega = Utilities.formatDate(new Date(), CONFIG.ZONA_HORARIA, 'yyyy-MM-dd');

    // Validación de horario (estimativo 10 a 17 hs u otro horario sujeto a confirmación)
    const otroHorario = Boolean(data.otroHorario);
    let horario = limpiarTexto(data.horario, 60);
    if (!horario) {
      return responderJSON({ ok: false, error: 'El horario es obligatorio.' });
    }
    if (!otroHorario) {
      const m = horario.match(/^(\d{1,2}):(\d{2})$/);
      if (!m) {
        return responderJSON({ ok: false, error: 'Formato de horario habitual inválido.' });
      }
      const hora = Number(m[1]);
      if (hora < CONFIG.HORARIO_INICIO || hora > CONFIG.HORARIO_FIN) {
        return responderJSON({
          ok: false,
          error: 'El horario estimativo debe estar entre las 10 y las 17 hs.',
        });
      }
      horario = String(hora).padStart(2, '0') + ':' + m[2] + ' hs (estimativo)';
    } else {
      horario = horario + ' (sujeto a confirmación)';
    }

    // Validación de cantidades de los 6 sabores
    const cantidades = {};
    let totalUnidades = 0;

    for (let i = 0; i < CONFIG.SABORES_IDS.length; i++) {
      const id = CONFIG.SABORES_IDS[i];
      const cant = enteroNoNegativo(data[id]);
      if (cant === null) {
        return responderJSON({ ok: false, error: 'Las cantidades deben ser números enteros mayores o iguales a 0.' });
      }
      if (cant > CONFIG.MAX_UNIDADES_POR_SABOR) {
        return responderJSON({ ok: false, error: 'La cantidad por sabor excede el máximo permitido.' });
      }
      if (cant > 0 && !cfg.saboresActivos[id]) {
        return responderJSON({ ok: false, error: 'El sabor "' + id + '" no está disponible en este momento.' });
      }
      cantidades[id] = cant;
      totalUnidades += cant;
    }

    if (totalUnidades <= 0) {
      return responderJSON({ ok: false, error: 'El pedido debe tener al menos 1 empanada.' });
    }

    // Aderezo
    const aji = String(data.aji || '').trim().toLowerCase();
    if (aji !== 'con ají' && aji !== 'sin ají') {
      return responderJSON({ ok: false, error: 'Opción de ají inválida.' });
    }

    // Envío (respetando si está habilitado en Configuracion)
    const envio = Boolean(data.envio);
    if (envio && !cfg.envioHabilitado) {
      return responderJSON({ ok: false, error: 'El envío a domicilio no está disponible en este momento.' });
    }
    const direccion = envio ? limpiarTexto(data.direccion, 200) : '';
    if (envio && !direccion) {
      return responderJSON({ ok: false, error: 'La dirección es obligatoria cuando se solicita envío.' });
    }

    // Forma de pago
    const formaPagoRaw = String(data.formaPago || 'Efectivo').trim();
    if (CONFIG.FORMAS_PAGO.indexOf(formaPagoRaw) === -1) {
      return responderJSON({ ok: false, error: 'Forma de pago inválida.' });
    }

    const observaciones = limpiarTexto(data.observaciones || '', 400);
    const telefono = limpiarTelefono(data.telefono);

    // Recálculo estricto del total en el servidor usando los precios de Configuracion
    const docenas = Math.floor(totalUnidades / 12);
    const sueltas = totalUnidades % 12;
    const totalCalculado = docenas * cfg.precioDocena + sueltas * cfg.precioUnidad;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
    if (!pedidos) {
      inicializarPlanilla();
      pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
    }

    const numeroPedido = siguienteNumeroPedido();
    const fechaCarga = new Date();

    const fila = [
      numeroPedido,                    // A
      fechaCarga,                      // B
      sanitizarCelda(cliente),         // C
      fechaEntrega,                    // D
      sanitizarCelda(horario),         // E
      cantidades.pollo,                // F
      cantidades.carne,                // G
      cantidades.queso,                // H
      aji === 'con ají' ? 'Con ají' : 'Sin ají', // I
      envio ? 'Sí' : 'No',             // J
      sanitizarCelda(direccion),       // K
      totalCalculado,                  // L
      'Pendiente',                     // M
      'No',                            // N
      sanitizarCelda(observaciones),   // O
      cantidades.mondongo,             // P
      cantidades.matambre,             // Q
      cantidades.osobuco,              // R
      formaPagoRaw,                    // S
      sanitizarCelda(telefono),        // T
    ];

    pedidos.appendRow(fila);
    const ultimaFila = pedidos.getLastRow();

    const reglaEstado = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.ESTADOS, true)
      .setAllowInvalid(false)
      .build();
    const reglaPagado = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.PAGADO_OPCIONES, true)
      .setAllowInvalid(false)
      .build();
    const reglaPago = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.FORMAS_PAGO, true)
      .setAllowInvalid(false)
      .build();

    pedidos.getRange(ultimaFila, 2).setNumberFormat('dd/mm/yyyy hh:mm');
    pedidos.getRange(ultimaFila, 4).setNumberFormat('yyyy-mm-dd');
    pedidos.getRange(ultimaFila, 12).setNumberFormat('$#,##0');
    pedidos.getRange(ultimaFila, 13).setDataValidation(reglaEstado);
    pedidos.getRange(ultimaFila, 14).setDataValidation(reglaPagado);
    pedidos.getRange(ultimaFila, 19).setDataValidation(reglaPago);
    pedidos.getRange(ultimaFila, 20).setNumberFormat('@');

    return responderJSON({
      ok: true,
      numeroPedido: numeroPedido,
      total: totalCalculado,
      fechaEntrega: fechaEntrega,
    });
  } finally {
    lock.releaseLock();
  }
}

function manejarListarPedidos(data) {
  const auth = verificarClaveDueno(data.clave);
  if (!auth.ok) {
    return responderJSON(auth);
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
  const config = obtenerConfigPublica();

  if (!pedidos || pedidos.getLastRow() < 2) {
    return responderJSON({ ok: true, pedidos: [], config: config });
  }

  const ultimaFila = pedidos.getLastRow();
  const valores = pedidos.getRange(2, 1, ultimaFila - 1, 20).getValues();
  const lista = [];

  for (let i = 0; i < valores.length; i++) {
    const fila = valores[i];
    const numeroPedido = String(fila[0] || '').trim();
    if (!numeroPedido) continue;

    lista.push({
      numeroPedido: numeroPedido,
      fechaCarga: formatearCeldaFecha(fila[1], 'dd/MM/yyyy HH:mm'),
      cliente: String(fila[2] || ''),
      fechaEntrega: formatearCeldaFecha(fila[3], 'yyyy-MM-dd'),
      horario: String(fila[4] || ''),
      pollo: Number(fila[5] || 0),
      carne: Number(fila[6] || 0),
      queso: Number(fila[7] || 0),
      aji: String(fila[8] || 'Sin ají'),
      envio: String(fila[9] || 'No'),
      direccion: String(fila[10] || ''),
      total: Number(fila[11] || 0),
      estado: String(fila[12] || 'Pendiente'),
      pagado: String(fila[13] || 'No'),
      observaciones: String(fila[14] || ''),
      mondongo: Number(fila[15] || 0),
      matambre: Number(fila[16] || 0),
      osobuco: Number(fila[17] || 0),
      formaPago: String(fila[18] || 'Efectivo'),
      telefono: String(fila[19] || '').trim(),
    });
  }

  lista.reverse();

  return responderJSON({ ok: true, pedidos: lista, config: config });
}

function manejarActualizarPedido(data) {
  const auth = verificarClaveDueno(data.clave);
  if (!auth.ok) {
    return responderJSON(auth);
  }

  const numeroPedido = String(data.numeroPedido || '').trim();
  if (!/^NE-\d+$/.test(numeroPedido)) {
    return responderJSON({ ok: false, error: 'Número de pedido inválido.' });
  }

  const tieneEstado = Object.prototype.hasOwnProperty.call(data, 'estado') && data.estado !== '';
  const tienePagado = Object.prototype.hasOwnProperty.call(data, 'pagado') && data.pagado !== '';
  if (!tieneEstado && !tienePagado) {
    return responderJSON({ ok: false, error: 'No se especificaron cambios para actualizar.' });
  }

  let nuevoEstado = '';
  if (tieneEstado) {
    nuevoEstado = String(data.estado).trim();
    if (CONFIG.ESTADOS.indexOf(nuevoEstado) === -1) {
      return responderJSON({ ok: false, error: 'Estado no válido.' });
    }
  }

  let nuevoPagado = '';
  if (tienePagado) {
    nuevoPagado = String(data.pagado).trim();
    if (CONFIG.PAGADO_OPCIONES.indexOf(nuevoPagado) === -1) {
      return responderJSON({ ok: false, error: 'Valor de pago no válido.' });
    }
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return responderJSON({ ok: false, error: 'El servidor está ocupado, intentá nuevamente.' });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
    if (!pedidos || pedidos.getLastRow() < 2) {
      return responderJSON({ ok: false, error: 'Pedido no encontrado.' });
    }

    const ultimaFila = pedidos.getLastRow();
    const numeros = pedidos.getRange(2, 1, ultimaFila - 1, 1).getValues();
    let filaEncontrada = -1;
    for (let i = 0; i < numeros.length; i++) {
      if (String(numeros[i][0] || '').trim() === numeroPedido) {
        filaEncontrada = i + 2;
        break;
      }
    }

    if (filaEncontrada === -1) {
      return responderJSON({ ok: false, error: 'Pedido no encontrado.' });
    }

    if (tieneEstado) {
      pedidos.getRange(filaEncontrada, 13).setValue(nuevoEstado);
    }
    if (tienePagado) {
      pedidos.getRange(filaEncontrada, 14).setValue(nuevoPagado);
    }

    return responderJSON({
      ok: true,
      numeroPedido: numeroPedido,
      estado: String(pedidos.getRange(filaEncontrada, 13).getValue() || 'Pendiente'),
      pagado: String(pedidos.getRange(filaEncontrada, 14).getValue() || 'No'),
    });
  } finally {
    lock.releaseLock();
  }
}

function manejarGuardarConfiguracion(data) {
  const auth = verificarClaveDueno(data.clave);
  if (!auth.ok) {
    return responderJSON(auth);
  }

  const incoming = data.config || {};
  const precioUnidad = enteroPositivo(incoming.precioUnidad, 1000000);
  const precioDocena = enteroPositivo(incoming.precioDocena, 10000000);
  if (precioUnidad === null || precioDocena === null) {
    return responderJSON({ ok: false, error: 'Los precios deben ser números enteros mayores a 0.' });
  }

  const envioHabilitado = Boolean(incoming.envioHabilitado);
  const aliasTransferencia = limpiarTexto(incoming.aliasTransferencia, 80);
  const titularTransferencia = limpiarTexto(incoming.titularTransferencia, 100);
  if (!aliasTransferencia || !titularTransferencia) {
    return responderJSON({ ok: false, error: 'El alias y el nombre del titular son obligatorios.' });
  }

  const saboresIncoming = incoming.saboresActivos || {};
  const saboresActivos = {};
  CONFIG.SABORES_IDS.forEach(function (id) {
    saboresActivos[id] = Boolean(saboresIncoming[id]);
  });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return responderJSON({ ok: false, error: 'El servidor está ocupado, intentá nuevamente.' });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = asegurarHojaConfig(ss);

    const filas = [
      ['precioUnidad', precioUnidad],
      ['precioDocena', precioDocena],
      ['envioHabilitado', envioHabilitado ? 'Sí' : 'No'],
      ['aliasTransferencia', sanitizarCelda(aliasTransferencia)],
      ['titularTransferencia', sanitizarCelda(titularTransferencia)],
      ['sabor_pollo', saboresActivos.pollo ? 'Sí' : 'No'],
      ['sabor_carne', saboresActivos.carne ? 'Sí' : 'No'],
      ['sabor_queso', saboresActivos.queso ? 'Sí' : 'No'],
      ['sabor_mondongo', saboresActivos.mondongo ? 'Sí' : 'No'],
      ['sabor_matambre', saboresActivos.matambre ? 'Sí' : 'No'],
      ['sabor_osobuco', saboresActivos.osobuco ? 'Sí' : 'No'],
    ];

    const lastRow = hoja.getLastRow();
    if (lastRow >= 2) {
      hoja.getRange(2, 1, lastRow - 1, 2).clearContent();
    }
    hoja.getRange(2, 1, filas.length, 2).setValues(filas);

    return responderJSON({
      ok: true,
      config: {
        precioUnidad: precioUnidad,
        precioDocena: precioDocena,
        envioHabilitado: envioHabilitado,
        aliasTransferencia: aliasTransferencia,
        titularTransferencia: titularTransferencia,
        saboresActivos: saboresActivos,
      },
    });
  } finally {
    lock.releaseLock();
  }
}

/* =====================================================================
 * FUNCIONES AUXILIARES
 * ===================================================================== */
function calcularHashClave(clave, salt) {
  let digest = salt + ':' + clave;
  for (let i = 0; i < 600; i++) {
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, digest, Utilities.Charset.UTF_8);
    digest = bytes
      .map(function (b) {
        const v = b < 0 ? b + 256 : b;
        return ('0' + v.toString(16)).slice(-2);
      })
      .join('');
  }
  return digest;
}

function compararSeguro(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) {
    return false;
  }
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function verificarClaveDueno(claveRecibida) {
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty('OWNER_PASSWORD_SALT');
  const hashGuardado = props.getProperty('OWNER_PASSWORD_HASH');
  if (!salt || !hashGuardado) {
    return {
      ok: false,
      error: 'Todavía no se configuró la clave de dueño. Ejecutá guardarMiClaveDesdeAca en Apps Script.',
    };
  }
  const clave = String(claveRecibida || '').trim();
  if (!clave) {
    return { ok: false, error: 'Ingresá la clave de dueño.' };
  }
  const hashCalculado = calcularHashClave(clave, salt);
  if (!compararSeguro(hashCalculado, hashGuardado)) {
    return { ok: false, error: 'Clave incorrecta.' };
  }
  return { ok: true };
}

function formatearCeldaFecha(valor, formato) {
  if (valor instanceof Date) {
    return Utilities.formatDate(valor, CONFIG.ZONA_HORARIA, formato);
  }
  return String(valor || '').trim();
}

function siguienteNumeroPedido() {
  const props = PropertiesService.getScriptProperties();
  const actual = Number(props.getProperty('ULTIMO_NUMERO_PEDIDO') || '0') + 1;
  props.setProperty('ULTIMO_NUMERO_PEDIDO', String(actual));
  return 'NE-' + String(actual).padStart(4, '0');
}

function enteroNoNegativo(valor) {
  if (valor === '' || valor === null || valor === undefined) return 0;
  const n = Number(valor);
  if (!Number.isFinite(n) || !Number.isInteger(n) || n < 0) return null;
  return n;
}

function enteroPositivo(valor, maxVal) {
  const n = Number(valor);
  if (!Number.isFinite(n) || !Number.isInteger(n) || n <= 0 || n > maxVal) return null;
  return n;
}

function limpiarTexto(valor, maxLen) {
  return String(valor || '').replace(/\r?\n/g, ' ').trim().slice(0, maxLen);
}

function limpiarTelefono(valor) {
  return String(valor || '').replace(/[^\d+\-\s()]/g, '').replace(/\s+/g, ' ').trim().slice(0, 30);
}

// Previene inyección de fórmulas en Google Sheets si un texto empieza con =, +, -, @
function sanitizarCelda(texto) {
  if (!texto) return '';
  if (/^[=+\-@\t\r]/.test(texto)) {
    return "'" + texto;
  }
  return texto;
}

function responderJSON(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}
