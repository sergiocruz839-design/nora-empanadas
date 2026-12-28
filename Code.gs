/**
 * NORA EMPANADAS — Google Apps Script para registrar pedidos en Google Sheets
 *
 * CÓMO INSTALARLO:
 * 1. Creá una planilla nueva en Google Sheets (en tu Google Drive).
 * 2. Abrí Extensiones → Apps Script.
 * 3. Borrá el contenido de Code.gs y pegá este código completo. Guardá.
 * 4. Seleccioná la función "inicializarPlanilla" arriba y tocá "Ejecutar"
 *    una sola vez (aceptá los permisos que pide Google).
 *    Esto crea las hojas "Pedidos" y "Resumen" con encabezados, menús
 *    desplegables, formato de moneda y fórmulas automáticas.
 * 5. (Opcional, para el Panel de dueño) Ejecutá una vez la función
 *    "configurarClaveDueno" reemplazando el texto de ejemplo por tu propia clave
 *    secreta. Esa clave se guarda cifrada (hash con sal) dentro del servidor de
 *    Google Apps Script y nunca queda escrita en index.html.
 * 6. Tocá "Implementar" → "Nueva implementación" → tipo "Aplicación web".
 *    - Ejecutar como: "Yo" (tu cuenta).
 *    - Quién tiene acceso: "Cualquier persona".
 * 7. Copiá la URL de la aplicación web (termina en /exec) y pegala en
 *    CONFIG.APPS_SCRIPT_URL dentro del archivo index.html.
 *
 * PRIVACIDAD:
 * - La planilla queda privada en tu Drive.
 * - Los clientes solo pueden AGREGAR pedidos nuevos (validados en el servidor).
 * - Leer pedidos o cambiar su estado exige la clave privada del dueño verificada
 *   en el servidor.
 * - doGet NO lee ni devuelve pedidos.
 */

const CONFIG = {
  HOJA_PEDIDOS: 'Pedidos',
  HOJA_RESUMEN: 'Resumen',
  ZONA_HORARIA: 'America/Argentina/Buenos_Aires',
  PRECIO_UNIDAD: 1000,
  PRECIO_DOCENA: 12000,
  HORARIO_INICIO: 9,
  HORARIO_FIN: 18,
  MAX_UNIDADES_POR_SABOR: 300,
  ESTADOS: ['Pendiente', 'Confirmado', 'En camino', 'Entregado', 'Cancelado'],
  PAGADO_OPCIONES: ['No', 'Sí'],

  // Feriados nacionales de Argentina (mantener sincronizada con index.html)
  FERIADOS_ARGENTINA: {
    // 2026
    '2026-01-01': 'Año Nuevo',
    '2026-02-16': 'Carnaval',
    '2026-02-17': 'Carnaval',
    '2026-03-24': 'Día de la Memoria por la Verdad y la Justicia',
    '2026-04-02': 'Día de los Veteranos y Caídos en Malvinas',
    '2026-04-03': 'Viernes Santo',
    '2026-05-01': 'Día del Trabajador',
    '2026-05-25': 'Revolución de Mayo',
    '2026-06-15': 'Paso a la Inmortalidad del Gral. Güemes',
    '2026-06-20': 'Día de la Bandera',
    '2026-07-09': 'Día de la Independencia',
    '2026-08-17': 'Paso a la Inmortalidad del Gral. San Martín',
    '2026-10-12': 'Día del Respeto a la Diversidad Cultural',
    '2026-11-23': 'Día de la Soberanía Nacional',
    '2026-12-08': 'Inmaculada Concepción de María',
    '2026-12-25': 'Navidad',

    // 2027
    '2027-01-01': 'Año Nuevo',
    '2027-02-08': 'Carnaval',
    '2027-02-09': 'Carnaval',
    '2027-03-24': 'Día de la Memoria por la Verdad y la Justicia',
    '2027-03-26': 'Viernes Santo',
    '2027-04-02': 'Día de los Veteranos y Caídos en Malvinas',
    '2027-05-01': 'Día del Trabajador',
    '2027-05-25': 'Revolución de Mayo',
    '2027-06-17': 'Paso a la Inmortalidad del Gral. Güemes',
    '2027-06-20': 'Día de la Bandera',
    '2027-07-09': 'Día de la Independencia',
    '2027-08-16': 'Paso a la Inmortalidad del Gral. San Martín',
    '2027-10-11': 'Día del Respeto a la Diversidad Cultural',
    '2027-11-22': 'Día de la Soberanía Nacional',
    '2027-12-08': 'Inmaculada Concepción de María',
    '2027-12-25': 'Navidad',

    // 2028 (para detectar la víspera del 31/12/2027)
    '2028-01-01': 'Año Nuevo',
  },
};

/**
 * Ejecutar una sola vez desde el editor de Apps Script.
 */
function inicializarPlanilla() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(CONFIG.ZONA_HORARIA);

  // ----- Hoja "Pedidos" -----
  let pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
  if (!pedidos) {
    pedidos = ss.insertSheet(CONFIG.HOJA_PEDIDOS);
  }

  const encabezados = [
    'Número de pedido',
    'Fecha de carga',
    'Cliente',
    'Fecha de entrega',
    'Horario',
    'Pollo (u)',
    'Carne (u)',
    'Queso (u)',
    'Ají',
    'Envío',
    'Dirección',
    'Total',
    'Estado',
    'Pagado',
    'Observaciones',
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

  // Formatos y validaciones desplegables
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

  pedidos.getRange(2, 2, maxFilas - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  pedidos.getRange(2, 4, maxFilas - 1, 1).setNumberFormat('yyyy-mm-dd');
  pedidos.getRange(2, 6, maxFilas - 1, 3).setNumberFormat('0');
  pedidos.getRange(2, 12, maxFilas - 1, 1).setNumberFormat('$#,##0');

  // Anchos sugeridos
  const anchos = [145, 135, 180, 125, 175, 85, 85, 85, 90, 70, 220, 110, 120, 85, 240];
  anchos.forEach((ancho, i) => pedidos.setColumnWidth(i + 1, ancho));

  // Formato condicional para Estado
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

  // ----- Hoja "Resumen" -----
  let resumen = ss.getSheetByName(CONFIG.HOJA_RESUMEN);
  if (!resumen) {
    resumen = ss.insertSheet(CONFIG.HOJA_RESUMEN);
  }
  resumen.clear();

  resumen.getRange('A1:D1').merge().setValue('NORA EMPANADAS — Resumen de pedidos (sin cancelados)');
  resumen
    .getRange('A1:D1')
    .setFontWeight('bold')
    .setFontSize(13)
    .setBackground('#1C1917')
    .setFontColor('#FFFFFF');
  resumen.setRowHeight(1, 36);

  // Indicadores principales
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

  // Empanadas por sabor (sin cancelados)
  resumen.getRange('A10:C10').setValues([['Sabor', 'Unidades', 'Docenas (equiv.)']]).setFontWeight('bold').setBackground('#EFECE6');
  resumen.getRange('A11:A14').setValues([['Pollo'], ['Carne'], ['Queso'], ['TOTAL']]);
  resumen.getRange('B11').setFormula('=SUMIFS(Pedidos!F2:F,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B12').setFormula('=SUMIFS(Pedidos!G2:G,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B13').setFormula('=SUMIFS(Pedidos!H2:H,Pedidos!M2:M,"<>Cancelado")');
  resumen.getRange('B14').setFormula('=SUM(B11:B13)');
  resumen.getRange('C11').setFormula('=ROUND(B11/12,2)');
  resumen.getRange('C12').setFormula('=ROUND(B12/12,2)');
  resumen.getRange('C13').setFormula('=ROUND(B13/12,2)');
  resumen.getRange('C14').setFormula('=ROUND(B14/12,2)');
  resumen.getRange('A14:C14').setFontWeight('bold').setBackground('#F7F6F3');
  resumen.getRange('B11:B14').setNumberFormat('0');
  resumen.getRange('C11:C14').setNumberFormat('0.00');

  // Ventas por fecha de entrega (sin cancelados)
  resumen.getRange('A16:F16').merge().setValue('Ventas por fecha de entrega (sin cancelados)').setFontWeight('bold').setBackground('#EFECE6');
  resumen.getRange('A17').setFormula(
    '=IFERROR(QUERY(Pedidos!A1:O,"SELECT D, COUNT(A), SUM(F), SUM(G), SUM(H), SUM(L) WHERE A IS NOT NULL AND M <> \'Cancelado\' GROUP BY D ORDER BY D ASC LABEL D \'Fecha de entrega\', COUNT(A) \'Pedidos\', SUM(F) \'Pollo (u)\', SUM(G) \'Carne (u)\', SUM(H) \'Queso (u)\', SUM(L) \'Total $\'",1),"Sin pedidos registrados aún")'
  );
  resumen.getRange('A18:A500').setNumberFormat('yyyy-mm-dd');
  resumen.getRange('B18:E500').setNumberFormat('0');
  resumen.getRange('F18:F500').setNumberFormat('$#,##0');

  [240, 140, 120, 110, 110, 125].forEach((ancho, i) => resumen.setColumnWidth(i + 1, ancho));
}

/**
 * Endpoint GET mínimo: NO expone ni lee pedidos.
 */
function doGet() {
  return responderJSON({
    ok: true,
    servicio: 'Nora Empanadas - Registro de pedidos',
  });
}

/**
 * Ejecutar una sola vez desde el editor de Apps Script para guardar la clave
 * del panel de dueño como hash con sal en ScriptProperties.
 * Ejemplo: llamar desde el editor reemplazando el valor por tu propia clave
 * (mínimo 6 caracteres) y luego borrar el literal del editor.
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
 * 1. Cambiá el texto ESCRIBI_TU_CLAVE_AQUI por tu clave (mínimo 6 caracteres).
 * 2. Elegí "guardarMiClaveDesdeAca" arriba y tocá "Ejecutar" una sola vez.
 * 3. Después volvé a dejar el texto como ESCRIBI_TU_CLAVE_AQUI y guardá.
 */
function guardarMiClaveDesdeAca() {
  const miClave = 'Muna2027';
  if (!miClave || miClave === 'ESCRIBI_TU_CLAVE_AQUI') {
    throw new Error('Primero reemplazá ESCRIBI_TU_CLAVE_AQUI por tu clave real.');
  }
  configurarClaveDueno(miClave);
}

/**
 * Endpoint POST:
 * - action "crearPedido" (o sin action): público, valida y agrega un pedido nuevo.
 * - action "listarPedidos": requiere clave de dueño verificada en servidor.
 * - action "actualizarPedido": requiere clave de dueño verificada en servidor.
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

    if (action === 'listarPedidos') {
      return manejarListarPedidos(data);
    }
    if (action === 'actualizarPedido') {
      return manejarActualizarPedido(data);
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
    // Validación de cliente
    const cliente = limpiarTexto(data.cliente, 100);
    if (!cliente) {
      return responderJSON({ ok: false, error: 'El nombre del cliente es obligatorio.' });
    }

    // Validación de fecha de entrega (sábados, domingos, feriados y vísperas; no pasadas)
    const fechaEntrega = String(data.fechaEntrega || '').trim();
    if (!esFechaValidaParaPedido(fechaEntrega)) {
      return responderJSON({
        ok: false,
        error: 'La fecha debe ser hoy o posterior, y corresponder a un sábado, domingo, feriado nacional o día previo al feriado.',
      });
    }

    // Validación de horario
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
        return responderJSON({ ok: false, error: 'El horario habitual debe estar entre las 9 y las 18 hs.' });
      }
      horario = `${String(hora).padStart(2, '0')}:${m[2]} hs`;
    } else {
      horario = `${horario} (sujeto a confirmación)`;
    }

    // Validación de cantidades
    const pollo = enteroNoNegativo(data.pollo);
    const carne = enteroNoNegativo(data.carne);
    const queso = enteroNoNegativo(data.queso);
    if (pollo === null || carne === null || queso === null) {
      return responderJSON({ ok: false, error: 'Las cantidades deben ser números enteros mayores o iguales a 0.' });
    }
    if (
      pollo > CONFIG.MAX_UNIDADES_POR_SABOR ||
      carne > CONFIG.MAX_UNIDADES_POR_SABOR ||
      queso > CONFIG.MAX_UNIDADES_POR_SABOR
    ) {
      return responderJSON({ ok: false, error: 'La cantidad por sabor excede el máximo permitido.' });
    }
    const totalUnidades = pollo + carne + queso;
    if (totalUnidades <= 0) {
      return responderJSON({ ok: false, error: 'El pedido debe tener al menos 1 empanada.' });
    }

    // Validación de aderezo
    const aji = String(data.aji || '').trim().toLowerCase();
    if (aji !== 'con ají' && aji !== 'sin ají') {
      return responderJSON({ ok: false, error: 'Opción de ají inválida.' });
    }

    // Validación de envío y dirección
    const envio = Boolean(data.envio);
    const direccion = envio ? limpiarTexto(data.direccion, 200) : '';
    if (envio && !direccion) {
      return responderJSON({ ok: false, error: 'La dirección es obligatoria cuando se solicita envío.' });
    }

    const observaciones = limpiarTexto(data.observaciones || '', 400);

    // Recálculo estricto del total con precios propios del servidor
    const docenas = Math.floor(totalUnidades / 12);
    const sueltas = totalUnidades % 12;
    const totalCalculado = docenas * CONFIG.PRECIO_DOCENA + sueltas * CONFIG.PRECIO_UNIDAD;

    // Obtener/crear hoja "Pedidos"
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
    if (!pedidos) {
      inicializarPlanilla();
      pedidos = ss.getSheetByName(CONFIG.HOJA_PEDIDOS);
    }

    const numeroPedido = siguienteNumeroPedido();
    const fechaCarga = new Date();

    const fila = [
      numeroPedido,
      fechaCarga,
      sanitizarCelda(cliente),
      fechaEntrega,
      sanitizarCelda(horario),
      pollo,
      carne,
      queso,
      aji === 'con ají' ? 'Con ají' : 'Sin ají',
      envio ? 'Sí' : 'No',
      sanitizarCelda(direccion),
      totalCalculado,
      'Pendiente',
      'No',
      sanitizarCelda(observaciones),
    ];

    pedidos.appendRow(fila);
    const ultimaFila = pedidos.getLastRow();

    // Asegurar validación desplegable y formatos en la fila nueva
    const reglaEstado = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.ESTADOS, true)
      .setAllowInvalid(false)
      .build();
    const reglaPagado = SpreadsheetApp.newDataValidation()
      .requireValueInList(CONFIG.PAGADO_OPCIONES, true)
      .setAllowInvalid(false)
      .build();

    pedidos.getRange(ultimaFila, 2).setNumberFormat('dd/mm/yyyy hh:mm');
    pedidos.getRange(ultimaFila, 4).setNumberFormat('yyyy-mm-dd');
    pedidos.getRange(ultimaFila, 12).setNumberFormat('$#,##0');
    pedidos.getRange(ultimaFila, 13).setDataValidation(reglaEstado);
    pedidos.getRange(ultimaFila, 14).setDataValidation(reglaPagado);

    return responderJSON({
      ok: true,
      numeroPedido: numeroPedido,
      total: totalCalculado,
    });
  } catch (err) {
    return responderJSON({ ok: false, error: 'Error interno al registrar el pedido.' });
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
  if (!pedidos) {
    return responderJSON({ ok: true, pedidos: [] });
  }

  const ultimaFila = pedidos.getLastRow();
  if (ultimaFila < 2) {
    return responderJSON({ ok: true, pedidos: [] });
  }

  const valores = pedidos.getRange(2, 1, ultimaFila - 1, 15).getValues();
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
    });
  }

  // Mostrar primero los pedidos más recientes
  lista.reverse();

  return responderJSON({ ok: true, pedidos: lista });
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
    if (!pedidos) {
      return responderJSON({ ok: false, error: 'No se encontró la hoja de pedidos.' });
    }

    const ultimaFila = pedidos.getLastRow();
    if (ultimaFila < 2) {
      return responderJSON({ ok: false, error: 'Pedido no encontrado.' });
    }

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

    const estadoActual = String(pedidos.getRange(filaEncontrada, 13).getValue() || 'Pendiente');
    const pagadoActual = String(pedidos.getRange(filaEncontrada, 14).getValue() || 'No');

    return responderJSON({
      ok: true,
      numeroPedido: numeroPedido,
      estado: estadoActual,
      pagado: pagadoActual,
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
      error: 'Todavía no se configuró la clave de dueño. Ejecutá configurarClaveDueno en Apps Script.',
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

function esFechaValidaParaPedido(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return false;
  const hoyISO = Utilities.formatDate(new Date(), CONFIG.ZONA_HORARIA, 'yyyy-MM-dd');
  if (iso < hoyISO) return false;

  const partes = iso.split('-').map(Number);
  const dt = new Date(partes[0], partes[1] - 1, partes[2], 12, 0, 0);
  if (
    dt.getFullYear() !== partes[0] ||
    dt.getMonth() !== partes[1] - 1 ||
    dt.getDate() !== partes[2]
  ) {
    return false;
  }

  const dia = dt.getDay();
  const esFinde = dia === 0 || dia === 6;
  const esFeriado = Object.prototype.hasOwnProperty.call(CONFIG.FERIADOS_ARGENTINA, iso);

  // Día previo al feriado (víspera)
  const manana = new Date(partes[0], partes[1] - 1, partes[2] + 1, 12, 0, 0);
  const mananaISO =
    manana.getFullYear() +
    '-' +
    String(manana.getMonth() + 1).padStart(2, '0') +
    '-' +
    String(manana.getDate()).padStart(2, '0');
  const esVispera = Object.prototype.hasOwnProperty.call(CONFIG.FERIADOS_ARGENTINA, mananaISO);

  return esFinde || esFeriado || esVispera;
}

function enteroNoNegativo(valor) {
  if (valor === '' || valor === null || valor === undefined) return 0;
  const n = Number(valor);
  if (!Number.isFinite(n) || !Number.isInteger(n) || n < 0) return null;
  return n;
}

function limpiarTexto(valor, maxLen) {
  return String(valor || '').replace(/\r?\n/g, ' ').trim().slice(0, maxLen);
}

// Previene inyección de fórmulas en Google Sheets si el usuario escribe =, +, -, @ al inicio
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
