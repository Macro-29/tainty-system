/* =========================================================
   Tainty Labs — Apps Script principal (SCRIPT_URL)
   ---------------------------------------------------------
   Backend de: formulario_tainty, pagos_tainty, panel_produccion,
   gestion_tainty y dashboard. Maneja la hoja "NUEVO PEDIDO" más
   PAGOS, INSUMOS_ESTADO, CLIENTES y PRODUCTOS.

   Este es el contenido completo a pegar en el editor de Apps Script
   y desplegar como nueva versión.

   Cambio vs versión anterior:
   - getPrecioSugerido ahora exige COINCIDENCIA EXACTA en los 4 datos:
       producto + vendedor + cliente + cantidad → fuente='exacto'
     Si la combinación exacta no existe en el historial, NO se sugiere
     precio (fuente='ninguno') y el campo queda en blanco para ingresar
     un monto nuevo. El formulario envía &cliente=...&cantidad=N.
   ========================================================= */

const SHEET_ID = '14R32-biX3xB2u9JMGcDMo8qIV0bZbEtGzcKjxzd9Fkg'; // Archivo ACTIVO = CUADRO 2027.
const SHEET_ID_2026 = '1zIM2d9d-ILpChn4EVlLFkkZY_Rgod0y3i1a0dxWNatQ'; // Archivo 2026: origen para copiar el catálogo al crear el 2027.
const SHEET_NAME = 'NUEVO PEDIDO';
const CLIENTES_SHEET = 'CLIENTES';
const PRODUCTOS_SHEET = 'PRODUCTOS';

/* =========================================================
   CACHÉ DE LECTURAS (CacheService)
   ---------------------------------------------------------
   Las lecturas (panel, estados, analytics, pagos, clientes,
   productos, pedidos_activos) abren la hoja y la leen entera:
   eso es lo que tarda 2–5s. Guardamos el resultado en el caché
   COMPARTIDO del script (lo ven todas las personas y pestañas)
   para servirlo al instante durante CACHE_TTL segundos.

   El caché se limpia solo cuando:
     - la plataforma escribe algo (ver cacheInvalidar_ en doPost/doGet), o
     - editas la hoja a mano (disparador onEditTainty_, que instalas
       UNA vez ejecutando instalarTriggerCache desde el editor).

   Como una clave de CacheService admite máx. 100KB y 'pagos'/'analytics'
   son más grandes, el valor se parte en trozos de CACHE_CHUNK.
   Parámetro &fresh=1 (o &nocache=1) salta el caché y lee fresco.
   ========================================================= */
const CACHE_TTL = 90;      // segundos que viven los datos cacheados
const CACHE_CHUNK = 50000; // tamaño por trozo (< 100KB por clave, con margen)
const CACHE_MAX_CHUNKS = 40;
const CACHE_KEYS = ['panel', 'estados', 'analytics', 'pagos', 'clientes', 'productos', 'pedidos_activos'];

function cacheGet_(key) {
  try {
    const c = CacheService.getScriptCache();
    const meta = c.get(key + '::n');
    if (!meta) return null;
    const n = parseInt(meta, 10);
    if (!(n > 0)) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '::' + i);
    const parts = c.getAll(keys);
    let raw = '';
    for (let j = 0; j < n; j++) {
      const p = parts[key + '::' + j];
      if (p == null) return null; // un trozo expiró: tratamos como miss
      raw += p;
    }
    return JSON.parse(raw);
  } catch (err) { return null; }
}

function cachePut_(key, value) {
  try {
    const raw = JSON.stringify(value);
    const n = Math.ceil(raw.length / CACHE_CHUNK);
    if (n < 1 || n > CACHE_MAX_CHUNKS) return; // demasiado grande: no cacheamos
    const obj = {};
    obj[key + '::n'] = String(n);
    for (let i = 0; i < n; i++) {
      obj[key + '::' + i] = raw.substr(i * CACHE_CHUNK, CACHE_CHUNK);
    }
    CacheService.getScriptCache().putAll(obj, CACHE_TTL);
  } catch (err) { /* sin caché no pasa nada: se sirve igual, solo más lento */ }
}

function cacheInvalidar_() {
  try {
    const keys = [];
    CACHE_KEYS.forEach(function (k) {
      keys.push(k + '::n');
      for (let i = 0; i < CACHE_MAX_CHUNKS; i++) keys.push(k + '::' + i);
    });
    CacheService.getScriptCache().removeAll(keys);
  } catch (err) { /* ignorar */ }
}

/** Sirve `key` desde caché; si no está (o &fresh=1), ejecuta producer() y cachea. */
function cacheWrap_(key, e, producer) {
  const fresh = e && e.parameter && (e.parameter.fresh === '1' || e.parameter.nocache === '1');
  if (!fresh) {
    const hit = cacheGet_(key);
    if (hit) return hit;
  }
  const val = producer();
  cachePut_(key, val);
  return val;
}

/* Acciones de doGet que ESCRIBEN: al llegar una de estas, limpiamos el caché. */
const WRITE_ACTIONS = ['guardarPedido', 'recibirInsumo', 'agregarCliente', 'agregarProducto',
  'editarCliente', 'editarProducto', 'eliminarCliente', 'eliminarProducto',
  'inicializarCatalogos', 'repararPagosIniciales'];

/* --- Disparador para limpiar caché cuando editas la hoja A MANO ---
   Ejecuta UNA sola vez: en el editor de Apps Script elige la función
   instalarTriggerCache y pulsa Ejecutar (te pedirá autorizar). Listo. */
function instalarTriggerCache() {
  const yaExiste = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onEditTainty_';
  });
  if (yaExiste) return 'El disparador ya estaba instalado.';
  ScriptApp.newTrigger('onEditTainty_').forSpreadsheet(SHEET_ID).onEdit().create();
  return 'Disparador instalado: la caché se limpiará al editar la hoja.';
}

function onEditTainty_(e) {
  cacheInvalidar_();
}

/* =========================================================
   CREAR EL CUADRO 2027 (ejecutar UNA sola vez)
   ---------------------------------------------------------
   En el editor de Apps Script: selecciona la función crearCuadro2027,
   pulsa Ejecutar y autoriza. Crea un archivo nuevo y limpio llamado
   "TAINTY — PEDIDOS 2027" con SOLO las 5 pestañas que usa la plataforma,
   copiando la ESTRUCTURA (encabezados, formato) desde el cuadro 2026 y el
   CATÁLOGO de CLIENTES y PRODUCTOS. No copia pedidos ni pagos: arranca en cero.
   Al terminar, el ID del archivo nuevo sale en el registro de ejecución
   (Ver → Registros) y como valor de retorno. Pega ese ID en SHEET_ID (arriba)
   y vuelve a desplegar.
   ========================================================= */
function crearCuadro2027() {
  const origen = SpreadsheetApp.openById(SHEET_ID_2026);
  const nuevo = SpreadsheetApp.create('TAINTY — PEDIDOS 2027');
  const nuevoId = nuevo.getId();

  // Pestañas a llevar y si se limpian sus datos (true) o se copia su contenido
  // completo como catálogo (false).
  const pestanas = [
    { nombre: 'NUEVO PEDIDO',   limpiar: true  },
    { nombre: 'PAGOS',          limpiar: true  },
    { nombre: 'INSUMOS_ESTADO', limpiar: true  },
    { nombre: 'CLIENTES',       limpiar: false }, // catálogo: se conserva
    { nombre: 'PRODUCTOS',      limpiar: false }  // catálogo: se conserva
  ];

  pestanas.forEach(function (p) {
    const src = origen.getSheetByName(p.nombre);
    if (!src) return;
    const copia = src.copyTo(nuevo);   // copia estructura, formato y datos
    copia.setName(p.nombre);
    if (p.limpiar) {
      // Deja solo la fila 1 (encabezados). Borra valores Y fórmulas de la fila 2
      // en adelante: PAGOS pasa a llenarse 100% por código, sin arrastrar nada.
      const filas = copia.getMaxRows();
      if (filas > 1) {
        copia.getRange(2, 1, filas - 1, copia.getMaxColumns()).clear({ contentsOnly: true });
      }
    }
  });

  // Elimina la hoja por defecto ("Hoja 1"/"Sheet1") que crea el archivo nuevo.
  nuevo.getSheets().forEach(function (sh) {
    const esNuestra = pestanas.some(function (p) { return p.nombre === sh.getName(); });
    if (!esNuestra && nuevo.getSheets().length > 1) nuevo.deleteSheet(sh);
  });

  // Deja NUEVO PEDIDO como primera pestaña.
  const primera = nuevo.getSheetByName('NUEVO PEDIDO');
  if (primera) { nuevo.setActiveSheet(primera); nuevo.moveActiveSheet(1); }

  // Instala el disparador de caché sobre el archivo NUEVO.
  try {
    ScriptApp.newTrigger('onEditTainty_').forSpreadsheet(nuevoId).onEdit().create();
  } catch (e) {}

  const url = nuevo.getUrl();
  Logger.log('✅ Archivo 2027 creado.');
  Logger.log('ID (pégalo en SHEET_ID): ' + nuevoId);
  Logger.log('URL: ' + url);
  return 'ID del nuevo cuadro 2027: ' + nuevoId + '  —  ' + url;
}

function doPost(e) {
  cacheInvalidar_(); // cualquier POST es una escritura: invalida el caché

  try {
    if (e.parameter && e.parameter.action === 'setEstado') {
      const ok = setEstadoInsumo(e.parameter.pedido, e.parameter.insumo, e.parameter.estado);
      return buildResponse({ success: ok });
    }
    if (e.parameter && e.parameter.action === 'recibirInsumo') {
      return buildResponse(recibirInsumo(e.parameter.pedido, e.parameter.insumo, e.parameter.cantidad, e.parameter.total));
    }
    if (e.parameter && e.parameter.action === 'setEstadoTicket') {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheetByName(SHEET_NAME);
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === e.parameter.pedido) {
          sheet.getRange(i + 1, 14).setValue(e.parameter.estado);
          return buildResponse({ success: true });
        }
      }
      return buildResponse({ success: false, error: 'Pedido no encontrado' });
    }
    if (e.parameter && e.parameter.action === 'registrarAbono') {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheetByName('PAGOS');
      const data = sheet.getDataRange().getValues();
      const monto = parseFloat(e.parameter.monto);
      const fecha = e.parameter.fecha;

      // Abono inicial del pedido (MONTO ABONADO en NUEVO PEDIDO, col 10 / índice 9).
      // Si PAGOS aún no lo tiene reflejado, lo materializamos en la 1ª casilla
      // antes de agregar el nuevo abono, para que el saldo cuadre.
      let abonoInicial = 0;
      const sheetPed = ss.getSheetByName(SHEET_NAME);
      if (sheetPed) {
        const dataPed = sheetPed.getDataRange().getValues();
        for (let i = 1; i < dataPed.length; i++) {
          if (dataPed[i][0] === e.parameter.pedido) { abonoInicial = parseFloat(dataPed[i][9]) || 0; break; }
        }
      }

      // Casillas físicas de abono en PAGOS: cols 7,10,13,16 (índices 6,9,12,15).
      const slots = [6, 9, 12, 15];
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === e.parameter.pedido) {
          const total = parseFloat(data[i][5]) || 0;
          const abonos = slots.map(c => parseFloat(data[i][c]) || 0);

          // Materializar el abono inicial en la casilla 1 si PAGOS no tiene abonos.
          if (abonos.every(a => a === 0) && abonoInicial > 0) {
            sheet.getRange(i+1, 7).setValue(abonoInicial);
            if (!data[i][7]) sheet.getRange(i+1, 8).setValue(data[i][1]); // fecha del pedido
            abonos[0] = abonoInicial;
          }

          // Primera casilla libre (cálculo del lado servidor, robusto).
          const idx = abonos.findIndex(a => a === 0);
          if (idx === -1) return buildResponse({ success: false, error: 'Máximo 4 abonos' });
          const colAbono = slots[idx] + 1;
          sheet.getRange(i+1, colAbono).setValue(monto);
          sheet.getRange(i+1, colAbono + 1).setValue(fecha);
          abonos[idx] = monto;

          const nuevoRestante = Math.max(0, total - abonos.reduce((s,a)=>s+a,0));
          sheet.getRange(i+1, colAbono + 2).setValue(nuevoRestante);
          if (nuevoRestante <= 0) sheet.getRange(i+1, 19).setValue('PAGO REALIZADO');
          return buildResponse({ success: true });
        }
      }
      return buildResponse({ success: false, error: 'Pedido no encontrado' });
    }

    // Catálogos
    if (e.parameter && e.parameter.action === 'agregarCliente') {
      return buildResponse(agregarASimple(CLIENTES_SHEET, e.parameter.nombre));
    }
    if (e.parameter && e.parameter.action === 'agregarProducto') {
      return buildResponse(agregarASimple(PRODUCTOS_SHEET, e.parameter.nombre));
    }
    if (e.parameter && e.parameter.action === 'editarCliente') {
      return buildResponse(editarItemCatalogo(CLIENTES_SHEET, e.parameter.viejo, e.parameter.nuevo, 'cliente'));
    }
    if (e.parameter && e.parameter.action === 'editarProducto') {
      return buildResponse(editarItemCatalogo(PRODUCTOS_SHEET, e.parameter.viejo, e.parameter.nuevo, 'producto'));
    }
    if (e.parameter && e.parameter.action === 'eliminarCliente') {
      return buildResponse(eliminarItemCatalogo(CLIENTES_SHEET, e.parameter.nombre));
    }
    if (e.parameter && e.parameter.action === 'eliminarProducto') {
      return buildResponse(eliminarItemCatalogo(PRODUCTOS_SHEET, e.parameter.nombre));
    }

    let data;
    if (e.parameter && e.parameter.data) {
      data = JSON.parse(e.parameter.data);
    } else {
      data = JSON.parse(e.postData.contents);
    }
    return buildResponse(guardarNuevoPedido(data));
  } catch(err) {
    return buildResponse({ success: false, error: err.message });
  }
}

// Lógica compartida: guarda un pedido (usado por doPost y doGet)
function guardarNuevoPedido(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const colA = sheet.getRange('A:A').getValues();
  let nuevaFila = 2;
  for (let i = 1; i < colA.length; i++) {
    if (colA[i][0] === '') { nuevaFila = i + 1; break; }
  }
  const fechaBase = new Date(data.fecha + 'T12:00:00');
  // ID según el AÑO DEL CUADRO (del nombre del archivo, p.ej. "...2027"),
  // NO según la fecha del pedido. Así el cuadro 2027 numera 2027-0001, 2027-0002…
  // aunque se registre un pedido con fecha de diciembre 2026.
  const nuevoPedido = siguienteNumPedido_(sheet, anioCuadro_(ss));
  const fechaFormateada = Utilities.formatDate(fechaBase, 'America/Lima', 'dd/MM/yyyy');
  const cantidad = parseInt(data.cantidad);
  const precio = parseFloat(data.precio);
  const abono = parseFloat(data.abono) || 0;
  const montoTotal = cantidad * precio;
  const pctAbonado = montoTotal > 0 ? Math.round((abono / montoTotal) * 100) + '%' : '0%';
  const meses = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'];
  const mes = meses[fechaBase.getMonth()];

  // ===== Fecha tentativa de entrega =====
  // Leemos el historial una sola vez para (a) saber si el producto ya se hizo
  // antes y (b) calcular la carga de unidades por día de entrega.
  const histData = sheet.getDataRange().getValues();

  // (1) Día de inicio: el día del pedido; si se registra al mediodía o después
  //     (hora Perú), la producción arranca el día siguiente.
  const horaLima = parseInt(Utilities.formatDate(new Date(), 'America/Lima', 'H'), 10);
  const inicio = new Date(fechaBase.getTime());
  if (horaLima >= 12) inicio.setDate(inicio.getDate() + 1);

  // (2) Días hábiles a sumar: 3 si el producto ya se produjo antes (aparece en
  //     el historial), 4 si es la primera vez. "Día hábil" = lunes a sábado.
  const prodNorm = normNombre_(data.producto);
  let productoConocido = false;
  for (let i = 1; i < histData.length; i++) {
    if (!histData[i][0]) continue;
    if (normNombre_(histData[i][4]) === prodNorm) { productoConocido = true; break; }
  }
  const diasHabiles = productoConocido ? 3 : 4;
  let fechaTentativa = sumarDiasHabiles(inicio, diasHabiles);

  // (3) Tope de capacidad: máx. 700 und por día de entrega. Si el día candidato
  //     ya tiene carga y sumar este pedido pasaría de 700, se corre al siguiente
  //     día hábil. Un día vacío acepta el pedido aunque por sí solo supere 700.
  // Precalculamos las unidades ya comprometidas por día (clave yyyy-MM-dd).
  const cargaPorDia = {};
  for (let i = 1; i < histData.length; i++) {
    if (!histData[i][0]) continue;
    const k = fechaKey_(histData[i][12]);
    if (!k) continue;
    cargaPorDia[k] = (cargaPorDia[k] || 0) + (parseInt(histData[i][5]) || 0);
  }
  const CAP_DIA = 700;
  let guard = 0;
  while (guard < 366) {
    const keyEntrega = Utilities.formatDate(fechaTentativa, 'America/Lima', 'yyyy-MM-dd');
    const cargaDia = cargaPorDia[keyEntrega] || 0;
    if (cargaDia === 0 || cargaDia + cantidad <= CAP_DIA) break;
    fechaTentativa = sumarDiasHabiles(fechaTentativa, 1);
    guard++;
  }
  const fechaTentativaStr = Utilities.formatDate(fechaTentativa, 'America/Lima', 'dd/MM/yyyy');
  sheet.getRange(nuevaFila, 1).setValue(nuevoPedido);
  sheet.getRange(nuevaFila, 3).setValue(fechaFormateada);
  sheet.getRange(nuevaFila, 4).setValue(data.cliente);
  sheet.getRange(nuevaFila, 5).setValue(data.producto);
  sheet.getRange(nuevaFila, 6).setValue(cantidad);
  sheet.getRange(nuevaFila, 7).setValue(data.vendedor);
  sheet.getRange(nuevaFila, 8).setValue(precio);
  sheet.getRange(nuevaFila, 9).setValue(montoTotal);
  sheet.getRange(nuevaFila, 10).setValue(abono);
  sheet.getRange(nuevaFila, 11).setValue(pctAbonado);
  sheet.getRange(nuevaFila, 12).setValue(mes);
  sheet.getRange(nuevaFila, 13).setValue(fechaTentativaStr);
  sheet.getRange(nuevaFila, 15).setValue(data.observaciones || '');
  // Columna P (16): condición de pago. 'A CRÉDITO' o 'CONTADO'.
  sheet.getRange(nuevaFila, 16).setValue(data.condicion || 'CONTADO');
  try { if (!sheet.getRange(1, 16).getValue()) sheet.getRange(1, 16).setValue('CONDICIÓN DE PAGO'); } catch(e) {}
  try { sheet.getRange(nuevaFila, 13).setNumberFormat('dd/MM/yyyy'); } catch(e) {}
  try { sheet.getRange(nuevaFila, 1, 1, 16).setHorizontalAlignment('center'); } catch(e) {}

  try { if (data.cliente) agregarASimple(CLIENTES_SHEET, data.cliente); } catch(e) {}
  try { if (data.producto) agregarASimple(PRODUCTOS_SHEET, data.producto); } catch(e) {}

  SpreadsheetApp.flush();

  // Escribir la fila COMPLETA en la hoja PAGOS (sin fórmulas que arrastrar).
  // El formulario alimenta PAGOS directamente: N° pedido, fecha, cliente,
  // cantidad, producto, monto total, 1er abono, fecha y restante. Así "lo que
  // se debe y lo que no" queda calculado en cada registro, al instante.
  // Columnas PAGOS (1-indexado): 1 N°pedido, 2 fecha, 3 cliente, 4 cantidad,
  // 5 producto, 6 monto total, 7 abono1, 8 fecha1, 9 restante1, 10-18 abonos
  // 2-4 (vacíos al crear), 19 detalle.
  try {
    const sheetPagos = ss.getSheetByName('PAGOS');
    if (sheetPagos) {
      const restante = Math.max(0, montoTotal - abono);
      const detalle = (abono > 0 && restante <= 0) ? 'PAGO REALIZADO' : '';
      // Buscar si ya existe una fila para este pedido; si no, usar la 1ª vacía.
      const colAp = sheetPagos.getRange('A:A').getValues();
      let filaPago = 0;
      for (let i = 1; i < colAp.length; i++) {
        if (colAp[i][0] === nuevoPedido) { filaPago = i + 1; break; }
        if (colAp[i][0] === '' && filaPago === 0) { filaPago = i + 1; }
      }
      if (filaPago === 0) filaPago = sheetPagos.getLastRow() + 1;
      // Fila de 19 columnas: abonos 2-4 (cols 10-18) quedan en blanco.
      const filaDatos = [
        nuevoPedido, fechaFormateada, data.cliente, cantidad, data.producto,
        montoTotal,
        abono > 0 ? abono : '', abono > 0 ? fechaFormateada : '', restante,
        '', '', '', '', '', '', '', '', '',
        detalle
      ];
      sheetPagos.getRange(filaPago, 1, 1, filaDatos.length).setValues([filaDatos]);
      try { sheetPagos.getRange(filaPago, 1, 1, filaDatos.length).setHorizontalAlignment('center'); } catch(e) {}
      SpreadsheetApp.flush();
    }
  } catch(e) {}

  return { success: true, pedido: nuevoPedido };
}

/**
 * Año del cuadro ACTIVO, tomado del NOMBRE del archivo (p.ej. "TAINTY —
 * PEDIDOS 2027" → 2027). Así la numeración no depende de la fecha del pedido
 * ni de la fecha actual, y el año que viene funciona solo con renombrar/crear
 * el archivo "...2028". Si el nombre no trae año, cae al año actual.
 */
function anioCuadro_(ss) {
  try {
    const m = String(ss.getName()).match(/(20\d{2})/);
    if (m) return parseInt(m[1], 10);
  } catch (e) {}
  return new Date().getFullYear();
}

/**
 * Siguiente N° de pedido con formato año-consciente: "AAAA-####".
 * Busca en la columna A el mayor correlativo con el prefijo del año y le suma 1.
 * En un cuadro nuevo y vacío arranca en "AAAA-0001".
 */
function siguienteNumPedido_(sheet, anio) {
  const prefijo = String(anio) + '-';
  const colA = sheet.getRange('A:A').getValues();
  let maxNum = 0;
  for (let i = 1; i < colA.length; i++) {
    const v = String(colA[i][0] || '');
    if (v.indexOf(prefijo) === 0) {
      const n = parseInt(v.slice(prefijo.length), 10) || 0;
      if (n > maxNum) maxNum = n;
    }
  }
  return prefijo + String(maxNum + 1).padStart(4, '0');
}

function sumarDiasHabiles(fecha, dias) {
  const result = new Date(fecha);
  let sumados = 0;
  while (sumados < dias) {
    result.setDate(result.getDate() + 1);
    if (result.getDay() !== 0) sumados++;
  }
  return result;
}

/**
 * Normaliza un valor de fecha (celda de la hoja) a clave 'yyyy-MM-dd' para
 * comparar días. Tolera Date nativo, texto 'dd/MM/yyyy' y texto 'yyyy-MM-dd'.
 */
function fechaKey_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, 'America/Lima', 'yyyy-MM-dd');
  const s = (val === null || val === undefined) ? '' : val.toString().trim();
  let m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);   // dd/MM/yyyy
  if (m) return m[3] + '-' + m[2] + '-' + m[1];
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);          // yyyy-MM-dd
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  return s;
}

function doGet(e) {
  let result;
  const _accion = e && e.parameter && e.parameter.action;
  if (_accion && WRITE_ACTIONS.indexOf(_accion) !== -1) cacheInvalidar_();
  if (e && e.parameter && e.parameter.action === 'precio') {
    // Sugerencia solo si existe una venta previa IDÉNTICA en
    // producto + vendedor + cliente + cantidad.
    result = getPrecioSugerido(e.parameter.producto, e.parameter.vendedor, e.parameter.cantidad, e.parameter.cliente);
  } else if (e && e.parameter && e.parameter.action === 'guardarPedido') {
    try {
      result = guardarNuevoPedido(e.parameter);
    } catch(err) {
      result = { success: false, error: err.message };
    }
  } else if (e && e.parameter && e.parameter.action === 'ultimo') {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const lastRow = sheet.getLastRow();
    const ultimo = lastRow > 1 ? sheet.getRange(lastRow, 1).getValue() : 'P0211';
    result = { ultimo: ultimo };
  } else if (e && e.parameter && e.parameter.action === 'ultimoNum') {
    // Devuelve el PRÓXIMO N° de pedido ya formateado (p. ej. "2027-0001"),
    // para que el formulario lo previsualice. Acepta &anio= opcional.
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    result = { success: true, siguiente: siguienteNumPedido_(sheet, anioCuadro_(ss)) };
  } else if (e && e.parameter && e.parameter.action === 'repararPagosIniciales') {
    // Repara filas de PAGOS afectadas por el bug del abono por defecto.
    // Usar &dry=1 para solo previsualizar (no escribe nada).
    result = repararPagosIniciales(e.parameter.dry == '1' || e.parameter.dry === 'true');
  } else if (e && e.parameter && e.parameter.action === 'panel') {
    result = cacheWrap_('panel', e, function () {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheetByName(SHEET_NAME);
      const data = sheet.getDataRange().getValues();
      const pedidos = [];
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        if (!row[0]) continue;
        const estado = (row[13] || '').toString().toLowerCase();
        if (estado.includes('entregado')) continue;
        pedidos.push({
          numPedido: row[0], fecha: row[2], cliente: row[3],
          producto: row[4], cantidad: row[5], vendedor: row[6],
          precio: row[7], montoTotal: row[8], abono: row[9],
          fechaTentativa: row[12], estado: row[13], observaciones: row[14],
          condicion: row[15]
        });
      }
      return { success: true, pedidos: pedidos };
    });
  } else if (e && e.parameter && e.parameter.action === 'estados') {
    // `cantidades` es adicional (mapa pedido|insumo → unidades recibidas). Gestión
    // ignora este campo; la página de Recepción lo usa para mostrar el avance.
    result = cacheWrap_('estados', e, function () {
      return { success: true, estados: getEstadosInsumos(), cantidades: getCantidadesInsumos() };
    });
  } else if (e && e.parameter && e.parameter.action === 'recibirInsumo') {
    // Recepción de producción: registra unidades recibidas de un insumo.
    result = recibirInsumo(e.parameter.pedido, e.parameter.insumo, e.parameter.cantidad, e.parameter.total);
  } else if (e && e.parameter && e.parameter.action === 'analytics') {
    result = cacheWrap_('analytics', e, function () {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheetByName(SHEET_NAME);
      const data = sheet.getDataRange().getValues();
      const rows = [];
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        if (!row[0]) continue;
        rows.push({
          numPedido: row[0],
          fecha: row[2],
          cliente: row[3],
          producto: row[4],
          cantidad: row[5],
          precio: row[7],
          montoTotal: row[8],
          mes: row[11],
          estado: row[13]
        });
      }
      return { success: true, rows: rows };
    });
  } else if (e && e.parameter && e.parameter.action === 'pagos') {
    result = cacheWrap_('pagos', e, function () {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName('PAGOS');
    const data = sheet.getDataRange().getValues();

    // Construir un mapa numPedido → estado leyendo NUEVO PEDIDO una sola vez.
    // Así cada pago puede incluir su estado (entregado, en camino, etc.) sin
    // requerir un segundo request desde el cliente.
    const estadosPedido = {};
    const condicionPedido = {};
    const abonoInicialPedido = {}; // numPedido -> MONTO ABONADO del pedido (col 10)
    const cantidadPedido = {};     // numPedido -> CANTIDAD del pedido (col 6)
    const precioPedido = {};       // numPedido -> PRECIO DE VENTA del pedido (col 8)
    const totalPedido = {};        // numPedido -> MONTO TOTAL del pedido (col 9)
    const vendedorPedido = {};     // numPedido -> VENDEDOR del pedido (col 7)
    const sheetPed = ss.getSheetByName(SHEET_NAME);
    if (sheetPed) {
      const dataPed = sheetPed.getDataRange().getValues();
      for (let i = 1; i < dataPed.length; i++) {
        const np = dataPed[i][0];
        if (np) {
          estadosPedido[np] = (dataPed[i][13] || '').toString();
          condicionPedido[np] = (dataPed[i][15] || '').toString();
          abonoInicialPedido[np] = parseFloat(dataPed[i][9]) || 0; // col J = MONTO ABONADO
          cantidadPedido[np] = parseFloat(dataPed[i][5]) || 0;     // col F = CANTIDAD
          precioPedido[np] = parseFloat(dataPed[i][7]) || 0;       // col H = PRECIO DE VENTA
          totalPedido[np] = parseFloat(dataPed[i][8]) || 0;        // col I = MONTO TOTAL
          vendedorPedido[np] = (dataPed[i][6] || '').toString();   // col G = VENDEDOR
        }
      }
    }

    const pagos = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (!r[0]) continue;

      // Cantidad / precio / total EFECTIVOS: se toman del pedido (NUEVO PEDIDO)
      // porque es donde se edita el precio de venta. El total se recalcula como
      // cantidad × precio para reflejar cambios de precio, en vez de usar la copia
      // (posiblemente desactualizada) de la hoja PAGOS. Se cae con seguridad al
      // total del pedido y, en último caso, al de PAGOS.
      const cantEff = cantidadPedido[r[0]] || parseFloat(r[3]) || 0;
      const precioEff = precioPedido[r[0]] || 0;
      let totalEff;
      if (precioEff > 0 && cantEff > 0) totalEff = cantEff * precioEff;
      else if (totalPedido[r[0]] > 0) totalEff = totalPedido[r[0]];
      else totalEff = parseFloat(r[5]) || 0;

      // Auto-sincronización del abono inicial: si en PAGOS no hay ningún abono
      // registrado (abono1..4 vacíos/0) pero el pedido sí tiene un MONTO ABONADO
      // en NUEVO PEDIDO, lo reflejamos como 1er abono. Cubre los pedidos donde el
      // "espejo" de escritura no llegó a correr. Nunca pisa abonos ya existentes.
      let abono1 = r[6], fecha1 = r[7], restante1 = r[8];
      const sinAbonosEnPagos = ![r[6], r[9], r[12], r[15]].some(a => (parseFloat(a) || 0) > 0);
      const abonoIni = abonoInicialPedido[r[0]] || 0;
      if (sinAbonosEnPagos && abonoIni > 0) {
        abono1 = abonoIni;
        fecha1 = r[7] || r[1]; // fecha del abono si existe, sino la del pedido
        restante1 = Math.max(0, totalEff - abonoIni);
      }

      pagos.push({
        numPedido:r[0], fecha:r[1], cliente:r[2],
        cantidad:cantEff, producto:r[4], montoTotal:totalEff,
        precioVenta: precioEff > 0 ? precioEff : (cantEff > 0 ? totalEff / cantEff : 0),
        abono1:abono1, fecha1:fecha1, restante1:restante1,
        abono2:r[9], fecha2:r[10], restante2:r[11],
        abono3:r[12], fecha3:r[13], restante3:r[14],
        abono4:r[15], fecha4:r[16], restante4:r[17],
        detalle:r[18], observaciones:r[19],
        estado: estadosPedido[r[0]] || '',
        condicion: condicionPedido[r[0]] || '',
        vendedor: vendedorPedido[r[0]] || ''
      });
    }
    return { success: true, pagos: pagos };
    });

  } else if (e && e.parameter && e.parameter.action === 'pedidos_activos') {
    result = cacheWrap_('pedidos_activos', e, function () {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    const pedidos = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;
      const estado = (row[13] || '').toString().toLowerCase();
      if (estado.includes('entregado') || estado.includes('cancelado')) continue;
      pedidos.push({
        numPedido: row[0],
        fecha: row[2],
        cliente: row[3],
        producto: row[4],
        cantidad: row[5],
        estado: row[13]
      });
    }
    return { success: true, pedidos: pedidos };
    });

  } else if (e && e.parameter && e.parameter.action === 'clientes') {
    result = cacheWrap_('clientes', e, function () {
      return { success: true, data: leerListaSimple(CLIENTES_SHEET) };
    });
  } else if (e && e.parameter && e.parameter.action === 'productos') {
    result = cacheWrap_('productos', e, function () {
      return { success: true, data: leerListaSimple(PRODUCTOS_SHEET) };
    });
  } else if (e && e.parameter && e.parameter.action === 'agregarCliente') {
    result = agregarASimple(CLIENTES_SHEET, e.parameter.nombre);
  } else if (e && e.parameter && e.parameter.action === 'agregarProducto') {
    result = agregarASimple(PRODUCTOS_SHEET, e.parameter.nombre);
  } else if (e && e.parameter && e.parameter.action === 'editarCliente') {
    result = editarItemCatalogo(CLIENTES_SHEET, e.parameter.viejo, e.parameter.nuevo, 'cliente');
  } else if (e && e.parameter && e.parameter.action === 'editarProducto') {
    result = editarItemCatalogo(PRODUCTOS_SHEET, e.parameter.viejo, e.parameter.nuevo, 'producto');
  } else if (e && e.parameter && e.parameter.action === 'eliminarCliente') {
    result = eliminarItemCatalogo(CLIENTES_SHEET, e.parameter.nombre);
  } else if (e && e.parameter && e.parameter.action === 'eliminarProducto') {
    result = eliminarItemCatalogo(PRODUCTOS_SHEET, e.parameter.nombre);
  } else if (e && e.parameter && e.parameter.action === 'inicializarCatalogos') {
    result = inicializarCatalogos();

  } else {
    result = { status: 'OK', message: 'Script activo' };
  }
  const callback = e && e.parameter && e.parameter.callback;
  if (callback) {
    const output = ContentService.createTextOutput(callback + '(' + JSON.stringify(result) + ')');
    output.setMimeType(ContentService.MimeType.JAVASCRIPT);
    return output;
  }
  return buildResponse(result);
}

function buildResponse(obj) {
  const output = ContentService.createTextOutput(JSON.stringify(obj));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

/** Normaliza un string para comparar nombres tolerante a casing/acentos/espacios. */
function normNombre_(s) {
  if (s === null || s === undefined) return '';
  let v = s.toString().trim().toUpperCase();
  if (v.normalize) v = v.normalize('NFD').replace(/[̀-ͯ]/g, '');
  return v.replace(/\s+/g, ' ');
}

/**
 * Devuelve el precio unitario de una venta previa SOLO si existe una
 * coincidencia EXACTA en los cuatro datos: producto + vendedor + cliente
 * + cantidad. La idea: si ya le vendiste ese mismo producto, en esa misma
 * cantidad, a ese mismo cliente, debe cobrarse el mismo monto.
 *
 * Si falta cualquiera de los cuatro datos, o no hay una fila idéntica,
 * devuelve precio=null / fuente='ninguno' → el formulario deja el campo
 * en blanco para ingresar un precio nuevo.
 *
 * Recorremos de la última fila a la primera para tomar la venta más
 * reciente. Comparación case-insensitive y sin acentos.
 */
/**
 * Reparación puntual del bug donde PAGOS rellenaba el 1er abono con el monto
 * total (haciendo ver el pedido como pagado). Solo corrige filas con la firma
 * EXACTA del bug, para no tocar pagos reales:
 *   - abono1 == montoTotal (el valor por defecto erróneo)
 *   - el abono real registrado en NUEVO PEDIDO es MENOR al total
 *   - no hay abonos manuales posteriores (abono2/3/4 vacíos)
 * En esos casos pone abono1 = abono real (o vacío si fue 0) y recalcula saldo.
 * @param {boolean} dry  Si es true, solo reporta los cambios sin escribir.
 */
function repararPagosIniciales(dry) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheetPed = ss.getSheetByName(SHEET_NAME);
  const sheetPagos = ss.getSheetByName('PAGOS');
  if (!sheetPed || !sheetPagos) return { success: false, error: 'Hojas no encontradas' };

  // Mapa numPedido → abono inicial real (col J = índice 9) y total (col I = 8)
  const dataPed = sheetPed.getDataRange().getValues();
  const infoPed = {};
  for (let i = 1; i < dataPed.length; i++) {
    const np = dataPed[i][0];
    if (!np) continue;
    infoPed[np] = { abono: parseFloat(dataPed[i][9]) || 0, total: parseFloat(dataPed[i][8]) || 0 };
  }

  const dataPagos = sheetPagos.getDataRange().getValues();
  const cambios = [];
  for (let i = 1; i < dataPagos.length; i++) {
    const np = dataPagos[i][0];
    if (!np || !infoPed[np]) continue;
    const totalPagos = parseFloat(dataPagos[i][5]) || 0;
    const abono1 = parseFloat(dataPagos[i][6]) || 0;
    const abono2 = parseFloat(dataPagos[i][9]) || 0;
    const abono3 = parseFloat(dataPagos[i][12]) || 0;
    const abono4 = parseFloat(dataPagos[i][15]) || 0;
    const abonoReal = infoPed[np].abono;

    // Firma del bug: abono1 == total, sin abonos posteriores, y el abono real < total.
    const firmaBug = totalPagos > 0 && Math.abs(abono1 - totalPagos) < 0.01
                     && abono2 === 0 && abono3 === 0 && abono4 === 0
                     && abonoReal < totalPagos;
    if (!firmaBug) continue;

    const restante = Math.max(0, totalPagos - abonoReal);
    cambios.push({ pedido: np, antes: abono1, despues: abonoReal, restante: restante });
    if (!dry) {
      sheetPagos.getRange(i + 1, 7).setValue(abonoReal > 0 ? abonoReal : '');  // 1er abono
      sheetPagos.getRange(i + 1, 9).setValue(restante);                         // restante
      sheetPagos.getRange(i + 1, 19).setValue('');                             // detalle (ya no es pago completo)
      if (abonoReal === 0) sheetPagos.getRange(i + 1, 8).setValue('');         // limpia fecha si no hubo abono
    }
  }
  if (!dry) SpreadsheetApp.flush();
  return { success: true, dry: !!dry, totalCorregidos: cambios.length, cambios: cambios };
}

function getPrecioSugerido(nombreProducto, vendedor, cantidad, cliente) {
  const prodNorm = normNombre_(nombreProducto);
  const vendNorm = normNombre_(vendedor);
  const cliNorm  = normNombre_(cliente);
  const cantNum  = parseInt(cantidad) || 0;

  // Sin los 4 datos no puede haber coincidencia exacta.
  if (!prodNorm || !vendNorm || !cliNorm || cantNum <= 0) {
    return { precio: null, fuente: 'ninguno', success: true };
  }

  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();

  // Columnas (0-indexed): [3]=cliente, [4]=producto, [5]=cantidad, [6]=vendedor, [7]=precio
  for (let i = data.length - 1; i >= 1; i--) {
    if (normNombre_(data[i][4]) !== prodNorm) continue;          // producto
    if (normNombre_(data[i][6]) !== vendNorm) continue;          // vendedor
    if (normNombre_(data[i][3]) !== cliNorm) continue;           // cliente
    if ((parseInt(data[i][5]) || 0) !== cantNum) continue;       // cantidad
    const precio = parseFloat(data[i][7]) || 0;
    if (precio <= 0) continue;
    return { precio: precio, fuente: 'exacto', success: true };
  }

  return { precio: null, fuente: 'ninguno', success: true };
}

function getEstadosInsumos() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('INSUMOS_ESTADO');
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  const estados = {};
  for (let i = 1; i < data.length; i++) {
    const key = data[i][0] + '|' + data[i][1];
    estados[key] = data[i][2];
  }
  return estados;
}

function setEstadoInsumo(pedidoId, insumo, estado) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('INSUMOS_ESTADO');
  if (!sheet) return false;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === pedidoId && data[i][1] === insumo) {
      sheet.getRange(i + 1, 3).setValue(estado);
      sheet.getRange(i + 1, 4).setValue(new Date());
      return true;
    }
  }
  sheet.appendRow([pedidoId, insumo, estado, new Date()]);
  return true;
}

/**
 * Devuelve un mapa "pedido|insumo" → unidades recibidas (columna E de
 * INSUMOS_ESTADO). Solo incluye claves con cantidad > 0. Se expone junto a
 * `estados` para que la página de Recepción muestre el avance por insumo.
 */
function getCantidadesInsumos() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('INSUMOS_ESTADO');
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues();
  const out = {};
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    const q = parseInt(data[i][4]) || 0;
    if (q > 0) out[data[i][0] + '|' + data[i][1]] = q;
  }
  return out;
}

/**
 * Registra la cantidad TOTAL acumulada recibida de un insumo para un pedido
 * (columna E de INSUMOS_ESTADO). `cantidad` es un valor ABSOLUTO, no un
 * incremento — así los reintentos no duplican el conteo.
 *
 * Sincronización con Gestión (columna C = estado):
 *   - Si lo recibido alcanza o supera el total del pedido → estado 'oficina'
 *     (el insumo llegó completo).
 *   - Si baja del total y estaba en 'oficina' → vuelve a 'pendiente'.
 *   - En cualquier otro caso el estado no se toca (respeta ediciones de Gestión).
 *
 * Crea la hoja/fila si no existían. Devuelve el estado y la cantidad finales.
 */
function recibirInsumo(pedidoId, insumo, cantidadRecibida, cantidadTotal) {
  if (!pedidoId || !insumo) return { success: false, error: 'Faltan pedido o insumo' };
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('INSUMOS_ESTADO');
  if (!sheet) {
    sheet = ss.insertSheet('INSUMOS_ESTADO');
    sheet.getRange(1, 1, 1, 5).setValues([['Pedido', 'Insumo', 'Estado', 'Fecha', 'Cantidad recibida']]);
  }
  const recibido = Math.max(0, parseInt(cantidadRecibida) || 0);
  const total = parseInt(cantidadTotal) || 0;
  const completo = total > 0 && recibido >= total;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === pedidoId && data[i][1] === insumo) {
      const estadoActual = (data[i][2] || 'pendiente').toString();
      let nuevoEstado = estadoActual;
      if (completo) nuevoEstado = 'oficina';
      else if (estadoActual === 'oficina') nuevoEstado = 'pendiente';
      sheet.getRange(i + 1, 3).setValue(nuevoEstado);
      sheet.getRange(i + 1, 4).setValue(new Date());
      sheet.getRange(i + 1, 5).setValue(recibido);
      return { success: true, pedido: pedidoId, insumo: insumo, recibido: recibido, total: total, completo: completo, estado: nuevoEstado };
    }
  }
  const nuevoEstado = completo ? 'oficina' : 'pendiente';
  sheet.appendRow([pedidoId, insumo, nuevoEstado, new Date(), recibido]);
  return { success: true, pedido: pedidoId, insumo: insumo, recibido: recibido, total: total, completo: completo, estado: nuevoEstado };
}

// =================== CATÁLOGOS ===================

function leerListaSimple(nombreHoja) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(nombreHoja);
  if (!sheet) sheet = crearHojaCatalogo(ss, nombreHoja);
  const data = sheet.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const v = (data[i][0] || '').toString().trim();
    if (v) out.push(v);
  }
  return Array.from(new Set(out)).sort((a, b) => a.localeCompare(b, 'es'));
}

function agregarASimple(nombreHoja, valor) {
  try {
    if (!valor) return { success: false, error: 'Valor vacío' };
    const v = valor.toString().trim();
    if (!v) return { success: false, error: 'Valor vacío' };

    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName(nombreHoja);
    if (!sheet) sheet = crearHojaCatalogo(ss, nombreHoja);

    const data = sheet.getDataRange().getValues();
    const vNorm = v.toLowerCase();
    for (let i = 1; i < data.length; i++) {
      if ((data[i][0] || '').toString().trim().toLowerCase() === vNorm) {
        return { success: true, agregado: false, motivo: 'Ya existía' };
      }
    }
    const fechaStr = Utilities.formatDate(new Date(), 'America/Lima', 'dd/MM/yyyy HH:mm');
    sheet.appendRow([v, fechaStr]);
    return { success: true, agregado: true, valor: v };
  } catch (err) {
    return { success: false, error: 'agregarASimple: ' + err.message };
  }
}

function editarItemCatalogo(nombreHoja, viejo, nuevo, tipo) {
  try {
    if (!viejo || !nuevo) return { success: false, error: 'Faltan parámetros' };
    const viejoT = viejo.toString().trim();
    const nuevoT = nuevo.toString().trim();
    if (!viejoT || !nuevoT) return { success: false, error: 'Valor vacío' };
    if (viejoT.toLowerCase() === nuevoT.toLowerCase()) {
      return { success: true, motivo: 'Sin cambios' };
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(nombreHoja);
    if (!sheet) return { success: false, error: 'Hoja ' + nombreHoja + ' no existe' };

    const data = sheet.getDataRange().getValues();
    const nuevoNorm = nuevoT.toLowerCase();
    const viejoNorm = viejoT.toLowerCase();
    let filaAEditar = -1;
    for (let i = 1; i < data.length; i++) {
      const v = (data[i][0] || '').toString().trim().toLowerCase();
      if (v === nuevoNorm && v !== viejoNorm) {
        return { success: false, error: 'Ya existe un item con ese nombre nuevo' };
      }
      if (v === viejoNorm) filaAEditar = i + 1;
    }
    if (filaAEditar < 0) return { success: false, error: 'No se encontró el item original' };

    sheet.getRange(filaAEditar, 1).setValue(nuevoT);

    const sheetPed = ss.getSheetByName(SHEET_NAME);
    const colPed = tipo === 'cliente' ? 4 : 5;
    let actualizados = 0;
    if (sheetPed) {
      const dataPed = sheetPed.getDataRange().getValues();
      for (let i = 1; i < dataPed.length; i++) {
        const valActual = (dataPed[i][colPed - 1] || '').toString().trim();
        if (valActual.toLowerCase() === viejoNorm) {
          sheetPed.getRange(i + 1, colPed).setValue(nuevoT);
          actualizados++;
        }
      }
    }

    SpreadsheetApp.flush();
    return { success: true, viejo: viejoT, nuevo: nuevoT, pedidosActualizados: actualizados };
  } catch (err) {
    return { success: false, error: 'editarItemCatalogo: ' + err.message };
  }
}

function eliminarItemCatalogo(nombreHoja, valor) {
  try {
    if (!valor) return { success: false, error: 'Valor vacío' };
    const v = valor.toString().trim();
    if (!v) return { success: false, error: 'Valor vacío' };

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(nombreHoja);
    if (!sheet) return { success: false, error: 'Hoja ' + nombreHoja + ' no existe' };

    const data = sheet.getDataRange().getValues();
    const vNorm = v.toLowerCase();
    let borradas = 0;
    for (let i = data.length - 1; i >= 1; i--) {
      const cell = (data[i][0] || '').toString().trim().toLowerCase();
      if (cell === vNorm) {
        sheet.deleteRow(i + 1);
        borradas++;
      }
    }
    if (borradas === 0) return { success: false, error: 'No se encontró el item' };

    SpreadsheetApp.flush();
    return { success: true, eliminado: v, filas: borradas };
  } catch (err) {
    return { success: false, error: 'eliminarItemCatalogo: ' + err.message };
  }
}

function crearHojaCatalogo(ss, nombre) {
  const sheet = ss.insertSheet(nombre);
  sheet.getRange(1, 1, 1, 2).setValues([['Nombre', 'Fecha registro']]);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
  return sheet;
}

function inicializarCatalogos() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const creadas = [];
  if (!ss.getSheetByName(CLIENTES_SHEET)) { crearHojaCatalogo(ss, CLIENTES_SHEET); creadas.push(CLIENTES_SHEET); }
  if (!ss.getSheetByName(PRODUCTOS_SHEET)) { crearHojaCatalogo(ss, PRODUCTOS_SHEET); creadas.push(PRODUCTOS_SHEET); }

  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const clientesUnicos = new Set();
  const productosUnicos = new Set();
  for (let i = 1; i < data.length; i++) {
    const c = (data[i][3] || '').toString().trim();
    const p = (data[i][4] || '').toString().trim();
    if (c) clientesUnicos.add(c);
    if (p) productosUnicos.add(p);
  }
  let cAgregados = 0, pAgregados = 0;
  Array.from(clientesUnicos).forEach(c => { if (agregarASimple(CLIENTES_SHEET, c).agregado) cAgregados++; });
  Array.from(productosUnicos).forEach(p => { if (agregarASimple(PRODUCTOS_SHEET, p).agregado) pAgregados++; });

  return {
    success: true,
    hojasCreadas: creadas,
    clientesAgregados: cAgregados,
    productosAgregados: pAgregados
  };
}
