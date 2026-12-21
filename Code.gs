/**
 * Backend Google Apps Script para Cartera de Seguros (Paraná / GLM -> Google Sheets)
 *
 * Pasos de configuración inicial:
 * 1. Crear una hoja de cálculo nueva en Google Sheets.
 * 2. Ir a Extensiones -> Apps Script y pegar este código en Code.gs.
 * 3. (Opcional) Cambiar API_TOKEN por una clave propia para proteger tu cartera.
 * 4. Ejecutar la función setupDatabase() una sola vez (autorizar permisos).
 * 5. Implementar -> Nueva implementación -> Aplicación web:
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier usuario
 * 6. Copiar la URL /exec y pegarla en Configuración dentro de index.html.
 */

const API_TOKEN = ''; // Ej: 'mi-clave-segura-2026' (si queda vacío, no exige token)

const SHEETS_SCHEMA = {
  Clientes: [
    'ClienteId', 'Apellido', 'Nombre', 'TipoDoc', 'NroDoc', 'CUIT',
    'FechaNac', 'CondIVA', 'Domicilio', 'Localidad', 'Provincia', 'CP',
    'Telefono', 'TelefonoWA', 'Email', 'OptInAvisos', 'NotasContacto', 'ActualizadoEl'
  ],
  Polizas: [
    'Poliza', 'NroPolRenov', 'ClienteId', 'Ramo', 'RamoDesc', 'Estado',
    'InicioVigencia', 'FinVigencia', 'TipoFacturacion', 'Cuotas',
    'Conducto', 'NumeroFormaPago', 'PolizaVidaVinculada', 'ActualizadoEl'
  ],
  Riesgos_Vehiculos: [
    'Clave', 'Poliza', 'Item', 'Patente', 'Marca', 'Modelo', 'Anio',
    'TipoVehiculo', 'Carroceria', 'Chasis', 'Motor', 'CodigoInfoauto',
    'Uso', 'Valor', 'CoberturaId', 'DescripcionCobertura', 'RC',
    'ClausulaAjuste', 'Localizador', 'ActualizadoEl'
  ],
  Operaciones: [
    'Clave', 'OperacionId', 'Poliza', 'Endoso', 'Item', 'TipoNegocio',
    'FechaEmision', 'InicioVigencia', 'FinVigencia', 'PrimaTotal',
    'PremioTotal', 'PrimeraCuotaTotal', 'VtoPrimeraCuota',
    'CantidadCuotas', 'PolizaVidaFusionada', 'ImportadoEl'
  ],
  Cobranzas: [
    'Clave', 'Ramo', 'RamoDesc', 'Poliza', 'Endoso', 'Cuota',
    'Tipo', 'Fecha', 'PremioTotal', 'PrimaTotal', 'Canal',
    'Asociada', 'PolizaVidaFusionada', 'ImportadoEl'
  ],
  Log_Importaciones: [
    'ImportId', 'FechaHora', 'TipoArchivo', 'NombreArchivo',
    'FilasLeidas', 'FilasFusionadas', 'Nuevos', 'Actualizados', 'Observaciones'
  ]
};

/**
 * Ejecutar una sola vez para crear todas las pestañas y encabezados.
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS_SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
    }
    const headers = SHEETS_SCHEMA[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#0f172a')
        .setFontColor('#f8fafc');
    }
  });
  return 'Base de datos inicializada correctamente.';
}

/**
 * Respuesta JSON unificada.
 */
function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Verifica el token si está configurado.
 */
function checkAuth(token) {
  if (!API_TOKEN) return true;
  return String(token || '') === String(API_TOKEN);
}

/**
 * GET: lectura rápida de la cartera o ping.
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (!checkAuth(params.token)) {
      return jsonResponse({ ok: false, error: 'Token inválido' });
    }
    const action = params.action || 'ping';
    if (action === 'ping') {
      return jsonResponse({ ok: true, message: 'API activa', timestamp: new Date().toISOString() });
    }
    if (action === 'getPortfolio') {
      return jsonResponse({ ok: true, data: readAllTables() });
    }
    return jsonResponse({ ok: false, error: 'Acción GET no soportada: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

/**
 * POST: usar Content-Type: text/plain desde GitHub Pages para evitar CORS preflight.
 */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (!checkAuth(body.token)) {
      return jsonResponse({ ok: false, error: 'Token inválido' });
    }
    const action = body.action || '';
    if (action === 'getPortfolio') {
      return jsonResponse({ ok: true, data: readAllTables() });
    }
    if (action === 'importEmision') {
      const res = importEmisionBatch(body.payload || {}, body.meta || {});
      return jsonResponse({ ok: true, result: res });
    }
    if (action === 'importCobranza') {
      const res = importCobranzaBatch(body.payload || {}, body.meta || {});
      return jsonResponse({ ok: true, result: res });
    }
    if (action === 'updateCliente') {
      const res = updateClienteRow(body.cliente || {});
      return jsonResponse({ ok: true, result: res });
    }
    if (action === 'fetchGmailDocs') {
      const res = fetchGmailDocsBatch(body.maxMessages || 25);
      return jsonResponse({ ok: true, result: res });
    }
    if (action === 'markGmailRead') {
      const res = markGmailMessagesRead(body.messageIds || []);
      return jsonResponse({ ok: true, result: res });
    }
    if (action === 'setup') {
      setupDatabase();
      return jsonResponse({ ok: true, message: 'Estructura creada' });
    }
    return jsonResponse({ ok: false, error: 'Acción POST no soportada: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message, stack: err.stack });
  }
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    setupDatabase();
    sh = ss.getSheetByName(name);
  }
  return sh;
}

function sheetToObjects(name) {
  const sh = getSheet(name);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const headers = SHEETS_SCHEMA[name];
  const values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map(function (row) {
    const obj = {};
    headers.forEach(function (h, i) {
      let v = row[i];
      if (v instanceof Date) {
        v = Utilities.formatDate(v, Session.getScriptTimeZone() || 'America/Argentina/Mendoza', 'yyyy-MM-dd');
      }
      obj[h] = (v === null || v === undefined) ? '' : v;
    });
    return obj;
  });
}

function readAllTables() {
  return {
    Clientes: sheetToObjects('Clientes'),
    Polizas: sheetToObjects('Polizas'),
    Riesgos_Vehiculos: sheetToObjects('Riesgos_Vehiculos'),
    Operaciones: sheetToObjects('Operaciones'),
    Cobranzas: sheetToObjects('Cobranzas'),
    Log_Importaciones: sheetToObjects('Log_Importaciones')
  };
}

/**
 * Upsert genérico en memoria + escritura por lote (rápido para Apps Script).
 */
function upsertRows(sheetName, keyField, incomingRows, preserveFields) {
  if (!incomingRows || incomingRows.length === 0) {
    return { inserted: 0, updated: 0 };
  }
  const sh = getSheet(sheetName);
  const headers = SHEETS_SCHEMA[sheetName];
  const keyIdx = headers.indexOf(keyField);
  const preserveSet = new Set(preserveFields || []);

  const lastRow = sh.getLastRow();
  let existingData = [];
  const indexByKey = {};

  if (lastRow >= 2) {
    existingData = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
    for (let i = 0; i < existingData.length; i++) {
      const k = String(existingData[i][keyIdx] || '').trim();
      if (k) indexByKey[k] = i;
    }
  }

  let inserted = 0;
  let updated = 0;
  const toAppend = [];
  const appendIndexByKey = {};

  incomingRows.forEach(function (obj) {
    const k = String(obj[keyField] || '').trim();
    if (!k) return;
    if (Object.prototype.hasOwnProperty.call(indexByKey, k) && indexByKey[k] >= 0) {
      const rowIdx = indexByKey[k];
      const current = existingData[rowIdx];
      headers.forEach(function (h, c) {
        const incomingVal = obj[h];
        if (preserveSet.has(h)) {
          // No pisar notas/opt-in ni datos ya cargados manualmente si el nuevo viene vacío
          if (incomingVal !== '' && incomingVal !== null && incomingVal !== undefined && !current[c]) {
            current[c] = incomingVal;
          }
        } else if (incomingVal !== undefined && incomingVal !== null && incomingVal !== '') {
          current[c] = incomingVal;
        }
      });
      updated++;
    } else if (Object.prototype.hasOwnProperty.call(appendIndexByKey, k)) {
      const current = toAppend[appendIndexByKey[k]];
      headers.forEach(function (h, c) {
        const incomingVal = obj[h];
        if (preserveSet.has(h)) {
          if (incomingVal !== '' && incomingVal !== null && incomingVal !== undefined && !current[c]) {
            current[c] = incomingVal;
          }
        } else if (incomingVal !== undefined && incomingVal !== null && incomingVal !== '') {
          current[c] = incomingVal;
        }
      });
    } else {
      const newRow = headers.map(function (h) {
        return (obj[h] === undefined || obj[h] === null) ? '' : obj[h];
      });
      appendIndexByKey[k] = toAppend.length;
      toAppend.push(newRow);
      inserted++;
    }
  });

  if (updated > 0 && existingData.length > 0) {
    sh.getRange(2, 1, existingData.length, headers.length).setValues(existingData);
  }
  if (toAppend.length > 0) {
    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, toAppend.length, headers.length).setValues(toAppend);
  }
  return { inserted: inserted, updated: updated };
}

function nowStamp() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Argentina/Mendoza', 'yyyy-MM-dd HH:mm:ss');
}

function appendLog(tipoArchivo, nombreArchivo, filasLeidas, filasFusionadas, nuevos, actualizados, obs) {
  const sh = getSheet('Log_Importaciones');
  const row = [
    Utilities.getUuid().slice(0, 8),
    nowStamp(),
    tipoArchivo,
    nombreArchivo || '',
    filasLeidas || 0,
    filasFusionadas || 0,
    nuevos || 0,
    actualizados || 0,
    obs || ''
  ];
  sh.appendRow(row);
}

/**
 * Importación incremental del CSV de Emisiones (ya fusionado Auto+Vida en el cliente).
 */
function importEmisionBatch(payload, meta) {
  const ts = nowStamp();
  const clientes = (payload.clientes || []).map(function (c) {
    return Object.assign({}, c, { ActualizadoEl: ts });
  });
  const polizas = (payload.polizas || []).map(function (p) {
    return Object.assign({}, p, { ActualizadoEl: ts });
  });
  const riesgos = (payload.riesgos || []).map(function (r) {
    return Object.assign({}, r, { ActualizadoEl: ts });
  });
  const operaciones = (payload.operaciones || []).map(function (o) {
    return Object.assign({}, o, { ImportadoEl: ts });
  });

  const resCli = upsertRows('Clientes', 'ClienteId', clientes, ['OptInAvisos', 'NotasContacto', 'Telefono', 'TelefonoWA', 'Email']);
  const resPol = upsertRows('Polizas', 'Poliza', polizas, ['PolizaVidaVinculada']);
  const resRie = upsertRows('Riesgos_Vehiculos', 'Clave', riesgos, []);
  const resOp  = upsertRows('Operaciones', 'Clave', operaciones, []);

  const totalNuevos = resCli.inserted + resPol.inserted + resRie.inserted + resOp.inserted;
  const totalAct = resCli.updated + resPol.updated + resRie.updated + resOp.updated;

  appendLog(
    'EMISION',
    meta.fileName || '',
    meta.rawCount || 0,
    operaciones.length,
    totalNuevos,
    totalAct,
    'Cli +' + resCli.inserted + '/~' + resCli.updated +
    ' | Pol +' + resPol.inserted + '/~' + resPol.updated +
    ' | Op +' + resOp.inserted + '/~' + resOp.updated
  );

  return {
    clientes: resCli,
    polizas: resPol,
    riesgos: resRie,
    operaciones: resOp
  };
}

/**
 * Importación incremental del XML de Cobranzas.
 * Si llegan Notas de Crédito de ramo 19 sin <asociada>, las vincula usando PolizaVidaVinculada en Sheets.
 */
function importCobranzaBatch(payload, meta) {
  const ts = nowStamp();
  const polizasExistentes = sheetToObjects('Polizas');
  const vidaToAuto = {};
  polizasExistentes.forEach(function (p) {
    if (p.PolizaVidaVinculada) {
      String(p.PolizaVidaVinculada).split(',').forEach(function (pv) {
        const clean = pv.trim();
        if (clean) vidaToAuto[clean] = { poliza: String(p.Poliza), ramo: String(p.Ramo) };
      });
    }
  });

  const cobranzas = (payload.cobranzas || []).map(function (cb) {
    return Object.assign({}, cb, { ImportadoEl: ts });
  });

  // Resolver cualquier vida suelta (asociada=0) que haya quedado pendiente desde el navegador
  const orphanVidas = payload.orphanVidas || [];
  const byKey = {};
  cobranzas.forEach(function (c) { byKey[c.Clave] = c; });

  let resolvedOrphans = 0;
  orphanVidas.forEach(function (ov) {
    const mapInfo = vidaToAuto[String(ov.Poliza)];
    if (!mapInfo) return;
    // Buscar si ya existe un movimiento de la póliza auto en la misma fecha/tipo/cuota
    const target = cobranzas.find(function (c) {
      return String(c.Poliza) === mapInfo.poliza && c.Fecha === ov.Fecha && c.Tipo === ov.Tipo && String(c.Cuota) === String(ov.Cuota);
    });
    if (target) {
      target.PremioTotal = round2(Number(target.PremioTotal || 0) + Number(ov.PremioTotal || 0));
      target.PrimaTotal = round2(Number(target.PrimaTotal || 0) + Number(ov.PrimaTotal || 0));
      target.PolizaVidaFusionada = target.PolizaVidaFusionada
        ? (target.PolizaVidaFusionada + ',' + ov.Poliza)
        : String(ov.Poliza);
      resolvedOrphans++;
    } else {
      cobranzas.push(Object.assign({}, ov, {
        Poliza: mapInfo.poliza,
        Ramo: mapInfo.ramo,
        RamoDesc: mapInfo.ramo === '14' ? 'Moto' : 'Auto',
        Clave: mapInfo.poliza + '_' + ov.Endoso + '_' + ov.Cuota + '_' + ov.Fecha + '_' + ov.Tipo,
        PolizaVidaFusionada: String(ov.Poliza),
        ImportadoEl: ts
      }));
      resolvedOrphans++;
    }
  });

  const resCob = upsertRows('Cobranzas', 'Clave', cobranzas, []);
  appendLog(
    'COBRANZA',
    meta.fileName || '',
    meta.rawCount || 0,
    cobranzas.length,
    resCob.inserted,
    resCob.updated,
    'Vida huérfanas resueltas por mapa: ' + resolvedOrphans + (orphanVidas.length - resolvedOrphans > 0 ? ' (sin match: ' + (orphanVidas.length - resolvedOrphans) + ')' : '')
  );

  return { cobranzas: resCob, resolvedOrphans: resolvedOrphans, unmatchedOrphans: orphanVidas.length - resolvedOrphans };
}

/**
 * Actualiza datos de contacto de un cliente desde la web.
 */
function updateClienteRow(cliente) {
  if (!cliente || !cliente.ClienteId) {
    throw new Error('Falta ClienteId');
  }
  cliente.ActualizadoEl = nowStamp();
  const res = upsertRows('Clientes', 'ClienteId', [cliente], []);
  return res;
}

function round2(n) {
  return Math.round((Number(n) + Number.EPSILON) * 100) / 100;
}


/**
 * Clasifica un adjunto PDF según su prefijo (CUP, COB, POL, TAR).
 */
function classifyDocFilename(filename) {
  const upper = String(filename || '').trim().toUpperCase();
  if (!upper.endsWith('.PDF')) return null;
  if (upper.indexOf('CUP') === 0) return { category: 'cupon', folder: 'Cupones' };
  if (upper.indexOf('COB') === 0) return { category: 'certificado', folder: 'Certificados' };
  if (upper.indexOf('POL') === 0) return { category: 'poliza', folder: 'Polizas' };
  if (upper.indexOf('TAR') === 0) return { category: 'tarjeta', folder: 'Tarjetas_Mercosur' };
  return null;
}

/**
 * Busca correos no leídos en Gmail con PDFs CUP, COB, POL o TAR y devuelve los bytes en base64.
 * No marca como leídos acá: el frontend confirma con markGmailRead una vez que guardó los archivos en disco.
 */
function fetchGmailDocsBatch(maxMessages) {
  const limit = Math.min(Math.max(Number(maxMessages) || 25, 1), 50);
  const query = 'is:unread has:attachment filename:(CUP*.pdf OR COB*.pdf OR POL*.pdf OR TAR*.pdf)';
  const threads = GmailApp.search(query, 0, limit + 1);
  const hasMore = threads.length > limit;
  const slice = hasMore ? threads.slice(0, limit) : threads;

  const files = [];
  const messageIds = [];
  let scannedMessages = 0;

  for (let t = 0; t < slice.length; t++) {
    const msgs = slice[t].getMessages();
    for (let m = 0; m < msgs.length; m++) {
      const msg = msgs[m];
      if (!msg.isUnread()) continue;
      scannedMessages++;
      const atts = msg.getAttachments();
      let matchedInMsg = false;

      for (let a = 0; a < atts.length; a++) {
        const att = atts[a];
        const name = att.getName() || '';
        const info = classifyDocFilename(name);
        if (!info) continue;

        files.push({
          messageId: msg.getId(),
          filename: name,
          category: info.category,
          folder: info.folder,
          base64: Utilities.base64Encode(att.getBytes())
        });
        matchedInMsg = true;
      }

      if (matchedInMsg) {
        messageIds.push(msg.getId());
      }
    }
  }

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Argentina/Mendoza', 'yyyy-MM-dd');
  return {
    date: today,
    files: files,
    messageIds: messageIds,
    scannedMessages: scannedMessages,
    totalThreadsFound: slice.length,
    hasMore: hasMore
  };
}

/**
 * Marca como leídos únicamente los correos cuyos PDFs fueron guardados correctamente en el equipo.
 */
function markGmailMessagesRead(messageIds) {
  let marked = 0;
  const seen = {};
  (messageIds || []).forEach(function (id) {
    const key = String(id || '').trim();
    if (!key || seen[key]) return;
    seen[key] = true;
    try {
      const msg = GmailApp.getMessageById(key);
      if (msg && msg.isUnread()) {
        msg.markRead();
        marked++;
      }
    } catch (err) {
      // Ignorar si un mensaje ya fue borrado o movido
    }
  });
  return { marked: marked };
}
