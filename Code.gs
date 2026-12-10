/**
 * NEUMANN — PLANTAS Y EQUIPOS TÉRMICOS
 * Módulo de Rendiciones de Cuenta (Google Apps Script)
 * Compatible y en convivencia con AppSheet sobre los libros corporativos.
 */

const CONFIG = {
  SHEETS: {
    RENDICIONES: {
      id: '1ExRmb_wv8q36U1XCP-BtHyd35zWemzoUod5KGB3Ugr0',
      padre: '680_INFORME_RENDICION',
      detalle: '681_DETALLE_RENDICION'
    },
    TRABAJADORES: {
      id: '1KYJj4G6o4x0IkOGxQ2zA5kOgQD4vbYiKutgaIZFQNUw',
      hoja: '700_TRABAJADOR'
    },
    PRODUCTOS: {
      id: '1D67i3qE_m-JqUONiCOzBisnU0pU6f8jo7tiRii78RcI',
      hoja: '100_MAESTRO_PRODUCTOS',
      categorias: '101_CATEGORIAS_PRODUCTOS',
      subcategorias: '102_SUBCATEGORIAS_PRODUCTOS'
    },
    PROVEEDORES: {
      id: '1TvYSd4oPzEMe5Ip5W55j-ReqG1fQdJ2OJi8FP4YnCWw',
      hoja: '550_PROVEEDORES'
    },
    BODEGA: {
      id: '1zSg5RRQOpWIiFgJsdcKk2K-IjUfMBOmE_0-qHXsKhi8',
      padre: '250_ENTRADA_BODEGA',
      detalle: '251_DET_ENTRADA_BOD'
    },
    PROCESO: {
      id: '12fsO7gBlRsT2tnph78RXJnEWwKQvjah3q4hp5wS2Lwc',
      proyectos: '411_PROYECTOS',
      componentes: '412_COMPONENTES'
    }
  },
  DRIVE_FOLDER_ID: '16PYlRRbKLTBIdBcDAXaMHuBNgyNRc3HJ',
  CACHE_TTL_SEC: 900,
  TZ: 'America/Santiago'
};

const EXTRA_COLS_680 = [
  'ESTADO',
  'DIFERENCIA',
  'FECHA_APROBACION',
  'OBS_APROBACION',
  'URL_INFORME_PDF'
];

const EXTRA_COLS_681 = [
  'FORMA_PAGO',
  'MOTIVO',
  'SUBCATEGORIA',
  'CUENTA_CONTABLE',
  'CENTRO_COSTO_NOMBRE',
  'SUBCENTRO_COSTO',
  'UNIDAD_NEGOCIO',
  'SUBUNIDAD_NEGOCIO',
  'ID_ENTRADA_BODEGA',
  'ESTADO_BODEGA',
  'ITEMS_BODEGA_JSON'
];

const CACHE_KEYS = {
  PROD_META: 'NEUMANN_PROD_COMPACT_META_V1',
  PROD_PREFIX: 'NEUMANN_PROD_COMPACT_CHUNK_V1_',
  PROV_META: 'NEUMANN_PROV_COMPACT_META_V1',
  PROV_PREFIX: 'NEUMANN_PROV_COMPACT_CHUNK_V1_'
};

/**
 * Punto de entrada de la Web App.
 */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var tpl = HtmlService.createTemplateFromFile('Index');
  tpl.initialParams = JSON.stringify({
    vista: params.vista || '',
    rut: params.rut || '',
    id: params.id || ''
  });
  return tpl
    .evaluate()
    .setTitle('Neumann · Rendiciones de Cuenta')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Incluye parciales HTML (Styles, AppScript).
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* ==========================================================================
   API PÚBLICA PARA EL CLIENTE (google.script.run)
   ========================================================================== */

/**
 * Carga inicial de catálogos, rendiciones y recepciones de bodega.
 */
function getInitialData(forceRefresh) {
  if (forceRefresh) {
    clearCatalogCache_();
  }

  var settings = getSettings_();
  var trabData = loadTrabajadores_();
  var procData = loadProyectosYComponentes_();
  var subcatsData = loadSubcategorias_();
  var productosCompact = loadProductosCompact_(subcatsData.byId, subcatsData.byCode, forceRefresh);
  var proveedoresCompact = loadProveedoresCompact_(forceRefresh);
  var rendData = loadRendiciones_();
  var bodegaData = loadEntradasBodega_();
  var configStatus = inspectConfigStatus_(trabData.aprobadores.length);

  return {
    catalogos: {
      trabajadores: trabData.trabajadores,
      aprobadores: trabData.aprobadores,
      aprobadoresCount: trabData.aprobadores.length,
      bodegueros: trabData.bodegueros,
      proyectos: procData.proyectos,
      componentes: procData.componentes,
      subcategorias: subcatsData.list,
      productosCompact: productosCompact,
      proveedoresCompact: proveedoresCompact
    },
    rendiciones: rendData.rendiciones,
    entradasBodega: bodegaData.entradas,
    configStatus: configStatus,
    settings: settings,
    webAppUrl: safeGetScriptUrl_(),
    lastUpdated: Utilities.formatDate(new Date(), CONFIG.TZ, 'dd/MM/yyyy HH:mm:ss')
  };
}

/**
 * Verifica y agrega las columnas nuevas al final de 680_INFORME_RENDICION y 681_DETALLE_RENDICION
 * sin modificar ni reordenar las 17 columnas existentes compatibles con AppSheet.
 */
function inicializarColumnasRendiciones() {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ss = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
    var sh680 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
    var sh681 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);
    if (!sh680 || !sh681) {
      throw new Error('No se encontraron las hojas 680_INFORME_RENDICION o 681_DETALLE_RENDICION.');
    }
    var res680 = ensureColumns_(sh680, EXTRA_COLS_680);
    var res681 = ensureColumns_(sh681, EXTRA_COLS_681);
    return {
      ok: true,
      hoja680: res680,
      hoja681: res681,
      mensaje: 'Columnas verificadas correctamente.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Guarda o actualiza una rendición (cabecera 680 + detalle 681), sube respaldos/firma a Drive
 * y genera solicitudes de entrada a bodega (250 + 251) para los gastos que lo requieran.
 */
function guardarRendicion(payload) {
  if (!payload || !payload.cabecera) {
    throw new Error('Datos de rendición incompletos.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ssRend = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
    var sh680 = ssRend.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
    var sh681 = ssRend.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);
    if (!sh680 || !sh681) {
      throw new Error('Hojas de rendiciones no disponibles.');
    }

    ensureColumns_(sh680, EXTRA_COLS_680);
    ensureColumns_(sh681, EXTRA_COLS_681);

    var cab = payload.cabecera;
    var gastos = Array.isArray(payload.gastos) ? payload.gastos : [];
    var workers = loadTrabajadores_();
    var workerMap = {};
    workers.all.forEach(function(w) { workerMap[String(w.rut)] = w; });

    var trabInfo = workerMap[String(cab.idTrabajador || '')] || {};
    var idInformeRend = cab.idInformeRend ? String(cab.idInformeRend).trim() : generateShortId_();
    var fechaCab = formatDateCL_(cab.fecha || new Date());
    var iniciales = (trabInfo.iniciales || extractInitials_(cab.nombreTrabajador || '') || 'NM').toUpperCase();

    var existing680 = readSheetAsObjects_(sh680);
    var existingRowInfo = null;
    for (var i = 0; i < existing680.rows.length; i++) {
      if (String(existing680.rows[i].data.ID_INFORME_REND) === idInformeRend) {
        existingRowInfo = existing680.rows[i];
        break;
      }
    }

    var folio = (existingRowInfo && existingRowInfo.data.ID_INFORME_GASTO)
      ? String(existingRowInfo.data.ID_INFORME_GASTO)
      : (cab.idInformeGasto ? String(cab.idInformeGasto) : generateUniqueFolio_(existing680.rows, cab.fecha, iniciales));

    var folioFolder = getOrCreateSubfolder_(CONFIG.DRIVE_FOLDER_ID, folio);

    // Subir firma del trabajador si viene nueva en base64
    var firmaTrabUrl = (existingRowInfo && existingRowInfo.data.FIRMA_TRABAJADOR) ? String(existingRowInfo.data.FIRMA_TRABAJADOR) : '';
    if (cab.firmaTrabajadorBase64 && cab.firmaTrabajadorBase64.indexOf('data:image') === 0) {
      firmaTrabUrl = uploadBase64ToDrive_(
        folioFolder,
        cab.firmaTrabajadorBase64,
        folio + '_FIRMA_TRABAJADOR_' + idInformeRend + '.png'
      );
    } else if (cab.firmaTrabajadorUrl) {
      firmaTrabUrl = cab.firmaTrabajadorUrl;
    }

    // Procesar gastos, subir fotos de respaldo y generar entradas de bodega si corresponde
    var totalRendido = 0;
    var entradasCreadas = [];
    var existing681 = readSheetAsObjects_(sh681);
    var existingDetalleById = {};
    existing681.rows.forEach(function(r) {
      existingDetalleById[String(r.data.ID_RENDICION)] = r.data;
    });

    var ssBodega = null;
    var sh250 = null;
    var sh251 = null;
    var settings = getSettings_();

    var processedGastos = gastos.map(function(g, idx) {
      var idRend = g.idRendicion ? String(g.idRendicion).trim() : generateShortId_();
      var prevDet = existingDetalleById[idRend] || {};
      var montoNum = toNumber_(g.monto);
      totalRendido += montoNum;

      var fotoUrl = g.fotoDocUrl || prevDet.FOTO_DOC || '';
      if (g.fotoDocBase64 && g.fotoDocBase64.indexOf('data:image') === 0) {
        fotoUrl = uploadBase64ToDrive_(
          folioFolder,
          g.fotoDocBase64,
          folio + '_DOC_' + (idx + 1) + '_' + idRend + '.jpg'
        );
      }

      var reqBodega = String(g.ingresoBodega || 'NO').toUpperCase() === 'SI' ? 'SI' : 'NO';
      var idEntradaBodega = g.idEntradaBodega || prevDet.ID_ENTRADA_BODEGA || '';
      var estadoBodega = g.estadoBodega || prevDet.ESTADO_BODEGA || (reqBodega === 'SI' ? 'PENDIENTE' : '');
      var itemsBodega = Array.isArray(g.itemsBodega) ? g.itemsBodega : [];

      // Respaldo adicional de bodega si viene en base64
      var respaldoBodegaUrl = g.respaldoBodegaUrl || '';
      if (g.respaldoBodegaBase64 && g.respaldoBodegaBase64.indexOf('data:') === 0) {
        respaldoBodegaUrl = uploadBase64ToDrive_(
          folioFolder,
          g.respaldoBodegaBase64,
          folio + '_BODEGA_RESP_' + (idx + 1) + '_' + idRend
        );
      }

      // Crear solicitud en 250_ENTRADA_BODEGA y 251_DET_ENTRADA_BOD si requiere bodega y aún no tiene entrada
      if (reqBodega === 'SI' && !idEntradaBodega) {
        if (!ssBodega) {
          ssBodega = SpreadsheetApp.openById(CONFIG.SHEETS.BODEGA.id);
          sh250 = ssBodega.getSheetByName(CONFIG.SHEETS.BODEGA.padre);
          sh251 = ssBodega.getSheetByName(CONFIG.SHEETS.BODEGA.detalle);
        }
        if (sh250 && sh251) {
          idEntradaBodega = generateShortId_();
          estadoBodega = g.estadoRecepcion || 'PENDIENTE';

          var bodegaItemsFinal = itemsBodega.length > 0 ? itemsBodega : [{
            codigoProducto: g.idProducto || '',
            descripcionProducto: g.descripcionProducto || '',
            cantidad: 1,
            costoUnit: montoNum
          }];

          var valorTotalBod = 0;
          var rows251 = [];
          bodegaItemsFinal.forEach(function(item) {
            var cant = toNumber_(item.cantidad) || 1;
            var cu = toNumber_(item.costoUnit);
            var ct = cu > 0 ? Math.round(cant * cu) : Math.round(montoNum / bodegaItemsFinal.length);
            valorTotalBod += ct;
            rows251.push({
              ID_DET_ENT_BOD: generateShortId_(),
              ID_ENTRADA_BODEGA: idEntradaBodega,
              ID_PRODUCTO: String(item.codigoProducto || g.idProducto || ''),
              DESCRPCION_PRODUCTO: String(item.descripcionProducto || g.descripcionProducto || ''),
              CANTIDAD: cant,
              COSTO_UNIT: cu > 0 ? cu : Math.round(ct / cant),
              COSTO_TOTAL: ct,
              ID_OC_DET: ''
            });
          });

          var encargadoObj = workerMap[String(g.encargadoBodegaId || '')] || {};
          var obsBodega = 'REND:' + folio +
            (encargadoObj.nombre ? ' | Encargado: ' + encargadoObj.nombre : '') +
            (g.motivo ? ' | Motivo: ' + g.motivo : '') +
            (respaldoBodegaUrl ? ' | Respaldo: ' + respaldoBodegaUrl : '');

          appendRowByHeaders_(sh250, {
            ID_ENTRADA_BODEGA: idEntradaBodega,
            FECHA_ENTRADA: formatDateCL_(g.fechaGasto || new Date()),
            MONEDA: 'PESOS CHILENOS',
            TIPO_DOCUMENTO: String(g.tipoDoc || 'BOLETA').toUpperCase(),
            NUMERO_DOC: '',
            RUT_PROVEEDOR: String(g.rutProveedor || g.idProveedor || ''),
            RAZON_SOCIAL: String(g.nombreProveedor || ''),
            BODEGA: String(g.bodegaNombre || 'PRINCIPAL').toUpperCase(),
            OBSERVACIONES: obsBodega,
            VALOR_TOTAL: valorTotalBod || montoNum,
            ID_OC: '',
            NRO_DOC_PROVEEDOR: String(g.nDoc || ''),
            ESTADO_RECEPCION: estadoBodega,
            DETALLE_CONFLICTO: ''
          });

          rows251.forEach(function(r251) {
            appendRowByHeaders_(sh251, r251);
          });

          entradasCreadas.push({
            idEntradaBodega: idEntradaBodega,
            folio: folio,
            encargadoId: g.encargadoBodegaId || '',
            encargadoEmail: encargadoObj.mail || settings.fallbackBodegaEmail || '',
            encargadoNombre: encargadoObj.nombre || 'Encargado de Bodega',
            proveedor: g.nombreProveedor || '',
            nDoc: g.nDoc || '',
            itemsCount: rows251.length,
            monto: valorTotalBod || montoNum
          });
        }
      }

      return {
        ID_RENDICION: idRend,
        ID_INFORME_REND: idInformeRend,
        FECHA_GASTO: formatDateCL_(g.fechaGasto || cab.fecha || new Date()),
        ID_TRABAJADOR: String(cab.idTrabajador || ''),
        ID_PROVEEDOR: String(g.idProveedor || g.rutProveedor || ''),
        NOMBRE_PROVEEDOR: String(g.nombreProveedor || ''),
        RUT_PROVEEDOR: String(g.rutProveedor || g.idProveedor || ''),
        TIPO_DOC: String(g.tipoDoc || 'BOLETA').toUpperCase(),
        N_DOC: String(g.nDoc || ''),
        ID_PRODUCTO: String(g.idProducto || ''),
        DESCRIPCION_PRODUCTO: String(g.descripcionProducto || ''),
        ID_PROYECTO: String(g.idProyecto || ''),
        CECO: String(g.ceco || ''),
        MONTO: montoNum,
        INGRESO_BODEGA: reqBodega,
        FOTO_DOC: fotoUrl,
        PAGADO: prevDet.PAGADO || (existingRowInfo ? (existingRowInfo.data.PAGADO || 'NO') : 'NO'),
        FORMA_PAGO: String(g.formaPago || 'EFECTIVO').toUpperCase(),
        MOTIVO: String(g.motivo || ''),
        SUBCATEGORIA: String(g.subcategoria || ''),
        CUENTA_CONTABLE: String(g.cuentaContable || ''),
        CENTRO_COSTO_NOMBRE: String(g.centroCostoNombre || ''),
        SUBCENTRO_COSTO: String(g.subcentroCosto || ''),
        UNIDAD_NEGOCIO: String(g.unidadNegocio || ''),
        SUBUNIDAD_NEGOCIO: String(g.subunidadNegocio || ''),
        ID_ENTRADA_BODEGA: idEntradaBodega,
        ESTADO_BODEGA: estadoBodega,
        ITEMS_BODEGA_JSON: JSON.stringify({
          encargadoId: g.encargadoBodegaId || '',
          bodega: g.bodegaNombre || 'PRINCIPAL',
          respaldoUrl: respaldoBodegaUrl || '',
          items: itemsBodega
        })
      };
    });

    var tipoRend = String(cab.tipoRendicion || 'FONDO POR RENDIR').toUpperCase();
    var valorAsig = tipoRend === 'REEMBOLSO' ? 0 : toNumber_(cab.valorAsig);
    var diferencia = valorAsig - totalRendido;
    var estadoTarget = String(cab.estado || 'BORRADOR').toUpperCase();
    var aprobFlag = (estadoTarget === 'APROBADO') ? 'APROBADO' : 'NO APROBADO';

    var record680 = {
      ID_INFORME_REND: idInformeRend,
      FECHA: fechaCab,
      ID_TRABAJADOR: String(cab.idTrabajador || ''),
      NOMBRE_TRABAJADOR: String(cab.nombreTrabajador || trabInfo.nombre || ''),
      CARGO: String(cab.cargo || trabInfo.cargo || ''),
      ID_INFORME_GASTO: folio,
      OBSERVACIONES: String(cab.observaciones || ''),
      APROB: aprobFlag,
      PDF_GEN: (existingRowInfo && existingRowInfo.data.PDF_GEN) ? existingRowInfo.data.PDF_GEN : '',
      MAIL_GEN: (existingRowInfo && existingRowInfo.data.MAIL_GEN) ? existingRowInfo.data.MAIL_GEN : '',
      PAGADO: (existingRowInfo && existingRowInfo.data.PAGADO) ? existingRowInfo.data.PAGADO : 'NO',
      FIRMA_TRABAJADOR: firmaTrabUrl,
      'FIRMA APROBADOR': (existingRowInfo && existingRowInfo.data['FIRMA APROBADOR']) ? existingRowInfo.data['FIRMA APROBADOR'] : '',
      TOTAL_RENDICION: totalRendido,
      TIPO_RENDICION: tipoRend,
      ID_APROBADOR: String(cab.idAprobador || (existingRowInfo ? existingRowInfo.data.ID_APROBADOR : '') || ''),
      VALOR_ASIG: valorAsig,
      ESTADO: estadoTarget,
      DIFERENCIA: diferencia,
      FECHA_APROBACION: (existingRowInfo && existingRowInfo.data.FECHA_APROBACION) ? existingRowInfo.data.FECHA_APROBACION : '',
      OBS_APROBACION: (existingRowInfo && existingRowInfo.data.OBS_APROBACION) ? existingRowInfo.data.OBS_APROBACION : '',
      URL_INFORME_PDF: (existingRowInfo && existingRowInfo.data.URL_INFORME_PDF) ? existingRowInfo.data.URL_INFORME_PDF : ''
    };

    if (existingRowInfo) {
      updateRowByHeaders_(sh680, existingRowInfo.rowNumber, record680);
    } else {
      appendRowByHeaders_(sh680, record680);
    }

    // Reemplazar filas de 681 pertenecientes a este informe (manteniendo orden de otros informes)
    deleteMatchingRows_(sh681, 'ID_INFORME_REND', idInformeRend);
    processedGastos.forEach(function(gRow) {
      appendRowByHeaders_(sh681, gRow);
    });

    // Notificar por correo a bodega por nuevas solicitudes creadas
    entradasCreadas.forEach(function(ent) {
      if (ent.encargadoEmail) {
        try {
          var appLink = safeGetScriptUrl_();
          var linkBod = appLink ? (appLink + '?vista=bodega') : '';
          MailApp.sendEmail({
            to: ent.encargadoEmail,
            cc: settings.notifCcEmail || undefined,
            subject: '[Neumann Bodega] Nueva solicitud de recepción · ' + ent.folio,
            htmlBody:
              '<div style="font-family:Inter,Arial,sans-serif;color:#14171A;">' +
              '<h2 style="color:#E88700;margin-bottom:4px;">Neumann · Solicitud de Recepción en Bodega</h2>' +
              '<p>Se ha registrado una compra desde Rendiciones que requiere recepción física en bodega:</p>' +
              '<ul>' +
              '<li><b>Folio Rendición:</b> ' + escapeHtml_(ent.folio) + '</li>' +
              '<li><b>ID Entrada Bodega:</b> ' + escapeHtml_(ent.idEntradaBodega) + '</li>' +
              '<li><b>Trabajador:</b> ' + escapeHtml_(record680.NOMBRE_TRABAJADOR) + '</li>' +
              '<li><b>Proveedor / Doc:</b> ' + escapeHtml_(ent.proveedor + ' · N° ' + ent.nDoc) + '</li>' +
              '<li><b>Ítems:</b> ' + ent.itemsCount + ' · <b>Monto:</b> $ ' + formatCLNumber_(ent.monto) + '</li>' +
              '</ul>' +
              (linkBod ? '<p><a href="' + linkBod + '" style="background:#E88700;color:#fff;padding:10px 16px;text-decoration:none;border-radius:4px;font-weight:bold;">Abrir Bandeja de Bodega</a></p>' : '') +
              '</div>'
          });
        } catch (mailErr) {
          Logger.log('Error enviando correo bodega: ' + mailErr);
        }
      }
    });

    return {
      ok: true,
      idInformeRend: idInformeRend,
      folio: folio,
      totalRendicion: totalRendido,
      diferencia: diferencia,
      estado: estadoTarget,
      entradasCreadas: entradasCreadas,
      cabecera: record680,
      gastos: processedGastos
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Envía una rendición guardada a aprobación, genera PDF oficial en Drive y notifica por MailApp.
 */
function enviarAAprobacion(payload) {
  if (!payload || !payload.idInformeRend || !payload.idAprobador) {
    throw new Error('Debe indicar la rendición y el aprobador designado.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ss = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
    var sh680 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
    var sh681 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);
    ensureColumns_(sh680, EXTRA_COLS_680);

    var table680 = readSheetAsObjects_(sh680);
    var targetRow = null;
    for (var i = 0; i < table680.rows.length; i++) {
      if (String(table680.rows[i].data.ID_INFORME_REND) === String(payload.idInformeRend)) {
        targetRow = table680.rows[i];
        break;
      }
    }
    if (!targetRow) {
      throw new Error('No se encontró el informe de rendición especificado.');
    }

    var cab = targetRow.data;
    var folio = String(cab.ID_INFORME_GASTO || payload.idInformeRend);
    var table681 = readSheetAsObjects_(sh681);
    var gastos = table681.rows
      .filter(function(r) { return String(r.data.ID_INFORME_REND) === String(payload.idInformeRend); })
      .map(function(r) { return r.data; });

    var trabData = loadTrabajadores_();
    var aprobador = null;
    trabData.all.forEach(function(w) {
      if (String(w.rut) === String(payload.idAprobador)) {
        aprobador = w;
      }
    });

    // Generar PDF en Drive
    var folioFolder = getOrCreateSubfolder_(CONFIG.DRIVE_FOLDER_ID, folio);
    var pdfHtml = payload.generarPdfHtml || buildDefaultPdfHtml_(cab, gastos, aprobador);
    var pdfBlob = Utilities.newBlob(pdfHtml, 'text/html', folio + '.html').getAs('application/pdf');
    pdfBlob.setName('Informe_Rendicion_' + folio + '.pdf');

    // Reemplazar PDF anterior con el mismo nombre si existe
    var existingFiles = folioFolder.getFilesByName(pdfBlob.getName());
    while (existingFiles.hasNext()) {
      existingFiles.next().setTrashed(true);
    }
    var pdfFile = folioFolder.createFile(pdfBlob);
    var pdfUrl = pdfFile.getUrl();
    var pdfShortId = pdfFile.getId().slice(0, 8);

    var mailSentFlag = cab.MAIL_GEN || '';
    var settings = getSettings_();
    var mailSentOk = false;

    if (aprobador && aprobador.mail) {
      var appLink = safeGetScriptUrl_();
      var linkAprob = appLink ? (appLink + '?vista=aprobaciones&id=' + encodeURIComponent(payload.idInformeRend)) : '';
      var totalNum = toNumber_(cab.TOTAL_RENDICION);
      var asigNum = toNumber_(cab.VALOR_ASIG);
      var diffNum = asigNum - totalNum;

      MailApp.sendEmail({
        to: aprobador.mail,
        cc: settings.notifCcEmail || undefined,
        subject: '[Neumann Rendiciones] Solicitud de Aprobación · ' + folio + ' (' + (cab.NOMBRE_TRABAJADOR || '') + ')',
        htmlBody:
          '<div style="font-family:Inter,Arial,sans-serif;color:#14171A;max-width:640px;">' +
          '<div style="border-bottom:3px solid #E88700;padding-bottom:10px;margin-bottom:16px;">' +
          '<h2 style="margin:0;color:#14171A;">NEUMANN · Solicitud de Aprobación de Rendición</h2>' +
          '<p style="margin:4px 0 0;color:#4B5563;font-size:13px;">Plantas y Equipos Térmicos</p>' +
          '</div>' +
          '<p>Estimado/a <b>' + escapeHtml_(aprobador.nombre) + '</b>,</p>' +
          '<p>Se ha enviado la rendición <b>' + escapeHtml_(folio) + '</b> para su revisión y aprobación:</p>' +
          '<table style="width:100%;border-collapse:collapse;font-size:13px;margin:12px 0;">' +
          '<tr><td style="padding:6px;border:1px solid #E2E5E9;background:#F4F5F7;"><b>Trabajador</b></td><td style="padding:6px;border:1px solid #E2E5E9;">' + escapeHtml_(cab.NOMBRE_TRABAJADOR || '') + ' (' + escapeHtml_(cab.CARGO || '') + ')</td></tr>' +
          '<tr><td style="padding:6px;border:1px solid #E2E5E9;background:#F4F5F7;"><b>Fecha / Tipo</b></td><td style="padding:6px;border:1px solid #E2E5E9;">' + escapeHtml_(formatDateCL_(cab.FECHA)) + ' · ' + escapeHtml_(cab.TIPO_RENDICION || '') + '</td></tr>' +
          '<tr><td style="padding:6px;border:1px solid #E2E5E9;background:#F4F5F7;"><b>Cantidad de gastos</b></td><td style="padding:6px;border:1px solid #E2E5E9;">' + gastos.length + ' documento(s)</td></tr>' +
          '<tr><td style="padding:6px;border:1px solid #E2E5E9;background:#F4F5F7;"><b>Fondo asignado</b></td><td style="padding:6px;border:1px solid #E2E5E9;">$ ' + formatCLNumber_(asigNum) + '</td></tr>' +
          '<tr><td style="padding:6px;border:1px solid #E2E5E9;background:#F4F5F7;"><b>Total rendido</b></td><td style="padding:6px;border:1px solid #E2E5E9;"><b>$ ' + formatCLNumber_(totalNum) + '</b></td></tr>' +
          '<tr><td style="padding:6px;border:1px solid #E2E5E9;background:#F4F5F7;"><b>Diferencia</b></td><td style="padding:6px;border:1px solid #E2E5E9;">$ ' + formatCLNumber_(diffNum) + '</td></tr>' +
          '</table>' +
          '<p>Se adjunta el Informe de Rendición en formato PDF.</p>' +
          (linkAprob ? '<p style="margin-top:16px;"><a href="' + linkAprob + '" style="background:#E88700;color:#ffffff;padding:10px 18px;border-radius:4px;text-decoration:none;font-weight:bold;display:inline-block;">Revisar y Aprobar en Web App</a></p>' : '') +
          '</div>',
        attachments: [pdfBlob]
      });
      mailSentFlag = 'SI (' + Utilities.formatDate(new Date(), CONFIG.TZ, 'dd/MM/yyyy HH:mm') + ')';
      mailSentOk = true;
    }

    updateRowByHeaders_(sh680, targetRow.rowNumber, {
      ID_APROBADOR: String(payload.idAprobador),
      ESTADO: 'PENDIENTE DE APROBACIÓN',
      APROB: 'NO APROBADO',
      PDF_GEN: pdfShortId,
      MAIL_GEN: mailSentFlag,
      URL_INFORME_PDF: pdfUrl
    });

    return {
      ok: true,
      idInformeRend: payload.idInformeRend,
      folio: folio,
      estado: 'PENDIENTE DE APROBACIÓN',
      pdfUrl: pdfUrl,
      mailSent: mailSentOk,
      aprobadorEmail: aprobador ? (aprobador.mail || '') : ''
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Procesa la aprobación o rechazo desde el módulo Aprobaciones, guarda firma PNG del aprobador y notifica.
 */
function procesarAprobacion(payload) {
  if (!payload || !payload.idInformeRend || !payload.decision) {
    throw new Error('Datos incompletos para procesar aprobación.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ss = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
    var sh680 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
    var sh681 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);
    ensureColumns_(sh680, EXTRA_COLS_680);

    var table680 = readSheetAsObjects_(sh680);
    var targetRow = null;
    for (var i = 0; i < table680.rows.length; i++) {
      if (String(table680.rows[i].data.ID_INFORME_REND) === String(payload.idInformeRend)) {
        targetRow = table680.rows[i];
        break;
      }
    }
    if (!targetRow) {
      throw new Error('No se encontró la rendición.');
    }

    var cab = targetRow.data;
    var folio = String(cab.ID_INFORME_GASTO || payload.idInformeRend);
    var decision = String(payload.decision).toUpperCase() === 'APROBADO' ? 'APROBADO' : 'RECHAZADO';
    var aprobSheetVal = decision === 'APROBADO' ? 'APROBADO' : 'NO APROBADO';
    var pagadoVal = payload.pagado ? String(payload.pagado).toUpperCase() : (cab.PAGADO || 'NO');

    var firmaAprobUrl = cab['FIRMA APROBADOR'] || '';
    if (payload.firmaAprobadorBase64 && payload.firmaAprobadorBase64.indexOf('data:image') === 0) {
      var folioFolder = getOrCreateSubfolder_(CONFIG.DRIVE_FOLDER_ID, folio);
      firmaAprobUrl = uploadBase64ToDrive_(
        folioFolder,
        payload.firmaAprobadorBase64,
        folio + '_FIRMA_APROBADOR_' + payload.idInformeRend + '.png'
      );
    }

    var fechaAprob = Utilities.formatDate(new Date(), CONFIG.TZ, 'dd/MM/yyyy HH:mm');
    var obsAprob = String(payload.obsAprobacion || '');

    updateRowByHeaders_(sh680, targetRow.rowNumber, {
      ESTADO: decision,
      APROB: aprobSheetVal,
      PAGADO: pagadoVal,
      'FIRMA APROBADOR': firmaAprobUrl,
      FECHA_APROBACION: fechaAprob,
      OBS_APROBACION: obsAprob
    });

    // Sincronizar PAGADO en 681
    if (payload.pagado) {
      syncPagadoDetalle_(sh681, payload.idInformeRend, pagadoVal);
    }

    // Notificar al trabajador por correo
    var trabData = loadTrabajadores_();
    var trabajador = null;
    trabData.all.forEach(function(w) {
      if (String(w.rut) === String(cab.ID_TRABAJADOR)) {
        trabajador = w;
      }
    });

    var mailSent = false;
    if (trabajador && trabajador.mail) {
      try {
        var colorBadge = decision === 'APROBADO' ? '#2E7D5B' : '#DC2626';
        MailApp.sendEmail({
          to: trabajador.mail,
          subject: '[Neumann Rendiciones] Rendición ' + folio + ' · ' + decision,
          htmlBody:
            '<div style="font-family:Inter,Arial,sans-serif;color:#14171A;max-width:600px;">' +
            '<h2 style="margin:0 0 8px;">Neumann · Resultado de Rendición</h2>' +
            '<p>Hola <b>' + escapeHtml_(trabajador.nombre) + '</b>,</p>' +
            '<p>Tu informe de rendición <b>' + escapeHtml_(folio) + '</b> fue marcado como: ' +
            '<span style="background:' + colorBadge + ';color:#fff;padding:3px 8px;border-radius:3px;font-weight:bold;">' + decision + '</span></p>' +
            '<p><b>Total rendido:</b> $ ' + formatCLNumber_(toNumber_(cab.TOTAL_RENDICION)) + '</p>' +
            (obsAprob ? '<p><b>Observaciones del aprobador:</b> ' + escapeHtml_(obsAprob) + '</p>' : '') +
            '<p style="color:#4B5563;font-size:12px;">Fecha resolución: ' + fechaAprob + '</p>' +
            '</div>'
        });
        mailSent = true;
      } catch (errMail) {
        Logger.log('Error enviando notificación al trabajador: ' + errMail);
      }
    }

    return {
      ok: true,
      idInformeRend: payload.idInformeRend,
      decision: decision,
      aprob: aprobSheetVal,
      pagado: pagadoVal,
      fechaAprobacion: fechaAprob,
      firmaAprobadorUrl: firmaAprobUrl,
      mailSent: mailSent
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Actualiza el estado PAGADO en 680_INFORME_RENDICION y sus líneas en 681_DETALLE_RENDICION.
 */
function marcarPagado(idInformeRend, pagado) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var val = String(pagado).toUpperCase() === 'SI' ? 'SI' : 'NO';
    var ss = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
    var sh680 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
    var sh681 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);

    var table680 = readSheetAsObjects_(sh680);
    for (var i = 0; i < table680.rows.length; i++) {
      if (String(table680.rows[i].data.ID_INFORME_REND) === String(idInformeRend)) {
        updateRowByHeaders_(sh680, table680.rows[i].rowNumber, { PAGADO: val });
        break;
      }
    }
    syncPagadoDetalle_(sh681, idInformeRend, val);
    return { ok: true, idInformeRend: idInformeRend, pagado: val };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Actualiza ESTADO_RECEPCION y DETALLE_CONFLICTO en 250_ENTRADA_BODEGA y sincroniza 681_DETALLE_RENDICION.
 */
function actualizarRecepcionBodega(payload) {
  if (!payload || !payload.idEntradaBodega) {
    throw new Error('Debe indicar el ID de entrada de bodega.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var estado = String(payload.estadoRecepcion || 'PENDIENTE').toUpperCase();
    var conflicto = String(payload.detalleConflicto || '');

    var ssBod = SpreadsheetApp.openById(CONFIG.SHEETS.BODEGA.id);
    var sh250 = ssBod.getSheetByName(CONFIG.SHEETS.BODEGA.padre);
    var table250 = readSheetAsObjects_(sh250);
    var updated = false;
    for (var i = 0; i < table250.rows.length; i++) {
      if (String(table250.rows[i].data.ID_ENTRADA_BODEGA) === String(payload.idEntradaBodega)) {
        updateRowByHeaders_(sh250, table250.rows[i].rowNumber, {
          ESTADO_RECEPCION: estado,
          DETALLE_CONFLICTO: conflicto
        });
        updated = true;
        break;
      }
    }
    if (!updated) {
      throw new Error('No se encontró la entrada de bodega ' + payload.idEntradaBodega);
    }

    // Sincronizar ESTADO_BODEGA en 681_DETALLE_RENDICION si existe la columna
    var ssRend = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
    var sh681 = ssRend.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);
    var table681 = readSheetAsObjects_(sh681);
    if (table681.headerMap.ID_ENTRADA_BODEGA !== undefined && table681.headerMap.ESTADO_BODEGA !== undefined) {
      table681.rows.forEach(function(r) {
        if (String(r.data.ID_ENTRADA_BODEGA) === String(payload.idEntradaBodega)) {
          updateRowByHeaders_(sh681, r.rowNumber, { ESTADO_BODEGA: estado });
        }
      });
    }

    return {
      ok: true,
      idEntradaBodega: payload.idEntradaBodega,
      estadoRecepcion: estado,
      detalleConflicto: conflicto
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Guarda preferencias opcionales en PropertiesService.
 */
function guardarConfiguracion(cfg) {
  var props = PropertiesService.getScriptProperties();
  props.setProperties({
    FALLBACK_BODEGA_EMAIL: String((cfg && cfg.fallbackBodegaEmail) || '').trim(),
    NOTIF_CC_EMAIL: String((cfg && cfg.notifCcEmail) || '').trim()
  });
  return { ok: true, settings: getSettings_() };
}

/* ==========================================================================
   CARGA DE MAESTROS Y CACHÉ COMPACTA
   ========================================================================== */

function getSettings_() {
  var props = PropertiesService.getScriptProperties().getProperties();
  return {
    fallbackBodegaEmail: props.FALLBACK_BODEGA_EMAIL || '',
    notifCcEmail: props.NOTIF_CC_EMAIL || ''
  };
}

function loadTrabajadores_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.TRABAJADORES.id);
  var sh = ss.getSheetByName(CONFIG.SHEETS.TRABAJADORES.hoja);
  var rows = readSheetAsObjects_(sh).rows;

  var all = [];
  var trabajadores = [];
  var aprobadores = [];
  var bodegueros = [];

  rows.forEach(function(r) {
    var d = r.data;
    var rut = String(d.RUT_TRABAJADOR || '').trim();
    if (!rut) return;
    var estado = String(d.ORDEN_APP || '').trim().toUpperCase();
    var procesos = String(d.PROCESOS || '').trim();
    var aprobCol = String(d.APROBADOR || '').trim();
    var aprobUpper = aprobCol.toUpperCase();

    var obj = {
      rut: rut,
      nombre: String(d.NOMBRE_TRABAJADOR || '').trim(),
      cargo: String(d.CARGO_TRABAJADOR || '').trim(),
      estado: estado,
      procesos: procesos,
      mail: String(d.MAIL || '').trim(),
      nombreCorto: String(d.NOMBRE_CORTO || '').trim(),
      iniciales: String(d.INICIALES || '').trim(),
      depto: String(d.DEPTO || '').trim(),
      aprobador: aprobCol
    };
    all.push(obj);

    if (estado === 'ACTIVO') {
      trabajadores.push(obj);
      if (aprobCol !== '' && aprobUpper !== 'NO' && aprobUpper !== 'FALSE' && aprobUpper !== '0') {
        aprobadores.push(obj);
      }
      if (procesos.toUpperCase().indexOf('BODEGA') !== -1) {
        bodegueros.push(obj);
      }
    }
  });

  trabajadores.sort(function(a, b) { return a.nombre.localeCompare(b.nombre); });
  aprobadores.sort(function(a, b) { return a.nombre.localeCompare(b.nombre); });
  bodegueros.sort(function(a, b) { return a.nombre.localeCompare(b.nombre); });

  return {
    all: all,
    trabajadores: trabajadores,
    aprobadores: aprobadores,
    bodegueros: bodegueros
  };
}

function loadProyectosYComponentes_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.PROCESO.id);
  var shProy = ss.getSheetByName(CONFIG.SHEETS.PROCESO.proyectos);
  var shComp = ss.getSheetByName(CONFIG.SHEETS.PROCESO.componentes);

  var proyectos = [];
  readSheetAsObjects_(shProy).rows.forEach(function(r) {
    var d = r.data;
    var id = String(d.ID_PROYECTOS || '').trim();
    if (!id) return;
    if (isTruthy_(d.ACTIVO)) {
      proyectos.push({
        id: id,
        descripcion: String(d.DESCRIPCION_PROYECTOS || '').trim()
      });
    }
  });

  var componentes = [];
  readSheetAsObjects_(shComp).rows.forEach(function(r) {
    var d = r.data;
    var id = String(d.ID_COMPONENTE || '').trim();
    if (!id) return;
    componentes.push({
      id: id,
      componente: String(d.COMPONENTE || '').trim(),
      categoria: String(d.CATEGORIA_COMPONENTE || '').trim(),
      ceco: String(d.CECO || '').trim(),
      unidad: String(d.UNIDAD || '').trim(),
      subunidad: String(d.SUBUNIDAD || '').trim()
    });
  });

  return { proyectos: proyectos, componentes: componentes };
}

function loadSubcategorias_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.PRODUCTOS.id);
  var sh = ss.getSheetByName(CONFIG.SHEETS.PRODUCTOS.subcategorias);
  var rows = readSheetAsObjects_(sh).rows;

  var list = [];
  var byId = {};
  var byCode = {};

  rows.forEach(function(r) {
    var d = r.data;
    var id = String(d.ID_SUBCATEGORIA || '').trim();
    if (!id) return;
    var codCat = String(d.CODIGO_CATEGORIA || '').trim();
    var codSub = String(d.CODIGO_SUBCATEGORIA || '').trim();
    var obj = {
      id: id,
      codigoCategoria: codCat,
      codigoSubcategoria: codSub,
      subcategoria: String(d.SUBCATEGORIA || '').trim(),
      cuentaCosto: String(d.CUENTA_COSTO || '').trim(),
      cuentaExistencia: String(d.CUENTA_EXISTENCIA || '').trim()
    };
    list.push(obj);
    byId[id] = obj;
    if (codCat && codSub) {
      byCode[codCat + '-' + codSub] = obj;
    }
  });

  return { list: list, byId: byId, byCode: byCode };
}

function loadProductosCompact_(subById, subByCode, forceRefresh) {
  if (!forceRefresh) {
    var cached = getChunkedCache_(CACHE_KEYS.PROD_META, CACHE_KEYS.PROD_PREFIX);
    if (cached) return cached;
  }

  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.PRODUCTOS.id);
  var sh = ss.getSheetByName(CONFIG.SHEETS.PRODUCTOS.hoja);
  var values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];

  var headers = values[0].map(function(h) { return String(h).trim(); });
  var idxCod = headers.indexOf('CODIGO_PRODUCTO');
  var idxGlosa = headers.indexOf('GLOSA_PRODUCTO');
  var idxUm = headers.indexOf('UNIDAD_MEDIDA');
  var idxSubId = headers.indexOf('SUBCATEGORIA_PRODUCTO');
  var idxCodCat = headers.indexOf('CODIGO_CATEGORIA');
  var idxCodSub = headers.indexOf('CODIGO_SUBCATEGORIA');
  var idxCtaComp = headers.indexOf('CUENTA COMPRA');
  var idxCtaInv = headers.indexOf('CUENTA INVENTARIO');
  var idxIdHex = headers.indexOf('ID_PRODUCTO');

  // Formato compacto: [codigoProducto, glosa, subcategoria, cuentaCosto, cuentaExistencia, unidadMedida, idHex]
  var compact = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var cod = idxCod >= 0 ? String(row[idxCod] || '').trim() : '';
    if (!cod) continue;
    var glosa = idxGlosa >= 0 ? String(row[idxGlosa] || '').trim() : '';
    var um = idxUm >= 0 ? String(row[idxUm] || '').trim() : 'UN';
    var subId = idxSubId >= 0 ? String(row[idxSubId] || '').trim() : '';
    var codCat = idxCodCat >= 0 ? String(row[idxCodCat] || '').trim() : '';
    var codSub = idxCodSub >= 0 ? String(row[idxCodSub] || '').trim() : '';
    var subInfo = subById[subId] || subByCode[codCat + '-' + codSub] || {};

    var ctaCosto = subInfo.cuentaCosto || (idxCtaComp >= 0 ? String(row[idxCtaComp] || '').trim() : '');
    var ctaExist = subInfo.cuentaExistencia || (idxCtaInv >= 0 ? String(row[idxCtaInv] || '').trim() : '');
    var subName = subInfo.subcategoria || subId || '';
    var idHex = idxIdHex >= 0 ? String(row[idxIdHex] || '').trim() : '';

    compact.push([cod, glosa, subName, ctaCosto, ctaExist, um, idHex]);
  }

  setChunkedCache_(CACHE_KEYS.PROD_META, CACHE_KEYS.PROD_PREFIX, compact, CONFIG.CACHE_TTL_SEC);
  return compact;
}

function loadProveedoresCompact_(forceRefresh) {
  if (!forceRefresh) {
    var cached = getChunkedCache_(CACHE_KEYS.PROV_META, CACHE_KEYS.PROV_PREFIX);
    if (cached) return cached;
  }

  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.PROVEEDORES.id);
  var sh = ss.getSheetByName(CONFIG.SHEETS.PROVEEDORES.hoja);
  var values = sh.getDataRange().getDisplayValues();
  if (values.length < 2) return [];

  var headers = values[0].map(function(h) { return String(h).trim(); });
  var idxRut = headers.indexOf('RUT_PROVEEDOR');
  var idxNom = headers.indexOf('NOMBRE_PROVEEDOR');
  var idxFant = headers.indexOf('NombreFantasia');
  var idxEst = headers.indexOf('Estado');

  // Formato compacto: [rut, nombre, fantasia]
  var compact = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var rut = idxRut >= 0 ? String(row[idxRut] || '').trim() : '';
    var nom = idxNom >= 0 ? String(row[idxNom] || '').trim() : '';
    if (!rut && !nom) continue;
    var est = idxEst >= 0 ? String(row[idxEst] || '').trim().toUpperCase() : 'ACTIVO';
    if (est && est !== 'ACTIVO') continue;
    var fant = idxFant >= 0 ? String(row[idxFant] || '').trim() : '';
    compact.push([rut, nom, fant]);
  }

  setChunkedCache_(CACHE_KEYS.PROV_META, CACHE_KEYS.PROV_PREFIX, compact, CONFIG.CACHE_TTL_SEC);
  return compact;
}

function loadRendiciones_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
  var sh680 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
  var sh681 = ss.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);

  var rows680 = readSheetAsObjects_(sh680).rows;
  var rows681 = readSheetAsObjects_(sh681).rows;

  var detallesPorInforme = {};
  rows681.forEach(function(r) {
    var d = r.data;
    var idInf = String(d.ID_INFORME_REND || '').trim();
    if (!idInf) return;
    if (!detallesPorInforme[idInf]) detallesPorInforme[idInf] = [];

    var itemsBodParsed = {};
    if (d.ITEMS_BODEGA_JSON) {
      try {
        itemsBodParsed = JSON.parse(d.ITEMS_BODEGA_JSON);
      } catch (e) {
        itemsBodParsed = {};
      }
    }

    detallesPorInforme[idInf].push({
      idRendicion: String(d.ID_RENDICION || ''),
      idInformeRend: idInf,
      fechaGasto: formatDateCL_(d.FECHA_GASTO),
      idTrabajador: String(d.ID_TRABAJADOR || ''),
      idProveedor: String(d.ID_PROVEEDOR || ''),
      nombreProveedor: String(d.NOMBRE_PROVEEDOR || ''),
      rutProveedor: String(d.RUT_PROVEEDOR || ''),
      tipoDoc: String(d.TIPO_DOC || ''),
      nDoc: String(d.N_DOC || ''),
      idProducto: String(d.ID_PRODUCTO || ''),
      descripcionProducto: String(d.DESCRIPCION_PRODUCTO || ''),
      idProyecto: String(d.ID_PROYECTO || ''),
      ceco: String(d.CECO || ''),
      monto: toNumber_(d.MONTO),
      ingresoBodega: String(d.INGRESO_BODEGA || 'NO').toUpperCase(),
      fotoDoc: String(d.FOTO_DOC || ''),
      pagado: String(d.PAGADO || 'NO').toUpperCase(),
      formaPago: String(d.FORMA_PAGO || ''),
      motivo: String(d.MOTIVO || ''),
      subcategoria: String(d.SUBCATEGORIA || ''),
      cuentaContable: String(d.CUENTA_CONTABLE || ''),
      centroCostoNombre: String(d.CENTRO_COSTO_NOMBRE || ''),
      subcentroCosto: String(d.SUBCENTRO_COSTO || ''),
      unidadNegocio: String(d.UNIDAD_NEGOCIO || ''),
      subunidadNegocio: String(d.SUBUNIDAD_NEGOCIO || ''),
      idEntradaBodega: String(d.ID_ENTRADA_BODEGA || ''),
      estadoBodega: String(d.ESTADO_BODEGA || ''),
      encargadoBodegaId: itemsBodParsed.encargadoId || '',
      bodegaNombre: itemsBodParsed.bodega || 'PRINCIPAL',
      respaldoBodegaUrl: itemsBodParsed.respaldoUrl || '',
      itemsBodega: Array.isArray(itemsBodParsed.items) ? itemsBodParsed.items : []
    });
  });

  var rendiciones = rows680.map(function(r) {
    var d = r.data;
    var idInf = String(d.ID_INFORME_REND || '').trim();
    var gastos = detallesPorInforme[idInf] || [];
    var totalCalc = gastos.reduce(function(acc, g) { return acc + toNumber_(g.monto); }, 0);
    var totalRend = d.TOTAL_RENDICION !== '' && d.TOTAL_RENDICION !== undefined ? toNumber_(d.TOTAL_RENDICION) : totalCalc;
    var valorAsig = toNumber_(d.VALOR_ASIG);
    var aprobCol = String(d.APROB || 'NO APROBADO').trim().toUpperCase();
    var estadoCol = String(d.ESTADO || '').trim().toUpperCase();

    if (!estadoCol) {
      if (aprobCol === 'APROBADO') {
        estadoCol = 'APROBADO';
      } else if (d.ID_APROBADOR) {
        estadoCol = 'PENDIENTE DE APROBACIÓN';
      } else {
        estadoCol = 'BORRADOR';
      }
    }

    return {
      idInformeRend: idInf,
      fecha: formatDateCL_(d.FECHA),
      idTrabajador: String(d.ID_TRABAJADOR || ''),
      nombreTrabajador: String(d.NOMBRE_TRABAJADOR || ''),
      cargo: String(d.CARGO || ''),
      idInformeGasto: String(d.ID_INFORME_GASTO || ''),
      observaciones: String(d.OBSERVACIONES || ''),
      aprob: aprobCol,
      estado: estadoCol,
      pdfGen: String(d.PDF_GEN || ''),
      mailGen: String(d.MAIL_GEN || ''),
      pagado: String(d.PAGADO || 'NO').toUpperCase(),
      firmaTrabajador: String(d.FIRMA_TRABAJADOR || ''),
      firmaAprobador: String(d['FIRMA APROBADOR'] || ''),
      totalRendicion: totalRend,
      tipoRendicion: String(d.TIPO_RENDICION || 'FONDO POR RENDIR').toUpperCase(),
      idAprobador: String(d.ID_APROBADOR || ''),
      valorAsig: valorAsig,
      diferencia: valorAsig - totalRend,
      fechaAprobacion: String(d.FECHA_APROBACION || ''),
      obsAprobacion: String(d.OBS_APROBACION || ''),
      urlInformePdf: String(d.URL_INFORME_PDF || ''),
      gastos: gastos
    };
  });

  rendiciones.reverse();
  return { rendiciones: rendiciones };
}

function loadEntradasBodega_() {
  var ss = SpreadsheetApp.openById(CONFIG.SHEETS.BODEGA.id);
  var sh250 = ss.getSheetByName(CONFIG.SHEETS.BODEGA.padre);
  var sh251 = ss.getSheetByName(CONFIG.SHEETS.BODEGA.detalle);

  var rows250 = readSheetAsObjects_(sh250).rows;
  var rows251 = readSheetAsObjects_(sh251).rows;

  var detByEntrada = {};
  rows251.forEach(function(r) {
    var d = r.data;
    var idEnt = String(d.ID_ENTRADA_BODEGA || '').trim();
    if (!idEnt) return;
    if (!detByEntrada[idEnt]) detByEntrada[idEnt] = [];
    detByEntrada[idEnt].push({
      idDetEntBod: String(d.ID_DET_ENT_BOD || ''),
      idEntradaBodega: idEnt,
      idProducto: String(d.ID_PRODUCTO || ''),
      descripcionProducto: String(d.DESCRPCION_PRODUCTO || d.DESCRIPCION_PRODUCTO || ''),
      cantidad: toNumber_(d.CANTIDAD),
      costoUnit: toNumber_(d.COSTO_UNIT),
      costoTotal: toNumber_(d.COSTO_TOTAL),
      idOcDet: String(d.ID_OC_DET || '')
    });
  });

  var entradas = rows250.map(function(r) {
    var d = r.data;
    var idEnt = String(d.ID_ENTRADA_BODEGA || '').trim();
    return {
      idEntradaBodega: idEnt,
      fechaEntrada: formatDateCL_(d.FECHA_ENTRADA),
      moneda: String(d.MONEDA || ''),
      tipoDocumento: String(d.TIPO_DOCUMENTO || ''),
      numeroDoc: String(d.NUMERO_DOC || ''),
      rutProveedor: String(d.RUT_PROVEEDOR || ''),
      razonSocial: String(d.RAZON_SOCIAL || ''),
      bodega: String(d.BODEGA || ''),
      observaciones: String(d.OBSERVACIONES || ''),
      valorTotal: toNumber_(d.VALOR_TOTAL),
      idOc: String(d.ID_OC || ''),
      nroDocProveedor: String(d.NRO_DOC_PROVEEDOR || ''),
      estadoRecepcion: String(d.ESTADO_RECEPCION || 'PENDIENTE').toUpperCase(),
      detalleConflicto: String(d.DETALLE_CONFLICTO || ''),
      items: detByEntrada[idEnt] || []
    };
  });

  entradas.reverse();
  return { entradas: entradas };
}

function inspectConfigStatus_(aprobadoresCount) {
  var ssRend = SpreadsheetApp.openById(CONFIG.SHEETS.RENDICIONES.id);
  var sh680 = ssRend.getSheetByName(CONFIG.SHEETS.RENDICIONES.padre);
  var sh681 = ssRend.getSheetByName(CONFIG.SHEETS.RENDICIONES.detalle);

  var h680 = sh680 ? getHeaders_(sh680) : [];
  var h681 = sh681 ? getHeaders_(sh681) : [];

  var missing680 = EXTRA_COLS_680.filter(function(c) { return h680.indexOf(c) === -1; });
  var missing681 = EXTRA_COLS_681.filter(function(c) { return h681.indexOf(c) === -1; });

  var driveOk = false;
  var driveName = '';
  try {
    var folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    driveName = folder.getName();
    driveOk = true;
  } catch (e) {
    driveOk = false;
  }

  return {
    missing680: missing680,
    missing681: missing681,
    columnasCompletas: missing680.length === 0 && missing681.length === 0,
    aprobadoresCount: aprobadoresCount,
    driveOk: driveOk,
    driveName: driveName,
    driveFolderId: CONFIG.DRIVE_FOLDER_ID
  };
}

/* ==========================================================================
   HELPERS DE HOJAS, DRIVE, CACHÉ Y FORMATO
   ========================================================================== */

function getHeaders_(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) return [];
  return sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
    return String(h).trim();
  });
}

function ensureColumns_(sheet, extraCols) {
  var headers = getHeaders_(sheet);
  var added = [];
  extraCols.forEach(function(colName) {
    if (headers.indexOf(colName) === -1) {
      var nextCol = headers.length + 1;
      sheet.getRange(1, nextCol).setValue(colName);
      headers.push(colName);
      added.push(colName);
    }
  });
  return { totalColumns: headers.length, added: added };
}

function readSheetAsObjects_(sheet) {
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) {
    return { headers: [], headerMap: {}, rows: [] };
  }
  var values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  var headers = values[0].map(function(h) { return String(h).trim(); });
  var headerMap = {};
  headers.forEach(function(h, idx) {
    if (h) headerMap[h] = idx;
  });

  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var rowVals = values[r];
    var hasAny = false;
    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      var key = headers[c];
      if (!key) continue;
      var val = rowVals[c];
      if (val !== '') hasAny = true;
      obj[key] = val;
    }
    if (hasAny) {
      rows.push({ rowNumber: r + 1, data: obj });
    }
  }
  return { headers: headers, headerMap: headerMap, rows: rows };
}

function appendRowByHeaders_(sheet, dataObj) {
  var headers = getHeaders_(sheet);
  var rowArr = headers.map(function(h) {
    return Object.prototype.hasOwnProperty.call(dataObj, h) ? dataObj[h] : '';
  });
  sheet.appendRow(rowArr);
}

function updateRowByHeaders_(sheet, rowNumber, dataObj) {
  var headers = getHeaders_(sheet);
  var currentRow = sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0];
  headers.forEach(function(h, idx) {
    if (Object.prototype.hasOwnProperty.call(dataObj, h)) {
      currentRow[idx] = dataObj[h];
    }
  });
  sheet.getRange(rowNumber, 1, 1, headers.length).setValues([currentRow]);
}

function deleteMatchingRows_(sheet, colName, targetVal) {
  var table = readSheetAsObjects_(sheet);
  var matches = [];
  table.rows.forEach(function(r) {
    if (String(r.data[colName]) === String(targetVal)) {
      matches.push(r.rowNumber);
    }
  });
  for (var i = matches.length - 1; i >= 0; i--) {
    sheet.deleteRow(matches[i]);
  }
}

function syncPagadoDetalle_(sh681, idInformeRend, pagadoVal) {
  var table681 = readSheetAsObjects_(sh681);
  table681.rows.forEach(function(r) {
    if (String(r.data.ID_INFORME_REND) === String(idInformeRend)) {
      updateRowByHeaders_(sh681, r.rowNumber, { PAGADO: pagadoVal });
    }
  });
}

function getOrCreateSubfolder_(parentId, folderName) {
  var parent = DriveApp.getFolderById(parentId);
  var it = parent.getFoldersByName(folderName);
  if (it.hasNext()) return it.next();
  return parent.createFolder(folderName);
}

function uploadBase64ToDrive_(folder, dataUrl, fileName) {
  var parts = dataUrl.split(',');
  var meta = parts[0] || '';
  var base64 = parts[1] || '';
  var mimeMatch = meta.match(/data:([^;]+);base64/);
  var mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';

  var ext = '.jpg';
  if (mime.indexOf('png') !== -1) ext = '.png';
  else if (mime.indexOf('pdf') !== -1) ext = '.pdf';
  if (fileName.indexOf('.') === -1) fileName += ext;

  var bytes = Utilities.base64Decode(base64);
  var blob = Utilities.newBlob(bytes, mime, fileName);
  var file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // Si la política del dominio restringe compartir externo, mantener acceso interno.
  }
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
}

function setChunkedCache_(metaKey, prefix, dataObj, ttlSec) {
  try {
    var cache = CacheService.getScriptCache();
    var jsonStr = JSON.stringify(dataObj);
    var chunkSize = 75000;
    var count = Math.ceil(jsonStr.length / chunkSize);
    if (count > 20) return;
    var entries = {};
    for (var i = 0; i < count; i++) {
      entries[prefix + i] = jsonStr.slice(i * chunkSize, (i + 1) * chunkSize);
    }
    entries[metaKey] = JSON.stringify({ count: count });
    cache.putAll(entries, ttlSec);
  } catch (e) {
    Logger.log('Cache put warning: ' + e);
  }
}

function getChunkedCache_(metaKey, prefix) {
  try {
    var cache = CacheService.getScriptCache();
    var metaStr = cache.get(metaKey);
    if (!metaStr) return null;
    var meta = JSON.parse(metaStr);
    if (!meta || !meta.count) return null;
    var keys = [];
    for (var i = 0; i < meta.count; i++) {
      keys.push(prefix + i);
    }
    var got = cache.getAll(keys);
    var joined = '';
    for (var j = 0; j < keys.length; j++) {
      if (!got[keys[j]]) return null;
      joined += got[keys[j]];
    }
    return JSON.parse(joined);
  } catch (e) {
    return null;
  }
}

function clearCatalogCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var keys = [CACHE_KEYS.PROD_META, CACHE_KEYS.PROV_META];
    for (var i = 0; i < 20; i++) {
      keys.push(CACHE_KEYS.PROD_PREFIX + i);
      keys.push(CACHE_KEYS.PROV_PREFIX + i);
    }
    cache.removeAll(keys);
  } catch (e) {
    Logger.log('Cache clear warning: ' + e);
  }
}

function generateShortId_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 8);
}

function generateUniqueFolio_(existingRows, fechaInput, iniciales) {
  var dateObj = parseDateFlexible_(fechaInput) || new Date();
  var yymmdd = Utilities.formatDate(dateObj, CONFIG.TZ, 'yyMMdd');
  var base = 'SR-' + yymmdd + '-' + iniciales;
  var existingSet = {};
  existingRows.forEach(function(r) {
    if (r.data.ID_INFORME_GASTO) {
      existingSet[String(r.data.ID_INFORME_GASTO).trim()] = true;
    }
  });
  if (!existingSet[base]) return base;
  var seq = 2;
  while (existingSet[base + '-' + seq]) {
    seq++;
  }
  return base + '-' + seq;
}

function extractInitials_(fullName) {
  var parts = String(fullName || '').trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return 'NM';
  return parts.slice(0, 3).map(function(p) { return p.charAt(0).toUpperCase(); }).join('');
}

function parseDateFlexible_(val) {
  if (!val) return null;
  if (val instanceof Date) return isNaN(val.getTime()) ? null : val;
  var s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    var p = s.slice(0, 10).split('-');
    return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  }
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(s)) {
    var q = s.split('/');
    return new Date(Number(q[2]), Number(q[1]) - 1, Number(q[0]));
  }
  return null;
}

function formatDateCL_(val) {
  if (!val) return '';
  if (typeof val === 'string' && /^\d{2}\/\d{2}\/\d{4}$/.test(val.trim())) {
    return val.trim();
  }
  var d = parseDateFlexible_(val);
  if (!d) return String(val);
  return Utilities.formatDate(d, CONFIG.TZ, 'dd/MM/yyyy');
}

function toNumber_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === '') return 0;
  var s = String(val).replace(/[^0-9,-]/g, '').replace(',', '.');
  var n = Number(s);
  return isNaN(n) ? 0 : n;
}

function isTruthy_(val) {
  if (val === true) return true;
  var s = String(val || '').trim().toUpperCase();
  return s === 'TRUE' || s === 'SI' || s === 'YES' || s === '1';
}

function formatCLNumber_(n) {
  return Math.round(n || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function safeGetScriptUrl_() {
  try {
    return ScriptApp.getService().getUrl() || '';
  } catch (e) {
    return '';
  }
}

function buildDefaultPdfHtml_(cab, gastos, aprobador) {
  var rowsHtml = gastos.map(function(g, idx) {
    return '<tr>' +
      '<td>' + (idx + 1) + '</td>' +
      '<td>' + escapeHtml_(formatDateCL_(g.FECHA_GASTO)) + '</td>' +
      '<td>' + escapeHtml_((g.TIPO_DOC || '') + ' ' + (g.N_DOC || '')) + '</td>' +
      '<td>' + escapeHtml_(g.NOMBRE_PROVEEDOR || '') + '</td>' +
      '<td>' + escapeHtml_((g.ID_PRODUCTO || '') + ' - ' + (g.DESCRIPCION_PRODUCTO || '')) + '</td>' +
      '<td>' + escapeHtml_(g.ID_PROYECTO || '') + ' / ' + escapeHtml_(g.CECO || '') + '</td>' +
      '<td style="text-align:right;">$ ' + formatCLNumber_(toNumber_(g.MONTO)) + '</td>' +
      '</tr>';
  }).join('');

  var total = toNumber_(cab.TOTAL_RENDICION);
  var asig = toNumber_(cab.VALOR_ASIG);
  var diff = asig - total;

  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;color:#14171A;font-size:11px;margin:24px;}' +
    '.hdr{border-bottom:3px solid #E88700;padding-bottom:10px;margin-bottom:14px;display:flex;justify-content:space-between;}' +
    'table{width:100%;border-collapse:collapse;margin-top:10px;}' +
    'th,td{border:1px solid #E2E5E9;padding:6px;text-align:left;}' +
    'th{background:#F4F5F7;font-size:10px;text-transform:uppercase;}' +
    '</style></head><body>' +
    '<div class="hdr"><div><h2 style="margin:0;">NEUMANN — PLANTAS Y EQUIPOS TÉRMICOS</h2><div>Informe de Rendición de Cuenta · ' + escapeHtml_(cab.ID_INFORME_GASTO || '') + '</div></div></div>' +
    '<p><b>Trabajador:</b> ' + escapeHtml_(cab.NOMBRE_TRABAJADOR || '') + ' (' + escapeHtml_(cab.CARGO || '') + ') | <b>Fecha:</b> ' + escapeHtml_(formatDateCL_(cab.FECHA)) + ' | <b>Tipo:</b> ' + escapeHtml_(cab.TIPO_RENDICION || '') + '</p>' +
    '<p><b>Aprobador Designado:</b> ' + escapeHtml_(aprobador ? aprobador.nombre : (cab.ID_APROBADOR || '')) + '</p>' +
    '<table><thead><tr><th>#</th><th>Fecha</th><th>Documento</th><th>Proveedor</th><th>Producto / Categoría</th><th>Proyecto / CECO</th><th style="text-align:right;">Monto</th></tr></thead><tbody>' + rowsHtml + '</tbody></table>' +
    '<p style="margin-top:12px;"><b>Fondo Asignado:</b> $ ' + formatCLNumber_(asig) + ' &nbsp;|&nbsp; <b>Total Rendido:</b> $ ' + formatCLNumber_(total) + ' &nbsp;|&nbsp; <b>Diferencia:</b> $ ' + formatCLNumber_(diff) + '</p>' +
    '</body></html>';
}
