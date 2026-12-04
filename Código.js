/* ============================================================================
 * GUÍA Y DOCUMENTACIÓN DE FUNCIONES DEL SCRIPT — JARVIS | TESERACT
 * ============================================================================
 *
 * 1. abrirDashboardPDR / doGet / onOpen
 *    - Puntos de entrada del portal web JARVIS | TeseRACT y menú de Sheets.
 *
 * 2. actualizarDesdeCarpetaEntrada y migrarInfoPqrsdSeparado
 *    - Sincronización desde CARPETA_ENTRADA y separación en Info PQRSD_Abiertas
 *      e Info PQRSD_Cerradas conservando las ediciones previas de los aliados.
 *
 * 3. obtenerMetricasCompletas y obtenerResumenGestionAbiertas
 *    - KPIs consolidados y cálculo en tiempo real de EJECUCIÓN.
 *
 * 4. guardarFilaIndividual y procesarCargaMasivaAbiertas
 *    - Guardado individual y masivo con validación de las 23 novedades oficiales,
 *      obligatoriedad de equipos en SIN EQUIPOS, exención P3 y frase 'Novedad superada'.
 *
 * 5. auditarYNotificarActualizacionTeseRact
 *    - Audita casos de Prioridad 1 y Prioridad 2 ejecutables/elegibles cuya
 *      NUEVA FECHA MÁXIMA ATENCIÓN o FECHA VISITA ya venció frente a la fecha
 *      de hoy y no han sido actualizados; envía reporte por correo a
 *      ejecucion4@teseract.com.co y devuelve el listado para el modal de aviso.
 *
 * 6. obtenerDatosDailyPorToken / guardarRegistroDaily / procesarCargaMasivaDaily
 *    - Gestión diaria e histórica de visitas en campo (hoja 'Daily'), cruce con
 *      'Bolsa', 'Base Abiertos'/'Info PQRSD_Abiertas' y 'Base Cerrados',
 *      cálculo de Orden_Asignación (1 a 6), asignación automática de OT A ASIGNAR,
 *      registro opcional de OT ALIADO, validación de cierre de días previos,
 *      control de equipos (entrante/saliente) y sincronización en tiempo real
 *      hacia 'Info PQRSD_Abiertas' (que alimenta '7. RoadMap').
 *
 * 7. notificarDailyTeseRact
 *    - Valida que no queden visitas de días anteriores (FECHA < HOY) sin cierre
 *      definitivo ni observaciones, y envía el resumen ejecutivo diario del
 *      aliado al correo ejecucion4@teseract.com.co.
 * ============================================================================ */

var CORREO_NOTIFICACION_TESERACT = "analista.op@teseract.com.co";

var LISTA_NOVEDADES_OFICIAL = [
  "ADECUACIONES LOCATIVAS",
  "CONSUMO DE ENERGÍA",
  "EQUIPO EN DESPLAZAMIENTO",
  "ESCALADO A PROYECTOS",
  "ESCALADO MDA",
  "ESCALAR A SKYNET",
  "FALLA ENERGÍA",
  "IMPOSIBILIDAD DE ACCESO - CONDICIONES CLIMATICAS",
  "MATRICULA CERO",
  "ORDEN PÚBLICO",
  "RECESO ESCOLAR",
  "REINSTALACIÓN C.D",
  "RENUNCIA CD",
  "REUBICACIÓN C.D",
  "SIN ATENCIÓN",
  "SIN EQUIPOS",
  "SIN PC EN SEDE",
  "SIN PERMISO DE ACCESO",
  "SOLICITUD RETIRO CD",
  "SOLICITUD SOLUCIÓN SOLAR",
  "SOLICITUD TRASLADO",
  "SOLUCIÓN TEMPORAL",
  "TRASLADO"
];

var MAPA_DPTO_ALIADO = {
  "ARAUCA": "GROWTIC",
  "CASANARE": "GROWTIC",
  "QUINDIO": "GROWTIC",
  "RISARALDA": "GROWTIC",
  "BOLIVAR": "T&T",
  "BOYACA": "OSIRIS",
  "CHOCO": "LOGISERD",
  "MAGDALENA": "FEHUTECH"
};

function normalizarTexto(texto) {
  return String(texto || "")
    .trim()
    .toUpperCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ");
}

function esVistaGlobalRol(rol) {
  var r = normalizarTexto(rol);
  return (r === "ADMIN" || r === "CLIENTE");
}

function formatearFechaISO(val, zonaHoraria) {
  if (!val) return "";
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    if (isNaN(val.getTime())) return "";
    return Utilities.formatDate(val, zonaHoraria || "GMT-5", "yyyy-MM-dd");
  }
  var str = String(val).trim();
  var m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) {
    return m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2);
  }
  var iso = str.match(/^(\d{4}-\d{2}-\d{2})/);
  if (iso) return iso[1];
  return str;
}

function formatearFechaHoraCol(val) {
  if (!val) return "";
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    if (isNaN(val.getTime())) return "";
    return Utilities.formatDate(val, "GMT-5", "dd/MM/yyyy HH:mm");
  }
  return String(val).trim();
}

function serializarCeldaSegura(val, colName, zonaHoraria) {
  if (val === null || val === undefined) return "";

  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    var ms = val.getTime();
    if (isNaN(ms)) return "";

    var colNorm = normalizarTexto(colName);
    if (colNorm.indexOf("HORA") !== -1) {
      return Utilities.formatDate(val, "GMT-5", "HH:mm:ss");
    }
    if (colNorm.indexOf("EDICION") !== -1) {
      return Utilities.formatDate(val, "GMT-5", "dd/MM/yyyy HH:mm");
    }
    return Utilities.formatDate(val, zonaHoraria || "GMT-5", "yyyy-MM-dd");
  }

  if (typeof val === "number") {
    if (isNaN(val) || !isFinite(val)) return "";
    if (normalizarTexto(colName).indexOf("ID") !== -1) {
      return String(val).replace(/\.0$/, "");
    }
    return val;
  }

  return String(val);
}

function calcularEstadoEjecucion(fechaVisitaISO, obsAliado, fechaMaxAtencionISO) {
  var fVisita = String(fechaVisitaISO || "").trim();
  if (!fVisita) return "SIN FECHA VISITA";

  var obsNorm = normalizarTexto(obsAliado);
  var esSuperada = obsNorm.indexOf("NOVEDAD SUPERADA") !== -1;
  var fMax = String(fechaMaxAtencionISO || "").trim();
  var esVencido = (fMax !== "" && fVisita > fMax);

  if (esSuperada) {
    return esVencido ? "NOVEDAD SUPERADA - VENCIDO" : "NOVEDAD SUPERADA - A TIEMPO";
  } else {
    return esVencido ? "SE VISITA VENCIDO" : "A TIEMPO";
  }
}

function esPrioridad3(prioridadRaw) {
  var m = String(prioridadRaw || "").match(/[1-3]/);
  return m ? (m[0] === "3") : false;
}

function validarReglasNovedad(viabilidad, fechaVisitaISO, fechaMaxISO, novedad, obsAliado, solicitudEquipos, prioridadRaw) {
  var viabNorm = normalizarTexto(viabilidad);
  var novTrim = String(novedad || "").trim();
  var novNorm = normalizarTexto(novTrim);
  var obsTrim = String(obsAliado || "").trim();
  var eqTrim = String(solicitudEquipos || "").trim();
  var esP3 = esPrioridad3(prioridadRaw);
  var hoyISO = Utilities.formatDate(new Date(), "GMT-5", "yyyy-MM-dd");

  // EJECUTABLE exige fecha de visita vigente en todas las prioridades.
  if (viabNorm === "EJECUTABLE") {
    if (!fechaVisitaISO) {
      return "Cuando la Viabilidad de Mtto es 'EJECUTABLE', la FECHA VISITA es obligatoria.";
    }
    if (fechaVisitaISO < hoyISO) {
      return "La FECHA VISITA (" + fechaVisitaISO + ") no puede ser inferior a la fecha actual (" + hoyISO + ").";
    }
  }

  if (novTrim !== "") {
    var existeEnLista = LISTA_NOVEDADES_OFICIAL.some(function(item) {
      return normalizarTexto(item) === novNorm;
    });
    if (!existeEnLista) {
      return "La novedad '" + novTrim + "' no pertenece a la lista oficial desplegable.";
    }
  }

  if (novNorm === "SIN EQUIPOS" && eqTrim.length < 2) {
    return "Cuando la NOVEDAD es 'SIN EQUIPOS', debe indicar en SOLICITUD EQUIPOS los equipos que requiere.";
  }

  if (esP3) {
    return null;
  }

  var enAgendaEjecutable = viabNorm === "EJECUTABLE" && Boolean(fechaVisitaISO && fechaMaxISO && fechaVisitaISO <= fechaMaxISO);
  var fueraDeAgenda = Boolean(fechaVisitaISO && (!fechaMaxISO || fechaVisitaISO > fechaMaxISO));
  var exigeGestion = viabNorm === "NO EJECUTABLE" || fueraDeAgenda;
  if (exigeGestion) {
    if (novTrim === "") {
      return viabNorm === "NO EJECUTABLE"
        ? "Cuando la Viabilidad de Mtto es 'NO EJECUTABLE', es obligatorio seleccionar una NOVEDAD."
        : "La Fecha Visita (" + fechaVisitaISO + ") supera o no tiene una Nueva Fecha Máxima Atención válida. Debe diligenciar una NOVEDAD.";
    }
    if (obsTrim.length < 3) {
      return "Cuando el registro no es ejecutable o está fuera de agenda, es obligatorio diligenciar la OBSERVACIÓN ALIADO (mínimo 3 caracteres).";
    }
  }

  if (!enAgendaEjecutable && obsTrim.length < 3) {
    return "La 'Observación Aliado' es obligatoria (mínimo 3 caracteres), excepto para visitas EJECUTABLES dentro de agenda.";
  }

  return null;
}

// ----------------------------------------------------------------------------
// 1. PUNTOS DE ENTRADA WEB APP Y MENÚ DE GOOGLE SHEETS
// ----------------------------------------------------------------------------

function doGet() {
  var template = HtmlService.createTemplateFromFile('DashboardPDR');
  template.modoInternoSheet = false;
  return template.evaluate()
      .setTitle('JARVIS | TeseRACT - Portal PQRSD')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function abrirDashboardPDR() {
  var template = HtmlService.createTemplateFromFile('DashboardPDR');
  template.modoInternoSheet = true;
  var html = template.evaluate()
      .setWidth(1060)
      .setHeight(700)
      .setTitle('JARVIS | TeseRACT - Executive Dashboard');
  SpreadsheetApp.getUi().showModalDialog(html, ' ');
}

function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('🚀 JARVIS Automatización')
      .addItem('Abrir Dashboard JARVIS', 'abrirDashboardPDR')
      .addItem('1. Separar Info PQRSD (Abiertas / Cerradas)', 'migrarInfoPqrsdSeparado')
      .addItem('2. Ejecutar Sincronización Entrada', 'actualizarDesdeCarpetaEntrada')
      .addSeparator()
      .addItem('Inicializar Tablas de Usuarios/Sesiones', 'inicializarSistemaAccesos')
      .addToUi();
}

// ----------------------------------------------------------------------------
// 2. SEPARACIÓN DE INFO PQRSD EN ABIERTAS Y CERRADAS + CRUCE PQRSD ASOCIADOS
// ----------------------------------------------------------------------------

function obtenerMapaPqrsdAsociados(hojaBase) {
  var mapa = {};
  if (!hojaBase) return mapa;
  var datos = hojaBase.getDataRange().getValues();
  if (datos.length <= 1) return mapa;

  var headers = datos[0].map(normalizarTexto);
  var idxId = headers.indexOf("ID BENEFICIARIO");
  if (idxId === -1) idxId = headers.indexOf("ID_BENEFICIARIO");
  var idxSub = headers.indexOf("SUBCATEGORIA");
  var idxPqrs = headers.indexOf("PQRS");

  if (idxId === -1) return mapa;

  for (var i = 1; i < datos.length; i++) {
    var id = String(datos[i][idxId] || "").trim().replace(/\.0$/, "");
    if (!id || id === "undefined") continue;

    var sub = idxSub !== -1 ? String(datos[i][idxSub] || "").trim() : "";
    var pqrs = idxPqrs !== -1 ? String(datos[i][idxPqrs] || "").trim() : "";
    var etiqueta = sub ? (pqrs ? sub + " (" + pqrs + ")" : sub) : pqrs;

    if (!mapa[id]) mapa[id] = [];
    if (etiqueta && mapa[id].indexOf(etiqueta) === -1) {
      mapa[id].push(etiqueta);
    }
  }

  var resultado = {};
  for (var k in mapa) {
    resultado[k] = mapa[k].join(", ");
  }
  return resultado;
}

function migrarInfoPqrsdSeparado() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaOrigen = ss.getSheetByName("Info PQRSD");
  if (!hojaOrigen) {
    try { SpreadsheetApp.getUi().alert("No se encontró la hoja 'Info PQRSD'."); } catch (e) {}
    return;
  }

  var datos = hojaOrigen.getDataRange().getValues();
  var mapaAsocAbiertas = obtenerMapaPqrsdAsociados(ss.getSheetByName("Base Abiertos"));
  var mapaAsocCerradas = obtenerMapaPqrsdAsociados(ss.getSheetByName("Base Cerrados"));

  var prevAbiertas = leerEdicionesPrevias(ss.getSheetByName("Info PQRSD_Abiertas"));

  var rowHeaders = datos.length > 1 ? datos[1].map(normalizarTexto) : datos[0].map(normalizarTexto);
  var iniciosId = [];
  for (var c = 0; c < rowHeaders.length; c++) {
    if (rowHeaders[c] === "ID BENEFICIARIO") iniciosId.push(c);
  }

  var colStartAb = iniciosId.length > 0 ? iniciosId[0] : 0;
  var colStartCe = iniciosId.length > 1 ? iniciosId[1] : 17;

  var headersAb = [
    "ID BENEFICIARIO", "DEPARTAMENTO", "MUNICIPIO", "PRIORIDAD",
    "NUEVA FECHA MÁXIMA ATENCIÓN", "SEGUIMIENTO", "ESTADO PQRS CON PDR",
    "ACCIÓN", "CANT. PQRSD", "FIN PDR", "NOVEDAD PDR", "CANT. PDRS 2026", "ESTADO",
    "PQRSD ASOCIADOS", "VIABILIDAD DE MTTO", "FECHA VISITA", "TÉCNICO",
    "NOVEDAD", "OBSERVACIÓN ALIADO", "SOLICITUD EQUIPOS", "EJECUCIÓN", "FECHA EDICIÓN"
  ];

  var headersCe = [
    "ID BENEFICIARIO", "DEPARTAMENTO", "MUNICIPIO", "PRIORIDAD",
    "FECHA CIERRE PQRSD", "SEGUIMIENTO", "ESTADO PQRS CON PDR",
    "ACCIÓN", "CANT. PQRSD", "FIN PDR", "NOVEDAD PDR", "CANT. PDRS 2025", "ESTADO",
    "PQRSD ASOCIADOS"
  ];

  var matrizAb = [headersAb];
  var matrizCe = [headersCe];

  for (var r = 2; r < datos.length; r++) {
    var fila = datos[r];

    var idAb = String(fila[colStartAb] || "").trim().replace(/\.0$/, "");
    if (idAb && normalizarTexto(idAb) !== "ID BENEFICIARIO" && idAb !== "undefined") {
      var prevA = prevAbiertas[idAb] || {};
      var fMaxISO = formatearFechaISO(fila[colStartAb + 4]);
      var fVisISO = prevA.fechaVisita || "";
      var obsAl = prevA.obsAliado || "";
      var ejec = calcularEstadoEjecucion(fVisISO, obsAl, fMaxISO);

      matrizAb.push([
        idAb,
        normalizarTexto(fila[colStartAb + 1]),
        String(fila[colStartAb + 2] || "").trim(),
        fila[colStartAb + 3],
        fila[colStartAb + 4],
        fila[colStartAb + 5],
        fila[colStartAb + 6],
        fila[colStartAb + 7],
        fila[colStartAb + 8],
        fila[colStartAb + 9],
        fila[colStartAb + 10],
        fila[colStartAb + 11],
        fila[colStartAb + 12],
        mapaAsocAbiertas[idAb] || "",
        prevA.viabilidad || "",
        prevA.fechaVisitaDate || "",
        prevA.tecnico || "",
        prevA.novedad || "",
        obsAl,
        prevA.solicitudEquipos || "",
        ejec,
        prevA.fechaEdicion || ""
      ]);
    }

    if (fila.length > colStartCe) {
      var idCe = String(fila[colStartCe] || "").trim().replace(/\.0$/, "");
      if (idCe && normalizarTexto(idCe) !== "ID BENEFICIARIO" && idCe !== "undefined") {
        matrizCe.push([
          idCe,
          normalizarTexto(fila[colStartCe + 1]),
          String(fila[colStartCe + 2] || "").trim(),
          fila[colStartCe + 3],
          fila[colStartCe + 4],
          fila[colStartCe + 5],
          fila[colStartCe + 6],
          fila[colStartCe + 7],
          fila[colStartCe + 8],
          fila[colStartCe + 9],
          fila[colStartCe + 10],
          fila[colStartCe + 11],
          fila[colStartCe + 12],
          mapaAsocCerradas[idCe] || ""
        ]);
      }
    }
  }

  escribirMatrizEnHoja(ss, "Info PQRSD_Abiertas", matrizAb, true);
  escribirMatrizEnHoja(ss, "Info PQRSD_Cerradas", matrizCe, false);

  try {
    SpreadsheetApp.getUi().alert(
      "✅ Separación completada con éxito:\n\n" +
      "• Info PQRSD_Abiertas: " + (matrizAb.length - 1) + " registros.\n" +
      "• Info PQRSD_Cerradas: " + (matrizCe.length - 1) + " registros."
    );
  } catch (e) {}
}

function leerEdicionesPrevias(hoja) {
  var res = {};
  if (!hoja) return res;
  var datos = hoja.getDataRange().getValues();
  if (datos.length <= 1) return res;
  var h = datos[0].map(normalizarTexto);
  var idxId = h.indexOf("ID BENEFICIARIO");
  if (idxId === -1) return res;

  var idxViab = h.indexOf("VIABILIDAD DE MTTO");
  var idxFVis = h.indexOf("FECHA VISITA");
  var idxTec = h.indexOf("TECNICO");
  var idxNov = h.indexOf("NOVEDAD");
  var idxObs = h.indexOf("OBSERVACION ALIADO");
  var idxEq = h.indexOf("SOLICITUD EQUIPOS");
  var idxFEd = h.indexOf("FECHA EDICION");

  for (var i = 1; i < datos.length; i++) {
    var id = String(datos[i][idxId] || "").trim().replace(/\.0$/, "");
    if (!id) continue;
    res[id] = {
      viabilidad: idxViab !== -1 ? datos[i][idxViab] : "",
      fechaVisita: idxFVis !== -1 ? formatearFechaISO(datos[i][idxFVis]) : "",
      fechaVisitaDate: idxFVis !== -1 ? datos[i][idxFVis] : "",
      tecnico: idxTec !== -1 ? datos[i][idxTec] : "",
      novedad: idxNov !== -1 ? datos[i][idxNov] : "",
      obsAliado: idxObs !== -1 ? datos[i][idxObs] : "",
      solicitudEquipos: idxEq !== -1 ? datos[i][idxEq] : "",
      fechaEdicion: idxFEd !== -1 ? formatearFechaHoraCol(datos[i][idxFEd]) : ""
    };
  }
  return res;
}

function escribirMatrizEnHoja(ss, nombreHoja, matriz, aplicarValidacionesAbiertas) {
  var hoja = ss.getSheetByName(nombreHoja);
  if (!hoja) hoja = ss.insertSheet(nombreHoja);
  hoja.clear();

  var rango = hoja.getRange(1, 1, matriz.length, matriz[0].length);
  rango.setValues(matriz);

  var rangoHeader = hoja.getRange(1, 1, 1, matriz[0].length);
  rangoHeader.setBackground("#1e3a8a").setFontColor("#ffffff").setFontWeight("bold");
  hoja.setFrozenRows(1);

  if (aplicarValidacionesAbiertas && matriz.length > 1) {
    var reglaViab = SpreadsheetApp.newDataValidation()
      .requireValueInList(["EJECUTABLE", "NO EJECUTABLE"], true)
      .setAllowInvalid(false)
      .build();
    hoja.getRange(2, 15, matriz.length - 1, 1).setDataValidation(reglaViab);

    var reglaNov = SpreadsheetApp.newDataValidation()
      .requireValueInList(LISTA_NOVEDADES_OFICIAL, true)
      .setAllowInvalid(false)
      .build();
    hoja.getRange(2, 18, matriz.length - 1, 1).setDataValidation(reglaNov);
  }
}

// ----------------------------------------------------------------------------
// 3. SINCRONIZACIÓN DESDE CARPETA_ENTRADA
// ----------------------------------------------------------------------------

function actualizarDesdeCarpetaEntrada() {
  var maestro = SpreadsheetApp.getActiveSpreadsheet();
  function mostrarAlerta(msg) {
    Logger.log(msg);
    try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
    return msg;
  }

  var carpetasEntrada = DriveApp.getFoldersByName("CARPETA_ENTRADA");
  if (!carpetasEntrada.hasNext()) return mostrarAlerta("❌ No se encontró 'CARPETA_ENTRADA'.");
  var archivos = carpetasEntrada.next().getFiles();
  if (!archivos.hasNext()) return mostrarAlerta("⚠️ No hay archivos en 'CARPETA_ENTRADA'.");

  var archivoCliente = archivos.next();
  var idProcesar = archivoCliente.getId();
  var mime = archivoCliente.getMimeType();
  var esExcel = (mime.indexOf("spreadsheetml") !== -1 || mime.indexOf("ms-excel") !== -1);
  var idTemp = null;

  if (esExcel) {
    // Compatibilidad con ambos nombres del servicio avanzado de Drive:
    // v3 expone create/name; la configuración existente puede exponer v2 insert/title.
    var nombreTemporal = archivoCliente.getName() + "_TEMP";
    var blobTemporal = archivoCliente.getBlob();
    var conv;
    if (Drive.Files && typeof Drive.Files.create === "function") {
      conv = Drive.Files.create({ name: nombreTemporal, mimeType: MimeType.GOOGLE_SHEETS }, blobTemporal, { fields: "id" });
    } else if (Drive.Files && typeof Drive.Files.insert === "function") {
      conv = Drive.Files.insert({ title: nombreTemporal, mimeType: MimeType.GOOGLE_SHEETS }, blobTemporal);
    } else {
      throw new Error("El servicio avanzado de Drive no tiene disponible Files.create ni Files.insert para convertir el Excel.");
    }
    idProcesar = conv.id;
    idTemp = conv.id;
  }

  var ssCliente = SpreadsheetApp.openById(idProcesar);
  var hojasCopiar = ["Base Abiertos", "Base Cerrados", "Bolsa", "Info PQRSD", "Soportes"];
  var actualizadas = [];

  hojasCopiar.forEach(function(nombre) {
    var hCli = ssCliente.getSheetByName(nombre);
    var hMae = maestro.getSheetByName(nombre);
    if (hCli && hMae) {
      var vals = hCli.getDataRange().getValues();
      if (vals.length > 0) {
        hMae.clear();
        hMae.getRange(1, 1, vals.length, vals[0].length).setValues(vals);
        actualizadas.push(nombre + " (" + vals.length + " filas)");
      }
    }
  });

  if (idTemp) DriveApp.getFileById(idTemp).setTrashed(true);

  migrarInfoPqrsdSeparado();

  var hist = DriveApp.getFoldersByName("HISTORICO");
  if (hist.hasNext()) archivoCliente.moveTo(hist.next());

  var resumen = "✅ Sincronización completada y hojas Info PQRSD_Abiertas / Cerradas actualizadas:\n• " + actualizadas.join("\n• ");
  mostrarAlerta(resumen);
  return resumen;
}

// ----------------------------------------------------------------------------
// 4. KPIS CONSOLIDADOS Y RESUMEN DE GESTIÓN DE INFO PQRSD_ABIERTAS
// ----------------------------------------------------------------------------

function obtenerResumenGestionAbiertas(ss, sesion) {
  var hojaAb = ss.getSheetByName("Info PQRSD_Abiertas");
  var filasResumen = [];
  if (!hojaAb) return filasResumen;

  var raw = hojaAb.getDataRange().getValues();
  if (raw.length <= 1) return filasResumen;

  var h = raw[0].map(normalizarTexto);
  var idxId = h.indexOf("ID BENEFICIARIO");
  var idxDpto = h.indexOf("DEPARTAMENTO");
  var idxCant = h.indexOf("CANT. PQRSD");
  var idxFMax = h.indexOf("NUEVA FECHA MAXIMA ATENCION");
  var idxFVis = h.indexOf("FECHA VISITA");
  var idxObs = h.indexOf("OBSERVACION ALIADO");
  var idxViab = h.indexOf("VIABILIDAD DE MTTO");

  for (var i = 1; i < raw.length; i++) {
    var r = raw[i];
    var id = String(r[idxId] || "").trim();
    if (!id || normalizarTexto(id) === "ID BENEFICIARIO") continue;

    var dpto = idxDpto !== -1 ? normalizarTexto(r[idxDpto]) : "";
    var aliadoFila = MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR";
    if (!esVistaGlobalRol(sesion.rol) && aliadoFila !== sesion.aliado) continue;

    var fVisISO = idxFVis !== -1 ? formatearFechaISO(r[idxFVis]) : "";
    var fMaxISO = idxFMax !== -1 ? formatearFechaISO(r[idxFMax]) : "";
    var obsAl = idxObs !== -1 ? String(r[idxObs] || "") : "";
    var viab = idxViab !== -1 ? String(r[idxViab] || "").trim() : "";
    var cant = idxCant !== -1 ? (Number(r[idxCant]) || 1) : 1;

    var ejec = calcularEstadoEjecucion(fVisISO, obsAl, fMaxISO);

    filasResumen.push({
      aliado: aliadoFila,
      dpto: dpto,
      cantPqrsd: cant,
      ejecucion: ejec,
      pendiente: viab === "" ? 1 : 0
    });
  }
  return filasResumen;
}

function obtenerMetricasCompletas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaAb = ss.getSheetByName("Info PQRSD_Abiertas") || ss.getSheetByName("Info PQRSD");

  var mapaAliadosNorm = {
    "ARAUCA": "GROWTIC_ARAUCA", "CASANARE": "GROWTIC_CASANARE",
    "QUINDIO": "GROWTIC_QUINDIO", "RISARALDA": "GROWTIC_RISARALDA",
    "BOLIVAR": "T&T", "BOYACA": "OSIRIS", "CHOCO": "LOGISERD", "MAGDALENA": "FEHUTECH"
  };

  var vacio = function() { return { cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, vigentes: 0 }; };
  var resultado = {
    totalPqrsd: 0, totalCD: 0, totalSoportar: 0, totalJustificar: 0, vencidas: 0, vigentes: 0,
    aliados: {
      "FEHUTECH": { nombre: "FEHUTECH", dptos: "MAGDALENA", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "GROWTIC_ARAUCA": { nombre: "GROWTIC", dptos: "ARAUCA", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "GROWTIC_CASANARE": { nombre: "GROWTIC", dptos: "CASANARE", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "GROWTIC_QUINDIO": { nombre: "GROWTIC", dptos: "QUINDÍO", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "GROWTIC_RISARALDA": { nombre: "GROWTIC", dptos: "RISARALDA", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "LOGISERD": { nombre: "LOGISERD", dptos: "CHOCÓ", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "OSIRIS": { nombre: "OSIRIS", dptos: "BOYACÁ", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } },
      "T&T": { nombre: "T&T", dptos: "BOLÍVAR", cd: 0, pqrsd: 0, soportar: 0, justificar: 0, vencidos: 0, porPrioridad: { "1": vacio(), "2": vacio(), "3": vacio() } }
    }
  };

  if (!hojaAb) return resultado;
  var datos = hojaAb.getDataRange().getValues();
  var filaH = 0;
  for (var r = 0; r < Math.min(4, datos.length); r++) {
    if (datos[r].map(normalizarTexto).indexOf("ID BENEFICIARIO") !== -1) { filaH = r; break; }
  }
  var h = datos[filaH].map(normalizarTexto);
  var idxId = h.indexOf("ID BENEFICIARIO");
  var idxDpto = h.indexOf("DEPARTAMENTO");
  var idxPrio = h.indexOf("PRIORIDAD");
  var idxEst = h.indexOf("ESTADO PQRS CON PDR");
  var idxAcc = h.indexOf("ACCION");
  var idxCant = h.indexOf("CANT. PQRSD");

  for (var i = filaH + 1; i < datos.length; i++) {
    var id = String(datos[i][idxId] || "").trim();
    if (!id || normalizarTexto(id) === "ID BENEFICIARIO") continue;

    var dpto = normalizarTexto(datos[i][idxDpto]);
    var aKey = mapaAliadosNorm[dpto] || "GROWTIC_ARAUCA";
    var ref = resultado.aliados[aKey];
    if (!ref) continue;

    var cant = Number(datos[i][idxCant]) || 1;
    var prioM = String(datos[i][idxPrio] || "").match(/[1-3]/);
    var prio = prioM ? prioM[0] : "1";
    var est = normalizarTexto(datos[i][idxEst]);
    var acc = normalizarTexto(datos[i][idxAcc]);

    resultado.totalCD++;
    resultado.totalPqrsd += cant;
    ref.cd++;
    ref.pqrsd += cant;
    ref.porPrioridad[prio].cd++;
    ref.porPrioridad[prio].pqrsd += cant;

    if (acc.indexOf("SOPORTAR") !== -1) {
      resultado.totalSoportar++; ref.soportar++; ref.porPrioridad[prio].soportar++;
    } else if (acc.indexOf("JUSTIFICAR") !== -1) {
      resultado.totalJustificar++; ref.justificar++; ref.porPrioridad[prio].justificar++;
    }

    if (est.indexOf("VENCIDO") !== -1) {
      resultado.vencidas++; ref.vencidos++; ref.porPrioridad[prio].vencidos++;
    } else {
      resultado.vigentes++; ref.porPrioridad[prio].vigentes++;
    }
  }
  return resultado;
}

// ----------------------------------------------------------------------------
// 5. AUTENTICACIÓN Y SESIONES
// ----------------------------------------------------------------------------

function generarHashSHA256(texto) {
  var rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(texto), Utilities.Charset.UTF_8);
  return rawHash.map(function(b) { var v = (b < 0) ? 256 + b : b; return ("0" + v.toString(16)).slice(-2); }).join("");
}

function inicializarSistemaAccesos() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName("USUARIOS")) {
    var hU = ss.insertSheet("USUARIOS");
    hU.appendRow(["Usuario", "Hash_Password", "Rol", "Aliado", "Estado"]);
    hU.getRange(2, 1, 7, 5).setValues([
      ["admin", generarHashSHA256("Admin2026*"), "ADMIN", "TODOS", "ACTIVO"],
      ["cliente", generarHashSHA256("Cliente2026*"), "CLIENTE", "TODOS", "ACTIVO"],
      ["growtic", generarHashSHA256("Growtic2026*"), "ALIADO", "GROWTIC", "ACTIVO"],
      ["osiris", generarHashSHA256("Osiris2026*"), "ALIADO", "OSIRIS", "ACTIVO"],
      ["tyt", generarHashSHA256("Tyt2026*"), "ALIADO", "T&T", "ACTIVO"],
      ["logiserd", generarHashSHA256("Logiserd2026*"), "ALIADO", "LOGISERD", "ACTIVO"],
      ["fehutech", generarHashSHA256("Fehutech2026*"), "ALIADO", "FEHUTECH", "ACTIVO"]
    ]);
  }
  if (!ss.getSheetByName("SESIONES")) {
    var hS = ss.insertSheet("SESIONES");
    hS.appendRow(["Token", "Usuario", "Rol", "Aliado", "Expiracion"]);
  }
}

function iniciarSesion(usuario, password) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hU = ss.getSheetByName("USUARIOS");
  if (!hU) return { exito: false, mensaje: "Tabla USUARIOS no encontrada." };

  var datos = hU.getDataRange().getValues();
  var hash = generarHashSHA256(password);
  for (var i = 1; i < datos.length; i++) {
    if (String(datos[i][0]).trim().toLowerCase() === String(usuario || "").trim().toLowerCase() && String(datos[i][1]).trim() === hash) {
      if (normalizarTexto(datos[i][4]) !== "ACTIVO") return { exito: false, mensaje: "Usuario inactivo." };
      var token = Utilities.getUuid();
      ss.getSheetByName("SESIONES").appendRow([token, datos[i][0], normalizarTexto(datos[i][2]), normalizarTexto(datos[i][3]), new Date(Date.now() + 24 * 3600 * 1000)]);
      return { exito: true, token: token, usuario: String(datos[i][0]), rol: normalizarTexto(datos[i][2]), aliado: normalizarTexto(datos[i][3]) };
    }
  }
  return { exito: false, mensaje: "Usuario o contraseña incorrectos." };
}

function validarSesionToken(token) {
  if (!token) return { valido: false };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hS = ss.getSheetByName("SESIONES");
  if (!hS) return { valido: false };
  var datos = hS.getDataRange().getValues();
  var ahora = new Date();
  for (var i = datos.length - 1; i >= 1; i--) {
    if (String(datos[i][0]) === String(token) && new Date(datos[i][4]) > ahora) {
      return { valido: true, usuario: String(datos[i][1]), rol: normalizarTexto(datos[i][2]), aliado: normalizarTexto(datos[i][3]) };
    }
  }
  return { valido: false };
}

function cerrarSesion(token) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hS = ss.getSheetByName("SESIONES");
  if (!hS || !token) return true;
  var datos = hS.getDataRange().getValues();
  for (var i = datos.length - 1; i >= 1; i--) {
    if (String(datos[i][0]) === String(token)) { hS.deleteRow(i + 1); break; }
  }
  return true;
}

// ----------------------------------------------------------------------------
// 6. LECTURA DE LAS 6 HOJAS FILTRADAS POR ALIADO + KPI EN TIEMPO REAL
// ----------------------------------------------------------------------------

function obtenerMapaCentrosP1P2Mas30Dias(ss) {
  var mapa = {};
  var hojaBase = ss.getSheetByName("Base Abiertos");
  if (!hojaBase) return mapa;

  var raw = hojaBase.getDataRange().getValues();
  if (raw.length <= 1) return mapa;

  var h = raw[0].map(function(v) { return normalizarTexto(v).replace(/[_]+/g, " "); });
  var idxId = h.indexOf("ID BENEFICIARIO");
  var idxFecha = h.indexOf("FECHA CREACION PQRSD");
  var idxPrioridad = h.indexOf("PRIORIDAD");
  if (idxPrioridad === -1) idxPrioridad = h.indexOf("PRIORIDAD PQRSD");
  if (idxPrioridad === -1) idxPrioridad = h.indexOf("TIPO DE AFECTACION");
  if (idxId === -1 || idxFecha === -1 || idxPrioridad === -1) return mapa;

  var hoyISO = Utilities.formatDate(new Date(), "GMT-5", "yyyy-MM-dd");
  var hoyMs = Date.parse(hoyISO + "T00:00:00Z");

  for (var r = 1; r < raw.length; r++) {
    var id = String(raw[r][idxId] || "").trim().replace(/\.0$/, "");
    if (!id) continue;

    var prioridad = normalizarTexto(raw[r][idxPrioridad]);
    if (!/(^|[^0-9])(?:P?[12])([^0-9]|$)/.test(prioridad)) continue;

    var fechaCreacionISO = formatearFechaISO(raw[r][idxFecha]);
    if (!fechaCreacionISO) continue;
    var fechaMs = Date.parse(fechaCreacionISO + "T00:00:00Z");
    if (!isFinite(fechaMs)) continue;

    var diasAbierta = Math.floor((hoyMs - fechaMs) / 86400000);
    if (diasAbierta > 30) mapa[id] = true;
  }

  return mapa;
}

function obtenerDatosHojaPorToken(token, nombreHoja) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, error: "SESION_EXPIRADA" };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if ((nombreHoja === "Info PQRSD_Abiertas" || nombreHoja === "Info PQRSD_Cerradas") && !ss.getSheetByName(nombreHoja)) {
    migrarInfoPqrsdSeparado();
  }

  var hoja = ss.getSheetByName(nombreHoja);
  if (!hoja) return { exito: false, error: "La pestaña '" + nombreHoja + "' no existe." };

  var resumenAbiertas = obtenerResumenGestionAbiertas(ss, sesion);
  var mapaCentrosP1P2Mas30Dias = nombreHoja === "Info PQRSD_Abiertas"
    ? obtenerMapaCentrosP1P2Mas30Dias(ss)
    : {};

  var raw = hoja.getDataRange().getValues();
  if (raw.length <= 1) {
    return {
      exito: true, hoja: nombreHoja, rol: sesion.rol, aliado: sesion.aliado,
      listaNovedades: LISTA_NOVEDADES_OFICIAL, resumenAbiertas: resumenAbiertas,
      columnas: [], filas: []
    };
  }

  if (nombreHoja === "Soportes") {
    var resSop = leerHojaSoportesUnificada(raw, sesion);
    resSop.resumenAbiertas = resumenAbiertas;
    return resSop;
  }

  var rawHeaders = raw[0];
  var fechaMaximaDisplay = null;
  for (var hFecha = 0; hFecha < rawHeaders.length; hFecha++) {
    if (normalizarTexto(rawHeaders[hFecha]) === "NUEVA FECHA MAXIMA ATENCION") {
      fechaMaximaDisplay = hoja.getRange(1, hFecha + 1, raw.length, 1).getDisplayValues();
      break;
    }
  }
  var indicesValidos = [];
  var headers = [];
  for (var c = 0; c < rawHeaders.length; c++) {
    var hTxt = String(rawHeaders[c] || "").trim();
    if (hTxt !== "" && !/^Columna \d+$/i.test(hTxt)) {
      indicesValidos.push(c);
      headers.push(hTxt);
    }
  }

  var hNorm = headers.map(normalizarTexto);
  var idxDptoEnValidos = hNorm.indexOf("DEPARTAMENTO");
  if (idxDptoEnValidos === -1) idxDptoEnValidos = hNorm.indexOf("DPTO");
  var colDptoReal = idxDptoEnValidos !== -1 ? indicesValidos[idxDptoEnValidos] : -1;

  var filasFiltradas = [];
  for (var i = 1; i < raw.length; i++) {
    var fila = raw[i];
    if (!fila.some(function(c) { return String(c || "").trim() !== ""; })) continue;

    var dpto = colDptoReal !== -1 ? normalizarTexto(fila[colDptoReal]) : "";
    var aliadoFila = MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR";

    if (esVistaGlobalRol(sesion.rol) || aliadoFila === sesion.aliado) {
      var obj = { _filaSheet: i + 1, _aliado: aliadoFila };
      for (var k = 0; k < indicesValidos.length; k++) {
        var realCol = indicesValidos[k];
        var colName = headers[k];
        var esFechaMaximaAtencion = normalizarTexto(colName) === "NUEVA FECHA MAXIMA ATENCION";
        var zonaFecha = esFechaMaximaAtencion ? ss.getSpreadsheetTimeZone() : "GMT-5";
        obj[colName] = esFechaMaximaAtencion && fechaMaximaDisplay
          ? String(fechaMaximaDisplay[i][0] || "").trim()
          : serializarCeldaSegura(fila[realCol], colName, zonaFecha);
      }
      if (nombreHoja === "Info PQRSD_Abiertas") {
        var idCentroPqrsd = String(obj["ID BENEFICIARIO"] || "").trim().replace(/\.0$/, "");
        obj._centroP1P2Mas30Dias = Boolean(mapaCentrosP1P2Mas30Dias[idCentroPqrsd]);
      }
      filasFiltradas.push(obj);
    }
  }

  return {
    exito: true,
    hoja: nombreHoja,
    usuario: sesion.usuario,
    rol: sesion.rol,
    aliado: sesion.aliado,
    listaNovedades: LISTA_NOVEDADES_OFICIAL,
    resumenAbiertas: resumenAbiertas,
    metricasGlobales: esVistaGlobalRol(sesion.rol) ? obtenerMetricasCompletas() : null,
    columnas: headers,
    filas: filasFiltradas
  };
}

function leerHojaSoportesUnificada(raw, sesion) {
  var columnas = ["ID", "DPTO", "DDA", "Seguimiento", "Novedad", "Tipo Energía", "Estado PQRD"];
  var filas = [];
  for (var i = 1; i < raw.length; i++) {
    var r = raw[i];
    if (String(r[0] || "").trim() !== "") {
      var dpto1 = normalizarTexto(r[1]);
      var al1 = MAPA_DPTO_ALIADO[dpto1] || "SIN_ASIGNAR";
      if (esVistaGlobalRol(sesion.rol) || al1 === sesion.aliado) {
        filas.push({
          _filaSheet: i + 1,
          _aliado: al1,
          "ID": serializarCeldaSegura(r[0], "ID"),
          "DPTO": dpto1,
          "DDA": serializarCeldaSegura(r[2], "DDA"),
          "Seguimiento": serializarCeldaSegura(r[3], "Seguimiento"),
          "Novedad": serializarCeldaSegura(r[4], "Novedad"),
          "Tipo Energía": serializarCeldaSegura(r[5], "Tipo Energía"),
          "Estado PQRD": serializarCeldaSegura(r[6], "Estado PQRD")
        });
      }
    }
    if (r.length > 9 && String(r[9] || "").trim() !== "") {
      var dpto2 = normalizarTexto(r[10]);
      var al2 = MAPA_DPTO_ALIADO[dpto2] || "SIN_ASIGNAR";
      if (esVistaGlobalRol(sesion.rol) || al2 === sesion.aliado) {
        filas.push({
          _filaSheet: i + 1,
          _aliado: al2,
          "ID": serializarCeldaSegura(r[9], "ID"),
          "DPTO": dpto2,
          "DDA": serializarCeldaSegura(r[11], "DDA"),
          "Seguimiento": serializarCeldaSegura(r[12], "Seguimiento"),
          "Novedad": serializarCeldaSegura(r[13], "Novedad"),
          "Tipo Energía": serializarCeldaSegura(r[14], "Tipo Energía"),
          "Estado PQRD": serializarCeldaSegura(r[15], "Estado PQRD")
        });
      }
    }
  }
  return { exito: true, hoja: "Soportes", usuario: sesion.usuario, rol: sesion.rol, aliado: sesion.aliado, columnas: columnas, filas: filas };
}

// ----------------------------------------------------------------------------
// 7. GUARDADO INDIVIDUAL Y CARGA MASIVA CON VALIDACIONES ESTRICTAS
// ----------------------------------------------------------------------------

function guardarFilaIndividual(token, nombreHoja, filaSheet, datos) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol === "CLIENTE") {
    return { exito: false, mensaje: "El perfil CLIENTE tiene permisos de solo lectura." };
  }

  if (nombreHoja !== "Info PQRSD_Abiertas") {
    return { exito: false, mensaje: "Esta pestaña es de solo consulta." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName(nombreHoja);
  if (!hoja) return { exito: false, mensaje: "Hoja no encontrada." };

  var headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0].map(normalizarTexto);
  var idxDpto = headers.indexOf("DEPARTAMENTO");
  var dptoFila = normalizarTexto(hoja.getRange(filaSheet, idxDpto + 1).getValue());
  var aliadoFila = MAPA_DPTO_ALIADO[dptoFila] || "SIN_ASIGNAR";

  if (sesion.rol !== "ADMIN" && aliadoFila !== sesion.aliado) {
    return { exito: false, mensaje: "Acceso denegado: registro de otro aliado." };
  }

  var ahoraStr = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");
  var idxFMax = headers.indexOf("NUEVA FECHA MAXIMA ATENCION");
  var fMaxISO = idxFMax !== -1 ? formatearFechaISO(hoja.getRange(filaSheet, idxFMax + 1).getValue()) : "";
  var idxPrio = headers.indexOf("PRIORIDAD");
  var prioFila = idxPrio !== -1 ? hoja.getRange(filaSheet, idxPrio + 1).getValue() : "";
  var esP3 = esPrioridad3(prioFila);

  var obs = String(datos.obsAliado || "").trim();
  var eq = String(datos.solicitudEquipos || "").trim();

  var errRegla = validarReglasNovedad(datos.viabilidad, datos.fechaVisita, fMaxISO, datos.novedad, obs, eq, prioFila);
  if (errRegla) return { exito: false, mensaje: errRegla };

  var ejec = calcularEstadoEjecucion(datos.fechaVisita, obs, fMaxISO);

  escribirCeldaPorHeader(hoja, filaSheet, headers, "VIABILIDAD DE MTTO", datos.viabilidad);
  escribirCeldaPorHeader(hoja, filaSheet, headers, "FECHA VISITA", datos.fechaVisita ? crearFechaLocal(datos.fechaVisita) : "");
  var idxFVisGuardar = headers.indexOf("FECHA VISITA");
  if (idxFVisGuardar !== -1 && datos.fechaVisita) hoja.getRange(filaSheet, idxFVisGuardar + 1).setNumberFormat("dd/MM/yyyy");
  escribirCeldaPorHeader(hoja, filaSheet, headers, "TECNICO", datos.tecnico);
  escribirCeldaPorHeader(hoja, filaSheet, headers, "NOVEDAD", datos.novedad);
  escribirCeldaPorHeader(hoja, filaSheet, headers, "OBSERVACION ALIADO", obs);
  escribirCeldaPorHeader(hoja, filaSheet, headers, "SOLICITUD EQUIPOS", eq);
  escribirCeldaPorHeader(hoja, filaSheet, headers, "EJECUCION", ejec);
  escribirCeldaPorHeader(hoja, filaSheet, headers, "FECHA EDICION", ahoraStr);

  return { exito: true, mensaje: "✅ Registro actualizado. EJECUCIÓN: " + ejec };
}

function procesarCargaMasivaAbiertas(token, filasSubidas) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol === "CLIENTE") {
    return { exito: false, mensaje: "El perfil CLIENTE no tiene permisos para realizar cargas masivas." };
  }

  if (!filasSubidas || filasSubidas.length === 0) {
    return { exito: false, mensaje: "El archivo subido no contiene filas de datos." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Info PQRSD_Abiertas");
  if (!hoja) return { exito: false, mensaje: "No existe la hoja Info PQRSD_Abiertas." };

  var datosSheet = hoja.getDataRange().getValues();
  var headers = datosSheet[0].map(normalizarTexto);
  var idxId = headers.indexOf("ID BENEFICIARIO");
  var idxDpto = headers.indexOf("DEPARTAMENTO");
  var idxFMax = headers.indexOf("NUEVA FECHA MAXIMA ATENCION");
  var idxPrio = headers.indexOf("PRIORIDAD");

  var mapaFilas = {};
  for (var r = 1; r < datosSheet.length; r++) {
    var id = String(datosSheet[r][idxId] || "").trim().replace(/\.0$/, "");
    if (id) {
      mapaFilas[id] = {
        fila: r + 1,
        dpto: normalizarTexto(datosSheet[r][idxDpto]),
        fMax: formatearFechaISO(datosSheet[r][idxFMax]),
        prio: idxPrio !== -1 ? datosSheet[r][idxPrio] : ""
      };
    }
  }

  var actualizadas = 0;
  var errores = [];
  var ahoraStr = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");

  filasSubidas.forEach(function(item, index) {
    var numFilaExcel = index + 2;
    var id = String(item.idBeneficiario || "").trim().replace(/\.0$/, "");
    if (!id) return;

    var info = mapaFilas[id];
    if (!info) {
      errores.push("Fila " + numFilaExcel + " (ID " + id + "): No encontrado en Info PQRSD_Abiertas.");
      return;
    }

    var aliadoFila = MAPA_DPTO_ALIADO[info.dpto] || "SIN_ASIGNAR";
    if (sesion.rol !== "ADMIN" && aliadoFila !== sesion.aliado) {
      errores.push("Fila " + numFilaExcel + " (ID " + id + "): Pertenece a otro aliado (" + aliadoFila + ").");
      return;
    }

    var viab = normalizarTexto(item.viabilidad);
    var fVisISO = formatearFechaISO(item.fechaVisita);
    var tec = String(item.tecnico || "").trim();
    var nov = String(item.novedad || "").trim().toUpperCase();
    var obs = String(item.obsAliado || "").trim();
    var eq = String(item.solicitudEquipos || "").trim();

    if (!viab && !fVisISO && !tec && !nov && !obs && !eq) return;

    var esP3 = esPrioridad3(info.prio);
    var errRegla = validarReglasNovedad(viab, fVisISO, info.fMax, nov, obs, eq, info.prio);
    if (errRegla) {
      errores.push("Fila " + numFilaExcel + " (ID " + id + "): " + errRegla);
      return;
    }

    var ejec = calcularEstadoEjecucion(fVisISO, obs, info.fMax);

    escribirCeldaPorHeader(hoja, info.fila, headers, "VIABILIDAD DE MTTO", viab);
    escribirCeldaPorHeader(hoja, info.fila, headers, "FECHA VISITA", fVisISO ? crearFechaLocal(fVisISO) : "");
    var idxFVisMasivo = headers.indexOf("FECHA VISITA");
    if (idxFVisMasivo !== -1 && fVisISO) hoja.getRange(info.fila, idxFVisMasivo + 1).setNumberFormat("dd/MM/yyyy");
    escribirCeldaPorHeader(hoja, info.fila, headers, "TECNICO", tec);
    escribirCeldaPorHeader(hoja, info.fila, headers, "NOVEDAD", nov);
    escribirCeldaPorHeader(hoja, info.fila, headers, "OBSERVACION ALIADO", obs);
    escribirCeldaPorHeader(hoja, info.fila, headers, "SOLICITUD EQUIPOS", eq);
    escribirCeldaPorHeader(hoja, info.fila, headers, "EJECUCION", ejec);
    escribirCeldaPorHeader(hoja, info.fila, headers, "FECHA EDICION", ahoraStr);

    actualizadas++;
  });

  return {
    exito: true,
    actualizadas: actualizadas,
    errores: errores
  };
}

// ----------------------------------------------------------------------------
// 8. AUDITORÍA Y ENVÍO DE NOTIFICACIÓN POR CORREO A ejecucion4@teseract.com.co
// ----------------------------------------------------------------------------

function auditarYNotificarActualizacionTeseRact(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol === "CLIENTE") {
    return { exito: false, mensaje: "El perfil CLIENTE no tiene permisos para enviar notificaciones." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName("Info PQRSD_Abiertas");
  if (!hoja) return { exito: false, mensaje: "No se encontró la hoja Info PQRSD_Abiertas." };

  var raw = hoja.getDataRange().getValues();
  if (raw.length <= 1) return { exito: false, mensaje: "No hay registros en Info PQRSD_Abiertas." };

  var h = raw[0].map(normalizarTexto);
  var idxId = h.indexOf("ID BENEFICIARIO");
  var idxDpto = h.indexOf("DEPARTAMENTO");
  var idxMpio = h.indexOf("MUNICIPIO");
  var idxPrio = h.indexOf("PRIORIDAD");
  var idxFMax = h.indexOf("NUEVA FECHA MAXIMA ATENCION");
  var idxViab = h.indexOf("VIABILIDAD DE MTTO");
  var idxFVis = h.indexOf("FECHA VISITA");
  var idxObs = h.indexOf("OBSERVACION ALIADO");
  var idxFEd = h.indexOf("FECHA EDICION");

  var hoyISO = Utilities.formatDate(new Date(), "GMT-5", "yyyy-MM-dd");
  var ahoraCol = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");

  var totalEvaluados = 0;
  var totalActualizados = 0;
  var pendientesCriticos = [];

  for (var i = 1; i < raw.length; i++) {
    var r = raw[i];
    var id = String(r[idxId] || "").trim().replace(/\.0$/, "");
    if (!id || normalizarTexto(id) === "ID BENEFICIARIO") continue;

    var dpto = idxDpto !== -1 ? normalizarTexto(r[idxDpto]) : "";
    var aliadoFila = MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR";
    if (sesion.rol !== "ADMIN" && aliadoFila !== sesion.aliado) continue;

    totalEvaluados++;

    var mpio = idxMpio !== -1 ? String(r[idxMpio] || "").trim() : "";
    var prioM = String(idxPrio !== -1 ? r[idxPrio] : "").match(/[1-3]/);
    var prio = prioM ? prioM[0] : "1";

    var viab = normalizarTexto(idxViab !== -1 ? r[idxViab] : "");
    var fMaxISO = idxFMax !== -1 ? formatearFechaISO(r[idxFMax]) : "";
    var fVisISO = idxFVis !== -1 ? formatearFechaISO(r[idxFVis]) : "";
    var obs = idxObs !== -1 ? String(r[idxObs] || "").trim() : "";
    var fEd = idxFEd !== -1 ? String(r[idxFEd] || "").trim() : "";

    var esP1oP2 = prio === "1" || prio === "2";
    var enAgendaEjecutable = esP1oP2 && viab === "EJECUTABLE" && fVisISO !== "" && fVisISO >= hoyISO && fMaxISO !== "" && fVisISO <= fMaxISO;
    var estaActualizado = enAgendaEjecutable || (fVisISO !== "" && obs.length >= 3) || (fEd !== "" && obs.length >= 3);
    if (estaActualizado) totalActualizados++;

    var esPrio1o2 = (prio === "1" || prio === "2");
    var esElegible = (viab !== "NO EJECUTABLE");
    var fMaxVencida = (fMaxISO !== "" && fMaxISO < hoyISO);
    var fVisVencida = (fVisISO !== "" && fVisISO < hoyISO && normalizarTexto(obs).indexOf("NOVEDAD SUPERADA") === -1);
    var faltaActualizar = (!estaActualizado || fVisVencida);

    if (esPrio1o2 && esElegible && (fMaxVencida || fVisVencida) && faltaActualizar) {
      var motivo = [];
      if (fMaxVencida) motivo.push("Fecha Máx. Atención vencida (" + fMaxISO + ")");
      if (fVisVencida) motivo.push("Fecha Visita vencida (" + fVisISO + ")");
      if (!estaActualizado) motivo.push("Sin gestión/actualización");

      pendientesCriticos.push({
        id: id,
        aliado: aliadoFila,
        dpto: dpto,
        mpio: mpio,
        prioridad: "P" + prio,
        viabilidad: viab || "PENDIENTE",
        fechaMax: fMaxISO || "N/A",
        fechaVisita: fVisISO || "SIN FECHA",
        motivo: motivo.join(" | ")
      });
    }
  }

  var enviadoCorreo = false;
  var errorCorreo = "";
  try {
    var asunto = "[JARVIS - TeseRACT] Reporte Actualización PQRSD — Aliado: " + sesion.aliado +
      (pendientesCriticos.length > 0 ? " (⚠️ " + pendientesCriticos.length + " Pendientes P1/P2 Vencidos)" : " (✅ Al día)");

    var cuerpoHtml =
      "<div style='font-family:Segoe UI,Arial,sans-serif; color:#0f172a;'>" +
      "<h2 style='color:#1e3a8a; margin-bottom:4px;'>JARVIS | TeseRACT — Notificación de Actualización PQRSD</h2>" +
      "<p style='font-size:13px; color:#475569;'>Reporte generado el <b>" + ahoraCol + "</b> por el usuario <b>" + sesion.usuario + "</b> (" + sesion.aliado + ").</p>" +
      "<ul>" +
      "<li><b>Total registros evaluados:</b> " + totalEvaluados + "</li>" +
      "<li><b>Registros actualizados:</b> " + totalActualizados + "</li>" +
      "<li><b>Alertas Prioridad 1 y 2 Elegibles Vencidos sin actualizar:</b> <span style='color:#dc2626; font-weight:bold;'>" + pendientesCriticos.length + "</span></li>" +
      "</ul>";

    if (pendientesCriticos.length > 0) {
      cuerpoHtml +=
        "<h3 style='color:#dc2626;'>Detalle de Casos Prioridad 1 y 2 Pendientes / Vencidos (Corte: " + hoyISO + ")</h3>" +
        "<table border='1' cellpadding='6' cellspacing='0' style='border-collapse:collapse; font-size:12px; width:100%; border-color:#cbd5e1;'>" +
        "<thead style='background:#0f172a; color:#ffffff;'><tr>" +
        "<th>ID Beneficiario</th><th>Aliado</th><th>Departamento</th><th>Municipio</th><th>Prioridad</th><th>Viabilidad</th><th>Nueva Fecha Máx.</th><th>Fecha Visita</th><th>Motivo Alerta</th>" +
        "</tr></thead><tbody>";

      pendientesCriticos.forEach(function(item) {
        cuerpoHtml +=
          "<tr>" +
          "<td><b>" + item.id + "</b></td>" +
          "<td>" + item.aliado + "</td>" +
          "<td>" + item.dpto + "</td>" +
          "<td>" + item.mpio + "</td>" +
          "<td><b>" + item.prioridad + "</b></td>" +
          "<td>" + item.viabilidad + "</td>" +
          "<td>" + item.fechaMax + "</td>" +
          "<td>" + item.fechaVisita + "</td>" +
          "<td style='color:#991b1b;'>" + item.motivo + "</td>" +
          "</tr>";
      });

      cuerpoHtml += "</tbody></table>";
    } else {
      cuerpoHtml += "<p style='color:#16a34a; font-weight:bold;'>✅ No se detectaron casos elegibles de Prioridad 1 o Prioridad 2 vencidos sin actualizar.</p>";
    }

    cuerpoHtml += "<hr style='margin-top:20px; border:none; border-top:1px solid #e2e8f0;'><p style='font-size:11px; color:#64748b;'>Mensaje automático generado por JARVIS | TeseRACT.</p></div>";

    MailApp.sendEmail({
      to: CORREO_NOTIFICACION_TESERACT,
      subject: asunto,
      htmlBody: cuerpoHtml
    });
    enviadoCorreo = true;
  } catch (e) {
    errorCorreo = e.message;
  }

  return {
    exito: true,
    correoDestino: CORREO_NOTIFICACION_TESERACT,
    enviadoCorreo: enviadoCorreo,
    errorCorreo: errorCorreo,
    hoyISO: hoyISO,
    totalEvaluados: totalEvaluados,
    totalActualizados: totalActualizados,
    pendientesCriticos: pendientesCriticos
  };
}

// ----------------------------------------------------------------------------
// 9. DESCARGA DE HOJA ACTUAL O LIBRO COMPLETO FILTRADO POR ALIADO
// ----------------------------------------------------------------------------

function obtenerLibroCompletoFiltrado(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, error: "SESION_EXPIRADA" };

  var nombresHojas = ["Info PQRSD_Abiertas", "Info PQRSD_Cerradas", "Base Abiertos", "Base Cerrados", "Bolsa", "Soportes"];
  var libro = {};

  nombresHojas.forEach(function(nombre) {
    var res = obtenerDatosHojaPorToken(token, nombre);
    if (res.exito) {
      libro[nombre] = {
        columnas: res.columnas,
        filas: res.filas
      };
    }
  });

  return {
    exito: true,
    aliado: sesion.aliado,
    listaNovedades: LISTA_NOVEDADES_OFICIAL,
    libro: libro
  };
}

function escribirCeldaPorHeader(hoja, fila, headersNorm, headerBuscado, valor) {
  var idx = headersNorm.indexOf(headerBuscado);
  if (idx !== -1) {
    hoja.getRange(fila, idx + 1).setValue(valor);
  }
}

function crearFechaLocal(isoStr) {
  var p = String(isoStr || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!p) return isoStr;
  // Guarda el día al mediodía de Colombia. Evita que una zona horaria distinta
  // a la del proyecto desplace la fecha al día anterior o siguiente en Sheets.
  return new Date(Date.UTC(Number(p[1]), Number(p[2]) - 1, Number(p[3]), 17, 0, 0));
}

// ----------------------------------------------------------------------------
// 10. MÓDULO 8. DAILY — VISITAS EN CAMPO, HISTÓRICO Y SINCRONIZACIÓN
// ----------------------------------------------------------------------------

var LISTA_ACTIVIDADES_DAILY = [
  "CORRECTIVOS",
  "PREVENTIVOS",
  "TRASLADO",
  "REINSTALACION",
  "REUBICACION",
  "ESTUDIO DE CAMPO",
  "VISITA APROBACION"
];

var LISTA_SEGUIMIENTO_DAILY = [
  "EJECUTADO",
  "NOVEDAD",
  "NOVEDAD EN DESPLAZAMIENTO",
  "PROGRAMADO",
  "CANCELADO",
  "EN EJECUCION",
  "VISITA FALLIDA"
];

var LISTA_EQUIPOS_DAILY = [
  "KIT AVISO EXTERNO", "MASTIL", "ANTENA", "CANISTER", "KIT AVISO INTERNO",
  "AVISO INTERNO", "PERFIL EN L", "AVISO EXTERNO", "KIT MASTIL Y TORNILLERIA",
  "SPT", "KIT MASTIL", "TORNILLERIA AVISO", "BATERÍAS", "DPS",
  "VENTILADOR GABINETE", "MIKROTIK 750", "AP INTERNO", "AP EXTERNO", "POE",
  "MODEM", "SWITCH", "MIKROTIK 960", "GABINETE INTERCONECTADO", "ODU",
  "MODEM SES", "INVERSOR", "CONTROLADOR", "PANELES", "UPS",
  "BATERÍAS SOLAR", "PANEL SOLAR", "MODULO BATERIAS", "GABINETE SOLAR"
];

var HEADERS_HOJA_DAILY = [
  "FECHA", "ID SITIO", "DEPARTAMENTO", "MUNICIPIO", "TECNICO",
  "TIPO DE ACTIVIDAD", "SEGUIMIENTO", "OT A ASIGNAR", "OT ALIADO",
  "OBSERVACIONES", "EQUIPO", "EQUIPO ENTRANTE", "EQUIPO SALIENTE",
  "ANALISTA MDA", "HORA SOLICITUD MDA", "HORA RESPUESTA MDA",
  "ALIADO", "USUARIO REGISTRO", "FECHA EDICION"
];

function asegurarHojaDaily(ss) {
  var hoja = ss.getSheetByName("Daily");
  if (!hoja) {
    hoja = ss.insertSheet("Daily");
    hoja.getRange(1, 1, 1, HEADERS_HOJA_DAILY.length).setValues([HEADERS_HOJA_DAILY]);
    hoja.getRange(1, 1, 1, HEADERS_HOJA_DAILY.length)
      .setBackground("#1e3a8a")
      .setFontColor("#ffffff")
      .setFontWeight("bold");
    hoja.setFrozenRows(1);
    return hoja;
  }

  // Migración suave si la hoja Daily existente tenía el esquema anterior ("OT REGISTRADA POR ALIADO")
  if (hoja.getLastColumn() >= 8) {
    var row1 = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
    var hNorm = row1.map(normalizarTexto);
    if (hNorm.indexOf("OT A ASIGNAR") === -1 && hNorm.indexOf("OT REGISTRADA POR ALIADO") !== -1) {
      var idxOld = hNorm.indexOf("OT REGISTRADA POR ALIADO");
      hoja.insertColumnBefore(idxOld + 1);
      hoja.getRange(1, idxOld + 1).setValue("OT A ASIGNAR")
        .setBackground("#1e3a8a").setFontColor("#ffffff").setFontWeight("bold");
      hoja.getRange(1, idxOld + 2).setValue("OT ALIADO")
        .setBackground("#1e3a8a").setFontColor("#ffffff").setFontWeight("bold");
    }
  }
  return hoja;
}

/**
 * Calcula Orden_Asignación (1 a 6) según jerarquía exacta de Query Base Abiertos:
 * 1: CD-MEDICIÓN DIRECTA DE VELOCIDAD EFECTIVA DE TRANSMISIÓN DE DATOS
 * 2: AP INTERIOR / AP EXTERIOR (24H) / DAÑO MODEM SATELITAL / DAÑO SWITCH
 * 3: TIPO DE AFECTACIÓN = 1
 * 4: TIPO DE AFECTACIÓN = 2
 * 5: TIPO DE AFECTACIÓN = 3
 * 6: Otros
 */
function calcularOrdenAsignacionQuery(subcategoriaRaw, tipoAfectacionRaw) {
  var sub = normalizarTexto(subcategoriaRaw);
  var afect = normalizarTexto(tipoAfectacionRaw);

  if (sub === "CD-MEDICION DIRECTA DE VELOCIDAD EFECTIVA DE TRANSMISION DE DATOS") {
    return 1;
  }
  if (
    sub === "CD-FALLA SIN TRAFICO DE INTERNET 24 HORAS AP INTERIOR" ||
    sub === "CD-FALLA SIN TRAFICO DE INTERNET 24 HORAS AP EXTERIOR" ||
    sub === "CD-DANO MODEM SATELITAL" ||
    sub === "CD-DANO SWITCH"
  ) {
    return 2;
  }
  if (/\b1\b/.test(afect) || afect === "PRIORIDAD 1" || afect === "P1") return 3;
  if (/\b2\b/.test(afect) || afect === "PRIORIDAD 2" || afect === "P2") return 4;
  if (/\b3\b/.test(afect) || afect === "PRIORIDAD 3" || afect === "P3") return 5;
  return 6;
}

function normalizarIdCruceDaily(valor) {
  if (valor === null || valor === undefined) return "";
  return String(valor).trim().replace(/\.0$/, "").replace(/\s+/g, "").toUpperCase();
}

function normalizarHeaderCruceDaily(valor) {
  return normalizarTexto(valor).replace(/[_\s]+/g, " ").trim();
}

function construirIndicesCruceDaily(ss) {
  var mapaBolsa = {};
  var hBolsa = ss.getSheetByName("Bolsa");
  if (hBolsa) {
    var dB = hBolsa.getDataRange().getValues();
    if (dB.length > 1) {
      var hb = dB[0].map(normalizarHeaderCruceDaily);
      var iId = hb.indexOf("ID BENEFICIARIO");
      if (iId === -1) iId = hb.indexOf("ID BENEFICIARIO SITIO");
      if (iId === -1) iId = hb.indexOf("ID SITIO");
      if (iId === -1) iId = hb.indexOf("ID");
      var iDpto = hb.indexOf("DEPARTAMENTO");
      var iMpio = hb.indexOf("MUNICIPIO ANM");
      if (iMpio === -1) iMpio = hb.indexOf("MUNICIPIO");
      var iEnergia = hb.indexOf("TIPO DE ENERGIA");

      for (var r = 1; r < dB.length; r++) {
        var id = iId !== -1 ? normalizarIdCruceDaily(dB[r][iId]) : "";
        if (!id) continue;
        var dpto = iDpto !== -1 ? normalizarTexto(dB[r][iDpto]) : "";
        var mpio = iMpio !== -1 ? String(dB[r][iMpio] || "").trim() : "";
        mapaBolsa[id] = {
          id: id,
          dpto: dpto,
          mpio: mpio,
          aliado: MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR",
          energia: iEnergia !== -1 ? String(dB[r][iEnergia] || "").trim() : ""
        };
      }
    }
  }

  // Cruce con Base Abiertos para OT A ASIGNAR (Automática por Jerarquía), Orden_Asignación (1..6) y PQRSD Abiertas
  var mapaAbiertosBase = {};
  var hBA = ss.getSheetByName("Base Abiertos");
  if (hBA) {
    var dBA = hBA.getDataRange().getValues();
    if (dBA.length > 1) {
      var ha = dBA[0].map(normalizarHeaderCruceDaily);
      var aId = ha.indexOf("ID BENEFICIARIO");
      if (aId === -1) aId = ha.indexOf("ID BENEFICIARIO SITIO");
      if (aId === -1) aId = ha.indexOf("ID SITIO");
      if (aId === -1) aId = ha.indexOf("ID");
      var aOt = ha.indexOf("ORDEN CORRECTIVO");
      var aPqrs = ha.indexOf("PQRS");
      var aSub = ha.indexOf("SUBCATEGORIA");
      var aAfect = ha.indexOf("TIPO DE AFECTACION");
      var aTec = ha.indexOf("TECNICO ASIGNADO");

      for (var i = 1; i < dBA.length; i++) {
        var idA = aId !== -1 ? normalizarIdCruceDaily(dBA[i][aId]) : "";
        if (!idA) continue;
        var ot = aOt !== -1 ? String(dBA[i][aOt] || "").trim() : "";
        var pqrs = aPqrs !== -1 ? String(dBA[i][aPqrs] || "").trim() : "";
        var sub = aSub !== -1 ? String(dBA[i][aSub] || "").trim() : "";
        var afect = aAfect !== -1 ? String(dBA[i][aAfect] || "").trim() : "";
        var tec = aTec !== -1 ? String(dBA[i][aTec] || "").trim() : "";
        var orden = calcularOrdenAsignacionQuery(sub, afect);

        if (!mapaAbiertosBase[idA]) {
          mapaAbiertosBase[idA] = {
            casos: [],
            mejorOrden: 99,
            otPrincipal: "",
            subPrincipal: "",
            prioPrincipal: "",
            tecnicoSugerido: ""
          };
        }
        mapaAbiertosBase[idA].casos.push({
          ot: ot,
          pqrs: pqrs,
          subcategoria: sub,
          prioridad: afect,
          ordenAsignacion: orden
        });

        if (orden < mapaAbiertosBase[idA].mejorOrden) {
          mapaAbiertosBase[idA].mejorOrden = orden;
          mapaAbiertosBase[idA].otPrincipal = ot;
          mapaAbiertosBase[idA].subPrincipal = sub;
          mapaAbiertosBase[idA].prioPrincipal = afect;
        }
        if (!mapaAbiertosBase[idA].tecnicoSugerido && tec) {
          mapaAbiertosBase[idA].tecnicoSugerido = tec;
        }
      }
    }
  }

  // Cruce con Info PQRSD_Abiertas (agrupado oficial con prioridad, novedad y técnico)
  var mapaInfoAb = {};
  var hIA = ss.getSheetByName("Info PQRSD_Abiertas");
  if (hIA) {
    var dIA = hIA.getDataRange().getValues();
    if (dIA.length > 1) {
      var hia = dIA[0].map(normalizarHeaderCruceDaily);
      var iaId = hia.indexOf("ID BENEFICIARIO");
      if (iaId === -1) iaId = hia.indexOf("ID BENEFICIARIO SITIO");
      if (iaId === -1) iaId = hia.indexOf("ID SITIO");
      if (iaId === -1) iaId = hia.indexOf("ID");
      var iaPrio = hia.indexOf("PRIORIDAD");
      var iaAsoc = hia.indexOf("PQRSD ASOCIADOS");
      var iaCant = hia.indexOf("CANT. PQRSD");
      var iaTec = hia.indexOf("TECNICO");
      var iaNov = hia.indexOf("NOVEDAD");
      var iaFMax = hia.indexOf("NUEVA FECHA MAXIMA ATENCION");
      var iaViab = hia.indexOf("VIABILIDAD DE MTTO");

      for (var j = 1; j < dIA.length; j++) {
        var idIA = iaId !== -1 ? normalizarIdCruceDaily(dIA[j][iaId]) : "";
        if (!idIA) continue;
        mapaInfoAb[idIA] = {
          prioridad: iaPrio !== -1 ? String(dIA[j][iaPrio] || "").trim() : "",
          pqrsdAsociados: iaAsoc !== -1 ? String(dIA[j][iaAsoc] || "").trim() : "",
          cantPqrsd: iaCant !== -1 ? Number(dIA[j][iaCant] || 1) : 1,
          tecnico: iaTec !== -1 ? String(dIA[j][iaTec] || "").trim() : "",
          novedad: iaNov !== -1 ? String(dIA[j][iaNov] || "").trim() : "",
          fechaMax: iaFMax !== -1 ? formatearFechaISO(dIA[j][iaFMax]) : "",
          viabilidad: iaViab !== -1 ? String(dIA[j][iaViab] || "").trim() : ""
        };
      }
    }
  }

  // Cruce con Base Cerrados por ID de sitio/beneficiario (histórico de cierres)
  var mapaCerrados = {};
  var hBC = ss.getSheetByName("Base Cerrados");
  if (hBC) {
    var dBC = hBC.getDataRange().getValues();
    if (dBC.length > 1) {
      var filaHeaderBC = -1;
      var hc = [];
      for (var rr = 0; rr < Math.min(5, dBC.length); rr++) {
        var candidatas = dBC[rr].map(normalizarHeaderCruceDaily);
        var tieneId = candidatas.indexOf("ID BENEFICIARIO") !== -1 ||
          candidatas.indexOf("ID BENEFICIARIO SITIO") !== -1 ||
          candidatas.indexOf("ID SITIO") !== -1 ||
          candidatas.indexOf("ID") !== -1;
        var tienePqrs = candidatas.some(function(nombre) {
          return nombre.indexOf("PQRS") !== -1 || nombre.indexOf("SUBCATEGORIA") !== -1;
        });
        if (tieneId && tienePqrs) {
          filaHeaderBC = rr;
          hc = candidatas;
          break;
        }
      }

      if (filaHeaderBC !== -1) {
        var cId = hc.indexOf("ID BENEFICIARIO");
        if (cId === -1) cId = hc.indexOf("ID BENEFICIARIO SITIO");
        if (cId === -1) cId = hc.indexOf("ID SITIO");
        if (cId === -1) cId = hc.indexOf("ID");

        var cSub = hc.indexOf("SUBCATEGORIA");
        if (cSub === -1) cSub = hc.indexOf("SUBCATEGORIA PQRSD");
        var cPqrs = hc.indexOf("PQRS");
        if (cPqrs === -1) cPqrs = hc.indexOf("PQRSD");
        if (cPqrs === -1) cPqrs = hc.indexOf("NUMERO PQRSD");
        if (cPqrs === -1) cPqrs = hc.indexOf("DESCRIPCION PQRSD");
        if (cPqrs === -1) cPqrs = hc.indexOf("PQRSD ASOCIADOS");
        if (cPqrs === -1) cPqrs = hc.indexOf("PQRS ASOCIADOS");
        if (cPqrs === -1) {
          for (var cp = 0; cp < hc.length; cp++) {
            if ((hc[cp].indexOf("PQRS") !== -1) && hc[cp].indexOf("ESTADO") === -1 &&
                hc[cp].indexOf("CANT") === -1 && hc[cp].indexOf("SUBCATEGORIA") === -1) {
              cPqrs = cp;
              break;
            }
          }
        }
        var cFec = hc.indexOf("FECHA CIERRE");
        if (cFec === -1) cFec = hc.indexOf("FECHA CIERRE PQRSD");
        if (cFec === -1) cFec = hc.indexOf("FECHA DE CIERRE");
        if (cFec === -1) cFec = hc.indexOf("FECHA CIERRE HISTORICO");

        for (var k = filaHeaderBC + 1; k < dBC.length; k++) {
          var idC = normalizarIdCruceDaily(dBC[k][cId]);
          if (!idC) continue;

          var subC = cSub !== -1 ? String(dBC[k][cSub] || "").trim() : "";
          var pqrsC = cPqrs !== -1 ? String(dBC[k][cPqrs] || "").trim() : "";
          var fecC = cFec !== -1 ? formatearFechaISO(dBC[k][cFec]) : "";
          var detalleC = subC && pqrsC && normalizarTexto(subC) !== normalizarTexto(pqrsC)
            ? subC + " (" + pqrsC + ")"
            : (pqrsC || subC);
          var etqC = detalleC + (fecC ? " [" + fecC + "]" : "");

          if (etqC && (!mapaCerrados[idC] || mapaCerrados[idC].indexOf(etqC) === -1)) {
            if (!mapaCerrados[idC]) mapaCerrados[idC] = [];
            mapaCerrados[idC].push(etqC);
          }
        }
      }
    }
  }

  return {
    bolsa: mapaBolsa,
    baseAbiertos: mapaAbiertosBase,
    infoAbiertas: mapaInfoAb,
    cerrados: mapaCerrados
  };
}

function calcularValidacionOtDaily(otAAsignar, otAliado) {
  var asig = String(otAAsignar || "").trim();
  var ali = String(otAliado || "").trim();
  var sinAbiertas = (!asig || normalizarTexto(asig) === "SIN PQRSD ABIERTAS");

  if (sinAbiertas) {
    return "NO APLICA";
  }
  if (!ali) {
    return "ASIGNADA AUTOMÁTICA";
  }
  return (normalizarTexto(ali) === normalizarTexto(asig)) ? "COINCIDE" : "DIFERENTE";
}

function obtenerDatosDailyPorToken(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, error: "SESION_EXPIRADA" };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = asegurarHojaDaily(ss);
  var cruces = construirIndicesCruceDaily(ss);
  var hoyISO = Utilities.formatDate(new Date(), "GMT-5", "yyyy-MM-dd");

  var raw = hoja.getDataRange().getValues();
  var headers = raw[0].map(function(h) { return String(h || "").trim(); });
  var hNorm = headers.map(normalizarTexto);

  var idxFec = hNorm.indexOf("FECHA");
  var idxId = hNorm.indexOf("ID SITIO");
  var idxDpto = hNorm.indexOf("DEPARTAMENTO");
  var idxMpio = hNorm.indexOf("MUNICIPIO");
  var idxTec = hNorm.indexOf("TECNICO");
  var idxAct = hNorm.indexOf("TIPO DE ACTIVIDAD");
  var idxSeg = hNorm.indexOf("SEGUIMIENTO");
  var idxOtAsig = hNorm.indexOf("OT A ASIGNAR");
  var idxOtAli = hNorm.indexOf("OT ALIADO");
  if (idxOtAli === -1) idxOtAli = hNorm.indexOf("OT REGISTRADA POR ALIADO");
  var idxObs = hNorm.indexOf("OBSERVACIONES");
  var idxEq = hNorm.indexOf("EQUIPO");
  var idxEqEnt = hNorm.indexOf("EQUIPO ENTRANTE");
  var idxEqSal = hNorm.indexOf("EQUIPO SALIENTE");
  var idxMdaAn = hNorm.indexOf("ANALISTA MDA");
  var idxMdaSol = hNorm.indexOf("HORA SOLICITUD MDA");
  var idxMdaRes = hNorm.indexOf("HORA RESPUESTA MDA");
  var idxFEd = hNorm.indexOf("FECHA EDICION");

  var filas = [];
  var pendientesDiasAnteriores = [];

  for (var i = 1; i < raw.length; i++) {
    var r = raw[i];
    if (!r.some(function(c) { return String(c || "").trim() !== ""; })) continue;

    var idSitio = idxId !== -1 ? normalizarIdCruceDaily(r[idxId]) : "";
    var infoBolsa = cruces.bolsa[idSitio] || null;
    var dpto = infoBolsa ? infoBolsa.dpto : (idxDpto !== -1 ? normalizarTexto(r[idxDpto]) : "");
    var mpio = infoBolsa ? infoBolsa.mpio : (idxMpio !== -1 ? String(r[idxMpio] || "").trim() : "");
    var aliadoFila = infoBolsa ? infoBolsa.aliado : (MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR");

    if (!esVistaGlobalRol(sesion.rol) && aliadoFila !== sesion.aliado) continue;

    var fechaISO = idxFec !== -1 ? formatearFechaISO(r[idxFec], ss.getSpreadsheetTimeZone()) : "";
    var seg = idxSeg !== -1 ? normalizarSeguimientoDaily(r[idxSeg]) : "";
    var obs = idxObs !== -1 ? String(r[idxObs] || "").trim() : "";
    var otAli = idxOtAli !== -1 ? String(r[idxOtAli] || "").trim() : "";
    var otGuardadaSheet = idxOtAsig !== -1 ? String(r[idxOtAsig] || "").trim() : "";

    var ba = cruces.baseAbiertos[idSitio] || null;
    var ia = cruces.infoAbiertas[idSitio] || null;
    var cerrList = cruces.cerrados[idSitio] || [];

    var tieneAbiertas = Boolean(ia || (ba && ba.casos.length > 0));
    var pqrsdAbiertasResumen = ia && ia.pqrsdAsociados
      ? ia.pqrsdAsociados
      : (ba ? ba.casos.map(function(c) { return c.subcategoria + (c.pqrs ? " (" + c.pqrs + ")" : ""); }).join(", ") : "Sin PQRSD Abiertas");
    var prioridadAbierta = ia && ia.prioridad ? ia.prioridad : (ba ? ba.prioPrincipal : "");
    var esCorrectivoDaily = normalizarActividadDaily(idxAct !== -1 ? r[idxAct] : "") === "CORRECTIVOS";
    var ordenAsignacion = esCorrectivoDaily
      ? (ba && ba.mejorOrden < 99 ? ba.mejorOrden : "Sin PQRSD Abiertas")
      : "No aplica";

    // OT A ASIGNAR se calcula automáticamente por jerarquía desde Base Abiertos (o conserva la asignada si ya cerró)
    var otAAsignar = !esCorrectivoDaily
      ? "No aplica"
      : ((ba && ba.otPrincipal)
        ? ba.otPrincipal
        : (otGuardadaSheet && normalizarTexto(otGuardadaSheet) !== "SIN PQRSD ABIERTAS" && normalizarTexto(otGuardadaSheet) !== "NO APLICA" ? otGuardadaSheet : "Sin PQRSD Abiertas"));

    var validacionOt = esCorrectivoDaily ? calcularValidacionOtDaily(otAAsignar, otAli) : "NO APLICA";

    // Regla obligatoria: visitas de días anteriores (FECHA < HOY) sin cierre definitivo en EJECUTADO
    // o en EJECUTADO con PQRSD abiertas sin justificación de no cierre
    var esDiaAnterior = (fechaISO !== "" && fechaISO < hoyISO);
    var requiereCierrePrevio = false;
    var motivoCierrePrevio = "";

    if (esDiaAnterior) {
      if (seg !== "EJECUTADO") {
        requiereCierrePrevio = true;
        motivoCierrePrevio = "Visita del " + fechaISO + " en estado '" + (seg || "SIN ESTADO") + "': debe cerrarse o actualizar su novedad/observación.";
      } else if (tieneAbiertas && obs.length < 5) {
        requiereCierrePrevio = true;
        motivoCierrePrevio = "Visita del " + fechaISO + " marcada EJECUTADO pero aún conserva PQRSD abiertas: falta justificación de no cierre.";
      }
    }

    var registro = {
      _filaSheet: i + 1,
      _aliado: aliadoFila,
      _esHoy: (fechaISO === hoyISO),
      _esDiaAnterior: esDiaAnterior,
      _requiereCierrePrevio: requiereCierrePrevio,
      _motivoCierrePrevio: motivoCierrePrevio,
      _tienePqrsdAbiertas: tieneAbiertas,
      "FECHA": fechaISO,
      "ID SITIO": idSitio,
      "DEPARTAMENTO": dpto,
      "MUNICIPIO": mpio,
      "TECNICO": idxTec !== -1 ? String(r[idxTec] || "").trim() : "",
      "TIPO DE ACTIVIDAD": idxAct !== -1 ? normalizarActividadDaily(r[idxAct]) : "",
      "SEGUIMIENTO": seg,
      "ORDEN ASIGNACIÓN": ordenAsignacion,
      "OT A ASIGNAR": otAAsignar,
      "OT ALIADO": otAli,
      "VALIDACIÓN OT": validacionOt,
      "PRIORIDAD PQRSD": prioridadAbierta,
      "PQRSD ABIERTAS ASOCIADAS": pqrsdAbiertasResumen,
      "PQRSD CERRADAS": cerrList.length > 0 ? cerrList.join(" | ") : "Sin cierres previos",
      "EQUIPO": idxEq !== -1 ? String(r[idxEq] || "").trim() : "",
      "EQUIPO ENTRANTE": idxEqEnt !== -1 ? String(r[idxEqEnt] || "").trim() : "",
      "EQUIPO SALIENTE": idxEqSal !== -1 ? String(r[idxEqSal] || "").trim() : "",
      "ANALISTA MDA": idxMdaAn !== -1 ? String(r[idxMdaAn] || "").trim() : "",
      "HORA SOLICITUD MDA": idxMdaSol !== -1 ? serializarCeldaSegura(r[idxMdaSol], "HORA") : "",
      "HORA RESPUESTA MDA": idxMdaRes !== -1 ? serializarCeldaSegura(r[idxMdaRes], "HORA") : "",
      "OBSERVACIONES": obs,
      "FECHA EDICIÓN": idxFEd !== -1 ? formatearFechaHoraCol(r[idxFEd]) : ""
    };

    filas.push(registro);
    if (requiereCierrePrevio) {
      pendientesDiasAnteriores.push(registro);
    }
  }

  filas.sort(function(a, b) {
    if (a._requiereCierrePrevio !== b._requiereCierrePrevio) {
      return a._requiereCierrePrevio ? -1 : 1;
    }
    return String(b["FECHA"] || "").localeCompare(String(a["FECHA"] || ""));
  });

  var catalogoBolsa = {};
  for (var idB in cruces.bolsa) {
    var itemB = cruces.bolsa[idB];
    if (!esVistaGlobalRol(sesion.rol) && itemB.aliado !== sesion.aliado) continue;
    var baItem = cruces.baseAbiertos[idB] || null;
    var iaItem = cruces.infoAbiertas[idB] || null;
    var cerrItem = cruces.cerrados[idB] || [];

    catalogoBolsa[idB] = {
      id: idB,
      dpto: itemB.dpto,
      mpio: itemB.mpio,
      aliado: itemB.aliado,
      tieneAbiertas: Boolean(iaItem || (baItem && baItem.casos.length > 0)),
      prioridad: iaItem && iaItem.prioridad ? iaItem.prioridad : (baItem ? baItem.prioPrincipal : ""),
      pqrsdAbiertas: iaItem && iaItem.pqrsdAsociados
        ? iaItem.pqrsdAsociados
        : (baItem ? baItem.casos.map(function(c) { return c.subcategoria + (c.pqrs ? " (" + c.pqrs + ")" : ""); }).join(", ") : ""),
      ordenAsignacion: baItem && baItem.mejorOrden < 99 ? baItem.mejorOrden : "",
      otAAsignar: baItem && baItem.otPrincipal ? baItem.otPrincipal : "",
      tecnicoSugerido: (iaItem && iaItem.tecnico) ? iaItem.tecnico : (baItem ? baItem.tecnicoSugerido : ""),
      novedadActual: iaItem ? iaItem.novedad : "",
      pqrsdCerradas: cerrItem.slice(0, 5).join(" | ")
    };
  }

  return {
    exito: true,
    usuario: sesion.usuario,
    rol: sesion.rol,
    aliado: sesion.aliado,
    hoyISO: hoyISO,
    listaActividades: LISTA_ACTIVIDADES_DAILY,
    listaSeguimiento: LISTA_SEGUIMIENTO_DAILY,
    listaEquipos: LISTA_EQUIPOS_DAILY,
    listaNovedades: LISTA_NOVEDADES_OFICIAL,
    pendientesDiasAnteriores: pendientesDiasAnteriores,
    catalogoBolsa: catalogoBolsa,
    filas: filas
  };
}

function normalizarActividadDaily(valRaw) {
  var s = normalizarTexto(valRaw).replace(/[^A-Z0-9\s]/g, " ").replace(/\s+/g, " ").trim();
  if (!s) return "";
  var mapa = {
    "CORRECTIVO": "CORRECTIVOS",
    "CORRECTIVOS": "CORRECTIVOS",
    "MANTENIMIENTO CORRECTIVO": "CORRECTIVOS",
    "PREVENTIVO": "PREVENTIVOS",
    "PREVENTIVOS": "PREVENTIVOS",
    "MANTENIMIENTO PREVENTIVO": "PREVENTIVOS",
    "TRASLADO": "TRASLADO",
    "TRASLADOS": "TRASLADO",
    "REINSTALACION": "REINSTALACION",
    "REINSTALACIONES": "REINSTALACION",
    "REINSTALACION CD": "REINSTALACION",
    "REINSTALACION C D": "REINSTALACION",
    "REUBICACION": "REUBICACION",
    "REUBICACIONES": "REUBICACION",
    "REUBICACION CD": "REUBICACION",
    "REUBICACION C D": "REUBICACION",
    "ESTUDIO DE CAMPO": "ESTUDIO DE CAMPO",
    "ESTUDIO CAMPO": "ESTUDIO DE CAMPO",
    "VISITA APROBACION": "VISITA APROBACION",
    "VISITA DE APROBACION": "VISITA APROBACION"
  };
  return mapa[s] || s;
}

function normalizarSeguimientoDaily(valRaw) {
  var s = normalizarTexto(valRaw).replace(/[^A-Z0-9\s]/g, " ").replace(/\s+/g, " ").trim();
  if (!s) return "";
  var mapa = {
    "EJECUTADO": "EJECUTADO",
    "EJECUTADA": "EJECUTADO",
    "CERRADO": "EJECUTADO",
    "NOVEDAD": "NOVEDAD",
    "CON NOVEDAD": "NOVEDAD",
    "NOVEDAD EN DESPLAZAMIENTO": "NOVEDAD EN DESPLAZAMIENTO",
    "NOVEDAD DESPLAZAMIENTO": "NOVEDAD EN DESPLAZAMIENTO",
    "PROGRAMADO": "PROGRAMADO",
    "PROGRAMADA": "PROGRAMADO",
    "AGENDADO": "PROGRAMADO",
    "CANCELADO": "CANCELADO",
    "CANCELADA": "CANCELADO",
    "EN EJECUCION": "EN EJECUCION",
    "EJECUCION": "EN EJECUCION",
    "EN PROCESO": "EN EJECUCION",
    "VISITA FALLIDA": "VISITA FALLIDA",
    "FALLIDA": "VISITA FALLIDA",
    "FALLIDO": "VISITA FALLIDA"
  };
  return mapa[s] || s;
}

function validarRegistroDailyNegocio(datos, infoSitio, tieneAbiertas) {
  var fechaISO = formatearFechaISO(datos.fecha);
  var idSitio = normalizarIdCruceDaily(datos.idSitio);
  var actRaw = String(datos.tipoActividad || "").trim();
  var segRaw = String(datos.seguimiento || "").trim();
  var act = normalizarActividadDaily(actRaw);
  var seg = normalizarSeguimientoDaily(segRaw);
  var obs = String(datos.observaciones || "").trim();
  var eq = String(datos.equipo || "").trim();
  var eqEnt = String(datos.equipoEntrante || "").trim();
  var eqSal = String(datos.equipoSaliente || "").trim();

  if (!fechaISO) return "La FECHA es obligatoria (valor recibido: '" + String(datos.fecha || "") + "').";
  if (!idSitio) return "El ID SITIO (ID Beneficiario) es obligatorio.";

  if (LISTA_ACTIVIDADES_DAILY.indexOf(act) === -1) {
    return "TIPO DE ACTIVIDAD inválido: se recibió '" + (actRaw || "VACÍO") + "'. Valores permitidos: " + LISTA_ACTIVIDADES_DAILY.join(", ") + ".";
  }
  if (LISTA_SEGUIMIENTO_DAILY.indexOf(seg) === -1) {
    return "SEGUIMIENTO inválido: se recibió '" + (segRaw || "VACÍO") + "'. Valores permitidos: " + LISTA_SEGUIMIENTO_DAILY.join(", ") + ".";
  }

  var estadosExigenObs = [
    "NOVEDAD",
    "NOVEDAD EN DESPLAZAMIENTO",
    "CANCELADO",
    "EN EJECUCION",
    "VISITA FALLIDA"
  ];
  if (estadosExigenObs.indexOf(seg) !== -1 && obs.length < 4) {
    return "Cuando SEGUIMIENTO es '" + seg + "', es obligatorio diligenciar OBSERVACIONES con el detalle/cierre del día.";
  }

  if (seg === "EJECUTADO" && tieneAbiertas && obs.length < 5) {
    return "El ID SITIO " + idSitio + " aún tiene PQRSD ABIERTAS. Al marcar SEGUIMIENTO = 'EJECUTADO', debe registrar en OBSERVACIONES la justificación del no cierre.";
  }

  if (eq !== "") {
    if (eqEnt.length < 2 || eqSal.length < 2) {
      return "Al diligenciar la columna EQUIPO ('" + eq + "'), es obligatorio indicar tanto EQUIPO ENTRANTE como EQUIPO SALIENTE.";
    }
  }

  return null;
}

function sincronizarDailyHaciaInfoAbiertas(ss, idSitio, fechaISO, tecnico, seg, obs, novedadDaily) {
  var hojaAb = ss.getSheetByName("Info PQRSD_Abiertas");
  if (!hojaAb) return false;

  var raw = hojaAb.getDataRange().getValues();
  if (raw.length <= 1) return false;

  var h = raw[0].map(normalizarTexto);
  var idxId = h.indexOf("ID BENEFICIARIO");
  var idxFMax = h.indexOf("NUEVA FECHA MAXIMA ATENCION");
  var idxFVis = h.indexOf("FECHA VISITA");
  var idxViab = h.indexOf("VIABILIDAD DE MTTO");
  var idxNov = h.indexOf("NOVEDAD");
  if (idxId === -1 || idxFVis === -1) return false;

  var ahoraStr = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");
  var actualizado = false;

  for (var r = 1; r < raw.length; r++) {
    var idRow = normalizarIdCruceDaily(raw[r][idxId]);
    if (idRow !== normalizarIdCruceDaily(idSitio)) continue;

    var fVisActualISO = formatearFechaISO(raw[r][idxFVis]);
    // Regla aprobada: Daily solo actualiza RoadMap si su fecha es posterior.
    if (!fechaISO || (fVisActualISO && fechaISO <= fVisActualISO)) continue;

    var filaSheet = r + 1;
    var fMaxISO = idxFMax !== -1 ? formatearFechaISO(raw[r][idxFMax]) : "";
    var viabActual = idxViab !== -1 ? normalizarTexto(raw[r][idxViab]) : "";
    var novActual = idxNov !== -1 ? String(raw[r][idxNov] || "").trim() : "";

    if (!viabActual) escribirCeldaPorHeader(hojaAb, filaSheet, h, "VIABILIDAD DE MTTO", "EJECUTABLE");
    hojaAb.getRange(filaSheet, idxFVis + 1).setValue(crearFechaLocal(fechaISO));
    hojaAb.getRange(filaSheet, idxFVis + 1).setNumberFormat("dd/MM/yyyy");
    if (tecnico) escribirCeldaPorHeader(hojaAb, filaSheet, h, "TECNICO", tecnico);

    if (novedadDaily && LISTA_NOVEDADES_OFICIAL.indexOf(normalizarTexto(novedadDaily)) !== -1) {
      escribirCeldaPorHeader(hojaAb, filaSheet, h, "NOVEDAD", normalizarTexto(novedadDaily));
    }

    var textoObs = "[DAILY " + fechaISO + " - " + seg + "] " + (obs || "Gestión registrada en Daily");
    escribirCeldaPorHeader(hojaAb, filaSheet, h, "OBSERVACION ALIADO", textoObs);
    escribirCeldaPorHeader(hojaAb, filaSheet, h, "EJECUCION", calcularEstadoEjecucion(fechaISO, textoObs, fMaxISO));
    escribirCeldaPorHeader(hojaAb, filaSheet, h, "FECHA EDICION", ahoraStr);
    actualizado = true;
  }
  return actualizado;
}

/**
 * Genera la llave compuesta única de Daily mirando exclusivamente sobre lo cargado en Daily:
 * FECHA + ID SITIO + TIPO DE ACTIVIDAD
 */
function construirLlaveUnicaDaily(fechaISO, idSitio, tipoActividad) {
  var f = formatearFechaISO(fechaISO);
  var id = normalizarIdCruceDaily(idSitio);
  var act = normalizarActividadDaily(tipoActividad);
  // Sin los tres datos no se construye una llave; evita que registros incompletos
  // colisionen entre sí o queden fuera de la validación de duplicados.
  if (!f || !id || !act) return "";
  return f + "||" + id + "||" + act;
}

/**
 * Construye el índice de llaves ya existentes en la hoja 'Daily'
 * mapeando llave (FECHA + ID SITIO + TIPO DE ACTIVIDAD) -> número de fila en la hoja.
 */
function obtenerMapaLlavesExistentesDaily(hojaDaily) {
  var mapaLlaves = {};
  var raw = hojaDaily.getDataRange().getValues();
  if (raw.length <= 1) return mapaLlaves;

  var h = raw[0].map(normalizarHeaderCruceDaily);
  var idxFec = h.indexOf("FECHA");
  var idxId = h.indexOf("ID SITIO");
  var idxAct = h.indexOf("TIPO DE ACTIVIDAD");

  for (var r = 1; r < raw.length; r++) {
    var filaSheet = r + 1;
    var fISO = idxFec !== -1 ? formatearFechaISO(raw[r][idxFec]) : "";
    var idS = idxId !== -1 ? normalizarIdCruceDaily(raw[r][idxId]) : "";
    var actS = idxAct !== -1 ? normalizarActividadDaily(raw[r][idxAct]) : "";
    var llave = construirLlaveUnicaDaily(fISO, idS, actS);
    if (!llave) continue;
    // Conserva la primera fila duplicada para que el mensaje identifique el registro existente.
    if (!mapaLlaves[llave]) mapaLlaves[llave] = filaSheet;
  }
  return mapaLlaves;
}

/**
 * Elimina todos los registros de la hoja 'Daily' conservando los encabezados (fila 1).
 * Exclusivo para perfil ADMIN.
 * CORREGIDO: Evita la excepción "No se pueden eliminar todas las filas que no estén inmovilizadas"
 * dejando siempre al menos 1 fila móvil limpia debajo del encabezado inmovilizado.
 */
function eliminarTodosRegistrosDaily(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol !== "ADMIN") {
    return { exito: false, mensaje: "Acceso denegado: solo el perfil ADMIN puede eliminar todos los registros de Daily." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = asegurarHojaDaily(ss);
  var lastRow = hoja.getLastRow();

  if (lastRow <= 1) {
    return { exito: true, eliminados: 0, mensaje: "La hoja Daily ya se encuentra vacía (0 registros)." };
  }

  var eliminados = lastRow - 1;
  var frozenRows = hoja.getFrozenRows() || 1;
  var maxRows = hoja.getMaxRows();

  // Google Sheets no permite eliminar todas las filas móviles (no inmovilizadas) de una hoja.
  // Si las filas a borrar alcanzan el total de filas móviles, conservamos 1 fila vacía limpia.
  if (maxRows - frozenRows <= eliminados) {
    if (eliminados > 1) {
      hoja.deleteRows(2, eliminados - 1);
    }
    hoja.getRange(2, 1, 1, hoja.getLastColumn()).clearContent();
  } else {
    hoja.deleteRows(2, eliminados);
  }

  return {
    exito: true,
    eliminados: eliminados,
    mensaje: "🗑️ Se eliminaron " + eliminados + " registro(s) de la hoja Daily correctamente."
  };
}

function guardarRegistroDaily(token, filaSheet, datos) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol === "CLIENTE") {
    return { exito: false, mensaje: "El perfil CLIENTE tiene permisos de solo lectura." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = asegurarHojaDaily(ss);
  var cruces = construirIndicesCruceDaily(ss);

  var idSitio = String(datos.idSitio || "").trim().replace(/\.0$/, "");
  var infoBolsa = cruces.bolsa[idSitio] || null;
  var sinBolsa = false;

  if (!infoBolsa) {
    sinBolsa = true;
    var dptoManual = normalizarTexto(datos.departamento || "");
    var mpioManual = String(datos.municipio || "").trim().toUpperCase();
    var aliadoDed = dptoManual ? (MAPA_DPTO_ALIADO[dptoManual] || (sesion.rol !== "ADMIN" ? sesion.aliado : "SIN_ASIGNAR")) : (sesion.rol !== "ADMIN" ? sesion.aliado : "SIN_ASIGNAR");
    infoBolsa = {
      id: idSitio,
      dpto: dptoManual || "EN TRASLADO / SIN BOLSA",
      mpio: mpioManual || "EN TRASLADO / SIN BOLSA",
      aliado: aliadoDed
    };
  } else if (sesion.rol !== "ADMIN" && infoBolsa.aliado !== sesion.aliado) {
    return { exito: false, mensaje: "Acceso denegado: el sitio " + idSitio + " pertenece al aliado " + infoBolsa.aliado + "." };
  }

  var baSite = cruces.baseAbiertos[idSitio] || null;
  var tieneAbiertas = Boolean(cruces.infoAbiertas[idSitio] || (baSite && baSite.casos.length > 0));
  var err = validarRegistroDailyNegocio(datos, infoBolsa, tieneAbiertas);
  if (err) return { exito: false, mensaje: err };

  var fechaISO = formatearFechaISO(datos.fecha);
  var act = normalizarActividadDaily(datos.tipoActividad);
  var seg = normalizarSeguimientoDaily(datos.seguimiento);
  var tec = String(datos.tecnico || "").trim().toUpperCase();
  var otAAsignar = act === "CORRECTIVOS"
    ? ((baSite && baSite.otPrincipal) ? baSite.otPrincipal : "Sin PQRSD Abiertas")
    : "No aplica";
  var otAli = String(datos.otAliado || "").trim().toUpperCase();
  var obs = String(datos.observaciones || "").trim();
  var eq = (Array.isArray(datos.equipo) ? datos.equipo.join(" | ") : String(datos.equipo || "")).trim().toUpperCase();
  var eqEnt = String(datos.equipoEntrante || "").trim().toUpperCase();
  var eqSal = String(datos.equipoSaliente || "").trim().toUpperCase();
  var mdaAn = String(datos.analistaMda || "").trim().toUpperCase();
  var mdaSol = String(datos.horaSolicitudMda || "").trim();
  var mdaRes = String(datos.horaRespuestaMda || "").trim();
  var ahoraStr = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");

  var mapaLlaves = obtenerMapaLlavesExistentesDaily(hoja);
  var llaveNueva = construirLlaveUnicaDaily(fechaISO, idSitio, act);
  var filaDuplicada = mapaLlaves[llaveNueva];

  if (filaDuplicada && Number(filaDuplicada) !== Number(filaSheet || 0)) {
    return {
      exito: false,
      mensaje: "Registro duplicado en Daily: ya existe una visita cargada para el sitio " + idSitio +
               " con la misma FECHA (" + fechaISO + ") y TIPO DE ACTIVIDAD (" + act +
               ") en la fila " + filaDuplicada + ". Edite el registro existente en lugar de crear uno nuevo."
    };
  }

  var filaValores = [
    crearFechaLocal(fechaISO),
    Number(idSitio) || idSitio,
    infoBolsa.dpto,
    infoBolsa.mpio,
    tec,
    act,
    seg,
    otAAsignar,
    otAli,
    obs,
    eq,
    eqEnt,
    eqSal,
    mdaAn,
    mdaSol,
    mdaRes,
    infoBolsa.aliado,
    sesion.usuario,
    ahoraStr
  ];

  var filaGuardada = (filaSheet && Number(filaSheet) > 1) ? Number(filaSheet) : hoja.getLastRow() + 1;
  if (filaSheet && Number(filaSheet) > 1) {
    hoja.getRange(filaGuardada, 1, 1, filaValores.length).setValues([filaValores]);
  } else {
    hoja.appendRow(filaValores);
  }
  hoja.getRange(filaGuardada, 1).setNumberFormat("dd/MM/yyyy");

  var sincronizadoAbiertas = false;
  if (act === "CORRECTIVOS" || tieneAbiertas) {
    sincronizadoAbiertas = sincronizarDailyHaciaInfoAbiertas(
      ss,
      idSitio,
      fechaISO,
      tec,
      seg,
      obs,
      datos.novedadInfoAbiertas || ""
    );
  }

  return {
    exito: true,
    advertenciaSinBolsa: sinBolsa,
    mensaje: "✅ Registro guardado en Daily." +
             (sinBolsa ? " ⚠️ Nota: El ID " + idSitio + " no figura en Bolsa (marcado como " + infoBolsa.dpto + ")." : "") +
             (sincronizadoAbiertas ? " También se actualizó Info PQRSD_Abiertas y RoadMap." : "")
  };
}

function procesarCargaMasivaDaily(token, filasSubidas) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol !== "ADMIN" && sesion.rol !== "ALIADO") {
    return { exito: false, mensaje: "Solo los perfiles ADMIN y ALIADO pueden realizar carga masiva en 8. Daily." };
  }

  if (!filasSubidas || filasSubidas.length === 0) {
    return { exito: false, mensaje: "El archivo no contiene registros para procesar." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = asegurarHojaDaily(ss);
  var cruces = construirIndicesCruceDaily(ss);
  var ahoraStr = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");

  var insertadas = 0;
  var actualizadas = 0;
  var errores = [];
  var advertencias = [];
  var llavesProcesadasArchivo = {};
  var mapaLlavesMasivo = obtenerMapaLlavesExistentesDaily(hoja);
  var primeraFilaNuevaDaily = hoja.getLastRow() + 1;

  filasSubidas.forEach(function(item, idx) {
    var filaNum = idx + 2;
    var idSitio = normalizarIdCruceDaily(item.idSitio);
    if (!idSitio) return;

    var infoBolsa = cruces.bolsa[idSitio] || null;
    if (!infoBolsa) {
      var dptoExcel = normalizarTexto(item.departamento || "");
      var mpioExcel = String(item.municipio || "").trim().toUpperCase();
      var aliadoPorDpto = dptoExcel ? (MAPA_DPTO_ALIADO[dptoExcel] || "") : "";
      if (sesion.rol === "ALIADO" && aliadoPorDpto && aliadoPorDpto !== sesion.aliado) {
        errores.push("Fila " + filaNum + " (ID " + idSitio + "): El departamento pertenece al aliado " + aliadoPorDpto + ", no a " + sesion.aliado + ".");
        return;
      }
      var aliadoExcel = sesion.rol === "ADMIN" ? normalizarTexto(item.aliado || "") : sesion.aliado;
      var aliadoFinal = aliadoExcel || aliadoPorDpto || "SIN_ASIGNAR";
      infoBolsa = {
        id: idSitio,
        dpto: dptoExcel || "EN TRASLADO / SIN BOLSA",
        mpio: mpioExcel || "EN TRASLADO / SIN BOLSA",
        aliado: aliadoFinal
      };
      advertencias.push(
        "Fila " + filaNum + " (ID " + idSitio + "): ID no figura en Bolsa (en trámite de traslado) — cargado con DEPARTAMENTO = '" + infoBolsa.dpto + "'."
      );
    } else if (sesion.rol === "ALIADO" && infoBolsa.aliado !== sesion.aliado) {
      errores.push("Fila " + filaNum + " (ID " + idSitio + "): El sitio pertenece al aliado " + infoBolsa.aliado + ", no a " + sesion.aliado + ".");
      return;
    }

    var baSite = cruces.baseAbiertos[idSitio] || null;
    var tieneAbiertas = Boolean(cruces.infoAbiertas[idSitio] || (baSite && baSite.casos.length > 0));
    var err = validarRegistroDailyNegocio(item, infoBolsa, tieneAbiertas);
    if (err) {
      errores.push("Fila " + filaNum + " (ID " + idSitio + "): " + err);
      return;
    }

    var fechaISO = formatearFechaISO(item.fecha);
    var act = normalizarActividadDaily(item.tipoActividad);
    var seg = normalizarSeguimientoDaily(item.seguimiento);
    var tec = String(item.tecnico || "").trim().toUpperCase();
    var otAAsignar = act === "CORRECTIVOS"
      ? ((baSite && baSite.otPrincipal) ? baSite.otPrincipal : "Sin PQRSD Abiertas")
      : "No aplica";
    var otAli = String(item.otAliado || "").trim().toUpperCase();
    var obs = String(item.observaciones || "").trim();
    var eq = (Array.isArray(item.equipo) ? item.equipo.join(" | ") : String(item.equipo || "")).trim().toUpperCase();
    var eqEnt = String(item.equipoEntrante || "").trim().toUpperCase();
    var eqSal = String(item.equipoSaliente || "").trim().toUpperCase();
    var mdaAn = String(item.analistaMda || "").trim().toUpperCase();
    var mdaSol = String(item.horaSolicitudMda || "").trim();
    var mdaRes = String(item.horaRespuestaMda || "").trim();

    var llaveMasiva = construirLlaveUnicaDaily(fechaISO, idSitio, act);
    if (!llaveMasiva) {
      errores.push("Fila " + filaNum + " (ID " + idSitio + "): No se pudo validar la llave; revise FECHA, ID SITIO y TIPO DE ACTIVIDAD.");
      return;
    }
    if (llavesProcesadasArchivo[llaveMasiva]) {
      errores.push(
        "Fila " + filaNum + " (ID " + idSitio + "): La misma combinación de FECHA, ID SITIO y ACTIVIDAD aparece más de una vez en el archivo."
      );
      return;
    }
    llavesProcesadasArchivo[llaveMasiva] = true;

    var filaValoresDaily = [
      crearFechaLocal(fechaISO),
      Number(idSitio) || idSitio,
      infoBolsa.dpto,
      infoBolsa.mpio,
      tec,
      act,
      seg,
      otAAsignar,
      otAli,
      obs,
      eq,
      eqEnt,
      eqSal,
      mdaAn,
      mdaSol,
      mdaRes,
      infoBolsa.aliado,
      sesion.usuario,
      ahoraStr
    ];

    var filaExistenteDaily = Number(mapaLlavesMasivo[llaveMasiva] || 0);
    if (filaExistenteDaily > 1) {
      // Actualiza la visita ya registrada y conserva el usuario de creación original.
      filaValoresDaily[17] = hoja.getRange(filaExistenteDaily, 18).getValue() || sesion.usuario;
      hoja.getRange(filaExistenteDaily, 1, 1, filaValoresDaily.length).setValues([filaValoresDaily]);
      hoja.getRange(filaExistenteDaily, 1).setNumberFormat("dd/MM/yyyy");
      actualizadas++;
    } else {
      var filaNuevaDaily = hoja.getLastRow() + 1;
      hoja.appendRow(filaValoresDaily);
      hoja.getRange(filaNuevaDaily, 1).setNumberFormat("dd/MM/yyyy");
      mapaLlavesMasivo[llaveMasiva] = filaNuevaDaily;
      insertadas++;
    }

    if (act === "CORRECTIVOS" || tieneAbiertas) {
      sincronizarDailyHaciaInfoAbiertas(ss, idSitio, fechaISO, tec, seg, obs, "");
    }
  });

  var ultimaFilaDaily = hoja.getLastRow();
  if (insertadas > 0 && ultimaFilaDaily >= primeraFilaNuevaDaily) {
    hoja.getRange(primeraFilaNuevaDaily, 1, ultimaFilaDaily - primeraFilaNuevaDaily + 1, 1).setNumberFormat("dd/MM/yyyy");
  }

  return {
    exito: true,
    insertadas: insertadas,
    actualizadas: actualizadas,
    advertencias: advertencias,
    errores: errores
  };
}

function notificarDailyTeseRact(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, mensaje: "Sesión expirada." };

  if (sesion.rol === "CLIENTE") {
    return { exito: false, mensaje: "El perfil CLIENTE no tiene permisos para enviar notificaciones." };
  }

  var resDaily = obtenerDatosDailyPorToken(token);
  if (!resDaily.exito) return { exito: false, mensaje: resDaily.error || "Error consultando Daily." };

  var hoyISO = resDaily.hoyISO;
  var partesHoy = hoyISO.split("-").map(Number);
  var fechaAyer = new Date(Date.UTC(partesHoy[0], partesHoy[1] - 1, partesHoy[2] - 1));
  var ayerISO = fechaAyer.getUTCFullYear() + "-" + ("0" + (fechaAyer.getUTCMonth() + 1)).slice(-2) + "-" + ("0" + fechaAyer.getUTCDate()).slice(-2);
  var ahoraCol = Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy HH:mm");
  var visitasAyer = resDaily.filas.filter(function(f) { return f["FECHA"] === ayerISO; });
  var visitasHoy = resDaily.filas.filter(function(f) { return f["FECHA"] === hoyISO; });
  var cerradasAyer = visitasAyer.filter(function(f) { return !f._requiereCierrePrevio; }).length;
  var ejecutadasHoy = visitasHoy.filter(function(f) { return f["SEGUIMIENTO"] === "EJECUTADO"; }).length;
  var enCursoHoy = visitasHoy.length - ejecutadasHoy;

  var porActividad = {};
  var porSeguimiento = {};
  var equiposInstalados = 0;

  visitasHoy.forEach(function(v) {
    var act = v["TIPO DE ACTIVIDAD"] || "SIN ACTIVIDAD";
    var seg = v["SEGUIMIENTO"] || "SIN ESTADO";
    porActividad[act] = (porActividad[act] || 0) + 1;
    porSeguimiento[seg] = (porSeguimiento[seg] || 0) + 1;
    if (String(v["EQUIPO"] || "").trim() !== "") equiposInstalados++;
  });

  var enviadoCorreo = false;
  var errorCorreo = "";
  try {
    var asunto = "[JARVIS - TeseRACT] Cierre Daily " + ayerISO + " y nuevos registros " + hoyISO + " — Aliado: " + sesion.aliado;

    var html =
      "<div style='font-family:Segoe UI,Arial,sans-serif; color:#0f172a;'>" +
      "<h2 style='color:#1e3a8a; margin-bottom:4px;'>JARVIS | TeseRACT — Resumen Ejecutivo Daily</h2>" +
      "<p style='font-size:13px; color:#475569;'>Corte: <b>" + ahoraCol + "</b> | Usuario: <b>" + sesion.usuario + "</b> (" + sesion.aliado + ")</p>" +
      "<ul>" +
      "<li><b>Cierre del día previo (" + ayerISO + "):</b> " + cerradasAyer + " visitas cerradas/justificadas de " + visitasAyer.length + ".</li>" +
      "<li><b>Nuevos registros de hoy (" + hoyISO + "):</b> " + visitasHoy.length + " visitas; " + ejecutadasHoy + " ejecutadas y " + enCursoHoy + " en curso/con novedad.</li>" +
      "<li><b>Sitios con cambio/instalación de equipos hoy:</b> " + equiposInstalados + "</li>" +
      "</ul>";

    html += "<h3>Desglose por Tipo de Actividad y Seguimiento</h3><ul>";
    for (var kAct in porActividad) {
      html += "<li><b>Actividad " + kAct + ":</b> " + porActividad[kAct] + "</li>";
    }
    for (var kSeg in porSeguimiento) {
      html += "<li><b>Seguimiento " + kSeg + ":</b> " + porSeguimiento[kSeg] + "</li>";
    }
    html += "</ul>";

    html += "<hr style='margin-top:20px; border:none; border-top:1px solid #e2e8f0;'><p style='font-size:11px; color:#64748b;'>Notificación automática generada desde el módulo 8. Daily — JARVIS | TeseRACT.</p></div>";

    MailApp.sendEmail({
      to: CORREO_NOTIFICACION_TESERACT,
      subject: asunto,
      htmlBody: html
    });
    enviadoCorreo = true;
  } catch (e) {
    errorCorreo = e.message;
  }

  return {
    exito: true,
    correoDestino: CORREO_NOTIFICACION_TESERACT,
    enviadoCorreo: enviadoCorreo,
    errorCorreo: errorCorreo,
    hoyISO: hoyISO,
    ayerISO: ayerISO,
    totalAyer: visitasAyer.length,
    cerradasAyer: cerradasAyer,
    totalHoy: visitasHoy.length,
    ejecutadasHoy: ejecutadasHoy,
    enCursoHoy: enCursoHoy,
    porActividad: porActividad,
    porSeguimiento: porSeguimiento
  };
}

// ----------------------------------------------------------------------------
// 11. MÓDULO 9 — HOMOLOGACIÓN DE EQUIPOS Y ALERTA P1 CON APS = 3
// ----------------------------------------------------------------------------

var CATALOGO_EQUIPOS_HOMOLOGACION = [
  "KIT TORNILLERIA AVISO EXTERNO", "MASTIL AP", "ANTENA", "CANISTER",
  "KIT AVISO INTERNO (DILATADORES)", "AVISO INTERNO", "PERFIL EN L",
  "AVISO EXTERNO", "VIENTOS", "BRAZOS", "ANTENA 1.2", "SPT", "TAPA SPT",
  "BATERIAS", "DPS", "ANTENA STARLINK", "KIT CABLEADO ANTENA STARLINK",
  "VENTILADOR GABINETE", "MIKROTIK 750", "AP INTERNO", "AP EXTERNO", "POE",
  "MODEM", "SWITCH", "MIKROTIK", "MIKROTIK 960", "GABINETE INTERCONECTADO", "ODU",
  "AFICHES", "MODEM SES", "INVERSOR", "CONTROLADOR", "PANEL SOLAR", "UPS",
  "MASTIL ANTENA STARLINK", "BATERIAS SOLAR", "GABINETE SOLAR", "FORTINET",
  "ADAPTADOR STARLINK", "PUBLICIDAD", "KIT WIFI", "KIT ELECTRICO ESTANDAR",
  "TDS", "TAPA TDS", "RELE",
  // Categorías adicionales frecuentes en diagnóstico de conectividad y energía.
  "CABLE UTP", "CABLE DE PODER", "FUENTE DE PODER", "INYECTOR POE", "ROUTER",
  "RADIO", "PIGTAIL", "CONVERSOR DE MEDIOS"
];

function normalizarHeaderModulo9(valor) {
  return normalizarTexto(valor).replace(/[_]+/g, " ").replace(/\s+/g, " ").trim();
}

function indiceHeaderModulo9(headers, opciones) {
  for (var i = 0; i < opciones.length; i++) {
    var idx = headers.indexOf(normalizarHeaderModulo9(opciones[i]));
    if (idx !== -1) return idx;
  }
  return -1;
}

function obtenerFilasP1Aps3(ss, sesion) {
  var hoja = ss.getSheetByName("Base Abiertos");
  if (!hoja) return [];
  var raw = hoja.getDataRange().getValues();
  if (raw.length <= 1) return [];
  var h = raw[0].map(normalizarHeaderModulo9);
  var iPrio = indiceHeaderModulo9(h, ["TIPO DE AFECTACIÓN", "TIPO DE AFECTACION", "PRIORIDAD"]);
  var iAps = indiceHeaderModulo9(h, ["APS"]);
  var iId = indiceHeaderModulo9(h, ["ID BENEFICIARIO", "ID BENEFICIARIO SITIO", "ID SITIO", "ID"]);
  var iDpto = indiceHeaderModulo9(h, ["DEPARTAMENTO", "DPTO"]);
  var iMpio = indiceHeaderModulo9(h, ["MUNICIPIO", "MUNICIPIO ANM"]);
  if (iPrio === -1 || iAps === -1) return [];
  var salida = [];
  for (var r = 1; r < raw.length; r++) {
    var fila = raw[r];
    if (!fila.some(function(v) { return String(v || "").trim() !== ""; })) continue;
    var p = normalizarTexto(fila[iPrio]);
    var aps = String(fila[iAps] || "").trim();
    if (!(p === "1" || p === "P1" || p === "PRIORIDAD 1") || Number(aps.replace(",", ".")) !== 3) continue;
    var dpto = iDpto !== -1 ? normalizarTexto(fila[iDpto]) : "";
    var aliado = MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR";
    if (!esVistaGlobalRol(sesion.rol) && aliado !== sesion.aliado) continue;
    var obj = { "ID BENEFICIARIO": iId !== -1 ? serializarCeldaSegura(fila[iId], "ID BENEFICIARIO") : "", "PRIORIDAD": fila[iPrio], "APS": fila[iAps], "DEPARTAMENTO": dpto, "MUNICIPIO": iMpio !== -1 ? String(fila[iMpio] || "").trim() : "", "_aliado": aliado };
    ["PQRS", "SUBCATEGORIA", "DIAGNOSTICO MDA", "DESCRIPCION PQRSD", "TIPO DE ENERGIA", "ORDEN CORRECTIVO", "FECHA CREACION PQRSD"].forEach(function(nombre) {
      var idx = indiceHeaderModulo9(h, [nombre]);
      if (idx !== -1) obj[nombre] = serializarCeldaSegura(fila[idx], nombre);
    });
    salida.push(obj);
  }
  return salida;
}

var SUBCATEGORIAS_CGS_MODULO9 = [
  "CD-FALLA SIN TRAFICO DE INTERNET 24 HORAS AP INTERIOR",
  "CD-MEDICION DIRECTA DE VELOCIDAD EFECTIVA DE TRANSMISION DE DATOS",
  "CD-FALLA SIN TRAFICO DE INTERNET 24 HORAS AP EXTERIOR",
  "CD-SIN TRAFICO DE INTERNET 24 HORAS AP INTERIOR",
  "CD-SIN TRAFICO DE INTERNET 24 HORAS AP EXTERIOR"
];

function homologarEquiposDesdeTexto(texto, subcategoria, energia) {
  var sub = normalizarTexto(subcategoria);
  var fuenteBase = " " + normalizarTexto([texto, subcategoria].join(" ")).replace(/[^A-Z0-9]+/g, " ").trim() + " ";
  var fuente = fuenteBase;
  if (/\bAP INTERIOR\b/.test(fuenteBase)) fuente += " AP INTERNO ";
  if (/\bAP EXTERIOR\b/.test(fuenteBase)) fuente += " AP EXTERNO ";
  if (/\bBATERIA\b/.test(fuenteBase)) fuente += " BATERIAS ";
  if (/\bBATERIAS? (SOLUCION )?SOLAR\b/.test(fuenteBase)) fuente += " BATERIAS SOLAR ";
  if (sub === "CD-SOLICITUD FILTRADO DE CONTENIDO URL ESPECIFICO") return ["SIN FILTRADO"];
  if (SUBCATEGORIAS_CGS_MODULO9.indexOf(sub) !== -1) return ["CGS"];
  if (sub.indexOf("CD-DANO RACK") !== -1 && sub.indexOf("GABINETE") !== -1) {
    return [normalizarTexto(energia).indexOf("SOLAR") !== -1 ? "GABINETE SOLAR" : "GABINETE INTERCONECTADO"];
  }
  if (sub === "CD-MANTENIMIENTO PREVENTIVO CENTRO DIGITAL" && fuente.indexOf(" MIKROTIK ") !== -1) return ["ROUTER"];

  var encontrados = [];
  // En diagnósticos, MikroTik identifica al router aunque no venga el modelo.
  if (fuente.indexOf(" MIKROTIK ") !== -1) encontrados.push("ROUTER");
  CATALOGO_EQUIPOS_HOMOLOGACION.slice().sort(function(a, b) { return b.length - a.length; }).forEach(function(equipo) {
    if (equipo === "MIKROTIK 750" || equipo === "MIKROTIK 960") return;
    var clave = normalizarTexto(equipo).replace(/[^A-Z0-9]+/g, " ").trim();
    var patron = new RegExp("(?:^| )" + clave.replace(/\s+/g, "\\s+") + "(?:$| )");
    if (patron.test(fuente)) encontrados.push(equipo);
  });
  encontrados = encontrados.filter(function(item, idx) { return encontrados.indexOf(item) === idx; });
  return encontrados.filter(function(item) {
    var nombre = " " + normalizarTexto(item).replace(/[^A-Z0-9]+/g, " ").trim() + " ";
    return !encontrados.some(function(otro) {
      if (otro === item) return false;
      var especifico = " " + normalizarTexto(otro).replace(/[^A-Z0-9]+/g, " ").trim() + " ";
      return especifico.indexOf(nombre) !== -1 && especifico.length > nombre.length;
    });
  });
}

function modulo9EsPrioridad1o2(valor) {
  var p = normalizarTexto(valor);
  return /(^|[^A-Z0-9])P?1([^A-Z0-9]|$)/.test(p) || /(^|[^A-Z0-9])P?2([^A-Z0-9]|$)/.test(p);
}

function modulo9TieneDiagnosticoSitio(subcategoria, prioridad) {
  if (!modulo9EsPrioridad1o2(prioridad)) return false;
  var sub = normalizarTexto(subcategoria);
  // Diagnóstico del sitio se determina por subcategoría técnica P1/P2, mientras
  // que la afectación real del servicio se calcula aparte desde los comentarios.
  if (sub.indexOf("AVISO") !== -1 || sub.indexOf("AFICHE") !== -1 || sub.indexOf("PUBLICIDAD") !== -1 || sub.indexOf("TORNILLERIA") !== -1 || sub.indexOf("SOLICITUD FILTRADO") !== -1 || sub.indexOf("MANTENIMIENTO PREVENTIVO") !== -1 || sub.indexOf("REUBICACION") !== -1 || sub.indexOf("RENUNCIA") !== -1 || sub.indexOf("RETIRO CENTRO DIGITAL") !== -1 || sub.indexOf("ADECUACIONES LOCATIVAS") !== -1) return false;
  return /DANO|FALLA|SIN ACCESO A INTERNET|SIN TRAFICO|NO FUNCIONA|NO ENCIENDE|QUEMAD|INTERMITENTE|MEDICION DIRECTA|HURTO COMPONENTE/.test(sub);
}

function modulo9DetectarFilaEncabezados(raw, nombreHoja) {
  var limite = Math.min(raw.length, 8);
  for (var r = 0; r < limite; r++) {
    var h = raw[r].map(normalizarHeaderModulo9);
    var tieneId = indiceHeaderModulo9(h, ["ID BENEFICIARIO", "ID BENEFICIARIO SITIO", "ID SITIO", "ID"]) !== -1;
    var tieneDatos = indiceHeaderModulo9(h, ["SUBCATEGORÍA", "SUBCATEGORIA", "SUBCATEGORIA PQRSD", "DIAGNÓSTICO MDA", "DIAGNOSTICO MDA", "DESCRIPCIÓN PQRSD", "DESCRIPCION PQRSD", "TIPO DE ENERGÍA", "TIPO DE ENERGIA"]) !== -1;
    if (tieneId && (tieneDatos || nombreHoja === "Bolsa")) return { fila: r, headers: h };
  }
  return { fila: 0, headers: raw.length ? raw[0].map(normalizarHeaderModulo9) : [] };
}

function modulo9DiagnosticoItem(subcategoria, diagnostico, descripcion, equipos) {
  var texto = normalizarTexto([diagnostico, descripcion, subcategoria].join(" "));
  if (/FALLA (DE )?ENERGIA/.test(texto)) return "FALLA DE ENERGÍA";
  if (/ADECUACIONES LOCATIVAS/.test(texto)) return "ADECUACIONES";
  if (/REUBICACION/.test(texto)) return "REUBICACIÓN AP INTERIOR";
  if (/SIN ACCESO A INTERNET/.test(texto)) return "SIN ACCESO A INTERNET";
  if (/SIN TRAFICO DE INTERNET/.test(texto)) return "SIN TRÁFICO DE INTERNET";
  if (/RENUNCIA/.test(texto) || /RETIRO CENTRO DIGITAL/.test(texto)) return "RENUNCIA DEL BENEFICIO";
  if (/HURTO/.test(texto)) {
    var equipoHurto = (equipos || []).filter(function(e) { return e !== "CGS" && e !== "SIN FILTRADO"; });
    return equipoHurto.length ? "HURTO DE " + equipoHurto.join(", ") : "HURTO DE COMPONENTE";
  }
  if (/FALLA/.test(texto)) return "FALLA DE EQUIPO / SERVICIO";
  var sub = String(subcategoria || "").trim().replace(/^CD[- ]*/i, "");
  return sub || "SIN DIAGNÓSTICO IDENTIFICADO";
}

function modulo9ImpactoServicio(diagnostico, descripcion, subcategoria, prioridad) {
  var texto = normalizarTexto([diagnostico, descripcion, subcategoria].join(" "));
  if (/SIN AFECTACION( DEL)? SERVICIO|NO AFECTA( LA FUNCIONALIDAD DEL)? SITIO|SIN AFECTAR( EL)? SERVICIO/.test(texto)) return "SIN AFECTACIÓN DEL SERVICIO";
  if (/SIN ACCESO A INTERNET|SIN TRAFICO DE INTERNET|SERVICIO CAIDO|SITIO CAIDO|AFECTA( EL)? SERVICIO|AFECTACION DEL SERVICIO/.test(texto)) return "SERVICIO AFECTADO";
  if (modulo9TieneDiagnosticoSitio(subcategoria, prioridad)) return "P1/P2: VALIDAR AFECTACIÓN CON LA DESCRIPCIÓN";
  return "SIN AFECTACIÓN IDENTIFICADA";
}

function modulo9EsPrioridad1(prioridad) {
  return /(^|[^A-Z0-9])P?1([^A-Z0-9]|$)/.test(normalizarTexto(prioridad));
}

function modulo9EsCgs(subcategoria) {
  return SUBCATEGORIAS_CGS_MODULO9.indexOf(normalizarTexto(subcategoria)) !== -1;
}

function modulo9EquipoFisico(subcategoria, diagnostico, descripcion, energia) {
  var sub = normalizarTexto(subcategoria);
  var comentarios = String(diagnostico || "");
  // Estas subcategorías expresan una causa/gestión y no un repuesto de bodega.
  if (/CD-DANO SUMINISTRO ENERGIA (INSTITUCION|CENTRO POBLADO)/.test(sub) ||
      sub === "CD-ADECUACIONES LOCATIVAS" ||
      sub.indexOf("CD-SOLICITUD RETIRO CENTRO DIGITAL") === 0 ||
      sub.indexOf("CD-SOLICITUD DE REUBICACION CENTRO DIGITAL") === 0 ||
      sub === "CD-DAÑO PORTAL CAUTIVO" || sub === "CD-DANO PORTAL CAUTIVO" ||
      sub === "CD-BAJA VELOCIDAD DE NAVEGACION" ||
      sub === "CD-SIN ACCESO A INTERNET" ||
      sub === "CD-SOLICITUD FILTRADO DE CONTENIDO URL ESPECIFICO") return [];

  var esSolarSuministro = sub.indexOf("CD-DANO SUMINISTRO ENERGIA SOLUCION SOLAR") === 0;
  var esHurtoComponente = sub.indexOf("CD-HURTO COMPONENTE KIT ELECTRICO") === 0;
  var esDanoComponente = sub.indexOf("CD-DANO COMPONENTE KIT ELECTRICO") === 0;
  var esPreventivo = sub.indexOf("CD-MANTENIMIENTO PREVENTIVO CENTRO DIGITAL") === 0;
  var permiteBuscarEnComentarios = esSolarSuministro || esHurtoComponente || esDanoComponente || esPreventivo;
  // Solo las subcategorías abiertas/genéricas leen el diagnóstico MDA.
  // En las demás, la homologación se deriva exclusivamente de la subcategoría.
  var detectados = permiteBuscarEnComentarios
    ? homologarEquiposDesdeTexto(comentarios, "", energia)
    : homologarEquiposDesdeTexto("", sub, energia);
  detectados = detectados.filter(function(item) { return item !== "CGS" && item !== "SIN FILTRADO"; });
  if (normalizarTexto(permiteBuscarEnComentarios ? comentarios : sub).indexOf("MIKROTIK") !== -1) {
    detectados = detectados.map(function(item) { return item === "ROUTER" ? "MIKROTIK" : item; });
  }
  // Si el comentario no identifica una pieza concreta, la solicitud sigue
  // siendo un requerimiento de reparación de la solución solar.
  if (esSolarSuministro && detectados.length === 0) return ["SOLUCIÓN SOLAR"];
  return detectados.filter(function(item, idx) { return detectados.indexOf(item) === idx; });
}

function modulo9CausaPqrsd(subcategoria, diagnostico, descripcion, equipos) {
  var sub = normalizarTexto(subcategoria);
  var texto = normalizarTexto([subcategoria, diagnostico, descripcion].join(" "));
  if (/CD-DANO SUMINISTRO ENERGIA (INSTITUCION|CENTRO POBLADO)/.test(sub)) return "FALLA ENERGÍA ELÉCTRICA";
  if (/FALLA (DE )?ENERGIA/.test(texto) && texto.indexOf("SOLAR") !== -1 && (!equipos || equipos.length === 0)) return "FALLA ENERGÍA SOLAR";
  if (/FALLA (DE )?ENERGIA/.test(texto) && (!equipos || equipos.length === 0)) return "FALLA ENERGÍA ELÉCTRICA";
  if (sub.indexOf("CD-SOLICITUD RETIRO CENTRO DIGITAL") === 0 || sub.indexOf("RENUNCIA BENEFICIO") !== -1) return "RETIRO CD";
  if (sub === "CD-ADECUACIONES LOCATIVAS") return "ADECUACIONES";
  if (sub.indexOf("CD-SOLICITUD DE REUBICACION CENTRO DIGITAL") === 0 || sub.indexOf("CD-SOLICITUD REUBICACION AP INTERIOR") === 0) return "REUBICACIÓN";
  if (sub.indexOf("CD-BAJA VELOCIDAD DE NAVEGACION") === 0) return "SIN DIAGNÓSTICO";
  if (sub === "CD-SIN ACCESO A INTERNET" || modulo9EsCgs(sub)) return "SIN DIAGNÓSTICO";
  if (sub === "CD-SOLICITUD FILTRADO DE CONTENIDO URL ESPECIFICO") return "SIN FILTRADO";
  return "";
}

function modulo9EquipoCritico(equipo) {
  var lista = ["MODEM", "MODEM SES", "AP INTERNO", "AP EXTERNO", "MIKROTIK", "MIKROTIK 750", "MIKROTIK 960", "ROUTER", "ODU", "SWITCH", "POE", "INYECTOR POE", "FORTINET", "BATERIAS", "BATERIAS SOLAR", "UPS", "INVERSOR", "CONTROLADOR", "PANEL SOLAR", "GABINETE INTERCONECTADO", "GABINETE SOLAR", "DPS", "FUENTE DE PODER", "CABLE DE PODER", "RADIO", "CONVERSOR DE MEDIOS"];
  return lista.indexOf(normalizarTexto(equipo)) !== -1;
}

function modulo9CausaSitio(registros) {
  var tieneDiagnosticoSolar = registros.some(function(r) {
    return normalizarTexto(r.subcategoria).indexOf("CD-DANO SUMINISTRO ENERGIA SOLUCION SOLAR") === 0;
  });
  var tieneAfectacion = registros.some(function(r) {
    var sub = normalizarTexto(r.subcategoria);
    return modulo9EsPrioridad1(r.prioridad) || modulo9EsCgs(r.subcategoria) || sub === "CD-SIN ACCESO A INTERNET" || sub.indexOf("CD-BAJA VELOCIDAD DE NAVEGACION") === 0;
  });
  var tieneEquipoCriticoConAfectacion = registros.some(function(r) {
    var comentarios = normalizarTexto([r.diagnostico, r.descripcion].join(" "));
    if (/SIN AFECTACION( DEL)? SERVICIO|NO AFECTA( LA FUNCIONALIDAD DEL)? SITIO|SIN AFECTAR( EL)? SERVICIO/.test(comentarios)) return false;
    return (r.equipos || []).some(modulo9EquipoCritico);
  });
  var causas = registros.map(function(r) { return modulo9CausaPqrsd(r.subcategoria, r.diagnostico, r.descripcion, r.equipos); }).filter(Boolean);
  // Estas causas operativas prevalecen sobre el estado de afectación del sitio.
  var tieneCausaAdministrativaEnergia = causas.some(function(c) {
    return ["FALLA ENERGÍA ELÉCTRICA", "FALLA ENERGÍA SOLAR", "RETIRO CD", "ADECUACIONES", "REUBICACIÓN"].indexOf(c) !== -1;
  });
  if (tieneCausaAdministrativaEnergia) return "CON DIAGNÓSTICO (ADMINISTRATIVO / ENERGÍA)";
  if (tieneDiagnosticoSolar) return "CON DIAGNÓSTICO (EQUIPO)";
  if (!tieneAfectacion) return "SIN AFECTACIÓN";
  if (tieneEquipoCriticoConAfectacion) return "CON DIAGNÓSTICO (EQUIPO)";
  return "SIN DIAGNÓSTICO";
}

function obtenerHomologacionEquipos(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, error: "SESION_EXPIRADA" };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hb = ss.getSheetByName("Base Abiertos");
  if (!hb) return { exito: false, error: "No se encontró la hoja Base Abiertos." };
  var raw = hb.getDataRange().getValues();
  if (raw.length <= 1) return { exito: true, filas: [], catalogo: CATALOGO_EQUIPOS_HOMOLOGACION, noHomologados: [] };
  var headerInfo = modulo9DetectarFilaEncabezados(raw, "Base Abiertos");
  var headerRow = headerInfo.fila;
  var h = headerInfo.headers;
  var iId = indiceHeaderModulo9(h, ["ID BENEFICIARIO", "ID BENEFICIARIO SITIO", "ID SITIO", "ID"]);
  var iDpto = indiceHeaderModulo9(h, ["DEPARTAMENTO", "DPTO"]);
  var iMpio = indiceHeaderModulo9(h, ["MUNICIPIO", "MUNICIPIO ANM"]);
  var iPrio = indiceHeaderModulo9(h, ["TIPO DE AFECTACIÓN", "TIPO DE AFECTACION", "PRIORIDAD"]);
  var iSub = indiceHeaderModulo9(h, ["SUBCATEGORÍA", "SUBCATEGORIA", "SUBCATEGORIA PQRSD"]);
  var iDiag = indiceHeaderModulo9(h, ["DIAGNÓSTICO MDA", "DIAGNOSTICO MDA", "DIAGNOSTICO", "COMENTARIOS MDA"]);
  var iDesc = indiceHeaderModulo9(h, ["DESCRIPCIÓN PQRSD", "DESCRIPCION PQRSD"]);
  var iEnergia = indiceHeaderModulo9(h, ["TIPO DE ENERGÍA", "TIPO DE ENERGIA"]);
  var iPqrs = indiceHeaderModulo9(h, ["PQRS", "PQRSD", "ID PQRSD"]);
  var bolsa = {};
  var hBolsa = ss.getSheetByName("Bolsa");
  if (hBolsa) {
    var b = hBolsa.getDataRange().getValues();
    if (b.length > 1) {
      var infoHeaderBolsa = modulo9DetectarFilaEncabezados(b, "Bolsa");
      var bHeaderRow = infoHeaderBolsa.fila;
      var bh = infoHeaderBolsa.headers;
      var bi = indiceHeaderModulo9(bh, ["ID BENEFICIARIO", "ID BENEFICIARIO SITIO", "ID SITIO", "ID"]);
      var be = indiceHeaderModulo9(bh, ["TIPO DE ENERGÍA", "TIPO DE ENERGIA"]);
      var bd = indiceHeaderModulo9(bh, ["DEPARTAMENTO", "DPTO"]);
      var bm = indiceHeaderModulo9(bh, ["MUNICIPIO", "MUNICIPIO ANM"]);
      if (bi !== -1) for (var br = bHeaderRow + 1; br < b.length; br++) {
        var bid = normalizarIdCruceDaily(b[br][bi]);
        if (bid) bolsa[bid] = { energia: be !== -1 ? String(b[br][be] || "").trim() : "", dpto: bd !== -1 ? String(b[br][bd] || "").trim() : "", mpio: bm !== -1 ? String(b[br][bm] || "").trim() : "" };
      }
    }
  }
  if (iId === -1) return { exito: false, error: "No se encontró una columna de ID en Base Abiertos." };

  var filas = [], registrosPorId = {};
  for (var r = headerRow + 1; r < raw.length; r++) {
    var fila = raw[r];
    if (!fila.some(function(v) { return String(v || "").trim() !== ""; })) continue;
    var id = normalizarIdCruceDaily(fila[iId]);
    if (!id) continue;
    var dptoRaw = iDpto !== -1 ? String(fila[iDpto] || "").trim() : "";
    var dpto = normalizarTexto(dptoRaw || (bolsa[id] && bolsa[id].dpto) || "");
    var aliado = MAPA_DPTO_ALIADO[dpto] || "SIN_ASIGNAR";
    if (!esVistaGlobalRol(sesion.rol) && aliado !== sesion.aliado) continue;
    var energia = iEnergia !== -1 ? String(fila[iEnergia] || "").trim() : "";
    var datosBolsa = bolsa[id] || {};
    if (!energia) energia = datosBolsa.energia || "";
    var sub = iSub !== -1 ? String(fila[iSub] || "").trim() : "";
    var diag = iDiag !== -1 ? String(fila[iDiag] || "").trim() : "";
    var desc = iDesc !== -1 ? String(fila[iDesc] || "").trim() : "";
    var prioridad = iPrio !== -1 ? String(fila[iPrio] || "").trim() : "";
    var equipos = modulo9EquipoFisico(sub, diag, desc, energia);
    var registro = {
      id: id,
      prioridad: prioridad,
      subcategoria: sub,
      diagnostico: diag,
      descripcion: desc,
      energia: energia,
      equipos: equipos,
      causaPqrsd: modulo9CausaPqrsd(sub, diag, desc, equipos),
      departamento: dpto,
      aliado: aliado,
      pqrsd: iPqrs !== -1 ? String(fila[iPqrs] || "").trim() : ""
    };
    if (!registrosPorId[id]) registrosPorId[id] = [];
    registrosPorId[id].push(registro);
    filas.push(registro);
  }

  // La causa se decide una vez por sitio usando todas sus PQRSD abiertas.
  var causaPorId = {};
  Object.keys(registrosPorId).forEach(function(id) {
    causaPorId[id] = modulo9CausaSitio(registrosPorId[id]);
  });
  var salida = filas.map(function(r) {
    return {
      "ID BENEFICIARIO": r.id,
      "PRIORIDAD": r.prioridad,
      "DEPARTAMENTO": r.departamento,
      "SUBCATEGORÍA": r.subcategoria,
      "EQUIPO REQUERIDO": r.equipos.length ? r.equipos.join(", ") : "",
      "CAUSA DEL SITIO": causaPorId[r.id] || "SIN AFECTACIÓN",
      "_aliado": r.aliado,
      "_PQRSD": r.pqrsd
    };
  });
  return { exito: true, filas: salida, catalogo: CATALOGO_EQUIPOS_HOMOLOGACION };
}

function obtenerAlertaP1Aps3(token) {
  var sesion = validarSesionToken(token);
  if (!sesion.valido) return { exito: false, error: "SESION_EXPIRADA" };
  return { exito: true, filas: obtenerFilasP1Aps3(SpreadsheetApp.getActiveSpreadsheet(), sesion) };
}
