// =====================================================================
// BACKEND COMPLETO - CRM SEGUIMIENTO ESTUDIANTES (ENVÍO MASIVO SECCIONADO)
// =====================================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CRM Seguimiento Estudiantes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, shrink-to-fit=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function autorizarAplicacion(){
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var nombre=ss ? ss.getName() : '';
  var raiz=DriveApp.getRootFolder().getName();
  return {ok:true,hoja:nombre,drive:raiz};
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('CRM Estudiantes').addItem('Abrir Panel', 'abrirPanel').addItem('Integrar periodos (primera vez)', 'migrarSistemaIntegradoCRM').addToUi();
}

function abrirPanel() {
  var html = HtmlService.createHtmlOutputFromFile('Index').setWidth(1100).setHeight(750);
  SpreadsheetApp.getUi().showModalDialog(html, 'Gestión de Estudiantes');
}


// --- CÓDIGO CORTO ÚNICO POR ESTUDIANTE ---
function columnaCodigoEstudianteDatos_(datos, crearSiFalta) {
  datos = datos || [];
  var headers = datos[0] || [];
  var idx = headers.findIndex(function(v){
    var h = String(v || '').trim().toLowerCase()
      .normalize('NFD').replace(/[\u0300-\u036f]/g,'');
    return h === 'codigo estudiante' || h === 'codigo del estudiante';
  });
  if (idx >= 0 || !crearSiFalta) return idx;
  var sh = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');
  if (!sh) throw new Error("No se encontró la hoja 'datos'.");
  idx = Math.max(sh.getLastColumn(), headers.length);
  sh.getRange(1, idx + 1).setValue('Código estudiante');
  return idx;
}

function generarCodigoEstudianteDisponible_(usados) {
  for (var intento = 0; intento < 100; intento++) {
    var codigo = String(Math.floor(1000 + Math.random() * 9000));
    if (!usados[codigo]) { usados[codigo] = true; return codigo; }
  }
  for(var n=Number(usados.__siguiente||1);n<10000000;n++){var codigo='E'+String(n).padStart(7,'0');if(!usados[codigo]){usados[codigo]=true;usados.__siguiente=n+1;return codigo;}}throw new Error('No hay códigos disponibles.');
}

function asegurarCodigosEstudiantes_() {
  var lock = crmBloqueo_();
  lock.waitLock(30000);
  try {
    var sh = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');
    if (!sh) throw new Error("No se encontró la hoja 'datos'.");
    var data = sh.getDataRange().getValues();
    if (!data.length) return -1;
    var col = columnaCodigoEstudianteDatos_(data, true);
    var usados = Object.create(null), salida = [], cambio = false;
    for (var i = 1; i < data.length; i++) {
      var tieneEstudiante = String(data[i][0] || '').trim() || String(data[i][1] || '').trim();
      var actual = String(data[i][col] || '').trim();
      if (!tieneEstudiante) { salida.push(['']); continue; }
      var valido = /^[A-Z0-9]{4,20}$/.test(actual) && !usados[actual];
      if (valido) {
        usados[actual] = true;
        salida.push([actual]);
      } else {
        var nuevo = generarCodigoEstudianteDisponible_(usados);
        salida.push([nuevo]);
        cambio = true;
      }
    }
    if (salida.length && cambio) sh.getRange(2, col + 1, salida.length, 1).setValues(salida);
    return col;
  } finally { lock.releaseLock(); }
}

function codigoEstudiantePorDocumento_(documento) {
  var sh = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');
  var data = sh.getDataRange().getValues();
  var col = columnaCodigoEstudianteDatos_(data, false);
  var doc = String(documento || '').trim();
  for (var i=1;i<data.length;i++) if(String(data[i][0] || '').trim()===doc) return String(data[i][col] || '').trim();
  return '';
}

function referenciaEstudianteTexto_(codigo) {
  codigo = String(codigo || '').trim();
  return /^[A-Z0-9]{4,20}$/.test(codigo) ? 'Ref. estudiante: ' + codigo : '';
}

// --- BÚSQUEDA Y LISTAS ---
function marcaTiempoSeguimiento_(fila, indiceFila) {
  var v = fila && fila[24];
  if (v instanceof Date && !isNaN(v.getTime())) return v.getTime();

  v = fila && fila[3];
  if (v instanceof Date && !isNaN(v.getTime())) return v.getTime();

  var fecha = String((fila && fila[1]) || '').trim();
  var hora = String((fila && fila[2]) || '').trim();
  var m = fecha.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) {
    var h = hora.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
    var d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]),
                     h ? Number(h[1]) : 0, h ? Number(h[2]) : 0, h && h[3] ? Number(h[3]) : 0);
    if (!isNaN(d.getTime())) return d.getTime();
  }

  // Último recurso: el orden físico de la hoja.
  return Number(indiceFila || 0);
}

function ultimosSeguimientosPorDocumento_(dataSeg) {
  var mapa = {};
  (dataSeg || []).forEach(function(fila, i) {
    if (i === 0) return;
    var doc = String(fila[4] || '').trim();
    if (!doc) return;
    var ts = marcaTiempoSeguimiento_(fila, i);
    var actual = mapa[doc];
    if (!actual || ts > actual.ts || (ts === actual.ts && i > actual.indice)) {
      mapa[doc] = {
        ts: ts,
        indice: i,
        resultado: String(fila[15] || '').trim(),
        estado: String(fila[16] || '').trim(),
        observaciones: String(fila[17] || '').trim(),
        numSeg: String(fila[8] || '').trim(),
        fecha: fila[1],
        hora: fila[2]
      };
    }
  });
  return mapa;
}


function seguimientosPorNumeroDocumento_(dataSeg) {
  var mapa = {};
  (dataSeg || []).forEach(function(fila, i) {
    if (i === 0) return;
    var doc = String(fila[4] || '').trim();
    var num = String(fila[8] || '').trim();
    if (!doc || ['1','2','3'].indexOf(num) === -1) return;

    if (!mapa[doc]) mapa[doc] = {};
    var ts = marcaTiempoSeguimiento_(fila, i);
    var actual = mapa[doc][num];

    // Si hubiera más de una fila antigua para el mismo seguimiento,
    // usamos la más reciente SOLO para consolidar ese número.
    if (!actual || ts > actual.ts || (ts === actual.ts && i > actual.indice)) {
      mapa[doc][num] = {
        ts: ts,
        indice: i,
        filaHoja: i + 1,
        idSeg: String(fila[0] || '').trim(),
        resultado: String(fila[15] || '').trim(),
        estado: String(fila[16] || '').trim(),
        observaciones: String(fila[17] || '').trim(),
        respondio: String(fila[14] || '').trim(),
        numSeg: num,
        fecha: fila[1],
        hora: fila[2]
      };
    }
  });
  return mapa;
}

function resultadoFinalSeguimientos_(porNumero, respaldo) {
  porNumero = porNumero || {};
  respaldo = respaldo || {};

  var valores = [];
  ['1','2','3'].forEach(function(num) {
    var r = porNumero[num] ? String(porNumero[num].resultado || porNumero[num].estado || '').trim()
                           : String(respaldo['res'+num] || '').trim();
    valores.push({num:num, resultado:r});
  });

  // Matriculado es un resultado final: si ocurrió en cualquier seguimiento, prevalece.
  for (var i=0;i<valores.length;i++) {
    if (normalizarTexto_(valores[i].resultado) === 'matriculado') {
      return {resultado:'Matriculado', numSeg:valores[i].num,
              observaciones: porNumero[valores[i].num] ? porNumero[valores[i].num].observaciones : String(respaldo['obs'+valores[i].num] || '')};
    }
  }

  // Si no está matriculado, prevalece el seguimiento de mayor número que tenga resultado.
  for (var n=3;n>=1;n--) {
    var item=valores[n-1];
    if (String(item.resultado || '').trim()) {
      return {resultado:item.resultado, numSeg:String(n),
              observaciones: porNumero[String(n)] ? porNumero[String(n)].observaciones : String(respaldo['obs'+n] || '')};
    }
  }

  return {resultado:'', numSeg:'', observaciones:''};
}

function buscarEstudiante(criterioBusqueda) {
  // Los códigos ya existentes se leen directamente. Solo se completa el catálogo
  // una vez por hora, evitando bloquear cada búsqueda.
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = hojaCrm_(ss,'datos');
  var sheetResp = hojaCrm_(ss,'RESPONSABLES');
  var sheetSeg = hojaCrm_(ss,'SEGUIMIENTOS');
  if(!sheet) throw new Error("No se encontró la hoja 'datos'.");

  var responsablesMap = {};
  if (sheetResp) {
    var dataResp = sheetResp.getDataRange().getValues();
    for (var r = 1; r < dataResp.length; r++) {
      var idResp = String(dataResp[r][0]).trim();
      var nombreResp = String(dataResp[r][1]).trim();
      var cargoResp = String(dataResp[r][2]).trim();
      if(idResp) {
        var fichaResp = { id: idResp, nombre: nombreResp, cargo: cargoResp };
        responsablesMap[idResp] = fichaResp;
        if(nombreResp) responsablesMap[normalizarNombreResponsable_(nombreResp)] = fichaResp;
      }
    }
  }

  var data = sheet.getDataRange().getValues();
  var segPorNumero = seguimientosPorNumeroDocumento_(sheetSeg ? sheetSeg.getDataRange().getValues() : []);
  var colCodigo = columnaCodigoEstudianteDatos_(data, false);
  var criterio = String(criterioBusqueda).toLowerCase().trim();
  var filaCoincidente = -1;

  // Un código exacto de 4 dígitos tiene prioridad sobre coincidencias parciales de documento.
  if (colCodigo >= 0) {
    for (var c = 1; c < data.length; c++) {
      if (String(data[c][colCodigo] || '').trim() === criterio) { filaCoincidente = c; break; }
    }
  }
  if (filaCoincidente < 0) {
    for (var b = 1; b < data.length; b++) {
      var docB = String(data[b][0]).toLowerCase().trim();
      var nombreB = String(data[b][1]).toLowerCase().trim();
      if (docB === criterio || docB.includes(criterio) || nombreB.includes(criterio)) { filaCoincidente = b; break; }
    }
  }

  for (var i = 1; i < data.length; i++) {
    if (i === filaCoincidente) {
      var responsableDatos = String(data[i][columnaResponsableDatos_(data)] || "").trim();
      var infoResp = responsablesMap[responsableDatos] || responsablesMap[normalizarNombreResponsable_(responsableDatos)] || { id: responsableDatos, nombre: responsableDatos, cargo: "" };

      var o1 = data[i].length > 11 ? data[i][11] : "";
      var o2 = data[i].length > 12 ? data[i][12] : "";
      var o3 = data[i].length > 13 ? data[i][13] : "";
      var r1 = data[i].length > 14 ? data[i][14] : "";
      var r2 = data[i].length > 15 ? data[i][15] : "";
      var r3 = data[i].length > 16 ? data[i][16] : "";

      return {
        documento: data[i][0],
        codigoEstudiante: colCodigo >= 0 ? String(data[i][colCodigo] || '').trim() : '',
        nombre: data[i][1],
        zona: data[i][2],
        cead: data[i][3],
        escuela: data[i][4],
        programa: data[i][5],
        correo1: data[i][6],
        correo2: data[i][7],
        celular2: data[i][8],
        celular1: data[i][9],
        idResponsable: infoResp.id || responsableDatos,
        responsable: infoResp.nombre,
        cargoResponsable: infoResp.cargo,
        obs1: o1, obs2: o2, obs3: o3,
        res1: r1, res2: r2, res3: r3,
        resultadoActual: resultadoFinalSeguimientos_(segPorNumero[String(data[i][0]).trim()] || {}, {res1:r1,res2:r2,res3:r3,obs1:o1,obs2:o2,obs3:o3}).resultado,
        seguimientoActual: resultadoFinalSeguimientos_(segPorNumero[String(data[i][0]).trim()] || {}, {res1:r1,res2:r2,res3:r3,obs1:o1,obs2:o2,obs3:o3}).numSeg,
        conclusionActual: resultadoFinalSeguimientos_(segPorNumero[String(data[i][0]).trim()] || {}, {res1:r1,res2:r2,res3:r3,obs1:o1,obs2:o2,obs3:o3}).observaciones
      };
    }
  }
  throw new Error("Estudiante no encontrado con el criterio indicado.");
}


function cacheDashboardKey_(tipoFiltro, responsableFiltro) {
  var raw = String(tipoFiltro || 'Todos') + '|' + String(responsableFiltro || 'Todos');
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw);
  return 'dash_catalogo_v5_' + digest.map(function(b){ var v=(b<0?b+256:b).toString(16); return v.length===1?'0'+v:v; }).join('');
}



function versionCacheLecturas_() {
  return (CRM_PERIODO_||CRM_BASE_)+'_herencia_v4_'+crmVersionGlobal_();
}


// Migra físicamente los resultados antiguos al catálogo depurado.
// Es idempotente: puede ejecutarse varias veces sin dañar los registros.
function migrarResultadosCatalogoDepurado_() {
  var props=PropertiesService.getScriptProperties();
  var version='CATALOGO_RESULTADOS_DEPURADO_V4';
  if(props.getProperty(version)==='OK') return {ok:true,yaMigrado:true,cambios:0};

  var lock=crmBloqueo_();
  lock.waitLock(30000);
  try {
    if(props.getProperty(version)==='OK') return {ok:true,yaMigrado:true,cambios:0};

    var ss=SpreadsheetApp.getActiveSpreadsheet();
    var cambios=0;

    function nuevoResultado_(valor){
      var n=normalizarTexto_(valor);
      if(n==='interesado en matricularse' || n==='interesado' ||
         n==='pendiente por completar' || n==='pendiente de matricula' ||
         n==='tiene algun pendiente') return 'Tiene algún pendiente';
      if(n==='matricula en otro periodo' || n==='matricula otro periodo' ||
         n==='matriculara en otro periodo') return 'Matriculará en otro periodo';
      if(n==='numero incorrecto' || n==='no tiene whatsapp' || n==='sin whatsapp' ||
         n==='correo incorrecto' || n==='email incorrecto' ||
         n==='datos de contacto incorrecto') return 'Datos de contacto incorrecto';
      return normalizarResultadoGestion_(valor);
    }

    var shS=hojaCrm_(ss,'SEGUIMIENTOS');
    if(shS && shS.getLastRow()>1){
      var rgS=shS.getDataRange(), dS=rgS.getValues();
      for(var i=1;i<dS.length;i++){
        var r=nuevoResultado_(dS[i][15]);
        var e=nuevoResultado_(dS[i][16]);
        if(String(dS[i][15] || '').trim()!==r){ dS[i][15]=r; cambios++; }
        if(String(dS[i][16] || '').trim()!==e){ dS[i][16]=e; cambios++; }

        var rel=relacionResultadoGestion_(r,dS[i][14]);
        if(String(dS[i][14] || '').trim()!==rel.respondio){ dS[i][14]=rel.respondio; cambios++; }
      }
      rgS.setValues(dS);
    }

    var shD=hojaCrm_(ss,'datos');
    if(shD && shD.getLastRow()>1){
      var rgD=shD.getDataRange(), dD=rgD.getValues();
      for(var j=1;j<dD.length;j++){
        for(var c=14;c<=16;c++){
          if(c>=dD[j].length) continue;
          var viejo=String(dD[j][c] || '').trim();
          if(!viejo) continue;
          var nuevo=nuevoResultado_(viejo);
          if(viejo!==nuevo){ dD[j][c]=nuevo; cambios++; }
        }
      }
      rgD.setValues(dD);
    }

    props.setProperty(version,'OK');
    invalidarCacheLecturas_();
    SpreadsheetApp.flush();
    return {ok:true,yaMigrado:false,cambios:cambios};
  } finally {
    lock.releaseLock();
  }
}

// Función pública por si deseas ejecutar la migración manualmente desde Apps Script.
function migrarResultadosCatalogoDepurado() {
  PropertiesService.getScriptProperties().deleteProperty('CATALOGO_RESULTADOS_DEPURADO_V4');
  return migrarResultadosCatalogoDepurado_();
}


function ejecutarMantenimientoAdministrativo(){
  var salida={};
  salida.responsables=sincronizarResponsablesDesdeDatos();
  salida.codigos=asegurarCodigosEstudiantes_();
  salida.migracion=migrarResultadosCatalogoDepurado_();
  salida.evidencias=habilitarAccesoEvidenciasExistentes(500);
  invalidarCacheLecturas_();
  return salida;
}

function mantenimientoInterno_(){
  var cache=CacheService.getScriptCache();
  if(cache.get('mantenimiento_interno_ok')) return;
  try{
    // Procesa pocos archivos por ejecución para no volver lenta la interfaz.
    var r=habilitarAccesoEvidenciasExistentes(25);
    if(r && r.errores===0 && r.revisados<25){
      cache.put('mantenimiento_interno_ok','1',21600);
    }else{
      cache.put('mantenimiento_interno_ok','1',900);
    }
  }catch(e){
    registrarErrorSistema_('Mantenimiento interno',e,{});
    try{cache.put('mantenimiento_interno_ok','1',900);}catch(x){}
  }
}

function obtenerDashboardYFiltro(tipoFiltro, responsableFiltro) {
  var cache = CacheService.getScriptCache();
  var cacheKey = cacheDashboardKey_(tipoFiltro, responsableFiltro) + '_' + versionCacheLecturas_();

  // Ruta rápida: no ejecutar mantenimiento ni escrituras antes de consultar el caché.
  var cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetDatos = hojaCrm_(ss,'datos');
  var sheetSeg = hojaCrm_(ss,'SEGUIMIENTOS');
  var sheetResp = hojaCrm_(ss,'RESPONSABLES');
  if(!sheetDatos) throw new Error("No se encontró la hoja 'datos'.");

  var responsablesMap = {};
  var responsablesCacheKey='resp_map_'+versionCacheLecturas_();
  var responsablesCached=cache.get(responsablesCacheKey);
  if(responsablesCached){
    try{responsablesMap=JSON.parse(responsablesCached)||{};}catch(e){responsablesMap={};}
  }
  if(!Object.keys(responsablesMap).length && sheetResp){
    var dataResp = sheetResp.getDataRange().getValues();
    for (var r = 1; r < dataResp.length; r++) {
      var idR = String(dataResp[r][0]).trim();
      var nomR = String(dataResp[r][1]).trim();
      var carR = String(dataResp[r][2]).trim();
      if(idR) {
        var etiquetaR = nomR + (carR ? " - " + carR : "");
        responsablesMap[idR] = etiquetaR;
        if(nomR) responsablesMap[nomR] = etiquetaR;
      }
    }
    try{cache.put(responsablesCacheKey,JSON.stringify(responsablesMap),600);}catch(e){}
  }

  var data = sheetDatos.getDataRange().getValues();
  var colCodigoEstudiante = columnaCodigoEstudianteDatos_(data, false);
  var colResponsable = columnaResponsableDatos_(data);
  var dataSeg = sheetSeg ? sheetSeg.getDataRange().getValues() : [];
  var segPorNumero = seguimientosPorNumeroDocumento_(dataSeg);

  var stats = {
    totales: 0,
    gestionados: 0,
    pendientes: 0,
    matriculados: 0,
    noMatriculados: 0,
    noContactar: 0,
    noMatriculaSemestre: 0,
    contactado: 0,
    sinRespuesta: 0,
    generoFactura: 0,
    tienePendiente: 0,
    matricularaOtroPeriodo: 0,
    datosContactoIncorrecto: 0,
    terminoPlanEstudios: 0,
    pendienteOpcionGrado: 0,
    requiereAcompanamiento: 0
  };
  var lista = [];
  var responsablesSet = new Set();

  for (var i = 1; i < data.length; i++) {
    var doc = String(data[i][0]).trim();
    if(!doc || doc === "de") continue;

    var nombre = data[i][1], prog = data[i][5];
    var idResp = String(data[i][colResponsable] || "").trim();
    var respTexto = responsablesMap[idResp] || idResp;

    var s1 = data[i].length > 11 ? data[i][11] : "";
    var s2 = data[i].length > 12 ? data[i][12] : "";
    var s3 = data[i].length > 13 ? data[i][13] : "";
    var r1 = data[i].length > 14 ? data[i][14] : "";
    var r2 = data[i].length > 15 ? data[i][15] : "";
    var r3 = data[i].length > 16 ? data[i][16] : "";

    if(respTexto) responsablesSet.add(respTexto);

    var porNumero = segPorNumero[doc] || {};
    var finalSeg = resultadoFinalSeguimientos_(porNumero, {res1:r1,res2:r2,res3:r3,obs1:s1,obs2:s2,obs3:s3});
    finalSeg=crmResultadoVisible_(doc,finalSeg);
    var resultadoUltimo = String(finalSeg.resultado || '').trim();
    var estadoFinal = resultadoUltimo;

    var gestionado = Boolean(resultadoUltimo) || Boolean(porNumero['1'] || porNumero['2'] || porNumero['3']) ||
                     (s1 && s1!=="N/A") || (s2 && s2!=="N/A") || (s3 && s3!=="N/A");

    estadoFinal = normalizarResultadoGestion_(estadoFinal);
    var estadoGral = estadoFinal || (gestionado ? "Contactado" : "Pendiente de contacto");

    if(!coincideFiltroResponsable_(idResp,responsableFiltro)) continue;

    stats.totales++;
    if (gestionado) {
      stats.gestionados++;
      if (estadoFinal === "Matriculado") {
        stats.matriculados++;
      } else {
        stats.noMatriculados++;
      }

      if (estadoFinal === "Terminó su plan de estudios") stats.terminoPlanEstudios++;
      if (estadoFinal === "Pendiente opción de grado") stats.pendienteOpcionGrado++;
      if (estadoFinal === "Requiere acompañamiento") stats.requiereAcompanamiento++;
      if (estadoFinal === "Contactado") stats.contactado++;
      else if (estadoFinal === "Sin respuesta") stats.sinRespuesta++;
      else if (estadoFinal === "Generó factura") stats.generoFactura++;
      else if (estadoFinal === "Tiene algún pendiente") stats.tienePendiente++;
      else if (estadoFinal === "Matriculará en otro periodo") stats.matricularaOtroPeriodo++;
      else if (estadoFinal === "No contactar") stats.noContactar++;
      else if (estadoFinal === "No va a matricular") stats.noMatriculaSemestre++;
      else if (estadoFinal === "Datos de contacto incorrecto") stats.datosContactoIncorrecto++;
    } else {
      stats.pendientes++;
    }

    var agregar = false;
    if (tipoFiltro === "Todos") agregar = true;
    else if ((tipoFiltro === "Contactados" || tipoFiltro === "Gestionados") && gestionado) agregar = true;
    else if (tipoFiltro === "Sin Gestionar" && !gestionado) agregar = true;
    else if (tipoFiltro === "Matriculados" && estadoFinal === "Matriculado") agregar = true;
    else if (tipoFiltro === "No Matriculados" && gestionado && estadoFinal !== "Matriculado") agregar = true;
    else if (tipoFiltro === "No contactar" && estadoFinal === "No contactar") agregar = true;
    else if (tipoFiltro === "No va a matricular" && estadoFinal === "No va a matricular") agregar = true;
    else if ([
      "Sin respuesta","Generó factura","Tiene algún pendiente",
      "Matriculará en otro periodo","Datos de contacto incorrecto","Terminó su plan de estudios","Pendiente opción de grado","Requiere acompañamiento"
    ].indexOf(tipoFiltro) >= 0 && estadoFinal === tipoFiltro) agregar = true;

    var resultadoActual = resultadoUltimo || estadoFinal || "";
    var seguimientoActual = finalSeg.numSeg || "";
    var conclusionActual = finalSeg.observaciones || "";

    if (agregar) {
      lista.push({
        documento: doc, codigoEstudiante: colCodigoEstudiante >= 0 ? String(data[i][colCodigoEstudiante] || '').trim() : '', nombre: nombre, programa: prog, responsable: respTexto, estadoGral: estadoGral,
        res1: r1, res2: r2, res3: r3,
        obs1: s1, obs2: s2, obs3: s3,
        resultadoHeredado:Boolean(finalSeg.heredado),periodoOrigenResultado:finalSeg.periodoOrigen||'',resultadoActual: resultadoActual, seguimientoActual: seguimientoActual, conclusionActual: conclusionActual,
        correo1: data[i][6], correo2: data[i][7]
      });
    }
  }

  var responsablesArray = Array.from(responsablesSet).sort();
  var respuesta = { estadisticas: stats, lista: lista, responsables: responsablesArray, opcionesResponsables: opcionesResponsablesDatos_(data,responsablesMap) };
  try { cache.put(cacheKey, JSON.stringify(respuesta), 300); } catch (e) {}
  return respuesta;
}

// Lista ligera para el selector de Gestión. Evita recalcular todo el dashboard.
function obtenerListaGestionRapida(responsableFiltro,filtroEstado) {
  if(filtroEstado&&filtroEstado!=='Todos')return {lista:obtenerDashboardYFiltro(filtroEstado,responsableFiltro).lista||[]};
  var cache=CacheService.getScriptCache();
  var key='gestion_lista_'+cacheDashboardKey_('gestion',responsableFiltro)+'_'+versionCacheLecturas_();
  var cached=cache.get(key);
  if(cached){try{return JSON.parse(cached);}catch(e){}}

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shD=hojaCrm_(ss,'datos'), shR=hojaCrm_(ss,'RESPONSABLES'), shS=hojaCrm_(ss,'SEGUIMIENTOS');
  if(!shD) throw new Error("No se encontró la hoja 'datos'.");

  var data=shD.getDataRange().getValues();
  var segPorNumero=seguimientosPorNumeroDocumento_(shS ? shS.getDataRange().getValues() : []);
  var colResp=columnaResponsableDatos_(data);
  var lista=[];

  for(var i=1;i<data.length;i++){
    var doc=String(data[i][0] || '').trim();
    if(!doc || doc==='de') continue;
    var raw=String(data[i][colResp] || '').trim();
    if(!coincideFiltroResponsable_(raw,responsableFiltro)) continue;

    var r1=String(data[i][14] || '').trim(), r2=String(data[i][15] || '').trim(), r3=String(data[i][16] || '').trim();
    var o1=String(data[i][11] || '').trim(), o2=String(data[i][12] || '').trim(), o3=String(data[i][13] || '').trim();
    var final=resultadoFinalSeguimientos_(segPorNumero[doc] || {}, {res1:r1,res2:r2,res3:r3,obs1:o1,obs2:o2,obs3:o3});
    final=crmResultadoVisible_(doc,final);
    var normal=normalizarTexto_(final.resultado);
    var estadoGral=normal==='matriculado'?'Matriculado':(normal==='no contactar'||normal==='no contactar mas'?'No contactar':(final.resultado?'Gestionado':'Sin Gestionar'));

    lista.push({documento:doc,nombre:String(data[i][1] || ''),estadoGral:estadoGral,resultadoActual:final.resultado});
  }

  var respuesta={lista:lista};
  try{cache.put(key,JSON.stringify(respuesta),300);}catch(e){}
  return respuesta;
}

// --- OBTENER LISTA DE ESTUDIANTES PARA ENVÍO MASIVO ---
function obtenerEstudiantesParaMasivo(responsableFiltro) {
  var res = obtenerDashboardYFiltro("Todos", responsableFiltro);
  return res.lista.filter(function(e) {
    if (![e.correo1,e.correo2].some(function(c){return c && String(c).includes("@");})) return false;
    e.resultadoActual = estadoActualMasivo_(e);
    return true;
  });
}

function firmaCorreoResponsable_(idONombre) {
  var ss=SpreadsheetApp.getActiveSpreadsheet(), sh=hojaCrm_(ss,'RESPONSABLES');
  var firma='', nombre=String(idONombre || '').trim(), rol='';
  if(sh){
    var d=sh.getDataRange().getValues();
    for(var i=1;i<d.length;i++){
      if(String(d[i][0] || '').trim()===nombre || normalizarNombreResponsable_(d[i][1])===normalizarNombreResponsable_(nombre)){
        nombre=String(d[i][1] || '').trim() || nombre;
        rol=String(d[i][2] || '').trim();
        firma=String(d[i][8] || '').trim();
        break;
      }
    }
  }
  nombre=nombre || 'Responsable';
  rol=rol || 'Docente';
  if(!firma) firma='Cordialmente,\n'+nombre+' - '+rol+' UDR El Bordo';
  return {firma:firma,nombre:nombre,rol:rol,automatica:!String(firma || '').trim()};
}

function revisarFirmasCorreoMasivo(responsables) {
  var lista=Array.from(new Set((responsables || []).map(function(x){return String(x || '').trim();}).filter(String)));
  return {firmas:lista.map(function(r){return firmaCorreoResponsable_(r);})};
}


// --- ENVÍO MASIVO POR LOTES (MÁX 40) Y REGISTRO EN SEGUIMIENTOS ---



// Identificador de auditoría sin requerir el scope userinfo.email.
// El CRM no necesita conocer el correo de la cuenta para guardar una gestión.
function usuarioRegistroSeguro_(){
  return CRM_OPERADOR_?CRM_OPERADOR_.nombre:'WebApp';
}

function textoAHtmlCorreoFirma_(texto) {
  texto=String(texto||'').trim();
  return texto ? '<div style="margin-top:14px">'+escaparHtmlCorreo_(texto).replace(/\n/g,'<br>')+'</div>' : '';
}


function registrarCorreosMasivosManuales(estudiantes, idResponsable, numSeg, observacion, imgBase64, asunto, mensajeTexto, mensajeHtml, nombrePlantilla) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  estudiantes=Array.isArray(estudiantes)?estudiantes:[];
  numSeg=String(numSeg||'1').trim();
  observacion=String(observacion||'').trim() || 'Se registra correo enviado externamente.';
  asunto=String(asunto||'').trim();
  mensajeTexto=String(mensajeTexto||'').trim();
  mensajeHtml=String(mensajeHtml||'').trim();
  nombrePlantilla=String(nombrePlantilla||'').trim();

  if(!estudiantes.length) throw new Error('No hay estudiantes seleccionados para registrar.');
  if(['1','2','3'].indexOf(numSeg)===-1) throw new Error('Selecciona un seguimiento válido.');

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var sh=hojaCrm_(ss,'SEGUIMIENTOS');
  if(!sh) throw new Error('No se encontró la hoja SEGUIMIENTOS.');

  
  var fecha=new Date(),zona=Session.getScriptTimeZone();
  var fStr=Utilities.formatDate(fecha,zona,'dd/MM/yyyy');
  var hStr=Utilities.formatDate(fecha,zona,'HH:mm:ss');
  var ids=[],filas=[];
  var relacion=relacionResultadoGestion_('Contactado','Pendiente');
  var usuario=usuarioRegistroSeguro_();

  var detalleMensaje=[];
  if(nombrePlantilla) detalleMensaje.push('Plantilla general: '+nombrePlantilla);
  if(asunto) detalleMensaje.push('Asunto: '+asunto);
  if(mensajeTexto) detalleMensaje.push('Correo enviado: '+mensajeTexto);
  var mensajeRegistro=detalleMensaje.join('\n\n') || 'Correo enviado externamente';

  estudiantes.forEach(function(est,idx){
    var doc=String(est.documento||'').trim();
    if(!doc) return;

    var responsable=crmActorNombre_();
    var idSeg='SEG-CORREO-MAN-'+fecha.getTime()+'-'+idx+'-'+Math.floor(Math.random()*1000);
    var c1=String(est.correo1||'').trim();
    var c2=String(est.correo2||'').trim();
    var contacto=[c1,c2].filter(String).join(' | ');

    filas.push([
      idSeg,fStr,hStr,fecha,doc,String(est.nombre||''),String(est.programa||''),
      responsable,numSeg,'','Correo',contacto,
      'Registro manual de correo enviado',mensajeRegistro,
      relacion.respondio,relacion.resultado,relacion.estado,observacion,
      '','','','No',0,usuario,fecha,
      'Registro manual; el CRM no realizó el envío'+(nombrePlantilla?' | Plantilla: '+nombrePlantilla:'')
    ]);
    ids.push(idSeg);
  });

  if(!filas.length) throw new Error('No se encontraron estudiantes válidos para registrar.');

  sh.getRange(sh.getLastRow()+1,1,filas.length,filas[0].length).setValues(filas);

  // Antes se escaneaba SEGUIMIENTOS y DATOS por cada estudiante.
  // Ahora DATOS se actualiza en una sola lectura/escritura de bloque.
  actualizarDatosMasivoRapido_(estudiantes,numSeg,relacion.resultado,observacion);

  if(imgBase64 && ids.length){
    adjuntarEvidenciaLoteMasivo(ids,imgBase64);
  }

  invalidarCacheLecturas_();

  return {
    ok:true,
    registrados:filas.length,
    idsSeguimientos:ids,
    evidencia:Boolean(imgBase64),
    plantilla:nombrePlantilla,
    asunto:asunto
  };
}

function adjuntarEvidenciaLoteMasivo(idsSeguimientos, imgBase64) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  if(!idsSeguimientos || !idsSeguimientos.length) throw new Error('No hay seguimientos del lote para actualizar.');
  if(!/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(String(imgBase64||''))) throw new Error('La evidencia debe ser una imagen válida.');

  var split=String(imgBase64).split(',');
  var mime=split[0].match(/:(.*?);/)[1];
  var bytes=Utilities.base64Decode(split[1]);
  if(bytes.length>15*1024*1024) throw new Error('La evidencia no debe superar los 15 MB.');

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shSeg=hojaCrm_(ss,'SEGUIMIENTOS');
  var shEvi=hojaCrm_(ss,'EVIDENCIAS');
  if(!shSeg || !shEvi) throw new Error('No se encontraron las hojas de seguimiento/evidencias.');

  var data=shSeg.getDataRange().getValues(),mapaFilas={};
  for(var i=1;i<data.length;i++) mapaFilas[String(data[i][0])]=i+1;

  
  var fecha=new Date(),zona=Session.getScriptTimeZone();
  var fStr=Utilities.formatDate(fecha,zona,'dd/MM/yyyy');
  var hStr=Utilities.formatDate(fecha,zona,'HH:mm:ss');
  var ext=mime==='image/jpeg'?'jpg':(mime.split('/')[1]||'png');
  var actualizados=0;

  idsSeguimientos.forEach(function(idSeg,idx){
    var fila=mapaFilas[String(idSeg)];
    if(!fila) return;

    var row=data[fila-1];
    var doc=String(row[4]||'').trim();
    var responsable=crmActorNombre_();
    var canal=String(row[10]||'Correo');

    // La nueva evidencia conserva al autor que adjunta; el seguimiento mantiene su autor original.

    var blob=Utilities.newBlob(bytes,mime,'evidencia_lote_'+fecha.getTime()+'_'+idx+'.'+ext);
    var creado=crearArchivoEvidencia_(responsable,blob,blob.getName());
    var archivo=creado.archivo,carpeta=creado.carpeta;
    var url=archivo.getUrl();

    shEvi.getRange(shEvi.getLastRow()+1,1,1,16).setValues([[
      'EVI-'+fecha.getTime()+'-'+idx,idSeg,doc,fStr,hStr,canal,'Captura',
      archivo.getName(),archivo.getId(),url,carpeta.getId(),mime,bytes.length,
      responsable,'Evidencia común de envío masivo',fecha
    ]]);

    shSeg.getRange(fila,10).setValue(url);
    shSeg.getRange(fila,22,1,2).setValues([['Sí',Number(row[22]||0)+1]]);
    actualizados++;
  });

  invalidarCacheLecturas_();
  return {ok:true,actualizados:actualizados};
}

// --- HISTORIAL E INTELIGENCIA ---
function obtenerHistorialEstudiante(documento) {
  documento=String(documento||'').trim();var cache=CacheService.getScriptCache(),cacheKey='hist_'+documento+'_'+versionCacheLecturas_(),cached=cache.get(cacheKey);if(cached){try{return JSON.parse(cached);}catch(e){}}
  var sheet = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'SEGUIMIENTOS');
  var historial = [];
  var rec = "Iniciar contacto.", alerta = "";
  var alertaCritica = false;
  var stats = { total: 0, efectivos: 0, wa: 0, correo: 0, llamada: 0 };

  if (!sheet) return { historial: historial, recomendacion: rec, alerta: alerta, alertaCritica: alertaCritica, stats: stats };

  var shEvi=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'EVIDENCIAS');
  var idsConEvidencia={};
  if(shEvi) shEvi.getDataRange().getValues().slice(1).forEach(function(r){
    if(String(r[2]).trim()===String(documento).trim()) idsConEvidencia[String(r[1])]=true;
  });
  var data = sheet.getDataRange().getValues();
  if (data.length > 1) {
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][4]).trim() === String(documento).trim()) {
        var fechaStr = (data[i][1] instanceof Date) ? Utilities.formatDate(data[i][1], Session.getScriptTimeZone(), "dd/MM/yyyy") : data[i][1];
        var horaStr = (data[i][2] instanceof Date) ? Utilities.formatDate(data[i][2], Session.getScriptTimeZone(), "HH:mm") : data[i][2];
        var canal = data[i][10];
        var respondio = data[i][14];
        var resultadoSeg = String(data[i][15]);
        var evidenciaUrlCol = String(data[i][21]) === "Sí" ? data[i][9] : "";

        historial.push({ 
          idSeg: data[i][0], 
          numSeg: String(data[i][8] || ''),
          fecha: fechaStr, 
          hora: horaStr, 
          canal: canal, 
          respondio: respondio, 
          resultado: resultadoSeg, 
          observaciones: data[i][17], 
          evidencia: data[i][21],
          tieneEvidencias: Boolean(idsConEvidencia[String(data[i][0])] || evidenciaUrlCol),
          evidenciaUrl: evidenciaUrlCol
        });

        stats.total++;
        if(respondio === "Sí") stats.efectivos++;
        if(canal === 'WhatsApp') stats.wa++;
        else if(canal === 'Correo') stats.correo++;
        else if(String(canal).includes('Llamada')) stats.llamada++;
      }
    }
  }

  if (historial.length > 0) {
    var ultRes = historial[0].resultado;
    var ultObs = historial[0].observaciones;
    alerta = "Último contacto: " + historial[0].fecha + " (" + ultRes + ")";

    if (ultRes === "Matriculado" || String(ultRes).toLowerCase()==="matriculado") {
      rec = "Caso finalizado. Estudiante matriculado.";
    } else if (String(ultRes).toLowerCase().includes("no matrícula este semestre") || String(ultRes).toLowerCase().includes("no matricula este semestre")) {
      rec = "El estudiante indicó que no se matriculará en el semestre actual.";
    } else if (ultRes === "No va a matricular" || ultRes === "No contactar más" || String(ultRes).includes("No contactar") || String(ultRes).includes("No va a matricular")) {
      rec = "🛑 ALERTA CRÍTICA: El estudiante indicó '" + ultRes + "'. Motivo: " + ultObs + ". NO INSISTIR.";
      alertaCritica = true;
    } else {
      rec = "Realizar seguimiento.";
    }
  }

  var respuestaHist={historial:historial,recomendacion:rec,alerta:alerta,alertaCritica:alertaCritica,stats:stats};try{cache.put(cacheKey,JSON.stringify(respuestaHist),45);}catch(e){}return respuestaHist;
}

function editarRegistroHistorial(idSeguimiento, nuevoResultado, nuevasObservaciones, nuevoRespondio, imgBase64) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  idSeguimiento=String(idSeguimiento || '').trim();
  nuevoResultado=normalizarResultadoGestion_(nuevoResultado);
  nuevasObservaciones=String(nuevasObservaciones || '').trim();
  nuevoRespondio=String(nuevoRespondio || '').trim();
  var relacion=relacionResultadoGestion_(nuevoResultado,nuevoRespondio);
  nuevoResultado=relacion.resultado;
  nuevoRespondio=relacion.respondio;

  if(!idSeguimiento) throw new Error('No se recibió el seguimiento.');
  if(!nuevoResultado) throw new Error('Selecciona un resultado.');
  if(!nuevasObservaciones) throw new Error('La conclusión es obligatoria.');
  if(imgBase64) {
    if(!/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(imgBase64)) throw new Error('La evidencia debe ser una imagen PNG, JPEG, GIF, WebP o BMP.');
    if(imgBase64.length > 21*1024*1024 || Utilities.base64Decode(imgBase64.split(',')[1]).length > 15*1024*1024) throw new Error('La evidencia no debe superar los 15 MB.');
  }

  var lock=crmBloqueo_();
  lock.waitLock(15000);
  try {
    var ss=SpreadsheetApp.getActiveSpreadsheet();
    var sheet=hojaCrm_(ss,'SEGUIMIENTOS');
    var sheetEvi=hojaCrm_(ss,'EVIDENCIAS');
    if(!sheet) throw new Error("No se encontró la hoja SEGUIMIENTOS.");

    var fila=buscarFilaExactaColumna_(sheet,1,idSeguimiento);
    if(fila<0) throw new Error('Registro no encontrado.');

    var row=sheet.getRange(fila,1,1,26).getValues()[0];
    var documento=String(row[4] || '').trim();
    var responsable=imgBase64?crmActorNombre_():String(row[7]||'');
    // La edición conserva el responsable histórico del seguimiento.
    var canal=String(row[10] || '').trim();
    var ahora=new Date();

    // Antes eran seis setValue separados. Ahora son dos escrituras agrupadas.
    sheet.getRange(fila,15,1,4).setValues([[
      nuevoRespondio || row[14] || '',
      nuevoResultado,
      nuevoResultado,
      nuevasObservaciones
    ]]);
    sheet.getRange(fila,25,1,2).setValues([[ahora,'Registro editado desde Historial']]);

    if(imgBase64) {
      if(!sheetEvi) throw new Error("No se encontró la hoja 'EVIDENCIAS'.");
      var fStr=Utilities.formatDate(ahora,Session.getScriptTimeZone(),'dd/MM/yyyy');
      var hStr=Utilities.formatDate(ahora,Session.getScriptTimeZone(),'HH:mm:ss');
      var nombreRealResp=responsable || 'Sin responsable';

      var split=imgBase64.split(','),mime=split[0].match(/:(.*?);/)[1];
      var ext=mime==='image/jpeg'?'jpg':mime.split('/')[1];
      var blob=Utilities.newBlob(Utilities.base64Decode(split[1]),mime,documento+'_edicion_'+ahora.getTime()+'.'+ext);
      var creadoArchivo=crearArchivoEvidencia_(nombreRealResp,blob,blob.getName());
      var archivo=creadoArchivo.archivo,carpetaResp=creadoArchivo.carpeta;

      sheetEvi.appendRow([
        'EVI-'+ahora.getTime(),idSeguimiento,documento,fStr,hStr,canal,'Captura edición',
        archivo.getName(),archivo.getId(),archivo.getUrl(),carpetaResp.getId(),mime,
        blob.getBytes().length,nombreRealResp,'Añadida al editar registro',ahora
      ]);

      if(!String(row[9] || '').trim()) sheet.getRange(fila,10).setValue(archivo.getUrl());
      sheet.getRange(fila,22,1,2).setValues([['Sí',Number(row[22] || 0)+1]]);
    }

    sincronizarEstudianteDesdeSeguimientos_(documento);
    return {exito:true,documento:documento,evidenciaAgregada:Boolean(imgBase64)};
  } finally {
    lock.releaseLock();
  }
}


function obtenerAccionesPendientes(documento) {
  var sheet = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'ACCIONES_PENDIENTES');
  if (!sheet) return [];
  
  var data = sheet.getDataRange().getValues();
  var acciones = [];
  
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === String(documento).trim()) {
      var fechaCreacion = (data[i][3] instanceof Date) ? Utilities.formatDate(data[i][3], Session.getScriptTimeZone(), "dd/MM/yyyy") : data[i][3];
      var fechaProg = (data[i][5] instanceof Date) ? Utilities.formatDate(data[i][5], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(data[i][5]);
      
      acciones.push({
        idAccion: data[i][0],
        fechaCreacion: fechaCreacion,
        accion: data[i][4],
        fechaProgramada: fechaProg,
        prioridad: data[i][6],
        estado: data[i][8],
        observaciones: data[i][9]
      });
    }
  }
  return acciones;
}

function guardarAccionPendiente(datos) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  var sheet = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'ACCIONES_PENDIENTES');
  if (!sheet) throw new Error("No se encontró la hoja ACCIONES_PENDIENTES.");
  
  var fecha = new Date();
  var idAccion = "ACC-" + fecha.getTime();
  
  sheet.appendRow([
    idAccion, 
    datos.documento, 
    "", 
    fecha, 
    datos.accion, 
    datos.fechaProgramada, 
    datos.prioridad, 
    datos.responsable, 
    "Pendiente", 
    datos.observaciones, 
    ""
  ]);
  
  return "OK";
}

// --- GESTIÓN Y EDICIÓN DE PLANTILLAS ---

function columnaAsignacionPlantillas_(data, crearSiFalta) {
  data=data||[];
  var headers=data[0]||[];
  for(var i=0;i<headers.length;i++){
    var h=String(headers[i]||'').trim().toLowerCase()
      .normalize('NFD').replace(/[\u0300-\u036f]/g,'');
    if(h==='responsables plantilla' || h==='asignacion plantilla' || h==='alcance plantilla') return i;
  }
  if(!crearSiFalta) return -1;
  var sh=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'PLANTILLAS');
  if(!sh) throw new Error("No se encontró la hoja 'PLANTILLAS'.");
  var col=Math.max(sh.getLastColumn(),headers.length)+1;
  sh.getRange(1,col).setValue('Responsables plantilla');
  return col-1;
}

function interpretarAsignacionPlantilla_(valor) {
  var raw=String(valor==null?'':valor).trim();
  if(!raw || raw.toUpperCase()==='GENERAL' || raw.toUpperCase()==='TODOS'){
    return {alcance:'General',responsables:[]};
  }
  try{
    var arr=JSON.parse(raw);
    if(Array.isArray(arr)){
      arr=arr.map(function(x){return String(x||'').trim();}).filter(String);
      return arr.length ? {alcance:'Asignada',responsables:arr} : {alcance:'General',responsables:[]};
    }
  }catch(e){}
  var lista=raw.split(/[;,|]/).map(function(x){return String(x||'').trim();}).filter(String);
  return lista.length ? {alcance:'Asignada',responsables:lista} : {alcance:'General',responsables:[]};
}

function clavesResponsablePlantilla_(valor) {
  var claves={};
  var v=String(valor||'').replace(/^R\|/,'').trim();
  if(v) claves[normalizarNombreResponsable_(v)]=true;

  var sh=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'RESPONSABLES');
  if(sh && v){
    var d=sh.getDataRange().getValues();
    var nv=normalizarNombreResponsable_(v);
    for(var i=1;i<d.length;i++){
      var id=String(d[i][0]||'').trim();
      var nombre=String(d[i][1]||'').trim();
      if(id===v || normalizarNombreResponsable_(nombre)===nv){
        if(id) claves[normalizarNombreResponsable_(id)]=true;
        if(nombre) claves[normalizarNombreResponsable_(nombre)]=true;
        break;
      }
    }
  }
  return claves;
}

function plantillaDisponibleParaResponsable_(asignacion, responsableFiltro) {
  asignacion=asignacion||{alcance:'General',responsables:[]};
  if(asignacion.alcance==='General' || !asignacion.responsables.length) return true;

  var resp=String(responsableFiltro||'').trim();
  if(!resp || resp==='Todos') return false;

  var claves=clavesResponsablePlantilla_(resp);
  return asignacion.responsables.some(function(r){
    return !!claves[normalizarNombreResponsable_(r)];
  });
}


function migrarPlantillasPreviasAWhatsApp_() {
  var props=PropertiesService.getScriptProperties();
  var key='PLANTILLAS_PREVIAS_A_WHATSAPP_V1';
  if(props.getProperty(key)==='1') return {ok:true,omitido:true};

  var sh=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'PLANTILLAS');
  if(!sh){props.setProperty(key,'1');return {ok:true,actualizadas:0};}

  var last=sh.getLastRow();
  if(last<=1){props.setProperty(key,'1');return {ok:true,actualizadas:0};}

  // Esta migración se ejecuta una sola vez sobre el inventario existente.
  // Las nuevas plantillas creadas después conservarán el canal seleccionado.
  sh.getRange(2,3,last-1,1).setValue('WhatsApp');
  props.setProperty(key,'1');
  return {ok:true,actualizadas:last-1};
}

function obtenerTodasLasPlantillas(canalFiltro, responsableFiltro, soloDisponibles) {
  migrarPlantillasPreviasAWhatsApp_();
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var sheetP=hojaCrm_(ss,'PLANTILLAS');
  var plantillas=[];
  if(!sheetP) return plantillas;

  var filtro=String(canalFiltro||'').trim().toLowerCase();
  var data=sheetP.getDataRange().getValues();
  var colAsign=columnaAsignacionPlantillas_(data,false);

  for(var i=1;i<data.length;i++){
    var tipoRaw=String(data[i][2]||'').trim();
    var tipoNorm=tipoRaw.toLowerCase();
    var canal=(tipoNorm==='whatsapp' || tipoNorm==='wa') ? 'WhatsApp' : 'Correo';
    if(filtro && canal.toLowerCase()!==filtro) continue;

    var asign=interpretarAsignacionPlantilla_(colAsign>=0 ? data[i][colAsign] : '');
    if(soloDisponibles===true && !plantillaDisponibleParaResponsable_(asign,responsableFiltro)) continue;

    plantillas.push({
      fila:i+1,
      id:data[i][0],
      nombre:data[i][1],
      tipo:canal,
      canal:canal,
      asunto:data[i][5],
      mensaje:data[i][6],
      activo:data[i][7],
      alcance:asign.alcance,
      responsables:asign.responsables
    });
  }
  return plantillas;
}

function guardarPlantillaRegistroMasivo(datos) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  datos=datos||{};
  var nombre=String(datos.nombre||'').trim();
  var asunto=String(datos.asunto||'').trim();
  var mensaje=String(datos.mensaje||'').trim();

  if(!nombre) throw new Error('El nombre de la plantilla es obligatorio.');
  if(!mensaje) throw new Error('El mensaje de la plantilla es obligatorio.');

  return guardarNuevaPlantilla({
    nombre:nombre,
    canal:'Correo',
    asunto:asunto,
    mensaje:mensaje,
    alcance:'General',
    responsables:[]
  });
}

function guardarNuevaPlantilla(datos) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  datos=datos||{};
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var sheetP=hojaCrm_(ss,'PLANTILLAS');
  if(!sheetP) throw new Error("No se encontró la hoja 'PLANTILLAS'.");

  var canal=String(datos.canal || datos.tipo || 'Correo').trim();
  canal=canal.toLowerCase()==='whatsapp' ? 'WhatsApp' : 'Correo';

  var alcance=String(datos.alcance||'General').trim()==='Asignada' ? 'Asignada' : 'General';
  var responsables=Array.isArray(datos.responsables) ? datos.responsables.map(function(x){return String(x||'').trim();}).filter(String) : [];
  if(alcance==='Asignada' && !responsables.length) throw new Error('Selecciona al menos un responsable para la plantilla.');

  var idPln='PLN-'+new Date().getTime();
  sheetP.appendRow([
    idPln,
    String(datos.nombre||'').trim(),
    canal,
    'Creado desde CRM',
    '',
    canal==='Correo' ? String(datos.asunto||'') : '',
    String(datos.mensaje||''),
    true
  ]);

  var data=sheetP.getDataRange().getValues();
  var colAsign=columnaAsignacionPlantillas_(data,true);
  var fila=sheetP.getLastRow();
  sheetP.getRange(fila,colAsign+1).setValue(alcance==='General' ? 'GENERAL' : JSON.stringify(responsables));

  return {ok:true,id:idPln,canal:canal,alcance:alcance,responsables:responsables};
}

function actualizarPlantilla(datos) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  datos=datos||{};
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var sheetP=hojaCrm_(ss,'PLANTILLAS');
  if(!sheetP) throw new Error("No se encontró la hoja 'PLANTILLAS'.");

  var canal=String(datos.canal || datos.tipo || 'Correo').trim();
  canal=canal.toLowerCase()==='whatsapp' ? 'WhatsApp' : 'Correo';

  var alcance=String(datos.alcance||'General').trim()==='Asignada' ? 'Asignada' : 'General';
  var responsables=Array.isArray(datos.responsables) ? datos.responsables.map(function(x){return String(x||'').trim();}).filter(String) : [];
  if(alcance==='Asignada' && !responsables.length) throw new Error('Selecciona al menos un responsable para la plantilla.');

  var data=sheetP.getDataRange().getValues();
  var colAsign=columnaAsignacionPlantillas_(data,true);

  for(var i=1;i<data.length;i++){
    if(String(data[i][0])===String(datos.id)){
      sheetP.getRange(i+1,2).setValue(String(datos.nombre||'').trim());
      sheetP.getRange(i+1,3).setValue(canal);
      sheetP.getRange(i+1,6).setValue(canal==='Correo' ? String(datos.asunto||'') : '');
      sheetP.getRange(i+1,7).setValue(String(datos.mensaje||''));
      sheetP.getRange(i+1,colAsign+1).setValue(alcance==='General' ? 'GENERAL' : JSON.stringify(responsables));
      return {ok:true,canal:canal,alcance:alcance,responsables:responsables};
    }
  }
  throw new Error('Plantilla no encontrada para actualizar.');
}

function eliminarPlantilla(idPln) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetP = hojaCrm_(ss,'PLANTILLAS');
  if (!sheetP) throw new Error("No se encontró la hoja 'PLANTILLAS'.");

  var data = sheetP.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(idPln)) {
      sheetP.deleteRow(i + 1);
      return "OK";
    }
  }
  throw new Error("Plantilla no encontrada para eliminar.");
}

// --- GUARDADO DE SEGUIMIENTOS Y DRIVE ---

function normalizarResultadoGestion_(valor) {
  var n=normalizarTexto_(valor);
  if(n==='termino su plan de estudios') return 'Terminó su plan de estudios';
  if(n==='pendiente opcion de grado') return 'Pendiente opción de grado';
  if(n==='requiere acompanamiento') return 'Requiere acompañamiento';
  if(n==='contactado') return 'Contactado';
  if(n==='sin respuesta') return 'Sin respuesta';
  if(n==='interesado en matricularse' || n==='interesado') return 'Tiene algún pendiente';
  if(n==='genero factura' || n==='generó factura') return 'Generó factura';
  if(n==='pendiente por completar' || n==='tiene algun pendiente') return 'Tiene algún pendiente';
  if(n==='pendiente de matricula') return 'Tiene algún pendiente';
  if(n==='matriculado') return 'Matriculado';
  if(n==='matricula en otro periodo' || n==='matricula otro periodo' || n==='matriculara en otro periodo') return 'Matriculará en otro periodo';
  if(n==='no va a matricular' || n==='no matricula este semestre') return 'No va a matricular';
  if(n==='no contactar' || n==='no contactar mas') return 'No contactar';
  if(n==='numero incorrecto' || n==='no tiene whatsapp' || n==='sin whatsapp' || n==='correo incorrecto' || n==='email incorrecto' || n==='datos de contacto incorrecto') return 'Datos de contacto incorrecto';
  return String(valor || '').trim();
}

function relacionResultadoGestion_(resultado,respondio){
 var r=normalizarResultadoGestion_(resultado),respuesta=String(respondio||'').trim();
 if(r==='Sin respuesta'||r==='Datos de contacto incorrecto')respuesta='No';else if(['Sí','No','Pendiente'].indexOf(respuesta)<0)respuesta=r==='Contactado'?'Pendiente':'Sí';
 return {resultado:r,estado:r,respondio:respuesta||'Pendiente'};
}

function nombreResponsableVisible_(idONombre) {
  var valor=String(idONombre || '').trim();
  if(!valor) return 'Sin responsable';
  var sh=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'RESPONSABLES');
  if(!sh) return valor;
  var d=sh.getDataRange().getValues();
  var clave=normalizarNombreResponsable_(valor);
  for(var i=1;i<d.length;i++){
    var id=String(d[i][0] || '').trim();
    var nombre=String(d[i][1] || '').trim();
    if(id===valor || normalizarNombreResponsable_(nombre)===clave) return nombre || valor;
    var origen=String(d[i][12] || '').trim();
    if(origen){
      try{
        var arr=JSON.parse(origen);
        if(Array.isArray(arr) && arr.some(function(x){return normalizarNombreResponsable_(x)===clave;})) return nombre || valor;
      }catch(e){}
    }
  }
  return valor;
}

function mapaResponsablesAsignadosPorDocumento_(){
  var sh=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');
  if(!sh || sh.getLastRow()<2) return {};
  var data=sh.getDataRange().getValues();
  var colResp=columnaResponsableDatos_(data);
  var mapa={};
  for(var i=1;i<data.length;i++){
    var doc=String(data[i][0]||'').trim();
    if(!doc) continue;
    var raw=String(data[i][colResp]||'').trim();
    mapa[doc]=raw ? nombreResponsableVisible_(raw) : 'Sin responsable';
  }
  return mapa;
}

function responsableAsignadoPorDocumento_(documento,fallback,mapa){
  documento=String(documento||'').trim();
  mapa=mapa || mapaResponsablesAsignadosPorDocumento_();
  if(documento && Object.prototype.hasOwnProperty.call(mapa,documento)){
    return String(mapa[documento]||'Sin responsable').trim() || 'Sin responsable';
  }
  var respaldo=String(fallback||'').trim();
  return respaldo ? nombreResponsableVisible_(respaldo) : 'Sin responsable';
}

// Corrige los responsables históricos de SEGUIMIENTOS y EVIDENCIAS
// usando como única fuente de verdad la asignación actual de la hoja datos.
function corregirResponsablesHistoricosSeguimientosYEvidencias(){
  var lock=crmBloqueo_();
  lock.waitLock(15000);
  try{
    var ss=SpreadsheetApp.getActiveSpreadsheet();
    var mapa=mapaResponsablesAsignadosPorDocumento_();
    var resultado={seguimientos:0,evidencias:0,sinEstudiante:0};

    function indice(headers,nombres){
      var normalizados=headers.map(function(v){
        return String(v||'').trim().toLowerCase()
          .normalize('NFD').replace(/[\u0300-\u036f]/g,'')
          .replace(/\s+/g,'_');
      });
      for(var n=0;n<nombres.length;n++){
        var buscado=nombres[n];
        var idx=normalizados.indexOf(buscado);
        if(idx>=0) return idx;
      }
      return -1;
    }

    function corregirHoja(nombreHoja,nombresDoc,nombresResp,claveResultado){
      var sh=hojaCrm_(ss,nombreHoja);
      if(!sh || sh.getLastRow()<2) return;

      var lastCol=sh.getLastColumn();
      var headers=sh.getRange(1,1,1,lastCol).getValues()[0];
      var colDoc=indice(headers,nombresDoc);
      var colResp=indice(headers,nombresResp);
      if(colDoc<0 || colResp<0){
        throw new Error('No se identificaron las columnas documento/responsable en '+nombreHoja+'.');
      }

      var total=sh.getLastRow()-1;
      var docs=sh.getRange(2,colDoc+1,total,1).getValues();
      var respRange=sh.getRange(2,colResp+1,total,1);
      var responsables=respRange.getValues();
      var cambios=0;

      for(var i=0;i<total;i++){
        var doc=String(docs[i][0]||'').trim();
        if(!doc) continue;
        if(!Object.prototype.hasOwnProperty.call(mapa,doc)){
          resultado.sinEstudiante++;
          continue;
        }
        var correcto=String(mapa[doc]||'Sin responsable').trim() || 'Sin responsable';
        if(String(responsables[i][0]||'').trim()!==correcto){
          responsables[i][0]=correcto;
          cambios++;
        }
      }

      if(cambios) respRange.setValues(responsables);
      resultado[claveResultado]=cambios;
    }

    corregirHoja(
      'SEGUIMIENTOS',
      ['documento','documento_estudiante'],
      ['responsable','responsable_asignado'],
      'seguimientos'
    );
    corregirHoja(
      'EVIDENCIAS',
      ['documento','documento_estudiante'],
      ['responsable','responsable_asignado'],
      'evidencias'
    );

    invalidarCacheLecturas_();
    return resultado;
  } finally {
    lock.releaseLock();
  }
}



// ---------------------------------------------------------------------
// RENDIMIENTO, EVIDENCIAS MULTIUSUARIO Y DIAGNÓSTICO
// ---------------------------------------------------------------------
function registrarErrorSistema_(origen,error,contexto){
  try{
    var mensaje=String(error&&error.message?error.message:error||'');
    var detalle=String(error&&error.stack?error.stack:'');
    var firma=Utilities.base64EncodeWebSafe(Utilities.computeDigest(
      Utilities.DigestAlgorithm.MD5,
      String(origen||'Sistema')+'|'+mensaje+'|'+detalle.substring(0,500)
    )).join('');
    var cache=CacheService.getScriptCache();
    if(cache.get('err_'+firma)) return;
    cache.put('err_'+firma,'1',300);

    var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=hojaCrm_(ss,'LOG_ERRORES');
    if(!sh){
      sh=ss.insertSheet('LOG_ERRORES');
      sh.appendRow(['Fecha','Origen','Mensaje','Detalle','Usuario','Contexto']);
      sh.setFrozenRows(1);
    }
    sh.appendRow([
      new Date(),
      String(origen||'Sistema'),
      mensaje,
      detalle,
      usuarioRegistroSeguro_()||'',
      typeof contexto==='string'?contexto:JSON.stringify(contexto||{})
    ]);
  }catch(e){console.error(e);}
}
function registrarErrorCliente(tipo,mensaje,detalle,url){registrarErrorSistema_('Cliente '+String(tipo||'JS'),new Error(String(mensaje||'Error cliente')),{detalle:String(detalle||''),url:String(url||'')});return true;}
function claveCarpetaEvidencia_(responsable){var bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,String(responsable||'Sin responsable'));return 'EVID_RESP_'+bytes.map(function(b){var v=(b<0?b+256:b).toString(16);return v.length===1?'0'+v:v;}).join('');}
function carpetaBaseEvidencias_(){var p=PropertiesService.getScriptProperties(),id=p.getProperty('EVID_BASE_FOLDER_ID');if(id){try{return DriveApp.getFolderById(id);}catch(e){p.deleteProperty('EVID_BASE_FOLDER_ID');}}var it=DriveApp.getFoldersByName('SEGUIMIENTO_ESTUDIANTES'),f=it.hasNext()?it.next():DriveApp.createFolder('SEGUIMIENTO_ESTUDIANTES');p.setProperty('EVID_BASE_FOLDER_ID',f.getId());return f;}
function carpetaEvidenciasResponsable_(responsable){responsable=String(responsable||'Sin responsable').trim()||'Sin responsable';var p=PropertiesService.getScriptProperties(),key=claveCarpetaEvidencia_(responsable),id=p.getProperty(key);if(id){try{return DriveApp.getFolderById(id);}catch(e){p.deleteProperty(key);}}var base=carpetaBaseEvidencias_(),it=base.getFoldersByName(responsable),f=it.hasNext()?it.next():base.createFolder(responsable);p.setProperty(key,f.getId());return f;}
function crearArchivoEvidencia_(responsable,blob,nombreArchivo){
  var f=carpetaEvidenciasResponsable_(responsable);
  blob.setName(nombreArchivo);
  var a=f.createFile(blob);
  try{
    a.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
  }catch(e){
    registrarErrorSistema_('Permisos evidencia',e,{archivo:a.getId(),nombre:a.getName()});
  }
  return {archivo:a,carpeta:f};
}

function habilitarAccesoEvidenciasExistentes(limite){
  limite=Math.max(1,Math.min(Number(limite)||200,500));
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=hojaCrm_(ss,'EVIDENCIAS');
  if(!sh || sh.getLastRow()<2) return {ok:true,revisados:0,actualizados:0,errores:0};
  var data=sh.getDataRange().getValues(),vistos={},revisados=0,actualizados=0,errores=0;
  for(var i=1;i<data.length && revisados<limite;i++){
    var id=String(data[i][8]||'').trim() || idArchivoEvidencia_(data[i][9]);
    if(!id || vistos[id]) continue;
    vistos[id]=true;revisados++;
    try{
      var file=DriveApp.getFileById(id);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
      actualizados++;
    }catch(e){
      errores++;
      registrarErrorSistema_('Permisos evidencia existentes',e,{archivo:id});
    }
  }
  return {ok:errores===0,revisados:revisados,actualizados:actualizados,errores:errores};
}

function diagnosticarSistema(){
  var resultado={ok:true,fecha:new Date(),hojas:{},drive:{},erroresActivos:[]};
  try{
    var ss=SpreadsheetApp.getActiveSpreadsheet();
    ['datos','SEGUIMIENTOS','EVIDENCIAS','RESPONSABLES','ACCIONES_PENDIENTES'].forEach(function(nombre){
      var sh=hojaCrm_(ss,nombre);
      resultado.hojas[nombre]=Boolean(sh);
      if(!sh){
        resultado.ok=false;
        resultado.erroresActivos.push('Falta hoja: '+nombre);
      }
    });
    try{
      var f=carpetaBaseEvidencias_();
      resultado.drive={ok:true,carpeta:f.getName(),id:f.getId()};
    }catch(e){
      resultado.ok=false;
      resultado.drive={ok:false,error:e.message};
      resultado.erroresActivos.push('Drive: '+e.message);
    }
  }catch(e){
    resultado.ok=false;
    resultado.erroresActivos.push(e.message);
    registrarErrorSistema_('Diagnóstico interno',e,{});
  }
  // LOG_ERRORES es histórico y nunca cambia el estado actual del diagnóstico.
  return resultado;
}
function prepararLecturasRapidas_(){
  // Compatibilidad: las lecturas normales no ejecutan escrituras ni mantenimiento.
  return true;
}

function guardarSeguimiento(datos, imgBase64) {
  datos=datos || {};
  var relacion=relacionResultadoGestion_(datos.resultado || datos.estado || 'Contactado', datos.respondio);
  datos.resultado=relacion.resultado;
  datos.estado=relacion.estado;
  datos.respondio=relacion.respondio;
  datos.responsable=crmActorNombre_();

  if(imgBase64 && !/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(imgBase64)){
    throw new Error('La captura debe ser una imagen PNG, JPEG, GIF, WebP o BMP.');
  }
  // Validación aproximada por longitud Base64 para no decodificar dos veces.
  if(imgBase64 && imgBase64.length>21*1024*1024){
    throw new Error('La evidencia no debe superar los 15 MB para poder visualizarla en el formulario.');
  }

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var sheetSeg=hojaCrm_(ss,'SEGUIMIENTOS');
  var sheetEvi=hojaCrm_(ss,'EVIDENCIAS');
  if(!sheetSeg) throw new Error("No se encontró la hoja 'SEGUIMIENTOS'.");

  var fecha=new Date();
  var zona=Session.getScriptTimeZone();
  var fStr=Utilities.formatDate(fecha,zona,'dd/MM/yyyy');
  var hStr=Utilities.formatDate(fecha,zona,'HH:mm:ss');
  var idSeg='SEG-'+fecha.getTime();
  var urlEvi='',idDrive='',idCarpeta='';
  var nombreRealResp=datos.responsable || 'Sin responsable';

  if(imgBase64){
    if(!sheetEvi) throw new Error("No se encontró la hoja 'EVIDENCIAS'.");
    var split=imgBase64.split(',');
    var mime=split[0].match(/:(.*?);/)[1];
    var bytes=Utilities.base64Decode(split[1]);
    if(bytes.length>15*1024*1024) throw new Error('La evidencia no debe superar los 15 MB.');

    var ext=mime==='image/jpeg'?'jpg':(mime.split('/')[1]||'png');
    var blob=Utilities.newBlob(bytes,mime,datos.documento+'_'+fecha.getTime()+'.'+ext);
    var creadoArchivo=crearArchivoEvidencia_(nombreRealResp,blob,blob.getName());
    var archivo=creadoArchivo.archivo;
    var carpetaResp=creadoArchivo.carpeta;

    urlEvi=archivo.getUrl();
    idDrive=archivo.getId();
    idCarpeta=carpetaResp.getId();

    var filaEvi=[
      'EVI-'+fecha.getTime(),idSeg,datos.documento,fStr,hStr,datos.canal,'Captura',
      archivo.getName(),idDrive,urlEvi,idCarpeta,mime,bytes.length,nombreRealResp,'',fecha
    ];
    sheetEvi.getRange(sheetEvi.getLastRow()+1,1,1,filaEvi.length).setValues([filaEvi]);
  }

  var filaSeg=[
    idSeg,fStr,hStr,fecha,datos.documento,datos.nombre,datos.programa,nombreRealResp,
    datos.numSeg,urlEvi,datos.canal,datos.contactoUtilizado,(datos.motivo||''),
    datos.mensajeEnviado,datos.respondio,datos.resultado,datos.estado,datos.observaciones,
    '','','',(idDrive?'Sí':'No'),(idDrive?1:0),usuarioRegistroSeguro_(),fecha,''
  ];
  sheetSeg.getRange(sheetSeg.getLastRow()+1,1,1,filaSeg.length).setValues([filaSeg]);

  return {
    exito:true,
    item:{
      idSeg:idSeg,
      numSeg:String(datos.numSeg||''),
      fecha:fStr,
      hora:hStr.substring(0,5),
      canal:String(datos.canal||''),
      respondio:String(datos.respondio||''),
      resultado:String(datos.resultado||''),
      observaciones:String(datos.observaciones||''),
      evidencia:idDrive?'Sí':'No',
      tieneEvidencias:Boolean(idDrive),
      evidenciaUrl:urlEvi
    }
  };
}

// Guarda la gestión y actualiza DATOS dentro de una misma ejecución del servidor.
// La interfaz solo recibe éxito cuando ambas operaciones terminaron.

function adjuntarEvidenciaGestionPosterior(idSeguimiento,imgBase64){
  idSeguimiento=String(idSeguimiento||'').trim();
  if(!idSeguimiento || !imgBase64) return {ok:false};

  if(!/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(imgBase64)){
    throw new Error('La evidencia debe ser una imagen PNG, JPEG, GIF, WebP o BMP.');
  }
  if(imgBase64.length>21*1024*1024){
    throw new Error('La evidencia no debe superar los 15 MB.');
  }

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shS=hojaCrm_(ss,'SEGUIMIENTOS');
  var shE=hojaCrm_(ss,'EVIDENCIAS');
  if(!shS || !shE) throw new Error('No se encontraron las hojas necesarias.');

  var fila=buscarFilaExactaColumna_(shS,1,idSeguimiento);
  if(fila<0) throw new Error('No se encontró el seguimiento para adjuntar la evidencia.');

  var row=shS.getRange(fila,1,1,26).getValues()[0];
  var documento=String(row[4]||'').trim();
  var responsable=crmActorNombre_();
  // No se reemplaza el autor histórico del seguimiento.
  var canal=String(row[10]||'').trim();
  var ahora=new Date();
  var zona=Session.getScriptTimeZone();
  var fStr=Utilities.formatDate(ahora,zona,'dd/MM/yyyy');
  var hStr=Utilities.formatDate(ahora,zona,'HH:mm:ss');

  var split=imgBase64.split(',');
  var mime=split[0].match(/:(.*?);/)[1];
  var bytes=Utilities.base64Decode(split[1]);
  if(bytes.length>15*1024*1024) throw new Error('La evidencia no debe superar los 15 MB.');

  var ext=mime==='image/jpeg'?'jpg':(mime.split('/')[1]||'png');
  var blob=Utilities.newBlob(bytes,mime,documento+'_'+ahora.getTime()+'.'+ext);
  var creado=crearArchivoEvidencia_(responsable,blob,blob.getName());
  var archivo=creado.archivo;
  var carpeta=creado.carpeta;

  var filaEvi=[
    'EVI-'+ahora.getTime(),idSeguimiento,documento,fStr,hStr,canal,'Captura',
    archivo.getName(),archivo.getId(),archivo.getUrl(),carpeta.getId(),mime,
    bytes.length,responsable,'Adjuntada después del guardado principal',ahora
  ];
  shE.getRange(shE.getLastRow()+1,1,1,filaEvi.length).setValues([filaEvi]);

  shS.getRange(fila,10).setValue(archivo.getUrl());
  shS.getRange(fila,22,1,2).setValues([['Sí',Number(row[22]||0)+1]]);
  invalidarCacheLecturas_();

  return {ok:true,url:archivo.getUrl()};
}

function guardarGestionCompletaBase_(datos, imgBase64) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  if(!datos || !datos.documento) throw new Error('No se recibió el estudiante de la gestión.');

  var lock=crmBloqueo_();
  if(!lock.tryLock(1200)) throw new Error('Hay otro guardado en curso. Intenta nuevamente.');

  try {
    // El guardado principal ya no espera evidencia; imgBase64 se mantiene por compatibilidad.
    var resultadoSeguimiento=guardarSeguimiento(datos,null);
    var sincronizado=actualizarDatosGestionRapida_(
      datos.documento,
      datos.numSeg,
      datos.resultado || datos.estado,
      datos.observaciones
    );

    return {
      exito:true,
      seguimiento:resultadoSeguimiento,
      sincronizado:sincronizado
    };
  } catch(e) {
    registrarErrorSistema_('Guardar gestión',e,{documento:datos.documento});
    throw e;
  } finally {
    lock.releaseLock();
  }
}


// Registro rápido de resultado desde Dashboard/Resumen.
// Actualiza DATOS y deja trazabilidad en SEGUIMIENTOS.
function registrarResultadoRapido(documento, numSeg, resultado, respondio, observaciones, imgBase64) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  documento=String(documento || '').trim();
  numSeg=String(numSeg || '').trim();
  resultado=normalizarResultadoGestion_(resultado);
  respondio=String(respondio || '').trim();
  observaciones=String(observaciones || '').trim();
  var relacion=relacionResultadoGestion_(resultado,respondio);
  resultado=relacion.resultado;
  respondio=relacion.respondio;

  if(!documento) throw new Error('No se recibió el documento del estudiante.');
  if(['1','2','3'].indexOf(numSeg)===-1) throw new Error('Selecciona un seguimiento válido.');
  if(['Contactado','Sin respuesta','Generó factura','Tiene algún pendiente','Matriculado','Matriculará en otro periodo','No va a matricular','No contactar','Datos de contacto incorrecto','Terminó su plan de estudios','Pendiente opción de grado','Requiere acompañamiento'].indexOf(resultado)===-1) throw new Error('Resultado rápido no válido.');
  if(!observaciones) throw new Error('La conclusión es obligatoria.');
  if(imgBase64) {
    if(!/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(imgBase64)) throw new Error('La evidencia debe ser una imagen PNG, JPEG, GIF, WebP o BMP.');
    if(imgBase64.length > 21*1024*1024 || Utilities.base64Decode(imgBase64.split(',')[1]).length > 15*1024*1024) throw new Error('La evidencia no debe superar los 15 MB.');
  }

  var lock=crmBloqueo_();
  lock.waitLock(30000);
  try {
    var ss=SpreadsheetApp.getActiveSpreadsheet();
    var shD=hojaCrm_(ss,'datos'), shS=hojaCrm_(ss,'SEGUIMIENTOS'),
        shE=hojaCrm_(ss,'EVIDENCIAS'), shR=hojaCrm_(ss,'RESPONSABLES');
    if(!shD || !shS) throw new Error('No se encontraron las hojas requeridas.');
    if(imgBase64 && !shE) throw new Error("No se encontró la hoja 'EVIDENCIAS'.");

    var filaDatos=buscarFilaExactaColumna_(shD,1,documento);
    if(filaDatos<0) throw new Error('No se encontró el estudiante en datos.');
    var filaEst=shD.getRange(filaDatos,1,1,Math.max(17,shD.getLastColumn())).getValues()[0];

    var nombre=String(filaEst[1] || '').trim();
    var programa=String(filaEst[5] || '').trim();

    // La columna Responsable NO se toma por posición fija, porque en algunas
    // estructuras de DATOS esa posición corresponde a Escuela. Se localiza
    // siempre por el encabezado real de la hoja.
    var responsable=crmActorNombre_();

    var porNumero=seguimientosDocumentoRapidos_(shS,documento);
    var existente=porNumero[numSeg];

    var ahora=new Date(), zona=Session.getScriptTimeZone();
    var fStr=Utilities.formatDate(ahora,zona,'dd/MM/yyyy');
    var hStr=Utilities.formatDate(ahora,zona,'HH:mm:ss');
    var filaHoja, idSeg, creado=false;

    if(existente && existente.filaHoja) {
      // Si ya existe, se edita el mismo movimiento.
      filaHoja=existente.filaHoja;
      idSeg=existente.idSeg;

      // Un movimiento existente conserva su autor original.
      shS.getRange(filaHoja,15,1,4).setValues([[respondio,resultado,resultado,observaciones]]);
      shS.getRange(filaHoja,25,1,2).setValues([[ahora,'Actualizado desde Resultados y evidencias']]);
    } else {
      // Si no existe movimiento para ese seguimiento, se crea uno nuevo.
      idSeg='SEG-ACT-'+ahora.getTime()+'-'+Math.floor(Math.random()*1000);
      shS.appendRow([
        idSeg, fStr, hStr, ahora, documento, nombre, programa, responsable,
        numSeg, '', 'Actualización de resultado', '', 'Registro creado desde Resultados y evidencias',
        '', respondio, resultado, resultado, observaciones, '', '', '', 'No', 0,
        usuarioRegistroSeguro_(), ahora, 'Creado desde Resultados y evidencias'
      ]);
      filaHoja=shS.getLastRow();
      creado=true;
    }

    var idDrive='';
    if(imgBase64) {
      var nombreRealResp=responsable || 'Sin responsable';
      var split=imgBase64.split(','),mime=split[0].match(/:(.*?);/)[1];
      var ext=mime==='image/jpeg'?'jpg':mime.split('/')[1];
      var blob=Utilities.newBlob(Utilities.base64Decode(split[1]),mime,documento+'_resultado_seg_'+numSeg+'_'+ahora.getTime()+'.'+ext);
      var creadoArchivo=crearArchivoEvidencia_(nombreRealResp,blob,blob.getName());
      var archivo=creadoArchivo.archivo,carpetaResp=creadoArchivo.carpeta;
      idDrive=archivo.getId();

      shE.appendRow([
        'EVI-'+ahora.getTime(),idSeg,documento,fStr,hStr,'Actualización de resultado',
        'Captura seguimiento '+numSeg,archivo.getName(),archivo.getId(),archivo.getUrl(),
        carpetaResp.getId(),mime,blob.getBytes().length,nombreRealResp,
        creado ? 'Evidencia del nuevo movimiento' : 'Evidencia añadida al movimiento existente',ahora
      ]);

      var row=shS.getRange(filaHoja,1,1,Math.max(26,shS.getLastColumn())).getValues()[0];
      if(!String(row[9] || '').trim()) shS.getRange(filaHoja,10).setValue(archivo.getUrl());
      shS.getRange(filaHoja,22).setValue('Sí');
      shS.getRange(filaHoja,23).setValue(Number(row[22] || 0)+1);
    }

    sincronizarEstudianteDesdeSeguimientos_(documento);

    return {
      ok:true,
      idSeg:idSeg,
      creado:creado,
      editado:!creado,
      evidenciaAgregada:Boolean(idDrive)
    };
  } finally {
    lock.releaseLock();
  }
}



function buscarFilaExactaColumna_(sheet,columna,valor){
  valor=String(valor||'').trim();
  if(!sheet || !valor || sheet.getLastRow()<2) return -1;
  var encontrado=sheet.getRange(2,columna,sheet.getLastRow()-1,1)
    .createTextFinder(valor)
    .matchEntireCell(true)
    .findNext();
  return encontrado ? encontrado.getRow() : -1;
}

function seguimientosDocumentoRapidos_(sheetSeg,documento){
  documento=String(documento||'').trim();
  var porNumero={};
  if(!sheetSeg || !documento || sheetSeg.getLastRow()<2) return porNumero;

  var hallados=sheetSeg.getRange(2,5,sheetSeg.getLastRow()-1,1)
    .createTextFinder(documento)
    .matchEntireCell(true)
    .findAll();

  (hallados||[]).forEach(function(celda){
    var filaHoja=celda.getRow();
    var fila=sheetSeg.getRange(filaHoja,1,1,26).getValues()[0];
    var num=String(fila[8]||'').trim();
    if(['1','2','3'].indexOf(num)===-1) return;

    var ts=marcaTiempoSeguimiento_(fila,filaHoja-1);
    var actual=porNumero[num];
    if(!actual || ts>actual.ts || (ts===actual.ts && filaHoja>actual.filaHoja)){
      porNumero[num]={
        ts:ts,
        indice:filaHoja-1,
        filaHoja:filaHoja,
        idSeg:String(fila[0]||'').trim(),
        resultado:String(fila[15]||'').trim(),
        estado:String(fila[16]||'').trim(),
        observaciones:String(fila[17]||'').trim(),
        respondio:String(fila[14]||'').trim(),
        numSeg:num,
        fecha:fila[1],
        hora:fila[2]
      };
    }
  });
  return porNumero;
}


function resultadoFinalBloqueDatos_(res,obs){
  res=res||['','',''];
  obs=obs||['','',''];

  for(var i=0;i<3;i++){
    if(normalizarResultadoGestion_(res[i])==='Matriculado'){
      return {resultado:'Matriculado',numSeg:String(i+1),observaciones:String(obs[i]||'')};
    }
  }

  for(var n=2;n>=0;n--){
    var r=normalizarResultadoGestion_(res[n]);
    if(r){
      return {resultado:r,numSeg:String(n+1),observaciones:String(obs[n]||'')};
    }
  }
  return {resultado:'',numSeg:'',observaciones:''};
}

function actualizarDatosGestionRapida_(documento,numSeg,resultado,observaciones){
  documento=String(documento||'').trim();
  numSeg=String(numSeg||'').trim();
  resultado=normalizarResultadoGestion_(resultado);
  observaciones=String(observaciones||'').trim();

  if(!documento || ['1','2','3'].indexOf(numSeg)===-1){
    return {resultadoFinal:'',seguimientoFinal:'',conclusionFinal:''};
  }

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shD=hojaCrm_(ss,'datos');
  if(!shD) throw new Error("No se encontró la hoja 'datos'.");

  var fila=buscarFilaExactaColumna_(shD,1,documento);
  if(fila<0) throw new Error('No se encontró el estudiante en datos.');

  // L:Q = conclusiones 1..3 + resultados 1..3.
  var bloque=shD.getRange(fila,12,1,6);
  var valores=bloque.getValues()[0];

  var idx=Number(numSeg)-1;
  valores[idx]=observaciones;
  valores[3+idx]=resultado;
  bloque.setValues([valores]);

  var final=resultadoFinalBloqueDatos_(valores.slice(3,6),valores.slice(0,3));
  invalidarCacheLecturas_();

  return {
    resultadoFinal:String(final.resultado||''),
    seguimientoFinal:String(final.numSeg||''),
    conclusionFinal:String(final.observaciones||''),
    res1:String(valores[3]||''),
    res2:String(valores[4]||''),
    res3:String(valores[5]||''),
    obs1:String(valores[0]||''),
    obs2:String(valores[1]||''),
    obs3:String(valores[2]||'')
  };
}

function actualizarDatosMasivoRapido_(estudiantes,numSeg,resultado,observaciones){
  estudiantes=Array.isArray(estudiantes)?estudiantes:[];
  numSeg=String(numSeg||'').trim();
  resultado=normalizarResultadoGestion_(resultado);
  observaciones=String(observaciones||'').trim();
  if(!estudiantes.length || ['1','2','3'].indexOf(numSeg)===-1) return 0;

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shD=hojaCrm_(ss,'datos');
  if(!shD || shD.getLastRow()<2) return 0;

  var docsObjetivo={};
  estudiantes.forEach(function(e){
    var d=String((e&&e.documento)||'').trim();
    if(d)docsObjetivo[d]=true;
  });

  var total=shD.getLastRow()-1;
  var docs=shD.getRange(2,1,total,1).getValues();
  var bloque=shD.getRange(2,12,total,6);
  var valores=bloque.getValues();
  var idx=Number(numSeg)-1;
  var cambios=0;

  for(var i=0;i<docs.length;i++){
    var doc=String(docs[i][0]||'').trim();
    if(!docsObjetivo[doc]) continue;
    valores[i][idx]=observaciones;
    valores[i][3+idx]=resultado;
    cambios++;
  }

  if(cambios){
    bloque.setValues(valores);
    invalidarCacheLecturas_();
  }
  return cambios;
}

function sincronizarEstudianteDesdeSeguimientos_(documento) {
  documento=String(documento || '').trim();
  if(!documento) return {resultadoFinal:'',seguimientoFinal:''};

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shD=hojaCrm_(ss,'datos');
  var shS=hojaCrm_(ss,'SEGUIMIENTOS');
  if(!shD || !shS) throw new Error('No se encontraron las hojas datos/SEGUIMIENTOS.');

  var filaDatos=buscarFilaExactaColumna_(shD,1,documento);
  if(filaDatos<0) throw new Error('No se encontró el estudiante en datos.');

  var porNumero=seguimientosDocumentoRapidos_(shS,documento);

  var obsBloque=[],resBloque=[];
  for(var n=1;n<=3;n++){
    var item=porNumero[String(n)] || null;
    obsBloque.push(item?String(item.observaciones||''):'');
    resBloque.push(item?String(item.resultado||item.estado||''):'');
  }

  // Dos escrituras por bloque, sin leer toda la hoja DATOS.
  shD.getRange(filaDatos,12,1,3).setValues([obsBloque]);
  shD.getRange(filaDatos,15,1,3).setValues([resBloque]);

  var respaldo={
    res1:porNumero['1'] ? porNumero['1'].resultado : '',
    res2:porNumero['2'] ? porNumero['2'].resultado : '',
    res3:porNumero['3'] ? porNumero['3'].resultado : '',
    obs1:porNumero['1'] ? porNumero['1'].observaciones : '',
    obs2:porNumero['2'] ? porNumero['2'].observaciones : '',
    obs3:porNumero['3'] ? porNumero['3'].observaciones : ''
  };
  var final=resultadoFinalSeguimientos_(porNumero,respaldo);

  invalidarCacheLecturas_();
  return {
    resultadoFinal:String(final.resultado || ''),
    seguimientoFinal:String(final.numSeg || ''),
    conclusionFinal:String(final.observaciones || '')
  };
}

function actualizarHojaPrincipal(doc, num, texto, resultado) {
  var sheet = hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');
  var data = sheet.getDataRange().getValues();

  var colTexto = num === "1" ? 12 : (num === "2" ? 13 : (num === "3" ? 14 : -1));
  var colRes = num === "1" ? 15 : (num === "2" ? 16 : (num === "3" ? 17 : -1));

  if(colTexto === -1) return;

  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString() === doc.toString().trim()) {
      sheet.getRange(i + 1, colTexto).setValue(texto);
      sheet.getRange(i + 1, colRes).setValue(resultado);
      break;
    }
  }
}

// --- PLANTILLAS Y FIRMA AUTOMÁTICA ---
function obtenerDatosAuxiliares(idResp) {
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var sheetP=hojaCrm_(ss,'PLANTILLAS');
  var plantillas=[];

  if(sheetP){
    var dataP=sheetP.getDataRange().getValues();
    var colAsign=columnaAsignacionPlantillas_(dataP,false);

    for(var i=1;i<dataP.length;i++){
      var activo=String(dataP[i][7]).toUpperCase().trim();
      if(activo==='TRUE' || activo==='VERDADERO' || activo==='1' || activo==='SÍ' || activo==='SI'){
        var asign=interpretarAsignacionPlantilla_(colAsign>=0 ? dataP[i][colAsign] : '');
        if(!plantillaDisponibleParaResponsable_(asign,idResp)) continue;

        var canal=(String(dataP[i][2]||'').trim().toLowerCase()==='whatsapp') ? 'WhatsApp' : 'Correo';
        plantillas.push({
          nombre:dataP[i][1],
          canal:canal,
          tipo:canal,
          asunto:dataP[i][5],
          mensaje:dataP[i][6],
          alcance:asign.alcance,
          responsables:asign.responsables
        });
      }
    }
  }

  var sheetR=hojaCrm_(ss,'RESPONSABLES');
  var nombreTutor=String(idResp||'Tutor').trim();
  var cargoTutor='';
  var firmaCorreo='',firmaWhatsapp='';

  if(sheetR){
    var dataR=sheetR.getDataRange().getValues();
    for(var j=1;j<dataR.length;j++){
      if(String(dataR[j][0]).trim()===String(idResp).trim() || normalizarNombreResponsable_(dataR[j][1])===normalizarNombreResponsable_(idResp)){
        nombreTutor=String(dataR[j][1]||'').trim() || nombreTutor;
        cargoTutor=String(dataR[j][2]||'').trim();
        firmaCorreo=String(dataR[j][8]||'').trim();
        firmaWhatsapp=String(dataR[j][9]||'').trim();
        break;
      }
    }
  }

  return {
    plantillas:plantillas,
    firma:firmaCorreo,
    firmaCorreo:firmaCorreo,
    firmaWhatsapp:firmaWhatsapp,
    firmaFaltante:!firmaCorreo,
    nombreResponsable:nombreTutor,
    cargoResponsable:cargoTutor
  };
}



function escaparHtmlCorreo_(texto) {
  return String(texto || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function htmlAPlanoCorreo_(html) {
  return String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<br\s*\/?\s*>/gi, '\n')
    .replace(/<\/p>/gi, '\n\n')
    .replace(/<\/div>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

// --- ESTADÍSTICAS AVANZADAS ---
function obtenerEstadisticasAvanzadas(filtroResp) {
  var cache=CacheService.getScriptCache();
  var cacheKey='report_stats_catalogo_v5_'+String(filtroResp||'Todos')+'_'+versionCacheLecturas_();
  var cached=cache.get(cacheKey);
  if(cached){try{return JSON.parse(cached);}catch(e){}}

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shSeg=hojaCrm_(ss,'SEGUIMIENTOS');
  var dashboard=obtenerDashboardYFiltro('Todos',filtroResp);
  var lista=dashboard.lista || [];
  var stats={
    canales:{whatsapp:0,correo:0,llamada:0,otros:0},
    respuestas:{si:0,no:0,pendiente:0},
    matriculas:{
      matriculados:Number((dashboard.estadisticas||{}).matriculados||0),
      noMatriculados:Number((dashboard.estadisticas||{}).noMatriculados||0)
    },
    resultados:{
      contactados:0,
      sinRespuesta:0,
      generoFactura:0,
      tienePendiente:0,
      matriculado:0,
      matricularaOtroPeriodo:0,
      noVaMatricular:0,
      noContactar:0,
      datosContactoIncorrecto:0,
      terminoPlanEstudios:0,
      pendienteOpcionGrado:0,
      requiereAcompanamiento:0,

      pendienteContacto:Number((dashboard.estadisticas||{}).pendientes||0)
    },
    noMatriculadosDetalle:{total:0,estados:{}},
    responsables:dashboard.responsables || [],
    opcionesResponsables:dashboard.opcionesResponsables || []
  };

  // Clasificación final = la misma que ya muestra el Resumen.
  lista.forEach(function(est){
    var estado=normalizarResultadoGestion_(est.resultadoActual || '');
    if(estado==='Terminó su plan de estudios') stats.resultados.terminoPlanEstudios++;
    else     if(estado==='Pendiente opción de grado') stats.resultados.pendienteOpcionGrado++;
    else     if(estado==='Requiere acompañamiento') stats.resultados.requiereAcompanamiento++;
    else if(estado==='Matriculado') stats.resultados.matriculado++;
    else if(estado==='Sin respuesta') stats.resultados.sinRespuesta++;
    else if(estado==='Generó factura') stats.resultados.generoFactura++;
    else if(estado==='Tiene algún pendiente') stats.resultados.tienePendiente++;
    else if(estado==='Matriculará en otro periodo') stats.resultados.matricularaOtroPeriodo++;
    else if(estado==='No va a matricular') stats.resultados.noVaMatricular++;
    else if(estado==='No contactar') stats.resultados.noContactar++;
    else if(estado==='Datos de contacto incorrecto') stats.resultados.datosContactoIncorrecto++;
    // "Contactado" y "Contactados" son una sola categoría operativa.
    else if(estado==='Contactado') stats.resultados.contactados++;
  });

  // Contactados generales se toma del contador oficial del Resumen.
  stats.resultados.contactados=Number((dashboard.estadisticas||{}).gestionados||0);

  // La gráfica de No matriculados desglosa resultados concretos.
  // "Pendiente de contacto" solo entra si realmente está pendiente según el Resumen.
  var detalle={
    'Terminó su plan de estudios':stats.resultados.terminoPlanEstudios,
    'Pendiente opción de grado':stats.resultados.pendienteOpcionGrado,
    'Requiere acompañamiento':stats.resultados.requiereAcompanamiento,
    'Sin respuesta':stats.resultados.sinRespuesta,
    'Generó factura':stats.resultados.generoFactura,
    'Tiene algún pendiente':stats.resultados.tienePendiente,
    'Matriculará en otro periodo':stats.resultados.matricularaOtroPeriodo,
    'No va a matricular':stats.resultados.noVaMatricular,
    'No contactar':stats.resultados.noContactar,
    'Datos de contacto incorrecto':stats.resultados.datosContactoIncorrecto,
    'Pendiente de contacto':stats.resultados.pendienteContacto
  };
  stats.noMatriculadosDetalle.estados=detalle;
  stats.noMatriculadosDetalle.total=Object.keys(detalle).reduce(function(t,k){return t+Number(detalle[k]||0);},0);

  // Canales y respuestas sí se cuentan por movimientos históricos.
  var dataS=shSeg ? shSeg.getDataRange().getValues() : [];
  var docsPermitidos={};
  lista.forEach(function(est){docsPermitidos[String(est.documento||'').trim()]=true;});
  for(var j=1;j<dataS.length;j++){
    var doc=String(dataS[j][4]||'').trim();
    if(!docsPermitidos[doc]) continue;
    var canal=String(dataS[j][10]||''),resp=String(dataS[j][14]||'');
    if(canal==='WhatsApp') stats.canales.whatsapp++;
    else if(canal==='Correo') stats.canales.correo++;
    else if(canal.indexOf('Llamada')>=0) stats.canales.llamada++;
    else stats.canales.otros++;

    if(resp==='Sí') stats.respuestas.si++;
    else if(resp==='No') stats.respuestas.no++;
    else stats.respuestas.pendiente++;
  }

  try{cache.put(cacheKey,JSON.stringify(stats),45);}catch(e){}
  return stats;
} 

// --- GENERACIÓN DE REPORTE COMPLETO ---
function generarReporteDoc(filtroResp) {
  try{
    var ssOriginal=SpreadsheetApp.getActiveSpreadsheet();
    var sheetSeg=hojaCrm_(ssOriginal,'SEGUIMIENTOS');
    var sheetEvi=hojaCrm_(ssOriginal,'EVIDENCIAS');
    var sheetAcciones=hojaCrm_(ssOriginal,'ACCIONES_PENDIENTES');
    var stats=obtenerEstadisticasAvanzadas(filtroResp);
    var dashboardData=obtenerDashboardYFiltro('Todos',filtroResp);
    var fecha=new Date(),zona=Session.getScriptTimeZone();

    var fechaActual=Utilities.formatDate(fecha,zona,'dd/MM/yyyy HH:mm');
    var opcion=(stats.opcionesResponsables||[]).find(function(o){return o.valor===filtroResp;});
    var nombreFiltro=!filtroResp||filtroResp==='Todos'?'General':(opcion?opcion.texto:'Responsable');
    var nombreBase='Reporte_Integral_CRM_'+nombreFiltro.replace(/[\\/:*?"<>|]/g,'_')+'_'+Utilities.formatDate(fecha,zona,'yyyyMMdd_HHmm');

    var nuevoSs=SpreadsheetApp.create(nombreBase);
    var hojaResumen=nuevoSs.getSheets()[0];
    hojaResumen.setName('Resumen General');

    var e=dashboardData.estadisticas||{},r=stats.resultados||{};
    var filasResumen=[
      ['REPORTE EJECUTIVO DE GESTIÓN Y SEGUIMIENTO DE MATRÍCULAS',''],
      ['Periodo:',crmFichaPeriodo_()[1]],
      ['Fecha de generación:',fechaActual],
      ['Filtro por Responsable:',nombreFiltro],
      ['',''],
      ['Indicador','Cantidad'],
      ['Total estudiantes asignados',Number(e.totales||0)],
      ['Contactados / gestionados',Number(e.gestionados||0)],
      ['Pendientes de contacto',Number(e.pendientes||0)],
      ['Matriculados',Number(e.matriculados||0)],
      ['No matriculados',Number(e.noMatriculados||0)],
      ['',''],
      ['Resultado final','Cantidad'],
      ['Sin respuesta',Number(r.sinRespuesta||0)],
      ['Generó factura',Number(r.generoFactura||0)],
      ['Tiene algún pendiente',Number(r.tienePendiente||0)],
      ['Matriculado',Number(r.matriculado||0)],
      ['Matriculará en otro periodo',Number(r.matricularaOtroPeriodo||0)],
      ['No va a matricular',Number(r.noVaMatricular||0)],
      ['No contactar',Number(r.noContactar||0)],
      ['Datos de contacto incorrecto',Number(r.datosContactoIncorrecto||0)],
      ['Terminó su plan de estudios',Number(r.terminoPlanEstudios||0)],
      ['Pendiente opción de grado',Number(r.pendienteOpcionGrado||0)],
      ['Requiere acompañamiento',Number(r.requiereAcompanamiento||0)],
      ['Pendiente de contacto',Number(r.pendienteContacto||0)],
      ['',''],
      ['NO MATRICULADOS POR RESULTADO','Cantidad / %'],
      ['Sin respuesta',Number(r.sinRespuesta||0)],
      ['Generó factura',Number(r.generoFactura||0)],
      ['Tiene algún pendiente',Number(r.tienePendiente||0)],
      ['Matriculará en otro periodo',Number(r.matricularaOtroPeriodo||0)],
      ['No va a matricular',Number(r.noVaMatricular||0)],
      ['No contactar',Number(r.noContactar||0)],
      ['Datos de contacto incorrecto',Number(r.datosContactoIncorrecto||0)],
      ['Terminó su plan de estudios',Number(r.terminoPlanEstudios||0)],
      ['Pendiente opción de grado',Number(r.pendienteOpcionGrado||0)],
      ['Requiere acompañamiento',Number(r.requiereAcompanamiento||0)],
      ['Pendiente de contacto',Number(r.pendienteContacto||0)],
      ['',''],
      ['Canal de comunicación','Interacciones'],
      ['WhatsApp',Number(stats.canales.whatsapp||0)],
      ['Correo electrónico',Number(stats.canales.correo||0)],
      ['Llamadas',Number(stats.canales.llamada||0)],
      ['Otros medios',Number(stats.canales.otros||0)],
      ['',''],
      ['Respuesta','Gestiones'],
      ['Sí',Number(stats.respuestas.si||0)],
      ['No',Number(stats.respuestas.no||0)],
      ['Pendiente',Number(stats.respuestas.pendiente||0)]
    ];

    hojaResumen.getRange(1,1,filasResumen.length,2).setValues(filasResumen);
    var totalNoMat=Number(e.noMatriculados||0);
    for(var rr=1;rr<=filasResumen.length;rr++){
      if(String(hojaResumen.getRange(rr,1).getValue())==='NO MATRICULADOS POR RESULTADO'){
        for(var z=rr+1;z<=filasResumen.length && filasResumen[z-1][0]!=='';z++){
          var cantidad=Number(hojaResumen.getRange(z,2).getValue()||0);
          hojaResumen.getRange(z,2).setValue(cantidad+' ('+(totalNoMat?((cantidad*100/totalNoMat).toFixed(1)):'0.0')+'%)');
        }
        break;
      }
    }

    hojaResumen.getRange('A1:B1').mergeAcross().setFontWeight('bold').setFontSize(14).setBackground('#17332d').setFontColor('#ffffff');
    hojaResumen.autoResizeColumns(1,2);
    hojaResumen.setFrozenRows(5);

    var dataSeg=sheetSeg?sheetSeg.getDataRange().getValues():[];
    var porNumero=seguimientosPorNumeroDocumento_(dataSeg);
    var dataE=sheetEvi?sheetEvi.getDataRange().getValues():[];
    var eviPorSeg={};
    for(var q=1;q<dataE.length;q++){
      var idS=String(dataE[q][1]||'').trim();
      if(!idS)continue;
      if(!eviPorSeg[idS])eviPorSeg[idS]=[];
      var u=String(dataE[q][9]||'').trim();
      if(u&&eviPorSeg[idS].indexOf(u)<0)eviPorSeg[idS].push(u);
    }

    var headers=[
      'Código estudiante','Documento','Nombre','Programa','Responsable',
      'Resultado final','Seguimiento final','Conclusión final','Estado de contacto',
      'Seg. 1 fecha','Seg. 1 hora','Seg. 1 canal','Seg. 1 respondió','Seg. 1 resultado','Seg. 1 conclusión','Seg. 1 mensaje enviado','Seg. 1 contacto utilizado','Seg. 1 evidencias',
      'Seg. 2 fecha','Seg. 2 hora','Seg. 2 canal','Seg. 2 respondió','Seg. 2 resultado','Seg. 2 conclusión','Seg. 2 mensaje enviado','Seg. 2 contacto utilizado','Seg. 2 evidencias',
      'Seg. 3 fecha','Seg. 3 hora','Seg. 3 canal','Seg. 3 respondió','Seg. 3 resultado','Seg. 3 conclusión','Seg. 3 mensaje enviado','Seg. 3 contacto utilizado','Seg. 3 evidencias'
    ];
    var detalle=[headers];

    (dashboardData.lista||[]).forEach(function(est){
      var pNum=porNumero[String(est.documento)||'']||{};
      var final=resultadoFinalSeguimientos_(pNum,{
        res1:est.res1||'',res2:est.res2||'',res3:est.res3||'',
        obs1:est.obs1||'',obs2:est.obs2||'',obs3:est.obs3||''
      });
      var fila=[
        String(est.codigoEstudiante||''),String(est.documento||''),String(est.nombre||''),
        String(est.programa||''),String(est.responsable||''),
        String(final.resultado||est.resultadoActual||''),String(final.numSeg||''),
        String(final.observaciones||est.conclusionActual||''),String(est.estadoGral||'')
      ];

      ['1','2','3'].forEach(function(n){
        var s=pNum[n]||null;
        if(!s){fila=fila.concat(['','','','','','','','','']);return;}
        var raw=dataSeg[s.indice]||[];
        var fechaS=raw[1] instanceof Date?Utilities.formatDate(raw[1],zona,'dd/MM/yyyy'):String(raw[1]||'');
        var horaS=raw[2] instanceof Date?Utilities.formatDate(raw[2],zona,'HH:mm:ss'):String(raw[2]||'');
        var ev=(eviPorSeg[String(s.idSeg||'')]||[]).join(' | ');
        fila=fila.concat([
          fechaS,horaS,String(raw[10]||''),String(raw[14]||''),
          String(s.resultado||s.estado||''),String(s.observaciones||''),
          String(raw[13]||''),String(raw[11]||''),ev
        ]);
      });
      detalle.push(fila);
    });

    if(detalle.length===1)detalle.push(new Array(headers.length).fill(''));

    var hd=nuevoSs.insertSheet('Detalle por Seguimientos');
    hd.getRange(1,1,detalle.length,headers.length).setValues(detalle);
    hd.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#17332d').setFontColor('#ffffff').setWrap(true);
    hd.setFrozenRows(1);
    hd.getDataRange().setVerticalAlignment('top').setWrap(true);
    hd.autoResizeColumns(1,headers.length);

    var ha=nuevoSs.insertSheet('Acciones Pendientes');
    var acciones=[['Documento','Fecha programada','Acción / Tarea','Prioridad','Estado','Responsable','Observaciones']];
    if(sheetAcciones){
      var da=sheetAcciones.getDataRange().getValues(),permitidos={};
      (dashboardData.lista||[]).forEach(function(x){permitidos[String(x.documento||'')]=true;});
      for(var a=1;a<da.length;a++){
        if(permitidos[String(da[a][1]||'').trim()]){
          acciones.push([
            String(da[a][1]||''),String(da[a][5]||''),String(da[a][4]||''),
            String(da[a][6]||''),String(da[a][8]||''),String(da[a][7]||''),
            String(da[a][9]||'')
          ]);
        }
      }
    }
    ha.getRange(1,1,acciones.length,7).setValues(acciones);
    ha.getRange(1,1,1,7).setFontWeight('bold').setBackground('#31594f').setFontColor('#ffffff');
    ha.setFrozenRows(1);
    ha.getDataRange().setWrap(true);
    ha.autoResizeColumns(1,7);

    SpreadsheetApp.flush();

    // El informe debe quedar accesible inmediatamente para quienes reciban el enlace.
    // Primero intentamos permitir edición por enlace. Si una política de Google Drive
    // lo impide, dejamos al menos visualización/descarga sin solicitud de acceso.
    var archivoReporte=DriveApp.getFileById(nuevoSs.getId());
    var permisoReporte='edicion';
    try{
      archivoReporte.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.EDIT);
    }catch(errorEdicion){
      permisoReporte='visualizacion';
      try{
        archivoReporte.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
      }catch(errorVista){
        registrarErrorSistema_('Permisos reporte',errorVista,{
          archivo:nuevoSs.getId(),
          nombre:nombreBase,
          errorEdicion:String(errorEdicion && errorEdicion.message || errorEdicion)
        });
        throw new Error('El informe fue creado, pero Google Drive no permitió habilitar el acceso mediante enlace. Revisa la política de uso compartido de la cuenta propietaria.');
      }
    }

    var idReporte=nuevoSs.getId();
    var urlDescarga='https://docs.google.com/spreadsheets/d/'+encodeURIComponent(idReporte)+'/export?format=xlsx';

    return {
      urlHoja:nuevoSs.getUrl(),
      urlDescarga:urlDescarga,
      nombre:nombreBase,
      permiso:permisoReporte
    };
  }catch(e){
    registrarErrorSistema_('Generar reporte',e,{filtro:filtroResp});
    throw e;
  }
}

// Responsables: conserva las doce columnas de la hoja original.
function columnaResponsableDatos_(datos) {
  var headers=datos[0] || [];
  var i=headers.findIndex(function(v){return /^(el )?responsable( asignado( al estudiante)?)?$/.test(String(v || '').trim().toLowerCase());});
  if(i<0) throw new Error('No se encontró la columna Responsable en la hoja datos.');
  return i;
}
function listarResponsablesModulo() {
  sincronizarResponsablesDesdeDatos();
  return listarResponsablesRegistrados_();
}
function listarResponsablesRegistrados_() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=hojaCrm_(ss,'RESPONSABLES');
  if(!sh) throw new Error('No existe la hoja RESPONSABLES.');
  var vistos=Object.create(null),lista=sh.getDataRange().getValues().slice(1).filter(function(r){return r[0];}).map(function(r){
    var id=String(r[0]).trim();vistos[id]=true;
    return {id:id,nombre:String(r[1] || ''),cargo:String(r[2] || ''),escuela:String(r[3] || ''),zona:String(r[4] || ''),cead:String(r[5] || ''),correo:String(r[6] || ''),telefono:String(r[7] || ''),firmaCorreo:String(r[8] || ''),firmaWhatsapp:String(r[9] || ''),despedida:String(r[10] || ''),activo:!['FALSE','FALSO','NO','0','INACTIVO'].includes(String(r[11]).toUpperCase().trim()),preliminar:false,version:JSON.stringify(r.slice(0,12))};
  });
  return lista;
}
function textoResponsableSeguro_(v) {
  var s=String(v || '').trim();
  if(s.length>5000) throw new Error('Uno de los campos supera 5.000 caracteres.');
  return /^[=+@-]/.test(s) ? "'"+s : s;
}
function registrarResponsableModulo(datos) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  var nombre=String(datos.nombre || '').trim(),correo=String(datos.correo || '').trim().toLowerCase();
  if(!nombre) throw new Error('El nombre es obligatorio. Los demás datos son opcionales.');
  var cargoFirma=String(datos.cargo || '').trim();
  var firmaPredeterminada='Cordialmente,\n\n'+nombre+'\n'+(cargoFirma ? cargoFirma+' - ' : '')+'UDR El Bordo';
  if(!String(datos.firmaCorreo || '').trim()) datos.firmaCorreo=firmaPredeterminada;
  if(!String(datos.firmaWhatsapp || '').trim()) datos.firmaWhatsapp=firmaPredeterminada;
  if(correo && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) throw new Error('Revisa el correo o déjalo vacío.');
  var lock=crmBloqueo_();lock.waitLock(30000);
  try {
    var sh=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'RESPONSABLES');
    if(!sh) throw new Error('No existe la hoja RESPONSABLES.');
    var filas=sh.getDataRange().getValues(),id=String(datos.id || '').trim();
    var i=id ? filas.findIndex(function(r,i){return i>0 && String(r[0]).trim()===id;}) : -1;
    if(id && i<0) throw new Error('El responsable no existe. Actualiza la lista.');
    if(i>=0 && JSON.stringify(filas[i].slice(0,12))!==datos.version) throw new Error('Los datos cambiaron. Selecciona de nuevo al responsable.');
    if(correo && filas.some(function(r,j){return j>0 && j!==i && String(r[6] || '').trim().toLowerCase()===correo;})) throw new Error('Ese correo pertenece a otro responsable registrado.');
    if(!id && listarResponsablesRegistrados_().some(function(r){return String(r.nombre).trim().toLowerCase()===nombre.toLowerCase();})) throw new Error('Ese nombre ya aparece en la lista. Selecciónalo para completar sus datos.');
    id=id || 'RESP-'+Utilities.getUuid();
    var valores=[id,nombre,datos.cargo,datos.escuela,datos.zona,datos.cead,correo,datos.telefono,datos.firmaCorreo,datos.firmaWhatsapp,datos.despedida].map(textoResponsableSeguro_).concat(i>=0 ? filas[i][11] : true);
    if(i>=0) sh.getRange(i+1,1,1,12).setValues([valores]);else sh.appendRow(valores);
    return {id:id,nombre:nombre};
  } finally {lock.releaseLock();}
}
// Solo se sirven archivos registrados en EVIDENCIAS y vinculados al seguimiento.
// Los archivos permanecen privados en Drive. El visor los sirve desde Apps Script usando la identidad
// de la implementación, por lo que los usuarios autorizados de la Web App pueden verlos aunque entren
// con correos diferentes, siempre que la implementación esté configurada como "Ejecutar como: Yo".
function registrosEvidenciasSeguimiento_(idSeguimiento) {
  idSeguimiento=String(idSeguimiento||'').trim();
  var cache=CacheService.getScriptCache(),key='evi_meta_'+idSeguimiento+'_'+versionCacheLecturas_(),cached=cache.get(key);
  if(cached){try{return JSON.parse(cached);}catch(e){}}
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=hojaCrm_(ss,'SEGUIMIENTOS');
  var seguimiento=sh && sh.getDataRange().getValues().slice(1).find(function(r){return String(r[0])===idSeguimiento;});
  if(!seguimiento) throw new Error('El seguimiento no existe.');
  var evi=hojaCrm_(ss,'EVIDENCIAS');
  var registros=evi ? evi.getDataRange().getValues().slice(1).filter(function(r){return String(r[1])===idSeguimiento && String(r[2]).trim()===String(seguimiento[4]).trim();}).map(function(r){return {id:String(r[0]),nombre:String(r[7]||'Evidencia'),mime:String(r[11]||''),archivo:String(r[8]||'').trim()||idArchivoEvidencia_(r[9])};}) : [];
  if(!registros.length){var archivo=idArchivoEvidencia_(seguimiento[9]);if(archivo)registros.push({id:'LEGADO-'+idSeguimiento,nombre:'Evidencia del seguimiento',mime:'',archivo:archivo});}
  try{cache.put(key,JSON.stringify(registros),60);}catch(e){}
  return registros;
}
function idArchivoEvidencia_(url) {
  var s=String(url || '');
  if(/\/folders\//i.test(s)) return '';
  var match=s.match(/\/file\/d\/([\w-]+)/) || s.match(/[?&]id=([\w-]+)/);
  return match ? match[1] : '';
}
function listarEvidenciasSeguimiento(idSeguimiento) {
  return registrosEvidenciasSeguimiento_(idSeguimiento).map(function(r){return {id:r.id,nombre:r.nombre,mime:r.mime};});
}
function obtenerContenidoEvidencia(idSeguimiento,idEvidencia) {
  var registro=registrosEvidenciasSeguimiento_(idSeguimiento).find(function(r){return r.id===String(idEvidencia);});
  if(!registro || !registro.archivo) throw new Error('No se encontró un archivo registrado para esta evidencia.');
  var archivo;
  try {archivo=DriveApp.getFileById(registro.archivo);} catch(e) {throw new Error('La cuenta que ejecuta el formulario no tiene acceso al archivo, o fue eliminado.');}
  if(archivo.isTrashed()) throw new Error('Esta evidencia está en la papelera.');
  if(archivo.getSize()>15*1024*1024) throw new Error('Esta evidencia supera los 15 MB admitidos por el visor.');
  var blob=archivo.getBlob(),bytes=blob.getBytes();
  if(bytes.length>15*1024*1024) throw new Error('Esta evidencia supera los 15 MB admitidos por el visor.');
  return {nombre:archivo.getName(),mime:blob.getContentType(),base64:Utilities.base64Encode(bytes)};
}

// Catálogo del filtro: siempre proviene de la columna Responsable de datos.
function claveFiltroResponsable_(valor){return 'R|'+String(valor == null ? '' : valor).trim();}
function coincideFiltroResponsable_(valor,filtro){
 if(!filtro||filtro==='Todos')return true;var raw=String(filtro).replace(/^R\|/,''),autor=crmResolverAutor_(raw),origen=crmResolverAutor_(valor);return autor&&origen?autor.id===origen.id:String(valor==null?'':valor).trim()===raw;
}
function opcionesResponsablesDatos_(data,mapa){
 var col=columnaResponsableDatos_(data),grupos=Object.create(null);
 data.slice(1).forEach(function(r){if(!r[0])return;var raw=String(r[col]==null?'':r[col]).trim(),autor=crmResolverAutor_(raw),base=autor?autor.id:raw,clave=claveFiltroResponsable_(base);if(!grupos[clave])grupos[clave]={valor:clave,texto:autor?autor.nombre+(autor.cargo?' - '+autor.cargo:''):(raw||'Sin responsable asignado'),asignacion:base,idResponsable:autor?autor.id:'',cantidad:0};grupos[clave].cantidad++;});return Object.keys(grupos).map(function(k){return grupos[k];}).sort(function(a,b){return a.texto.localeCompare(b.texto);});
}

function normalizarTexto_(valor) {
  return String(valor == null ? '' : valor)
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function normalizarNombreResponsable_(valor){return String(valor || '').trim().replace(/\s+/g,' ').toLocaleLowerCase();}
function sincronizarResponsablesDesdeDatos() {
  var lock=crmBloqueo_();lock.waitLock(30000);
  try {
    var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=hojaCrm_(ss,'RESPONSABLES'),shD=hojaCrm_(ss,'datos');
    if(!sh || !shD) throw new Error('Se requieren las hojas RESPONSABLES y datos.');
    var registros=sh.getDataRange().getValues(),datos=shD.getDataRange().getValues(),col=columnaResponsableDatos_(datos);
    var cabecera=String((registros[0] || [])[12] || '');
    if(cabecera && cabecera!=='referencias_origen') throw new Error('La columna M de RESPONSABLES está ocupada. No se modificó el catálogo.');
    var porId=Object.create(null),porNombre=Object.create(null),alias=Object.create(null),cambios=[],nuevos=[],mapa=Object.create(null);
    function agregar(m,k,registro){if(!k)return;if(m[k] && m[k]!==registro) m[k]=false;else if(m[k]!==false)m[k]=registro;}
    registros.slice(1).forEach(function(r,j){
      var id=String(r[0] || '').trim();if(!id)return;
      if(Object.prototype.hasOwnProperty.call(porId,id)) throw new Error('ID duplicado en RESPONSABLES: '+id);
      var origen=[];
      if(r[12]){try{origen=JSON.parse(String(r[12]));if(!Array.isArray(origen))throw new Error();}catch(e){throw new Error('Referencias de origen inválidas para '+id);}}
      var item={fila:j+2,values:r.slice(0,12),id:id,origen:origen};
      porId[id]=item;agregar(porNombre,normalizarNombreResponsable_(r[1]),item);
      origen.forEach(function(v){agregar(alias,normalizarNombreResponsable_(v),item);});
    });
    function resolver(raw){
      if(porId[raw])return porId[raw];
      var key=normalizarNombreResponsable_(raw);
      if(alias[key]===false || porNombre[key]===false)throw new Error('Hay varias fichas para '+raw+'. Revisa esos responsables antes de sincronizar.');
      return alias[key] || porNombre[key];
    }
    datos.slice(1).forEach(function(r){
      var raw=String(r[col] || '').trim();if(!raw)return;
      var item=resolver(raw);
      if(!item){
        item={fila:0,id:'RESP-'+Utilities.getUuid(),values:[],origen:[raw]};
        item.values=[item.id,textoResponsableSeguro_(raw),'','','','','','','','','',true];
        nuevos.push(item);porId[item.id]=item;agregar(porNombre,normalizarNombreResponsable_(raw),item);agregar(alias,normalizarNombreResponsable_(raw),item);
      }
      // Las versiones previas pudieron usar el propio nombre como id.
      if(item.id===String(item.values[1] || '').trim()){
        var viejo=item.id;item.id='RESP-'+Utilities.getUuid();item.values[0]=item.id;
        if(item.origen.indexOf(viejo)<0)item.origen.push(viejo);
        mapa[viejo]=item.id;
        if(item.fila && cambios.indexOf(item)<0)cambios.push(item);
      }
      if(raw!==item.id && item.origen.indexOf(raw)<0){item.origen.push(raw);if(item.fila && cambios.indexOf(item)<0)cambios.push(item);}
      mapa[raw]=item.id;
    });
    Object.keys(porId).forEach(function(k){var item=porId[k];item.origen.forEach(function(v){var ref=String(v).trim();if((porId[ref] && porId[ref]!==item) || (mapa[ref] && mapa[ref]!==item.id))throw new Error('Referencia ambigua de responsable: '+ref);mapa[ref]=item.id;});});
    // Catálogo y referencias se guardan antes de actualizar las relaciones.
    if(!cabecera){if(sh.getMaxColumns()<13)sh.insertColumnsAfter(sh.getMaxColumns(),13-sh.getMaxColumns());sh.getRange(1,13).setValue('referencias_origen');}
    cambios.forEach(function(item){while(item.values.length<12)item.values.push('');sh.getRange(item.fila,1,1,13).setValues([item.values.concat(JSON.stringify(item.origen))]);});
    nuevos.forEach(function(item){sh.appendRow(item.values.concat(JSON.stringify(item.origen)));});
    var actualizados=0;
    // En la hoja datos la columna Responsable SIEMPRE queda con el nombre visible, nunca con RESP-...
    datos.slice(1).forEach(function(r,j){
      var raw=String(r[col] || '').trim();
      if(!raw)return;
      var item=resolver(raw);
      if(!item && mapa[raw] && porId[mapa[raw]]) item=porId[mapa[raw]];
      if(item){
        var nombreVisible=String(item.values[1] || '').trim();
        if(nombreVisible && raw!==nombreVisible){shD.getRange(j+2,col+1).setValue(nombreVisible);actualizados++;}
      }
    });
    // En hojas operativas el responsable se guarda SIEMPRE con nombre visible, nunca con RESP-...
    function actualizarNombreVisible(hoja,filas,indice){
      if(!hoja)return;
      filas.slice(1).forEach(function(r,j){
        var raw=String(r[indice] || '').trim();
        if(!raw)return;
        var item=resolver(raw);
        if(!item && mapa[raw] && porId[mapa[raw]]) item=porId[mapa[raw]];
        if(item){
          var nombreVisible=String(item.values[1] || '').trim();
          if(nombreVisible && raw!==nombreVisible){
            hoja.getRange(j+2,indice+1).setValue(nombreVisible);
            actualizados++;
          }
        }
      });
    }
    [['ACCIONES_PENDIENTES',7]].forEach(function(par){
      var hoja=hojaCrm_(ss,par[0]);
      if(hoja) actualizarNombreVisible(hoja,hoja.getDataRange().getValues(),par[1]);
    });
    return {registrados:nuevos.length,actualizados:actualizados};
  } finally {lock.releaseLock();}
}

// Almacenamiento integrado. Las funciones originales reciben una vista del periodo,
// pero cada registro se guarda en tablas compartidas y la ficha personal es única.
var CRM_PERIODO_='',CRM_BASE_='2026-16-05',CRM_FICHA_=null,CRM_HISTORICO_=null;
var CRM_LOCK_HELD_=false,CRM_STORE_=null,CRM_SCHEMA_READY_=null;
var CRM_READ_VERSION_=null,CRM_INVALIDATE_=false;
var CRM_TABLAS_=['datos','SEGUIMIENTOS','EVIDENCIAS','ACCIONES_PENDIENTES','LOTES_CONTACTO'];
var CRM_EP_HEADERS_=['periodo','documento','responsable','resultado_final','conclusion','codigo_estudiante','condicion_contacto','obs1','obs2','obs3','res1','res2','res3','ultima_gestion'];
var CRM_DATA_HEADERS_=['id_estudiante','nombre','nombre_zona','nombrecead','escuela','pro_descripcion','correo1','correo2','telefono_fijo','telefono_movil','Responsable','Conclusión Seg 1','Conclusión Seg 2','Conclusión Seg 3','Resultado Seg 1','Resultado Seg 2','Resultado Seg 3','Código estudiante','Periodo último resultado','Último resultado','Último registro'];
var CRM_IMPORT_HEADERS_=['id_importacion','fecha','periodo','filas_unicas','nuevos_periodo','actualizados','duplicados_omitidos','usuario','huella'];
var CRM_RESTR_HEADERS_=['documento','condicion','periodo_origen','registrada_el'];
var CRM_WIDTHS_={SEGUIMIENTOS:26,EVIDENCIAS:16,ACCIONES_PENDIENTES:11,LOTES_CONTACTO:12};
function crmDocumento_(v){return String(v==null?'':v).trim().toUpperCase();}
function crmTextoCarga_(v){var t=String(v==null?'':v).trim();return /^(--+|n\/a|null|undefined)$/i.test(t)?'':t;}
function crmCeldaSegura_(v){return typeof v==='string' && /^[=+@-]/.test(v)?"'"+v:v;}
function crmHuella_(v){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(v)).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');}
function crmBloqueo_(){return CRM_LOCK_HELD_?{waitLock:function(){},tryLock:function(){return true;},releaseLock:function(){}}:LockService.getScriptLock();}
function crmIntegrado_(){if(CRM_SCHEMA_READY_===null)CRM_SCHEMA_READY_=PropertiesService.getScriptProperties().getProperty('CRM_ESQUEMA_INTEGRADO')==='2';return CRM_SCHEMA_READY_;}
function crmVersionGlobal_(){if(CRM_READ_VERSION_===null)CRM_READ_VERSION_=PropertiesService.getScriptProperties().getProperty('CACHE_DATOS_VERSION')||'0';return CRM_READ_VERSION_;}
function crmInvalidarReal_(){var p=PropertiesService.getScriptProperties();p.setProperty('CACHE_DATOS_VERSION',String(Number(p.getProperty('CACHE_DATOS_VERSION')||0)+1));CRM_READ_VERSION_=null;}
function invalidarCacheLecturas_(){if(CRM_LOCK_HELD_)CRM_INVALIDATE_=true;else crmInvalidarReal_();}
function crmLeerPeriodos_(){var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('PERIODOS');return sh?sh.getDataRange().getDisplayValues().slice(1).filter(function(r){return r[0];}):[[CRM_BASE_,'2026 · 16-05','Abierto'].concat(CRM_TABLAS_)];}
function crmFichaPeriodo_(p){p=String(p||CRM_PERIODO_||CRM_BASE_);if(CRM_FICHA_&&CRM_FICHA_[0]===p)return CRM_FICHA_;CRM_FICHA_=crmLeerPeriodos_().find(function(r){return r[0]===p;});if(!CRM_FICHA_)throw new Error('Selecciona un periodo registrado.');return CRM_FICHA_;}
function crmEstado_(){if(!CRM_STORE_)CRM_STORE_={tablas:Object.create(null),vistas:Object.create(null),docs:Object.create(null)};return CRM_STORE_;}
function crmTabla_(nombre){
  var state=crmEstado_();if(state.tablas[nombre])return state.tablas[nombre];
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);if(!sh)throw new Error('Falta la tabla '+nombre+'. Ejecuta migrarSistemaIntegradoCRM.');
  var key='crm2:tabla:'+nombre+':'+crmVersionGlobal_(),values=CRM_LOCK_HELD_?null:crmCacheLeer_(key);
  if(!values){values=sh.getDataRange().getValues();if(!CRM_LOCK_HELD_)crmCacheGuardar_(key,values);}
  var t={nombre:nombre,sh:sh,headers:values[0]||[],records:[],headerDirty:false};
  t.records=values.slice(1).map(function(r,i){return {values:r.slice(),physical:i+2,dirty:false,deleted:false};});state.tablas[nombre]=t;return t;
}
function crmRecord_(tabla,values){var r={values:values.slice(),physical:0,dirty:true,deleted:false};tabla.records.push(r);return r;}
function crmIndiceMaestro_(){var s=crmEstado_();if(!s.masterIndex){s.masterIndex=Object.create(null);crmTabla_('datos').records.forEach(function(r){if(!r.deleted&&r.values[0])s.masterIndex[crmDocumento_(r.values[0])]=r;});}return s.masterIndex;}
function crmIndiceAsignacion_(){var s=crmEstado_();if(!s.epIndex){s.epIndex=Object.create(null);crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(!r.deleted&&r.values[0]&&r.values[1])s.epIndex[r.values[0]+'|'+crmDocumento_(r.values[1])]=r;});}return s.epIndex;}
function crmMarcarDoc_(doc){doc=crmDocumento_(doc);if(doc)crmEstado_().docs[doc]=true;CRM_HISTORICO_=null;}
function hojaCrm_(ss,nombre){
  if(CRM_TABLAS_.indexOf(nombre)<0)return ss.getSheetByName(nombre);
  if(!crmIntegrado_())throw new Error('Primero ejecuta migrarSistemaIntegradoCRM para integrar los periodos. Las hojas anteriores se conservan como respaldo.');
  var s=crmEstado_(),key=(CRM_PERIODO_||CRM_BASE_)+'|'+nombre;
  if(!s.vistas[key])s.vistas[key]=new CrmVista_(nombre,CRM_PERIODO_||CRM_BASE_);return s.vistas[key];
}
function CrmVista_(nombre,periodo){
  this.nombre=nombre;this.periodo=periodo;this.width=nombre==='datos'?18:CRM_WIDTHS_[nombre];this.entries=[];
  var self=this;
  if(nombre==='datos'){
    this.headers=CRM_DATA_HEADERS_.slice(0,18);var maestro=crmIndiceMaestro_();
    crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(ep){if(ep.deleted||ep.values[0]!==periodo)return;var m=maestro[crmDocumento_(ep.values[1])];if(!m)throw new Error('Asignación sin ficha: '+ep.values[1]);self.entries.push({master:m,ep:ep});});
  }else{
    this.table=crmTabla_(nombre);this.headers=this.table.headers.slice(0,this.width);
    this.entries=this.table.records.filter(function(r){return !r.deleted&&String(r.values[self.width]||'')===periodo;});
  }
}
CrmVista_.prototype.row=function(index){
  if(index===1)return this.headers.slice();var e=this.entries[index-2];if(!e)return Array(this.width).fill('');
  if(this.nombre!=='datos')return Array.from({length:this.width},function(_,i){return e.values[i]==null?'':e.values[i];});
  var r=e.master.values.slice(0,18);while(r.length<18)r.push('');
  var p=e.ep.values;r[10]=p[2]||'';for(var j=0;j<3;j++){r[11+j]=p[7+j]||'';r[14+j]=p[10+j]||'';}return r;
};
function crmIgualCelda_(a,b){return a instanceof Date&&b instanceof Date?a.getTime()===b.getTime():a===b;}
CrmVista_.prototype.put=function(row,col,value){
  if(row===1){this.headers[col-1]=value;return;}
  while(this.entries.length<row-1){
    if(this.nombre==='datos')this.entries.push({pending:Array(18).fill(''),master:null,ep:null});
    else this.entries.push(crmRecord_(this.table,Array(this.width).fill('').concat(this.periodo)));
  }
  var e=this.entries[row-2];
  if(this.nombre!=='datos'&&crmIgualCelda_(e.values[col-1],value))return;
  if(this.nombre==='datos'&&e.master&&crmIgualCelda_(this.row(row)[col-1],value))return;
  if(this.nombre!=='datos'){e.values[col-1]=value;e.values[this.width]=this.periodo;e.dirty=true;crmMarcarDoc_(e.values[this.nombre==='SEGUIMIENTOS'?4:(this.nombre==='EVIDENCIAS'?2:1)]);return;}
  if(!e.master){
    if(col!==1){e.pending[col-1]=value;return;}
    var doc=crmDocumento_(value);if(!doc)throw new Error('Documento obligatorio.');
    var mi=crmIndiceMaestro_(),ei=crmIndiceAsignacion_(),key=this.periodo+'|'+doc;
    if(ei[key])throw new Error('El estudiante ya pertenece al periodo. Revisa de nuevo el listado.');
    e.master=mi[doc]||crmRecord_(crmTabla_('datos'),Array(21).fill(''));e.master.values[0]=doc;mi[doc]=e.master;
    e.ep=crmRecord_(crmTabla_('ESTUDIANTES_PERIODO'),[this.periodo,doc,'','','','','',...Array(7).fill('')]);ei[key]=e.ep;
  }
  var d=crmDocumento_(e.master.values[0]);
  if(col===1){if(crmDocumento_(value)!==d)throw new Error('No se puede cambiar la identidad de una ficha existente.');}
  else if(col<=10||col===18){e.master.values[col-1]=value;e.master.dirty=true;}
  else if(col===11){e.ep.values[2]=value;e.ep.dirty=true;}
  else if(col>=12&&col<=17){e.ep.values[col-5]=value;e.ep.dirty=true;}
  crmMarcarDoc_(d);
};
CrmVista_.prototype.getLastRow=function(){return this.entries.length+1;};
CrmVista_.prototype.getLastColumn=function(){return this.width;};
CrmVista_.prototype.getMaxRows=function(){return Math.max(1000,this.getLastRow());};
CrmVista_.prototype.getMaxColumns=function(){return this.width;};
CrmVista_.prototype.getName=function(){return this.nombre;};
CrmVista_.prototype.getDataRange=function(){return this.getRange(1,1,this.getLastRow(),this.width);};
CrmVista_.prototype.getRange=function(r,c,n,w){
  if(typeof r==='string'){var m=r.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);if(!m)throw new Error('Rango no admitido: '+r);function numero(s){return s.split('').reduce(function(a,x){return a*26+x.charCodeAt(0)-64;},0);}return new CrmRango_(this,+m[2],numero(m[1]),m[4]?+m[4]-m[2]+1:1,m[3]?numero(m[3])-numero(m[1])+1:1);}
  return new CrmRango_(this,r,c,n||1,w||1);
};
CrmVista_.prototype.appendRow=function(r){this.getRange(this.getLastRow()+1,1,1,r.length).setValues([r]);return this;};
CrmVista_.prototype.deleteRow=function(n){if(n<2||n>this.getLastRow())throw new Error('Fila no válida.');if(this.nombre==='datos')throw new Error('No se elimina una ficha desde una vista de periodo.');var e=this.entries.splice(n-2,1)[0];e.deleted=true;e.dirty=true;crmMarcarDoc_(e.values[this.nombre==='SEGUIMIENTOS'?4:(this.nombre==='EVIDENCIAS'?2:1)]);};
['insertRowsAfter','insertColumnsAfter','setFrozenRows','hideSheet'].forEach(function(n){CrmVista_.prototype[n]=function(){return this;};});
function CrmRango_(view,row,col,n,w){this.view=view;this.row=row;this.col=col;this.n=n;this.w=w;}
CrmRango_.prototype.getValues=function(){var self=this;return Array.from({length:this.n},function(_,i){var r=self.view.row(self.row+i);return Array.from({length:self.w},function(_,j){return r[self.col+j-1]==null?'':r[self.col+j-1];});});};
CrmRango_.prototype.getDisplayValues=function(){return this.getValues().map(function(r){return r.map(function(v){return v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm:ss'):String(v==null?'':v);});});};
CrmRango_.prototype.getValue=function(){return this.getValues()[0][0];};
CrmRango_.prototype.getDisplayValue=function(){return this.getDisplayValues()[0][0];};
CrmRango_.prototype.setValues=function(rows){if(rows.length!==this.n)throw new Error('Cantidad de filas incorrecta.');for(var i=0;i<this.n;i++){if(rows[i].length!==this.w)throw new Error('Cantidad de columnas incorrecta.');for(var j=0;j<this.w;j++)this.view.put(this.row+i,this.col+j,rows[i][j]);}return this;};
CrmRango_.prototype.setValue=function(v){return this.setValues(Array.from({length:this.n},function(){return Array(this.w).fill(v);},this));};
CrmRango_.prototype.clearContent=function(){return this.setValue('');};
CrmRango_.prototype.getRow=function(){return this.row;};
CrmRango_.prototype.createTextFinder=function(text){var range=this,entire=false,sensitive=false;var f={matchEntireCell:function(v){entire=v;return f;},matchCase:function(v){sensitive=v;return f;},findAll:function(){var results=[],q=String(text);if(!sensitive)q=q.toLowerCase();range.getDisplayValues().forEach(function(r,i){r.forEach(function(v,j){v=sensitive?v:v.toLowerCase();if(entire?v===q:v.indexOf(q)>=0)results.push(new CrmRango_(range.view,range.row+i,range.col+j,1,1));});});return results;},findNext:function(){return f.findAll()[0]||null;}};return f;};
['setNumberFormat','setBackground','setFontColor','setFontWeight','setWrap','setVerticalAlignment'].forEach(function(n){CrmRango_.prototype[n]=function(){return this;};});
function crmCapacidad_(sh,rows,cols){var mr=sh.getMaxRows(),mc=sh.getMaxColumns();if(rows>mr)sh.insertRowsAfter(mr,rows-mr);if(cols>mc)sh.insertColumnsAfter(mc,cols-mc);}
function crmEscribirRaw_(sh,inicio,rows,width){if(!rows.length)return;crmCapacidad_(sh,inicio+rows.length-1,width);for(var i=0;i<rows.length;i+=500){var bloque=rows.slice(i,i+500).map(function(r){return Array.from({length:width},function(_,j){return crmCeldaSegura_(r[j]==null?'':r[j]);});});sh.getRange(inicio+i,1,bloque.length,width).setValues(bloque);}}
function crmResumenDoc_(doc){
  var master=crmIndiceMaestro_()[doc];if(!master)return;
  var state=crmEstado_();
  if(!state.epPorDoc){state.epPorDoc=Object.create(null);crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(r.deleted)return;var d=crmDocumento_(r.values[1]);(state.epPorDoc[d]||(state.epPorDoc[d]=[])).push(r);});}
  if(!state.segPorDoc){state.segPorDoc=Object.create(null);crmTabla_('SEGUIMIENTOS').records.forEach(function(r,i){if(r.deleted)return;var d=crmDocumento_(r.values[4]);(state.segPorDoc[d]||(state.segPorDoc[d]=[])).push({r:r,index:i});});}
  var asignaciones=state.epPorDoc[doc]||[],segDoc=state.segPorDoc[doc]||[];
  asignaciones.forEach(function(r){if(!r.dirty)return;var p=r.values,final=resultadoFinalBloqueDatos_(p.slice(10,13),p.slice(7,10));p[3]=final.resultado;p[4]=final.observaciones;p[5]=master.values[17]||'';});
  var ult=null;segDoc.forEach(function(item){var r=item.r,ts=marcaTiempoSeguimiento_(r.values,item.index);if(!ult||ts>=ult.ts)ult={ts:ts,periodo:r.values[26],resultado:normalizarResultadoGestion_(r.values[15]),fecha:r.values[24]||r.values[3]||'',observaciones:r.values[17]||''};});
  var anteriores=asignaciones.filter(function(r){return r.values[3];}).sort(function(a,b){return String(b.values[0]).localeCompare(String(a.values[0]),undefined,{numeric:true});});
  var ultimaAsignacion=ult?asignaciones.find(function(r){return r.values[0]===ult.periodo;}):anteriores[0];
  if(ultimaAsignacion){var p=ultimaAsignacion.values;master.values[10]=p[2];for(var j=0;j<3;j++){master.values[11+j]=p[7+j]||'';master.values[14+j]=p[10+j]||'';}master.values[18]=p[0];master.values[19]=p[3]||'';master.values[20]=ult?ult.fecha:p[13]||'';master.dirty=true;}
  if(!ultimaAsignacion){for(var c=11;c<17;c++)master.values[c]='';var ingreso=asignaciones.slice().sort(function(a,b){return String(b.values[0]).localeCompare(String(a.values[0]),undefined,{numeric:true});})[0];master.values[10]=ingreso?ingreso.values[2]||'':'';master.values[18]='';master.values[19]='';master.values[20]='';master.dirty=true;}
  var porPeriodo=Object.create(null);segDoc.forEach(function(item){var r=item.r,periodo=r.values[26],ts=marcaTiempoSeguimiento_(r.values,item.index);if(!porPeriodo[periodo]||ts>=porPeriodo[periodo].ts)porPeriodo[periodo]={ts:ts,fecha:r.values[24]||r.values[3]||''};});asignaciones.forEach(function(r){var f=porPeriodo[r.values[0]];if(r.values[13]!== (f?f.fecha:'')){r.values[13]=f?f.fecha:'';r.dirty=true;}});
  var noContactar=asignaciones.some(function(r){return r.values.slice(10,13).some(function(x){return normalizarResultadoGestion_(x)==='No contactar';});});
  if(!noContactar)noContactar=segDoc.some(function(item){return normalizarResultadoGestion_(item.r.values[15])==='No contactar';});
  if(noContactar){var restr=crmTabla_('RESTRICCIONES_CONTACTO');if(!restr.records.some(function(r){return !r.deleted&&crmDocumento_(r.values[0])===doc;}))crmRecord_(restr,[doc,'No contactar',CRM_PERIODO_||CRM_BASE_,new Date()]);}
}
function crmCacheLeer_(key){try{var cache=CacheService.getScriptCache(),n=Number(cache.get(key+':n'));if(!n||n>120)return null;var keys=Array.from({length:n},function(_,i){return key+':'+i;}),partes=cache.getAll(keys);if(keys.some(function(k){return partes[k]==null;}))return null;return JSON.parse(keys.map(function(k){return partes[k];}).join(''),function(k,v){return v&&typeof v==='object'&&Object.keys(v).length===1&&typeof v.__crmDate==='number'?new Date(v.__crmDate):v;});}catch(e){return null;}}
function crmCacheGuardar_(key,value){try{var text=JSON.stringify(value,function(k,v){return this[k] instanceof Date?{__crmDate:this[k].getTime()}:v;});if(text.length>2800000)return;var partes={},n=Math.ceil(text.length/24000);for(var i=0;i<n;i++)partes[key+':'+i]=text.slice(i*24000,(i+1)*24000);partes[key+':n']=String(n);CacheService.getScriptCache().putAll(partes,60);}catch(e){}}

function obtenerPeriodosCRM(){var ss=SpreadsheetApp.getActiveSpreadsheet();return {actual:CRM_PERIODO_||CRM_BASE_,instalado:crmIntegrado_(),integrado:true,periodos:crmLeerPeriodos_().map(function(r){return {id:r[0],nombre:r[1],estado:r[2]};}),url:ss.getUrl()};}
function crmHojaReal_(ss,nombre,headers){var sh=ss.getSheetByName(nombre);if(!sh)sh=ss.insertSheet(nombre);crmCapacidad_(sh,Math.max(2,sh.getLastRow()),headers.length);return sh;}
function crmReemplazarTabla_(ss,nombre,headers,rows){var sh=crmHojaReal_(ss,nombre,headers),oldRows=sh.getLastRow(),oldCols=sh.getLastColumn();crmEscribirRaw_(sh,1,[headers].concat(rows),headers.length);if(oldRows>rows.length+1)sh.getRange(rows.length+2,1,oldRows-rows.length-1,Math.max(oldCols,headers.length)).clearContent();if(oldCols>headers.length)sh.getRange(1,headers.length+1,rows.length+1,oldCols-headers.length).clearContent();sh.setFrozenRows(1);sh.getRange(1,1,1,headers.length).setBackground('#173f30').setFontColor('#ffffff').setFontWeight('bold');return sh;}
function migrarSistemaIntegradoCRM(){
  var lock=crmBloqueo_();lock.waitLock(30000);
  try{
    if(crmIntegrado_())return obtenerPeriodosCRM();
    var ss=SpreadsheetApp.getActiveSpreadsheet(),props=PropertiesService.getScriptProperties(),backupId=props.getProperty('CRM_RESPALDO_MIGRACION_V2');
    if(!backupId){var backup=ss.copy('RESPALDO CRM antes de integración '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmmss'));backupId=backup.getId();props.setProperty('CRM_RESPALDO_MIGRACION_V2',backupId);}
    // Un reintento siempre parte del mismo respaldo, incluso si una escritura anterior falló.
    var origen=SpreadsheetApp.openById(backupId),periodSheet=origen.getSheetByName('PERIODOS');
    var periodos=periodSheet?periodSheet.getDataRange().getDisplayValues().slice(1).filter(function(r){return r[0];}):[[CRM_BASE_,'2026 · 16-05','Abierto'].concat(CRM_TABLAS_)];
    var master=Object.create(null),asignaciones=[],tables={},cabeceras={},restrictionRows=[],ids={},codes=Object.create(null);
    Object.keys(CRM_WIDTHS_).forEach(function(n){tables[n]=[];ids[n]=Object.create(null);var base=origen.getSheetByName(n);if(!base)throw new Error('Falta '+n+' en el respaldo.');cabeceras[n]=base.getRange(1,1,1,CRM_WIDTHS_[n]).getDisplayValues()[0].concat('periodo');});
    var restrictionSheet=origen.getSheetByName('RESTRICCIONES_CONTACTO');if(restrictionSheet)restrictionRows=restrictionSheet.getDataRange().getValues().slice(1).filter(function(r){return r[0];}).map(function(r){return r.slice(0,4);});
    periodos.sort(function(a,b){return a[0].localeCompare(b[0],undefined,{numeric:true});}).forEach(function(f){
      var sh=origen.getSheetByName(f[3]||'datos');if(!sh)throw new Error('Falta el listado de '+f[0]);var data=sh.getDataRange().getValues(),seen=Object.create(null),segSheet=origen.getSheetByName(f[4]||'SEGUIMIENTOS'),seguimientos=segSheet?segSheet.getDataRange().getValues():[],segMap=seguimientosPorNumeroDocumento_(seguimientos),ultimos=Object.create(null);seguimientos.slice(1).forEach(function(s,i){var d=crmDocumento_(s[4]),ts=marcaTiempoSeguimiento_(s,i);if(!ultimos[d]||ts>=ultimos[d].ts)ultimos[d]={ts:ts,fecha:s[24]||s[3]||''};});
      data.slice(1).forEach(function(r){
        var doc=crmDocumento_(r[0]);if(!doc)return;if(seen[doc])throw new Error('Documento duplicado en '+sh.getName()+': '+doc);seen[doc]=true;
        var m=master[doc]||Array(21).fill('');m[0]=doc;
        for(var j=1;j<10;j++){var t=crmTextoCarga_(r[j]);if(t)m[j]=t;}
        if(!m[17]){var candidato=String(r[17]||'');if(!candidato||codes[candidato])candidato=generarCodigoEstudianteDisponible_(codes);m[17]=candidato;codes[candidato]=true;}
        master[doc]=m;
        var final=resultadoFinalSeguimientos_(segMap[doc]||{},{res1:r[14],res2:r[15],res3:r[16],obs1:r[11],obs2:r[12],obs3:r[13]});
        for(var bloque=1;bloque<=3;bloque++){var item=(segMap[doc]||{})[String(bloque)];if(item){r[10+bloque]=item.observaciones||'';r[13+bloque]=item.resultado||item.estado||'';}}
        var res=normalizarResultadoGestion_(final.resultado),ultimoSeg=ultimos[doc]||null;
        asignaciones.push([f[0],doc,r[10]||'',res,final.observaciones||'',m[17],'',r[11]||'',r[12]||'',r[13]||'',r[14]||'',r[15]||'',r[16]||'',ultimoSeg?ultimoSeg.fecha:'']);
        if(res && (!m._ts || (ultimoSeg&&ultimoSeg.ts>=m._ts) || (!ultimoSeg&&!m[20]))){m._ts=ultimoSeg?ultimoSeg.ts:0;m[10]=r[10]||'';for(var k=0;k<3;k++){m[11+k]=r[11+k]||'';m[14+k]=r[14+k]||'';}m[18]=f[0];m[19]=res;m[20]=ultimoSeg?ultimoSeg.fecha:'';}
        if(r.slice(14,17).some(function(x){return normalizarResultadoGestion_(x)==='No contactar';}))restrictionRows.push([doc,'No contactar',f[0],new Date()]);
      });
      Object.keys(CRM_WIDTHS_).forEach(function(n){var pos=CRM_TABLAS_.indexOf(n),source=origen.getSheetByName(f[3+pos]||n),width=CRM_WIDTHS_[n];if(!source)return;
        source.getDataRange().getValues().slice(1).forEach(function(r){if(!r[0])return;var key=f[0]+'|'+r[0];if(ids[n][key])throw new Error('Identificador duplicado en '+n+': '+r[0]);ids[n][key]=true;var fila=Array.from({length:width},function(_,i){return r[i]==null?'':r[i];});tables[n].push(fila.concat(f[0]));if(n==='SEGUIMIENTOS'&&normalizarResultadoGestion_(r[15])==='No contactar')restrictionRows.push([crmDocumento_(r[4]),'No contactar',f[0],r[24]||new Date()]);});
      });
    });
    var restrMap=Object.create(null);restrictionRows.forEach(function(r){restrMap[crmDocumento_(r[0])]=r;});
    asignaciones.forEach(function(r){r[6]=restrMap[r[1]]?'No contactar':(['Terminó su plan de estudios','Pendiente opción de grado'].indexOf(r[3])>=0?'Revisión académica':'Disponible');});
    // Todas las comprobaciones se completan antes de sustituir las tablas activas.
    props.setProperty('CRM_MIGRACION_V2_ESTADO','GUARDANDO');
    crmReemplazarTabla_(ss,'datos',CRM_DATA_HEADERS_,Object.keys(master).sort().map(function(d){return master[d];}));
    crmReemplazarTabla_(ss,'ESTUDIANTES_PERIODO',CRM_EP_HEADERS_,asignaciones);
    Object.keys(CRM_WIDTHS_).forEach(function(n){crmReemplazarTabla_(ss,n,cabeceras[n],tables[n]);});
    crmReemplazarTabla_(ss,'RESTRICCIONES_CONTACTO',CRM_RESTR_HEADERS_,Object.keys(restrMap).map(function(d){return restrMap[d];}));
    crmReemplazarTabla_(ss,'PERIODOS',['periodo','etiqueta','estado','hoja_datos','hoja_seguimientos','hoja_evidencias','hoja_acciones','hoja_lotes'],periodos);
    var imp=ss.getSheetByName('IMPORTACIONES');if(!imp)crmReemplazarTabla_(ss,'IMPORTACIONES',CRM_IMPORT_HEADERS_,[]);
    var carga=ss.getSheetByName('Cargar listado');if(!carga){carga=ss.insertSheet('Cargar listado');carga.getRange('A1').setValue('CARGAR LISTADO POR PERIODO');carga.getRange('A2').setValue('Periodo destino');carga.getRange('B2').setValue(CRM_BASE_);carga.getRange('A3').setValue('Pega desde A6. El listado se limpia solo después de una importación confirmada.');carga.getRange(5,1,1,11).setValues([CRM_DATA_HEADERS_.slice(0,11)]);carga.setFrozenRows(5);carga.getRange('A6:K1000').setNumberFormat('@');}
    crmAsegurarDiario_();SpreadsheetApp.flush();props.setProperty('CRM_ESQUEMA_INTEGRADO','2');props.setProperty('CRM_MIGRACION_V2_ESTADO','LISTO');CRM_SCHEMA_READY_=true;CRM_STORE_=null;invalidarCacheLecturas_();
    var result=obtenerPeriodosCRM();result.estudiantes=Object.keys(master).length;result.asignaciones=asignaciones.length;result.respaldo='https://docs.google.com/spreadsheets/d/'+backupId+'/edit';return result;
  }finally{lock.releaseLock();}
}
function instalarPeriodosCRM(){return migrarSistemaIntegradoCRM();}
function crearPeriodoCRM(codigo,etiqueta){
  if(!crmIntegrado_())throw new Error('Primero integra las hojas con migrarSistemaIntegradoCRM.');codigo=String(codigo||'').trim();etiqueta=String(etiqueta||codigo).trim();
  if(!/^20\d{2}-[A-Za-z0-9][A-Za-z0-9-]{0,20}$/.test(codigo)||etiqueta.length>80)throw new Error('Usa un código como 2027-16-01 y un nombre de hasta 80 caracteres.');
  var lock=crmBloqueo_();lock.waitLock(30000);try{if(crmLeerPeriodos_().some(function(p){return p[0]===codigo;}))throw new Error('Ese periodo ya existe.');SpreadsheetApp.getActiveSpreadsheet().getSheetByName('PERIODOS').appendRow([codigo,crmCeldaSegura_(etiqueta),'Abierto'].concat(CRM_TABLAS_));invalidarCacheLecturas_();return {id:codigo,nombre:etiqueta};}finally{lock.releaseLock();}
}
function crmHistorico_(){
  if(CRM_HISTORICO_)return CRM_HISTORICO_;var h=Object.create(null);
  crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(r.deleted)return;var p=r.values,doc=crmDocumento_(p[1]);if(!h[doc])h[doc]={periodos:[],noContactar:false};h[doc].periodos.push({periodo:p[0],etiqueta:p[0],resultado:p[3]||'',conclusion:p[4]||'',responsable:p[2]||'',fecha:p[13]||'',noContactar:p.slice(10,13).some(function(v){return normalizarResultadoGestion_(v)==='No contactar';})||p[3]==='No contactar',conclusionNoContactar:(function(){for(var i=2;i>=0;i--)if(normalizarResultadoGestion_(p[10+i])==='No contactar')return p[7+i]||'';return '';})()});if(p[3]==='No contactar'||p.slice(10,13).some(function(v){return normalizarResultadoGestion_(v)==='No contactar';}))h[doc].noContactar=true;});
  crmTabla_('RESTRICCIONES_CONTACTO').records.forEach(function(r){if(r.deleted||r.values[1]!=='No contactar')return;var doc=crmDocumento_(r.values[0]);if(!h[doc])h[doc]={periodos:[],noContactar:false};h[doc].noContactar=true;(h[doc].restricciones||(h[doc].restricciones=[])).push({periodo:String(r.values[2]||'')});});CRM_HISTORICO_=h;return h;
}
function crmCondicion_(doc,periodo){
  doc=crmDocumento_(doc);var h=crmHistorico_()[doc]||{periodos:[],noContactar:false},anteriores=h.periodos.filter(function(p){return p.periodo.localeCompare(periodo,undefined,{numeric:true})<0;}).sort(function(a,b){return b.periodo.localeCompare(a.periodo,undefined,{numeric:true});}),ultimo=anteriores[0]||null,propio=h.periodos.find(function(p){return p.periodo===periodo;}),res=crmResultadoVisible_(doc,{resultado:(propio&&propio.resultado)||''}).resultado||'',revision=['Terminó su plan de estudios','Pendiente opción de grado'].indexOf(res)>=0,m=crmIndiceMaestro_()[doc],v=m?m.values:[];
  return {bloqueado:h.noContactar||revision,condicion:h.noContactar?'No contactar':(revision?'Revisión académica':'Disponible'),antecedente:ultimo,periodos:h.periodos,ultimoRegistro:v[19]?{periodo:v[18],resultado:v[19],fecha:v[20]||''}:null};
}
function historialPorPeriodosCRM(documento){return crmCondicion_(documento,CRM_PERIODO_||CRM_BASE_);}
function crmVerificarContacto_(docs){if(docs.some(function(d){return crmCondicion_(d,CRM_PERIODO_||CRM_BASE_).bloqueado;}))throw new Error('Hay restricciones de contacto o revisión académica pendiente. Consulta los antecedentes.');return {permitido:true};}
function verificarContactoCRM(documento){return crmVerificarContacto_([documento]);}
function crmCargaSnapshot_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),carga=ss.getSheetByName('Cargar listado');if(!carga)throw new Error('Falta Cargar listado.');var periodo=crmFichaPeriodo_()[0];if(String(carga.getRange('B2').getDisplayValue()).trim()!==periodo)throw new Error('El periodo de B2 debe coincidir con el seleccionado en el panel.');
  var headers=carga.getRange(5,1,1,11).getDisplayValues()[0];if(JSON.stringify(headers)!==JSON.stringify(CRM_DATA_HEADERS_.slice(0,11)))throw new Error('Conserva las cabeceras de la fila 5 y pega desde A6.');
  var count=Math.max(0,carga.getLastRow()-5),filas=count?carga.getRange(6,1,count,11).getDisplayValues():[],datos=hojaCrm_(ss,'datos').getDataRange().getDisplayValues(),master=crmTabla_('datos').records.filter(function(r){return !r.deleted;}).map(function(r){return r.values;});
  var huellaOrigen=crmHuella_([periodo,headers,filas]);return {periodo:periodo,carga:carga,count:count,filas:filas,datos:datos,master:master,origen:huellaOrigen,huella:crmHuella_([huellaOrigen,datos,master])};
}
function crmPrepararCarga_(s){
  var prev=Object.create(null),master=Object.create(null),seen=Object.create(null),used=Object.create(null),errores=[],operaciones=[],duplicados=0,nuevos=0,actualizados=0,identicos=0;
  s.datos.slice(1).forEach(function(r,i){var d=crmDocumento_(r[0]);if(prev[d])errores.push('Documento duplicado en el periodo: '+d);prev[d]={r:r,index:i+2};});s.master.forEach(function(r){master[crmDocumento_(r[0])]=r;if(r[17])used[String(r[17])]=true;});
  s.filas.forEach(function(f,i){if(!f.some(function(v){return crmTextoCarga_(v);}))return;var r=Array.from({length:11},function(_,j){return crmTextoCarga_(f[j]);}),doc=crmDocumento_(r[0]);r[0]=doc;if(!/^[A-Z0-9][A-Z0-9-]{2,29}$/.test(doc)){errores.push('Fila '+(i+6)+': documento no válido.');return;}if(!r[1]){errores.push('Fila '+(i+6)+': falta nombre.');return;}if(seen[doc]){if(JSON.stringify(seen[doc])!==JSON.stringify(r))errores.push('Documento repetido con datos distintos: '+doc);else duplicados++;return;}seen[doc]=r;
    var existente=prev[doc],base=existente?existente.r.slice():Array(18).fill('');base[0]=doc;for(var j=1;j<11;j++){if(r[j])base[j]=r[j];else if(!existente&&j<10&&master[doc])base[j]=master[doc][j]||'';}
    if(!existente){base[17]=(master[doc]&&master[doc][17])||generarCodigoEstudianteDisponible_(used);nuevos++;}else if(JSON.stringify(base)===JSON.stringify(existente.r))identicos++;else actualizados++;
    operaciones.push({documento:doc,fila:base,index:existente?existente.index:0,cambio:!existente||JSON.stringify(base)!==JSON.stringify(existente.r)});
  });return {operaciones:operaciones,errores:errores,duplicados:duplicados,nuevos:nuevos,actualizados:actualizados,identicos:identicos};
}
function revisarCargaListadoCRM(){var s=crmCargaSnapshot_(),p=crmPrepararCarga_(s);return {periodo:s.periodo,huella:s.huella,nuevos:p.nuevos,actualizados:p.actualizados,identicos:p.identicos,duplicados:p.duplicados,errores:p.errores,detalle:p.operaciones.map(function(o){var c=crmCondicion_(o.documento,s.periodo);return {documento:o.documento,nombre:o.fila[1],accion:!o.index?(crmIndiceMaestro_()[o.documento]?'Existente · agregar al periodo':'Nuevo en el sistema'):(o.cambio?'Actualizar datos':'Sin cambios'),condicion:c.condicion,antecedente:c.antecedente};})};}
function incorporarCargaListadoCRM(huella){
  if(crmFichaPeriodo_()[2]!=='Abierto')throw new Error('El periodo está cerrado.');var lock=crmBloqueo_();lock.waitLock(30000);
  try{
    var s=crmCargaSnapshot_();if(s.huella!==huella)throw new Error('El listado o sus registros cambiaron. Vuelve a revisar.');var p=crmPrepararCarga_(s);if(p.errores.length)throw new Error('Corrige los errores antes de incorporar.');if(!p.operaciones.length)throw new Error('No hay estudiantes para incorporar.');
    var vista=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');p.operaciones.forEach(function(o){if(!o.cambio)return;if(o.index)vista.getRange(o.index,1,1,11).setValues([o.fila.slice(0,11)]);else vista.appendRow(o.fila);});
    crmFlush_();invalidarCacheLecturas_();
    // Confirmación de lectura: todos los documentos esperados deben existir una sola vez.
    var counts=Object.create(null);crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(!r.deleted&&r.values[0]===s.periodo){var d=crmDocumento_(r.values[1]);counts[d]=(counts[d]||0)+1;}});
    if(p.operaciones.some(function(o){return counts[o.documento]!==1;}))throw new Error('No se confirmó toda la carga. Se conservó Cargar listado para revisarla.');
    var ss=SpreadsheetApp.getActiveSpreadsheet(),imp=ss.getSheetByName('IMPORTACIONES');imp.appendRow(['IMP-'+Utilities.getUuid(),new Date(),s.periodo,p.operaciones.length,p.nuevos,p.actualizados,p.duplicados,usuarioRegistroSeguro_(),s.origen]);SpreadsheetApp.flush();
    // No borrar un listado que otra persona haya pegado mientras se guardaba este.
    var currentCount=Math.max(0,s.carga.getLastRow()-5),currentRows=currentCount?s.carga.getRange(6,1,currentCount,11).getDisplayValues():[],currentPeriodo=String(s.carga.getRange('B2').getDisplayValue()).trim(),currentHeaders=s.carga.getRange(5,1,1,11).getDisplayValues()[0];
    var limpia=crmHuella_([currentPeriodo,currentHeaders,currentRows])===s.origen;
    if(limpia&&s.count){try{s.carga.getRange(6,1,s.count,11).clearContent();SpreadsheetApp.flush();}catch(e){limpia=false;}}
    return {ok:true,nuevos:p.nuevos,actualizados:p.actualizados,identicos:p.identicos,duplicados:p.duplicados,listadoLimpio:limpia,aviso:limpia?'Se limpió el listado temporal.':'No se limpió el listado temporal: cambió durante el guardado o no se pudo limpiar. Los estudiantes ya quedaron incorporados; revisa la hoja antes de pegar otro listado.'};
  }finally{lock.releaseLock();}
}
function crmDashboardCompleto_(filtro,responsable){var key='crm2:dash:'+crmHuella_([versionCacheLecturas_(),filtro||'Todos',responsable||'Todos']),cached=crmCacheLeer_(key);if(cached)return cached;var res=obtenerDashboardYFiltro(filtro||'Todos',responsable||'Todos');crmCacheGuardar_(key,res);return res;}
function obtenerPaginaDashboardCRM(filtro,responsable,pagina,tamano){
  var res=crmDashboardCompleto_(filtro,responsable);tamano=Math.max(10,Math.min(100,Number(tamano)||50));var total=res.lista.length,pages=Math.max(1,Math.ceil(total/tamano));pagina=Math.max(0,Math.min(pages-1,Math.floor(Number(pagina)||0)));
  return {estadisticas:res.estadisticas,responsables:res.responsables,opcionesResponsables:res.opcionesResponsables,lista:res.lista.slice(pagina*tamano,(pagina+1)*tamano),totalFiltrado:total,pagina:pagina,totalPaginas:pages,periodo:CRM_PERIODO_||CRM_BASE_};
}

// Diario temporal compartido: una interrupción se termina antes del próximo guardado.
// Las posiciones son fijas y las eliminaciones vacían filas, por lo que repetir es seguro.
function crmRecuperarPendiente_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName('CRM_RECUPERACION');if(!sh)return;
  var meta=sh.getRange(1,1,1,4).getValues()[0];if(meta[0]!=='PENDIENTE')return;
  var count=Number(meta[3]);if(!count||count>20000)throw new Error('El diario de recuperación requiere revisión. Se conservaron los datos de respaldo.');
  var ops=sh.getRange(3,1,count,1).getValues().map(function(r){return JSON.parse(r[0],function(k,v){return v&&typeof v==='object'&&Object.keys(v).length===1&&typeof v.__crmDate==='number'?new Date(v.__crmDate):v;});});
  ops.forEach(function(op){var target=ss.getSheetByName(op.nombre);if(!target)throw new Error('Falta la tabla de recuperación '+op.nombre);crmEscribirRaw_(target,op.inicio,op.filas,op.width);});
  SpreadsheetApp.flush();sh.getRange(1,1,1,4).setValues([['LISTO',meta[1],new Date(),0]]);SpreadsheetApp.flush();
  PropertiesService.getScriptProperties().deleteProperty('CRM_RECUPERACION_PENDIENTE');
  if(count){try{sh.getRange(3,1,count,1).clearContent();}catch(e){}}CRM_STORE_=null;CRM_HISTORICO_=null;
}
function crmPlanTabla_(t,ops){
  var width=t.headers.length;
  function agregar(start,filas){if(!filas.length)return;var bloque=[],tam=0,inicio=start;
    filas.forEach(function(r){var v=Array.from({length:width},function(_,j){return r[j]==null?'':r[j];}),len=JSON.stringify(v).length;
      if(len>39000)throw new Error('Un registro es demasiado largo para guardarlo de forma recuperable. Reduce el texto a menos de 39.000 caracteres.');
      if(bloque.length&&(tam+len>39000||bloque.length>=500)){ops.push({nombre:t.nombre,inicio:inicio,width:width,filas:bloque});inicio+=bloque.length;bloque=[];tam=0;}bloque.push(v);tam+=len+1;
    });if(bloque.length)ops.push({nombre:t.nombre,inicio:inicio,width:width,filas:bloque});
  }
  if(t.headerDirty)agregar(1,[t.headers]);
  var updates=t.records.filter(function(r){return r.dirty&&r.physical;}).sort(function(a,b){return a.physical-b.physical;});
  for(var i=0;i<updates.length;){var start=updates[i].physical,rows=[updates[i].deleted?Array(width).fill(''):updates[i].values];i++;while(i<updates.length&&updates[i].physical===start+rows.length){rows.push(updates[i].deleted?Array(width).fill(''):updates[i].values);i++;}agregar(start,rows);}
  agregar(t.sh.getLastRow()+1,t.records.filter(function(r){return r.dirty&&!r.deleted&&!r.physical;}).map(function(r){return r.values;}));
}
function crmFlush_(){
  var s=CRM_STORE_;if(!s)return;Object.keys(s.docs).forEach(crmResumenDoc_);var ops=[];Object.keys(s.tablas).forEach(function(n){crmPlanTabla_(s.tablas[n],ops);});
  if(!ops.length){CRM_STORE_=null;return;}
  var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName('CRM_RECUPERACION');if(!sh)throw new Error('Falta CRM_RECUPERACION. Ejecuta repararDiarioCRM desde el editor.');
  sh.getRange(1,1,1,4).setValues([['PREPARANDO',Utilities.getUuid(),new Date(),ops.length]]);SpreadsheetApp.flush();
  var serial=ops.map(function(op){return [JSON.stringify(op,function(k,v){return this[k] instanceof Date?{__crmDate:this[k].getTime()}:v;})];});
  crmEscribirRaw_(sh,3,serial,1);SpreadsheetApp.flush();sh.getRange('A1').setValue('PENDIENTE');SpreadsheetApp.flush();
  PropertiesService.getScriptProperties().setProperty('CRM_RECUPERACION_PENDIENTE','1');crmRecuperarPendiente_();
}
function crmAsegurarDiario_(){var ss=SpreadsheetApp.getActiveSpreadsheet();if(!ss.getSheetByName('CRM_RECUPERACION')){var sh=ss.insertSheet('CRM_RECUPERACION');sh.getRange(1,1,1,4).setValues([['LISTO','',new Date(),0]]);sh.hideSheet();}}
function repararDiarioCRM(){
 var lock=crmBloqueo_();lock.waitLock(30000);try{crmAsegurarDiario_();crmRecuperarPendiente_();invalidarCacheLecturas_();return {ok:true};}finally{lock.releaseLock();}
}

// Una restricción histórica se muestra sin inventar un seguimiento en el periodo actual.
function crmAntecedenteNoContactar_(documento){
 var periodo=CRM_PERIODO_||CRM_BASE_,h=crmHistorico_()[crmDocumento_(documento)];if(!h)return null;
 var anteriores=h.periodos.filter(function(p){return p.periodo.localeCompare(periodo,undefined,{numeric:true})<=0&&p.noContactar;}).sort(function(a,b){return b.periodo.localeCompare(a.periodo,undefined,{numeric:true});});
 if(anteriores.length)return {periodo:anteriores[0].periodo,conclusion:anteriores[0].conclusionNoContactar||anteriores[0].conclusion||''};
 var restricciones=(h.restricciones||[]).filter(function(r){return !r.periodo||r.periodo.localeCompare(periodo,undefined,{numeric:true})<=0;}).sort(function(a,b){return b.periodo.localeCompare(a.periodo,undefined,{numeric:true});});
 return restricciones.length?{periodo:restricciones[0].periodo||'anterior',conclusion:''}:null;
}
function crmResultadoVisible_(documento,final){
 final=final||{resultado:'',numSeg:'',observaciones:''};var periodo=CRM_PERIODO_||CRM_BASE_,r=crmAntecedenteNoContactar_(documento);
 if(r)return {resultado:'No contactar',numSeg:final.numSeg||'',observaciones:'Restricción de contacto registrada en '+r.periodo+'.'+(r.conclusion?' '+r.conclusion:''),periodoOrigen:r.periodo,heredado:r.periodo!==periodo};
 if(normalizarResultadoGestion_(final.resultado))return final;
 var h=crmHistorico_()[crmDocumento_(documento)],anteriores=h?h.periodos.filter(function(p){return p.periodo.localeCompare(periodo,undefined,{numeric:true})<0&&normalizarResultadoGestion_(p.resultado);}).sort(function(a,b){return b.periodo.localeCompare(a.periodo,undefined,{numeric:true});}):[],ultimo=anteriores[0];
 if(!ultimo)return final;var estado=normalizarResultadoGestion_(ultimo.resultado);
 if(['Tiene algún pendiente','Terminó su plan de estudios','Pendiente opción de grado','Requiere acompañamiento'].indexOf(estado)<0)return final;
 return {resultado:estado,numSeg:'',observaciones:'Resultado heredado del periodo '+ultimo.periodo+'.'+(ultimo.conclusion?' '+ultimo.conclusion:''),periodoOrigen:ultimo.periodo,heredado:true};
}
function crmContactoRegistro_(documento){
 var doc=crmDocumento_(documento),ep=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+doc],m=crmIndiceMaestro_()[doc];
 if(!ep||!m)throw new Error('El estudiante no pertenece al periodo seleccionado.');return m;
}
function crmContactoSalida_(m){var v=m.values;return {documento:String(v[0]),nombre:String(v[1]||''),correo1:String(v[6]||''),correo2:String(v[7]||''),telefonoFijo:String(v[8]||''),telefonoMovil:String(v[9]||''),versionContacto:crmHuella_(v.slice(6,10))};}
function obtenerContactoEstudianteCRM(documento){return crmContactoSalida_(crmContactoRegistro_(documento));}
function guardarContactoEstudianteCRM(documento,datos){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
 datos=datos||{};var m=crmContactoRegistro_(documento),antes=m.values.slice(6,10);
 if(!datos.versionContacto||datos.versionContacto!==crmHuella_(antes))throw new Error('Los datos de contacto cambiaron en otra ventana. Cierra y vuelve a abrir esta opción para revisar los datos actuales.');
 var motivo=String(datos.motivo||'').trim();if(motivo.length<5||motivo.length>500)throw new Error('Escribe un motivo de actualización de 5 a 500 caracteres.');
 function correo(v){v=String(v||'').trim();if(v.length>254||(v&&!/^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/.test(v)))throw new Error('Revisa los correos. Escribe una dirección válida por campo o déjalo vacío.');return v;}
 function telefono(v){v=String(v||'').trim();var digitos=v.replace(/\D/g,'');if(v&&(!/^\+?[\d\s().-]+$/.test(v)||digitos.length<6||digitos.length>20||v.length>40))throw new Error('Revisa el teléfono: usa entre 6 y 20 dígitos, con prefijo internacional opcional.');return v;}
 var despues=[correo(datos.correo1),correo(datos.correo2),telefono(datos.telefonoFijo),telefono(datos.telefonoMovil)],duplicado=Boolean(despues[0]&&despues[0].toLowerCase()===despues[1].toLowerCase());if(duplicado)despues[1]='';
 if(JSON.stringify(antes)===JSON.stringify(despues)){var igual=crmContactoSalida_(m);igual.sinCambios=true;return igual;}
 var ss=SpreadsheetApp.getActiveSpreadsheet(),nombre='HISTORIAL_CONTACTOS',headers=['id_cambio','fecha','documento','periodo','usuario','motivo','contactos_anteriores','contactos_nuevos'];
 if(!ss.getSheetByName(nombre)){var sh=crmHojaReal_(ss,nombre,headers);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);}
 for(var i=0;i<4;i++)m.values[6+i]=despues[i];m.dirty=true;
 // El diario de recuperación guarda la ficha y su auditoría en la misma operación recuperable.
 crmRecord_(crmTabla_(nombre),['CON-'+Utilities.getUuid(),new Date(),crmDocumento_(documento),CRM_PERIODO_||CRM_BASE_,usuarioRegistroSeguro_(),motivo,JSON.stringify(antes),JSON.stringify(despues)]);
 var res=crmContactoSalida_(m);res.correoDuplicadoOmitido=duplicado;return res;
}

// Identidad explícita de cada ventana; las preferencias de cuenta no sustituyen al autor del envío.
var CRM_OPERADOR_=null,CRM_AUTORES_CATALOGO_=null;
function crmOperadoresCatalogo_(){
 if(CRM_AUTORES_CATALOGO_)return CRM_AUTORES_CATALOGO_;
 var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('RESPONSABLES'),rows=sh?sh.getDataRange().getValues().slice(1):[],lista=listarResponsablesRegistrados_().filter(function(r){return r.activo&&r.nombre&&!/^escuela\b/i.test(r.nombre.trim());}).map(function(r){return {id:r.id,nombre:r.nombre,cargo:r.cargo||'',alias:[]};});
 lista.forEach(function(r){var fila=rows.find(function(v){return String(v[0]).trim()===r.id;});if(fila&&fila[12])try{var a=JSON.parse(fila[12]);if(Array.isArray(a))r.alias=a.map(String);}catch(e){}});CRM_AUTORES_CATALOGO_=lista;return lista;
}
function crmNombreNormal_(v){return String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().replace(/\s+/g,' ').toLowerCase();}
function crmResolverAutor_(valor){var raw=String(valor||'').replace(/^R\|/,'').trim(),n=crmNombreNormal_(raw),lista=crmOperadoresCatalogo_(),id=lista.find(function(r){return r.id===raw;});if(id)return id;var candidatos=lista.filter(function(r){return crmNombreNormal_(r.nombre)===n||r.alias.some(function(a){return crmNombreNormal_(a)===n;})||crmNombreNormal_(r.nombre+' - '+r.cargo)===n;});return candidatos.length===1?candidatos[0]:null;}

function crmCatalogoAsignados_(){
 var d=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos').getDataRange().getValues();return opcionesResponsablesDatos_(d,{}).filter(function(o){return o.asignacion;}).map(function(o){return {id:o.valor,nombre:o.texto,autorId:o.idResponsable||'',cantidad:o.cantidad||0};});
}
function crmOperadorToken_(r){
 var secreto=PropertiesService.getScriptProperties().getProperty('CRM_FIRMA_AUTORES_V3');if(!secreto)return '';
 var payload=encodeURIComponent(r.id).replace(/~/g,'%7E')+'~'+encodeURIComponent(r.nombre).replace(/~/g,'%7E'),firma=Utilities.computeHmacSha256Signature(payload,secreto).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');return payload+'~'+firma;
}
function obtenerOperadorGestionCRM(){
 var autores=crmOperadoresCatalogo_(),props=PropertiesService.getUserProperties(),id=props.getProperty('CRM_OPERADOR_GESTION_ID')||'',r=autores.find(function(x){return x.id===id;})||null,lista=crmCatalogoAsignados_(),vista=props.getProperty('CRM_VISTA_'+(CRM_PERIODO_||CRM_BASE_));
 if(!vista){var propia=r&&lista.find(function(x){return x.autorId===r.id;});vista=propia?propia.id:'Todos';}
 if(vista!=='Todos'&&!lista.some(function(x){return x.id===vista;}))vista='Todos';
 return {operador:r,token:r?crmOperadorToken_(r):'',responsables:lista,autores:autores,vista:vista};
}
function crmAsegurarFirma_(){var p=PropertiesService.getScriptProperties();if(!p.getProperty('CRM_FIRMA_AUTORES_V3'))p.setProperty('CRM_FIRMA_AUTORES_V3',Utilities.getUuid()+Utilities.getUuid());}
function guardarOperadorGestionCRM(id){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario actualizado.');var props=PropertiesService.getUserProperties(),lista=crmCatalogoAsignados_(),vista=id==='Todos'?'Todos':String(id),r=id==='Todos'?null:crmResolverAutor_(id);
 if(id!=='Todos'&&!lista.some(function(x){return x.id===vista;})){var propia=r&&lista.find(function(x){return x.autorId===r.id;});vista=propia?propia.id:'Todos';}
 if(id!=='Todos'&&!r&&!lista.some(function(x){return x.id===String(id);}))throw new Error('Selecciona un responsable con asignaciones en el periodo.');
 if(r)props.setProperty('CRM_OPERADOR_GESTION_ID',r.id);props.setProperty('CRM_VISTA_'+(CRM_PERIODO_||CRM_BASE_),vista);crmAsegurarFirma_();return obtenerOperadorGestionCRM();
}
function guardarAutorRegistroCRM(id){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario actualizado.');var r=crmOperadoresCatalogo_().find(function(a){return a.id===String(id);});if(!r)throw new Error('Selecciona quién registra entre las personas activas.');
 PropertiesService.getUserProperties().setProperty('CRM_OPERADOR_GESTION_ID',r.id);crmAsegurarFirma_();return obtenerOperadorGestionCRM();
}
function crmPrepararOperador_(token){
 var partes=String(token||'').split('~');if(partes.length!==3)throw new Error('Selecciona quién registra para actualizar su identificación.');var id;try{id=decodeURIComponent(partes[0]);}catch(e){throw new Error('Identificación del autor no válida.');}
 var r=crmOperadoresCatalogo_().find(function(a){return a.id===id;});if(!r)throw new Error('La persona que registra no está activa.');var esperado=crmOperadorToken_(r),a=String(token),b=esperado,diferencia=a.length^b.length;
 for(var i=0;i<Math.max(a.length,b.length);i++)diferencia|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);
 if(!esperado||diferencia)throw new Error('La identificación de quien realiza la gestión cambió. Vuelve a seleccionar quién registra.');CRM_OPERADOR_=r;
}
function crmActorNombre_(){if(!CRM_OPERADOR_||!CRM_OPERADOR_.nombre)throw new Error('Selecciona quién registra antes de guardar.');return CRM_OPERADOR_.nombre;}

// Consultas de solo lectura: no modifican la autoría ni los registros anteriores.
function obtenerHistorialIntegralCRM(documento,pagina){
 var doc=crmDocumento_(documento),tabla=crmTabla_('SEGUIMIENTOS'),evi=crmTabla_('EVIDENCIAS'),size=25,estados=Object.create(null),contextos=crmContextoPorId_();crmLeerPeriodos_().forEach(function(p){estados[String(p[0])]=p[2];});
 var filas=tabla.records.filter(function(r){return !r.deleted&&crmDocumento_(r.values[4])===doc;}).map(function(r,i){return {origen:'Matricula',contexto:contextos[String(r.values[0])]||null,versionCrm:crmHuella_(r.values),puedeEliminar:estados[String(r.values[26])]==='Abierto'&&crmFichaPeriodo_()[2]==='Abierto',valores:r.values,orden:marcaTiempoSeguimiento_(r.values,i),evidencias:[]};});
 crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,false).records.forEach(function(r){if(r.deleted||crmDocumento_(r.values[1])!==doc)return;var p=r.values,v=Array(27).fill('');v[0]=p[0];v[1]=p[12] instanceof Date?Utilities.formatDate(p[12],Session.getScriptTimeZone(),'dd/MM/yyyy'):String(p[12]||'');v[3]=p[12];v[4]=doc;v[7]=p[9];v[8]='Proceso';v[10]=p[7];v[14]=p[5];v[15]=p[4];v[17]=p[6];v[26]='Anual '+p[2];filas.push({origen:'Proceso',proceso:p[3],anio:p[2],contexto:{rol:p[10],autorId:p[8],autor:p[9],asignado:p[11],responsableProceso:p[17]||'',asistente:p[19]||'',periodoContexto:p[20]||''},versionCrm:crmHuella_(p),puedeEliminar:true,valores:v,orden:p[12] instanceof Date?p[12].getTime():0,evidencias:[]});});
 crmTablaOpcional_('CAMBIOS_ASIGNACION',[],false).records.forEach(function(r){if(r.deleted||crmDocumento_(r.values[1])!==doc)return;var p=r.values,v=Array(27).fill('');v[0]=p[0];v[1]=p[8] instanceof Date?Utilities.formatDate(p[8],Session.getScriptTimeZone(),'dd/MM/yyyy'):String(p[8]||'');v[4]=doc;v[7]=p[6];v[8]='Asignación';v[15]='Cambio de responsable';var anterior=crmResolverAutor_(p[3]),nuevo=crmResolverAutor_(p[4]);v[17]='De '+(anterior?anterior.nombre:(p[3]||'Sin asignar'))+' a '+(nuevo?nuevo.nombre:p[4])+'. Motivo: '+p[7];v[26]=p[2];filas.push({origen:'Asignacion',versionCrm:crmHuella_(p),puedeEliminar:false,valores:v,orden:p[8] instanceof Date?p[8].getTime():0,evidencias:[]});});
 filas.sort(function(a,b){return b.orden-a.orden||String(b.valores[26]).localeCompare(String(a.valores[26]),undefined,{numeric:true});});pagina=Math.max(0,Math.min(Math.floor(Number(pagina)||0),Math.max(0,Math.ceil(filas.length/size)-1)));
 var selected=filas.slice(pagina*size,(pagina+1)*size),ids=Object.create(null);selected.forEach(function(r){ids[String(r.valores[0])]=r;});evi.records.forEach(function(r){if(!r.deleted&&crmDocumento_(r.values[2])===doc&&ids[String(r.values[1])])ids[String(r.values[1])].evidencias.push(r.values);});var m=crmIndiceMaestro_()[doc];
 return {archivosPendientes:crmPendientesArchivos_(),documento:doc,nombre:m?m.values[1]:doc,total:filas.length,pagina:pagina,totalPaginas:Math.max(1,Math.ceil(filas.length/size)),cabeceras:tabla.headers,cabecerasEvidencias:evi.headers,registros:selected};
}
function obtenerDistribucionAcademicaCRM(responsable){
 var lista=obtenerDashboardYFiltro('Todos',responsable||'Todos').lista||[],maestro=crmIndiceMaestro_(),escuelas=Object.create(null),programas=Object.create(null),vistos=Object.create(null);
 lista.forEach(function(e){var doc=crmDocumento_(e.documento);if(vistos[doc])return;vistos[doc]=true;var m=maestro[doc],v=m?m.values:[],esc=String(v[4]||'Sin escuela registrada'),prog=String(v[5]||'Sin programa registrado');escuelas[esc]=(escuelas[esc]||0)+1;programas[prog]=(programas[prog]||0)+1;});
 function agrupar(m){return Object.keys(m).map(function(n){return {nombre:n,total:m[n]};}).sort(function(a,b){return b.total-a.total||a.nombre.localeCompare(b.nombre);});}
 return {total:Object.keys(vistos).length,escuelas:agrupar(escuelas),programas:agrupar(programas),periodo:CRM_PERIODO_};
}
// Último seguimiento confirmado del operador en el periodo seleccionado, entre equipos.
function obtenerUltimaGestionOperadorCRM(idEsperado){
 var actor=CRM_OPERADOR_||obtenerOperadorGestionCRM().operador;if(!actor)return {ultimo:null};if(idEsperado&&String(actor.id)!==String(idEsperado))throw new Error('El responsable cambió en otra ventana. Vuelve a seleccionar tu nombre.');
 var nombre=normalizarNombreResponsable_(actor.nombre),contextos=crmContextoPorId_(),ultimo=null,marca=-Infinity;
 crmTabla_('SEGUIMIENTOS').records.forEach(function(r,i){var v=r.values;if(r.deleted||String(v[26])!==String(CRM_PERIODO_||CRM_BASE_)||(contextos[String(v[0])]&&contextos[String(v[0])].autorId?contextos[String(v[0])].autorId!==actor.id:normalizarNombreResponsable_(v[7])!==nombre))return;var t=marcaTiempoSeguimiento_(v,i);if(t>=marca){marca=t;ultimo=v;}});
 if(!ultimo)return {ultimo:null};var doc=crmDocumento_(ultimo[4]),m=crmIndiceMaestro_()[doc];
 return {ultimo:{documento:doc,nombre:m?m.values[1]:String(ultimo[5]||doc),resultado:String(ultimo[15]||''),fecha:ultimo[1] instanceof Date?Utilities.formatDate(ultimo[1],Session.getScriptTimeZone(),'dd/MM/yyyy'):String(ultimo[1]||''),hora:String(ultimo[2]||''),responsable:actor.nombre,periodo:CRM_PERIODO_||CRM_BASE_,idSeg:String(ultimo[0]||'')}};
}

// Eliminación transaccional de un seguimiento; conserva la ficha y los registros ajenos.
function crmVersionSeguimientoGlobal_(id){
 var filas=crmTabla_('SEGUIMIENTOS').records.filter(function(r){return !r.deleted&&String(r.values[0])===String(id);});
 if(filas.length>1)throw new Error('El identificador del seguimiento está repetido. Revisa los datos antes de eliminar.');
 return filas.length?crmHuella_(filas[0].values):'';
}
function crmMarcarEliminado_(r){r.deleted=true;r.dirty=true;}
function crmColaArchivos_(ids){
 var props=PropertiesService.getScriptProperties(),prev=JSON.parse(props.getProperty('CRM_ARCHIVOS_ELIMINAR')||'[]');
 ids.forEach(function(id){if(id&&prev.indexOf(id)<0)prev.push(id);});var texto=JSON.stringify(prev);
 if(texto.length>8000)throw new Error('Hay demasiados archivos pendientes de retirar. Reintenta primero la limpieza de evidencias.');
 if(prev.length)props.setProperty('CRM_ARCHIVOS_ELIMINAR',texto);
}
function crmArchivosReferenciados_(){
 var usados=Object.create(null);function url(v){var re=/\/file\/d\/([\w-]+)|[?&]id=([\w-]+)/g,m;while((m=re.exec(String(v||''))))usados[m[1]||m[2]]=true;}
 crmTabla_('EVIDENCIAS').records.forEach(function(r){if(r.deleted)return;var v=r.values;if(v[8])usados[String(v[8]).trim()]=true;url(v[9]);});
 crmTabla_('SEGUIMIENTOS').records.forEach(function(r){if(!r.deleted)r.values.forEach(function(v){if(typeof v==='string')url(v);});});
 crmTabla_('LOTES_CONTACTO').records.forEach(function(r){if(!r.deleted)r.values.forEach(function(v){if(typeof v==='string')url(v);});});return usados;
}
function crmLimpiarArchivosEliminados_(){
 var props=PropertiesService.getScriptProperties(),cola=JSON.parse(props.getProperty('CRM_ARCHIVOS_ELIMINAR')||'[]');
 var resultado={enPapelera:0,compartidosConservados:0,pendientes:0,avisos:[]};if(!cola.length)return resultado;
 var usados=crmArchivosReferenciados_(),pendientes=[],inicio=Date.now();
 cola.forEach(function(id,i){if(usados[id]){resultado.compartidosConservados++;return;}if(i>=20||Date.now()-inicio>4000){pendientes.push(id);return;}
  try{var archivo=DriveApp.getFileById(id);if(!archivo.isTrashed())archivo.setTrashed(true);resultado.enPapelera++;}
  catch(e){pendientes.push(id);resultado.avisos.push('No se pudo retirar de Drive el archivo '+id+'. Revisa los permisos o reintenta la limpieza.');}
 });
 if(pendientes.length)props.setProperty('CRM_ARCHIVOS_ELIMINAR',JSON.stringify(pendientes));else props.deleteProperty('CRM_ARCHIVOS_ELIMINAR');resultado.pendientes=pendientes.length;return resultado;
}
function eliminarEvidenciasPendientesCRM(){if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario actualizado.');return {exito:true};}
function eliminarRegistroHistorial(idSeguimiento,version,periodoRegistro){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de eliminar.');
 idSeguimiento=String(idSeguimiento||'').trim();if(!idSeguimiento)throw new Error('No se recibió el seguimiento a eliminar.');
 var tabla=crmTabla_('SEGUIMIENTOS'),registro=tabla.records.find(function(r){return !r.deleted&&String(r.values[0])===idSeguimiento;});
 if(!registro)throw new Error('El seguimiento ya no existe. Actualiza el historial.');
 if(!version||crmVersionSeguimientoGlobal_(idSeguimiento)!==version)throw new Error('Este seguimiento cambió en otra ventana. Actualiza el historial antes de eliminar.');
 var v=registro.values,doc=crmDocumento_(v[4]),periodo=String(v[26]||''),numero=String(v[8]||'');
 if(periodoRegistro&&String(periodoRegistro)!==periodo)throw new Error('El periodo del seguimiento no coincide. Actualiza el historial.');
 var ficha=crmLeerPeriodos_().find(function(p){return String(p[0])===periodo;});if(!ficha||ficha[2]!=='Abierto')throw new Error('El periodo del seguimiento está cerrado y solo permite consultas.');
 var asignacion=crmIndiceAsignacion_()[periodo+'|'+doc];if(!asignacion||!crmIndiceMaestro_()[doc])throw new Error('Falta la ficha o la asignación del estudiante. No se eliminó el seguimiento.');
 if(['1','2','3'].indexOf(numero)<0)throw new Error('El número de seguimiento no es válido. No se eliminó el registro.');
 var evidencias=crmTabla_('EVIDENCIAS'),acciones=crmTabla_('ACCIONES_PENDIENTES'),lotes=crmTabla_('LOTES_CONTACTO'),restricciones=crmTabla_('RESTRICCIONES_CONTACTO'),archivos=[];
 function archivo(id){id=String(id||'').trim();if(id&&archivos.indexOf(id)<0)archivos.push(id);}
 archivo(idArchivoEvidencia_(v[9]));var eBorrar=evidencias.records.filter(function(r){return !r.deleted&&String(r.values[1])===idSeguimiento&&crmDocumento_(r.values[2])===doc;});
 eBorrar.forEach(function(r){archivo(r.values[8]||idArchivoEvidencia_(r.values[9]));});crmColaArchivos_(archivos);
 eBorrar.forEach(crmMarcarEliminado_);crmBorrarContexto_(idSeguimiento);var aBorrar=acciones.records.filter(function(r){return !r.deleted&&String(r.values[2])===idSeguimiento&&crmDocumento_(r.values[1])===doc;});aBorrar.forEach(crmMarcarEliminado_);crmMarcarEliminado_(registro);
 var restantes=tabla.records.filter(function(r){return !r.deleted&&crmDocumento_(r.values[4])===doc&&String(r.values[26])===periodo;}),ultimos=Object.create(null);
 crmRecontarResumenesSeguimiento_(restantes);
 restantes.forEach(function(r,i){var n=String(r.values[8]),t=marcaTiempoSeguimiento_(r.values,i);if(!ultimos[n]||t>=ultimos[n].t)ultimos[n]={r:r,t:t};});
 for(var n=1;n<=3;n++){var item=ultimos[String(n)];if(item){asignacion.values[6+n]=item.r.values[17]||'';asignacion.values[9+n]=normalizarResultadoGestion_(item.r.values[15]||item.r.values[16]);}else if(String(n)===numero){asignacion.values[6+n]='';asignacion.values[9+n]='';}}
 asignacion.dirty=true;
 var noContactar=Object.create(null);crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(!r.deleted&&crmDocumento_(r.values[1])===doc&&r.values.slice(10,13).some(function(x){return normalizarResultadoGestion_(x)==='No contactar';}))noContactar[String(r.values[0])]=true;});
 tabla.records.forEach(function(r){if(!r.deleted&&crmDocumento_(r.values[4])===doc&&normalizarResultadoGestion_(r.values[15])==='No contactar')noContactar[String(r.values[26])]=true;});
 restricciones.records.forEach(function(r){if(!r.deleted&&crmDocumento_(r.values[0])===doc&&String(r.values[2])===periodo&&r.values[1]==='No contactar'&&!noContactar[periodo])crmMarcarEliminado_(r);});
 if(Object.keys(noContactar).length&&!restricciones.records.some(function(r){return !r.deleted&&crmDocumento_(r.values[0])===doc&&r.values[1]==='No contactar';}))crmRecord_(restricciones,[doc,'No contactar',Object.keys(noContactar).sort().pop(),new Date()]);
 var idLote=String(v[25]||'');if(idLote)lotes.records.forEach(function(r){if(r.deleted||String(r.values[0])!==idLote||String(r.values[12])!==periodo)return;var activos=tabla.records.filter(function(s){return !s.deleted&&String(s.values[25])===idLote&&String(s.values[26])===periodo;}),cantidad=new Set(activos.map(function(s){return crmDocumento_(s.values[4]);})).size,fallidos=Number(r.values[8])||0;if(!cantidad&&!fallidos)crmMarcarEliminado_(r);else{r.values[6]=cantidad+fallidos;r.values[7]=cantidad;r.dirty=true;}});
 var state=crmEstado_();delete state.segPorDoc;delete state.epPorDoc;state.vistas=Object.create(null);crmMarcarDoc_(doc);invalidarCacheLecturas_();
 return {exito:true,documento:doc,periodo:periodo,idSeguimiento:idSeguimiento,evidenciasEliminadas:eBorrar.length,accionesEliminadas:aBorrar.length};
}

function crmPendientesArchivos_(){try{return JSON.parse(PropertiesService.getScriptProperties().getProperty('CRM_ARCHIVOS_ELIMINAR')||'[]').length;}catch(e){return 1;}}
function obtenerRevisionResumenCRM(){return {revision:crmVersionGlobal_(),periodo:CRM_PERIODO_||CRM_BASE_};}

// Solo recalcula el prefijo automático; la conclusión escrita por la persona queda intacta.
function crmRecontarResumenesSeguimiento_(registros){
 var orden=registros.slice().sort(function(a,b){return marcaTiempoSeguimiento_(a.values,a.physical)-marcaTiempoSeguimiento_(b.values,b.physical)||a.physical-b.physical;}),contactos=[];
 orden.forEach(function(r){var v=r.values,fecha=v[1] instanceof Date?Utilities.formatDate(v[1],Session.getScriptTimeZone(),'dd/MM/yyyy'):String(v[1]||'');contactos.push(fecha+' ('+String(v[10]||'')+')');var texto=String(v[17]||''),corte=texto.indexOf('. Motivo / Conclusión:');
  if(!/^Seguimiento [123] \| Total contactos: \d+ \[/.test(texto)||corte<0)return;
  var nuevo='Seguimiento '+String(v[8])+' | Total contactos: '+contactos.length+' ['+contactos.join(', ')+']. Resultado final: '+String(v[15]||v[16]||'')+texto.slice(corte);if(nuevo!==texto){v[17]=nuevo;r.dirty=true;}
 });
}

var CRM_CONTEXTO_HEADERS_=['id_seguimiento','periodo','rol_registro','autor_id','autor_nombre','responsable_asignado','fecha','solicitud','huella'];
var CRM_PROCESO_HEADERS_=['id','documento','anio','proceso','resultado','respondio','observaciones','canal','autor_id','autor_nombre','rol_registro','responsable_referencia','fecha','version','solicitud','huella'];
function crmTablaOpcional_(nombre,headers,crear){
 var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(nombre);if(!sh){if(!crear)return {headers:headers,records:[]};if(!CRM_LOCK_HELD_)throw new Error('No se puede preparar la tabla sin bloqueo de guardado.');sh=ss.insertSheet(nombre);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);}return crmTabla_(nombre);
}
function crmRolRegistro_(v){if(['Responsable','Asistente'].indexOf(String(v))<0)throw new Error('Indica si registra el responsable o un asistente.');return String(v);}
function crmContextoPorId_(){var mapa=Object.create(null);crmTablaOpcional_('CONTEXTO_SEGUIMIENTOS',CRM_CONTEXTO_HEADERS_,false).records.forEach(function(r){if(!r.deleted)mapa[String(r.values[0])]={rol:r.values[2],autorId:r.values[3],autor:r.values[4],asignado:r.values[5]};});return mapa;}
function crmContextualizarSeguimiento_(id,datos){
 if(!id)return;var tabla=crmTablaOpcional_('CONTEXTO_SEGUIMIENTOS',CRM_CONTEXTO_HEADERS_,true),asig=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+crmDocumento_(datos.documento)],rol=crmRolRegistro_(datos.rolRegistro||'Responsable');
 crmRecord_(tabla,[id,CRM_PERIODO_||CRM_BASE_,rol,CRM_OPERADOR_.id,crmActorNombre_(),asig?asig.values[2]:'',new Date(),String(datos.solicitudCRM||''),crmHuellaGestion_(datos)]);
}
function crmBorrarContexto_(id){crmTablaOpcional_('CONTEXTO_SEGUIMIENTOS',CRM_CONTEXTO_HEADERS_,false).records.forEach(function(r){if(!r.deleted&&String(r.values[0])===String(id)){r.deleted=true;r.dirty=true;}});}
function obtenerAsignacionEstudianteCRM(doc){var d=crmDocumento_(doc),r=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+d];if(!r)throw new Error('El estudiante no pertenece al periodo seleccionado.');return {documento:d,responsable:r.values[2],version:crmHuella_(r.values),responsables:crmOperadoresCatalogo_()};}
function guardarAsignacionEstudianteCRM(doc,nuevoId,motivo,version){
 if(!CRM_LOCK_HELD_||!CRM_OPERADOR_)throw new Error('Identifica quién realiza el cambio antes de guardar.');if(crmFichaPeriodo_()[2]!=='Abierto')throw new Error('El periodo está cerrado y su asignación es de consulta.');var d=crmDocumento_(doc),r=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+d],nuevo=crmOperadoresCatalogo_().find(function(a){return a.id===String(nuevoId);});
 if(!r||!version||crmHuella_(r.values)!==version)throw new Error('La asignación cambió en otra ventana. Vuelve a abrir el cambio de responsable.');if(!nuevo)throw new Error('Selecciona un responsable activo.');motivo=String(motivo||'').trim();if(!motivo||motivo.length>1500)throw new Error('Indica un motivo de hasta 1500 caracteres.');
 var anterior=r.values[2];r.values[2]=nuevo.id;r.dirty=true;crmMarcarDoc_(d);var aud=crmTablaOpcional_('CAMBIOS_ASIGNACION',['id','documento','periodo','responsable_anterior','responsable_nuevo','autor_id','autor_nombre','motivo','fecha'],true);crmRecord_(aud,[Utilities.getUuid(),d,CRM_PERIODO_||CRM_BASE_,anterior,nuevo.id,CRM_OPERADOR_.id,crmActorNombre_(),motivo,new Date()]);invalidarCacheLecturas_();return {ok:true,documento:d,responsable:nuevo.nombre,idResponsable:nuevo.id,cargo:nuevo.cargo};
}
function buscarEstudiantesProcesoCRM(criterio){
 var q=crmNombreNormal_(criterio);if(q.length<3)throw new Error('Escribe al menos tres caracteres para buscar.');var filas=crmTabla_('datos').records.filter(function(r){if(r.deleted||!r.values[0])return false;return crmNombreNormal_(r.values[0])===q||crmNombreNormal_(r.values[17])===q||crmNombreNormal_(r.values[1]).indexOf(q)>=0;});
 return {total:filas.length,lista:filas.slice(0,50).map(function(r){var c=crmCondicion_(r.values[0],CRM_PERIODO_||CRM_BASE_);return {documento:crmDocumento_(r.values[0]),nombre:r.values[1],programa:r.values[5],condicion:c.condicion};})};
}
function guardarSeguimientoProcesoCRM(datos){
 if(!CRM_LOCK_HELD_||!CRM_OPERADOR_)throw new Error('Selecciona quién registra el seguimiento.');datos=datos||{};var doc=crmDocumento_(datos.documento),m=crmIndiceMaestro_()[doc];if(!m)throw new Error('Selecciona un estudiante válido.');
 var anio=Number(datos.anio),proceso=String(datos.proceso||'').trim(),resultado=String(datos.resultado||'').trim(),obs=String(datos.observaciones||'').trim(),rol=crmRolRegistro_(datos.rolRegistro||'Responsable'),canal=String(datos.canal||'Gestión interna');
 if(['No aplica','Pendiente','Sí','No'].indexOf(String(datos.respondio||'No aplica'))<0||!Number.isInteger(anio)||anio<2000||anio>2100||!proceso||proceso.length>160||!obs||obs.length>10000||['En gestión','Pendiente','Resuelto','Requiere acompañamiento','Cerrado'].indexOf(resultado)<0||['Gestión interna','Correo','WhatsApp','Llamada','Presencial'].indexOf(canal)<0)throw new Error('Revisa año, proceso, resultado, canal y observaciones.');
 if(canal!=='Gestión interna'&&crmCondicion_(doc,CRM_PERIODO_||CRM_BASE_).condicion==='No contactar')throw new Error('El estudiante tiene No contactar. Solo se permite documentar una gestión interna.');
 var tabla=crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,true),sol=String(datos.solicitudCRM||''),huella=crmHuella_([doc,anio,proceso,resultado,obs,canal,String(datos.respondio||'No aplica'),CRM_OPERADOR_.id,rol].concat(datos.responsableProcesoId?[datos.responsableProcesoId,datos.asistenteId||'',datos.periodoContexto||'']:[]));
 if(sol.length>200)throw new Error('Solicitud de guardado no válida.');
 if(sol){var previo=tabla.records.find(function(r){return !r.deleted&&r.values[14]===sol;});if(previo){if(previo.values[15]!==huella)throw new Error('La solicitud ya fue utilizada con otros datos. Consulta el historial.');return {ok:true,id:previo.values[0],repetido:true,documento:doc};}}
 var asig=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+doc],id='PROC-'+Utilities.getUuid();crmRecord_(tabla,[id,doc,anio,proceso,resultado,String(datos.respondio||'No aplica'),obs,canal,CRM_OPERADOR_.id,crmActorNombre_(),rol,asig?asig.values[2]:'',new Date(),1,sol,huella]);invalidarCacheLecturas_();return {ok:true,id:id,documento:doc};
}
function eliminarSeguimientoProcesoCRM(id,version){
 if(!CRM_LOCK_HELD_||!CRM_OPERADOR_)throw new Error('Selecciona quién elimina el seguimiento.');var r=crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,false).records.find(function(x){return !x.deleted&&String(x.values[0])===String(id);});if(!r||!version||crmHuella_(r.values)!==version)throw new Error('El seguimiento cambió. Actualiza el historial.');r.deleted=true;r.dirty=true;invalidarCacheLecturas_();return {exito:true,documento:r.values[1],proceso:true};
}
function crmHuellaGestion_(d){return crmHuella_([crmDocumento_(d.documento),String(d.numSeg),d.resultado||d.estado,d.respondio,d.motivo||d.observaciones,d.canal,d.contactoUtilizado,d.mensajeEnviado,CRM_OPERADOR_.id,d.rolRegistro||'Responsable']);}
function guardarGestionCompleta(datos,imgBase64){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario actualizado antes de guardar.');if(!CRM_OPERADOR_)throw new Error('Identifica quién registra antes de guardar.');datos=datos||{};crmRolRegistro_(datos.rolRegistro||'Responsable');var sol=String(datos.solicitudCRM||'');if(sol.length>200)throw new Error('La solicitud de guardado no es válida.');
 if(sol){var previo=crmTablaOpcional_('CONTEXTO_SEGUIMIENTOS',CRM_CONTEXTO_HEADERS_,false).records.find(function(r){return !r.deleted&&r.values[7]===sol;});if(previo){if(previo.values[8]!==crmHuellaGestion_(datos))throw new Error('La solicitud ya fue utilizada con otros datos. Consulta el historial antes de repetir.');var seg=crmTabla_('SEGUIMIENTOS').records.find(function(r){return !r.deleted&&String(r.values[0])===String(previo.values[0]);});if(!seg)throw new Error('Este registro fue eliminado. Consulta el historial y realiza una gestión nueva.');var v=seg.values,p=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+crmDocumento_(datos.documento)];return {exito:true,repetido:true,seguimiento:{item:{idSeg:v[0],numSeg:v[8],fecha:v[1],hora:v[2],canal:v[10],respondio:v[14],resultado:v[15],observaciones:v[17]}},sincronizado:{resultadoFinal:p?p.values[3]:v[15],conclusionFinal:p?p.values[4]:v[17]}};}}
 if(datos.revisionEstudianteCrm&&datos.revisionEstudianteCrm!==crmVersionEstudiante_(datos.documento))throw new Error('El estudiante cambió en otra ventana. Consulta nuevamente su ficha antes de guardar.');
 var res=guardarGestionCompletaBase_(datos,imgBase64);if(res&&res.exito&&res.seguimiento&&res.seguimiento.item)crmContextualizarSeguimiento_(res.seguimiento.item.idSeg,datos);return res;
}

// Revisión de un registro: evita sobrescribir una edición realizada en otra ventana.
function crmVersionSeguimiento_(id){var vista=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'SEGUIMIENTOS'),r=vista.entries.find(function(r){return String(r.values[0])===String(id);});return r?crmHuella_(r.values):'';}
function crmVersionEstudiante_(doc){var r=crmIndiceAsignacion_()[(CRM_PERIODO_||CRM_BASE_)+'|'+crmDocumento_(doc)];return r?crmHuella_(r.values):'';}
function crmLlamar(periodo,nombre,args,operadorToken){
  var permitidas={
    'actualizarPlantilla':actualizarPlantilla,
    'adjuntarEvidenciaGestionPosterior':adjuntarEvidenciaGestionPosterior,
    'adjuntarEvidenciaLoteMasivo':adjuntarEvidenciaLoteMasivo,
    'buscarEstudiante':buscarEstudiante,
    'editarRegistroHistorial':editarRegistroHistorial,
    'eliminarPlantilla':eliminarPlantilla,
    'eliminarRegistroHistorial':eliminarRegistroHistorial,
    'generarReporteDoc':generarReporteDoc,
    'guardarAccionPendiente':guardarAccionPendiente,
    'guardarGestionCompleta':guardarGestionCompleta,
    'guardarNuevaPlantilla':guardarNuevaPlantilla,
    'guardarPlantillaRegistroMasivo':guardarPlantillaRegistroMasivo,
    'listarEvidenciasSeguimiento':listarEvidenciasSeguimiento,
    'listarResponsablesModulo':listarResponsablesModulo,
    'obtenerAccionesPendientes':obtenerAccionesPendientes,
    'obtenerContenidoEvidencia':obtenerContenidoEvidencia,
    'obtenerDashboardYFiltro':obtenerDashboardYFiltro,
    'obtenerDatosAuxiliares':obtenerDatosAuxiliares,
    'obtenerEstadisticasAvanzadas':obtenerEstadisticasAvanzadas,
    'obtenerHistorialEstudiante':obtenerHistorialEstudiante,
    'obtenerListaGestionRapida':obtenerListaGestionRapida,
    'obtenerTodasLasPlantillas':obtenerTodasLasPlantillas,
    'registrarCorreosMasivosManuales':registrarCorreosMasivosManuales,
    'registrarErrorCliente':registrarErrorCliente,
    'registrarResponsableModulo':registrarResponsableModulo,
    'registrarResultadoRapido':registrarResultadoRapido,
    'revisarFirmasCorreoMasivo':revisarFirmasCorreoMasivo,
    'obtenerPeriodosCRM':obtenerPeriodosCRM,
    'instalarPeriodosCRM':instalarPeriodosCRM,
    'migrarSistemaIntegradoCRM':migrarSistemaIntegradoCRM,
    'crearPeriodoCRM':crearPeriodoCRM,
    'revisarCargaListadoCRM':revisarCargaListadoCRM,
    'incorporarCargaListadoCRM':incorporarCargaListadoCRM,
    'historialPorPeriodosCRM':historialPorPeriodosCRM,
    'verificarContactoCRM':verificarContactoCRM,
    'obtenerPaginaDashboardCRM':obtenerPaginaDashboardCRM,
    'obtenerContactoEstudianteCRM':obtenerContactoEstudianteCRM,
    'guardarContactoEstudianteCRM':guardarContactoEstudianteCRM,
    'obtenerOperadorGestionCRM':obtenerOperadorGestionCRM,
    'guardarOperadorGestionCRM':guardarOperadorGestionCRM,
    'obtenerHistorialIntegralCRM':obtenerHistorialIntegralCRM,
    'obtenerConsultaConsolidadaCRM':obtenerConsultaConsolidadaCRM,
    'obtenerReporteGlobalCRM':obtenerReporteGlobalCRM,
    'obtenerCatalogoProcesosCRM':obtenerCatalogoProcesosCRM,
    'guardarIdentidadProcesoCRM':guardarIdentidadProcesoCRM,
    'registrarAsistenteProcesoCRM':registrarAsistenteProcesoCRM,
    'guardarSeguimientoAnualCRM':guardarSeguimientoAnualCRM,
    'obtenerUltimaGestionResponsableCRM':obtenerUltimaGestionResponsableCRM,
    'obtenerDistribucionAcademicaCRM':obtenerDistribucionAcademicaCRM,
    'obtenerUltimaGestionOperadorCRM':obtenerUltimaGestionOperadorCRM,
    'eliminarEvidenciasPendientesCRM':eliminarEvidenciasPendientesCRM,
    'obtenerRevisionResumenCRM':obtenerRevisionResumenCRM,
    'guardarAutorRegistroCRM':guardarAutorRegistroCRM,
    'obtenerAsignacionEstudianteCRM':obtenerAsignacionEstudianteCRM,
    'guardarAsignacionEstudianteCRM':guardarAsignacionEstudianteCRM,
    'buscarEstudiantesProcesoCRM':buscarEstudiantesProcesoCRM,
    'guardarSeguimientoProcesoCRM':guardarSeguimientoProcesoCRM,
    'eliminarSeguimientoProcesoCRM':eliminarSeguimientoProcesoCRM
  };
  if(typeof enviarLoteCorreosMasivos==='function')permitidas.enviarLoteCorreosMasivos=enviarLoteCorreosMasivos;
  if(!Object.prototype.hasOwnProperty.call(permitidas,nombre))throw new Error('Función no disponible en este proyecto: '+nombre);
  args=Array.isArray(args)?args:[];
  CRM_OPERADOR_=null;CRM_AUTORES_CATALOGO_=null;
  CRM_PERIODO_=String(periodo||CRM_BASE_);CRM_FICHA_=null;CRM_HISTORICO_=null;CRM_STORE_=null;CRM_SCHEMA_READY_=null;CRM_READ_VERSION_=null;CRM_INVALIDATE_=false;
  var escritura=/^(guardar|registrar|editar|eliminar|adjuntar|crear|migrar|instalar|incorporar|enviar|actualizar)/.test(nombre)||nombre==='listarResponsablesModulo';
  var props=PropertiesService.getScriptProperties(),lock=null,versionInicio=props.getProperty('CACHE_DATOS_VERSION')||'0';
  try{
    if(escritura){lock=LockService.getScriptLock();if(!lock.tryLock(8000))throw new Error('Hay otro guardado en curso. Los datos de este formulario se conservan; intenta guardar nuevamente en unos segundos.');CRM_LOCK_HELD_=true;props.setProperty('CRM_ESCRITURA_EN_CURSO',String(Date.now()));if(crmIntegrado_())crmRecuperarPendiente_();}
    else{var enCurso=Number(props.getProperty('CRM_ESCRITURA_EN_CURSO')||0);if(props.getProperty('CRM_RECUPERACION_PENDIENTE')==='1')throw new Error('Hay un guardado por recuperar. Guarda nuevamente o ejecuta repararDiarioCRM desde el editor antes de continuar.');if(enCurso&&Date.now()-enCurso<420000)throw new Error('CRM_REINTENTAR: Se están actualizando los datos.');}
    if(['obtenerPeriodosCRM','migrarSistemaIntegradoCRM','instalarPeriodosCRM'].indexOf(nombre)<0){
      if(!crmIntegrado_())throw new Error('Ejecuta migrarSistemaIntegradoCRM una vez antes de abrir el panel actualizado.');
      var ficha=crmFichaPeriodo_();
      if(ficha[2]!=='Abierto'&&/^(guardarContacto|guardarGestion|registrarResultado|editarRegistro|eliminarRegistro|guardarAccion|registrarCorreos|incorporar|enviarLote|adjuntarEvidencia)/.test(nombre))throw new Error('Este periodo está cerrado y solo permite consultas.');
    }
    if(['guardarGestionCompleta','registrarResultadoRapido','registrarCorreosMasivosManuales','adjuntarEvidenciaGestionPosterior','adjuntarEvidenciaLoteMasivo','enviarLoteCorreosMasivos','guardarAsignacionEstudianteCRM','guardarSeguimientoProcesoCRM','eliminarSeguimientoProcesoCRM','obtenerUltimaGestionOperadorCRM'].indexOf(nombre)>=0||(nombre==='editarRegistroHistorial'&&args[4]))crmPrepararOperador_(operadorToken);
    if(nombre==='enviarLoteCorreosMasivos'||nombre==='registrarCorreosMasivosManuales')crmVerificarContacto_((args[0]||[]).map(function(e){return e.documento;}));
    if(nombre==='editarRegistroHistorial'||nombre==='eliminarRegistroHistorial'){
      var token=args[nombre==='editarRegistroHistorial'?5:1];if(!token||token!==(nombre==='eliminarRegistroHistorial'?crmVersionSeguimientoGlobal_(args[0]):crmVersionSeguimiento_(args[0])))throw new Error('Este seguimiento cambió en otra ventana. Cierra y vuelve a abrir el historial antes de editar o eliminar.');
    }
    if(nombre==='registrarResultadoRapido'&&(!args[6]||args[6]!==crmVersionEstudiante_(args[0])))throw new Error('El resultado cambió o no terminó de cargar. Cierra y vuelve a abrir Resultados y evidencias antes de guardar.');
    if(nombre==='registrarCorreosMasivosManuales')crmRolRegistro_(args[9]||'Responsable');
    if(nombre==='registrarResultadoRapido')crmRolRegistro_(args[7]||'Responsable');
    var res=permitidas[nombre].apply(null,args);
    if(nombre==='registrarResultadoRapido'&&res&&res.creado&&res.idSeg)crmContextualizarSeguimiento_(res.idSeg,{documento:args[0],rolRegistro:args[7]||'Responsable'});
    if(nombre==='registrarCorreosMasivosManuales'&&res&&res.idsSeguimientos){res.idsSeguimientos.forEach(function(id){var seg=crmTabla_('SEGUIMIENTOS').records.find(function(r){return !r.deleted&&String(r.values[0])===String(id);});if(seg)crmContextualizarSeguimiento_(id,{documento:seg.values[4],rolRegistro:args[9]||'Responsable'});});}

    if(escritura){crmFlush_();if(props.getProperty('CRM_ARCHIVOS_ELIMINAR')){var limpieza;try{limpieza=crmLimpiarArchivosEliminados_();}catch(errorLimpieza){limpieza={pendientes:1,avisos:['Los datos se guardaron, pero la limpieza de Drive quedó pendiente. Reintenta la limpieza.']};console.warn(String(errorLimpieza));}if(res&&typeof res==='object'&&(nombre==='eliminarRegistroHistorial'||nombre==='eliminarEvidenciasPendientesCRM'))res.archivos=limpieza;}}
    if(nombre==='guardarGestionCompleta'&&res)res.versionDatosCrm=crmVersionEstudiante_(args[0].documento);if(nombre==='guardarAsignacionEstudianteCRM'&&res)res.versionDatosCrm=crmVersionEstudiante_(args[0]);
    if(nombre==='buscarEstudiante'&&res){res.versionDatosCrm=crmVersionEstudiante_(args[0]);res.contactoCrm=crmCondicion_(res.documento,CRM_PERIODO_);var visible=crmResultadoVisible_(res.documento,{resultado:res.resultadoActual,numSeg:res.seguimientoActual,observaciones:res.conclusionActual});res.resultadoActual=visible.resultado;res.conclusionActual=visible.observaciones;res.resultadoHeredado=Boolean(visible.heredado);res.periodoOrigenResultado=visible.periodoOrigen||'';}
    if(['obtenerDashboardYFiltro','obtenerPaginaDashboardCRM'].indexOf(nombre)>=0&&res&&res.lista){res.periodo=CRM_PERIODO_;res.revisionDatos=crmVersionGlobal_();res.lista.forEach(function(e){var c=crmCondicion_(e.documento,CRM_PERIODO_);e.contactoCrm={bloqueado:c.bloqueado,condicion:c.condicion,antecedente:c.antecedente};});}
    if(nombre==='obtenerEstudiantesParaMasivo'&&Array.isArray(res))res=res.filter(function(e){return !crmCondicion_(e.documento,CRM_PERIODO_).bloqueado;});
    if(nombre==='obtenerHistorialEstudiante'&&res){res.versionDatosCrm=crmVersionEstudiante_(args[0]);(res.historial||[]).forEach(function(item){item.versionCrm=crmVersionSeguimiento_(item.idSeg);});}
    if(!escritura&&(props.getProperty('CACHE_DATOS_VERSION')||'0')!==versionInicio)throw new Error('CRM_REINTENTAR: Los datos se actualizaron durante la consulta.');
    return res==null?null:JSON.parse(JSON.stringify(res));
  }finally{
    if(lock&&CRM_LOCK_HELD_){crmInvalidarReal_();props.deleteProperty('CRM_ESCRITURA_EN_CURSO');CRM_LOCK_HELD_=false;lock.releaseLock();}
    CRM_OPERADOR_=null;CRM_AUTORES_CATALOGO_=null;CRM_PERIODO_='';CRM_FICHA_=null;CRM_HISTORICO_=null;CRM_STORE_=null;CRM_READ_VERSION_=null;CRM_SCHEMA_READY_=null;CRM_INVALIDATE_=false;
  }
}

// Consulta global: los procesos nunca escriben estados ni contadores de matrícula.
function obtenerConsultaConsolidadaCRM(documento){
 var doc=crmDocumento_(documento),maestro=crmIndiceMaestro_()[doc];
 if(!maestro)throw new Error('No se encontró la ficha del estudiante.');
 var actuales=Object.create(null),movimientos=[],ultimo=null,marca=-Infinity,contextos=crmContextoPorId_(),asistentes=0;
 function fecha(v){return v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm'):String(v||'');}
 crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,false).records.forEach(function(r,i){
  var v=r.values;if(r.deleted||crmDocumento_(v[1])!==doc)return;
  var tiempo=v[12] instanceof Date?v[12].getTime():new Date(v[12]).getTime();if(!isFinite(tiempo))tiempo=0;
  var item={id:String(v[0]),anio:v[2],proceso:String(v[3]||''),resultado:String(v[4]||''),respondio:String(v[5]||''),observaciones:String(v[6]||''),canal:String(v[7]||''),autor:String(v[9]||''),rol:String(v[10]||'Responsable'),responsableProceso:String(v[17]||''),asistente:String(v[19]||''),periodoContexto:String(v[20]||''),fecha:fecha(v[12]),marca:tiempo,orden:i};
  movimientos.push(item);if(item.rol==='Asistente')asistentes++;
  var key=String(v[2])+'|'+crmNombreNormal_(v[3]);
  if(!actuales[key]||tiempo>=actuales[key].marca)actuales[key]=item;
  if(tiempo>=marca){marca=tiempo;ultimo=item;}
 });
 var periodos=crmTabla_('ESTUDIANTES_PERIODO').records.filter(function(r){return !r.deleted&&crmDocumento_(r.values[1])===doc;}).map(function(r){
  var v=r.values,autor=crmResolverAutor_(v[2]);return {periodo:String(v[0]),resultado:String(v[3]||'Pendiente de contacto'),conclusion:String(v[4]||''),responsable:autor?autor.nombre:String(v[2]||'Sin asignar')};
 }).sort(function(a,b){return b.periodo.localeCompare(a.periodo,undefined,{numeric:true});});
 var matricula=0;
 crmTabla_('SEGUIMIENTOS').records.forEach(function(r){if(r.deleted||crmDocumento_(r.values[4])!==doc)return;matricula++;var ctx=contextos[String(r.values[0])];if(ctx&&ctx.rol==='Asistente')asistentes++;});
 var periodo=CRM_PERIODO_||CRM_BASE_,seleccionado=periodos.find(function(p){return p.periodo===periodo;})||null;
 var procesos=Object.keys(actuales).map(function(k){return actuales[k];}).sort(function(a,b){return b.marca-a.marca||b.orden-a.orden;});
 var condicion=crmCondicion_(doc,periodo),ficha=maestro.values;
 return {estudiante:{documento:doc,nombre:String(ficha[1]||''),escuela:String(ficha[4]||''),programa:String(ficha[5]||'')},matricula:{periodoSeleccionado:periodo,asignadoEnPeriodo:!!seleccionado,actual:seleccionado,periodos:periodos},procesos:procesos,ultimoProceso:ultimo,resumen:{matricula:matricula,procesos:movimientos.length,total:matricula+movimientos.length,asistentes:asistentes},condicionContacto:condicion.condicion||''};
}

function crmPrincipalesProceso_(){return crmOperadoresCatalogo_().filter(function(r){return ['myriam martinez','fabiola paz'].indexOf(crmNombreNormal_(r.nombre))>=0;});}
function obtenerCatalogoProcesosCRM(){var principales=crmPrincipalesProceso_();return {principales:principales,asistentes:crmOperadoresCatalogo_().filter(function(r){return !principales.some(function(p){return p.id===r.id;});}),faltantes:['Myriam Martinez','Fabiola Paz'].filter(function(n){return !principales.some(function(p){return crmNombreNormal_(p.nombre)===crmNombreNormal_(n);});})};}
function guardarIdentidadProcesoCRM(id){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario.');var r=crmOperadoresCatalogo_().find(function(a){return a.id===String(id);});if(!r)throw new Error('Selecciona una persona activa.');crmAsegurarFirma_();return {autor:r,token:crmOperadorToken_(r)};
}
function registrarAsistenteProcesoCRM(datos){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario.');datos=datos||{};if(!crmPrincipalesProceso_().some(function(r){return r.id===String(datos.responsableProcesoId);}))throw new Error('Selecciona Myriam Martinez o Fabiola Paz antes de registrar un asistente.');
 var nombre=String(datos.nombre||'').trim();if(nombre.length<3||nombre.length>150||/^[=+@-]/.test(nombre))throw new Error('Revisa el nombre del asistente.');
 var nuevo=registrarResponsableModulo({nombre:nombre,correo:String(datos.correo||'').trim(),cargo:'Asistente'});CRM_AUTORES_CATALOGO_=null;invalidarCacheLecturas_();return {ok:true,asistente:crmOperadoresCatalogo_().find(function(a){return a.id===nuevo.id;})};
}
function guardarSeguimientoAnualCRM(datos){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario.');datos=datos||{};
 var principal=crmPrincipalesProceso_().find(function(r){return r.id===String(datos.responsableProcesoId);});if(!principal)throw new Error('Registrado por debe ser Myriam Martinez o Fabiola Paz.');
 var rol=crmRolRegistro_(datos.rolRegistro),idAutor=rol==='Asistente'?String(datos.asistenteId||''):principal.id;
 if(rol==='Asistente'&&(!idAutor||crmPrincipalesProceso_().some(function(r){return r.id===idAutor;})))throw new Error('Selecciona cuál asistente registra el seguimiento.');
 crmPrepararOperador_(datos.tokenAutor);if(CRM_OPERADOR_.id!==idAutor)throw new Error('La identificación del asistente o responsable no coincide. Vuelve a seleccionarlo.');
 var periodo=String(datos.periodoContexto||'');if(!crmLeerPeriodos_().some(function(p){return String(p[0])===periodo;})||Number(periodo.slice(0,4))!==Number(datos.anio))throw new Error('Revisa el año y periodo de referencia.');
 var tabla=crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,true);
 var campos=['responsable_proceso_id','responsable_proceso_nombre','asistente_id','asistente_nombre','periodo_contexto'];
 campos.forEach(function(c,i){if(tabla.headers[16+i]&&tabla.headers[16+i]!==c)throw new Error('Una columna del proceso está ocupada. No se guardó.');});
 campos.forEach(function(c,i){if(tabla.headers[16+i]!==c){tabla.headers[16+i]=c;tabla.headerDirty=true;}});
 var res=guardarSeguimientoProcesoCRM(datos),fila=tabla.records.find(function(r){return !r.deleted&&String(r.values[0])===String(res.id);});
 if(fila&&!res.repetido){fila.values[16]=principal.id;fila.values[17]=principal.nombre;fila.values[18]=rol==='Asistente'?CRM_OPERADOR_.id:'';fila.values[19]=rol==='Asistente'?CRM_OPERADOR_.nombre:'';fila.values[20]=periodo;fila.dirty=true;}
 return res;
}
function obtenerUltimaGestionResponsableCRM(id){
 var elegido=crmOperadoresCatalogo_().find(function(r){return r.id===String(id);});if(!elegido)return {ultimo:null};
 var anterior=CRM_OPERADOR_;try{CRM_OPERADOR_=elegido;return obtenerUltimaGestionOperadorCRM(elegido.id);}finally{CRM_OPERADOR_=anterior;}
}

// Reporte de consulta: una identificación se cuenta una sola vez, en todos los periodos.
function obtenerReporteGlobalCRM(filtro,busqueda,pagina){
 var alumnos=Object.create(null),porPeriodo=Object.create(null),maestro=crmIndiceMaestro_();
 function comparar(a,b){return String(a).localeCompare(String(b),undefined,{numeric:true});}
 crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){
  var v=r.values,doc=crmDocumento_(v[1]),p=String(v[0]||'');if(r.deleted||!doc||!p)return;
  var a=alumnos[doc]||(alumnos[doc]={documento:doc,periodos:Object.create(null),noContactar:false,planTerminado:false}),anterior=a.periodos[p];
  if(!anterior||r.physical>=anterior.physical)a.periodos[p]=r;
  if([v[3]].concat(v.slice(10,13)).some(function(x){return normalizarResultadoGestion_(x)==='Terminó su plan de estudios';}))a.planTerminado=true;
  if([v[3]].concat(v.slice(10,13)).some(function(x){return normalizarResultadoGestion_(x)==='No contactar';}))a.noContactar=true;
  (porPeriodo[p]||(porPeriodo[p]=Object.create(null)))[doc]=true;
 });
 crmTabla_('RESTRICCIONES_CONTACTO').records.forEach(function(r){var a=alumnos[crmDocumento_(r.values[0])];if(!r.deleted&&a&&normalizarResultadoGestion_(r.values[1])==='No contactar')a.noContactar=true;});
 var ps=Object.keys(porPeriodo).sort(comparar),ultimoPeriodo=ps.length?ps[ps.length-1]:'',totales={total:0,activos:0,noActivos:0,noContactar:0,graduados:0,planTerminado:0,enPeriodoReciente:0};
 var lista=Object.keys(alumnos).map(function(doc){
  var a=alumnos[doc],periodos=Object.keys(a.periodos).sort(function(x,y){return comparar(y,x);}),resultado='',origen='';
  periodos.some(function(p){var v=a.periodos[p].values,r=normalizarResultadoGestion_(v[3]);if(!r){for(var n=12;n>=10;n--){r=normalizarResultadoGestion_(v[n]);if(r)break;}}if(r){resultado=r;origen=p;return true;}return false;});
  var m=maestro[doc],v=m?m.values:[],graduado=/^graduad[oa]s?$/.test(crmNombreNormal_(resultado)),plan=a.planTerminado,activo=!graduado&&!a.noContactar,enUltimo=!!a.periodos[ultimoPeriodo];
  totales.total++;totales.activos+=activo?1:0;totales.noActivos+=activo?0:1;totales.noContactar+=a.noContactar?1:0;totales.graduados+=graduado?1:0;totales.planTerminado+=plan?1:0;totales.enPeriodoReciente+=enUltimo?1:0;
  return {documento:doc,nombre:String(v[1]||'Ficha no disponible'),codigo:String(v[17]||''),activo:activo,noContactar:a.noContactar,graduado:graduado,planTerminado:plan,resultado:resultado||'Sin seguimiento registrado',periodoResultado:origen,ultimoPeriodo:periodos[0],cantidadPeriodos:periodos.length,enPeriodoReciente:enUltimo};
 });
 filtro=String(filtro||'Todos');if(['Todos','Activos','No activos','No contactar','Graduados','Terminó su plan de estudios','En último listado','Fuera del último listado'].indexOf(filtro)<0)throw new Error('Filtro global no válido.');var q=crmNombreNormal_(busqueda);if(q.length>150)throw new Error('La búsqueda es demasiado larga.');
 lista=lista.filter(function(a){var coincide=filtro==='Todos'||filtro==='Activos'&&a.activo||filtro==='No activos'&&!a.activo||filtro==='No contactar'&&a.noContactar||filtro==='Graduados'&&a.graduado||filtro==='Terminó su plan de estudios'&&a.planTerminado||filtro==='En último listado'&&a.enPeriodoReciente||filtro==='Fuera del último listado'&&!a.enPeriodoReciente;return coincide&&(!q||crmNombreNormal_(a.nombre+' '+a.documento+' '+a.codigo).indexOf(q)>=0);});
 lista.sort(function(a,b){return a.nombre.localeCompare(b.nombre)||comparar(a.documento,b.documento);});var paginas=Math.max(1,Math.ceil(lista.length/50)),pn=Math.max(0,Math.min(Math.floor(Number(pagina)||0),paginas-1));
 return Object.assign(totales,{periodoReciente:ultimoPeriodo,periodos:ps.length,totalFiltrado:lista.length,pagina:pn,totalPaginas:paginas,lista:lista.slice(pn*50,pn*50+50),revision:crmVersionGlobal_()});
}
