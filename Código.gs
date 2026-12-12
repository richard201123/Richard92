// =====================================================================
// BACKEND COMPLETO - CRM SEGUIMIENTO ESTUDIANTES (ENVÍO MASIVO SECCIONADO)
// =====================================================================

function doGet(e) {
  return crmInterfazAnualHtml_()
    .setTitle('CRM Seguimiento Estudiantes · Correos verificados 10')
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
  var html = crmInterfazAnualHtml_().setWidth(1100).setHeight(750);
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
  var criterio = String(criterioBusqueda||'').toLowerCase().trim();if(!criterio)throw new Error('Escribe nombre, documento, código o correo.');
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
      if (docB === criterio || docB.includes(criterio) || nombreB.includes(criterio) || [data[b][6],data[b][7]].some(function(v){return String(v||'').toLowerCase().includes(criterio);})) { filaCoincidente = b; break; }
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

function obtenerDashboardYFiltro(tipoFiltro, responsableFiltro, lecturaActual) {
  var cache = CacheService.getScriptCache();
  var cacheKey = cacheDashboardKey_(tipoFiltro, responsableFiltro) + '_' + versionCacheLecturas_();

  // Ruta rápida: no ejecutar mantenimiento ni escrituras antes de consultar el caché.
  var cached = lecturaActual ? null : cache.get(cacheKey);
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
function obtenerListaGestionRapidaBase_(responsableFiltro,filtroEstado) {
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
  var res = obtenerDestinatariosMasivosCRM(responsableFiltro);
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


function registrarCorreosMasivosManualesBase_(estudiantes, idResponsable, numSeg, observacion, imgBase64, asunto, mensajeTexto, mensajeHtml, nombrePlantilla) {
  if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el panel actualizado antes de guardar.');
  estudiantes=Array.isArray(estudiantes)?estudiantes:[];
  numSeg=String(numSeg||'1').trim();
  observacion=String(observacion||'').trim() || 'Se registra correo enviado externamente.';
  asunto=String(asunto||'').trim();
  mensajeTexto=String(mensajeTexto||'').trim();
  mensajeHtml=String(mensajeHtml||'').trim();
  nombrePlantilla=String(nombrePlantilla||'').trim();

  if(imgBase64&&!/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(String(imgBase64)))throw new Error('La evidencia debe ser una imagen válida.');
  if(imgBase64&&Utilities.base64Decode(String(imgBase64).split(',')[1]).length>15*1024*1024)throw new Error('La evidencia supera los 15 MB.');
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

  crmAvanceCorreo_(35,'Guardando… preparando los seguimientos seleccionados.');
  sh.getRange(sh.getLastRow()+1,1,filas.length,filas[0].length).setValues(filas);

  // Antes se escaneaba SEGUIMIENTOS y DATOS por cada estudiante.
  // Ahora DATOS se actualiza en una sola lectura/escritura de bloque.
  crmAvanceCorreo_(55,'Guardando… actualizando los resultados.');
  actualizarDatosMasivoRapido_(estudiantes,numSeg,relacion.resultado,observacion);

  if(imgBase64 && ids.length){
    crmAvanceCorreo_(65,'Guardando… subiendo y vinculando la evidencia.');
    adjuntarEvidenciaLoteMasivo(ids,imgBase64);
    crmAvanceCorreo_(80,'Guardando… evidencia vinculada.');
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

  if(!idsSeguimientos.some(function(id){return !!mapaFilas[String(id)];}))throw new Error('No se encontró ningún seguimiento para vincular la evidencia.');
  var responsableArchivo=crmActorNombre_(),blobCompartido=Utilities.newBlob(bytes,mime,'evidencia_lote_'+fecha.getTime()+'.'+ext),creadoCompartido=crearArchivoEvidencia_(responsableArchivo,blobCompartido,blobCompartido.getName());
  idsSeguimientos.forEach(function(idSeg,idx){
    var fila=mapaFilas[String(idSeg)];
    if(!fila) return;

    var row=data[fila-1];
    var doc=String(row[4]||'').trim();
    var responsable=crmActorNombre_();
    var canal=String(row[10]||'Correo');

    // La nueva evidencia conserva al autor que adjunta; el seguimiento mantiene su autor original.

    var creado=creadoCompartido;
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
  if(crmRegistroDirectoPorId_(idSeguimiento)){if(imgBase64)throw new Error('Adjunta evidencias desde el historial de este registro.');return editarEstadoAcademicoCRM({id:idSeguimiento,estado:nuevoResultado,observaciones:nuevasObservaciones,version:arguments[5]});}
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
function carpetaBaseEvidencias_(){var p=PropertiesService.getScriptProperties(),id=p.getProperty('EVID_BASE_FOLDER_ID');if(id){try{var guardada=DriveApp.getFolderById(id);guardada.getName();if(guardada.isTrashed())throw new Error('Carpeta en la papelera');return guardada;}catch(e){p.deleteProperty('EVID_BASE_FOLDER_ID');}}var it=DriveApp.getFoldersByName('SEGUIMIENTO_ESTUDIANTES'),f=it.hasNext()?it.next():DriveApp.createFolder('SEGUIMIENTO_ESTUDIANTES');p.setProperty('EVID_BASE_FOLDER_ID',f.getId());return f;}
function carpetaEvidenciasResponsable_(responsable){responsable=String(responsable||'Sin responsable').trim()||'Sin responsable';var p=PropertiesService.getScriptProperties(),key=claveCarpetaEvidencia_(responsable),id=p.getProperty(key);if(id){try{var guardada=DriveApp.getFolderById(id);guardada.getName();if(guardada.isTrashed())throw new Error('Carpeta en la papelera');return guardada;}catch(e){p.deleteProperty(key);}}var base=carpetaBaseEvidencias_(),it=base.getFoldersByName(responsable),f=it.hasNext()?it.next():base.createFolder(responsable);p.setProperty(key,f.getId());return f;}
function crearArchivoEvidencia_(responsable,blob,nombreArchivo){
  var f,a;
  try{f=carpetaEvidenciasResponsable_(responsable);blob.setName(nombreArchivo);a=f.createFile(blob);}
  catch(error){
    registrarErrorSistema_('Guardar archivo de evidencia',error,{responsable:String(responsable||''),carpeta:f?f.getId():'',etapa:'Drive'});
    throw new Error('No se pudo guardar la evidencia en Drive. La cuenta que ejecuta la aplicación debe tener permiso de escritura en la carpeta de evidencias y autorización para usar Drive. Revisa la implementación y ejecuta diagnosticarSistema en el editor. Detalle: '+String(error.message||error));
  }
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
 var versionInforme=PropertiesService.getScriptProperties().getProperty('CACHE_DATOS_VERSION')||'0';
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

    if((PropertiesService.getScriptProperties().getProperty('CACHE_DATOS_VERSION')||'0')!==versionInforme)throw new Error('Los datos cambiaron mientras se preparaba el informe. Vuelve a generarlo para usar una lectura actualizada.');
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
  var key='crm2:tabla:'+nombre+':'+crmVersionGlobal_(),values=(CRM_LOCK_HELD_||CRM_LECTURA_ACTUAL_MASIVO_)?null:crmCacheLeer_(key);
  if(!values){values=sh.getDataRange().getValues();if(!CRM_LOCK_HELD_&&!CRM_LECTURA_ACTUAL_MASIVO_)crmCacheGuardar_(key,values);}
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
function revisarCargaListadoBaseCRM(){var s=crmCargaSnapshot_(),p=crmPrepararCarga_(s);return {periodo:s.periodo,huella:s.huella,nuevos:p.nuevos,actualizados:p.actualizados,identicos:p.identicos,duplicados:p.duplicados,errores:p.errores,detalle:p.operaciones.map(function(o){var c=crmCondicion_(o.documento,s.periodo);return {documento:o.documento,nombre:o.fila[1],accion:!o.index?(crmIndiceMaestro_()[o.documento]?'Existente · agregar al periodo':'Nuevo en el sistema'):(o.cambio?'Actualizar datos':'Sin cambios'),condicion:c.condicion,antecedente:c.antecedente};})};}
function incorporarCargaListadoCRM(huella,tipoIngreso,actualizarTipo){
  if(crmFichaPeriodo_()[2]!=='Abierto')throw new Error('El periodo está cerrado.');var lock=crmBloqueo_();lock.waitLock(30000);
  try{
    var s=crmCargaSnapshot_();if((tipoIngreso===undefined?s.huella:crmHuellaRevisionTipo_(s.huella,crmValidarTipoIngreso_(tipoIngreso),actualizarTipo===true))!==huella)throw new Error('El listado o sus registros cambiaron. Vuelve a revisar.');var p=crmPrepararCarga_(s);if(p.errores.length)throw new Error('Corrige los errores antes de incorporar.');if(!p.operaciones.length)throw new Error('No hay estudiantes para incorporar.');
    var vista=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');p.operaciones.forEach(function(o){if(!o.cambio)return;if(o.index)vista.getRange(o.index,1,1,11).setValues([o.fila.slice(0,11)]);else vista.appendRow(o.fila);});
    if(tipoIngreso!==undefined)crmRegistrarTiposIngreso_(p.operaciones,s,tipoIngreso,actualizarTipo===true);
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
function crmAsegurarFirma_(){var p=PropertiesService.getScriptProperties();if(!p.getProperty('CRM_FIRMA_AUTORES_V3'))p.setProperty('CRM_FIRMA_AUTORES_V3',Utilities.getUuid()+Utilities.getUuid());}
// La selección pertenece al formulario; no se persiste en UserProperties.
function obtenerOperadorGestionCRM(estado){
 estado=estado||{};var autores=crmOperadoresCatalogo_(),lista=crmCatalogoAsignados_(),r=null;
 if(estado.token){crmPrepararOperador_(estado.token);r=CRM_OPERADOR_;}
 var vista=estado.vista===undefined?'':String(estado.vista);if(vista&&vista!=='Todos'&&!lista.some(function(x){return x.id===vista;}))vista='Todos';
 return {operador:r,token:r?crmOperadorToken_(r):'',responsables:lista,autores:autores,vista:vista};
}
function guardarOperadorGestionCRM(id,tokenActual){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario actualizado.');id=String(id||'');crmAsegurarFirma_();
 if(!id)return obtenerOperadorGestionCRM();
 var lista=crmCatalogoAsignados_(),vista=id,r=id==='Todos'?null:crmResolverAutor_(id);
 if(id!=='Todos'&&!lista.some(function(x){return x.id===vista;})){var propia=r&&lista.find(function(x){return x.autorId===r.id;});vista=propia?propia.id:'Todos';}
 if(id!=='Todos'&&!r&&!lista.some(function(x){return x.id===id;}))throw new Error('Selecciona un responsable con asignaciones en el periodo.');
 if(!r&&tokenActual){crmPrepararOperador_(tokenActual);r=CRM_OPERADOR_;}
 return obtenerOperadorGestionCRM({token:r?crmOperadorToken_(r):'',vista:vista});
}
function guardarAutorRegistroCRM(id,vistaActual){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario actualizado.');var r=crmOperadoresCatalogo_().find(function(a){return a.id===String(id);});if(!r)throw new Error('Selecciona quién registra entre las personas activas.');crmAsegurarFirma_();
 return obtenerOperadorGestionCRM({token:crmOperadorToken_(r),vista:vistaActual===undefined?'':vistaActual});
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
 var q=crmNombreNormal_(criterio);if(q.length<3)throw new Error('Escribe al menos tres caracteres para buscar.');var filas=crmTabla_('datos').records.filter(function(r){if(r.deleted||!r.values[0])return false;return crmNombreNormal_(r.values[0])===q||crmNombreNormal_(r.values[17])===q||crmNombreNormal_(r.values[1]).indexOf(q)>=0||[r.values[6],r.values[7]].some(function(v){return String(v||'').toLowerCase().includes(String(criterio||'').trim().toLowerCase());});});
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
    'obtenerDestinatariosMasivosCRM':obtenerDestinatariosMasivosCRM,
    'obtenerDatosAuxiliares':obtenerDatosAuxiliares,
    'obtenerEstadisticasAvanzadas':obtenerEstadisticasAvanzadas,
    'obtenerHistorialEstudiante':obtenerHistorialEstudiante,
    'obtenerListaGestionRapida':obtenerListaGestionRapida,
    'obtenerTodasLasPlantillas':obtenerTodasLasPlantillas,
    'registrarCorreosMasivosManuales':registrarCorreosMasivosManuales,
    'registrarErrorCliente':registrarErrorCliente,
    'registrarResponsableModulo':registrarResponsableModulo,
    'registrarResultadoRapido':registrarResultadoRapido,
    'registrarEstadoAcademicoCRM':registrarEstadoAcademicoCRM,
    'editarEstadoAcademicoCRM':editarEstadoAcademicoCRM,
    'obtenerFormularioEdicionCRM':obtenerFormularioEdicionCRM,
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
    'obtenerListaProcesoCRM':obtenerListaProcesoCRM,
    'guardarSeguimientoProcesoCRM':guardarSeguimientoProcesoCRM,
    'eliminarSeguimientoProcesoCRM':eliminarSeguimientoProcesoCRM
  };
  if(typeof enviarLoteCorreosMasivos==='function')permitidas.enviarLoteCorreosMasivos=enviarLoteCorreosMasivos;
  if(!Object.prototype.hasOwnProperty.call(permitidas,nombre))throw new Error('Función no disponible en este proyecto: '+nombre);
  args=Array.isArray(args)?args:[];
  CRM_OPERADOR_=null;CRM_AUTORES_CATALOGO_=null;
  CRM_PERIODO_=String(periodo||CRM_BASE_);CRM_FICHA_=null;CRM_HISTORICO_=null;CRM_STORE_=null;CRM_SCHEMA_READY_=null;CRM_READ_VERSION_=null;CRM_INVALIDATE_=false;
  CRM_PROGRESO_CORREO_=nombre==='registrarCorreosMasivosManuales'&&args[10]?crmClaveProgresoCorreo_(args[10],CRM_PERIODO_,operadorToken):null;crmAvanceCorreo_(5,'Guardando… validando el periodo y los destinatarios.');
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
    if(['editarEstadoAcademicoCRM','registrarEstadoAcademicoCRM','guardarGestionCompleta','registrarResultadoRapido','registrarCorreosMasivosManuales','adjuntarEvidenciaGestionPosterior','adjuntarEvidenciaLoteMasivo','enviarLoteCorreosMasivos','guardarAsignacionEstudianteCRM','guardarSeguimientoProcesoCRM','eliminarSeguimientoProcesoCRM','obtenerUltimaGestionOperadorCRM'].indexOf(nombre)>=0||(nombre==='editarRegistroHistorial'&&(args[4]||crmRegistroDirectoPorId_(args[0]))))crmPrepararOperador_(operadorToken);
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

    if(nombre==='registrarCorreosMasivosManuales')crmAvanceCorreo_(90,'Guardando… confirmando los registros en las hojas.');
    if(escritura){crmFlush_();if(props.getProperty('CRM_ARCHIVOS_ELIMINAR')){var limpieza;try{limpieza=crmLimpiarArchivosEliminados_();}catch(errorLimpieza){limpieza={pendientes:1,avisos:['Los datos se guardaron, pero la limpieza de Drive quedó pendiente. Reintenta la limpieza.']};console.warn(String(errorLimpieza));}if(res&&typeof res==='object'&&(nombre==='eliminarRegistroHistorial'||nombre==='eliminarEvidenciasPendientesCRM'))res.archivos=limpieza;}}
    if(nombre==='guardarGestionCompleta'&&res)res.versionDatosCrm=crmVersionEstudiante_(args[0].documento);if(nombre==='guardarAsignacionEstudianteCRM'&&res)res.versionDatosCrm=crmVersionEstudiante_(args[0]);
    if(nombre==='buscarEstudiante'&&res){res.tipoIngreso=crmTipoIngreso_(res.documento);res.versionDatosCrm=crmVersionEstudiante_(res.documento);res.contactoCrm=crmCondicion_(res.documento,CRM_PERIODO_);var visible=crmResultadoVisible_(res.documento,{resultado:res.resultadoActual,numSeg:res.seguimientoActual,observaciones:res.conclusionActual});res.resultadoActual=visible.resultado;res.conclusionActual=visible.observaciones;res.resultadoHeredado=Boolean(visible.heredado);res.periodoOrigenResultado=visible.periodoOrigen||'';}
    if(['obtenerDashboardYFiltro','obtenerPaginaDashboardCRM'].indexOf(nombre)>=0&&res&&res.lista){res.periodo=CRM_PERIODO_;res.revisionDatos=crmVersionGlobal_();res.lista.forEach(function(e){e.tipoIngreso=crmTipoIngreso_(e.documento);var c=crmCondicion_(e.documento,CRM_PERIODO_);e.contactoCrm={bloqueado:c.bloqueado,condicion:c.condicion,antecedente:c.antecedente};});}
    if(nombre==='obtenerEstudiantesParaMasivo'&&Array.isArray(res))res=res.filter(function(e){return !crmCondicion_(e.documento,CRM_PERIODO_).bloqueado;});
    if(nombre==='obtenerHistorialEstudiante'&&res){res.versionDatosCrm=crmVersionEstudiante_(args[0]);(res.historial||[]).forEach(function(item){item.versionCrm=crmVersionSeguimiento_(item.idSeg);});}
    if(!escritura&&nombre!=='generarReporteDoc'&&(props.getProperty('CACHE_DATOS_VERSION')||'0')!==versionInicio)throw new Error('CRM_REINTENTAR: Los datos se actualizaron durante la consulta.');
    if(nombre==='registrarCorreosMasivosManuales')crmAvanceCorreo_(100,'Guardado completado.');
    return res==null?null:JSON.parse(JSON.stringify(res));
  }catch(errorCorreo){
    if(nombre==='registrarCorreosMasivosManuales'){
      registrarErrorSistema_('Registro de correo masivo',errorCorreo,{periodo:CRM_PERIODO_,etapa:CRM_ETAPA_CORREO_||'Validación inicial',cantidad:Array.isArray(args[0])?args[0].length:0});
      throw new Error('No se confirmó el registro de correos. Etapa: '+(CRM_ETAPA_CORREO_||'validación inicial')+' '+String(errorCorreo.message||errorCorreo)+' Consulta el historial antes de repetir si se interrumpió la confirmación.');
    }
    throw errorCorreo;
  }finally{
    CRM_ETAPA_CORREO_='';CRM_PROGRESO_CORREO_=null;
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
  return {documento:doc,nombre:String(v[1]||'Ficha no disponible'),escuela:String(v[4]||'Sin escuela'),programa:String(v[5]||'Sin programa'),codigo:String(v[17]||''),correo1:String(v[6]||''),correo2:String(v[7]||''),activo:activo,noContactar:a.noContactar,graduado:graduado,planTerminado:plan,resultado:resultado||'Sin seguimiento registrado',periodoResultado:origen,ultimoPeriodo:periodos[0],cantidadPeriodos:periodos.length,enPeriodoReciente:enUltimo};
 });
 filtro=String(filtro||'Todos');if(['Todos','Activos','No activos','No contactar','Graduados','Terminó su plan de estudios','En último listado','Fuera del último listado'].indexOf(filtro)<0)throw new Error('Filtro global no válido.');var q=crmNombreNormal_(busqueda);if(q.length>150)throw new Error('La búsqueda es demasiado larga.');
 lista=lista.filter(function(a){var coincide=filtro==='Todos'||filtro==='Activos'&&a.activo||filtro==='No activos'&&!a.activo||filtro==='No contactar'&&a.noContactar||filtro==='Graduados'&&a.graduado||filtro==='Terminó su plan de estudios'&&a.planTerminado||filtro==='En último listado'&&a.enPeriodoReciente||filtro==='Fuera del último listado'&&!a.enPeriodoReciente;return coincide&&(!q||crmNombreNormal_(a.nombre+' '+a.documento+' '+a.codigo+' '+a.correo1+' '+a.correo2).indexOf(q)>=0);});
 lista.sort(function(a,b){return a.nombre.localeCompare(b.nombre)||comparar(a.documento,b.documento);});var paginas=Math.max(1,Math.ceil(lista.length/50)),pn=Math.max(0,Math.min(Math.floor(Number(pagina)||0),paginas-1));
 var escuelas=Object.create(null),programas=Object.create(null);lista.forEach(function(a){escuelas[a.escuela]=(escuelas[a.escuela]||0)+1;var k=a.programa+' · '+a.escuela;programas[k]=(programas[k]||0)+1;});function agrupar(m){return Object.keys(m).map(function(n){return {nombre:n,total:m[n]};}).sort(function(a,b){return b.total-a.total||a.nombre.localeCompare(b.nombre);});}return Object.assign(totales,{distribucionEscuelas:agrupar(escuelas),distribucionProgramas:agrupar(programas),periodoReciente:ultimoPeriodo,periodos:ps.length,totalFiltrado:lista.length,pagina:pn,totalPaginas:paginas,lista:lista.slice(pn*50,pn*50+50),revision:crmVersionGlobal_()});
}

var CRM_TIPO_INGRESO_HEADERS_=['periodo','documento','tipo_ingreso','registrado_el','usuario','carga_origen'];
function crmValidarTipoIngreso_(tipo){if(['Nuevo','Antiguo'].indexOf(String(tipo))<0)throw new Error('Selecciona Nuevo o Antiguo para este cargue.');return String(tipo);}
function crmTiposIngreso_(){var s=crmEstado_();if(!s.tiposIngreso){s.tiposIngreso=Object.create(null);crmTablaOpcional_('TIPO_INGRESO_PERIODO',CRM_TIPO_INGRESO_HEADERS_,false).records.forEach(function(r){if(!r.deleted)s.tiposIngreso[String(r.values[0])+'|'+crmDocumento_(r.values[1])]=r;});}return s.tiposIngreso;}
function crmTipoIngreso_(doc){var r=crmTiposIngreso_()[(CRM_PERIODO_||CRM_BASE_)+'|'+crmDocumento_(doc)];return r&&r.values[2]==='Nuevo'?'Nuevo':'Antiguo';}
function crmRegistrarTiposIngreso_(operaciones,s,tipo,actualizar){
 tipo=crmValidarTipoIngreso_(tipo);var tabla=crmTablaOpcional_('TIPO_INGRESO_PERIODO',CRM_TIPO_INGRESO_HEADERS_,true);if(JSON.stringify(tabla.headers.slice(0,6))!==JSON.stringify(CRM_TIPO_INGRESO_HEADERS_))throw new Error('Revisa los encabezados de TIPO_INGRESO_PERIODO.');var mapa=crmTiposIngreso_();
 operaciones.forEach(function(o){var key=s.periodo+'|'+o.documento,r=mapa[key];var determinado=crmTipoAutomaticoIngreso_(o.documento,s);if(r&&r.values[2]===determinado)return;var valores=[s.periodo,o.documento,determinado,new Date(),usuarioRegistroSeguro_(),s.origen];if(r){r.values=valores;r.dirty=true;}else mapa[key]=crmRecord_(tabla,valores);});
}
function revisarCargaListadoCRM(tipo,actualizar){var res=revisarCargaListadoBaseCRM();if(tipo!==undefined){res.tipoIngreso=crmValidarTipoIngreso_(tipo);res.actualizarTipo=actualizar===true;res.huella=crmHuellaRevisionTipo_(res.huella,res.tipoIngreso,res.actualizarTipo);var snapshot=crmCargaSnapshot_();res.detalle.forEach(function(o){o.tipoIngreso=crmTipoAutomaticoIngreso_(o.documento,snapshot);});}return res;}
function obtenerListaGestionRapida(responsable,estado,tipo){var res=obtenerListaGestionRapidaBase_(responsable,estado);res.lista=(res.lista||[]).map(function(e){e.tipoIngreso=crmTipoIngreso_(e.documento);return e;}).filter(function(e){return !tipo||tipo==='Todos'||e.tipoIngreso===tipo;});return res;}

function crmHuellaRevisionTipo_(base,tipo,actualizar){var mapa=crmTiposIngreso_(),p=CRM_PERIODO_||CRM_BASE_,valores=Object.keys(mapa).filter(function(k){return k.indexOf(p+'|')===0;}).sort().map(function(k){return mapa[k].values;});return crmHuella_([base,tipo,actualizar===true,valores]);}

function crmTipoAutomaticoIngreso_(doc,s){
 if(!s.ingresoPrevio){var existe=Object.create(null),anterior=Object.create(null);s.master.forEach(function(r){existe[crmDocumento_(r[0])]=true;});crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(!r.deleted&&String(r.values[0]).localeCompare(s.periodo,undefined,{numeric:true})<0)anterior[crmDocumento_(r.values[1])]=true;});s.ingresoPrevio={existe:existe,anterior:anterior};}
 var previo=crmTiposIngreso_()[s.periodo+'|'+doc];if(s.ingresoPrevio.anterior[doc])return 'Antiguo';if(previo&&previo.values[2]==='Nuevo')return 'Nuevo';return s.ingresoPrevio.existe[doc]?'Antiguo':'Nuevo';
}

function registrarCorreosMasivosManuales(estudiantes,responsable,num,obs,img,asunto,texto,html,plantilla,rol,solicitud){
 if(!CRM_LOCK_HELD_||!CRM_OPERADOR_)throw new Error('Identifica quién realiza la gestión antes de registrar.');
 solicitud=String(solicitud||'');if(!solicitud)return registrarCorreosMasivosManualesBase_(estudiantes,responsable,num,obs,img,asunto,texto,html,plantilla);
 if(solicitud.length>180)throw new Error('Solicitud de registro no válida.');var headers=['solicitud','huella','registrados','fecha','autor','periodo','evidencia'],tabla=crmTablaOpcional_('LOTES_CORREO_CONFIRMADOS',headers,true),hash=crmHuella_([estudiantes,responsable,num,obs,img||'',asunto,texto,html,plantilla,rol||'Responsable',CRM_OPERADOR_.id]);
 if(headers.some(function(h,i){return tabla.headers[i]!==h;}))throw new Error('La hoja LOTES_CORREO_CONFIRMADOS tiene una estructura diferente. Revisa sus encabezados antes de registrar.');
 var previo=tabla.records.find(function(r){return !r.deleted&&r.values[0]===solicitud;});if(previo){if(previo.values[1]!==hash||previo.values[4]!==CRM_OPERADOR_.id||previo.values[5]!==CRM_PERIODO_)throw new Error('La solicitud ya corresponde a otro contenido. Revisa el historial antes de repetir.');return {ok:true,repetido:true,registrados:previo.values[2],idsSeguimientos:[],evidencia:previo.values[6]===true};}
 var res=registrarCorreosMasivosManualesBase_(estudiantes,responsable,num,obs,img,asunto,texto,html,plantilla);if(!res||res.ok!==true)throw new Error('No se confirmó el registro masivo.');crmRecord_(tabla,[solicitud,hash,res.registrados,new Date(),CRM_OPERADOR_.id,CRM_PERIODO_,!!img]);return res;
}

var CRM_PROGRESO_CORREO_=null,CRM_ETAPA_CORREO_='';
function crmClaveProgresoCorreo_(solicitud,periodo,token){return 'correo-progreso:'+crmHuella_([String(solicitud),String(periodo),String(token)]);}
function crmAvanceCorreo_(porcentaje,mensaje){
 CRM_ETAPA_CORREO_=mensaje;
 if(!CRM_PROGRESO_CORREO_)return;
 try{CacheService.getScriptCache().put(CRM_PROGRESO_CORREO_,JSON.stringify({porcentaje:porcentaje,mensaje:mensaje}),600);}catch(e){console.warn('No se pudo actualizar el indicador de guardado.');}
}
// Consulta ligera: no lee hojas, no toma bloqueos y no expone destinatarios.
function obtenerProgresoCorreoCRM(solicitud,periodo,token){
 if(!token||!/^MAS-[A-Za-z0-9-]{1,175}$/.test(String(solicitud||''))||String(token).length>2000||String(periodo).length>80)return null;
 try{var valor=CacheService.getScriptCache().get(crmClaveProgresoCorreo_(solicitud,periodo,token));return valor?JSON.parse(valor):null;}catch(e){return null;}
}

function obtenerListaProcesoCRM(f){
 f=f||{};var periodo=String(f.periodo||CRM_PERIODO_),tipo=String(f.tipo||'Todos'),q=crmNombreNormal_(f.busqueda||''),proceso=crmNombreNormal_(f.proceso||'');
 if(!crmLeerPeriodos_().some(function(p){return String(p[0])===periodo;})||['Todos','Nuevo','Antiguo'].indexOf(tipo)<0||q.length>150)throw new Error('Revisa el periodo y los filtros de la lista.');
 var autor=null;if(f.tokenAutor){crmPrepararOperador_(f.tokenAutor);autor=CRM_OPERADOR_;}
 if(f.inicio==='continuar'&&(!autor||!proceso))throw new Error('Selecciona quién registra y escribe el proceso para retomar su último seguimiento.');
 var maestro=crmIndiceMaestro_(),tipos=crmTiposIngreso_(),vistos=Object.create(null),lista=[];
 crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){var p=r.values,doc=crmDocumento_(p[1]);if(r.deleted||String(p[0])!==periodo||!doc||vistos[doc])return;vistos[doc]=true;var m=maestro[doc];if(!m)return;var v=m.values,t=tipos[periodo+'|'+doc],clase=t&&t.values[2]==='Nuevo'?'Nuevo':'Antiguo';if(tipo!=='Todos'&&tipo!==clase)return;
 if(q&&crmNombreNormal_([doc,v[1],v[5],v[17],v[6],v[7]].join(' ')).indexOf(q)<0)return;
 lista.push({documento:doc,nombre:String(v[1]||''),programa:String(v[5]||''),tipo:clase,correo1:String(v[6]||''),correo2:String(v[7]||''),telefonoFijo:String(v[8]||''),telefonoMovil:String(v[9]||'')});
 });
 lista.sort(function(a,b){return a.nombre.localeCompare(b.nombre,'es')||a.documento.localeCompare(b.documento,undefined,{numeric:true});});
 var indices=Object.create(null);lista.forEach(function(r,i){indices[r.documento]=i;});var ultimo=null,marca=-Infinity;
 if(autor&&proceso)crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,false).records.forEach(function(r,i){var v=r.values,doc=crmDocumento_(v[1]);if(r.deleted||String(v[8])!==autor.id||String(v[20]||'')!==periodo||crmNombreNormal_(v[3])!==proceso||indices[doc]===undefined||f.principal&&String(v[16])!==String(f.principal))return;var ts=v[12] instanceof Date?v[12].getTime():new Date(v[12]).getTime();if(!isFinite(ts))ts=i;if(ts>=marca){marca=ts;ultimo={documento:doc,nombre:lista[indices[doc]].nombre,autor:String(v[9]),resultado:String(v[4]),fecha:v[12] instanceof Date?Utilities.formatDate(v[12],Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm'):String(v[12]||''),indice:indices[doc]};}});
 var inicio=f.inicio==='continuar'?(ultimo?ultimo.indice+1:0):Math.max(0,Math.floor(Number(f.inicio)||0)),terminado=!!(lista.length&&inicio>=lista.length);inicio=lista.length?Math.min(inicio,lista.length-1):0;var pagina=Math.floor(inicio/50)*50,filas=lista.slice(pagina,pagina+50);
 var paginaDocs=Object.create(null),movimientos=Object.create(null);filas.forEach(function(r){paginaDocs[r.documento]=true;});
 crmTablaOpcional_('SEGUIMIENTOS_PROCESOS',CRM_PROCESO_HEADERS_,false).records.forEach(function(r,i){var v=r.values,doc=crmDocumento_(v[1]);if(r.deleted||!paginaDocs[doc]||String(v[20]||'')!==periodo)return;var ts=v[12] instanceof Date?v[12].getTime():new Date(v[12]).getTime();if(!isFinite(ts))ts=i;if(!movimientos[doc]||ts>=movimientos[doc].marca)movimientos[doc]={marca:ts,proceso:String(v[3]||''),resultado:String(v[4]||''),autor:String(v[9]||''),fecha:v[12] instanceof Date?Utilities.formatDate(v[12],Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm'):String(v[12]||'')};});
 filas.forEach(function(r){r.noContactar=crmCondicion_(r.documento,periodo).condicion==='No contactar';var ult=movimientos[r.documento];r.ultimoProceso=ult?{proceso:ult.proceso,resultado:ult.resultado,autor:ult.autor,fecha:ult.fecha}:null;});
 return {periodo:periodo,total:lista.length,inicio:pagina,lista:filas,seleccionar:lista[inicio]?lista[inicio].documento:'',terminado:terminado,ultimo:ultimo,autor:autor?autor.nombre:''};
}



function registrarEstadoAcademicoCRM(d){
 if(!CRM_LOCK_HELD_||!CRM_OPERADOR_)throw new Error('Selecciona quién registra antes de guardar.');if(crmFichaPeriodo_()[2]!=='Abierto')throw new Error('El periodo está cerrado y solo permite consultas.');d=d||{};
 var doc=crmDocumento_(d.documento),estado=normalizarResultadoGestion_(d.estado),obs=String(d.observaciones||'').trim(),rol=crmRolRegistro_(d.rolRegistro||'Responsable'),sol=String(d.solicitud||'');
 var permitidos=['Generó factura','Matriculado'];
 if(!doc||permitidos.indexOf(estado)<0||!obs||obs.length>10000||!/^EA-[A-Za-z0-9-]{1,170}$/.test(sol))throw new Error('Revisa el estado y describe el motivo de la actualización.');
 var ctx=crmTablaOpcional_('CONTEXTO_SEGUIMIENTOS',CRM_CONTEXTO_HEADERS_,false),huella=crmHuella_([doc,estado,obs,rol,CRM_OPERADOR_.id,CRM_PERIODO_,'EstadoAcademico']);
 var previo=ctx.records.find(function(r){return !r.deleted&&r.values[7]===sol;});
 if(previo){if(previo.values[8]!==huella)throw new Error('Esta solicitud corresponde a otro contenido. Consulta el historial antes de repetir.');if(!crmTabla_('SEGUIMIENTOS').records.some(function(r){return !r.deleted&&r.values[0]===previo.values[0];}))throw new Error('El registro confirmado fue eliminado. Cierra y vuelve a abrir esta opción.');return {ok:true,repetido:true,documento:doc,idSeg:previo.values[0]};}
 var ficha=crmIndiceMaestro_()[doc],asignacion=crmIndiceAsignacion_()[CRM_PERIODO_+'|'+doc];if(!ficha||!asignacion)throw new Error('El estudiante no pertenece al periodo seleccionado.');
 if(!d.revision||d.revision!==crmVersionEstudiante_(doc))throw new Error('La información del estudiante cambió. Cierra y vuelve a abrir la opción para revisar su estado actual.');
 var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=hojaCrm_(ss,'SEGUIMIENTOS'),numeros=seguimientosDocumentoRapidos_(sh,doc),num=['1','2','3'].find(function(n){return !numeros[n];})||'3',ahora=new Date(),zona=Session.getScriptTimeZone(),id='SEG-ESTADO-'+Utilities.getUuid();
 sh.appendRow([id,Utilities.formatDate(ahora,zona,'dd/MM/yyyy'),Utilities.formatDate(ahora,zona,'HH:mm:ss'),ahora,doc,String(ficha.values[1]||''),String(ficha.values[5]||''),crmActorNombre_(),num,'','Actualización de estado','','Actualización académica sin contacto','','No aplica',estado,estado,obs,'','','','No',0,usuarioRegistroSeguro_(),ahora,'Estado actualizado sin contacto inicial']);
 crmContextualizarSeguimiento_(id,{documento:doc,numSeg:num,resultado:estado,respondio:'No aplica',observaciones:obs,canal:'Actualización de estado',rolRegistro:rol,solicitudCRM:sol});
 var contexto=crmTabla_('CONTEXTO_SEGUIMIENTOS').records.find(function(r){return !r.deleted&&r.values[0]===id;});contexto.values[8]=huella;contexto.dirty=true;
 sincronizarEstudianteDesdeSeguimientos_(doc);invalidarCacheLecturas_();return {ok:true,creado:true,documento:doc,idSeg:id,estado:crmResultadoVisible_(doc,{resultado:asignacion.values[3],observaciones:asignacion.values[4]}).resultado,versionDatosCrm:crmVersionEstudiante_(doc)};
}


function crmEsEstadoDirecto_(valores){return ['actualizacion de estado','actualizacion de resultado'].indexOf(crmNombreNormal_(valores[10]))>=0;}
function crmRegistroDirectoPorId_(id){return crmTabla_('SEGUIMIENTOS').records.find(function(r){return !r.deleted&&String(r.values[0])===String(id)&&String(r.values[26])===CRM_PERIODO_&&crmEsEstadoDirecto_(r.values);})||null;}
function obtenerFormularioEdicionCRM(documento,id){
 var doc=crmDocumento_(documento),reg=null;
 if(id){reg=crmTabla_('SEGUIMIENTOS').records.find(function(r){return !r.deleted&&String(r.values[0])===String(id)&&String(r.values[26])===CRM_PERIODO_;});if(!reg)throw new Error('El registro ya no está disponible en el periodo seleccionado.');doc=crmDocumento_(reg.values[4]);}
 else{
   if(!doc)throw new Error('Selecciona un estudiante.');var ficha=buscarEstudiante(doc),hist=obtenerHistorialEstudiante(doc).historial||[];
   if(!hist.length)return {tipo:'nuevo',documento:doc};
   var estado=normalizarResultadoGestion_(ficha.resultadoActual),coincidentes=hist.filter(function(r){return normalizarResultadoGestion_(r.resultado)===estado;}),candidatos=coincidentes.length?coincidentes:hist;
   candidatos.sort(function(a,b){return Number(b.numSeg||0)-Number(a.numSeg||0);});var elegido=candidatos[0];reg=crmTabla_('SEGUIMIENTOS').records.find(function(r){return !r.deleted&&String(r.values[0])===String(elegido.idSeg)&&String(r.values[26])===CRM_PERIODO_;});if(!reg)throw new Error('El registro cambió mientras se consultaba. Intenta nuevamente.');
 }
 var v=reg.values;return {tipo:crmEsEstadoDirecto_(v)?'directo':'contacto',documento:doc,item:{idSeg:String(v[0]),numSeg:String(v[8]||''),canal:String(v[10]||''),respondio:String(v[14]||''),resultado:String(v[15]||''),observaciones:String(v[17]||''),versionCrm:crmHuella_(v)}};
}
function editarEstadoAcademicoCRM(d){
 if(!CRM_LOCK_HELD_||!CRM_OPERADOR_)throw new Error('Elige quién realiza la edición.');if(crmFichaPeriodo_()[2]!=='Abierto')throw new Error('El periodo está cerrado y solo permite consultas.');d=d||{};
 var r=crmRegistroDirectoPorId_(d.id),estado=normalizarResultadoGestion_(d.estado),obs=String(d.observaciones||'').trim();if(!r)throw new Error('Esta opción solo edita registros directos sin contacto.');if(['Generó factura','Matriculado'].indexOf(estado)<0||!obs||obs.length>10000)throw new Error('Selecciona Generó factura o Matriculado y escribe el motivo de la actualización.');
 var v=r.values,doc=crmDocumento_(v[4]),editor='Estado sin contacto editado por '+crmActorNombre_()+' ['+CRM_OPERADOR_.id+']';
 if(!d.version||d.version!==crmHuella_(v)){if(v[15]===estado&&v[17]===obs&&v[14]==='No aplica'&&v[25]===editor)return {ok:true,repetido:true,documento:doc,idSeg:v[0]};throw new Error('Este registro cambió en otra ventana. Cierra y vuelve a abrir la edición para revisar los datos actuales.');}
 v[14]='No aplica';v[15]=estado;v[16]=estado;v[17]=obs;v[24]=new Date();v[25]=editor;r.dirty=true;crmMarcarDoc_(doc);sincronizarEstudianteDesdeSeguimientos_(doc);invalidarCacheLecturas_();
 return {ok:true,editado:true,documento:doc,idSeg:v[0],versionCrm:crmHuella_(v)};
}



function crmExtraerCorreosMasivos_(valor){
 var texto=String(valor||'').replace(/[\u200b\u200c\u200d\ufeff]/g,'').replace(/[^\s<>,;]*<([^<>]+)>/g,' $1 '),vistos=new Set(),lista=[];
 texto.split(/[;,\s]+/).forEach(function(token){
   if(/^mailto:/i.test(token)){token=token.replace(/^mailto:/i,'').split('?')[0];try{token=decodeURIComponent(token);}catch(e){}}
   var partes=(token.match(/@/g)||[]).length>1?token.split(/[|/]+/):[token];
   partes.forEach(function(p){p=p.replace(/^[<('"\[]+|[>)'"\],:.]+$/g,'');var trozos=p.split('@');if(trozos.length!==2||!trozos[0]||trozos[0][0]==='.'||/\.$|\.\./.test(trozos[0])||! /^[a-z0-9.!#$%&'*+\/=?^_`{|}~-]+@[a-z0-9](?:[a-z0-9-]*[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]*[a-z0-9])?)+$/i.test(p))return;var k=p.toLowerCase();if(vistos.has(k))return;vistos.add(k);lista.push(p);});
 });return lista;
}

var CRM_LECTURA_ACTUAL_MASIVO_=false;
function obtenerDestinatariosMasivosCRM(responsable){
 var anterior=CRM_LECTURA_ACTUAL_MASIVO_;CRM_LECTURA_ACTUAL_MASIVO_=true;if(!CRM_LOCK_HELD_){CRM_STORE_=null;CRM_HISTORICO_=null;}try{
 // Leer el listado completo y los correos actuales; no reutilizar el caché del resumen.
 var res=obtenerDashboardYFiltro('Todos',responsable||'Todos',true),vistos=Object.create(null),lista=[];
 (res.lista||[]).forEach(function(e){var doc=crmDocumento_(e.documento);if(!doc)return;var c=crmCondicion_(doc,CRM_PERIODO_||CRM_BASE_);e.contactoCrm={bloqueado:c.bloqueado,condicion:c.condicion};var a=crmExtraerCorreosMasivos_(e.correo1),b=crmExtraerCorreosMasivos_(e.correo2);if(vistos[doc]){var previo=vistos[doc];previo.correo1=crmExtraerCorreosMasivos_(previo.correo1+';'+a.join(';')).join('; ');previo.correo2=crmExtraerCorreosMasivos_(previo.correo2+';'+b.join(';')).join('; ');return;}e.correo1=a.join('; ');e.correo2=b.join('; ');vistos[doc]=e;lista.push(e);});
 var periodo=CRM_PERIODO_||CRM_BASE_,esperados=Object.create(null),correos=Object.create(null),repetidas=0;
 crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){var v=r.values,doc=crmDocumento_(v[1]);if(!r.deleted&&String(v[0])===periodo&&doc&&coincideFiltroResponsable_(v[2],responsable||'Todos'))esperados[doc]=true;});
 crmTabla_('datos').records.forEach(function(r){var v=r.values,doc=crmDocumento_(v[0]);if(r.deleted||!esperados[doc])return;if(correos[doc])repetidas++;var c=correos[doc]||(correos[doc]={a:[],b:[]});c.a=c.a.concat(crmExtraerCorreosMasivos_(v[6]));c.b=c.b.concat(crmExtraerCorreosMasivos_(v[7]));});
 lista.forEach(function(e){var c=correos[e.documento];if(c){e.correo1=crmExtraerCorreosMasivos_(c.a.join(';')).join('; ');e.correo2=crmExtraerCorreosMasivos_(c.b.join(';')).join('; ');}});
 var faltantes=Object.keys(esperados).filter(function(doc){return !vistos[doc];}),sobrantes=lista.filter(function(e){return !esperados[e.documento];});
 if(faltantes.length||sobrantes.length)throw new Error('El conteo no coincide con las asignaciones del periodo. Faltan '+faltantes.length+' estudiantes y sobran '+sobrantes.length+'. No se preparará una lista incompleta.');
 var unicos=Object.create(null),conCorreo=0;lista.forEach(function(e){var a=crmExtraerCorreosMasivos_(e.correo1),b=crmExtraerCorreosMasivos_(e.correo2);if(a.length||b.length)conCorreo++;a.concat(b).forEach(function(c){unicos[c.toLowerCase()]=true;});});
 return {lista:lista,totalAsignados:Object.keys(esperados).length,periodo:periodo,origen:'lectura-actual',sinPaginacion:true,verificacion:{coincide:true,conCorreo:conCorreo,sinCorreo:lista.length-conCorreo,correosUnicos:Object.keys(unicos).length,fichasRepetidas:repetidas}};
 }finally{CRM_LECTURA_ACTUAL_MASIVO_=anterior;}
}

// Interfaz y servidor integrados de esta entrega.
var CRM_HTML_ANUAL_GZIP_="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";
function crmHtmlAnualIntegrado_(){return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(CRM_HTML_ANUAL_GZIP_),'application/gzip')).getDataAsString('UTF-8');}
function crmInterfazAnualHtml_(){return HtmlService.createHtmlOutput(crmHtmlAnualIntegrado_());}
