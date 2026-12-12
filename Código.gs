// =====================================================================
// BACKEND COMPLETO - CRM SEGUIMIENTO ESTUDIANTES (ENVÍO MASIVO SECCIONADO)
// =====================================================================

function doGet(e) {
  return crmInterfazAnualHtml_()
    .setTitle('CRM Seguimiento Estudiantes · Resultados precisos 19')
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
    var dataResp = crmResponsablesLectura_(sheetResp);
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

      var finalFicha=resultadoFinalSeguimientos_(segPorNumero[String(data[i][0]).trim()] || {}, {res1:r1,res2:r2,res3:r3,obs1:o1,obs2:o2,obs3:o3});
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
        resultadoActual: finalFicha.resultado,
        seguimientoActual: finalFicha.numSeg,
        conclusionActual: finalFicha.observaciones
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
  return (CRM_PERIODO_||CRM_BASE_)+'_no_matricula_v7_'+crmVersionGlobal_();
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
    var dataResp = crmResponsablesLectura_(sheetResp);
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
  var responsablesSet = new Set(),contactosReales=Object.create(null),registrosDoc=Object.create(null);
  (dataSeg||[]).slice(1).forEach(function(v){var d=crmDocumento_(v[4]);if(!d)return;registrosDoc[d]=true;if(!crmEsEstadoDirecto_(v))contactosReales[d]=true;});stats.contactados=0;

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
    if(!coincideFiltroResponsable_(idResp,responsableFiltro)) continue;

    var porNumero = segPorNumero[doc] || {};
    var finalSeg = resultadoFinalSeguimientos_(porNumero, {res1:r1,res2:r2,res3:r3,obs1:s1,obs2:s2,obs3:s3});
    finalSeg=crmResultadoVisible_(doc,finalSeg);
    var resultadoUltimo = String(finalSeg.resultado || '').trim();
    var estadoFinal = resultadoUltimo;

    var gestionado = Boolean(resultadoUltimo) || Boolean(porNumero['1'] || porNumero['2'] || porNumero['3']) ||
                     (s1 && s1!=="N/A") || (s2 && s2!=="N/A") || (s3 && s3!=="N/A");

    estadoFinal = normalizarResultadoGestion_(estadoFinal);
    var estadoGral = estadoFinal || (gestionado ? "Contactado" : "Pendiente de contacto");



    var huboContacto=!!contactosReales[doc]||(!registrosDoc[doc]&&gestionado&&!finalSeg.heredado);if(huboContacto)stats.contactados++;
    stats.totales++;
    if (gestionado) {
      stats.gestionados++;
      if (estadoFinal === "Matriculado") {
        stats.matriculados++;
      } else if (crmResultadoNoMatriculado_(estadoFinal)) {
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
    else if (tipoFiltro === "Contactados" && huboContacto) agregar = true;
    else if (tipoFiltro === "Gestionados" && gestionado) agregar = true;
    else if (tipoFiltro === "Sin Gestionar" && !gestionado) agregar = true;
    else if (tipoFiltro === "Matriculados" && estadoFinal === "Matriculado") agregar = true;
    else if (tipoFiltro === "No Matriculados" && crmResultadoNoMatriculado_(estadoFinal)) agregar = true;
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
        contactoReal:huboContacto, documento: doc, codigoEstudiante: colCodigoEstudiante >= 0 ? String(data[i][colCodigoEstudiante] || '').trim() : '', nombre: nombre, programa: prog, responsable: respTexto, estadoGral: estadoGral,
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

function crmNormalizarResultadoBase_(valor) {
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
  var d=crmResponsablesLectura_(sh);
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
    var dataR=crmResponsablesLectura_(sheetR);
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
  stats.resultados.contactados=Number(dashboard.estadisticas.contactados===undefined?dashboard.estadisticas.gestionados:dashboard.estadisticas.contactados);

  // La gráfica de No matriculados desglosa resultados concretos.
  // "Pendiente de contacto" solo entra si realmente está pendiente según el Resumen.
  var detalle={};lista.forEach(function(est){var estado=normalizarResultadoGestion_(est.resultadoActual||'');if(crmResultadoNoMatriculado_(estado))detalle[estado]=(detalle[estado]||0)+1;});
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
      ['Contactados',Number(e.contactados===undefined?e.gestionados:e.contactados)],
      ['Con resultado o gestión',Number(e.gestionados||0)],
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
      ['No va a matricular',Number(r.noVaMatricular||0)],
      ['No matriculado',Math.max(0,Number(e.noMatriculados||0)-Number(r.noVaMatricular||0))],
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
  var vistos=Object.create(null),lista=crmResponsablesLectura_(sh).slice(1).filter(function(r){return r[0];}).map(function(r){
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
  var p=e.ep.values;if(p[16]){r[4]=p[14]||'';r[5]=p[15]||'';}r[10]=p[2]||'';for(var j=0;j<3;j++){r[11+j]=p[7+j]||'';r[14+j]=p[10+j]||'';}return r;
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
  crmTabla_('ESTUDIANTES_PERIODO').records.forEach(function(r){if(r.deleted)return;var p=r.values,doc=crmDocumento_(p[1]);if(!h[doc])h[doc]={periodos:[],noContactar:false};h[doc].periodos.push({periodo:p[0],etiqueta:p[0],resultado:p[3]||'',conclusion:p[4]||'',responsable:p[2]||'',escuela:p[16]?p[14]||'':'',programa:p[16]?p[15]||'':'',origenAcademico:p[16]||'Sin captura histórica',fecha:p[13]||'',noContactar:p.slice(10,13).some(function(v){return normalizarResultadoGestion_(v)==='No contactar';})||p[3]==='No contactar',conclusionNoContactar:(function(){for(var i=2;i>=0;i--)if(normalizarResultadoGestion_(p[10+i])==='No contactar')return p[7+i]||'';return '';})()});if(p[3]==='No contactar'||p.slice(10,13).some(function(v){return normalizarResultadoGestion_(v)==='No contactar';}))h[doc].noContactar=true;});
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
    crmPrepararAcademicoCarga_(p.operaciones);
    var vista=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos');p.operaciones.forEach(function(o){if(!o.cambio)return;if(o.index)vista.getRange(o.index,1,1,11).setValues([o.fila.slice(0,11)]);else vista.appendRow(o.fila);});
    crmAplicarAcademicoCarga_(p.operaciones,s.periodo);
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
  if(!t.headerDirty&&!t.records.some(function(r){return r.dirty;}))return;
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
  var nuevas=t.records.filter(function(r){return r.dirty&&!r.deleted&&!r.physical;}).map(function(r){return r.values;});if(nuevas.length)agregar(t.sh.getLastRow()+1,nuevas);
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
 var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('RESPONSABLES'),rows=sh?crmResponsablesLectura_(sh).slice(1):[],lista=listarResponsablesRegistrados_().filter(function(r){return r.activo&&r.nombre&&!/^escuela\b/i.test(r.nombre.trim());}).map(function(r){return {id:r.id,nombre:r.nombre,cargo:r.cargo||'',alias:[]};});
 lista.forEach(function(r){var fila=rows.find(function(v){return String(v[0]).trim()===r.id;});if(fila&&fila[12])try{var a=JSON.parse(fila[12]);if(Array.isArray(a))r.alias=a.map(String);}catch(e){}});CRM_AUTORES_CATALOGO_=lista;return lista;
}
function crmNombreNormal_(v){return String(v||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().replace(/\s+/g,' ').toLowerCase();}
// Índices exclusivos de esta ejecución: nunca almacenan filtros de otros usuarios.
function crmResponsablesLectura_(sh){
 if(CRM_LOCK_HELD_)return sh.getDataRange().getValues();
 var s=crmEstado_();if(!s.responsablesLectura)s.responsablesLectura=sh.getDataRange().getValues();return s.responsablesLectura;
}
function crmResolverAutor_(valor){
 var raw=String(valor||'').replace(/^R\|/,'').trim(),lista=crmOperadoresCatalogo_(),s=crmEstado_(),idx=s.autoresIndice;
 if(!idx||idx.lista!==lista){
  idx={lista:lista,ids:Object.create(null),nombres:Object.create(null)};
  function agregar(texto,r){var k=crmNombreNormal_(texto);if(!k)return;if(!Object.prototype.hasOwnProperty.call(idx.nombres,k))idx.nombres[k]=r;else if(idx.nombres[k]&&idx.nombres[k].id!==r.id)idx.nombres[k]=null;}
  lista.forEach(function(r){if(!idx.ids[r.id])idx.ids[r.id]=r;agregar(r.nombre,r);(r.alias||[]).forEach(function(a){agregar(a,r);});agregar(r.nombre+' - '+r.cargo,r);});s.autoresIndice=idx;
 }
 return idx.ids[raw]||idx.nombres[crmNombreNormal_(raw)]||null;
}

function crmCatalogoAsignados_(){
 var estadoCatalogo=crmEstado_();if(!CRM_LOCK_HELD_&&estadoCatalogo.catalogoAsignados)return estadoCatalogo.catalogoAsignados;
 var d=hojaCrm_(SpreadsheetApp.getActiveSpreadsheet(),'datos').getDataRange().getValues();var resultado=opcionesResponsablesDatos_(d,{}).filter(function(o){return o.asignacion;}).map(function(o){return {id:o.valor,nombre:o.texto,autorId:o.idResponsable||'',cantidad:o.cantidad||0};});
 if(!CRM_LOCK_HELD_)estadoCatalogo.catalogoAsignados=resultado;return resultado;
}
function crmOperadorToken_(r){
 var estadoFirma=crmEstado_(),secreto=estadoFirma.firmaLectura||PropertiesService.getScriptProperties().getProperty('CRM_FIRMA_AUTORES_V3');if(!secreto)return '';estadoFirma.firmaLectura=secreto;
 var payload=encodeURIComponent(r.id).replace(/~/g,'%7E')+'~'+encodeURIComponent(r.nombre).replace(/~/g,'%7E'),firma=Utilities.computeHmacSha256Signature(payload,secreto).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');return payload+'~'+firma;
}
function crmAsegurarFirma_(){var p=PropertiesService.getScriptProperties();if(!p.getProperty('CRM_FIRMA_AUTORES_V3'))p.setProperty('CRM_FIRMA_AUTORES_V3',Utilities.getUuid()+Utilities.getUuid());}
// La selección pertenece al formulario; no se persiste en UserProperties.
function obtenerOperadorGestionCRM(estado){
 estado=estado||{};var autores=crmOperadoresCatalogo_(),lista=crmCatalogoAsignados_(),r=null;
 if(estado.token){crmPrepararOperador_(estado.token);r=CRM_OPERADOR_;}
 var vista=estado.vista===undefined?'':String(estado.vista);if(vista&&vista!=='Todos'&&!lista.some(function(x){return x.id===vista;}))vista='Todos';
 return {operador:r,token:r?crmOperadorToken_(r):'',responsables:lista,autores:autores.map(function(a){return {id:a.id,nombre:a.nombre,cargo:a.cargo,alias:a.alias,tokenSeleccion:crmOperadorToken_(a)};}),vista:vista};
}
function guardarOperadorGestionCRM(id,tokenActual){
 if(!CRM_LOCK_HELD_&&!PropertiesService.getScriptProperties().getProperty('CRM_FIRMA_AUTORES_V3'))throw new Error('Vuelve a abrir el formulario actualizado.');id=String(id||'');crmAsegurarFirma_();
 if(!id)return obtenerOperadorGestionCRM();
 var lista=crmCatalogoAsignados_(),vista=id,r=id==='Todos'?null:crmResolverAutor_(id);
 if(id!=='Todos'&&!lista.some(function(x){return x.id===vista;})){var propia=r&&lista.find(function(x){return x.autorId===r.id;});vista=propia?propia.id:'Todos';}
 if(id!=='Todos'&&!r&&!lista.some(function(x){return x.id===id;}))throw new Error('Selecciona un responsable con asignaciones en el periodo.');
 if(!r&&tokenActual){crmPrepararOperador_(tokenActual);r=CRM_OPERADOR_;}
 return obtenerOperadorGestionCRM({token:r?crmOperadorToken_(r):'',vista:vista});
}
function guardarAutorRegistroCRM(id,vistaActual){
 if(!CRM_LOCK_HELD_&&!PropertiesService.getScriptProperties().getProperty('CRM_FIRMA_AUTORES_V3'))throw new Error('Vuelve a abrir el formulario actualizado.');var r=crmOperadoresCatalogo_().find(function(a){return a.id===String(id);});if(!r)throw new Error('Selecciona quién registra entre las personas activas.');crmAsegurarFirma_();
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
 lista.forEach(function(e){var doc=crmDocumento_(e.documento);if(vistos[doc])return;vistos[doc]=true;var m=maestro[doc],v=m?m.values:[],ac=crmAcademicoPeriodo_(doc,CRM_PERIODO_||CRM_BASE_),esc=ac.escuela||'Sin escuela registrada',prog=ac.programa||'Sin programa registrado';escuelas[esc]=(escuelas[esc]||0)+1;programas[prog]=(programas[prog]||0)+1;});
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
 var s=crmEstado_();if(s.tablas[nombre])return s.tablas[nombre];var ausentes=s.opcionalesAusentes||(s.opcionalesAusentes=Object.create(null));if(!crear&&ausentes[nombre])return {headers:headers,records:[]};
 var ss=SpreadsheetApp.getActiveSpreadsheet(),sh=ss.getSheetByName(nombre);if(!sh){if(!crear){ausentes[nombre]=true;return {headers:headers,records:[]};}if(!CRM_LOCK_HELD_)throw new Error('No se puede preparar la tabla sin bloqueo de guardado.');sh=ss.insertSheet(nombre);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);}delete ausentes[nombre];return crmTabla_(nombre);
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
  if(['guardarOperadorGestionCRM','guardarAutorRegistroCRM'].indexOf(nombre)>=0&&props.getProperty('CRM_FIRMA_AUTORES_V3'))escritura=false;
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
  var ac=crmAcademicoPeriodo_(doc,periodos[0]);return {origenAcademico:ac.origen,documento:doc,nombre:String(v[1]||'Ficha no disponible'),escuela:ac.escuela||'Sin escuela',programa:ac.programa||'Sin programa',codigo:String(v[17]||''),correo1:String(v[6]||''),correo2:String(v[7]||''),activo:activo,noContactar:a.noContactar,graduado:graduado,planTerminado:plan,resultado:resultado||'Sin seguimiento registrado',periodoResultado:origen,ultimoPeriodo:periodos[0],cantidadPeriodos:periodos.length,enPeriodoReciente:enUltimo};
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



function normalizarResultadoGestion_(valor){
 if(typeof valor!=='string'||valor.length>512)return crmNormalizarResultadoBase_(valor);
 var s=crmEstado_(),c=s.resultadosNormalizados||(s.resultadosNormalizados={valores:Object.create(null),total:0});
 if(Object.prototype.hasOwnProperty.call(c.valores,valor))return c.valores[valor];
 var r=crmNormalizarResultadoBase_(valor);if(c.total<256){c.valores[valor]=r;c.total++;}return r;
}




function crmAcademicoPeriodo_(doc,periodo){
 var ep=crmIndiceAsignacion_()[String(periodo)+'|'+crmDocumento_(doc)],m=crmIndiceMaestro_()[crmDocumento_(doc)],v=m?m.values:[],p=ep?ep.values:[];
 return {escuela:String(p[16]?p[14]||'':v[4]||''),programa:String(p[16]?p[15]||'':v[5]||''),origen:String(p[16]||'Ficha actual sin captura histórica')};
}
function crmPrepararAcademicoCarga_(operaciones){
 var t=crmTabla_('ESTUDIANTES_PERIODO'),nombres=['escuela_periodo','programa_periodo','origen_academico'],docs=Object.create(null),maestro=crmIndiceMaestro_();
 nombres.forEach(function(n,i){var c=14+i;if(t.headers[c]&&t.headers[c]!==n)throw new Error('La columna '+(c+1)+' de ESTUDIANTES_PERIODO ya tiene otro uso. No se modificó el listado.');if(t.headers[c]!==n){t.headers[c]=n;t.headerDirty=true;}});
 operaciones.forEach(function(o){docs[o.documento]=true;});
 t.records.forEach(function(r){var d=crmDocumento_(r.values[1]),m=maestro[d];if(r.deleted||!docs[d]||r.values[16]||!m)return;r.values[14]=m.values[4]||'';r.values[15]=m.values[5]||'';r.values[16]='Referencia de ficha previa al nuevo cargue; historial anterior no confirmado';r.dirty=true;});
}
function crmAplicarAcademicoCarga_(operaciones,periodo){
 var idx=crmIndiceAsignacion_();operaciones.forEach(function(o){var r=idx[periodo+'|'+o.documento];if(!r)throw new Error('No se encontró la asignación académica del cargue.');var escuela=o.fila[4]||'',programa=o.fila[5]||'',origen='Listado confirmado del periodo '+periodo;if(r.values[14]!==escuela||r.values[15]!==programa||r.values[16]!==origen){r.values[14]=escuela;r.values[15]=programa;r.values[16]=origen;r.dirty=true;}});
}





function crmResultadoNoMatriculado_(resultado){return ['no matriculado','no matriculados','no va a matricular','no matricula este semestre'].indexOf(normalizarTexto_(normalizarResultadoGestion_(resultado)))>=0;}

// Interfaz y servidor integrados de esta entrega.
var CRM_HTML_ANUAL_GZIP_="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";
function crmHtmlAnualIntegrado_(){return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(CRM_HTML_ANUAL_GZIP_),'application/gzip')).getDataAsString('UTF-8');}
function crmInterfazAnualHtml_(){return HtmlService.createHtmlOutput(crmHtmlAnualIntegrado_());}
