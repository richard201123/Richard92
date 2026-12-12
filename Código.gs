// =====================================================================
// BACKEND COMPLETO - CRM SEGUIMIENTO ESTUDIANTES (ENVÍO MASIVO SECCIONADO)
// =====================================================================

function doGet(e) {
  return crmInterfazAnualHtml_()
    .setTitle('CRM Seguimiento Estudiantes · Gestión inmediata 27')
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
  return (CRM_PERIODO_||CRM_BASE_)+'_no_matricula_explicita_v8_'+crmVersionGlobal_();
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
  if(n==='no matriculado'||n==='no matriculados')return 'No matriculado';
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
  if(['Contactado','Sin respuesta','Generó factura','Tiene algún pendiente','Matriculado','Matriculará en otro periodo','No va a matricular','No matriculado','No contactar','Datos de contacto incorrecto','Terminó su plan de estudios','Pendiente opción de grado','Requiere acompañamiento'].indexOf(resultado)===-1) throw new Error('Resultado rápido no válido.');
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
      ['No matriculado',Number(e.noMatriculados||0)],
      ['No contactar',Number(r.noContactar||0)],
      ['Datos de contacto incorrecto',Number(r.datosContactoIncorrecto||0)],
      ['Terminó su plan de estudios',Number(r.terminoPlanEstudios||0)],
      ['Pendiente opción de grado',Number(r.pendienteOpcionGrado||0)],
      ['Requiere acompañamiento',Number(r.requiereAcompanamiento||0)],
      ['Pendiente de contacto',Number(r.pendienteContacto||0)],
      ['',''],
      ['NO MATRICULADOS POR RESULTADO','Cantidad / %'],
      ['No matriculado',Number(e.noMatriculados||0)],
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
    'obtenerFichaCompletaCRM':obtenerFichaCompletaCRM,
    'obtenerComplementosFichaCRM':obtenerComplementosFichaCRM,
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

function crmPrincipalesProceso_(){return crmOperadoresCatalogo_();}
function obtenerCatalogoProcesosCRM(){var activos=crmOperadoresCatalogo_();return {principales:activos,asistentes:activos,faltantes:[]};}

function guardarIdentidadProcesoCRM(id){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario.');var r=crmOperadoresCatalogo_().find(function(a){return a.id===String(id);});if(!r)throw new Error('Selecciona una persona activa.');crmAsegurarFirma_();return {autor:r,token:crmOperadorToken_(r)};
}
function registrarAsistenteProcesoCRM(datos){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario.');datos=datos||{};if(!crmPrincipalesProceso_().some(function(r){return r.id===String(datos.responsableProcesoId);}))throw new Error('Selecciona un responsable activo antes de registrar un asistente.');
 var nombre=String(datos.nombre||'').trim();if(nombre.length<3||nombre.length>150||/^[=+@-]/.test(nombre))throw new Error('Revisa el nombre del asistente.');
 var nuevo=registrarResponsableModulo({nombre:nombre,correo:String(datos.correo||'').trim(),cargo:'Asistente'});CRM_AUTORES_CATALOGO_=null;invalidarCacheLecturas_();return {ok:true,asistente:crmOperadoresCatalogo_().find(function(a){return a.id===nuevo.id;})};
}
function guardarSeguimientoAnualCRM(datos){
 if(!CRM_LOCK_HELD_)throw new Error('Vuelve a abrir el formulario.');datos=datos||{};
 var principal=crmPrincipalesProceso_().find(function(r){return r.id===String(datos.responsableProcesoId);});if(!principal)throw new Error('Selecciona un responsable activo para el proceso.');
 var rol=crmRolRegistro_(datos.rolRegistro),idAutor=rol==='Asistente'?String(datos.asistenteId||''):principal.id;
 if(rol==='Asistente'&&(!idAutor||idAutor===principal.id||!crmOperadoresCatalogo_().some(function(r){return r.id===idAutor;})))throw new Error('Selecciona cuál asistente registra el seguimiento.');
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





function crmResultadoNoMatriculado_(resultado){return ['no matriculado','no matriculados'].indexOf(normalizarTexto_(normalizarResultadoGestion_(resultado)))>=0;}






function obtenerComplementosFichaCRM(documento,responsable,nombres){
 var doc=crmDocumento_(documento),periodo=CRM_PERIODO_||CRM_BASE_;if(!crmIndiceAsignacion_()[periodo+'|'+doc])throw new Error('El estudiante no pertenece al periodo seleccionado.');
 var permitidos={verificarContactoCRM:function(){return verificarContactoCRM(doc);},obtenerFormularioEdicionCRM:function(){return obtenerFormularioEdicionCRM(doc,'');},obtenerHistorialIntegralCRM:function(){return obtenerHistorialIntegralCRM(doc,0);},obtenerContactoEstudianteCRM:function(){return obtenerContactoEstudianteCRM(doc);},obtenerAsignacionEstudianteCRM:function(){return obtenerAsignacionEstudianteCRM(doc);},obtenerCatalogoProcesosCRM:function(){return obtenerCatalogoProcesosCRM();},obtenerDatosAuxiliares:function(){return obtenerDatosAuxiliares(responsable);},obtenerHistorialEstudiante:function(){var h=obtenerHistorialEstudiante(doc);h.versionDatosCrm=crmVersionEstudiante_(doc);(h.historial||[]).forEach(function(i){i.versionCrm=crmVersionSeguimiento_(i.idSeg);});return h;},obtenerAccionesPendientes:function(){return obtenerAccionesPendientes(doc);},obtenerConsultaConsolidadaCRM:function(){return obtenerConsultaConsolidadaCRM(doc);}},respuestas={};
 if(!Array.isArray(nombres)||nombres.length>10)throw new Error('Consulta de ficha no válida.');
 nombres.forEach(function(n){if(!Object.prototype.hasOwnProperty.call(permitidos,n))throw new Error('Consulta de ficha no permitida.');if(respuestas[n])return;try{respuestas[n]={datos:permitidos[n]()};}catch(e){respuestas[n]={error:String(e.message||e)};}});return {documento:doc,periodo:periodo,respuestas:respuestas};
}


function obtenerFichaCompletaCRM(criterio){
 var e=buscarEstudiante(criterio);e.tipoIngreso=crmTipoIngreso_(e.documento);e.versionDatosCrm=crmVersionEstudiante_(e.documento);e.contactoCrm=crmCondicion_(e.documento,CRM_PERIODO_);
 var visible=crmResultadoVisible_(e.documento,{resultado:e.resultadoActual,numSeg:e.seguimientoActual,observaciones:e.conclusionActual});e.resultadoActual=visible.resultado;e.conclusionActual=visible.observaciones;e.resultadoHeredado=Boolean(visible.heredado);e.periodoOrigenResultado=visible.periodoOrigen||'';
 e.precargaCRM=obtenerComplementosFichaCRM(e.documento,e.idResponsable,['obtenerDatosAuxiliares','obtenerHistorialEstudiante','obtenerAccionesPendientes','obtenerConsultaConsolidadaCRM','verificarContactoCRM','obtenerFormularioEdicionCRM','obtenerHistorialIntegralCRM','obtenerContactoEstudianteCRM','obtenerAsignacionEstudianteCRM','obtenerCatalogoProcesosCRM']);e.revisionPrecargaCRM=crmVersionGlobal_();return e;
}


// Interfaz y servidor integrados de esta entrega.
var CRM_HTML_ANUAL_GZIP_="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";
function crmHtmlAnualIntegrado_(){return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(CRM_HTML_ANUAL_GZIP_),'application/gzip')).getDataAsString('UTF-8');}
function crmInterfazAnualHtml_(){return HtmlService.createHtmlOutput(crmHtmlAnualIntegrado_());}
