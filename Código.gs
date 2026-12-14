// =====================================================================
// BACKEND COMPLETO - CRM SEGUIMIENTO ESTUDIANTES (ENVÍO MASIVO SECCIONADO)
// =====================================================================

function doGet(e) {
  return crmInterfazAnualHtml_()
    .setTitle('CRM Seguimiento Estudiantes · Interfaz y consultas fluidas 32')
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

    var agregar=crmCoincideTarjeta_(tipoFiltro,estadoFinal,gestionado,huboContacto);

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
  var cacheKey='report_stats_catalogo_v31_'+String(filtroResp||'Todos')+'_'+versionCacheLecturas_();
  var cached=cache.get(cacheKey);
  if(cached){try{return JSON.parse(cached);}catch(e){}}

  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var shSeg=hojaCrm_(ss,'SEGUIMIENTOS');
  var dashboard=obtenerDashboardYFiltro('Todos',filtroResp);
  var lista=dashboard.lista || [];
  var stats={
    canales:{whatsapp:0,correo:0,llamada:0,presencial:0,otros:0},
    respuestas:{si:0,no:0,pendiente:0},
    matriculas:{
      matriculados:Number((dashboard.estadisticas||{}).matriculados||0),
      noMatriculados:Number((dashboard.estadisticas||{}).noMatriculados||0),
      generoFactura:Number(dashboard.estadisticas.generoFactura||0),
      noContactar:Number(dashboard.estadisticas.noContactar||0),
      restoNoMatriculados:Math.max(0,Number(dashboard.estadisticas.totales||0)-Number(dashboard.estadisticas.matriculados||0)-Number(dashboard.estadisticas.generoFactura||0)-Number(dashboard.estadisticas.noContactar||0)),
      otros:Math.max(0,Number(dashboard.estadisticas.totales||0)-Number(dashboard.estadisticas.matriculados||0)-Number(dashboard.estadisticas.noMatriculados||0))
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
  var detalle={};['Generó factura','Requiere acompañamiento','Contactado','Pendiente opción de grado','Pendiente de contacto','Terminó su plan de estudios','Tiene algún pendiente','Matriculará en otro periodo','Datos de contacto incorrecto','No va a matricular','Sin respuesta','No contactar','No matriculado'].forEach(function(e){detalle[e]=0;});lista.forEach(function(est){var estado=normalizarResultadoGestion_(est.resultadoActual||'');if(estado!=='Matriculado'){estado=estado||'Pendiente de contacto';detalle[estado]=(detalle[estado]||0)+1;}});
  stats.noMatriculadosDetalle.estados=detalle;
  stats.noMatriculadosDetalle.total=Object.keys(detalle).reduce(function(t,k){return t+Number(detalle[k]||0);},0);

  // Canales y respuestas sí se cuentan por movimientos históricos.
  var dataS=shSeg ? shSeg.getDataRange().getValues() : [];
  var docsPermitidos={};
  lista.forEach(function(est){docsPermitidos[String(est.documento||'').trim()]=true;});
  for(var j=1;j<dataS.length;j++){
    var doc=String(dataS[j][4]||'').trim();
    if(!docsPermitidos[doc]||crmEsEstadoDirecto_(dataS[j])) continue;
    var canal=String(dataS[j][10]||''),resp=String(dataS[j][14]||'');
    if(canal==='WhatsApp') stats.canales.whatsapp++;
    else if(canal==='Correo') stats.canales.correo++;
    else if(canal.indexOf('Llamada')>=0) stats.canales.llamada++;
    else if(crmNombreNormal_(canal)==='presencial')stats.canales.presencial++;
    else stats.canales.otros++;

    var respuestaNormal=crmNombreNormal_(resp);
    if(respuestaNormal==='si') stats.respuestas.si++;
    else if(respuestaNormal==='no'||normalizarResultadoGestion_(dataS[j][15])==='Sin respuesta') stats.respuestas.no++;
    else stats.respuestas.pendiente++;
  }

  stats.noMatriculadosDetalle.noContactados=lista.filter(function(e){return !e.contactoReal&&normalizarResultadoGestion_(e.resultadoActual)!=='Matriculado';}).length;
  stats.contactoEstudiantes=crmCoberturaReporte_(lista,dataS);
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
      ['Presencial',Number(stats.canales.presencial||0)],
      ['Otros medios registrados',Number(stats.canales.otros||0)],
      ['',''],
      ['Respuesta','Gestiones'],
      ['Sí',Number(stats.respuestas.si||0)],
      ['No',Number(stats.respuestas.no||0)],
      ['Sin respuesta registrada',Number(stats.respuestas.pendiente||0)]
    ];

    var posicionDetalle=filasResumen.findIndex(function(r){return r[0]==='NO MATRICULADOS POR RESULTADO';});
    if(posicionDetalle>=0){var totalSinMatricula=stats.noMatriculadosDetalle.total,desglose=[['SIN MATRÍCULA CONFIRMADA POR RESULTADO','Cantidad / % del grupo']].concat(Object.keys(stats.noMatriculadosDetalle.estados).map(function(estado){var n=stats.noMatriculadosDetalle.estados[estado];return [estado,n+' ('+(totalSinMatricula?(100*n/totalSinMatricula).toFixed(1):'0.0')+'%)'];}));filasResumen.splice.apply(filasResumen,[posicionDetalle,2].concat(desglose));}
    var cobertura=stats.contactoEstudiantes;filasResumen=filasResumen.concat([['',''],['COBERTURA DE CONTACTO · ESTUDIANTES','Cantidad'],['Contactados',cobertura.contactados],['No contactados',cobertura.noContactados],['Respondió · último contacto',cobertura.respuestas.si],['No respondió · último contacto',cobertura.respuestas.no],['Sin respuesta registrada · último contacto',cobertura.respuestas.sinRegistro]]);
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
        String(est.resultadoActual||final.resultado||''),String(final.numSeg||''),
        String(est.conclusionActual||final.observaciones||''),est.contactoReal?'Contactado':'Sin contacto registrado'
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
function crmDashboardCompleto_(filtro,responsable){
 var key='crm28:base:'+crmHuella_([versionCacheLecturas_(),responsable||'Todos']),base=crmCacheLeer_(key);
 if(!base){base=obtenerDashboardYFiltro('Todos',responsable||'Todos');crmCacheGuardar_(key,base);}
 if(!filtro||filtro==='Todos')return base;
 return Object.assign({},base,{lista:base.lista.filter(function(e){return crmCoincideTarjeta_(filtro,normalizarResultadoGestion_(e.resultadoActual||''),e.estadoGral!=='Pendiente de contacto',!!e.contactoReal);})});
}
function obtenerPaginaDashboardCRM(filtro,responsable,pagina,tamano,precargar){
 var base=crmDashboardCompleto_('Todos',responsable),revision=crmVersionGlobal_();tamano=Math.max(10,Math.min(100,Number(tamano)||50));
 function paginaFiltro(f,p){var lista=f==='Todos'?base.lista:base.lista.filter(function(e){return crmCoincideTarjeta_(f,normalizarResultadoGestion_(e.resultadoActual||''),e.estadoGral!=='Pendiente de contacto',!!e.contactoReal);});var total=lista.length,pages=Math.max(1,Math.ceil(total/tamano));p=Math.max(0,Math.min(pages-1,Math.floor(Number(p)||0)));return {estadisticas:base.estadisticas,responsables:base.responsables,opcionesResponsables:base.opcionesResponsables,lista:lista.slice(p*tamano,(p+1)*tamano),totalFiltrado:total,pagina:p,totalPaginas:pages,periodo:CRM_PERIODO_||CRM_BASE_,revisionDatos:revision};}
 var res=paginaFiltro(filtro||'Todos',pagina);
 if(precargar===true){res.precargaFiltrosCRM={};['Todos','Contactados','Gestionados','Sin Gestionar','Matriculados','No Matriculados','No contactar','No va a matricular','Sin respuesta','Generó factura','Tiene algún pendiente','Matriculará en otro periodo','Datos de contacto incorrecto','Terminó su plan de estudios','Pendiente opción de grado','Requiere acompañamiento'].forEach(function(f){res.precargaFiltrosCRM[f]=paginaFiltro(f,0);});}
 return res;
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
 var filas=crmFilasConsulta_('SEGUIMIENTOS',doc).filter(function(r){return !r.deleted&&crmDocumento_(r.values[4])===doc;}).map(function(r,i){return {origen:'Matricula',contexto:contextos[String(r.values[0])]||null,versionCrm:crmHuella_(r.values),puedeEliminar:estados[String(r.values[26])]==='Abierto'&&crmFichaPeriodo_()[2]==='Abierto',valores:r.values,orden:marcaTiempoSeguimiento_(r.values,i),evidencias:[]};});
 crmFilasConsulta_('SEGUIMIENTOS_PROCESOS',doc).forEach(function(r){if(r.deleted||crmDocumento_(r.values[1])!==doc)return;var p=r.values,v=Array(27).fill('');v[0]=p[0];v[1]=p[12] instanceof Date?Utilities.formatDate(p[12],Session.getScriptTimeZone(),'dd/MM/yyyy'):String(p[12]||'');v[3]=p[12];v[4]=doc;v[7]=p[9];v[8]='Proceso';v[10]=p[7];v[14]=p[5];v[15]=p[4];v[17]=p[6];v[26]='Anual '+p[2];filas.push({origen:'Proceso',proceso:p[3],anio:p[2],contexto:{rol:p[10],autorId:p[8],autor:p[9],asignado:p[11],responsableProceso:p[17]||'',asistente:p[19]||'',periodoContexto:p[20]||''},versionCrm:crmHuella_(p),puedeEliminar:true,valores:v,orden:p[12] instanceof Date?p[12].getTime():0,evidencias:[]});});
 crmFilasConsulta_('CAMBIOS_ASIGNACION',doc).forEach(function(r){if(r.deleted||crmDocumento_(r.values[1])!==doc)return;var p=r.values,v=Array(27).fill('');v[0]=p[0];v[1]=p[8] instanceof Date?Utilities.formatDate(p[8],Session.getScriptTimeZone(),'dd/MM/yyyy'):String(p[8]||'');v[4]=doc;v[7]=p[6];v[8]='Asignación';v[15]='Cambio de responsable';var anterior=crmResolverAutor_(p[3]),nuevo=crmResolverAutor_(p[4]);v[17]='De '+(anterior?anterior.nombre:(p[3]||'Sin asignar'))+' a '+(nuevo?nuevo.nombre:p[4])+'. Motivo: '+p[7];v[26]=p[2];filas.push({origen:'Asignacion',versionCrm:crmHuella_(p),puedeEliminar:false,valores:v,orden:p[8] instanceof Date?p[8].getTime():0,evidencias:[]});});
 filas.sort(function(a,b){return b.orden-a.orden||String(b.valores[26]).localeCompare(String(a.valores[26]),undefined,{numeric:true});});pagina=Math.max(0,Math.min(Math.floor(Number(pagina)||0),Math.max(0,Math.ceil(filas.length/size)-1)));
 var selected=filas.slice(pagina*size,(pagina+1)*size),ids=Object.create(null);selected.forEach(function(r){ids[String(r.valores[0])]=r;});crmFilasConsulta_('EVIDENCIAS',doc).forEach(function(r){if(!r.deleted&&crmDocumento_(r.values[2])===doc&&ids[String(r.values[1])])ids[String(r.values[1])].evidencias.push(r.values);});var m=crmIndiceMaestro_()[doc];
 return {archivosPendientes:crmPendientesArchivos_(),documento:doc,nombre:m?m.values[1]:doc,total:filas.length,pagina:pagina,totalPaginas:Math.max(1,Math.ceil(filas.length/size)),cabeceras:tabla.headers,cabecerasEvidencias:evi.headers,registros:selected};
}
function obtenerDistribucionAcademicaCRM(responsable){
 var periodo=CRM_PERIODO_||CRM_BASE_,maestro=crmIndiceMaestro_(),indice=crmIndiceAsignacion_(),escuelas=Object.create(null),programas=Object.create(null),total=0,sinConfirmar=0,ultimo=Object.create(null);
 Object.keys(indice).forEach(function(k){var v=indice[k].values,d=crmDocumento_(v[1]),p=String(v[0]);if(!ultimo[d]||p.localeCompare(ultimo[d],undefined,{numeric:true})>0)ultimo[d]=p;});
 Object.keys(indice).forEach(function(k){var v=indice[k].values,doc=crmDocumento_(v[1]);if(String(v[0])!==periodo||!coincideFiltroResponsable_(v[2],responsable||'Todos'))return;
  var m=maestro[doc],f=m?m.values:[],origen=String(v[16]||''),confirmado=!!origen&&!/no confirmado|no confirmada/i.test(origen),actual=!origen&&ultimo[doc]===periodo;
  var esc=confirmado?String(v[14]||''):actual?String(f[4]||''):'',prog=confirmado?String(v[15]||''):actual?String(f[5]||''):'';
  if(!confirmado&&!actual)sinConfirmar++;esc=esc||'Sin escuela confirmada';prog=prog||'Sin programa confirmado';escuelas[esc]=(escuelas[esc]||0)+1;programas[prog]=(programas[prog]||0)+1;total++;
 });
 function agrupar(m){return Object.keys(m).map(function(n){return {nombre:n,total:m[n]};}).sort(function(a,b){return b.total-a.total||a.nombre.localeCompare(b.nombre);});}
 return {total:total,escuelas:agrupar(escuelas),programas:agrupar(programas),periodo:periodo,responsable:responsable||'Todos',sinConfirmar:sinConfirmar};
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
    'generarInformeSeleccionCRM':generarInformeSeleccionCRM,
    'guardarAccionPendiente':guardarAccionPendiente,
    'guardarGestionCompleta':guardarGestionCompleta,
    'guardarNuevaPlantilla':guardarNuevaPlantilla,
    'guardarPlantillaRegistroMasivo':guardarPlantillaRegistroMasivo,
    'listarEvidenciasSeguimiento':listarEvidenciasSeguimiento,
    'listarResponsablesModulo':listarResponsablesModulo,
    'obtenerResponsablesPanelCRM':obtenerResponsablesPanelCRM,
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
    'obtenerFichasReporteCRM':obtenerFichasReporteCRM,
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
    if(['obtenerDashboardYFiltro','obtenerPaginaDashboardCRM'].indexOf(nombre)>=0&&res&&res.lista){res.periodo=CRM_PERIODO_;res.revisionDatos=crmVersionGlobal_();function decorarPagina(p){p.lista.forEach(function(e){e.tipoIngreso=crmTipoIngreso_(e.documento);var c=crmCondicion_(e.documento,CRM_PERIODO_);e.contactoCrm={bloqueado:c.bloqueado,condicion:c.condicion,antecedente:c.antecedente};});}decorarPagina(res);Object.keys(res.precargaFiltrosCRM||{}).forEach(function(f){decorarPagina(res.precargaFiltrosCRM[f]);});}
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
 crmFilasConsulta_('SEGUIMIENTOS_PROCESOS',doc).forEach(function(r,i){
  var v=r.values;if(r.deleted||crmDocumento_(v[1])!==doc)return;
  var tiempo=v[12] instanceof Date?v[12].getTime():new Date(v[12]).getTime();if(!isFinite(tiempo))tiempo=0;
  var item={id:String(v[0]),anio:v[2],proceso:String(v[3]||''),resultado:String(v[4]||''),respondio:String(v[5]||''),observaciones:String(v[6]||''),canal:String(v[7]||''),autor:String(v[9]||''),rol:String(v[10]||'Responsable'),responsableProceso:String(v[17]||''),asistente:String(v[19]||''),periodoContexto:String(v[20]||''),fecha:fecha(v[12]),marca:tiempo,orden:i};
  movimientos.push(item);if(item.rol==='Asistente')asistentes++;
  var key=String(v[2])+'|'+crmNombreNormal_(v[3]);
  if(!actuales[key]||tiempo>=actuales[key].marca)actuales[key]=item;
  if(tiempo>=marca){marca=tiempo;ultimo=item;}
 });
 var periodos=crmFilasConsulta_('ESTUDIANTES_PERIODO',doc).filter(function(r){return !r.deleted&&crmDocumento_(r.values[1])===doc;}).map(function(r){
  var v=r.values,autor=crmResolverAutor_(v[2]);return {periodo:String(v[0]),resultado:String(v[3]||'Pendiente de contacto'),conclusion:String(v[4]||''),responsable:autor?autor.nombre:String(v[2]||'Sin asignar')};
 }).sort(function(a,b){return b.periodo.localeCompare(a.periodo,undefined,{numeric:true});});
 var matricula=0;
 crmFilasConsulta_('SEGUIMIENTOS',doc).forEach(function(r){if(r.deleted||crmDocumento_(r.values[4])!==doc)return;matricula++;var ctx=contextos[String(r.values[0])];if(ctx&&ctx.rol==='Asistente')asistentes++;});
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
function crmReporteGlobalDatos_(filtro,busqueda,pagina,completo){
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
  var ac=crmAcademicoPeriodo_(doc,periodos[0]);return {origenAcademico:ac.origen,responsable:(crmResolverAutor_(a.periodos[periodos[0]].values[2])||{}).nombre||String(a.periodos[periodos[0]].values[2]||'Sin asignar'),tipoIngreso:(crmTiposIngreso_()[periodos[0]+'|'+doc]||{values:[]}).values[2]||'Antiguo',documento:doc,nombre:String(v[1]||'Ficha no disponible'),escuela:ac.escuela||'Sin escuela',programa:ac.programa||'Sin programa',codigo:String(v[17]||''),correo1:String(v[6]||''),correo2:String(v[7]||''),telefonoFijo:String(v[8]||''),telefonoMovil:String(v[9]||''),activo:activo,noContactar:a.noContactar,graduado:graduado,planTerminado:plan,resultado:resultado||'Pendiente de contacto',periodoResultado:origen,ultimoPeriodo:periodos[0],cantidadPeriodos:periodos.length,enPeriodoReciente:enUltimo};
 });
 var contadores=Object.create(null);crmEstadosReporte_().forEach(function(e){contadores[e]=0;});lista.forEach(function(a){contadores[a.resultado]=(contadores[a.resultado]||0)+1;});var estados=Object.keys(contadores).map(function(e){return {estado:e,total:contadores[e]};});
 filtro=String(filtro||'Todos');if(filtro.indexOf('Resultado|')!==0&&['Todos','Activos','No activos','No contactar','Graduados','Terminó su plan de estudios','En último listado','Fuera del último listado'].indexOf(filtro)<0)throw new Error('Filtro global no válido.');var q=crmNombreNormal_(busqueda);if(q.length>150)throw new Error('La búsqueda es demasiado larga.');
 lista=lista.filter(function(a){var coincide=filtro.indexOf('Resultado|')===0?a.resultado===filtro.slice(10):filtro==='Todos'||filtro==='Activos'&&a.activo||filtro==='No activos'&&!a.activo||filtro==='No contactar'&&a.noContactar||filtro==='Graduados'&&a.graduado||filtro==='Terminó su plan de estudios'&&a.planTerminado||filtro==='En último listado'&&a.enPeriodoReciente||filtro==='Fuera del último listado'&&!a.enPeriodoReciente;return coincide&&(!q||crmNombreNormal_(a.nombre+' '+a.documento+' '+a.codigo+' '+a.correo1+' '+a.correo2).indexOf(q)>=0);});
 lista.sort(function(a,b){return a.nombre.localeCompare(b.nombre)||comparar(a.documento,b.documento);});var paginas=Math.max(1,Math.ceil(lista.length/50)),pn=Math.max(0,Math.min(Math.floor(Number(pagina)||0),paginas-1));
 var escuelas=Object.create(null),programas=Object.create(null);lista.forEach(function(a){escuelas[a.escuela]=(escuelas[a.escuela]||0)+1;var k=a.programa+' · '+a.escuela;programas[k]=(programas[k]||0)+1;});function agrupar(m){return Object.keys(m).map(function(n){return {nombre:n,total:m[n]};}).sort(function(a,b){return b.total-a.total||a.nombre.localeCompare(b.nombre);});}return Object.assign(totales,{estados:estados,distribucionEscuelas:agrupar(escuelas),distribucionProgramas:agrupar(programas),periodoReciente:ultimoPeriodo,periodos:ps.length,totalFiltrado:lista.length,pagina:pn,totalPaginas:paginas,lista:completo?lista:lista.slice(pn*50,pn*50+50),revision:crmVersionGlobal_()});
}

var CRM_TIPO_INGRESO_HEADERS_=['periodo','documento','tipo_ingreso','registrado_el','usuario','carga_origen'];
function crmValidarTipoIngreso_(tipo){if(['Nuevo','Antiguo'].indexOf(String(tipo))<0)throw new Error('Selecciona Nuevo o Antiguo para este cargue.');return String(tipo);}
function crmTiposIngreso_(){var s=crmEstado_();if(!s.tiposIngreso){s.tiposIngreso=Object.create(null);crmTablaOpcional_('TIPO_INGRESO_PERIODO',CRM_TIPO_INGRESO_HEADERS_,false).records.forEach(function(r){if(!r.deleted)s.tiposIngreso[String(r.values[0])+'|'+crmDocumento_(r.values[1])]=r;});}return s.tiposIngreso;}
function crmTipoIngreso_(doc){var r=crmTiposIngreso_()[(CRM_PERIODO_||CRM_BASE_)+'|'+crmDocumento_(doc)];return r&&r.values[2]==='Nuevo'?'Nuevo':'Antiguo';}
function crmRegistrarTiposIngreso_(operaciones,s,tipo,actualizar){
 tipo=crmValidarTipoIngreso_(tipo);var tabla=crmTablaOpcional_('TIPO_INGRESO_PERIODO',CRM_TIPO_INGRESO_HEADERS_,true);if(JSON.stringify(tabla.headers.slice(0,6))!==JSON.stringify(CRM_TIPO_INGRESO_HEADERS_))throw new Error('Revisa los encabezados de TIPO_INGRESO_PERIODO.');var mapa=crmTiposIngreso_();
 operaciones.forEach(function(o){var key=s.periodo+'|'+o.documento,r=mapa[key];var determinado=crmTipoDeCarga_(o.documento,s,tipo);if(r&&r.values[2]===determinado)return;var valores=[s.periodo,o.documento,determinado,new Date(),usuarioRegistroSeguro_(),s.origen];if(r){r.values=valores;r.dirty=true;}else mapa[key]=crmRecord_(tabla,valores);});
}
function revisarCargaListadoCRM(tipo,actualizar){var res=revisarCargaListadoBaseCRM();if(tipo!==undefined){res.tipoIngreso=crmValidarTipoIngreso_(tipo);res.actualizarTipo=actualizar===true;res.huella=crmHuellaRevisionTipo_(res.huella,res.tipoIngreso,res.actualizarTipo);var snapshot=crmCargaSnapshot_();res.detalle.forEach(function(o){o.tipoIngreso=crmTipoDeCarga_(o.documento,snapshot,res.tipoIngreso);});}return res;}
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



function crmCoincideTarjeta_(tipoFiltro,estadoFinal,gestionado,huboContacto){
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

 return agregar;
}


function crmEstadosReporte_(){return ['Pendiente de contacto','Contactado','Sin respuesta','Generó factura','Tiene algún pendiente','Matriculado','No matriculado','Matriculará en otro periodo','No va a matricular','No contactar','Datos de contacto incorrecto','Terminó su plan de estudios','Pendiente opción de grado','Requiere acompañamiento','Graduado'];}
function crmFilasConsulta_(nombre,doc){
 var estado=crmEstado_();estado.consultaPorDocumento=estado.consultaPorDocumento||Object.create(null);var indice=estado.consultaPorDocumento[nombre];
 if(!indice){indice=estado.consultaPorDocumento[nombre]=Object.create(null);var tabla=nombre==='SEGUIMIENTOS_PROCESOS'?crmTablaOpcional_(nombre,CRM_PROCESO_HEADERS_,false):nombre==='CAMBIOS_ASIGNACION'?crmTablaOpcional_(nombre,[],false):crmTabla_(nombre),col=nombre==='SEGUIMIENTOS'?4:nombre==='EVIDENCIAS'?2:1;tabla.records.forEach(function(r){if(r.deleted)return;var d=crmDocumento_(r.values[col]);(indice[d]||(indice[d]=[])).push(r);});}
 return indice[doc]||[];
}

function generarInformeSeleccionCRM(tipo,responsable){
 if(tipo==='gestion')return generarReporteDoc(responsable);
 if(['nuevos','nuevos-total','antiguos-total','consolidado'].indexOf(tipo)<0)throw new Error('Selecciona un tipo de informe válido.');
 var revision=crmVersionGlobal_(),periodo=CRM_PERIODO_||CRM_BASE_,lista,titulo,alcance,global; if(tipo==='nuevos-total'||tipo==='antiguos-total')responsable='Todos';var tipoBuscado=tipo==='antiguos-total'?'Antiguo':'Nuevo';
 if(tipo==='consolidado'){
  global=crmReporteGlobalDatos_('Todos','',0,true);lista=global.lista;titulo='Consolidado único de estudiantes';alcance='Todos los responsables y todos los periodos; una fila por documento';
 }else{
  var maestro=crmIndiceMaestro_();lista=crmDashboardCompleto_('Todos',responsable||'Todos').lista.filter(function(e){return crmTipoIngreso_(e.documento)===tipoBuscado;}).map(function(e){var m=maestro[e.documento],v=m?m.values:[],ac=crmAcademicoPeriodo_(e.documento,periodo);return {documento:e.documento,nombre:e.nombre,codigo:e.codigoEstudiante,escuela:ac.escuela,programa:ac.programa,correo1:e.correo1,correo2:e.correo2,telefonoFijo:v[8],telefonoMovil:v[9],resultado:e.resultadoActual||'Pendiente de contacto',periodoResultado:periodo,ultimoPeriodo:periodo,cantidadPeriodos:1,responsable:e.responsable,tipoIngreso:tipoBuscado};});
  titulo=(tipoBuscado==='Nuevo'?'Estudiantes nuevos · ':'Estudiantes antiguos · ')+periodo;var opcion=crmDashboardCompleto_('Todos',responsable||'Todos').opcionesResponsables.find(function(o){return o.valor===responsable;});alcance=!responsable||responsable==='Todos'?'Todos los responsables del periodo':opcion?opcion.texto:responsable;
 }
 if(crmVersionGlobal_()!==revision)throw new Error('Los datos cambiaron mientras se preparaba el informe. Vuelve a generarlo.');
 var creado=SpreadsheetApp.create(titulo+' · '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmm')),resumen=creado.getSheets()[0];resumen.setName('Resumen');
 resumen.getRange(1,1,5,2).setValues([['Informe',titulo],['Alcance',alcance],['Estudiantes sin repetir',lista.length],['Periodo de referencia',tipo==='consolidado'?'Todos':periodo],['Fecha de generación',Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm')]]);resumen.autoResizeColumns(1,2);
 var totales=tipo==='consolidado'?[['Indicador','Estudiantes'],['Total sin repetir',global.total],['Activos',global.activos],['No activos',global.noActivos],['Graduados',global.graduados],['Plan terminado',global.planTerminado]]:[['Tipo de estudiante','Estudiantes'],[tipoBuscado==='Nuevo'?'Nuevos del periodo':'Antiguos del periodo',lista.length]];
 resumen.getRange(7,1,totales.length,2).setValues(totales);resumen.autoResizeColumns(1,2);
 var detalle=creado.insertSheet('Estudiantes'),cabeceras=['Documento','Nombre','Código','Escuela','Programa','Correo 1','Correo 2','Teléfono fijo','Teléfono móvil','Último resultado conocido','Periodo del resultado','Último periodo en listado','Periodos registrados','Responsable del periodo','Tipo de ingreso en periodo'];
 var filas=lista.map(function(e){return [e.documento,e.nombre,e.codigo,e.escuela,e.programa,e.correo1,e.correo2,e.telefonoFijo,e.telefonoMovil,e.resultado,e.periodoResultado,e.ultimoPeriodo,e.cantidadPeriodos,e.responsable||'',e.tipoIngreso||''];}).map(function(r){return r.map(function(v){v=v==null?'':v;return typeof v==='string'&&/^[=+@-]/.test(v)?"'"+v:v;});});
 detalle.getRange(1,1,1,cabeceras.length).setValues([cabeceras]).setFontWeight('bold').setBackground('#17332d').setFontColor('#ffffff');
 if(filas.length){detalle.getRange(2,1,filas.length,cabeceras.length).setNumberFormat('@').setValues(filas);}
 detalle.setFrozenRows(1);detalle.autoResizeColumns(1,cabeceras.length);SpreadsheetApp.flush();
 DriveApp.getFileById(creado.getId()).setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
 return {urlHoja:creado.getUrl(),urlDescarga:'https://docs.google.com/spreadsheets/d/'+encodeURIComponent(creado.getId())+'/export?format=xlsx',nombre:titulo,permiso:'visualizacion',total:lista.length};
}



function crmCoberturaReporte_(lista,registros){
 var docs=Object.create(null),ultimo=Object.create(null),c={contactados:0,noContactados:0,respuestas:{si:0,no:0,sinRegistro:0}};
 lista.forEach(function(e){docs[crmDocumento_(e.documento)]=e;});
 registros.slice(1).forEach(function(v,i){var doc=crmDocumento_(v[4]);if(!docs[doc]||crmEsEstadoDirecto_(v))return;var marca=marcaTiempoSeguimiento_(v,i);if(!ultimo[doc]||marca>=ultimo[doc].marca)ultimo[doc]={fila:v,marca:marca};});
 lista.forEach(function(e){var doc=crmDocumento_(e.documento);if(!e.contactoReal){c.noContactados++;return;}c.contactados++;var v=ultimo[doc]?ultimo[doc].fila:[],respuesta=crmNombreNormal_(v[14]);if(respuesta==='si')c.respuestas.si++;else if(respuesta==='no'||normalizarResultadoGestion_(v[15])==='Sin respuesta')c.respuestas.no++;else c.respuestas.sinRegistro++;});
 return c;
}


function obtenerReporteGlobalCRM(filtro,busqueda,pagina){
 var clave='global32:'+crmHuella_([CRM_PERIODO_,crmVersionGlobal_(),filtro||'Todos',busqueda||'',pagina||0]),r=crmCacheLeer_(clave);if(r)return r;
 r=crmReporteGlobalDatos_(filtro,busqueda,pagina,false);crmCacheGuardar_(clave,r);return r;
}
function obtenerResponsablesPanelCRM(){return listarResponsablesRegistrados_();}
function obtenerFichasReporteCRM(documentos){
 if(!Array.isArray(documentos)||documentos.length>50)throw new Error('Consulta como máximo una página de estudiantes.');
 var revision=crmVersionGlobal_(),docs=Array.from(new Set(documentos.map(crmDocumento_))),clave='fichas32:'+crmHuella_([CRM_PERIODO_,revision,docs]),previo=crmCacheLeer_(clave);if(previo)return previo;
 var fichas={},historiales={},errores={};docs.forEach(function(doc){
  try{fichas[doc]=obtenerConsultaConsolidadaCRM(doc);}catch(e){errores[doc]={ficha:String(e.message||e)};}try{historiales[doc]=obtenerHistorialIntegralCRM(doc,0);}catch(e){(errores[doc]||(errores[doc]={})).historial=String(e.message||e);}
 });var resultado={revision:revision,fichasPreparadas:fichas,historialesPreparados:historiales,errores:errores};if(!Object.keys(errores).length)crmCacheGuardar_(clave,resultado);return resultado;
}

function crmTipoDeCarga_(doc,s,tipo){var automatico=crmTipoAutomaticoIngreso_(doc,s);return tipo==='Antiguo'&&automatico==='Nuevo'&&!crmTiposIngreso_()[s.periodo+'|'+doc]?'Antiguo':automatico;}

// Interfaz y servidor integrados de esta entrega.
var CRM_HTML_ANUAL_GZIP_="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";
function crmHtmlAnualIntegrado_(){return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(CRM_HTML_ANUAL_GZIP_),'application/gzip')).getDataAsString('UTF-8');}
function crmInterfazAnualHtml_(){return HtmlService.createHtmlOutput(crmHtmlAnualIntegrado_());}
