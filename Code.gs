/** Canal Interurbana. Instalar junto a index.html; ver INSTALACION.txt. */
var CASE_SHEET_ = 'Comunicaciones_v2';
var MSG_SHEET_ = 'Mensajes_v2';
var CASE_HEADERS_ = ['Referencia','Hash de acceso','Recibido UTC','Tipo de comunicación','Rol','Tipo acoso','Tipo incidencia','Centro / obra','Fecha hecho','Testigos','Sigue ocurriendo','Afectados','Descripción','Estado público','Respuesta pública','Aviso interno','Hash solicitud'];
var MSG_HEADERS_ = ['Referencia','ID mensaje','Fecha UTC','Autor público','Mensaje público','Aviso interno'];

// Solo estas cuatro funciones de negocio son accesibles desde la página.
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index').setTitle('Canal de Comunicación — Interurbana');
}
function doPost() {
  // El POST antiguo carece de confirmación, secreto de seguimiento e idempotencia.
  return ContentService.createTextOutput(JSON.stringify({result:'error',message:'Formulario anterior. Abre la dirección actual del canal y vuelve a intentarlo.'})).setMimeType(ContentService.MimeType.JSON);
}
function getPublicConfig() {
  var p = PropertiesService.getScriptProperties();
  return {ready:ready_(),privacy:p.getProperty('PRIVACY_TEXT')||'',meeting:p.getProperty('MEETING_TEXT')||'',external:p.getProperty('EXTERNAL_CHANNELS_TEXT')||''};
}
function submitCommunication(request) {
  return protect_(function() {
    var r = request || {};
    var auth = credentials_(r);
    var data = validate_(r.data);
    return locked_(function() {
      var old = findCase_(auth.reference);
      if (old) {
        authorize_(old.row, auth);
        if (old.row[16] !== digest_(JSON.stringify(data))) problem_('CHANGED');
        return receipt_(old.row);
      }
      if (!ready_()) problem_('CLOSED');
      quota_('writes', 60);
      var row = [auth.reference, digest_(auth.reference+':'+auth.secret), new Date().toISOString(),data.tipoComunicacion,data.rol,data.tipoAcoso,data.tipoIncidencia,data.centroTrabajo,data.fechaHecho,data.testigos,data.situacionPersiste,data.datosAfectados,data.descripcion,'Recibida','','pendiente',digest_(JSON.stringify(data))];
      var savedRow=append_(CASE_SHEET_,row);
      // El aviso es auxiliar: su fallo no convierte un registro correcto en fallo.
      notify_(CASE_SHEET_, savedRow, 16);
      return receipt_(row);
    });
  });
}
function getCommunication(request) {
  return protect_(function() {
    var auth=credentials_(request||{});
    return locked_(function() {
      quota_('reads',600);
      var found=findCase_(auth.reference);
      if (!found) problem_('ACCESS');
      authorize_(found.row,auth);
      var r=found.row;
      return {ok:true,reference:r[0],receivedAt:r[2],status:bounded_(r[13]||'Recibida',200),response:bounded_(r[14]||'',10000),messages:rows_(MSG_SHEET_).filter(function(m){return m[0]===auth.reference && (m[3]==='Informante'||m[3]==='Responsable');}).map(function(m){return {at:bounded_(m[2],100),author:m[3],text:bounded_(m[4],10000)};})};
    });
  });
}
function addCommunicationMessage(request) {
  return protect_(function() {
    var r=request||{}, auth=credentials_(r);
    var text=text_(r.text,10000,true);
    if (!/^[a-f0-9]{32}$/.test(r.messageId||'')) problem_('DATA');
    return locked_(function() {
      var found=findCase_(auth.reference);
      if (!found) problem_('ACCESS');
      authorize_(found.row,auth);
      var prior=rows_(MSG_SHEET_).filter(function(m){return m[0]===auth.reference && m[1]===r.messageId;})[0];
      if(prior) {
        if(prior[4]!==text) problem_('CHANGED');
        return {ok:true};
      }
      if(!ready_()) problem_('CLOSED');
      quota_('writes',60);
      var savedRow=append_(MSG_SHEET_,[auth.reference,r.messageId,new Date().toISOString(),'Informante',text,'pendiente']);
      notify_(MSG_SHEET_,savedRow,6);
      return {ok:true};
    });
  });
}

// Funciones privadas: el sufijo _ impide invocarlas con google.script.run.
function initialize_() {
  // Ejecutar una vez desde el editor autenticado, nunca desde la web pública.
  var p=PropertiesService.getScriptProperties();
  // Destinatario indicado por la empresa. No se envían correos al inicializar.
  p.setProperty('ALERT_EMAIL','jhenna@interurbana.com');
  if(!p.getProperty('SPREADSHEET_ID')) {
    var active=SpreadsheetApp.getActiveSpreadsheet();
    if(!active) throw new Error('Configura SPREADSHEET_ID en las propiedades del script.');
    p.setProperty('SPREADSHEET_ID',active.getId());
  }
  locked_(function() {
    var ss=SpreadsheetApp.openById(p.getProperty('SPREADSHEET_ID'));
    [[CASE_SHEET_,CASE_HEADERS_],[MSG_SHEET_,MSG_HEADERS_]].forEach(function(pair){
      var sh=ss.getSheetByName(pair[0])||ss.insertSheet(pair[0]);
      if(sh.getLastRow()===0) {
        Sheets.Spreadsheets.Values.update({values:[pair[1]]},ss.getId(),"'"+pair[0]+"'!A1",{valueInputOption:'RAW'});
        sh.setFrozenRows(1);
      } else {
        var actual=Sheets.Spreadsheets.Values.get(ss.getId(),"'"+pair[0]+"'!A1:Q1").values||[];
        if(JSON.stringify(actual[0])!==JSON.stringify(pair[1])) throw new Error('Cabeceras incompatibles: '+pair[0]);
      }
    });
    p.setProperty('INITIALIZED','true');
  });
}
function installNotificationRetry_() {
  // Activador privado sin destinatarios predefinidos. Ejecutar tras configurar.
  if(!ready_()) throw new Error('Completa la configuración antes de instalar el aviso.');
  ScriptApp.getProjectTriggers().filter(function(t){return t.getHandlerFunction()==='retryNotifications_';}).forEach(function(t){ScriptApp.deleteTrigger(t);});
  ScriptApp.newTrigger('retryNotifications_').timeBased().everyMinutes(5).create();
}
function retryNotifications_() {
  if(!ready_()) return;
  locked_(function() {
    var budget=20;
    [[CASE_SHEET_,16],[MSG_SHEET_,6]].forEach(function(pair){
      rows_(pair[0]).forEach(function(row,i){
        if(row[pair[1]-1]==='pendiente' && budget>0) {notify_(pair[0],i+2,pair[1]);budget--;}
      });
    });
  });
}
function ready_() {
  var p=PropertiesService.getScriptProperties();
  return p.getProperty('INITIALIZED')==='true' && p.getProperty('SERVICE_ENABLED')==='true' && !!p.getProperty('SPREADSHEET_ID') && validEmail_(p.getProperty('ALERT_EMAIL')) && !!(p.getProperty('PRIVACY_TEXT')||'').trim() && !!(p.getProperty('MEETING_TEXT')||'').trim() && !!(p.getProperty('EXTERNAL_CHANNELS_TEXT')||'').trim();
}
function validEmail_(email) {return typeof email==='string' && /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email);}
function receipt_(row) {return {ok:true,reference:row[0],receivedAt:row[2],status:row[13]||'Recibida'};}
function credentials_(r) {
  if(typeof r.reference!=='string'||!/^[a-f0-9]{32}$/.test(r.reference)||typeof r.secret!=='string'||!/^[a-f0-9]{64}$/.test(r.secret)) problem_('ACCESS');
  return {reference:r.reference,secret:r.secret};
}
function authorize_(row,auth) {
  var expected=digest_(auth.reference+':'+auth.secret), actual=String(row[1]||''), diff=expected.length^actual.length;
  for(var i=0;i<expected.length;i++) diff|=expected.charCodeAt(i)^(actual.charCodeAt(i)||0);
  if(diff!==0) problem_('ACCESS');
}
function digest_(text) {return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text,Utilities.Charset.UTF_8).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');}
function text_(value,max,required) {
  if(value===undefined||value===null) value='';
  if(typeof value!=='string'||value.length>max||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value)) problem_('DATA');
  value=value.trim();if(required&&!value) problem_('DATA');return value;
}
function bounded_(value,max) {return String(value||'').slice(0,max);}
function enum_(value,options,required) {var v=text_(value,200,required);if(v && options.indexOf(v)===-1) problem_('DATA');return v;}
function validate_(input) {
  if(!input||typeof input!=='object'||Array.isArray(input)) problem_('DATA');
  var type=enum_(input.tipoComunicacion,['Conflicto/Acoso','Medio Ambiente','Protección de Datos'],true);
  var d={tipoComunicacion:type,rol:'',tipoAcoso:'',tipoIncidencia:'',centroTrabajo:'',fechaHecho:text_(input.fechaHecho,10,false),testigos:'',situacionPersiste:'',datosAfectados:'',descripcion:text_(input.descripcion,10000,true)};
  if(d.fechaHecho && (!/^\d{4}-\d{2}-\d{2}$/.test(d.fechaHecho)||isNaN(Date.parse(d.fechaHecho+'T00:00:00Z'))||new Date(d.fechaHecho+'T00:00:00Z').toISOString().slice(0,10)!==d.fechaHecho)) problem_('DATA');
  if(type==='Conflicto/Acoso') {
    d.rol=enum_(input.rol,['Persona afectada','Testigo','Otros'],false);
    d.tipoAcoso=enum_(input.tipoAcoso,['Laboral','Sexual','Razón de sexo o discriminación LGBTI','Discriminación','Conflicto interpersonal','Otras discriminaciones'],true);
    d.centroTrabajo=text_(input.centroTrabajo,200,false);
    d.testigos=enum_(input.testigos,['Sí','No'],false);
  } else if(type==='Medio Ambiente') {
    d.tipoIncidencia=enum_(input.tipoIncidencia,['Vertido o derrame','Gestión de residuos','Emisiones o polvo','Ruido','Afección al entorno','Otros'],true);
    d.centroTrabajo=text_(input.centroTrabajo,200,false);
    d.situacionPersiste=enum_(input.situacionPersiste,['Sí','No','No lo sé'],false);
  } else {
    d.tipoIncidencia=enum_(input.tipoIncidencia,['Acceso indebido a información','Pérdida o extravío de documentación','Pérdida o robo de dispositivo','Envío de información a destinatario erróneo','Difusión o publicación no autorizada','Otros'],true);
    d.datosAfectados=enum_(input.datosAfectados,['Personal de la empresa','Clientes','Proveedores o subcontratas','Todos','No lo sé'],false);
  }
  return d;
}
function rows_(name) {
  var id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if(!id) problem_('CLOSED');
  return Sheets.Spreadsheets.Values.get(id,"'"+name+"'!A2:Q",{valueRenderOption:'UNFORMATTED_VALUE'}).values||[];
}
function findCase_(reference) {
  var list=rows_(CASE_SHEET_);
  for(var i=0;i<list.length;i++) if(list[i][0]===reference) return {row:list[i],number:i+2};
  return null;
}
function append_(name,row) {
  var id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  // RAW guarda cadenas literalmente: no ejecuta fórmulas ni convierte fechas.
  var result=Sheets.Spreadsheets.Values.append({values:[row]},id,"'"+name+"'!A:Q",{valueInputOption:'RAW',insertDataOption:'INSERT_ROWS'});
  if(!result.updates || result.updates.updatedRows!==1) problem_('SAVE');
  var match=String(result.updates.updatedRange||'').match(/![A-Z]+(\d+)/);
  return match?Number(match[1]):0;
}
function notify_(name,row,column) {
  try {
    if(!row) return;
    var email=PropertiesService.getScriptProperties().getProperty('ALERT_EMAIL');
    if(!validEmail_(email)||MailApp.getRemainingDailyQuota()<1) return;
    MailApp.sendEmail({to:email,subject:'Canal de comunicación: aviso pendiente de revisión',body:'Hay una nueva comunicación o aportación en el canal. Accede a la hoja corporativa restringida para revisarla. Este aviso no incluye contenido, identidad, referencia ni código de acceso.'});
    var letter=column===16?'P':'F';
    Sheets.Spreadsheets.Values.update({values:[['enviado']]},PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'),"'"+name+"'!"+letter+row,{valueInputOption:'RAW'});
  } catch(error) { /* Queda pendiente para el activador; no registrar contenidos. */ }
}
function quota_(key,limit) {
  // Límite global del proyecto; no identifica personas ni registra IP.
  // Un atacante puede agotarlo: valorar CAPTCHA/WAF antes de producción.
  var p=PropertiesService.getScriptProperties(), now=Date.now();
  var raw=p.getProperty('QUOTA_'+key), q=raw?JSON.parse(raw):{start:now,count:0};
  if(now-q.start>=3600000) q={start:now,count:0};
  if(q.count>=limit) problem_('RATE');
  q.count++;p.setProperty('QUOTA_'+key,JSON.stringify(q));
}
function locked_(work) {
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(10000)) problem_('BUSY');
  try{return work();}finally{lock.releaseLock();}
}
function problem_(code) {var e=new Error(code);e.channelCode=code;throw e;}
function protect_(work) {
  try{return work();}catch(e){
    var messages={ACCESS:'La referencia o la clave no son válidas.',DATA:'Revisa los campos: categoría, fecha y longitud de los textos.',CHANGED:'Este intento ya tiene datos asociados. Consulta con su referencia y clave antes de modificarlo.',CLOSED:'El canal no está disponible para nuevos envíos. Utiliza las vías alternativas indicadas por la empresa.',RATE:'Se ha alcanzado el límite temporal del servicio. Inténtalo más tarde o utiliza una vía alternativa.',BUSY:'El servicio está ocupado. Reintenta conservando la misma referencia y clave.',SAVE:'No se ha podido confirmar el registro. Conserva la referencia y clave para comprobarlo.'};
    return {ok:false,code:messages[e.channelCode]?e.channelCode:'SAVE',message:messages[e.channelCode]||messages.SAVE};
  }
}
