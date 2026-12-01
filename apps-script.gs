const SHEET_ID = '1AENjSq4tzsgV1gYV33B5tw_EnWuyvdiVZO81xXNTUDc';
const SITE = 'https://taleika.github.io';
function setup() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  [['Asistencia',['Fecha de envío','Nombre','Apellido','Asistencia','Alimentación','Observaciones','ID de envío']],['Canciones',['Fecha de envío','Canción','Artista','ID de envío']]].forEach(([name,headers])=>{
    const s=ss.getSheetByName(name)||ss.insertSheet(name);
    if(s.getLastRow()===0){s.appendRow(headers);s.setFrozenRows(1);}
    else if(JSON.stringify(s.getRange(1,1,1,headers.length).getValues()[0])!==JSON.stringify(headers)) throw new Error('Revisar encabezados de '+name);
  });
}
function clean(v,max){if(typeof v!=='string')return '';const t=v.trim().slice(0,max);return /^[=+\-@]/.test(t)?"'"+t:t;}
function respond(id,ok,message){
  const data=JSON.stringify({source:'priscila-xv',requestId:id,ok,message}).replace(/</g,'\\u003c');
  return HtmlService.createHtmlOutput('<script>window.top.postMessage('+data+','+JSON.stringify(SITE)+');</script>').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function doPost(e){
  const id=String(e.parameter.requestId||'');
  if(!/^[a-f0-9-]{36}$/i.test(id))return respond('',false,'Solicitud inválida.');
  const lock=LockService.getScriptLock();
  try{
    const p=JSON.parse(e.parameter.payload||'{}');
    let name,rows;
    if(p.tipo==='asistencia'){
      const n=clean(p.nombre,100), a=clean(p.apellido,100);
      if(!n||!a||!['Sí','No'].includes(p.asistencia))throw new Error('Completá los datos requeridos.');
      name='Asistencia';
      rows=[[new Date(),n,a,p.asistencia,p.asistencia==='Sí'?clean(p.alimentacion,100):'',p.asistencia==='Sí'?clean(p.detalle,250):'',id]];
    }else if(p.tipo==='canciones'){
      if(!Array.isArray(p.canciones)||p.canciones.length<1||p.canciones.length>5)throw new Error('Cantidad inválida.');
      name='Canciones';
      rows=p.canciones.map(x=>{const c=clean(x.cancion,150),a=clean(x.artista,150);if(!c||!a)throw new Error('Completá canción y artista.');return [new Date(),c,a,id]});
    }else throw new Error('Solicitud inválida.');
    lock.waitLock(10000);
    const s=SpreadsheetApp.openById(SHEET_ID).getSheetByName(name);
    if(!s)throw new Error('Formulario no configurado.');
    const last=s.getLastRow();
    if(last>1&&s.getRange(2,rows[0].length,last-1,1).createTextFinder(id).matchEntireCell(true).findNext())return respond(id,true,'¡Gracias! Tu respuesta fue registrada.');
    s.getRange(last+1,1,rows.length,rows[0].length).setValues(rows);
    SpreadsheetApp.flush();
    return respond(id,true,p.tipo==='asistencia'?'¡Gracias! Tu respuesta fue registrada.':'¡Gracias por tus sugerencias!');
  }catch(err){return respond(id,false,'No pudimos registrar la respuesta. Revisá los datos o intentá más tarde.');}
  finally{if(lock.hasLock())lock.releaseLock();}
}
