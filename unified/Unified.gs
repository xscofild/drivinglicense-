function normalizeAnswer(type, value) {
  const s=String(value??'').trim().replace(',','.');
  if(type==='choice') return /^[1-7]$/.test(s)?Number(s):null;
  return /^-?\d+(?:\.\d+)?$/.test(s)&&Number.isFinite(Number(s))?Number(s):null;
}
function reviewOutcome(type, answer, key, stage, wrong, date) {
  const a=normalizeAnswer(type,answer), k=normalizeAnswer(type,key);
  if(a===null||k===null) throw Error('Некорректный ответ или ключ');
  const ok=a===k, nextStage=ok?Math.min(Math.max(0,Number(stage)||0)+1,5):0;
  const d=new Date(date+'T12:00:00Z');
  d.setUTCDate(d.getUTCDate()+(ok?[3,4,7,14,30][nextStage-1]:1));
  return {ok,stage:nextStage,due:d.toISOString().slice(0,10),wrong:(Number(wrong)||0)+(ok?0:1)};
}
function orderQuestions(items, date, mode) {
  return items.filter(q=>q.status!=='closed'&&q.ready&&(mode==='all'||(q.due&&q.due<=date))).sort((a,b)=>Number(b.due<=date)-Number(a.due<=date)||b.wrong-a.wrong||b.repeats-a.repeats||b.points-a.points||a.due.localeCompare(b.due)).filter((q,i,arr)=>arr.findIndex(x=>x.code===q.code)===i).slice(0,50);
}

const DT_TZ='Europe/Berlin';
function setupUnified() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss)throw Error('Открой существующую таблицу → Расширения → Apps Script.');
  ['Plan','Mistakes','QuizBank','Reviews','Results'].forEach(n=>{if(!ss.getSheetByName(n))throw Error('Нет листа '+n);});
  PropertiesService.getScriptProperties().setProperty('DT_SPREADSHEET_ID',ss.getId());
}
function db_(){const id=PropertiesService.getScriptProperties().getProperty('DT_SPREADSHEET_ID');if(!id)throw Error('Сначала запусти setupUnified в редакторе.');return SpreadsheetApp.openById(id);}
function today_(){return Utilities.formatDate(new Date(),DT_TZ,'yyyy-MM-dd');}
function iso_(v){return v instanceof Date?Utilities.formatDate(v,DT_TZ,'yyyy-MM-dd'):String(v||'').slice(0,10);}
function rows_(name){return db_().getSheetByName(name).getDataRange().getValues().slice(1);}
function doGet(){return HtmlService.createHtmlOutputFromFile('Unified').setTitle('DriveTheory B').addMetaTag('viewport','width=device-width, initial-scale=1');}
function data_(){
  const bank=new Map(rows_('QuizBank').filter(r=>r[0]).map(r=>[String(r[0]),r]));
  return rows_('Mistakes').filter(r=>r[0]).map(r=>{
    const code=String(r[13]||((String(r[3]).match(/\d\.\d\.\d{2}-\d{3}(?:-M)?/)||[])[0]||'')), b=bank.get(code);
    const type=b?String(b[2]):'', source=b?String(b[11]):'';
    const valid=!!b&&['choice','number'].includes(type)&&!!b[4]&&normalizeAnswer(type,b[8])!==null&&(type==='number'||b.slice(5,8).every(Boolean));
    return {id:String(r[0]),code,topic:String(r[2]),due:iso_(r[8]),status:String(r[9]),wrong:Number(r[11])||0,repeats:Number(r[20])||0,points:b?Number(b[1])||0:Number(r[19])||0,ready:valid&&source!=='video_still',source,note:String(r[3]),bank:b};
  });
}
function dashboard(){
  const d=today_(), qs=data_(), active=qs.filter(x=>x.status!=='closed'), plan=rows_('Plan').find(r=>iso_(r[0])===d);
  const topics={};active.forEach(q=>{const t=topics[q.topic]||(topics[q.topic]={topic:q.topic,count:0,wrong:0});t.count++;t.wrong+=q.wrong;});
  return {date:d,total:active.length,due:active.filter(q=>q.due&&q.due<=d).length,ready:active.filter(q=>q.ready).length,manual:active.filter(q=>!q.ready).length,reviews:rows_('Reviews').filter(r=>r[1]).length,results:rows_('Results').filter(r=>r[0]).length,plan:plan?{phase:String(plan[2]),school:String(plan[3]),special:String(plan[4]),focus:String(plan[5]),schoolDone:plan[6]===true||String(plan[6]).toUpperCase()==='TRUE',specialDone:plan[7]===true||String(plan[7]).toUpperCase()==='TRUE'}:null,topics:Object.values(topics).sort((a,b)=>b.wrong-a.wrong||b.count-a.count)};
}
function startReview(mode){
  if(!['due','all'].includes(mode))throw Error('Неизвестный режим.');
  const items=orderQuestions(data_(),today_(),mode).map(q=>({id:q.id,code:q.code}));
  const sid=Utilities.getUuid();CacheService.getUserCache().put('DT_'+sid,JSON.stringify(items),21600);
  return {sid,items};
}
function sessionItem_(sid,index){const raw=CacheService.getUserCache().get('DT_'+sid);if(!raw)throw Error('Сессия истекла. Начни повторение заново.');const item=JSON.parse(raw)[index];if(!item)throw Error('Вопрос не найден.');return item;}
function getQuestion(sid,index){
  const item=sessionItem_(sid,index),q=data_().find(x=>x.id===item.id&&x.code===item.code);
  if(!q||!q.ready)throw Error('Вопрос больше не доступен.');
  const b=q.bank;let image='',mediaError=false;
  if(b[3]){try{const blob=DriveApp.getFileById(String(b[3])).getBlob();if(!/^image\/(png|jpeg|webp|gif)$/.test(blob.getContentType())||blob.getBytes().length>4000000)throw Error('invalid image');image='data:'+blob.getContentType()+';base64,'+Utilities.base64Encode(blob.getBytes());}catch(e){mediaError=true;}}
  return {code:q.code,type:String(b[2]),question:String(b[4]),options:b.slice(5,8).map(String),points:q.points,source:q.source,image,mediaError};
}
function formatAnswer_(type,key){return type==='number'?String(key):[0,1,2].filter(i=>Number(key)&(1<<i)).map(i=>i+1).join(', ');}
function gradeReview(sid,index,answer){
  const item=sessionItem_(sid,index), key='unified:'+sid+':'+index;
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    const ss=db_(), mistakes=ss.getSheetByName('Mistakes'), reviews=ss.getSheetByName('Reviews');
    const all=mistakes.getDataRange().getValues(), ri=all.findIndex((r,i)=>i>0&&String(r[0])===item.id);
    const q=data_().find(x=>x.id===item.id&&x.code===item.code);
    if(ri<1||!q||!q.ready)throw Error('Вопрос изменился. Обнови тренировку.');
    const b=q.bank,r=all[ri],type=String(b[2]),existing=reviews.getDataRange().getValues().find(row=>String(row[8])===key);
    if(existing)return {ok:existing[3]==='know',correct:String(existing[6]),explanation:String(b[10]),points:q.points,due:iso_(existing[4])};
    const outcome=reviewOutcome(type,answer,b[8],r[7],r[11],today_());
    const correct=formatAnswer_(type,b[8]),selected=formatAnswer_(type,answer);
    // Append first: duplicate attempt IDs are checked on retry. Do not edit unrelated columns.
    reviews.appendRow([new Date(),item.id,q.topic,outcome.ok?'know':'not_known',outcome.due,selected,correct,'unified',key,outcome.stage,outcome.wrong]);
    mistakes.getRange(ri+1,8,1,5).setValues([[outcome.stage,outcome.due,r[9],today_(),outcome.wrong]]);
    SpreadsheetApp.flush();
    return {ok:outcome.ok,correct,explanation:String(b[10]),points:q.points,due:outcome.due};
  }finally{lock.releaseLock();}
}
