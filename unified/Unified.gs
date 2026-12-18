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
    return {id:String(r[0]),code,topic:String(r[2]),due:iso_(r[8]),status:String(r[9]),wrong:Number(r[11])||0,repeats:Number(r[20])||0,points:b?Number(b[1])||0:Number(r[19])||0,ready:valid&&source!=='video_still',source,note:String(r[3]),photoUrl:String(r[6]||''),bank:b};
  });
}
function dashboard(){
  const d=today_(), qs=data_(), active=qs.filter(x=>x.status!=='closed'), plan=rows_('Plan').find(r=>iso_(r[0])===d);
  const topics={};active.forEach(q=>{const t=topics[q.topic]||(topics[q.topic]={topic:q.topic,count:0,wrong:0});t.count++;t.wrong+=q.wrong;});
  return {date:d,total:active.length,due:active.filter(q=>q.due&&q.due<=d).length,ready:active.filter(q=>q.ready).length,manual:active.filter(q=>!q.ready).length,reviews:rows_('Reviews').filter(r=>r[1]).length,results:rows_('Results').filter(r=>r[0]).length,plan:plan?{phase:String(plan[2]),school:String(plan[3]),special:String(plan[4]),focus:String(plan[5]),schoolDone:plan[6]===true||String(plan[6]).toUpperCase()==='TRUE',specialDone:plan[7]===true||String(plan[7]).toUpperCase()==='TRUE'}:null,topics:Object.values(topics).sort((a,b)=>b.wrong-a.wrong||b.count-a.count)};
}
function startReview(mode){
  if(!['due','all','mock'].includes(mode))throw Error('Неизвестный режим.');
  const selected=mode==='mock'?mockSelection_(data_()):orderQuestions(data_(),today_(),mode);
  const items=selected.map(q=>({id:q.id,code:q.code}));
  const sid=Utilities.getUuid();CacheService.getUserCache().put('DT_'+sid,JSON.stringify(items),21600);
  CacheService.getUserCache().put('DT_MODE_'+sid,mode,21600);
  return {sid,items,maxPoints:selected.reduce((sum,q)=>sum+q.points,0)};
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
  if(CacheService.getUserCache().get('DT_MODE_'+sid)==='mock')throw Error('Сначала завершите тренировочный экзамен.');
  return gradeReviewInternal_(sid,index,answer);
}
function gradeReviewInternal_(sid,index,answer){
  const item=sessionItem_(sid,index), key='unified:'+sid+':'+index;
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    const ss=db_(), mistakes=ss.getSheetByName('Mistakes'), reviews=ss.getSheetByName('Reviews');
    const all=mistakes.getDataRange().getValues(), ri=all.findIndex((r,i)=>i>0&&String(r[0])===item.id);
    const q=data_().find(x=>x.id===item.id&&x.code===item.code);
    if(ri<1||!q||!q.ready)throw Error('Вопрос изменился. Обнови тренировку.');
    const b=q.bank,r=all[ri],type=String(b[2]),existing=reviews.getDataRange().getValues().find(row=>String(row[8])===key);
    if(existing){
      const last=reviews.getDataRange().getValues().filter(row=>String(row[1])===item.id).pop();
      if(last&&String(last[8])===key&&iso_(r[10])<=iso_(existing[0])){
        mistakes.getRange(ri+1,8,1,5).setValues([[Number(existing[9]),iso_(existing[4]),r[9],iso_(existing[0]),Number(existing[10])]]);
        SpreadsheetApp.flush();
      }
      return {ok:existing[3]==='know',correct:String(existing[6]),explanation:String(b[10]),points:q.points,due:iso_(existing[4])};
    }
    const outcome=reviewOutcome(type,answer,b[8],r[7],r[11],today_());
    const correct=formatAnswer_(type,b[8]),selected=formatAnswer_(type,answer);
    // Append first: duplicate attempt IDs are checked on retry. Do not edit unrelated columns.
    reviews.appendRow([new Date(),item.id,q.topic,outcome.ok?'know':'not_known',outcome.due,selected,correct,'unified',key,outcome.stage,outcome.wrong]);
    mistakes.getRange(ri+1,8,1,5).setValues([[outcome.stage,outcome.due,r[9],today_(),outcome.wrong]]);
    SpreadsheetApp.flush();
    return {ok:outcome.ok,correct,explanation:String(b[10]),points:q.points,due:outcome.due};
  }finally{lock.releaseLock();}
}

function safeText_(value){const s=String(value||'').trim().slice(0,2000);return /^[=+\-@]/.test(s)?"'"+s:s;}
function manualQueue(){
  return data_().filter(q=>!q.ready&&q.status!=='closed').map(q=>({code:q.code,note:q.note,source:q.source,canVerify:!q.bank,photoUrl:/^https:\/\/(drive|docs)\.google\.com\//.test(q.photoUrl)?q.photoUrl:''}));
}
function savePractice(program,correct,points,requestId){
  if(!['school','special'].includes(program)||!/^[a-z0-9-]{12,80}$/.test(String(requestId)))throw Error('Некорректная запись.');
  if(!/^\d+$/.test(String(correct))||!/^\d+$/.test(String(points)))throw Error('Введи целые числа.');
  correct=Number(correct);points=Number(points);
  if(correct<0||correct>30||points<2*(30-correct)||points>5*(30-correct))throw Error('Баллы не соответствуют числу ошибок из 30 вопросов.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const ss=db_(),rs=ss.getSheetByName('Results'),pl=ss.getSheetByName('Plan'),d=today_(),id='unified:'+requestId;
    if(rs.getDataRange().getValues().some(r=>String(r[8])===id))return {ok:true};
    const all=pl.getDataRange().getValues(),i=all.findIndex((r,i)=>i>0&&iso_(r[0])===d),p=all[i];
    rs.appendRow([new Date(),d,p?p[1]:'',program,correct,points,'','Тематическая тренировка; не официальный экзамен.',id]);
    if(p&&!/только ошибки/i.test(String(p[2]))){
      const offset=program==='school'?0:1,done=p[6+offset];
      if(!(done===true||String(done).toUpperCase()==='TRUE')){
        pl.getRange(i+1,7+offset).setValue(true);
        pl.getRange(i+1,9+offset).setValue(correct);
        pl.getRange(i+1,11+offset).setValue(points);
      }
    }
    SpreadsheetApp.flush();return {ok:true};
  }finally{lock.releaseLock();}
}
function registerScreenshot(code,note,dataUrl,requestId){
  code=String(code||'').trim().toUpperCase();
  if(!/^\d\.\d\.\d{2}-\d{3}(?:-[A-Z0-9]+)?$/.test(code))throw Error('Укажи номер вопроса, например 1.4.40-012.');
  if(!/^[a-z0-9-]{12,80}$/.test(String(requestId)))throw Error('Некорректный идентификатор.');
  const m=String(dataUrl||'').match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+/=]+)$/);
  if(!m||m[2].length>5600000)throw Error('Допустимы PNG, JPEG, WEBP до 4 МБ.');
  const folderId=PropertiesService.getScriptProperties().getProperty('DT_SCREENSHOTS_FOLDER_ID');
  if(!folderId)throw Error('В свойствах Apps Script нужно указать существующую приватную папку DT_SCREENSHOTS_FOLDER_ID.');
  const folder=DriveApp.getFolderById(folderId);
  if(folder.getSharingAccess()!==DriveApp.Access.PRIVATE)throw Error('Папка не приватная.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const sh=db_().getSheetByName('Mistakes'),all=sh.getDataRange().getValues(),id='unified:'+requestId;
    if(all.some(r=>String(r[0])===id||String(r[22]||'').includes(id+' ')))return {ok:true};
    const q=all.findIndex((r,i)=>i>0&&String(r[13]).toUpperCase()===code);
    const bytes=Utilities.base64Decode(m[2]);if(bytes.length>4000000)throw Error('Снимок слишком большой.');
    const f=folder.createFile(Utilities.newBlob(bytes,'image/'+m[1],code+'_'+requestId+'.'+(m[1]==='jpeg'?'jpg':m[1])));
    const url=f.getUrl(),stamp=id+' '+url;
    if(q>0){
      const r=all[q],old=String(r[22]||'');
      sh.getRange(q+1,23).setValue(old?old+'\n'+stamp:stamp);
      sh.getRange(q+1,21).setValue((Number(r[20])||1)+1);
      sh.getRange(q+1,8,1,3).setValues([[0,today_(),'active']]);
    }else{
      const row=Array(23).fill('');row[0]=id;row[1]=today_();row[2]='unclassified';row[3]=safeText_(note)||'Скриншот: требуется проверка вопроса и ответов';row[6]=url;row[7]=0;row[8]=today_();row[9]='active';row[11]=0;row[12]='pending_manual';row[13]=code;row[16]=f.getId();row[20]=1;row[22]=stamp;sh.appendRow(row);
    }
    SpreadsheetApp.flush();return {ok:true};
  }finally{lock.releaseLock();}
}

function mockSelection_(data){
  const pool=data.filter(q=>q.ready&&q.source==='original'&&q.status!=='closed'&&[2,3,4,5].includes(q.points));
  const unique=Array.from(new Map(pool.map(q=>[q.code,q])).values());
  const shuffle=a=>{a=a.slice();for(let i=a.length-1;i>0;i--){const j=Math.floor(Math.random()*(i+1));[a[i],a[j]]=[a[j],a[i]];}return a;};
  function combinations(a,count){
    const dp=Array.from({length:count+1},()=>new Map());dp[0].set(0,[]);
    for(const q of shuffle(a))for(let n=count;n>0;n--)for(const [sum,prev] of dp[n-1])if(!dp[n].has(sum+q.points))dp[n].set(sum+q.points,prev.concat(q));
    return dp[count];
  }
  const base=combinations(unique.filter(q=>q.code.startsWith('1.')),20),extra=combinations(unique.filter(q=>q.code.startsWith('2.')),10);
  const pairs=[...base.keys()].flatMap(x=>[...extra.keys()].map(y=>({x,y,diff:Math.abs(x+y-110)}))).sort((a,b)=>a.diff-b.diff);
  if(!pairs.length)throw Error('Недостаточно проверенных вопросов для набора 20 базовых + 10 категории B.');
  const best=pairs.filter(p=>p.diff===pairs[0].diff),p=best[Math.floor(Math.random()*best.length)];
  return shuffle(base.get(p.x)).concat(shuffle(extra.get(p.y)));
}
function mockPassed_(points,fives){return points<=10&&fives<2;}
function finishMock(sid,answers){
  if(CacheService.getUserCache().get('DT_MODE_'+sid)!=='mock')throw Error('Сессия истекла.');
  const raw=CacheService.getUserCache().get('DT_'+sid),items=raw?JSON.parse(raw):[];
  if(items.length!==30||!Array.isArray(answers)||answers.length!==30)throw Error('Нужно ответить на все 30 вопросов.');
  const qs=data_(), prepared=items.map((item,k)=>{
    const q=qs.find(x=>x.id===item.id&&x.code===item.code);
    if(!q||!q.ready||normalizeAnswer(String(q.bank[2]),answers[k])===null)throw Error('Проверь ответ '+(k+1));
    return q;
  });
  const result={correct:0,points:0,fives:0,details:[],maxPoints:prepared.reduce((sum,q)=>sum+q.points,0)};
  for(let k=0;k<30;k++){
    const q=prepared[k],out=gradeReviewInternal_(sid,k,answers[k]);
    if(out.ok)result.correct++;else{result.points+=out.points;if(out.points===5)result.fives++;result.details.push({code:q.code,question:String(q.bank[4]),correct:out.correct,explanation:out.explanation,points:out.points});}
  }
  result.passed=mockPassed_(result.points,result.fives);
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const sh=db_().getSheetByName('Results'),id='unified-mock:'+sid;
    if(!sh.getDataRange().getValues().some(r=>String(r[8])===id))sh.appendRow([new Date(),today_(),'','unified_mock',result.correct,result.points,result.passed?'Да':'Нет','Тренировочный экзамен из личной базы, НЕ официальный; максимум '+result.maxPoints+'; 5-балльных ошибок: '+result.fives,id]);
  }finally{lock.releaseLock();}
  return result;
}
function extractCode_(text){
  const codes=String(text||'').replace(/[–—−]/g,'-').match(/\b[12]\s*\.\s*\d\s*\.\s*\d{2}\s*-\s*\d{3}(?:\s*-\s*[A-Z])?\b/gi)||[];
  return [...new Set(codes.map(c=>c.replace(/\s/g,'').toUpperCase()))];
}
function readScreenshot(dataUrl){
  const m=String(dataUrl||'').match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+/=]+)$/);
  if(!m||m[2].length>5600000)throw Error('Изображение до 4 МБ.');
  const bytes=Utilities.base64Decode(m[2]);if(bytes.length>4000000)throw Error('Изображение слишком большое.');
  const folderId=PropertiesService.getScriptProperties().getProperty('DT_SCREENSHOTS_FOLDER_ID');
  if(!folderId||DriveApp.getFolderById(folderId).getSharingAccess()!==DriveApp.Access.PRIVATE)throw Error('Нужна приватная папка.');
  const boundary='dt_'+Utilities.getUuid(),mime='image/'+m[1],headers={Authorization:'Bearer '+ScriptApp.getOAuthToken()};
  const prefix='--'+boundary+'\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n'+JSON.stringify({name:'DriveTheory OCR temp',mimeType:'application/vnd.google-apps.document',parents:[folderId]})+'\r\n--'+boundary+'\r\nContent-Type: '+mime+'\r\n\r\n';
  const suffix='\r\n--'+boundary+'--\r\n';let fileId='';
  try{
    const res=UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=ru&fields=id',{method:'post',contentType:'multipart/related; boundary='+boundary,payload:Utilities.newBlob(prefix).getBytes().concat(bytes,Utilities.newBlob(suffix).getBytes()),headers,muteHttpExceptions:true});
    if(res.getResponseCode()>=300)throw Error('OCR Google недоступен ('+res.getResponseCode()+'). Введи номер вручную.');
    fileId=JSON.parse(res.getContentText()).id;
    const out=UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/'+encodeURIComponent(fileId)+'/export?mimeType=text%2Fplain',{headers,muteHttpExceptions:true});
    if(out.getResponseCode()>=300)throw Error('Текст не распознан. Введи номер вручную.');
    const text=out.getContentText().trim().slice(0,6000);return {text,codes:extractCode_(text)};
  }finally{if(fileId){try{DriveApp.getFileById(fileId).setTrashed(true);}catch(e){console.warn('OCR temp cleanup failed');}}}
}

function validateVerified_(input){
  const q=input||{},code=String(q.code||'').trim().toUpperCase(),type=String(q.type||''),points=Number(q.points),key=normalizeAnswer(type,q.key);
  if(!/^[12]\.\d\.\d{2}-\d{3}(?:-[A-Z0-9]+)?$/.test(code)||!['choice','number'].includes(type)||![2,3,4,5].includes(points)||key===null||q.confirm!==true)throw Error('Проверь номер, баллы, тип, ответ и подтверждение.');
  const question=String(q.question||'').trim(),explanation=String(q.explanation||'').trim(),options=Array.isArray(q.options)?q.options.map(x=>String(x||'').trim()):[];
  if(!question||!explanation||question.length>2000||explanation.length>2000||(type==='choice'&&(options.length!==3||options.some(x=>!x||x.length>1000))))throw Error('Заполни вопрос, варианты и объяснение.');
  if(!['behavior','technology','signs','danger','environment'].includes(q.topic))throw Error('Выбери тему.');
  return {code,type,points,key,question,explanation,options:type==='choice'?options:['','',''],topic:q.topic};
}
function saveVerifiedQuestion(input){
  const q=validateVerified_(input),lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const ss=db_(),bank=ss.getSheetByName('QuizBank'),mistakes=ss.getSheetByName('Mistakes'),rows=mistakes.getDataRange().getValues(),idx=rows.findIndex((r,i)=>i>0&&String(r[13]).toUpperCase()===q.code);
    if(idx<1)throw Error('Сначала сохрани скриншот ошибки.');
    const existing=bank.getDataRange().getValues().find((r,i)=>i>0&&String(r[0]).toUpperCase()===q.code);
    if(existing)throw Error('Этот вопрос уже есть в базе; существующий ключ не перезаписывается.');
    bank.appendRow([q.code,q.points,q.type,'',safeText_(q.question),...q.options.map(safeText_),q.key,'',safeText_(q.explanation),'adapted']);
    mistakes.getRange(idx+1,3).setValue(q.topic);mistakes.getRange(idx+1,5).setValue(safeText_(q.explanation));mistakes.getRange(idx+1,13).setValue('manual_verified');mistakes.getRange(idx+1,20).setValue(q.points);SpreadsheetApp.flush();
    return {ok:true};
  }finally{lock.releaseLock();}
}
