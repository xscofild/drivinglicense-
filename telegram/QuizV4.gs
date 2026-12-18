/** DriveTheory B Coach V4. Replace ONLY the existing V3 quiz script file with this entire file. Do not replace Code.gs.
 * Existing Code.gs hooks: return quizStart_(); and if (quizCallback_(cb)) return;
 * Question bank: QuizBank sheet. Existing Mistakes and Reviews are preserved.
 */
function quizState_(){try{return JSON.parse(p_('QUIZ_V4_'+p_('CHAT_ID'))||'null');}catch(e){return null;}}
function quizSave_(s){props_().setProperty('QUIZ_V4_'+p_('CHAT_ID'),JSON.stringify(s));}
function quizDate_(v){return v instanceof Date?Utilities.formatDate(v,CFG.TZ,'yyyy-MM-dd'):String(v||'').slice(0,10);}
function quizBank_(){
  const sh=sheet_('QuizBank');
  return new Map(sh.getDataRange().getValues().slice(1).filter(r=>r[0]).map(r=>[String(r[0]),{
    code:String(r[0]),points:Number(r[1]),type:String(r[2]),img:String(r[3]||''),question:String(r[4]),options:r.slice(5,8).map(String),key:String(r[8]),old:String(r[9]||''),ex:String(r[10]||''),source:String(r[11]||'original')
  }]));
}
function quizRows_(){return sheet_('Mistakes').getDataRange().getValues().slice(1).map((r,i)=>({
  id:String(r[0]),row:i+2,topic:String(r[2]),note:String(r[3]||''),code:String(r[13]||((String(r[3]).match(/\d\.\d\.\d{2}-\d{3}(?:-M)?/)||[])[0]||'')),stage:Number(r[7])||0,due:quizDate_(r[8]),status:String(r[9]),wrong:Number(r[11])||0,repeats:Number(r[20])||0,last:quizDate_(r[10]),url:String(r[6]||'')
})).filter(r=>r.id);}
function quizReviews_(){return sheet_('Reviews').getDataRange().getValues().slice(1);}
function quizLast_(id,rows){return rows.slice().reverse().find(r=>String(r[1])===id);}
function coachAnswerText_(v,type){if(v instanceof Date||v===null||v===undefined)return '';const s=String(v).trim();if(type==='choice')return /^[1-3](?:\s*,\s*[1-3]){0,2}$/.test(s)?s.split(',').map(x=>x.trim()).join(', '):'';return /^-?\d+(?:[.,]\d+)?$/.test(s)?s:'';}
function quizLatestAnswer_(id,rows,fallback,type){const r=rows.slice().reverse().find(r=>String(r[1])===id&&coachAnswerText_(r[5],type));return (r?coachAnswerText_(r[5],type):coachAnswerText_(fallback,type))||'нет данных';}
function coachLimit_(){
  const rows=sheet_('Settings').getDataRange().getValues(),v=rows.find(r=>String(r[0])==='review_target');
  const n=Number(v&&v[1]);return Number.isInteger(n)&&n>=5&&n<=20?n:20;
}
function coachReady_(q){
  return !!q&&q.source!=='video_still'&&!!q.question&&[2,3,4,5].includes(q.points)&&
    (q.type==='choice'?/^[1-7]$/.test(q.key)&&q.options.length===3&&q.options.every(x=>x.trim()):q.type==='number'&&/^-?\d+(?:[.,]\d+)?$/.test(q.key));
}
function quizPick_(rows,bank,reviews){
  const today=today_(),answered=new Set(reviews.filter(r=>quizDate_(r[0])===today&&['know','not_known'].includes(String(r[3]))).map(r=>String(r[1])));
  const due=rows.filter(r=>r.status!=='closed'&&r.due&&r.due<=today&&!answered.has(r.id)&&r.last!==today);
  const ready=due.filter(r=>coachReady_(bank.get(r.code)));
  ready.sort((a,b)=>Number(bank.get(b.code).points===5)-Number(bank.get(a.code).points===5)||b.wrong-a.wrong||b.repeats-a.repeats||bank.get(b.code).points-bank.get(a.code).points||a.due.localeCompare(b.due));
  const seen=new Set(),unique=ready.filter(r=>!seen.has(r.code)&&seen.add(r.code)),limit=coachLimit_();
  return {items:unique.slice(0,limit).map(r=>({id:r.id,code:r.code})),unprepared:due.length-ready.length,left:Math.max(0,unique.length-limit)};
}
function coachMenu_(){
  const p=quizPick_(quizRows_(),quizBank_(),quizReviews_());
  const n=p.items.length,rows=[];
  if(n)rows.push([btn_('▶ Начать · '+n+' вопросов','q3|open|due')]);
  rows.push([btn_('📐 Формулы','q3|coach|formulas'),btn_('⚙️ Техника','q3|coach|tech')],
    [btn_('🚦 Знаки и правила','q3|coach|signs'),btn_('⚠️ Опасности','q3|coach|danger')],
    [btn_('📅 Сегодня','today'),btn_('📊 Прогресс','progress')]);
  send_('<b>🧠 Умная подготовка · V4</b>\n\n'+(n?'К повторению сейчас: <b>'+n+'</b>':'✅ На сегодня нет готовых вопросов.')+
    (p.left?'\nВ очереди после блока: '+p.left:'')+(p.unprepared?'\nВидео или неполные карточки: '+p.unprepared+' — проверяй в оригинале.':'')+
    '\n\nНе повторяем уже отвеченное сегодня. Выбирай формулы и правила по необходимости.',rows);
}
function coachCards_(kind){
  const groups={formulas:['Формулы','Скорость'],tech:['Техника'],signs:['Знаки','Правила'],danger:['Опасности','Метод']};
  const titles={formulas:'📐 Формулы и скорость',tech:'⚙️ Техника',signs:'🚦 Знаки и правила',danger:'⚠️ Опасные ситуации'};
  if(!groups[kind])return coachMenu_();
  const data=sheet_('Coach').getDataRange().getValues().slice(1).filter(r=>groups[kind].includes(String(r[0]))&&r[1]);
  const blocks=data.map(r=>'<b>'+esc_(r[1])+'</b>\n'+esc_(r[2])+'\n👉 '+esc_(r[3]));
  const back=[[btn_('← Умная подготовка','q3|open|menu')]];
  let buf='<b>'+titles[kind]+'</b>\n';
  for(const block of blocks){if(buf.length+block.length>3500){send_(buf,[]);buf='';}buf+='\n\n'+block;}
  send_(buf,back);
}
function coachHint_(code){
  const rows=sheet_('Coach').getDataRange().getValues().slice(1);
  const row=rows.find(r=>String(r[4]||'').split(';').map(x=>x.trim()).includes(code));
  return row?String(row[2]):'';
}
function quizNew_(items,mode,left,unprepared){
  const s={sid:Utilities.getUuid().slice(0,8),mode:mode,items:items,index:0,mask:0,num:'',correct:0,wrong:0,skipped:0,points:0,graded:false,ended:false,mid:null,media:false,wrongItems:[],left:left||0,unprepared:unprepared||0,prev:''};
  quizSave_(s);quizShow_(s);return s;
}
function quizStart_(){
  const old=quizState_();if(old&&!old.ended&&old.index<old.items.length){send_('Продолжить текущий тест?',[[btn_('▶ Продолжить','q3|'+old.sid+'|resume'),btn_('↻ Завершить и в меню','q3|'+old.sid+'|restart')]]);return;}
  coachMenu_();
}
function coachStartDue_(){
  const old=quizState_();if(old&&!old.ended&&old.index<old.items.length)return quizStart_();
  const p=quizPick_(quizRows_(),quizBank_(),quizReviews_());
  if(!p.items.length)return coachMenu_();
  quizNew_(p.items,'normal',p.left,p.unprepared);
}
function quizPrefix_(s){return 'q3|'+s.sid+'|'+s.index+'|';}
function quizButtons_(s,q){
  const p=quizPrefix_(s);let b;
  if(q.type==='number'){
    b=[['1','2','3'],['4','5','6'],['7','8','9'],['0',',','⌫']].map(row=>row.map(x=>btn_(x,p+(x==='⌫'?'back':x===','?'decimal':'digit'+x))));
  }else b=[q.options.map((a,i)=>btn_((s.mask&(1<<i)?'☑️ ':'⬜ ')+(i+1),p+'pick'+i))];
  return b.concat([[btn_('Проверить',p+'check')],[btn_('Пропустить',p+'skip'),btn_('Завершить',p+'end')]]);
}
function quizSource_(q){return q.source==='adapted'?'📝 Восстановлено по журналу; формулировки могут отличаться.':q.source==='video_still'?'🎞 Кадр из старого видео. Вспомни просмотренную ситуацию; видео недоступно.':'';}
function quizCaption_(s,q){
  const extra=quizSource_(q);return '<b>'+(s.mode==='retry'?'🔁 Повтор · ':'')+(s.index+1)+'/'+s.items.length+'</b> · '+q.points+' балл(а)\n\n<b>'+esc_(q.question)+'</b>\n\n'+(q.type==='number'?'Ответ: <b>'+esc_(s.num||'—')+'</b>':q.options.map((a,i)=>(i+1)+'. '+esc_(a)).join('\n\n'))+(extra?'\n\n'+esc_(extra):'');
}
function quizSendPhoto_(fileId,cap,buttons){
  const res=UrlFetchApp.fetch('https://api.telegram.org/bot'+p_('BOT_TOKEN')+'/sendPhoto',{method:'post',payload:{chat_id:p_('CHAT_ID'),photo:DriveApp.getFileById(fileId).getBlob(),caption:cap,parse_mode:'HTML',reply_markup:JSON.stringify({inline_keyboard:buttons})},muteHttpExceptions:true});
  const j=JSON.parse(res.getContentText());if(!j.ok)throw new Error('sendPhoto: '+j.description);return j.result;
}
function quizCurrent_(s){const q=quizBank_().get(s.items[s.index].code);if(!q)throw new Error('Question missing: '+s.items[s.index].code);return q;}
function quizShow_(s){
  const q=quizCurrent_(s),cap=quizCaption_(s,q),buttons=quizButtons_(s,q);let msg;
  s.media=false;s.mediaMissing=false;
  if(q.img){
    try{
      if(cap.length<=900){msg=quizSendPhoto_(q.img,cap,buttons);s.media=true;}
      else {quizSendPhoto_(q.img,'Иллюстрация к вопросу '+esc_(q.code),[]);msg=send_(cap,buttons);}
    }catch(e){s.mediaMissing=true;msg=send_(cap+'\n\n⚠️ Иллюстрация недоступна. Этот вопрос не оценивается.',[[btn_('Пропустить',quizPrefix_(s)+'skip'),btn_('Завершить',quizPrefix_(s)+'end')]]);}
  }else msg=send_(cap,buttons);
  s.mid=msg.message_id;quizSave_(s);
}
function quizNumbers_(mask){return [0,1,2].filter(i=>Number(mask)&(1<<i)).map(i=>i+1).join(', ')||'—';}
function quizSelected_(s,q){return q.type==='number'?s.num:quizNumbers_(s.mask);}
function quizCorrect_(q){return q.type==='number'?q.key:quizNumbers_(q.key);}
function quizIsCorrect_(s,q){return q.type==='number'?s.num!==''&&Number(s.num.replace(',','.'))===Number(q.key.replace(',','.')):s.mask===Number(q.key);}
function quizEdit_(s,text,buttons){const payload={chat_id:p_('CHAT_ID'),message_id:s.mid,parse_mode:'HTML',reply_markup:{inline_keyboard:buttons}};payload[s.media?'caption':'text']=text;api_(s.media?'editMessageCaption':'editMessageText',payload);}
function quizFeedback_(s,q){
  const ok=quizIsCorrect_(s,q),m=quizRows_().find(r=>r.id===s.items[s.index].id),p=quizPrefix_(s),extra=quizSource_(q);
  const options=q.type==='number'?'':q.options.map((a,i)=>{
    const correct=!!(Number(q.key)&(1<<i)),selected=!!(s.mask&(1<<i));
    const mark=correct?(selected?'✅':'🟡 Пропущен:'):(selected?'❌ Лишний:':'▫️');
    return mark+' '+(i+1)+'. '+esc_(a);
  }).join('\n')+'\n\n';
  let text='<b>'+(ok?'✅ Правильно':'❌ Неправильно · '+q.points+' балла')+'</b> · '+(s.index+1)+'/'+s.items.length+'\n\n'+esc_(q.question)+'\n\n'+options+'<b>Твой ответ:</b> '+esc_(quizSelected_(s,q))+'\n<b>Правильно:</b> '+esc_(quizCorrect_(q))+'\n<b>Прошлый ответ:</b> '+esc_(coachAnswerText_(s.prev,q.type)||'нет данных')+'\n\n👉 '+esc_(q.ex)+(extra?'\n'+esc_(extra):'');
  const hint=ok?'':coachHint_(q.code);if(hint&&hint!==q.ex)text+='\n\n💡 '+esc_(hint);
  const buttons=[[btn_('Дальше →',p+'next'),btn_('Завершить',p+'end')]];
  if(m&&m.url)buttons.push([{text:'Исходный скриншот',url:m.url}]);
  if(s.media&&text.length>900){
    const original=s.mid;try{api_('editMessageReplyMarkup',{chat_id:p_('CHAT_ID'),message_id:original,reply_markup:{inline_keyboard:[]}});}catch(e){}
    const msg=send_(text,buttons);s.mid=msg.message_id;s.media=false;quizSave_(s);
  }else quizEdit_(s,text,buttons);
}
function quizGrade_(s){
  const q=quizCurrent_(s),ok=quizIsCorrect_(s,q),m=quizRows_().find(r=>r.id===s.items[s.index].id);
  if(!m)throw new Error('Question missing from Mistakes');
  const reviews=quizReviews_(),key=s.sid+':'+s.index+':'+(s.repeats||0),existing=reviews.find(r=>String(r[8])===key);
  // An immediate successful retry does not cancel next-day spaced repetition.
  let stage=ok?Math.min(m.stage+1,CFG.REVIEW_STEPS.length):0;
  if(s.mode==='retry'||s.repeats||m.last===today_())stage=ok?m.stage:0;
  const gaps=[3,7,14,30,60];
  let due=ok&&m.last===today_()&&m.due>today_()?m.due:datePlus_(today_(),ok&&stage>0?gaps[Math.min(stage-1,gaps.length-1)]:1);
  let wrong=m.wrong+(ok?0:1);
  if(existing){stage=Number(existing[9])||0;due=quizDate_(existing[4]);wrong=Number(existing[10])||0;}
  else {
    const sh=sheet_('Reviews');
    if(!sh.getRange(1,6).getValue())sh.getRange(1,6,1,6).setValues([['Selected answer','Correct answer','Mode','Attempt ID','Stage after','Wrong count after']]);
    s.prev=quizLatestAnswer_(m.id,reviews,q.old,q.type);quizSave_(s);
    sh.appendRow([new Date(),m.id,CFG.TOPICS[m.topic]||m.topic,ok?'know':'not_known',due,quizSelected_(s,q),quizCorrect_(q),s.repeats?'immediate_retry':s.mode,key,stage,wrong]);
  }
  const sh=sheet_('Mistakes');sh.getRange(m.row,8,1,5).setValues([[stage,due,m.status,today_(),wrong]]);
  // Keep first-pass result unchanged when a user reattempts the same card.
  if(!s.repeats){if(ok)s.correct++;else{s.wrong++;s.points+=q.points;s.wrongItems.push({id:m.id,code:m.code});}}
  else if(ok){s.wrongItems=s.wrongItems.filter(x=>x.id!==m.id);s.fixed=(s.fixed||0)+1;}
  else if(!s.wrongItems.some(x=>x.id===m.id))s.wrongItems.push({id:m.id,code:m.code});
  s.graded=true;quizSave_(s);quizFeedback_(s,q);
}
function quizFinish_(s){
  s.ended=true;quizSave_(s);
  const unresolved=s.wrongItems||[],answered=s.correct+s.wrong+s.skipped;
  const txt='<b>Итог тренировки</b>\n\n✅ '+s.correct+' правильно\n❌ '+s.wrong+' неправильно\n⏭ '+s.skipped+' пропущено\nШтрафные баллы: '+s.points+
    (s.items.length>answered?'\nНе отвечено: '+(s.items.length-answered):'')+
    (s.left?'\nОсталось в очереди: '+s.left:'')+
    (s.unprepared?'\nТребуют оригинала: '+s.unprepared:'')+
    (unresolved.length?'\n\nОшибки вернутся не раньше следующего дня. Не нужно заучивать сразу.':'\n\nБлок закончен.');
  send_(txt,[[btn_('📐 Формулы','q3|coach|formulas'),btn_('🚦 Знаки','q3|coach|signs')],[btn_('⚙️ Техника','q3|coach|tech'),btn_('⚠️ Опасности','q3|coach|danger')],[btn_('← Меню','q3|open|menu'),btn_('📊 Прогресс','progress')]]);
}
function quizNext_(s){s.index++;s.mask=0;s.num='';s.graded=false;s.mid=null;s.prev='';s.repeats=0;quizSave_(s);if(s.index>=s.items.length)quizFinish_(s);else quizShow_(s);}
function quizCallback_(cb){
  const x=String(cb.data||'').split('|');if(x[0]!=='q3'&&x[0]!=='q2')return false;
  const s=quizState_(),ack=t=>api_('answerCallbackQuery',{callback_query_id:cb.id,...(t?{text:t}:{})});
  if(x[0]==='q3'&&x[1]==='coach'){ack();coachCards_(x[2]);return true;}
  if(x[0]==='q3'&&x[1]==='open'){ack();if(x[2]==='due')coachStartDue_();else quizStart_();return true;}
  if(x[0]==='q2'||!s||s.sid!==x[1]){ack('Открой новое повторение через меню.');return true;}
  if(x[2]==='retry'&&s.ended){ack('Повторим позже, когда наступит срок.');return true;}
  if(s.ended){ack('Этот тест завершён.');return true;}
  if(x[2]==='restart'){ack();s.ended=true;quizSave_(s);quizStart_();return true;}
  if(x[2]==='resume'){ack();if(s.graded&&s.mid){try{quizFeedback_(s,quizCurrent_(s));}catch(e){send_('Ответ уже проверен.',[[btn_('Дальше',quizPrefix_(s)+'next')]]);}}else quizShow_(s);return true;}
  if(Number(x[2])!==s.index){ack('Это предыдущий вопрос.');return true;}
  if(cb.message&&s.mid&&Number(cb.message.message_id)!==Number(s.mid)&&x[3]!=='next'){ack('Используй последнее сообщение теста.');return true;}
  const a=x[3],q=quizCurrent_(s);
  if(a==='check'&&(s.mediaMissing||!coachReady_(q))){ack('Вопрос требует оригинала. Пропусти.');return true;}
  if(a==='check'&&((q.type==='number'&&(!s.num||s.num.endsWith(',')))||(q.type!=='number'&&!s.mask))){ack('Введи ответ.');return true;}
  ack();
  if(a==='end'){quizFinish_(s);return true;}
  if(a==='next'&&s.graded){quizNext_(s);return true;}
  if(a==='again'){return true;}
  if(s.graded)return true;
  if(/^pick[0-2]$/.test(a)&&q.type!=='number'){s.mask^=1<<Number(a.slice(-1));quizSave_(s);api_('editMessageReplyMarkup',{chat_id:p_('CHAT_ID'),message_id:s.mid,reply_markup:{inline_keyboard:quizButtons_(s,q)}});}
  else if(q.type==='number'&&(/^digit[0-9]$/.test(a)||a==='decimal'||a==='back')){
    const before=s.num;if(a==='back')s.num=s.num.slice(0,-1);else if(a==='decimal'){if(s.num&&!s.num.includes(','))s.num+=',';}else if(s.num.length<7)s.num+=a.slice(-1);
    if(before!==s.num){quizSave_(s);quizEdit_(s,quizCaption_(s,q),quizButtons_(s,q));}
  }else if(a==='check')quizGrade_(s);
  else if(a==='skip'){if(!s.repeats)s.skipped++;quizNext_(s);}
  return true;
}
