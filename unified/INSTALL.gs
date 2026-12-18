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
function doGet(){return HtmlService.createHtmlOutput("<!DOCTYPE html><html lang=\"ru\"><head><base target=\"_top\"><meta charset=\"utf-8\"><style>\n:root{color-scheme:dark;--bg:#0d1420;--card:#172231;--line:#28384b;--muted:#a1b3c8;--accent:#70e1ba;--text:#eef5fc}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--text);font:16px/1.5 system-ui,-apple-system,sans-serif}main{max-width:760px;margin:auto;padding:24px 18px 90px}header{display:flex;align-items:center;justify-content:space-between;margin-bottom:22px}.brand{font-weight:850;font-size:23px;letter-spacing:-.7px}.sub{color:var(--muted);font-size:12px;letter-spacing:1px;text-transform:uppercase}.live{font-size:12px;color:var(--accent)}h1{font-size:28px;line-height:1.15;letter-spacing:-.7px;margin:12px 0}h2{font-size:18px;margin:0 0 12px}p{margin:8px 0;color:var(--muted)}.card{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:18px;margin:14px 0}.stats{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}.stat{background:var(--card);border:1px solid var(--line);border-radius:15px;padding:15px}.stat b{font-size:32px;display:block;font-variant-numeric:tabular-nums;line-height:1.2}.stat span{font-size:13px;color:var(--muted)}button{font:inherit;font-weight:650;cursor:pointer;border:1px solid var(--line);border-radius:12px;background:#223247;color:var(--text);padding:13px 15px;min-height:46px}button.primary{background:var(--accent);color:#08241c;border-color:transparent}button:disabled{opacity:.5;cursor:default}button.wide{width:100%;margin:7px 0}.row{display:flex;gap:8px;align-items:center;justify-content:space-between;flex-wrap:wrap}.item{padding:10px 0;border-bottom:1px solid var(--line)}.item:last-child{border:0}.tag{display:inline-block;font-size:12px;color:var(--muted);border:1px solid var(--line);border-radius:99px;padding:4px 9px}.opt{width:100%;text-align:left;margin:6px 0;font-weight:500;display:flex;gap:10px;align-items:flex-start}.opt.selected{border-color:var(--accent);background:#183c35}.opt .square{flex:none;width:20px;height:20px;border:1px solid #91a4b8;border-radius:5px;text-align:center;line-height:18px}.opt.selected .square{background:var(--accent);color:#08241c;border-color:var(--accent)}.bar{background:#29394a;border-radius:10px;height:6px;overflow:hidden}.bar i{display:block;background:var(--accent);height:100%}input{width:100%;font:inherit;color:var(--text);background:#101a28;padding:14px;border:1px solid var(--line);border-radius:12px}img{display:block;max-width:100%;max-height:420px;object-fit:contain;margin:12px auto;border-radius:12px}.good{color:var(--accent)}.bad{color:#ffac9f}.error{border-color:#91584f}.hidden{display:none!important}.small{font-size:13px}.sp{height:10px}button:focus-visible,input:focus-visible{outline:2px solid var(--accent);outline-offset:3px}\n.visual{padding:14px;margin:12px 0;border:1px solid #38576b;border-radius:12px;background:#102231}.diagram{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin:10px 0}.diagram-cell{flex:1;min-width:80px;text-align:center;padding:12px 6px;border-radius:8px;background:#24374a;color:#c5f8e6;font-size:13px}.opt:disabled{opacity:.9}</style></head><body><main><header><div><div class=\"sub\">ПОДГОТОВКА · КАТЕГОРИЯ B</div><div class=\"brand\">DriveTheory<span class=\"good\"> B</span></div></div><div class=\"live\" id=\"live\">Подключение…</div></header><div id=\"view\" aria-live=\"polite\"></div></main><script>\nconst $=id=>document.getElementById(id),root=$('view');\nconst rpc=(name,...args)=>new Promise((resolve,reject)=>google.script.run.withSuccessHandler(resolve).withFailureHandler(reject)[name](...args));\nlet modeNow='due',examAnswers=[],session=null,index=0,current=null,mask=0,busy=false,graded=false,totals={ok:0,wrong:0,skip:0,points:0};\nfunction el(tag,txt,cls){const x=document.createElement(tag);if(txt!==undefined)x.textContent=txt;if(cls)x.className=cls;return x;}\nfunction add(parent,tag,txt,cls){const x=el(tag,txt,cls);parent.append(x);return x;}\nfunction button(parent,label,fn,cls){const b=add(parent,'button',label,cls);b.onclick=fn;return b;}\nfunction card(){return add(root,'section',undefined,'card');}\nfunction clear(){root.replaceChildren();}\nfunction err(e){const c=card();c.classList.add('error');add(c,'h2','Не удалось выполнить действие');add(c,'p',e&&e.message?e.message:String(e));button(c,'На главную',home);}\nfunction loading(){clear();add(root,'p','Загрузка…');}\nconst topics={behavior:'Дорожное движение',signs:'Дорожные знаки',technology:'Техника',hazards:'Опасности',danger:'Опасные ситуации',unclassified:'Без категории',environment:'Экология',priority:'Приоритет'};\nasync function home(){loading();try{const d=await rpc('dashboard');clear();$('live').textContent='● Единая база';add(root,'div',d.date,'sub');add(root,'h1','Сегодня');const st=add(root,'div',undefined,'stats');[[d.total,'Активные ошибки'],[d.due,'Пора повторить'],[d.ready,'Готовые вопросы'],[d.reviews,'Повторения']].forEach(([n,t])=>{const x=add(st,'div',undefined,'stat');add(x,'b',n);add(x,'span',t);});const c=card();add(c,'h2',d.plan?d.plan.phase:'План');if(d.plan){add(c,'p',(d.plan.schoolDone?'✓ ':'')+d.plan.school);add(c,'p',(d.plan.specialDone?'✓ ':'')+d.plan.special);add(c,'p',d.plan.focus,'small');}else add(c,'p','План на эту дату отсутствует.');const t=card();add(t,'h2','Умное повторение');button(t,'Повторить просроченные',()=>start('due'),'primary wide');button(t,'До 50 ошибок · все темы',()=>start('all'),'wide');button(t,'Тренировочный экзамен · 30 вопросов',()=>start('mock'),'wide');add(t,'p','Экзамен из личной базы, не официальный каталог.','small');add(t,'p',d.manual+' записей требуют ручного просмотра; видео без полного контекста исключены.','small');button(t,'Ручная проверка',manual,'wide');const intake=card();add(intake,'h2','Добавить прогресс');button(intake,'Записать тренировку (30 вопросов)',practice,'wide');button(intake,'Добавить скриншот ошибки',upload,'wide');const w=card();add(w,'h2','Слабые темы');d.topics.forEach(t=>{const r=add(w,'div',undefined,'row item');add(r,'span',topics[t.topic]||t.topic);add(r,'span',t.count+' вопросов · '+t.wrong+' ошибок','small');});const a=card();add(a,'h2','Официальная подготовка');add(a,'p','Полные экзамены проходи в лицензированном приложении. Здесь — персональная база ошибок.');button(a,'Обновить данные',home,'wide');}catch(e){$('live').textContent='Нет соединения';err(e);}}\nasync function start(mode){modeNow=mode;examAnswers=[];loading();try{session=await rpc('startReview',mode);index=0;totals={ok:0,wrong:0,skip:0,points:0};if(!session.items.length){clear();add(root,'h1','Нет вопросов');add(root,'p','В выбранном режиме нет готовых вопросов.');button(root,'На главную',home,'primary');return;}await question();}catch(e){err(e);}}\nasync function question(){if(index>=session.items.length)return modeNow==='mock'?finishExam():finish();loading();graded=false;mask=0;busy=false;try{current=await rpc('getQuestion',session.sid,index);render();}catch(e){err(e);}}\nfunction render(){clear();const r=add(root,'div',undefined,'row');add(r,'span','Вопрос '+(index+1)+' / '+session.items.length,'tag');add(r,'span',current.points+' балла · '+current.code,'tag');if(modeNow==='mock')add(root,'p','Личная база · '+session.maxPoints+' баллов за весь набор','small');const bar=add(root,'div',undefined,'bar');const b=add(bar,'i');b.style.width=(100*index/session.items.length)+'%';const c=card();add(c,'h2',current.question);if(current.source==='adapted')add(c,'p','Восстановлено по журналу: формулировка может отличаться.','small');if(current.image){const img=add(c,'img');img.src=current.image;img.alt='Иллюстрация к вопросу';}if(current.mediaError){if(modeNow==='mock'){add(c,'p','Невозможно завершить экзамен без изображения. Начни новый тест.','bad');button(c,'На главную',home,'wide');return;}add(c,'p','Изображение недоступно. Не оценивай вопрос без контекста.','bad');button(c,'Пропустить',skip,'wide');button(c,'На главную',home,'wide');return;}let num=null;const opts=[];if(current.type==='number'){num=add(c,'input');num.type='text';num.inputMode='decimal';num.placeholder='Введи число';}else current.options.forEach((v,i)=>{const o=button(c,'',()=>{if(busy||graded)return;mask^=1<<i;o.classList.toggle('selected',!!(mask&(1<<i)));o.setAttribute('aria-pressed',String(!!(mask&(1<<i))));o.firstChild.textContent=mask&(1<<i)?'✓':'';},'opt');o.setAttribute('aria-pressed','false');add(o,'span','','square');add(o,'span',v);opts.push(o);});const check=button(c,modeNow==='mock'?'Сохранить ответ':'Проверить',async()=>{if(busy||graded)return;const ans=num?num.value.trim():String(mask);if(!ans||ans==='0'&&!num){alert('Выбери или введи ответ');return;}if(modeNow==='mock'){if(num&&!/^-?\\d+(?:[.,]\\d+)?$/.test(ans)){alert('Введи число');return;}examAnswers[index]=ans;index++;await question();return;}busy=true;check.disabled=true;skipBtn.disabled=true;try{const out=await rpc('gradeReview',session.sid,index,ans);graded=true;opts.forEach(o=>o.disabled=true);if(num)num.disabled=true;totals[out.ok?'ok':'wrong']++;if(!out.ok)totals.points+=out.points;add(c,'h2',out.ok?'✓ Правильно':'✕ Неправильно',out.ok?'good':'bad');add(c,'p','Ответ: '+out.correct);add(c,'p',out.explanation);illustrate(c,current.code);add(c,'p','Следующее повторение: '+out.due,'small');button(c,'Следующий вопрос',()=>{index++;question();},'primary wide');}catch(e){check.disabled=false;skipBtn.disabled=false;add(c,'p',e.message||String(e),'bad');}finally{busy=false;}},'primary wide');const skipBtn=button(c,'Пропустить',skip,'wide');if(modeNow==='mock')skipBtn.classList.add('hidden');button(root,'На главную',()=>{if(!busy&&confirm('Выйти из тренировки? Проверенные ответы уже сохранены.'))home();},'wide');}\nfunction skip(){if(busy||graded)return;totals.skip++;index++;question();}\nfunction finish(){clear();add(root,'h1','Повторение завершено');const c=card();add(c,'h2',totals.ok+' правильно · '+totals.wrong+' ошибок');add(c,'p','Штрафные баллы: '+totals.points+' · Пропущено: '+totals.skip);add(c,'p','Результаты каждого ответа уже записаны в общую базу. Это повторение ошибок, не официальный пробный экзамен.');button(c,'На главную',home,'primary wide');}\n\nfunction requestId(){return globalThis.crypto&&crypto.randomUUID?crypto.randomUUID():Date.now().toString(36)+'-'+Math.random().toString(36).slice(2)+'-'+Math.random().toString(36).slice(2);}\nfunction field(parent,label,placeholder,type='text'){add(parent,'p',label);const input=add(parent,'input');input.placeholder=placeholder;input.type=type;return input;}\nasync function manual(){loading();try{const list=await rpc('manualQueue');clear();add(root,'h1','Ручная проверка');const c=card();if(!list.length)add(c,'p','Нет записей.');list.forEach(q=>{const x=add(c,'div',undefined,'item');add(x,'b',q.code||'Без номера');add(x,'p',q.note);add(x,'p',q.source==='video_still'?'Нужно оригинальное видео':'Нужно проверить формулировку и ответы','small');if(q.photoUrl){const a=add(x,'a','Открыть исходный скриншот','good');a.href=q.photoUrl;a.target='_blank';a.rel='noopener noreferrer';}if(q.canVerify&&q.code)button(x,'Проверить и добавить в тренировки',()=>verifyQuestion(q),'wide');});button(root,'На главную',home,'wide');}catch(e){err(e);}}\nfunction practice(){clear();add(root,'h1','Результат тренировки');const c=card(),sel=add(c,'select');sel.style.cssText='width:100%;padding:12px;background:#101a28;color:#eef5fc;border:1px solid #28384b;border-radius:12px;font:inherit';[['school','Приложение школы'],['special','Special Topics']].forEach(([v,t])=>{const o=add(sel,'option',t);o.value=v;});const correct=field(c,'Правильных из 30','0–30','number'),points=field(c,'Штрафные баллы','0–150','number');correct.min=0;correct.max=30;points.min=0;const id=requestId(),save=button(c,'Сохранить',async()=>{save.disabled=true;try{await rpc('savePractice',sel.value,correct.value,points.value,id);await home();}catch(e){add(c,'p',e.message||String(e),'bad');save.disabled=false;}},'primary wide');button(root,'Отмена',home,'wide');}\nfunction upload(){clear();add(root,'h1','Новая ошибка');const c=card(),code=field(c,'Номер вопроса','1.4.40-012'),note=field(c,'Комментарий (необязательно)','Почему ошибся?'),file=field(c,'Скриншот','', 'file');file.accept='image/png,image/jpeg,image/webp';add(c,'p','Оригинал сохраняется в приватной папке. Новый вопрос сначала требует проверки.','small');const ocr=button(c,'Распознать скриншот',async()=>{const f=file.files[0];if(!f||f.size>4000000){add(c,'p','Выбери изображение до 4 МБ.','bad');return;}ocr.disabled=true;ocr.textContent='Распознавание…';try{const data=await fileData(f),res=await rpc('readScreenshot',data);if(res.codes.length===1)code.value=res.codes[0];else add(c,'p',res.codes.length?'Найдено несколько номеров: '+res.codes.join(', '):'Номер не найден. Введи вручную.','small');if(res.text){note.value=res.text.slice(0,1900);add(c,'p','Проверь номер и текст. OCR не определяет правильный ответ.','small');}}catch(e){add(c,'p',e.message||String(e),'bad');}finally{ocr.disabled=false;ocr.textContent='Распознать скриншот';}},'wide');const id=requestId(),save=button(c,'Сохранить скриншот',async()=>{const f=file.files[0];if(!f||f.size>4000000){add(c,'p','Выбери изображение до 4 МБ.','bad');return;}save.disabled=true;try{const data=await new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=reject;reader.readAsDataURL(f);});await rpc('registerScreenshot',code.value,note.value,data,id);await home();}catch(e){add(c,'p',e.message||String(e),'bad');save.disabled=false;}},'primary wide');button(root,'Отмена',home,'wide');}\n\n\nfunction fileData(file){return new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.onerror=reject;reader.readAsDataURL(file);});}\nasync function finishExam(){loading();try{const out=await rpc('finishMock',session.sid,examAnswers);clear();add(root,'h1','Тренировочный экзамен');const c=card();add(c,'h2',out.passed?'✓ По критерию ошибок — пройден':'✕ По критерию ошибок — не пройден',out.passed?'good':'bad');add(c,'h1',out.correct+' / 30');add(c,'p','Штрафные баллы: '+out.points+' из '+out.maxPoints+' · 5-балльных ошибок: '+out.fives);add(c,'p','Результат из личной базы, не официальный экзамен.');out.details.forEach(q=>{const x=add(c,'div',undefined,'item');add(x,'b',q.code+' · '+q.points+' балла');add(x,'p',q.question);add(x,'p','Ответ: '+q.correct+' — '+q.explanation);illustrate(x,q.code);});button(c,'На главную',home,'primary wide');}catch(e){clear();add(root,'p',e.message||String(e),'bad');button(root,'Повторить сохранение',finishExam,'primary wide');button(root,'На главную',home,'wide');}}\nfunction illustrate(parent,code){\n  const info={\n    '2.7.01-115':['Задний привод','Слишком много газа в повороте → задние колёса теряют сцепление → задняя часть уходит наружу поворота.','rear'],\n    '2.1.03-034':['Аквапланирование','Вода разделяет шину и дорогу → теряется сцепление → ухудшается управление и торможение.','water'],\n    '2.2.04-004':['Дистанция','100 км/ч ÷ 2 = 50 м. Ориентир на сухой дороге; в сложных условиях дистанцию увеличиваем.','distance'],\n    '1.2.05-003':['Боковой интервал','Вне населённого пункта — минимум 2 м при обгоне велосипедистов и пешеходов.','side'],\n    '2.2.05-005':['Обгон','Скорости 100 и 70 км/ч: разница только 30 км/ч. На встречной полосе учитывай также встречный автомобиль. 800 м — ответ именно этого экзаменационного вопроса, не универсальная формула.','pass'],\n    '2.7.08-001':['Тормозная жидкость','Влага снижает температуру кипения. При перегреве могут образоваться пузырьки пара, торможение ухудшается.','fluid']\n  }[code];if(!info)return;\n  const x=add(parent,'div',undefined,'visual');add(x,'b',info[0]);const a=add(x,'div',undefined,'diagram');\n  const labels={rear:['Поворот ↱','Задняя ось ↗ наружу'],water:['Шина','Вода ≋','Дорога'],distance:['Авто →','← 50 м →','Авто →'],side:['🚲','← 2 м →','Авто'],pass:['← Встречная','Обгон →','Грузовик →'],fluid:['Нагрев ↑','Влага → пар','Торможение ↓']}[info[2]];\n  labels.forEach(label=>add(a,'span',label,'diagram-cell'));add(x,'p',info[1],'small');\n}\n\n\nfunction verifyQuestion(q){\n  clear();add(root,'h1','Проверка нового вопроса');const c=card();add(c,'b',q.code);if(q.photoUrl){const a=add(c,'a','Открыть исходный скриншот','good');a.href=q.photoUrl;a.target='_blank';a.rel='noopener noreferrer';}add(c,'p',q.note,'small');add(c,'p','Добавляй только вопросы, которые можно полностью понять без картинки или видео. Сверяй правильные ответы с учебным приложением.','small');\n  const question=field(c,'Текст вопроса','Вопрос на русском'),points=field(c,'Штрафные баллы','2–5','number');points.min=2;points.max=5;\n  function selection(label,choices){add(c,'p',label);const sel=add(c,'select');sel.style.cssText='width:100%;padding:12px;background:#101a28;color:#eef5fc;border:1px solid #28384b;border-radius:12px;font:inherit';choices.forEach(([v,t])=>{const o=add(sel,'option',t);o.value=v;});return sel;}\n  const topic=selection('Тема',[['behavior','Дорожное движение'],['technology','Техника'],['signs','Знаки'],['danger','Опасные ситуации'],['environment','Экология']]);\n  const type=selection('Тип ответа',[['choice','Выбор вариантов'],['number','Число']]),options=[],labels=[];\n  for(let i=0;i<3;i++){labels.push(add(c,'p','Вариант '+(i+1)));const input=add(c,'input');input.placeholder='Текст ответа';options.push(input);}\n  const key=field(c,'Правильные варианты (например 1,3) или число','1,3'),explanation=field(c,'Краткое объяснение','Почему это правильно?');\n  type.onchange=()=>{const numeric=type.value==='number';[...labels,...options].forEach(x=>x.classList.toggle('hidden',numeric));key.placeholder=numeric?'50':'1,3';};\n  const label=add(c,'label');label.style.cssText='display:flex;align-items:center;gap:12px;margin:16px 0';const confirm=add(label,'input');confirm.type='checkbox';confirm.style.width='22px';add(label,'span','Я сверил текст и ответ; изображение или видео не требуется.');\n  const save=button(c,'Добавить проверенный вопрос',async()=>{let value=key.value.trim();if(type.value==='choice'){const parts=value.split(/[,\\s]+/).filter(Boolean);if(!parts.length||parts.some(x=>!/^[1-3]$/.test(x))){add(c,'p','Введи номера правильных вариантов от 1 до 3.','bad');return;}value=String(parts.reduce((mask,x)=>mask|(1<<(Number(x)-1)),0));}save.disabled=true;try{await rpc('saveVerifiedQuestion',{code:q.code,question:question.value,points:points.value,topic:topic.value,type:type.value,options:options.map(x=>x.value),key:value,explanation:explanation.value,confirm:confirm.checked});await home();}catch(e){add(c,'p',e.message||String(e),'bad');save.disabled=false;}},'primary wide');button(root,'Отмена',manual,'wide');\n}\n\nhome();\n</script></body></html>").setTitle('DriveTheory B').addMetaTag('viewport','width=device-width, initial-scale=1');}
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
