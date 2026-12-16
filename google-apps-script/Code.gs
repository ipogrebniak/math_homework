// Math Trainer — расширенный отчёт по всей истории.
// Для учебной демонстрации сохраняется прежний доступ по ссылке.
// Для личных данных установите false: доступ только владельцу и email пользователя.
const DEMO_LINK_ACCESS = true;
const MIN_ATTEMPTS = 5;
const MIN_UNIQUE = 3;
const TOPICS = ['тригонометрия', 'логарифмы', 'текстовые задачи'];
const LEVELS = ['простая', 'средняя', 'сложная'];
const TOPIC_REVIEW = {
  'тригонометрия': 'Табличные значения, основные тождества, формулы двойного угла и тригонометрические уравнения.',
  'логарифмы': 'Определение логарифма, свойства степеней, ОДЗ и логарифмические уравнения.',
  'текстовые задачи': 'Проценты, движение, производительность, концентрации и составление уравнений.'
};
function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function stats(rows) {
  const n = rows.length;
  const correct = rows.filter(a => a.correct === true).length;
  const incorrect = rows.filter(a => a.correct === false).length;
  const scored = correct + incorrect;
  const unique = new Set(rows.map(a => a.task_id).filter(Boolean)).size;
  const uniqueScored = new Set(rows.filter(a => typeof a.correct === 'boolean').map(a => a.task_id).filter(Boolean)).size;
  return {n, correct, incorrect, scored, unknown: n-scored, unique, uniqueScored,
    repeated: n - new Set(rows.map(a => a.task_id || a.id || a.assignment_id)).size,
    rate: scored ? 100*correct/scored : null};
}
function assessed(s) {
  if (!s.n) return 'Нет сохранённых попыток';
  if (s.n === 1) return 'Недостаточно данных: по одной попытке нельзя судить о слабой теме';
  if (s.scored < MIN_ATTEMPTS) return 'Предварительные данные: нужно минимум 5 оценённых попыток';
  if (s.uniqueScored < MIN_UNIQUE) return 'Недостаточно разнообразия: нужно минимум 3 разные задачи';
  if (s.rate < 40) return 'Высокий приоритет повторения';
  if (s.rate < 60) return 'Требуется повторение';
  if (s.rate < 80) return 'Удовлетворительный результат; закрепить материал';
  return 'Высокая точность';
}
function eligible(s) { return s.scored >= MIN_ATTEMPTS && s.uniqueScored >= MIN_UNIQUE; }
function pct(n) { return n === null ? '—' : (Math.round(n*10)/10).toString().replace('.', ',')+'%'; }
function txt(x) { return x === null || x === undefined || x === '' ? '—' : String(x); }
function dateText(x) {
  const d = new Date(x);
  return !x || isNaN(d.getTime()) ? '—' : Utilities.formatDate(d, 'UTC', 'dd.MM.yyyy HH:mm');
}
function groups(rows, field, known) {
  const names = [...new Set([...known, ...rows.map(a => a[field] || 'Не указано')])];
  return names.map(name => ({name, rows:rows.filter(a => (a[field] || 'Не указано') === name)}))
    .map(g => ({...g, ...stats(g.rows)}));
}
function heading(body, text, level) {
  return body.appendParagraph(text).setHeading(level === 2 ? DocumentApp.ParagraphHeading.HEADING2 : DocumentApp.ParagraphHeading.HEADING1);
}
function para(body, text) { return body.appendParagraph(String(text)); }
function table(body, rows) {
  const t = body.appendTable(rows.map(r => r.map(txt)));
  for (let j=0;j<rows[0].length;j++) {
    t.getRow(0).getCell(j).setBackgroundColor('#DCE6F1').editAsText().setBold(true);
  }
  return t;
}
function share(id, email) {
  const file = DriveApp.getFileById(id);
  if (DEMO_LINK_ACCESS) file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  else {
    file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    file.addViewer(email);
  }
}
function renderReport(body, attempts) {
  const all = stats(attempts);
  const topics = groups(attempts, 'topic', TOPICS);
  const levels = groups(attempts, 'level', LEVELS);
  const errors = attempts.filter(a => a.correct === false);
  const tasks = groups(attempts, 'task_id', []);
  const wrongTasks = tasks.filter(g => g.incorrect > 0);
  const latestWrong = wrongTasks.filter(g => g.rows[g.rows.length-1].correct === false);
  const recovered = wrongTasks.filter(g => g.rows[g.rows.length-1].correct === true);
  body.clear();
  body.appendParagraph('Персональный отчёт по математике').setHeading(DocumentApp.ParagraphHeading.TITLE);
  para(body, 'Math Trainer · вся сохранённая история');
  para(body, 'Сформировано: '+dateText(new Date())+' UTC. Период ответов: '+dateText(attempts[0].created_at)+' — '+dateText(attempts[attempts.length-1].created_at)+' UTC.');
  heading(body, '1. Общие результаты');
  table(body, [['Показатель','Значение'], ['Всего попыток',all.n],['Уникальных задач',all.unique],['Повторных попыток',all.repeated],['Верных ответов',all.correct],['Неверных ответов',all.incorrect],['Точность',pct(all.rate)],['Без вердикта',all.unknown],['Задач с ошибками хотя бы раз',wrongTasks.length],['Последний ответ неверный',latestWrong.length],['Исправлено при повторе (последний ответ верный)',recovered.length]]);
  para(body,'Точность = верные ответы / все ответы с вердиктом. Повторные решения учитываются отдельно. Исправление последнего ответа не доказывает устойчивое освоение.');
  heading(body, '2. Статистика по темам и слабые места');
  table(body,[['Тема','Попытки / разные задачи','Верно / ошибок','Точность','Оценка'],...topics.map(t=>[t.name,t.n+' / '+t.unique,t.correct+' / '+t.incorrect,pct(t.rate),assessed(t)])]);
  para(body,'Правило оценки: минимум 5 попыток с вердиктом и 3 разные задачи в теме. По одной попытке нельзя сделать вывод о слабой теме. При 2–4 ответах оценка предварительная. Пороги 40%, 60% и 80% — условные критерии MVP, а не диагностический тест.');
  const comparable = topics.filter(eligible).sort((a,b)=>a.rate-b.rate);
  const weak = comparable.filter(t=>t.rate<60);
  if (weak.length) {
    para(body,'Приоритет повторения: '+weak.map(t=>t.name+' ('+pct(t.rate)+', '+t.incorrect+' ошибок из '+t.scored+')').join('; ')+'.');
    const min=weak[0].rate;
    para(body,'Наименьшая точность среди тем с достаточным количеством данных: '+weak.filter(t=>t.rate===min).map(t=>t.name).join(', ')+'.');
  } else if (comparable.length) para(body,'Среди тем с достаточными данными нет тем с точностью ниже 60%.');
  else para(body,'Пока нельзя обоснованно выделить слабую тему: накопите больше ответов по разным задачам.');
  if (comparable.length>=2) {
    const lo=comparable[0].rate, hi=comparable[comparable.length-1].rate;
    para(body,lo===hi?'Точность сопоставимых тем одинакова.':'Разрыв между максимальной и минимальной точностью сопоставимых тем: '+(Math.round((hi-lo)*10)/10)+' п.п.');
  } else para(body,'Для сравнения тем между собой нужны достаточные данные минимум по двум темам.');
  heading(body,'3. Сложность и сочетания тема × уровень');
  table(body,[['Уровень','Попыток','Верно','Ошибок','Точность'],...levels.map(g=>[g.name,g.n,g.correct,g.incorrect,pct(g.rate)])]);
  table(body,[['Тема / уровень','Попыток','Верно','Ошибок','Точность'],...topics.flatMap(t=>groups(t.rows,'level',LEVELS).map(g=>[t.name+' / '+g.name,g.n,g.correct,g.incorrect,pct(g.rate)]))]);
  para(body,'Для сочетаний темы и сложности проценты описательные: малое число ответов не позволяет делать устойчивые выводы.');
  heading(body,'4. Динамика и повторные решения');
  const scored=attempts.filter(a=>typeof a.correct==='boolean');
  if(scored.length>=10) {
    const n=Math.min(10,Math.floor(scored.length/2));
    const first=stats(scored.slice(0,n)), last=stats(scored.slice(-n));
    const diff=Math.round((last.rate-first.rate)*10)/10;
    table(body,[['Период','Верно / попыток','Точность'],['Первые '+n,first.correct+' / '+n,pct(first.rate)],['Последние '+n,last.correct+' / '+n,pct(last.rate)]]);
    para(body,'Изменение: '+(diff>0?'+':'')+diff+' п.п. '+(diff>0?'Точность выросла.':diff<0?'Точность снизилась.':'Точность не изменилась.')+' Состав и сложность задач могли различаться; это не доказательство роста или снижения знаний.');
  } else para(body,'Для сравнения двух непересекающихся периодов нужно минимум 10 ответов с вердиктом. Сейчас: '+scored.length+'.');
  const repeats=tasks.filter(g=>g.n>1);
  if(repeats.length) table(body,[['Задача','Попыток','Ошибок','Первый ответ','Последний ответ'],...repeats.map(g=>[g.name,g.n,g.incorrect,verdict(g.rows[0]),verdict(g.rows[g.n-1])])]);
  else para(body,'Повторных решений пока нет.');
  heading(body,'5. Подробный разбор ошибок');
  para(body,'Разборы сгруппированы по задачам: все неверные ответы и даты сохранены, решение не дублируется. Причина ошибки по одному итоговому ответу неизвестна; рекомендации основаны на навыках, необходимых для решения.');
  if(!errors.length) para(body,'Неверных ответов в сохранённой истории нет.');
  for(const g of wrongTasks.sort((a,b)=>b.incorrect-a.incorrect || a.name.localeCompare(b.name))) {
    const e=g.rows.filter(a=>a.correct===false);
    const last=g.rows[g.rows.length-1];
    const task=e.find(a=>a.task)?.task;
    heading(body,g.name+' · '+txt(e[0].topic)+' · '+txt(e[0].level),2);
    para(body,'Ошибок: '+e.length+' из '+g.scored+'. Последний результат: '+verdict(last)+'.');
    if(task) para(body,'Условие: '+task.text);
    table(body,[['Дата (UTC)','Ваш ответ'],...e.map(a=>[dateText(a.created_at),txt(a.raw_answer)])]);
    if(task) {
      para(body,'Правильный ответ по учебной базе: '+txt(task.answer).replace('.',','));
      para(body,'Разбор решения:');
      for(const line of task.explanation.split('\n')) para(body,line);
      para(body,'Что повторить: '+task.review);
      para(body,'Рекомендация: решите задачу заново без подсказки, затем попробуйте другую задачу на тот же навык.');
    } else para(body,'Условие и эталонный разбор не найдены в справочнике. Проверьте соответствие версии задачи; ответ не подменяется вымышленным.');
  }
  heading(body,'6. Персональный план повторения');
  const sorted=[...topics].sort((a,b)=>{
    const rank=g=>eligible(g)?g.rate<60?0:g.rate<80?2:3:1;
    return rank(a)-rank(b)||(a.rate??101)-(b.rate??101);
  });
  for(const t of sorted) {
    heading(body,t.name+' — '+assessed(t),2);
    if(!eligible(t)) {
      para(body,'Сначала соберите дополнительные данные: минимум '+Math.max(0,MIN_ATTEMPTS-t.scored)+' оценённых ответов и '+Math.max(0,MIN_UNIQUE-t.uniqueScored)+' новых разных задач для достижения порогов. Это не диагноз слабой темы.');
    } else if(t.rate<60) para(body,'Приоритет: сначала вернитесь к базовым правилам, затем решите задачи средней сложности и повторите задания с ошибками.');
    else if(t.rate<80) para(body,'Закрепите навыки, на которых были ошибки, и повторите их без подсказки.');
    else para(body,'Поддерживайте результат, переходя к более сложным задачам; вернитесь к отдельным ошибкам при необходимости.');
    const wrong=t.rows.filter(a=>a.correct===false);
    const review=[...new Set(wrong.map(a=>a.task?.review).filter(Boolean))];
    if(review.length) for(const item of review) body.appendListItem(item);
    else if(TOPIC_REVIEW[t.name]) para(body,'Материал для практики: '+TOPIC_REVIEW[t.name]);
  }
  heading(body,'7. Полная история ответов');
  table(body,[['Дата (UTC)','Задача','Тема / уровень','Ответ','Результат'],...attempts.map(a=>[dateText(a.created_at),txt(a.task_id),txt(a.topic)+' / '+txt(a.level),txt(a.raw_answer),verdict(a)])]);
  para(body,'Источник: сохранённые ответы Supabase и учебный банк из 18 задач. Разборы соответствуют присланной версии банка; статистика основана на сохранённых вердиктах сервера.');
  para(body,'Отчёт сформирован автоматически.');
}
function verdict(a) { return a.correct===true?'Верно':a.correct===false?'Неверно':'Нет вердикта'; }
function doPost(e) {
  const props=PropertiesService.getScriptProperties();
  const lock=LockService.getScriptLock();
  try {
    const data=JSON.parse(e.postData.contents);
    const secret=props.getProperty('INTEGRATION_SECRET');
    if(!secret || data.secret!==secret) return json({ok:false,error:'Unauthorized'});
    if(!/^[a-f0-9]{64}$/.test(data.reportKey)) return json({ok:false,error:'Invalid report key'});
    if(props.getProperty('TEST_FAILURE')==='true') return json({ok:false,error:'Test failure'});
    if(typeof data.email!=='string'||!data.email||!Array.isArray(data.attempts)||!data.attempts.length) return json({ok:false,error:'Invalid report data'});
    lock.waitLock(20000);
    const key='report:'+data.reportKey;
    const saved=props.getProperty(key);
    let record=saved?JSON.parse(saved):null;
    if(record && record.email!==data.email) return json({ok:false,error:'Owner mismatch'});
    const url=id=>'https://docs.google.com/document/d/'+id+'/edit';
    if(record && record.status==='ready') {
      share(record.id,data.email);
      console.log(JSON.stringify({reportKey:data.reportKey,status:'success',reused:true,attempts:data.attempts.length}));
      return json({ok:true,reused:true,count:data.attempts.length,url:url(record.id)});
    }
    const title='Math Trainer — '+data.reportKey;
    if(!record || !record.id) {
      const files=DriveApp.getFilesByName(title);
      if(files.hasNext()) {
        record={id:files.next().getId(),email:data.email,status:'pending'};
        if(files.hasNext()) return json({ok:false,error:'Duplicate files'});
      } else {
        if(record) return json({ok:false,error:'Creation status uncertain'});
        props.setProperty(key,JSON.stringify({email:data.email,status:'creating'}));
        const doc=DocumentApp.create(title);
        record={id:doc.getId(),email:data.email,status:'pending'};
        // Записываем ID сразу, чтобы повторный запрос не создавал копию.
        props.setProperty(key,JSON.stringify(record));
        doc.saveAndClose();
      }
      props.setProperty(key,JSON.stringify(record));
    }
    const attempts=[...data.attempts].sort((a,b)=>new Date(a.created_at)-new Date(b.created_at)||String(a.id).localeCompare(String(b.id)));
    const doc=DocumentApp.openById(record.id);
    renderReport(doc.getBody(),attempts);
    doc.saveAndClose();
    share(record.id,data.email);
    record.status='ready';
    props.setProperty(key,JSON.stringify(record));
    console.log(JSON.stringify({reportKey:data.reportKey,status:'success',reused:false,attempts:attempts.length}));
    return json({ok:true,reused:false,count:attempts.length,url:url(record.id)});
  } catch(error) {
    console.error('Document integration failed: '+error.message);
    return json({ok:false,error:'Document creation failed'});
  } finally { if(lock.hasLock()) lock.releaseLock(); }
}
