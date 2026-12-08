const $ = id => document.getElementById(id);
const token = document.querySelector('meta[name=app-token]').content;
let mode='fix', assets=[], busy=false;
const labels={fix:'Исправить отчёт',check:'Проверить отчёт',build:'Собрать DOCX'};
let defaultRules;
function renderProfile(rules,name='Лабораторные работы'){
  document.querySelector('.profile-name').textContent=name;
  const rows=[['Страница',`A4; поля ${rules.margins_cm.left} / ${rules.margins_cm.right} / ${rules.margins_cm.top} / ${rules.margins_cm.bottom} см`],
    ['Текст',`${rules.font}, ${rules.body_pt} пт. Интервал ${rules.body_line}; абзац ${rules.first_line_cm} см`],
    ['Таблицы',`${rules.table_pt} пт во всех таблицах. ${rules.table_header_bold?'Полужирная шапка таблицы':'Шапка без полужирного начертания'}`],
    ['Формулы и рисунки','Отделены пустыми строками. Интервал пустой строки — одинарный'],
    ['Библиография',`С новой страницы, без гиперссылок. По ширине; слева ${rules.bibliography_paragraph?.left_cm??1.25} см, справа ${rules.bibliography_paragraph?.right_cm??0} см, выступ ${rules.bibliography_paragraph?.hanging_cm??1.25} см; интервал ${rules.bibliography_paragraph?.line??1.5}, до / после 0 пт`],
    ['Заголовки и числа',`${rules.heading_numbers?'Стили Заголовок 1 / 2 связаны со списком 1 / 1.1':'Заголовки без нумерации'}. Дробные значения: до ${rules.decimal_places} знаков, без добавления нулей`],
    ['Знаки и формулы',`Длинное тире заменяется на дефис. Формулы, степени и индексы - уравнения Word, ${rules.equation_pt} пт`]];
  $('profile').replaceChildren();for(const [title,text] of rows){const dt=document.createElement('dt'),dd=document.createElement('dd');dt.textContent=title;dd.textContent=text;$('profile').append(dt,dd);}
}
fetch('/api/rules').then(r=>r.json()).then(rules=>{defaultRules=rules;renderProfile(rules);}).catch(()=>{});
$('rules').addEventListener('change',async()=>{try{const file=$('rules').files[0];if(file)renderProfile(JSON.parse(await file.text()),file.name);else if(defaultRules)renderProfile(defaultRules);}catch{document.querySelector('.profile-name').textContent='Не удалось прочитать выбранные правила';}});
const tabs=[...document.querySelectorAll('[data-mode]')];
function setMode(value){
  if(busy)return;
  mode=value;tabs.forEach(b=>b.setAttribute('aria-selected',String(b.dataset.mode===mode)));
  $('markdown-options').hidden=mode!=='build';$('submit').textContent=labels[mode];
  $('document').accept=mode==='build'?'.md,.markdown':'.docx';
  document.querySelector('.file-icon').textContent=mode==='build'?'MD':'DOCX';
  $('file-help').textContent='или нажмите, чтобы выбрать '+(mode==='build'?'.md':'.docx');
  $('operation-help').textContent=mode==='check'?'Проверка создаст список замечаний. Документ останется без изменений.':mode==='build'?'Добавьте Markdown, источники и используемые в нём изображения.':'Программа сохранит исправленную копию. Исходный файл останется у вас.';
  $('word').disabled=$('pdf').disabled=mode==='check';
  const file=$('document').files[0];
  if(file&&!file.name.toLowerCase().endsWith(mode==='build'?'.md':'.docx')&&!(mode==='build'&&file.name.endsWith('.markdown'))){$('document').value='';showFile();}
  $('form-error').hidden=true;
}
tabs.forEach(b=>b.addEventListener('click',()=>setMode(b.dataset.mode)));
function showFile(){const f=$('document').files[0];$('file-name').textContent=f?f.name:'Перетащите файл сюда';$('operation-title').textContent=f?'Файл выбран':'Выберите отчёт';}
$('document').addEventListener('change',showFile);
['dragenter','dragover'].forEach(event=>$('dropzone').addEventListener(event,e=>{e.preventDefault();$('dropzone').classList.add('drag');}));
['dragleave','drop'].forEach(event=>$('dropzone').addEventListener(event,()=>$('dropzone').classList.remove('drag')));
$('dropzone').addEventListener('drop',e=>{e.preventDefault();if(!busy&&e.dataTransfer.files.length){const dt=new DataTransfer();dt.items.add(e.dataTransfer.files[0]);$('document').files=dt.files;showFile();}});
function showAssets(){$('asset-count').textContent=assets.length?'Вложений: '+assets.length+'. '+assets.map(f=>f.webkitRelativePath||f.name).slice(0,3).join(', ')+(assets.length>3?'…':''):'Вложений нет. Папку figures добавьте целиком, если она указана в Markdown.';}
['assets','asset-folder'].forEach(id=>$(id).addEventListener('change',()=>{assets.push(...$(id).files);$(id).value='';showAssets();}));
$('clear-assets').onclick=()=>{assets=[];showAssets();};
$('pdf').onchange=()=>{if($('pdf').checked)$('word').checked=true;};
function setBusy(value){busy=value;tabs.forEach(b=>b.disabled=value);$('form').querySelectorAll('input,button').forEach(e=>e.disabled=value);if(!value)setMode(mode);}
const pause=ms=>new Promise(resolve=>setTimeout(resolve,ms));
function renderIssues(target,issues){
  $(target).replaceChildren();const unique=new Set();
  for(const issue of issues){const key=issue.message+issue.location;if(unique.has(key))continue;unique.add(key);const li=document.createElement('li');li.textContent=issue.message;if(issue.location){const span=document.createElement('span');span.className='location';span.textContent=issue.location;li.append(span);}$(target).append(li);}
}
function renderJob(job){
  $('result').hidden=false;$('result-title').textContent=job.message;
  $('result-state').textContent=job.status==='queued'?'Ожидание':job.status==='running'?'Выполняется':job.status==='error'?'Ошибка':'Завершено';
  $('result-message').textContent=job.status==='done'?(job.mode==='check'?'Найдено формальных замечаний: ':'Осталось формальных замечаний: ')+job.needs_fixes+'. Ошибок: '+job.errors+'. Просмотрите страницы готового отчёта.':job.status==='error'?'Проверьте входные файлы и повторите операцию.':'Можно оставить эту страницу открытой.';
  $('downloads').replaceChildren();
  for(const file of job.files||[]){const a=document.createElement('a');a.href=file.url;a.download=file.name;a.textContent=file.name.endsWith('.docx')?'Скачать DOCX':file.name.endsWith('.pdf')?'Скачать PDF':file.name.endsWith('.html')?'Отчёт проверки':'Данные JSON';$('downloads').append(a);}
  $('saved-note').hidden=job.status!=='done';
  const issues=job.issues||[];renderIssues('issues',issues);$('issues-panel').hidden=!issues.length;$('issues-title').textContent='Замечания и ручные проверки ('+issues.length+')';
  const changes=job.mode==='check'?[]:(job.changes||[]).filter(i=>i.kind==='fix');renderIssues('changes',changes);$('changes-panel').hidden=!changes.length;
}
$('form').addEventListener('submit',async e=>{
  e.preventDefault();if(busy)return;$('form-error').hidden=true;
  const data=new FormData();data.append('mode',mode);data.append('document',$('document').files[0]);
  if(mode==='build'){if($('sources').files[0])data.append('sources',$('sources').files[0]);for(const f of assets)data.append('asset',f,f.webkitRelativePath||f.name);data.append('cover',$('cover').checked?'1':'0');}
  if($('rules').files[0])data.append('rules',$('rules').files[0]);
  data.append('word',$('word').checked?'1':'0');data.append('pdf',$('pdf').checked?'1':'0');
  setBusy(true);renderJob({status:'running',message:'Загружаю файл'});
  try{
    const response=await fetch('/api/jobs',{method:'POST',headers:{'X-App-Token':token},body:data});const info=await response.json();if(!response.ok)throw new Error(info.error||'Не удалось начать обработку.');
    while(true){const r=await fetch('/api/jobs/'+info.id);if(!r.ok)throw new Error('Не удалось получить состояние операции.');const job=await r.json();renderJob(job);if(['done','error'].includes(job.status))break;await pause(600);}
  }catch(error){$('form-error').textContent=error.message;$('form-error').hidden=false;$('result-title').textContent='Операция не завершена';$('result-message').textContent='Убедитесь, что приложение запущено, и попробуйте ещё раз.';$('result-state').textContent='Ошибка';}
  finally{setBusy(false);}
});
$('quit').onclick=async()=>{if(busy){$('form-error').textContent='Дождитесь завершения текущей операции.';$('form-error').hidden=false;return;}try{const r=await fetch('/api/shutdown',{method:'POST',headers:{'X-App-Token':token}});if(!r.ok)throw new Error();document.querySelector('main').replaceChildren();const p=document.createElement('p');p.textContent='Приложение завершило работу. Эту вкладку можно закрыть.';document.querySelector('main').append(p);$('quit').disabled=true;}catch{alert('Приложение уже закрыто или недоступно.');}};
