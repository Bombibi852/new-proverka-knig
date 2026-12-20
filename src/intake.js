
// New arrivals are staged in memory. Only a successful export advances the register.
;(()=>{
 const cols=['reg','extra','title','author','pub','pages','genre','year','recipient','date']
 const cap=k=>k[0].toUpperCase()+k.slice(1)
 const field=k=>$('in'+cap(k))
 const get=k=>clean(field(k).value)
 const current=()=>Object.fromEntries(cols.map(k=>[k,get(k)]))
 const today=new Date()
 field('year').max=today.getFullYear()
 field('date').max=[today.getFullYear(),String(today.getMonth()+1).padStart(2,'0'),String(today.getDate()).padStart(2,'0')].join('-')
 let source=null,tab='',catalog=[],used=new Set(),max=0,end=0,items=[],editing=null,receipt=null,valid=false,active=false,locked=false
 let running=null,epoch=0
 const msg=s=>$('batchMsg').textContent=s
 const error=s=>$('entryError').textContent=s
 const key=s=>searchKey(s).replace(/[^\p{L}\d]/gu,'')
 const value=(s,r,k)=>clean(XLSX.utils.format_cell(s['ABCDEFGHIJ'[k]+r]))
 const passed=x=>x.checked&&(!x.hits.length||x.choice==='allow'&&!!clean(x.note))
 const eligible=()=>items.filter(x=>!x.saved&&passed(x))
 const unregistered=()=>items.filter(x=>!x.saved)
 function btn(t,fn,cls='light'){
  const b=element('button',t);b.type='button';b.className=cls;b.onclick=fn;return b
 }
 function lock(flag){
  locked=flag
  for(let id of ['library','sheet','list','tabCheck','tabPrint','tabIn','checkBatch','batchReport','registerBatch','newLabels','nextBatch'])$(id).disabled=flag
  $('entryArea').inert=$('pending').inert=flag
 }
 function invalidateChecks(){
  epoch++;running?.terminate();running=null
  for(let x of unregistered())Object.assign(x,{checked:false,hits:[],choice:'',note:''})
  if(locked)lock(false)
  if(active){render();msg('Список изменён. Запустите проверку заново.')}
 }
 $('list').addEventListener('change',invalidateChecks)
 function clearCard(keep=false){
  const persist=keep&&$('retain').checked
  for(let k of cols)if(!persist||!['date','recipient'].includes(k))field(k).value=''
  editing=null;error('');$('entryTitle').textContent='Карточка новой книги'
  $('addEntry').textContent='Добавить в партию';$('emptyEntry').textContent='Очистить форму'
  $('similarBooks').replaceChildren();numberInfo()
 }
 function load(){
  source=wb;tab=$('sheet').value
  catalog=[];used.clear();max=0;valid=false;end=0
  if(!wb){$('intakeInfo').textContent='Выберите реестр Excel. Для проверки понадобится файл Минюста.';return}
  const sheet=wb.Sheets[tab]
  let headers=cols.map((_,i)=>value(sheet,1,i).toLowerCase())
  if(!/номер|№|реестр/.test(headers[0])||!/назван|наименован|заглав/.test(headers[2])||!headers[3].includes('автор')||!headers[8].includes('осужд')||!headers[9].includes('дат')){
   $('intakeInfo').textContent='Выберите лист с исходными заголовками A–J в первой строке. Проверьте номер в A, название в C, автора в D, ФИО в I и дату в J.';return
  }
  end=XLSX.utils.decode_range(sheet['!ref']).e.r+1
  for(let r=2;r<=end;r++){
   let b={row:r}
   cols.slice(0,8).forEach((k,i)=>b[k]=value(sheet,r,i))
   let raw=sheet['A'+r]?.v,num=Number(typeof raw==='string'?raw.trim():raw)
   if(Number.isSafeInteger(num)&&num>0){max=Math.max(max,num);used.add(num)}
   if(!b.reg&&!b.title)continue
   b.normal=key(b.title);catalog.push(b)
  }
  valid=true
  $('intakeInfo').textContent='Лист «'+tab+'»  ·  Записей '+catalog.length+'  ·  Максимальный № '+max+'  ·  Следующий № '+(max+1)
  for(let k of ['title','author','pub','genre']){
   let list=$('hint'+cap(k)),values=[...new Set(catalog.map(b=>b[k]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'ru'))
   const update=()=>{let word=searchKey(get(k));list.replaceChildren(...values.filter(t=>searchKey(t).includes(word)).slice(0,60).map(t=>new Option(t,t)))}
   field(k).oninput=()=>{update();if(k==='title')duplicates()}
   update()
  }
 }
 function duplicates(){
  let t=key(get('title')),box=$('similarBooks');box.replaceChildren()
  if(!t)return
  let found=catalog.filter(b=>b.normal&&(t===b.normal||t.length>=5&&b.normal.includes(t)))
  if(!found.length)return
  box.append(element('small','Похожие названия в реестре ('+found.length+'). Можно зарегистрировать ещё один экземпляр.'))
  for(let b of found.slice(0,15)){
   let line=element('div','')
   line.append(btn('Скопировать',()=>{
    for(let k of cols.slice(2,8))field(k).value=b[k]
    duplicates()
   }),document.createTextNode(' № '+b.reg+' · '+[b.title,b.author,b.pub,b.year].filter(Boolean).join(' · ')))
   box.append(line)
  }
 }
 // Explicit numbers reserve their slot first. Automatic proposals are recalculated at registration.
 function assign(group){
  const reserved=new Set(unregistered().filter(x=>x.manual).map(x=>x.manual))
  let n=max+1
  return group.map(x=>{
   if(x.manual)return x.manual
   while(reserved.has(n))n++
   return n++
  })
 }
 function conflict(s){
  if(!s)return ''
  if(!/^\d{1,15}$/.test(s)||+s<1)return 'Введите положительное целое число или оставьте поле пустым.'
  if(used.has(+s))return '№ '+Number(s)+' уже занят в реестре.'
  if(unregistered().some(x=>x!==editing&&x.manual===+s))return '№ '+Number(s)+' уже закреплён за другой книгой в партии.'
  return ''
 }
 function numberInfo(){
  error('')
  let batch=unregistered(),ns=assign([...batch,{}])
  let proposed=ns[editing?batch.indexOf(editing):batch.length]
  let s=get('reg'),problem=conflict(s)
  field('reg').placeholder='Авто · '+proposed
  $('numberNote').textContent=problem||(s?'Вручную · № '+Number(s)+'. Номера с пометкой «Авто» при необходимости сдвинутся.':'Оставьте пустым для автоматического номера или введите свободный. Номера «Авто» предварительные.')
  $('numberNote').className=problem?'warn':''
  $('gapNum').value=''
 }
 function gaps(){
  let select=$('gapNum'),taken=new Set(unregistered().filter(x=>x!==editing).map(x=>x.manual))
  select.replaceChildren(new Option('Выбрать пропуск…',''))
  for(let i=1;i<max&&select.length<=500;i++)if(!used.has(i)&&!taken.has(i))select.add(new Option('Свободен № '+i,i))
  if(select.length===1)select.options[0].text='Нет свободных пропусков'
  if(select.length>500)select.options[0].text='Первые 500 пропусков…'
  numberInfo()
 }
 $('gapNum').onchange=()=>{field('reg').value=$('gapNum').value;numberInfo()}
 $('autoNum').onclick=()=>{field('reg').value='';numberInfo()}
 field('reg').oninput=numberInfo
 $('emptyEntry').onclick=()=>{clearCard();render()}
 function beginEdit(x){
  if((editing&&editing!==x||!editing&&get('title'))&&!confirm('Заменить несохранённые данные формы?'))return
  editing=x
  cols.forEach(k=>field(k).value=k==='reg'?x.manual||'':x[k])
  $('entryTitle').textContent='Изменение карточки'
  $('addEntry').textContent='Сохранить изменения';$('emptyEntry').textContent='Отменить'
  duplicates();render();$('entryArea').scrollIntoView();field('reg').focus()
 }
 $('entry').onsubmit=e=>{
  e.preventDefault();if(!valid||locked)return
  let b=current(),why=conflict(b.reg)
  if(why)return error(why)
  if(!key(b.title))return error('Укажите название книги буквами или цифрами.')
  if(items.some(x=>x!==editing&&!x.saved&&key(x.title)===key(b.title)&&key(x.author)===key(b.author))&&!confirm('Такая книга уже есть в партии. Добавить ещё один экземпляр?'))return
  Object.assign(b,{manual:Number(b.reg)||0,checked:false,hits:[],choice:'',note:''})
  if(editing)Object.assign(editing,b)
  else items.push(b)
  clearCard(true);render();field('title').focus()
 }
 function status(x){
  if(x.saved)return 'Внесена'
  if(!x.checked)return 'Не проверена'
  if(!x.hits.length)return 'Совпадений не найдено'
  if(x.choice==='deny')return 'Исключена'
  if(passed(x))return 'Совпадение исключено оператором'
  return x.hits.some(h=>h.rank===0)?'В первую очередь':'Уточнить'
 }
 function totals(){
  let todo=unregistered(),allow=eligible()
  let seq=assign(allow)
  for(let [i,x] of items.entries()){
   let head=$('pending').children[i]?.querySelector('h2')
   if(!head)continue
   if(x.saved||x.manual)continue
   let index=allow.indexOf(x)
   head.textContent=(index>=0?'Авто № '+seq[index]:x.checked?'Номер не присвоен':'Авто')+' · '+x.title
  }
  $('batchStats').textContent='В партии '+items.length+' · Можно внести '+allow.length+' · Внесено '+(items.length-todo.length)
  $('registerBatch').textContent='Внести в реестр ('+allow.length+')'
  $('checkBatch').disabled=locked||!!editing||!todo.length
  $('batchReport').disabled=locked||!items.some(x=>x.checked)
  $('registerBatch').disabled=locked||!!editing||!allow.length
 }
 function render(){
  if(!active)return
  msg('');gaps()
  $('entryArea').hidden=$('batchPanel').hidden=!valid
  $('intakeDone').hidden=!receipt

  $('pending').replaceChildren()
  for(let x of items){
   let num=x.saved||x.manual||''
   let card=element('article',''),head=element('h2',''),mark=element('div','')
   function paint(){
    head.textContent=(x.saved?'№ ':x.manual?'Вручную № ':'Авто № ')+num+' · '+x.title
    mark.textContent=status(x)+' · '+([x.author||'Без автора',x.pub,x.year].filter(Boolean).join(' · '))
    card.className=passed(x)?'ok':x.hits.length?'blocked':''
   }
   paint();card.append(head,mark)
   let missing=['author','pub','year'].filter(k=>!x[k]).map(k=>spec[k][0])
   if(missing.length)card.append(element('small','Не заполнено — '+missing.join(', ')))
   if(!x.saved){
    let buttons=element('div','');buttons.className='tight'
    buttons.append(btn('Изменить',()=>beginEdit(x)),btn('Удалить',()=>{
     if(confirm('Удалить карточку из партии?')){items=items.filter(y=>y!==x);if(editing===x)clearCard();render()}
    },'danger'))
    card.append(buttons)
   }
   for(let h of x.hits){
    let detail=element('details','')
    detail.append(element('summary','Пункт '+h.item.id+' · '+names[h.rank]),element('p',h.why),element('div',h.item.text))
    card.append(detail)
   }
   if(x.hits.length&&!x.saved){
    let box=element('div',''),select=document.createElement('select'),note=document.createElement('textarea')
    box.className='decision'
    select.add(new Option('Отложить до уточнения',''))
    select.add(new Option('Совпадение подтверждено — исключить','deny'))
    select.add(new Option('Все совпадения исключены — допустить','allow'))
    select.value=x.choice;note.value=x.note;note.maxLength=2000
    note.placeholder='Основание решения обязательно для допуска'
    select.onchange=note.oninput=()=>{x.choice=select.value;x.note=note.value;paint();totals()}
    box.append(element('b','Решение по всем пунктам этой книги'),select,note);card.append(box)
   }
   $('pending').append(card)
  }
  totals()
 }
 function enter(){
  active=true;labelMode(false);document.body.classList.add('receiving')
  $('tabCheck').classList.remove('active');$('tabIn').classList.add('active');$('heading').textContent='Поступление книг'
  if(source!==wb||tab!==$('sheet').value)load()
  render()
 }
 $('tabIn').onclick=enter
 function exit(){active=false;document.body.classList.remove('receiving');$('tabIn').classList.remove('active')}
 for(let id of ['tabCheck','tabPrint'])$(id).addEventListener('click',exit)
 function changeSource(){
  items=[];receipt=null;source=null;tab='';valid=false;catalog=[];used.clear();max=0
  $('retain').checked=false;clearCard();$('pending').replaceChildren()
  if(active)enter()
 }
 window.intakeLoaded=changeSource
 $('sheet').addEventListener('change',changeSource)
 window.addEventListener('beforeunload',e=>{if(unregistered().length||get('title')){e.preventDefault();e.returnValue=''}})
 function guard(e){
  if((unregistered().length||get('title'))&&!confirm('Смена файла или листа удалит текущую партию из окна. Продолжить?'))e.preventDefault()
 }
 $('library').addEventListener('click',guard)
 $('sheet').addEventListener('change',e=>{
  if(unregistered().length||get('title')){
   if(!confirm('Удалить текущую партию и сменить лист?')){$('sheet').value=tab;e.stopImmediatePropagation()}
  }
 },true)

 // Keep identifying information out of the verification worker and report.
 $('checkBatch').onclick=async()=>{
  const list=$('list').files[0],group=unregistered()
  if(get('title'))return msg('Сначала добавьте текущую карточку в партию или очистите форму.')
  if(!list)return msg('Выберите файл Минюста вверху окна.')
  if(!group.length||editing||locked)return
  if(group.some(x=>x.choice||x.note)&&!confirm('Повторная сверка сбросит решения по невнесённым книгам. Продолжить?'))return
  invalidateChecks();lock(true);msg('Чтение списка…')
  let v=++epoch
  try{
   let rules=await materials(list)
   if(v!==epoch)return
   const src=$('engine').textContent+String.raw
   `
    onmessage=e=>{
     let [books,rules]=e.data
     let {hits,counts}=run(books,rules,false)
     let seen=new Set(hits.map(h=>h.b.row+':'+h.item.id))
     // Also flag exact quoted titles, including short titles the general filter can miss.
     let index=new Map()
     for(let b of books){let k=norm(b.title);if(!index.has(k))index.set(k,[]);index.get(k).push(b)}
     for(let item of rules){
      let kind=classify(item.text)
      if(kind<0)continue
      for(let m of item.text.matchAll(/[«"“„]([^»«"”]{1,500})[»"”]/g)){
       for(let b of index.get(norm(m[1]))||[]){
        let id=b.row+':'+item.id
        if(!seen.has(id)){seen.add(id);hits.push({item,b,rank:kind===1?2:1,why:'Совпало название в кавычках. Уточните автора и издание.'})}
       }
      }
     }
     postMessage({hits,counts})
    }`
   let url=URL.createObjectURL(new Blob([src],{type:'text/javascript'}))
   running=new Worker(url);URL.revokeObjectURL(url)
   let payload=group.map(({title,author,year,pub,pages},row)=>({row,title,author,year,pub,pages}))
   msg('Проверка по '+rules.length+' пунктам…')
   let data=await new Promise((ok,fail)=>{
    running.onmessage=e=>ok(e.data);running.onerror=()=>fail(Error('Сверка прервана. Повторите проверку.'))
    running.postMessage([payload,rules])
   })
   if(v!==epoch)return
   if(data.counts[0]===rules.length)throw Error('Нет материалов для проверки. Проверьте выбранный список.')
   group.forEach((x,i)=>{
    x.hits=data.hits.filter(h=>h.b.row===i)
    x.checked=true;x.file=list.name;x.n=rules.length
   })
   lock(false);render();msg('Проверено книг — '+group.length+'. Пунктов в файле — '+rules.length+'. Проверьте результаты перед внесением.')
  }catch(e){lock(false);render();msg('Проверка не завершена. '+e.message)}
  finally{running?.terminate();running=null}
 }
 const stamp=()=>new Date().toISOString().replace(/[:T]/g,'-').slice(0,19)
 $('batchReport').onclick=()=>{
  let report=XLSX.utils.book_new(),rows=[['Книга в партии','№ после внесения','Ручной №','Название','Автор','Издательство','Год','Статус','Пункт','Основание отбора','Решение оператора','Список','Всего пунктов','Описание материала']]
  items.forEach((x,i)=>{
   for(let hit of x.hits.length?x.hits:[null]){
    let text=hit?.item.text||''
    do{
     rows.push([i+1,x.saved||'',x.manual||'',x.title,x.author,x.pub,x.year,status(x),hit?.item.id||'',hit?.why||'',x.note,x.checked?x.file:'',x.checked?x.n:'',text.slice(0,31000)])
     text=text.slice(31000)
    }while(text)
   }
  })
  let ws=XLSX.utils.aoa_to_sheet(rows)
  ws['!cols']=[13,15,13,38,27,26,10,28,12,38,36,30,12,100].map(wch=>({wch}))
  ws['!autofilter']={ref:ws['!ref']}
  XLSX.utils.book_append_sheet(report,ws,'Проверка партии')
  download(report,'Проверка_партии_'+stamp()+'.xlsx')
 }
 const readOptions={type:'array',cellFormula:true,cellHTML:false,cellStyles:true,cellNF:true,bookVBA:false}
 const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
 function buildRegister(group,nums){
  if(end+group.length>1048576)throw Error('Превышен размер листа Excel.')
  const target=wb.Sheets[tab],sheet={...target}
  let book={...wb,Sheets:{...wb.Sheets,[tab]:sheet}}
  const ref=XLSX.utils.decode_range(sheet['!ref'])
  ref.e.c=Math.max(ref.e.c,9);ref.e.r=end+group.length-1
  sheet['!ref']=XLSX.utils.encode_range(ref)
  sheet['!rows']=[...(target['!rows']||[])]
  sheet['!cols']=[...(target['!cols']||[])]
  const widths=[12,16,52,34,28,14,21,12,32,21]
  widths.forEach((wch,i)=>{if(!sheet['!cols'][i])sheet['!cols'][i]={wch}})
  if(sheet['!autofilter'])sheet['!autofilter']={ref:sheet['!ref']}
  let dateOrigin=book.Workbook?.WBProps?.date1904?'1904-01-01':'1899-12-30'
  group.forEach((x,i)=>{
   let r=end+i+1
   for(let [c,k] of cols.entries()){
    let v=k==='reg'?nums[i]:x[k]
    if(v==='')continue
    let cell={t:'s',v:String(v)}
    if(['reg','pages','year'].includes(k))cell={t:'n',v:Number(v)}
    if(k==='date'){
     let serial=(Date.parse(v)-Date.parse(dateOrigin))/86400000
     if(dateOrigin==='1899-12-30'&&serial<61)serial--
     cell={t:'n',v:serial,z:'dd.mm.yyyy'}
    }
    sheet['ABCDEFGHIJ'[c]+r]=cell
   }
   sheet['!rows'][r-1]={hpt:30}
  })
  // Retain workbook tabs, column widths, row heights, number formats and dates.
  const archive=fflate.unzipSync(new Uint8Array(XLSX.write(book,{type:'array',bookType:'xlsx',cellStyles:true})))
  for(let path of Object.keys(archive)){
   if(!/^xl\/worksheets\/sheet\d+\.xml$/.test(path))continue
   // SheetJS also emits a nonstandard level attribute next to outlineLevel.
   let xml=fflate.strFromU8(archive[path]).replace(/<col [^>]+>/g,t=>t.replace(/ level="\d+"/g,''))
   archive[path]=fflate.strToU8(xml)
  }
  const styles='xl/styles.xml'
  let xml=fflate.strFromU8(archive[styles])
  xml=xml.replace(/<cellXfs[\s\S]*?<\/cellXfs>/,part=>part.replace(/<xf ([^>]+)\/>/g,'<xf $1 applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>'))
  archive[styles]=fflate.strToU8(xml)
  const raw=fflate.zipSync(archive,{level:4})
  const check=XLSX.read(raw,readOptions)
  for(let name of book.SheetNames){
   const a=book.Sheets[name],b=check.Sheets[name]
   if(!b)throw Error('Не сохранился лист '+name)
   for(let id of Object.keys(a)){
    if(id.startsWith('!')||a[id].t==='z'||a[id].v==null&& !a[id].f)continue
    const x=a[id],y=b[id]
    if(!y||(x.f?x.f!==y.f:x.v!==y.v))throw Error('Не удалось подтвердить значение '+name+' '+id+'. Оригинал не изменён.')
   }
  }
  return {raw,book:check}
 }
 function saveRegister(){saveBinary(receipt.raw,receipt.name,mime)}
 $('redownload').onclick=saveRegister
 $('registerBatch').onclick=async()=>{
  let group=eligible(),nums=assign(group)
  if(get('title'))return msg('Завершите ввод текущей карточки или очистите форму.')
  if(!valid||!group.length||locked||editing||source!==wb||tab!==$('sheet').value)return
  if(new Set(nums).size!==nums.length||nums.some(n=>used.has(n)||n>999999999999999||n<1))return msg('Конфликт номеров. Проверьте партию.')
  let text=group.slice(0,12).map((x,i)=>'№ '+nums[i]+' — '+x.title.slice(0,55)).join('\n')
  if(!confirm('Добавить в конец листа «'+tab+'» и скачать новую копию XLSX? Книг — '+group.length+'.\n'+text+(group.length>12?'\n… ещё '+(group.length-12):'')+'\n\nНе войдут в эту выгрузку — '+(unregistered().length-group.length)+'. Исходный файл останется на месте. Оформление может измениться.'))return
  lock(true);msg('Формирование и проверка копии XLSX…')
  await new Promise(r=>setTimeout(r,70))
  try{
   const output=buildRegister(group,nums)
   const name='Реестр_'+stamp()+'.xlsx'
   saveBinary(output.raw,name,mime)
   receipt={raw:output.raw,name,nums}
   group.forEach((x,i)=>x.saved=nums[i])
   wb=output.book;reset();invalidate();load()
   $('liveName').hidden=false;$('liveName').textContent='В работе обновлённая копия '+name
   $('addedSummary').textContent='Добавлено '+group.length+'. Номера: '+nums.join(', ')+'. Осталось без регистрации: '+unregistered().length+'.'
   $('intakeDone').hidden=false
   lock(false);render();$('intakeDone').scrollIntoView()
  }catch(e){lock(false);render();msg('Не удалось создать копию. '+e.message)}
 }
 $('newLabels').onclick=()=>{
  if(!receipt)return
  exit();invalidate()
  for(let [k,v] of Object.entries({reg:'A',title:'C',author:'D',pub:'E',pages:'F',year:'H',start:'2'}))$(k).value=v
  $('mode').value='numbers';$('numbers').value=receipt.nums.join(', ')
  $('copies').value='1';$('pos').value='1';$('optreg').checked=true;$('opttitle').checked=true
  labelMode(true);$('labels').scrollIntoView()
 }
 $('nextBatch').onclick=()=>{
  if((unregistered().length||get('title'))&&!confirm('Очистить карточки партии, включая отложенные? Скачанные записи останутся в рабочей копии.'))return
  items=[];receipt=null;$('retain').checked=false;clearCard();render();$('entryArea').scrollIntoView()
 }
})()