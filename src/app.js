const $=id=>document.getElementById(id)
let wb,worker,result,meta,bad=[],shown=0,current=[],version=0
const names=['В первую очередь','Уточнить','Прочая печать','Ошибки реестра']
function say(t,error=false){$('status').className=error?'error':'';$('status').textContent=t}
function busy(flag){
 document.querySelectorAll('input, #sheet, #check, #tabPrint, #tabIn').forEach(el=>el.disabled=flag)
 $('stop').hidden=$('progress').hidden=!flag
}
function reset(){result=null;$('result').hidden=true;say('')}
$('library').onchange=async()=>{
 reset();let f=$('library').files[0],v=++version
 wb=null;invalidate();$('liveName').hidden=true;window.intakeLoaded();$('choice').hidden=true
 if(!f)return
 try{
 let data=await f.arrayBuffer();if(v!==version)return
 let book=XLSX.read(data,{type:'array',cellFormula:true,cellHTML:false,cellStyles:true,cellNF:true,bookVBA:false})
 let sheets=book.SheetNames.filter(n=>book.Sheets[n]['!ref'])
 if(!sheets.length)throw Error('Нет заполненных листов')
 $('sheet').replaceChildren(...sheets.map(n=>new Option(n,n)))
 $('sheet').value=sheets.find(n=>n.trim().toLowerCase()==='книги')||sheets[0]
 wb=book;$('choice').hidden=false;invalidate();window.intakeLoaded()
 }catch(e){say('Не удалось прочитать Excel. '+e.message,true)}
}
for(let el of document.querySelectorAll('#list,#sheet,#settings input'))el.onchange=reset
function library(){
 if(!wb)throw Error('Выберите реестр Excel и дождитесь загрузки листа.')
 let sheet=wb.Sheets[$('sheet').value],end=XLSX.utils.decode_range(sheet['!ref']).e.r+1,start=+$('start').value
 if(!Number.isInteger(start)||start<1||start>end)throw Error('Проверьте первую строку данных.')
 let cols=['reg','title','author','pub','pages','year'].map(k=>[k,$(k).value.trim().toUpperCase()])
 if(!cols[1][1]||cols.some(([,c])=>c&&!/^[A-Z]{1,3}$/.test(c)))throw Error('Укажите буквы столбцов латиницей. Название обязательно.')
 let books=[];bad=[]
 for(let row=start;row<=end;row++){
  let b={row}
  for(let [k,c] of cols)b[k]=c?String(XLSX.utils.format_cell(sheet[c+row])||'').trim():''
  if(!cols.some(([k])=>b[k]))continue
  if(!b.title||!/[\p{L}\d]/u.test(b.title))bad.push({b,rank:3,why:'Нет названия в выбранном столбце'})
  else books.push(b)
 }
 if(!books.length)throw Error('Нет названий. Проверьте лист и столбцы.')
 return books
}
function csv(text){
 let header=text.split(/\r?\n/)[0],sep=[';','\t',','].sort((a,b)=>header.split(b).length-header.split(a).length)[0]
 let rows=[],r=[],field='',quoted=false
 for(let i=0;i<=text.length;i++){
  let c=text[i]??'\n'
  if(c==='"'&&(quoted||!field)){
   if(quoted&&text[i+1]==='"'){field+='"';i++}else quoted=!quoted
  }else if(!quoted&&(c===sep||c==='\n'||c==='\r')){
   r.push(field.trim());field=''
   if(c!==sep){if(r.some(Boolean))rows.push(r);r=[]}
  }else field+=c
 }
 if(quoted)throw Error('Незакрытая кавычка в CSV.')
 return rows
}
function docx(bytes){
 const files=fflate.unzipSync(bytes,{filter:f=>f.name==='word/document.xml'&&f.originalSize<50000000})
 if(!files['word/document.xml'])throw Error('Файл Word повреждён или слишком велик.')
 const doc=new DOMParser().parseFromString(new TextDecoder().decode(files['word/document.xml']),'application/xml')
 if(doc.querySelector('parsererror'))throw Error('Ошибка XML в Word.')
 const all=(e,n)=>Array.from(e.getElementsByTagNameNS('*',n)),content=e=>all(e,'t').map(x=>x.textContent).join('').trim()
 let rows=[],unread=0
 for(let el of all(doc,'body')[0].children){
  if(el.localName==='tbl'){
   for(let tr of all(el,'tr')){
    let a=all(tr,'tc').map(content)
    if(/^\d+[.)]?$/.test(a[0]))rows.push(a)
    else if(a.some(Boolean)&&!/материал|номер|№/i.test(a.join(' ')))unread++
   }
  }else if(el.localName==='p'){
   let t=content(el),m=t.match(/^(\d{1,7})[.)]?\s+(.+)/)
   if(m)rows.push([m[1],m[2]])
   else if(t&&all(el,'numPr').length)unread++
   else if(t&&rows.length)rows.at(-1)[1]+='\n'+t
  }
 }
 if(unread)throw Error('Word содержит строки без явных номеров. Используйте CSV Минюста.')
 return rows
}
async function materials(f){
 let bytes=new Uint8Array(await f.arrayBuffer()),rows
 if(/\.docx$/i.test(f.name))rows=docx(bytes)
 else{
 let text
 try{text=new TextDecoder('utf-8',{fatal:true}).decode(bytes)}catch{text=new TextDecoder('windows-1251').decode(bytes)}
 rows=csv(text)
 if(rows.length&&/материал|номер|^#|^№/i.test(rows[0].join(' '))&&!/^\d/.test(rows[0][0]))rows.shift()
 }
 if(!rows.length)throw Error('Не найдены нумерованные пункты. Используйте CSV Минюста.')
 const seen=new Set()
 return rows.map(([n,t,d],i)=>{
 let id=String(n).replace(/[.)]$/,'')
 if(!/^\d+$/.test(id)||!t||seen.has(id))throw Error('Проверьте номер и текст записи '+(i+1)+' в списке. Рекомендуется CSV с разделителем «точка с запятой».')
 seen.add(id);return {id,text:t.replace(/\r\n?/g,'\n'),date:d||''}
 })
}
$('stop').onclick=()=>{version++;worker?.terminate();busy(false);say('Проверка остановлена.')}
$('check').onclick=async()=>{
 reset();let v=++version
 try{
 let f=$('list').files[0],books=library()
 if(!f)throw Error('Выберите список Минюста.')
 busy(true);$('progress').value=0;say('Читаю список Минюста…')
 let items=await materials(f);if(v!==version)return
 meta={lib:$('liveName').hidden?$('library').files[0].name:$('liveName').textContent,list:f.name,sheet:$('sheet').value,books:books.length,missing:books.filter(b=>!b.author).length,n:items.length,wide:$('wide').checked,date:new Date().toLocaleString('ru-RU')}
 let code=$('engine').textContent+'\nonmessage=e=>postMessage(run(...e.data,p=>postMessage(p)))'
 let url=URL.createObjectURL(new Blob([code],{type:'text/javascript'}))
 worker=new Worker(url);URL.revokeObjectURL(url)
 worker.onerror=e=>{busy(false);say('Ошибка сверки. '+e.message,true);worker.terminate()}
 worker.onmessage=({data})=>{
 if(v!==version)return
 if(typeof data==='number'){$('progress').value=data*100;say('Проверяю '+books.length+' названий по '+items.length+' пунктам. Выполнено '+Math.floor(data*100)+' %');return}
 worker.terminate();busy(false);result=data;result.hits.push(...bad);show()
 }
 worker.postMessage([books,items,meta.wide])
 }catch(e){busy(false);say(e.message,true)}
}
function group(n){return result.hits.filter(h=>h.rank===n)}
function unique(h){return new Set(h.map(x=>x.b.row)).size}
function show(){
 say('Сверка завершена. Проверено названий — '+meta.books+', пунктов — '+meta.n+'.')
 $('total').textContent='Книг для первоочередной проверки — '+unique(group(0))+'. Всего строк к сверке — '+unique(result.hits.filter(x=>x.rank<2))+'.'
 $('note').textContent='Без названия — '+bad.length+', без автора среди проверенных — '+meta.missing+'. В скобках указано количество пар «строка и пункт». Прочая печать показана отдельно.'
 $('filter').replaceChildren(...names.map((n,i)=>new Option(n+' ('+group(i).length+')',i)))
 $('filter').value=String(result.hits[0]?.rank??0)
 $('result').hidden=false;$('filter').onchange()
}
function element(tag,text){let el=document.createElement(tag);el.textContent=text;return el}
$('filter').onchange=()=>{current=group(+$('filter').value);shown=0;$('cards').replaceChildren();more()}
function more(){
 if(!current.length)$('cards').append(element('p','В этой группе записей нет.'))
 for(let {b,item,rank,why} of current.slice(shown,shown+30)){
 let a=document.createElement('article');a.className='r'+rank
 a.append(element('div','Строка '+b.row+'　 /　 № реестра '+(b.reg||'—')+(item?'　 /　 Пункт '+item.id:'')),element('h2',b.title||'Название не указано'),element('p',[b.author,b.pub,b.year,b.pages&&b.pages+' с.'].filter(Boolean).join(' · ')),element('div',why))
 if(item){let d=document.createElement('details');d.append(element('summary','Текст пункта '+item.id),document.createTextNode(item.text));a.append(d)}
 $('cards').append(a)
 }
 shown+=30;$('next').hidden=shown>=current.length
}
$('next').onclick=more
