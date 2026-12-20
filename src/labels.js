const spec={reg:['Номер',14,true],extra:['Код из B',9,true],author:['Автор',10,true],title:['Название',10,true],pub:['Издательство',8,false],year:['Год',8,false],recipient:['ФИО осуждённого (I)',8,true]}
const clean=s=>String(s??'').replace(/[\x00-\x20\s]+/g,' ').trim()
let allRows=[],picked=new Set(),accepted=new Set(),changes=new Map(),layouts=new Map(),byNum=new Map(),filtered=[],limit=100,printing=false
let job=null,ready=false
const optsNow=()=>Object.fromEntries([...Object.keys(spec),'border','rule'].map(k=>[k,$('opt'+k)?.checked??$(k).checked]))
for(let [k,[caption]] of Object.entries(spec)){
 let l=element('label',''),a=element('input','')
 a.type='checkbox';a.autocomplete='off';a.checked=k!=='extra'&&k!=='recipient';a.id='opt'+k
 l.append(a,' '+caption);$('fields').append(l)
 let edit=element('label',caption),input=document.createElement('input');input.autocomplete='off';input.id='edit'+k;edit.append(input);$('editFields').append(edit)
}
for(let i=1;i<=24;i++)$('pos').add(new Option(i,i))
function labelMode(flag){
 printing=flag
 document.body.classList.toggle('printing',flag)
 $('tabPrint').classList.toggle('active',flag);$('tabCheck').classList.toggle('active',!flag)
 $('heading').textContent=flag?'Печать бирок':'Проверка библиотечного реестра'
 if(flag)refresh()
}
$('tabCheck').onclick=()=>labelMode(false)
$('tabPrint').onclick=()=>labelMode(true)
function invalidate(){
 $('optrecipient').checked=false
 $('editrecipient').value=''
 $('paper').replaceChildren()
 allRows=[];picked.clear();accepted.clear();changes.clear();layouts.clear();byNum.clear();$('proof').hidden=true
 refresh()
}
function readRows(){
 let ws=wb.Sheets[$('sheet').value],cols=Object.keys(spec).map(k=>[k,k==='extra'?'B':k==='recipient'?'I':$(k).value.trim().toUpperCase()])
 if(cols.some(([,c])=>c&&!/^[A-Z]{1,3}$/.test(c)))throw Error('Используйте латинские буквы столбцов.')
 let start=+$('start').value,end=XLSX.utils.decode_range(ws['!ref']).e.r+1
 if(!Number.isInteger(start)||start<1||start>end)throw Error('Проверьте первую строку данных.')
 for(let row=start;row<=end;row++){
  let b={row}
  for(let [k,c] of cols)b[k]=c?clean(XLSX.utils.format_cell(ws[c+row])):''
  if(!cols.some(([k])=>k!=='recipient'&&b[k]))continue
  b.key=/^\d+$/.test(b.reg)?String(+b.reg):b.reg.toLowerCase()
  b.search=searchKey(b.reg+' '+b.author+' '+b.title)
  allRows.push(b)
  if(!byNum.has(b.key))byNum.set(b.key,[])
  byNum.get(b.key).push(b)
 }
}
function searchKey(s){return clean(s).toLowerCase().replaceAll('ё','е')}
function requested(){
 let input=$('mode').value==='range'?$('fromN').value+'-'+$('toN').value:$('numbers').value
 let ids=new Set()
 for(let part of input.split(/[,;\n]/)){
  let m=part.trim().match(/^(\d+)(?:\s*[-–—]\s*(\d+))?$/)
  if(!m)throw Error('Укажите номера через запятую или диапазон, например 12, 15–20.')
  let a=+m[1],b=+(m[2]??m[1])
  if(a>b||!Number.isSafeInteger(b)||b-a>100000||ids.size>100000)throw Error('Проверьте границы диапазона. Для всего реестра выберите «Все книги».')
  for(let i=a;i<=b;i++)ids.add(String(i))
 }
 let missing=[...ids].filter(id=>!byNum.has(id))
 if(missing.length)$('missing').textContent='Не найдены ('+missing.length+'). Будут пропущены номера '+missing.slice(0,60).join(', ')+(missing.length>60?' …':'')
 return ids
}
function rowChoice(b,set,manual){
 let l=element('label',''),box=document.createElement('input')
 box.type='checkbox';box.checked=set.has(b.row)
 box.onchange=()=>{box.checked?set.add(b.row):set.delete(b.row);refresh(false)}
 l.append(box,' № '+(b.reg||'—')+' · строка '+b.row+' · '+(b.title||'Без названия')+' · '+b.author+(manual&&byNum.get(b.key).length>1?' (номер повторяется)':''))
 return l
}
function manualRows(){
 let terms=searchKey($('findBook').value).split(' ')
 filtered=allRows.filter(b=>terms.every(w=>b.search.includes(w)))
 $('manualRows').replaceChildren(...filtered.slice(0,limit).map(b=>rowChoice(b,picked,true)))
 $('found').textContent='Найдено '+filtered.length+' из '+allRows.length
 $('moreBooks').hidden=filtered.length<=limit
}
function editRow(b){
 let values=changes.get(b.row)||b
 $('editrecipient').parentElement.hidden=!$('optrecipient').checked
 const fill=x=>Object.keys(spec).forEach(k=>$('edit'+k).value=k==='recipient'&&!$('optrecipient').checked?'':x[k])
 fill(values);$('editTitle').textContent='Бирка для строки '+b.row
 $('undoEdit').onclick=()=>fill(b)
 $('cancelEdit').onclick=()=>$('edit').close()
 $('editForm').onsubmit=e=>{
  e.preventDefault()
  changes.set(b.row,Object.fromEntries(Object.keys(spec).map(k=>[k,k==='recipient'&&!$('optrecipient').checked?values[k]:clean($('edit'+k).value)])))
  layouts.delete(b.row);$('edit').close();refresh(false)
 }
 $('edit').showModal()
}
function refresh(relist=true){
 if(!printing)return
 $('personal').hidden=true
 if(!$('optrecipient').checked&&$('proof').hidden)$('paper').replaceChildren()
 let mode=$('mode').value
 for(let id of ['range','numbers','manual'])$(id).hidden=id!==mode
 job=null;$('duplicates').hidden=true
 $('manualRows').hidden=!wb
 for(let k of ['issues','counts','missing','fixes','labelInfo'])$(k).textContent=''
 for(let k of ['word','pdf','preview'])$(k).disabled=true
 try{
  if(!wb)throw Error('Сначала выберите библиотечный реестр Excel.')
  if(!ready)throw Error('Загрузка шрифта…')
  if(!allRows.length)readRows()
  if(mode==='manual'&&relist)manualRows()
  let ids=['range','numbers'].includes(mode)?requested():null
  let rows=allRows.filter(b=>ids?ids.has(b.key):mode==='all'||picked.has(b.row))
  let repeated=rows.filter(b=>byNum.get(b.key).length>1&&b.key)
  if(mode!=='manual'&&repeated.length){
   $('duplicates').hidden=false
   if(relist)$('dups').replaceChildren(...repeated.map(b=>rowChoice(b,accepted,false)))
   $('takeDups').onclick=()=>{repeated.forEach(b=>accepted.add(b.row));refresh()}
   rows=rows.filter(b=>!b.key||byNum.get(b.key).length===1||accepted.has(b.row))
  }
  let copies=+$('copies').value,offset=+$('pos').value-1
  if(!Number.isInteger(copies)||copies<1||copies>999)throw Error('Укажите от 1 до 999 копий.')
  let count=rows.length*copies,opts=optsNow()
  $('counts').textContent='Книг '+rows.length+'  ·  Бирок '+count+'  ·  Листов '+(count?Math.ceil((count+offset)/24):0)
  if(!count)throw Error('Выберите хотя бы одну запись.')
  if(count>15000)throw Error('Разделите печать на части до 15 000 бирок за один раз.')
  if(!Object.keys(spec).some(k=>opts[k]))throw Error('Отметьте хотя бы одно поле бирки.')
  let list=Array(offset).fill(null),issues=[],signature=JSON.stringify(opts)
  for(let b of rows){
   let data=changes.get(b.row)||b,entry=layouts.get(b.row)
   if(!entry||entry.signature!==signature){
    let design=layout(data,opts)
    let error=opts.title&&!data.title?'Нет названия':opts.reg&&!data.reg?'Нет номера':!design?'Текст не помещается':!design.lines.length?'Пустая бирка':''
    entry={b,signature,error,...design};layouts.set(b.row,entry)
   }
   if(entry.error)issues.push(entry)
   for(let n=0;n<copies;n++)list.push(entry)
  }
  let omitted=mode==='manual'?0:repeated.filter(b=>!accepted.has(b.row)).length
  if(omitted)$('labelInfo').textContent='Не отмечено строк с повторяющимся номером: '+omitted+'. Они не попадут в файл.'
  if(opts.recipient){
   const hasName=rows.filter(b=>(changes.get(b.row)||b).recipient).length
   $('personal').hidden=false
   $('personal').textContent='Печать персональных данных включена. ФИО на бирках: '+hasName*copies+' из '+count+'. Пустые значения пропускаются. Проверьте столбец I и получателей перед печатью.'
  }
  if(issues.length){
   $('issues').textContent='Исправьте записи перед печатью ('+issues.length+'). Можно также изменить выбор книг.'
   for(let {b,error} of issues){
    let button=element('button','Исправить'),line=element('div','')
    button.className='light';button.onclick=()=>editRow(b)
    line.append(button,error+' · строка '+b.row+' · № '+b.reg+' · '+b.title);$('fixes').append(line)
   }
  }
  job={list,opts,omitted,name:'Бирки_'+(mode==='range'?$('fromN').value+'-'+$('toN').value:rows.length+'-книг')}
  $('preview').disabled=false
  $('pdf').disabled=$('word').disabled=!!issues.length
  if(!$('proof').hidden)showPage()
 }catch(e){$('issues').textContent=e.message;$('proof').hidden=true}
}
function showPage(n=+$('pageNo').value){
 let {list,opts}=job,max=Math.ceil(list.length/24)
 n=Math.max(1,Math.min(Math.trunc(n)||1,max));$('pageNo').value=n;$('of').textContent='из '+max
 $('prev').disabled=n===1;$('forward').disabled=n===max
 let paper=$('paper');paper.replaceChildren();paper.classList.toggle('lined',opts.border)
 for(let i=0;i<24;i++){
  let item=list[(n-1)*24+i]
  if(!item){let blank=element('div','');blank.className='blank';paper.append(blank);continue}
  let card=element('button','');card.onclick=()=>editRow(item.b);card.title='Изменить строку '+item.b.row
  card.style.fontFamily='LabelSans'
  if(item.error){card.textContent='Исправить\nстроку '+item.b.row;card.style.color='brown'}
  else for(let l of item.lines){
   let span=element('span',l.str)
   span.style.cssText='font-size:'+l.size+'pt;font-weight:'+(l.bold?700:400)+';line-height:'+l.lead+'pt;margin-top:'+l.gap+'pt;'+(l.rule?'box-shadow:0 1px black':'')
   card.append(span)
  }
  paper.append(card)
 }
}
$('preview').onclick=()=>{$('proof').hidden=false;showPage(1);$('proof').scrollIntoView()}
$('pageNo').onchange=()=>showPage()
$('prev').onclick=()=>showPage(+$('pageNo').value-1)
$('forward').onclick=()=>showPage(+$('pageNo').value+1)
$('findBook').oninput=()=>{limit=100;manualRows()}
$('moreBooks').onclick=()=>{limit+=100;manualRows()}
$('take').onclick=()=>{filtered.forEach(b=>picked.add(b.row));refresh()}
$('clearPick').onclick=()=>{picked.clear();refresh()}
for(let id of ['mode','numbers','fromN','toN','copies','pos','rule','border',...Object.keys(spec).map(k=>'opt'+k)]){
 $(id).oninput=()=>{if(['mode','numbers','fromN','toN'].includes(id))accepted.clear();refresh()}
}
for(let el of document.querySelectorAll('#settings input:not(#wide),#sheet'))el.addEventListener('change',invalidate)
for(let id of ['word','pdf'])$(id).onclick=async()=>{
 let task=job
 if(task.omitted&&!confirm('Пропустить неотмеченные строки с повторяющимися номерами ('+task.omitted+') и продолжить выгрузку?'))return
 $('labelInfo').textContent='Подготовка файла…'
 $('word').disabled=$('pdf').disabled=true
 await new Promise(r=>setTimeout(r,60))
 if(job!==task)return
 try{
  ;(id==='pdf'?makePDF:makeWord)(task.list,task.opts,task.name)
  $('labelInfo').textContent='Файл подготовлен. Проверьте папку загрузок.'
 }catch(e){$('labelInfo').textContent='Не удалось сохранить. '+e.message}
 $('word').disabled=$('pdf').disabled=false
}
fontsReady.then(()=>{ready=true;refresh()}).catch(()=>{$('issues').textContent='Не удалось загрузить шрифт. Откройте программу в Edge или Chrome.'})
