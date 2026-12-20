$('save').onclick=()=>{
 try{
 const book=XLSX.utils.book_new(),refs=[['Пункт','Дата включения','Текст пункта']],locations=new Map()
 function append(name,rows,widths,filter=true){
  let sheet=XLSX.utils.aoa_to_sheet(rows)
  sheet['!cols']=widths.map(wch=>({wch}))
  if(filter)sheet['!autofilter']={ref:sheet['!ref']}
  XLSX.utils.book_append_sheet(book,sheet,name)
  return sheet
 }
 let summary=[['Сверка фонда',meta.date],['Библиотека',meta.lib],['Лист',meta.sheet],['Список Минюста',meta.list],['Режим',meta.wide?'Расширенный':'Обычный'],['Названий проверено',meta.books],['Из них без автора',meta.missing],['Пунктов в списке',meta.n],['Отнесено к книгам и брошюрам',result.counts[1]],['Прочие печатные материалы',result.counts[2]],['Неопределённый тип',result.counts[3]],['Исключено при отборе',result.counts[0]],['Книг в первую очередь',unique(group(0))],['Всего строк фонда к уточнению с учётом первых',unique(result.hits.filter(h=>h.rank<2))],['Записей без названия',bad.length],['Как читать отчёт','Нажмите на пункт в столбце E, чтобы открыть текст решения.'],['Ограничения','Сходство текста требует проверки экземпляра. Возможны пропуски и ложные совпадения.'],['Минюст РФ','https://minjust.gov.ru/ru/extremist-materials/']]
 let cover=append('Итог',summary,[53,105],false);cover.B18.l={Target:summary.at(-1)[1]}
 for(let {item} of result.hits)if(item&&!locations.has(item.id)){
 locations.set(item.id,refs.length+1)
 let lines=item.text.match(/.{1,1100}/gsu)||['']
 for(let line of lines)refs.push([item.id,item.date,line.trimEnd()])
 }
 for(let [name,subset] of [['Книги',result.hits.filter(x=>x.rank<2)],['Прочая печать',group(2)],['Без названия',bad]]){
 let rows=[['Приоритет','Строка Excel','№ реестра','Название','Пункт Минюста','Автор','Издательство','Год','Страниц','Почему отобрано','Решение сотрудника']]
 for(let {rank,b,item,why} of subset)rows.push([names[rank],b.row,b.reg,b.title,item?.id||'',b.author,b.pub,b.year,b.pages,why,''])
 let sheet=append(name,rows,[22,16,18,40,20,30,24,10,12,54,35])
 subset.forEach(({item},i)=>{if(item)sheet['E'+(i+2)].l={Target:"#'Пункты'!A"+locations.get(item.id),Tooltip:'Открыть пункт '+item.id}})
 }
 append('Пункты',refs,[14,20,135],false)
 download(book,'Сверка_'+new Date().toISOString().slice(0,19).replace(/[:T]/g,'-')+'.xlsx',{compression:true})
 }catch(e){say('Ошибка формирования отчёта. '+e.message,true)}
}
