const norm=s=>String(s??'').normalize('NFKC').toLowerCase().replace(/ё/g,'е')
.replace(/[a-zа-я]+/g,w=>/[а-я]/.test(w)?w.replace(/[acekopxybtmh]/g,c=>'асекорхуВтмн'['acekopxybtmh'.indexOf(c)].toLowerCase()):w)
.replace(/гос-ва/g,'государства').replace(/собр\.?\s*соч\./g,'собрание сочинений').replace(/[^а-яa-z0-9]+/g,' ').trim()
.replace(/\b0+(\d+)/g,'$1').replace(/(^| )сорок(?= |$)/g,'$140').replace(/(^| )т (?=\d)/g,'$1том ')
function dist(a,b){
 if(a===b)return 0
 let prev=Array.from({length:b.length+1},(_,i)=>i),older
 for(let i=1;i<=a.length;i++){
  let row=[i]
  for(let j=1;j<=b.length;j++){
   let d=Math.min(prev[j]+1,row[j-1]+1,prev[j-1]+(a[i-1]!==b[j-1]))
   if(i>1&&j>1&&a[i-1]===b[j-2]&&a[i-2]===b[j-1])d=Math.min(d,older[j-2]+1)
   row.push(d)
  }
  older=prev;prev=row
 }
 return prev[b.length]
}
function similar(a,b){
 if(a===b)return true
 let n=Math.min(a.length,b.length)
 if(n<4||n>70||Math.abs(a.length-b.length)>2)return false
 return dist(a,b)<=(n>=7?2:1)
}
const ignore=new Set('книга книги издание часть том сборник автор шейх имам аллах ибн бин аль абдуллах мухаммад собрание сочинений избранное'.split(' '))
const keys=s=>[...new Set(s.split(' ').filter(x=>x.length>2&&!ignore.has(x)))]
function grams(s){
 let g=new Set()
 for(let i=2;i<s.length;i++)g.add(s.slice(i-2,i+1))
 return g
}
function classify(t){
 if(/исключ[её]н.{0,15}из (федерального )?списка/i.test(t)&&t.length<180)return -1
 if(/^(электронная версия|видеозапись|аудиозапись|изображение|размещенные .{0,45}материалы в форме изображений)/i.test(t))return -1
 if(/книг[аиуые]|брошюр|монограф|учебник|издательств|печатное издание|сборник|пособие|isbn/i.test(t)&&!/^.{0,22}(изображен|фотограф)/i.test(t))return 0
 if(/листовк|газет|журнал|стать[яиую]|плакат/i.test(t))return 1
 if(/видео|аудио|музыкальн|песн|графическ|изображен|фотогра|интернет|ролик|вконтакт|веб.сайт|композиц|звукозап|кинофильм|социальной сети/i.test(t))return -1
 return 2
}
function run(books,items,wide=false,progress=()=>{}){
 let index=new Map(),hits=[],counts=[0,0,0,0]
 let records=books.map((b,i)=>{
  let t=norm(b.title),words=keys(t),g=grams(t.replaceAll(' ',''))
  for(let x of g){if(!index.has(x))index.set(x,[]);index.get(x).push(i)}
  return {b,t,words,g,authors:keys(norm(b.author)).filter(x=>x.length>=4)}
 })
 let scores=new Uint16Array(books.length)
 for(let j=0;j<items.length;j++){
  if(j%80===0)progress(j/items.length)
  let item=items[j],kind=classify(item.text)
  counts[kind+1]++
  if(kind<0)continue
  let raw=item.text.split(/\(\s*(?:решени|определени|приговор|апелляцион)/i)[0],s=norm(raw),flat=s.replaceAll(' ','')
  let tokens=[...new Set(s.split(' '))],quotes=[...raw.matchAll(/[«"“„]([^»«"”]{3,200})[»"”]/g)].map(m=>norm(m[1]))
  scores.fill(0)
  const cache=new Map();function exists(w){if(!cache.has(w))cache.set(w,tokens.includes(w)||tokens.some(x=>similar(w,x)));return cache.get(w)}
  for(let x of grams(flat))for(let i of index.get(x)||[])scores[i]++
  for(let i=0;i<books.length;i++){
   let {b,t,words,g,authors}=records[i]
   if(!scores[i]||scores[i]<g.size*(wide?.27:.39)&&!(scores[i]>=7&&quotes.some(x=>x.length>=10&&t.startsWith(x+' '))))continue
   let full=(' '+s+' ').includes(' '+t+' '),exact=quotes.includes(t)
   let joined=t.replaceAll(' ','')
   let compact=joined.length>=10&&flat.includes(joined)
   if(!full&&!compact&&joined.length<7&&!authors.length)continue
   if(!wide&&words.length<=1&&!full&&!compact&&joined.length<8)continue
   if(!wide&&joined.length<9&&!quotes.some(x=>(' '+x+' ').includes(' '+t+' '))&&!authors.some(x=>tokens.includes(x)))continue
   let matched=words.filter(w=>exists(w))
   let cover=matched.length/Math.max(1,words.length)
   if(!wide&&!full&&!compact&&cover<.45&&scores[i]<g.size*.65&&matched.length<2&&!quotes.some(x=>x.length>=10&&t.includes(x)))continue
   let au=authors.filter(a=>exists(a))
   let author=au.length>0
   let pub=keys(norm(b.pub)).some(w=>w.length>3&&exists(w))
   let pages=+b.pages>10&&new RegExp('(^| )'+b.pages+' ?(с|стр|страниц|лист)').test(s),year=+b.year>1500&&tokens.includes(String(b.year))
   let q=quotes.find(x=>x.length>=10&&(' '+t+' ').includes(' '+x+' '))
   let near=quotes.find(x=>x.length>=7&&joined.length<=110&&Math.abs(x.replaceAll(' ','').length-joined.length)<=3&&dist(joined,x.replaceAll(' ',''))<=Math.max(1,Math.floor(joined.length*.15)))
   let anchor=(t.includes('ибн ')&&matched.length>=2&&t.includes('том '))||author||pub||pages&&year
   let distinctive=matched.some(x=>x.length>=5)
   let short=words.length<2&&joined.length<14
   if(!(exact||compact||full||q||near||cover>=.72&&distinctive||anchor&&cover>=.48&&distinctive||wide&&cover>=.6&&matched.length>=2))continue
   if(short&&!anchor&&!((exact||near)&&(!b.author||wide))&&!(full&&t.includes(' ')&&joined.length>=10)&&!(q&&q.includes(' ')))continue
   if(!words.length&&!exact&&!anchor)continue
   if(!anchor&&!exact&&!full&&!compact&&!near&&!q&&(matched.length<2||scores[i]<g.size*(wide?.44:.57)))continue
   if(kind===1&&!anchor&&!exact&&!(full&&joined.length>=14))continue
   let close=exact||compact||full||near||q
   let volume=t.match(/том (\d+)/)?.[1]
   let related=(author||t.includes('ибн ')&&matched.length>=2)&&volume&&s.includes('том '+volume)&&/толкован|коммент|тафсир/.test(t)&&/толкован|коммент|тафсир/.test(s)
   let local=quotes.some(x=>matched.length>=2&&matched.every(w=>x.split(' ').some(y=>similar(w,y))))
   if(!wide&&!related){
    if(joined.length<9&&(!author||!quotes.some(x=>(' '+x+' ').includes(' '+t+' ')))&&!(!b.author&&exact&&joined.length>=7))continue
    if(!close&&!(local&&cover>=.65&&scores[i]>=g.size*.53)&&!(author&&matched.some(x=>x.length>=7)&&authors.some(x=>tokens.includes(x))&&t.length>=15&&cover>=.5&&quotes.some(x=>x.includes(matched[0]))))continue
    if(q&&!near&&!full&&!exact&&!compact&&!q.includes(' ')&&!anchor)continue
    if(!anchor&&!near&&!exact&&!full&&!compact&&!q&&matched.length<2)continue
    if(full&&!exact&&!anchor&&words.length<2&&joined.length<13)continue
   }
   let high=kind===0&&((full||compact||near)&&joined.length>=15&&words.length>=2&&(author||pub||!b.author||exact)||author&&(exact||near||full&&joined.length>=9)||pub&&year&&q&&matched.length>=2)
   let why=[exact?'Название совпало в кавычках':full?'Название входит в текст пункта':compact?'Совпало без пробелов':near?'Близкое название «'+near+'»':q?'В названии есть «'+q+'»':'Близкие слова: '+matched.join(', ')]
   if(author)why.push('имя или фамилия: '+au.join(', '))
   if(pub)why.push('похожее издательство')
   if(year)why.push('есть год '+b.year)
   if(pages)why.push('есть число '+b.pages)
   if(!b.author)why.push('нет автора в реестре')
   if(kind===2)why.push('вид материала не определён')
   hits.push({b,item,rank:kind===1?2:high?0:1,why:why.join('. ')})
  }
 }
 return {hits:hits.sort((a,b)=>a.rank-b.rank||a.b.row-b.b.row),counts}
}
