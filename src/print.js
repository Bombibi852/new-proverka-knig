// One layout in points for the browser, PDF and Word.
const fontData=FONT_DATA
const ctx=document.createElement('canvas').getContext('2d')
const fontsReady=Promise.all(fontData.map(async(data,i)=>{
 const face=new FontFace('LabelSans',Uint8Array.from(atob(data),c=>c.charCodeAt(0)),{weight:i?'700':'400'})
 document.fonts.add(await face.load())
}))
const mm=72/25.4,side=45*mm
function layout(b,opts){
 const fields=Object.keys(spec).filter(k=>opts[k]&&b[k]).map(k=>[k,(k==='reg'?'№ ':'')+b[k]+(k==='year'&&/^\d{4}$/.test(b[k])?' г.':'')])
 for(let shrink=0;shrink<=8;shrink++){
  let lines=[],height=0,overflow=false
  for(let [k,value] of fields){
   let [name,base,bold]=spec[k],size=Math.max(6,base-shrink*.5),lead=Math.ceil(size*1.2*2)/2
   ctx.font=(bold?'bold ':'')+size+'px LabelSans'
   const fits=s=>ctx.measureText(s).width<=111
   let group=[],line=''
   for(let word of value.split(' ')){
    if(line&&!fits(line+' '+word)){group.push(line);line=''}
    if(!fits(word)){
     for(let ch of word){if(!fits(line+ch)){group.push(line);line=''}line+=ch}
    }else line+=(line?' ':'')+word
   }
   if(line)group.push(line)
   group.forEach((str,i)=>{
    let gap=lines.length&&!i?(lines.at(-1).rule?4:1.5):0
    height+=gap+lead
    lines.push({str,size,bold,lead,gap,rule:k==='reg'&&opts.rule&&i===group.length-1})
   })
   if(height>115){overflow=true;break}
  }
  if(!overflow)return {lines,height}
 }
 return null
}
function saveBinary(bytes,name,mime){
 const link=document.createElement('a')
 link.href=URL.createObjectURL(new Blob([bytes],{type:mime}))
 link.download=name;link.click();setTimeout(()=>URL.revokeObjectURL(link.href),60000)
}
function makePDF(list,opts,name){
 const pdf=new window.jspdf.jsPDF({unit:'pt',format:'a4',compress:true,putOnlyUsedFonts:true,precision:4})
 fontData.forEach((data,i)=>{
  let file='Label'+i+'.ttf'
  pdf.addFileToVFS(file,data);pdf.addFont(file,'Label',i?'bold':'normal')
 })
 pdf.setLineWidth(.45)
 let unsupported=new Set()
 list.forEach((item,index)=>{
  if(index&&index%24===0)pdf.addPage()
  if(!item)return
  const x=15*mm+(index%4)*side,y=13.5*mm+(Math.floor(index/4)%6)*side
  if(opts.border)pdf.rect(x,y,side,side)
  let top=y+(side-item.height)/2
  for(let l of item.lines){
   top+=l.gap
   pdf.setFont('Label',l.bold?'bold':'normal');pdf.setFontSize(l.size)
   let font=pdf.getFont().metadata
   for(let c of l.str)if(!font.characterToGlyph(c.codePointAt(0))||c.length>1)unsupported.add(c)
   pdf.text(l.str,x+side/2,top+l.lead*.5+l.size*.34,{align:'center'})
   top+=l.lead
   if(l.rule)pdf.line(x+6,top+1,x+side-6,top+1)
  }
 })
 if(unsupported.size)throw Error('Шрифт PDF не поддерживает символы '+[...unsupported].join(' ')+'. Исправьте их или скачайте Word.')
 saveBinary(pdf.output('arraybuffer'),name+'.pdf','application/pdf')
}
function makeWord(list,opts,name){
 const esc=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
 const ns='http://schemas.openxmlformats.org/',w=ns+'wordprocessingml/2006/main'
 const border=['top','left','bottom','right'].map(k=>'<w:'+k+' w:val="single" w:sz="4" w:color="000000"/>').join('')
 const cell=(item)=>{
  let inner=item?item.lines.map(l=>'<w:p><w:pPr><w:widowControl w:val="0"/>'+
    (l.rule?'<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1"/></w:pBdr>':'')+
    '<w:snapToGrid w:val="0"/><w:spacing w:before="'+l.gap*20+'" w:after="0" w:line="'+l.lead*20+'" w:lineRule="exact"/><w:jc w:val="center"/><w:rPr><w:sz w:val="'+l.size*2+'"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>'+
    (l.bold?'<w:b/>':'')+'<w:sz w:val="'+l.size*2+'"/></w:rPr><w:t>'+esc(l.str)+'</w:t></w:r></w:p>').join(''):'<w:p/>'
  return '<w:tc><w:tcPr><w:tcW w:w="2551" w:type="dxa"/>'+(item&&opts.border?'<w:tcBorders>'+border+'</w:tcBorders>':'')+'<w:vAlign w:val="center"/></w:tcPr>'+inner+'</w:tc>'
 }
 let parts=['<w:document xmlns:w="'+w+'"><w:body><w:tbl><w:tblPr><w:tblW w:w="10204" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="85" w:type="dxa"/><w:right w:w="85" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>'+'<w:gridCol w:w="2551"/>'.repeat(4)+'</w:tblGrid>']
 for(let i=0;i<list.length;i+=4){
  parts.push('<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="2551" w:hRule="exact"/></w:trPr>')
  for(let j=0;j<4;j++)parts.push(cell(list[i+j]))
  parts.push('</w:tr>')
 }
 parts.push('</w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="765" w:bottom="705" w:left="850" w:right="850" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>')
 const bytes=fflate.strToU8
 saveBinary(fflate.zipSync({
 '[Content_Types].xml':bytes('<Types xmlns="'+ns+'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
 '_rels/.rels':bytes('<Relationships xmlns="'+ns+'package/2006/relationships"><Relationship Id="rId1" Type="'+ns+'officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
 'word/document.xml':bytes(parts.join(''))},{level:4}),name+'.docx','application/vnd.openxmlformats-officedocument.wordprocessingml.document')
}