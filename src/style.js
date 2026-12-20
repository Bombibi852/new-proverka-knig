// Add presentation to the generated XLSX without copying formatting or macros from inputs.
function download(book,name){
 const zip=fflate.unzipSync(new Uint8Array(XLSX.write(book,{type:'array',bookType:'xlsx'})))
 const xml=path=>fflate.strFromU8(zip[path])
 const put=(path,s)=>zip[path]=fflate.strToU8(s)
 let styles='xl/styles.xml',colors=['16455D','FFE0C2','FFF1C9','DEF0F2','EFF5F7']
 const fmt=(font,fill)=>'<xf numFmtId="0" fontId="'+font+'" fillId="'+fill+'" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>'
 put(styles,xml(styles).replace('<fonts count="1">','<fonts count="3">').replace('</fonts>','<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><u/><sz val="12"/><color rgb="FF005B9A"/><name val="Calibri"/></font></fonts>').replace('<fills count="2">','<fills count="7">').replace('</fills>',colors.map(c=>'<fill><patternFill patternType="solid"><fgColor rgb="FF'+c+'"/><bgColor indexed="64"/></patternFill></fill>').join('')+'</fills>').replace(/<cellXfs[\s\S]*?<\/cellXfs>/,'<cellXfs count="7">'+fmt(0,0)+fmt(1,2)+fmt(0,3)+fmt(0,4)+fmt(0,5)+fmt(0,6)+fmt(2,0)+'</cellXfs>'))
 book.SheetNames.forEach((n,i)=>{
 let path='xl/worksheets/sheet'+(i+1)+'.xml',ws=book.Sheets[n]
 put(path,xml(path).replace('<sheetView workbookViewId="0"/>','<sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView>').replace(/<c r="([A-Z]+)(\d+)"/g,(m,col,row)=>{
 let style=+row===1?1:ws[col+row]?.l?6:col==='A'&&i>0&&i<4?(i===1?(ws[col+row]?.v===names[0]?2:3):4):row%2?5:0
 return m+' s="'+style+'"'
 }))
 })
 const link=document.createElement('a')
 link.href=URL.createObjectURL(new Blob([fflate.zipSync(zip,{level:4})],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}))
 link.download=name;link.click();setTimeout(()=>URL.revokeObjectURL(link.href),60000)
}