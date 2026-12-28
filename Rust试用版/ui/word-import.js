'use strict'

// Resolve OOXML by local name, including documents with localized style IDs.
// The XML stays in memory during import. Only normalized layout fields survive.
function detectWordLayout(parts){
 function xml(raw,tag){
  if(!raw)return null
  const doc=new DOMParser().parseFromString(raw,'application/xml')
  if(doc.documentElement.localName!==tag)throw Error('无法解析 Word 文档格式，请重新保存为 .docx')
  return doc.documentElement
 }
 const documentRoot=xml(parts.document,'document'),styles=xml(parts.styles,'styles'),theme=xml(parts.theme,'theme')
 const child=(node,tag)=>{for(let e=node?.firstElementChild;e;e=e.nextElementSibling)if(e.localName===tag)return e}
 const attr=(node,key='val')=>node?.getAttributeNS(node.namespaceURI,key)??node?.getAttribute(key)??undefined
 const val=(node,tag)=>attr(child(node,tag))
 const yes=v=>!['0','false','off','no'].includes(v)
 const body=child(documentRoot,'body')
 if(!body)throw Error('找不到 Word 正文')
 const themeFonts={}
 for(const kind of ['major','minor']){
  const group=theme?.getElementsByTagNameNS('*',kind+'Font')[0]
  if(!group)continue
  const latin=attr(child(group,'latin'),'typeface')
  themeFonts[kind+'Ascii']=themeFonts[kind+'HAnsi']=latin
  themeFonts[kind+'EastAsia']=attr(child(group,'ea'),'typeface')||
   attr([...group.children].find(e=>attr(e,'script')==='Hans'),'typeface')
 }
 function run(out,r){
  if(!r)return
  const fonts=child(r,'rFonts')
  if(fonts){
   const zh=themeFonts[attr(fonts,'eastAsiaTheme')]||attr(fonts,'eastAsia')
   const en=themeFonts[attr(fonts,'asciiTheme')]||attr(fonts,'ascii')||themeFonts[attr(fonts,'hAnsiTheme')]||attr(fonts,'hAnsi')
   if(safeWordFont(zh))out.font=zh
   if(safeWordFont(en))out.latin=en
  }
  const pt=Number(val(r,'sz'))/2
  if(pt>0)out.size=pt
  for(const [tag,k] of [['b','bold'],['i','italic']]){
   const prop=child(r,tag)
   if(prop)out[k]=yes(attr(prop))
  }
  const color=val(r,'color')
  if(color)out.color=/^[a-f0-9]{6}$/i.test(color)?'#'+color:'#000000'
 }
 function paragraph(out,p){
  if(!p)return
  const sp=child(p,'spacing')
  for(const key of ['before','after']){
   const lines=attr(sp,key+'Lines'),pt=attr(sp,key)
   // Word often emits only a computed twip fallback on each paragraph.
   // Do not let it override line or character units inherited from its style.
   if(lines!==undefined||pt!==undefined&&(!out[key]||out[key+'Unit']!=='line')){
    out[key]=lines!==undefined?Number(lines)/100:Number(pt)/20
    out[key+'Unit']=lines!==undefined?'line':'pt'
   }
  }
  const line=attr(sp,'line'),rule=attr(sp,'lineRule')
  if(line!==undefined){
   out.lineRule=rule||'auto'
   out.line=Number(line)/(out.lineRule==='auto'?240:20)
  }
  const align={left:'左对齐',start:'左对齐',center:'居中',right:'右对齐',end:'右对齐',both:'两端对齐',distribute:'两端对齐'}[val(p,'jc')]
  if(align)out.align=align
  const ind=child(p,'ind'),chars=attr(ind,'firstLineChars'),points=attr(ind,'firstLine')
  if(chars!==undefined||points!==undefined&&(!out.indent||out.indentUnit!=='char')){
   out.indent=chars!==undefined?Number(chars)/100:Number(points)/20
   out.indentUnit=chars!==undefined?'char':'pt'
  }
  const outline=val(p,'outlineLvl')
  if(outline!==undefined)out.outline=Number(outline)
  if(child(p,'pageBreakBefore'))out.chapterBreak=yes(val(p,'pageBreakBefore'))
 }
 const defs=new Map(),cache=new Map(),docDefaults=child(styles,'docDefaults')
 let normal='Normal'
 for(const st of styles?.children||[]){
  if(st.localName!=='style')continue
  const id=attr(st,'styleId')
  defs.set(id,st)
  if(attr(st,'type')==='paragraph'&&['1','true','on'].includes(attr(st,'default')))normal=id
 }
 const base={before:0,beforeUnit:'pt',after:0,afterUnit:'pt',line:1,lineRule:'auto',align:'左对齐',
  indent:0,indentUnit:'char',bold:false,italic:false,color:'#000000'}
 paragraph(base,child(child(docDefaults,'pPrDefault'),'pPr'))
 run(base,child(child(docDefaults,'rPrDefault'),'rPr'))
 function resolve(id,depth=0){
  if(cache.has(id))return cache.get(id)
  const st=defs.get(id)
  if(!st||depth>32)return {}
  const parent=val(st,'basedOn')
  const out=parent&&parent!==id?{...resolve(parent,depth+1)}:{}
  paragraph(out,child(st,'pPr'));run(out,child(st,'rPr'))
  const name=val(st,'name')||''
  const heading=/^(?:heading|标题|標題)\s*([1-9一二三四五六七八九])$/i.exec(name.trim())||/^Heading([1-9])$/i.exec(id)
  if(heading)out.outline=(Number(heading[1])||'一二三四五六七八九'.indexOf(heading[1])+1)-1
  cache.set(id,out)
  return out
 }
 // Prefer a frequently used layout to an isolated bold word, hyperlink or
 // title page. Break ties by the amount of visible text in the paragraph.
 function vote(map,style,weight){
  const key=JSON.stringify(style)
  const entry=map.get(key)||{style,weight:0}
  entry.weight+=weight;map.set(key,entry)
 }
 function best(map){
  let winner
  for(const item of map.values())if(!winner||winner.weight<item.weight)winner=item
  return winner?.style
 }
 function readRuns(p,style){
  const runs=new Map()
  let text=''
  for(const r of p.getElementsByTagNameNS(p.namespaceURI,'r')){
   const rp=child(r,'rPr')
   if(child(rp,'vanish')&&yes(val(rp,'vanish')))continue
   let content=''
   for(const t of r.children)if(t.localName==='t')content+=t.textContent
   if(!content.trim())continue
   text+=content
   const value={...style,...resolve(val(rp,'rStyle'))}
   run(value,rp)
   vote(runs,value,content.trim().length)
  }
  const value=best(runs)
  return {value,text:text.trim()}
 }
 const samples=Array.from({length:7},()=>new Map()),inferred=samples.map(()=>new Map()),fallback=[]
 const captions=[new Map(),new Map()],captionDefaults=[],images=new Map(),tables=new Map()
 let commonCaption
 function captionKind(name){
  const key=name.replace(/[\s_\-]/g,'')
  if(/^(?:imagecaption|figurecaption|captionfigure|图[题注名]|插图题注|题注图)/i.test(key))return 0
  if(/^(?:tablecaption|captiontable|表[题注名]|表格题注|题注表)/i.test(key))return 1
 }
 for(const [id,st] of defs){
  if(attr(st,'type')!=='paragraph')continue
  const style=resolve(id),level=style.outline+1,name=val(st,'name')||id
  const kind=captionKind(id)??captionKind(name)
  if(kind!==undefined)captionDefaults[kind]={...base,...style}
  else if(/^(?:caption|题注)$/i.test(name))commonCaption={...base,...style}
  else if(id===normal)fallback[0]={...base,...style}
  else if(level>=1&&level<=6&&(!fallback[level]||/^(heading|标题|標題)\s*\d$/i.test(name)))
   fallback[level]={...base,...style}
 }
 const descendants=(node,tag)=>node.getElementsByTagNameNS(node.namespaceURI,tag)
 const hasPicture=p=>p?.localName==='p'&&(descendants(p,'drawing').length||descendants(p,'pict').length)
 function identifyCaption(p,id,name,text){
  const type=captionKind(id)??captionKind(name)
  if(type!==undefined)return type
  const fields=[...descendants(p,'instrText')].map(n=>n.textContent).join('')+' '+
   [...descendants(p,'fldSimple')].map(n=>attr(n,'instr')).join(' ')
  const seq=/\bSEQ\s+"?(图|表|Figure\b|Table\b|Fig\b)/i.exec(fields)
  if(seq)return /^(图|fig)/i.test(seq[1])?0:1
  const generic=/^(?:caption|题注)/i.test(name)
  const label=/^(图|表|Figure|Fig\.?|Table)\s*([0-9０-９一二三四五六七八九十]+(?:[-.．－–—][0-9０-９]+)*)/i.exec(text)
  if(label&&(generic||text.length<160&&!/[。！？；]$/.test(text)&&!/^(所示|显示|给出|说明|列出|为|中|是|可知)/.test(text.slice(label[0].length).trim())))
   return /^(图|fig)/i.test(label[1])?0:1
  if(generic){
   if(/^图|^fig/i.test(text))return 0
   if(/^表|^table/i.test(text))return 1
   if(p.nextElementSibling?.localName==='tbl')return 1
   if(hasPicture(p.previousElementSibling)||hasPicture(p.nextElementSibling))return 0
   if(p.previousElementSibling?.localName==='tbl')return 1
  }
 }
 const sections=[]
 let sectionWeight=0
 function endSection(sec){
  if(!sec)return
  const mar=child(sec,'pgMar'),values={}
  for(const k of ['top','bottom','left','right','gutter']){
   const twips=Number(attr(mar,k))
   if(!Number.isFinite(twips))continue
   const cm=twips*2.54/1440,short=Number(cm.toFixed(2))
   const v=Math.round(short*1440/2.54)===twips?short:Number(cm.toFixed(3))
   const [min,max]=config.limits[k]
   if(v>=min&&v<=max)values[k]=v
  }
  const grid=child(sec,'docGrid')
  const gridPitch=['lines','linesAndChars','snapToChars'].includes(attr(grid,'type'))?Number(attr(grid,'linePitch')):undefined
  sections.push({values,gridPitch,weight:sectionWeight})
  sectionWeight=0
 }
 function scan(container){
  for(const p of container.children){
   if(['sdt','sdtContent','customXml','ins'].includes(p.localName)){scan(p);continue}
   if(p.localName==='sectPr'){endSection(p);continue}
   if(p.localName==='tbl'){
    const result=readWordTable(p,{child,attr,val,yes,defs,resolve,base,normal,paragraph,run,readRuns,vote,best})
    if(result){vote(tables,result,1);sectionWeight+=30}
    continue
   }
   if(p.localName!=='p')continue
   const pr=child(p,'pPr'),id=val(pr,'pStyle')||normal,name=val(defs.get(id),'name')||id
   sectionWeight+=Math.min(p.textContent.trim().length,500)
   endSection(child(pr,'sectPr'))
   if(/^(?:toc|目录|页眉|页脚|header|footer|title$|subtitle$|副标题|文档标题)/i.test(name))continue
   const style={...base,...resolve(id)}
   paragraph(style,pr)
   if(hasPicture(p)&&config.options.align.includes(style.align))vote(images,style.align,1)
   const {value,text:title}=readRuns(p,style)
   if(!value)continue
   const kind=identifyCaption(p,id,name,title)
   if(kind!==undefined){vote(captions[kind],value,1);continue}
   if(/^(?:caption|题注)/i.test(name)||style.outline>=6&&style.outline<9)continue
   const level=style.outline>=0&&style.outline<6?style.outline+1:0
   if(!level&&child(pr,'numPr'))continue
   if(!level&&title.length<=70&&!/[。！？；，,;]$/.test(title)){
    const section=/^第[一二三四五六七八九十百零〇两\d]+([章节篇])/.exec(title)
    const numbered=/^(\d+(?:[.．]\d+){0,5})(?:[.．、\s]+|(?=[\u4e00-\u9fff]))/.exec(title)
    const looksLikeTitle=value.bold||value.size>(resolve(normal).size||base.size||12)||value.align==='居中'
    const guess=section?(section[1]==='节'?2:1):numbered&&looksLikeTitle?numbered[1].split(/[.．]/).length:0
    if(guess){vote(inferred[guess],value,1);continue}
   }
   vote(samples[level],value,level?1:Math.min(120,title.length))
  }
 }
 scan(body)
 const result=samples.map((map,i)=>{
  const explicit=best(map),guessed=best(inferred[i])
  const style=explicit||guessed||fallback[i]
  return {style,source:explicit?'实际段落':guessed?'推测标题':style?'文档样式':'沿用当前'}
 })
 const page=sections.slice().sort((a,b)=>b.weight-a.weight).find(x=>Object.keys(x.values).length)||sections[0]
 const table=best(tables)
 const labels=captions.map((map,i)=>{
  const actual=best(map),style=actual||captionDefaults[i]||commonCaption
  return {style,source:actual?'实际题注':style?'文档样式':'沿用当前'}
 })
 if(!result.some(row=>row.style)&&!table&&!labels.some(x=>x.style)&&!Object.keys(page?.values||{}).length)
  throw Error('未找到可用的排版信息，请选择包含正文、表格或样式的 Word 文档')
 return {text:result,captions:labels,table,page,sections:sections.length,imageAlign:best(images)}
}

// Resolve a representative first row and data row. The document can contain
// border overrides on individual cells as well as conditional table styles.
function readWordTable(table,{child,attr,val,yes,defs,resolve,base,normal,paragraph,run,readRuns,vote,best}){
 const children=(x,tag)=>Array.from(x.children).filter(n=>n.localName===tag)
 const rows=children(table,'tr')
 if(!rows.length)return null
 const first=children(rows[0],'tc')
 if(rows.length===1&&first.length===3&&!first[0].textContent.trim()&&
    (first[1].getElementsByTagNameNS('*','oMath').length||/^\s*\(.+\)\s*$/.test(first[2].textContent)))return null
 const pr=child(table,'tblPr'),id=val(pr,'tblStyle')
 const chain=[]
 for(let st=defs.get(id);st&&chain.length<24&&!chain.includes(st);st=defs.get(val(st,'basedOn')))chain.unshift(st)
 const look=child(pr,'tblLook')
 const firstRow=attr(look,'firstRow')!==undefined?yes(attr(look,'firstRow')):!look||!!(parseInt(attr(look),16)&32)
 const edges={}
 function borders(target,node){
  if(!node)return
  for(const side of node.children){
   const k=({start:'left',end:'right'})[side.localName]||side.localName
   const width=Number(attr(side,'sz'))/8,color=attr(side,'color')
   target[k]=['none','nil','0'].includes(attr(side))||width===0?false:{
    width:width>=.25&&width<=12?width:.5,color:/^[a-f0-9]{6}$/i.test(color)?'#'+color:'#000000'
   }
  }
 }
 for(const st of chain)borders(edges,child(child(st,'tblPr'),'tblBorders'))
 borders(edges,child(pr,'tblBorders'))
 const samples=[new Map(),new Map()]
 let top=false,bottom=false,separator=false,vertical=false,inner=false,cellBorders=false
 function cellProps(style,props){
  const vertical=val(props,'vAlign')
  if(vertical)style.vertical=vertical==='center'?'居中':vertical==='bottom'?'靠下':'靠上'
  const fill=attr(child(props,'shd'),'fill')
  if(fill!==undefined)style.fill=/^[a-f0-9]{6}$/i.test(fill)?'#'+fill:''
 }
 for(const [i,row] of rows.entries()){
  const header=child(child(row,'trPr'),'tblHeader')
  const head=header?yes(attr(header)):i===0&&rows.length>1
  const format={vertical:'靠上',fill:''},overrides={}
  for(const st of chain){
   paragraph(format,child(st,'pPr'));run(format,child(st,'rPr'));cellProps(format,child(st,'tcPr'))
   for(const conditional of children(st,'tblStylePr')){
    const type=attr(conditional,'type')
    if(type!=='wholeTable'&&!(type==='firstRow'&&head&&firstRow))continue
    paragraph(format,child(conditional,'pPr'));run(format,child(conditional,'rPr'))
    const tc=child(conditional,'tcPr')
    cellProps(format,tc);borders(overrides,child(tc,'tcBorders'))
   }
  }
  const cells=children(row,'tc')
  for(const [j,cell] of cells.entries()){
   const tc=child(cell,'tcPr'),style={...base,...resolve(normal),...format},lines={...overrides}
   cellProps(style,tc)
   borders(lines,child(tc,'tcBorders'))
   if(Object.keys(lines).length)cellBorders=true
   const up=lines.top??(i===0?edges.top:edges.insideH)
   const down=lines.bottom??(i===rows.length-1?edges.bottom:edges.insideH)
   if(i===0&&up)top=up
   if(i===rows.length-1&&down)bottom=down
   if(i===0&&down&&rows.length>1)separator=down
   if(i===1&&up&&!separator)separator=up
   if((i>1&&up)||(i>0&&i<rows.length-1&&down))inner=true
   if((lines.left??(j?edges.insideV:edges.left))||(lines.right??(j===cells.length-1?edges.right:edges.insideV)))vertical=true
   for(const p of children(cell,'p')){
    const pp=child(p,'pPr'),pid=val(pp,'pStyle')
    const current={...style,...(pid&&pid!==normal?resolve(pid):{})}
    paragraph(current,pp)
    const {value}=readRuns(p,current)
    if(value)vote(samples[head?0:1],value,1)
   }
  }
 }
 const header=best(samples[0]),body=best(samples[1])
 const namedGrid=!Object.keys(edges).length&&!cellBorders&&/table\s*grid|网格型|表格网格/i.test((id||'')+' '+(val(defs.get(id),'name')||''))
 const kind=vertical||inner||namedGrid?'普通网格':top&&bottom&&separator?'三线表':top||bottom||separator?'普通网格':'无边框'
 const outer=top||bottom||edges.left||edges.right
 const inside=separator||edges.insideH||edges.insideV||outer
 const lines=kind!=='无边框'&&outer&&inside?{kind,outer,inside}:null
 return {kind,header,body,lines}
}
