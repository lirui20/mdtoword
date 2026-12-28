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
 const samples=Array.from({length:7},()=>new Map()),inferred=samples.map(()=>new Map()),fallback=[]
 for(const [id,st] of defs){
  if(attr(st,'type')!=='paragraph')continue
  const style=resolve(id),level=style.outline+1
  if(id===normal)fallback[0]={...base,...style}
  else if(level>=1&&level<=6&&(!fallback[level]||/^(heading|标题|標題)\s*\d$/i.test(val(st,'name'))))
   fallback[level]={...base,...style}
 }
 function scan(container){
  for(const p of container.children){
   if(['sdt','sdtContent','customXml','ins'].includes(p.localName)){scan(p);continue}
   if(p.localName!=='p')continue
   const pr=child(p,'pPr'),id=val(pr,'pStyle')||normal,name=val(defs.get(id),'name')||id
   if(/^(?:toc|目录|caption|题注|页眉|页脚|header|footer|title$|subtitle$|副标题|文档标题)/i.test(name))continue
   const style={...base,...resolve(id)}
   paragraph(style,pr)
   if(style.outline>=6&&style.outline<9)continue
   const level=style.outline>=0&&style.outline<6?style.outline+1:0
   if(!level&&child(pr,'numPr'))continue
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
   if(!value)continue
   const title=text.trim()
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
 if(!result.some(row=>row.style))throw Error('未找到正文或标题格式，请选择包含文字或段落样式的 Word 文档')
 const grid=child(child(body,'sectPr'),'docGrid')
 if(['lines','linesAndChars','snapToChars'].includes(attr(grid,'type')))
  result[0].gridPitch=Number(attr(grid,'linePitch'))
 return result
}
