'use strict'
// The paper iframe never navigates or fetches resources. Keep safe link
// destinations separately until Word's HTML fragment is assembled.
const allowedTags=new Set(('p br h1 h2 h3 h4 h5 h6 div span section article header footer nav strong b i em u s del ins mark small sub sup a blockquote pre code kbd ol ul li dl dt dd figure figcaption table caption colgroup col thead tbody tfoot tr th td math semantics annotation mrow mi mn mo mtext mspace ms mfrac msqrt mroot mstyle merror mpadded mphantom menclose msub msup msubsup munder mover munderover mmultiscripts mprescripts none mtable mtr mtd mfenced img').split(' '))
const allowedAttrs=new Set(('start type colspan rowspan display mathvariant mathsize mathcolor stretchy fence separator symmetric largeop movablelimits accent accentunder linethickness columnalign rowalign columnspacing rowspacing scriptlevel displaystyle encoding lspace rspace form columnlines rowlines columnspan minsize maxsize notation alt').split(' '))
const paint=(el,style)=>el.setAttribute('style',style)
const alignCSS=v=>config.align[v]||'center'
const defaultFormulaFace=(pt=12)=>"font-family:'Times New Roman',SimSun,serif;mso-fareast-font-family:宋体;font-size:"+pt+"pt;color:#202b38;"
const textFace=(latin,font,size)=>"font-family:'"+latin+"','"+font+"',serif;mso-fareast-font-family:"+font+";font-size:"+size+"pt;"
const roundEven=x=>x%1===.5?2*Math.round(x/2):Math.round(x)
function imgSize(img,src,attr,c){
 const usable=Math.max(1,21-c.left-c.right-c.gutter)*72/2.54
 const units={cm:72/2.54,mm:72/25.4,in:72,pt:1,px:.75,'%':usable/100}
 const length=k=>{
  const value=attr[k]?.trim().toLowerCase().match(/^(\d{1,6}(?:\.\d+)?)\s*(cm|mm|in|pt|px|%)?$/)
  return value?Number(value[1])*units[value[2]||'px']:0
 }
 let w=length('width'),h=length('height')
 if(!w&&!h&&src.startsWith('data:')){
  try{
   const start=src.indexOf(',')+1,head=atob(src.slice(start,start+44))
   if(head.startsWith('\x89PNG')&&head.length>=24){
    w=0;for(let i=16;i<20;i++)w=w*256+head.charCodeAt(i)
    w*=.75
   }else if(head.startsWith('GIF')&&head.length>=10)w=(head.charCodeAt(6)+256*head.charCodeAt(7))*.75
  }catch{}
 }
 const scale=w?Math.min(1,usable*c.image/100/w):1
 let css=''
 for(const [name,value] of [['width',w],['height',h]])if(value){
  img.setAttribute(name,Math.max(1,roundEven(value*scale/.75)))
  css+=name+':'+(value*scale).toFixed(3)+'pt;'
 }
 paint(img,css+'max-width:'+c.image+'%;'+(h?'':'height:auto;'))
}
function sanitize(root,c){
 for(const el of all('*',root)){
  const tag=el.localName
  if(!allowedTags.has(tag)||!['http://www.w3.org/1999/xhtml','http://www.w3.org/1998/Math/MathML'].includes(el.namespaceURI)){el.remove();continue}
  const cls=el.getAttribute('class')||'',url=el.getAttribute('src')||'',link=el.getAttribute('href')||''
  const align=el.style?.textAlign||el.getAttribute('align')
  const width=el.style?.width||el.getAttribute('width'),height=el.style?.height||el.getAttribute('height')
  for(const a of Array.from(el.attributes))if(!allowedAttrs.has(a.name))el.removeAttribute(a.name)
  if(/^(mdw-\d+|md2word-equation|mdw-ref|subtitle)$/.test(cls))el.setAttribute('class',cls)
  if(tag==='span'&&cls==='mdw-citation'&&el.firstElementChild?.localName==='sup'){
   el.className=cls
   // Keep the end of a Chinese word with the marker even in a narrow preview.
   // Moving text nodes preserves copying, counts and source locations.
   const prev=el.previousSibling
   const tail=prev?.nodeType===Node.TEXT_NODE&&prev.data.match(/\p{Script=Han}{1,3}$/u)
   if(tail)el.prepend(prev.splitText(tail.index))
  }
  if(['left','right','center'].includes(align))el.setAttribute('align',align)
  if(tag==='math'){
   el.setAttribute('xmlns','http://www.w3.org/1998/Math/MathML')
   if(el.getAttribute('display')==='block'){
    if(!el.hasAttribute('mathsize'))el.setAttribute('mathsize','10.5pt')
    paint(el,'font-size:10.5pt;')
   }
  }else if(tag==='mn'||tag==='mi'){
   let style="font-family:'"+c.latin+"','Cambria Math',math;"
   if(tag==='mn'&&!el.hasAttribute('mathvariant')){el.setAttribute('mathvariant','normal');style+='font-style:normal;'}
   paint(el,style)
  }else if(tag==='mspace'&&/^-?[\d.]+em$/.test(width))el.setAttribute('width',width)
  else if(tag==='col'&&/^\d{1,3}(?:\.\d+)?%$/.test(width))paint(el,'width:'+width+';')
  else if(tag==='img'){
   const alt=el.alt||'未加载'
   if(/^https?:\/\//i.test(url)){
    // A placeholder prevents network requests, even before the DOM is mounted.
    const span=document.createElement('span')
    span.dataset.remote=url;span.dataset.alt=alt;span.textContent='[图片：'+alt+']'
    imgSize(span,url,{width,height},c);el.replaceWith(span)
   }else if(/^data:image\/(png|gif|jpeg|bmp|webp|jpg);base64,/i.test(url)){
    el.setAttribute('src',url);imgSize(el,url,{width,height},c)
   }else el.replaceWith(document.createTextNode('[图片：'+alt+']'))
  }else{
   if(tag==='a'&&/^(https?:\/\/|mailto:|#)/i.test(link))el.dataset.link=link
   if(Object.hasOwn(config.styles,tag))paint(el,config.styles[tag])
  }
 }
}
function layoutCitationTables(main){
 // The packaged preview can ignore inline styles when parsing HTML. Apply
 // the formatter's sanitized column and font rules to the live table too.
 for(const table of all('table',main)){
  if(!table.tHead?.querySelector('.mdw-citation'))continue
  for(const el of [table,...all('col,caption,th,td,p',table)]){
   const css=el.getAttribute('style')
   if(css&&!el.style.length)el.style.cssText=css
  }
 }
}
function formatTables(root,c,book){
 const three=c.table==='三线表',grid=c.table==='普通网格'
 const lines=c.tableLines?.kind===c.table?c.tableLines:null
 const stroke=line=>line.width+'pt solid '+(line.color==='auto'?'#000000':line.color)
 const outer=lines?stroke(lines.outer):'1.5pt solid #000'
 const latin=c.cell_latin==='跟随正文'?c.latin:c.cell_latin,cn=c.cell_font==='跟随正文'?c.font:c.cell_font
 for(const table of all('table',root)){
  const cells=table.rows[0]?.cells
  const eq=table.rows.length===1&&cells?.length===3&&!cells[0].textContent.trim()&&cells[1].querySelector('math[display=block]')&&/^\([^)]+\)$/.test(cells[2].textContent.trim())
  table.setAttribute('width','100%');table.setAttribute('align','center');table.setAttribute('cellspacing','0')
  paint(table,config.tableStyle+(eq?'border:none;'+(book?'font-size:10.5pt;':''):three?'border-top:'+outer+';border-bottom:'+outer+';':grid&&lines?'border:'+outer+';':''))
  if(eq){
   table.className='md2word-equation'
   all('col',table).forEach((col,i)=>col.style.width=[8,84,8][i]+'%')
   Array.from(cells).forEach((el,i)=>{
    const a=['left','center','right'][i]
    el.setAttribute('align',a)
    const font=book?textFace(c.latin,c.font,10.5)+'color:#000;':defaultFormulaFace()
    paint(el,font+'border:none;padding:0;vertical-align:middle;'+(book?'line-height:normal;':'')+'text-align:'+a+';')
    if(el.children[0]?.localName==='p')el.children[0].replaceWith(...el.children[0].childNodes)
   })
   continue
  }
  table.classList.remove('md2word-equation')
  for(const cell of all('th,td',table)){
   if(cell.closest('table')!==table)continue
   const head=cell.localName==='th',style=head?c.header_style:c.cell_style
   const row=c.tableStyles?.[head?0:1]
   const ha=row?.align||(head?c.header_align:c.cell_align),va=({'靠上':'top','靠下':'bottom'}[row?.vertical||c.cell_vertical]||'middle')
   const a=ha==='跟随 Markdown'?cell.getAttribute('align')||(head?'center':'left'):alignCSS(ha)
   const common=row?wordStyleCss(row,c.gridPitch):textFace(latin,cn,c.cell)+'font-weight:'+(style.includes('加粗')?'bold':'normal')+';font-style:'+(style.includes('斜体')?'italic':'normal')+';text-align:'+a+';'+(book?'line-height:normal;':'')+'text-indent:0;'
   const fill=row?.fill?'background-color:'+row.fill+';':''
   const border=grid?'border:'+(lines?stroke(lines.inside):'solid #b8c3cf .75pt')+';':three&&head?'border-bottom:'+(lines?stroke(lines.inside):'.75pt solid #000')+';':''
   paint(cell,common+'vertical-align:'+va+';'+fill+'padding:4pt '+(three?3:7.5)+'pt;'+border)
   cell.setAttribute('align',a);cell.setAttribute('valign',va)
   for(const p of all('p,li',cell)){paint(p,row?common:common+'margin:0;');p.setAttribute('align',a)}
  }
 }
}
const nonBody='blockquote,figure,caption,figcaption,header,footer,nav,dd,table'
function numberedProse(ol){
 if(ol.parentElement?.closest(nonBody+',ul,ol')||ol.querySelector('ol,ul,table,pre,blockquote,figure,div,dl,math[display=block]')||
    (ol.getAttribute('type')||'1')!=='1'||!/^-?\d{1,9}$/.test(ol.getAttribute('start')||'1'))return
 const out=document.createDocumentFragment()
 let i=ol.start
 for(const li of ol.children){
  if(li.localName!=='li')return
  const loose=li.firstElementChild?.localName==='p'
  const p=loose?li.firstElementChild:document.createElement('p')
  if(!loose)p.append(...li.childNodes)
  p.prepend((i++)+'. ')
  if(loose)out.append(...li.childNodes)
  else out.append(p)
 }
 ol.replaceWith(out)
}
function formatted(raw,c){
 const template=document.createElement('template')
 template.innerHTML=raw
 const root=template.content,book=c.preset===config.handbook
 sanitize(root,c)
 const face=pt=>textFace(c.latin,c.font,pt)+'color:#000;'
 const block=face(c.size)+'line-height:'+c.line+'pt;mso-line-height-rule:'+(c.fixed?'exactly':'at-least')+';margin:0 0 '+c.after+'pt;'
 const indent=i=>'text-indent:'+i+'em;mso-char-indent-count:'+i+'.0;'
 const titles=[c.h1,c.h2,c.h3,12,11,10]
 let first=true,refs=false
 for(const el of all('h1,ol',root)){
  if(el.localName==='h1')refs=book&&el.textContent.replace(/\s/g,'')==='参考文献'
  else if(!refs)numberedProse(el)
 }
 refs=false
 for(const el of all('h1,h2,h3,h4,h5,h6,p,li,figure,caption,figcaption',root)){
  const tag=el.localName
  if(tag==='h1')refs=book&&el.textContent.replace(/\s/g,'')==='参考文献'
  if(/^h\d$/.test(tag)||el.matches('p.subtitle')){
   const i=tag==='p'?1:Number(tag[1])-1,pt=titles[i],special=book&&i===0&&['参考文献','致谢'].includes(el.textContent.replace(/\s/g,''))
   const before=c.headingBefore??0.5,after=c.headingAfter??0.5
   // Word's HTML uses gd for line units. Point margins are a browser fallback.
   const gap='margin:'+(before*15.6).toFixed(2)+'pt 0 '+(after*15.6).toFixed(2)+'pt;'+
    'mso-para-margin-top:'+before+'gd;mso-para-margin-bottom:'+after+'gd;'
   const start=tag==='h1'&&!first&&c.chapter_break
   if(tag==='h1')first=false
   if(c.textStyles){
    paint(el,wordStyleCss(c.textStyles[i+1],c.gridPitch)+(start?'page-break-before:always;':''))
    continue
   }
   paint(el,textFace(c.latin,c.heading,pt)+'font-weight:'+(special?'normal':'bold')+';color:#000;text-indent:0;'+gap+'line-height:'+(c.fixed?c.line:roundEven(pt*1.5))+'pt;'+(c.fixed?'mso-line-height-rule:exactly;':'')+(book?'text-align:'+(i?'left':'center')+';':'')+(start?'page-break-before:always;':''))
   continue
  }
  if(tag==='figure'){paint(el,'margin:8pt 0;text-align:'+alignCSS(c.align)+';');continue}
  const caption=el.closest('caption,figcaption')
  if(caption){
   const table=caption.localName==='caption',row=c.captionStyles?.[table?1:0]
   if(row){
    paint(el,wordStyleCss(row,c.gridPitch)+(table?'caption-side:top;page-break-after:avoid;':'')+(el===caption?'':'margin:0;'))
    continue
   }
   paint(el,textFace(c.latin,c.font,c.caption)+'font-weight:'+(c.bold?700:400)+';text-align:center;text-indent:0;mso-char-indent-count:0;margin:4pt 0;'+(caption.localName==='caption'?'caption-side:top;page-break-after:avoid;':'')+(book?'line-height:normal;':''))
   continue
  }
  if(tag==='p'&&el.firstElementChild?.matches('math[display=block]')&&el.firstChild?.textContent.trim()===el.firstElementChild.textContent.trim()){
   let depth=0
   for(let p=el.parentElement;p;p=p.parentElement)if(p.matches('ol,ul'))depth++
   el.setAttribute('align','center')
   paint(el,(book?face(10.5):defaultFormulaFace())+'text-indent:0;text-align:center;margin:8pt 0;line-height:normal;'+(depth?'margin-left:-'+36*depth+'pt;':''))
   continue
  }
  if(el.closest(nonBody)){paint(el,block);continue}
  if(c.textStyles&&tag==='p'){
   const body=c.textStyles[0]
   el.removeAttribute('align')
   paint(el,wordStyleCss(body,c.gridPitch))
   continue
  }
  if(refs){paint(el,face(10.5)+'line-height:'+c.line+'pt;mso-line-height-rule:exactly;text-indent:0;margin:0;');continue}
  if(tag==='li'){paint(el,block);continue}
  // Avoid a full subtree clone for paragraphs with many inline equations.
  const walker=document.createTreeWalker(el,NodeFilter.SHOW_TEXT)
  let prose='',node
  while((node=walker.nextNode()))if(!node.parentElement.closest('math'))prose+=node.data
  prose=prose.trim()
  if(!prose){paint(el,block);continue}
  const note=book&&/^(式中|(?:图中|表中)?数据来源)\s*[：:]/.test(prose)&&!/[。！？!?]\s*\S/.test(prose)
  const a=note?'left':alignCSS(c.body_align)
  const style=note?face(10.5)+'line-height:normal;margin:0;'+(prose.startsWith('式中')?indent(2):'text-indent:0;'):block+indent(c.indent)
  // The pager uses p[align=center] exclusively for display equations.
  if(a==='center')el.removeAttribute('align')
  else el.setAttribute('align',a)
  paint(el,style+'text-align:'+a+';')
 }
 formatTables(root,c,book)
 return template.innerHTML
}

// Word may ignore MathML font declarations even when pasting with source
// formatting. m:nor makes a run use its text face inside an editable equation.
const mathEscape=value=>quote(value).replaceAll('--','&#45;&#45;')
function mathRun(text,face,italic=false,bold=false){
 const css="font-family:'"+face+"',serif;"+(bold?'font-weight:bold;':'')+
  (/\d/.test(text)?"mso-ascii-font-family:'"+face+"';mso-hansi-font-family:'"+face+"';":'')+
  'font-style:'+(italic?'italic':'normal')+';'
 return '<m:r><m:rPr><m:nor/></m:rPr><span style="'+css+'">'+
  mathEscape(text).replaceAll(' ','&#160;')+'</span></m:r>'
}
// The DOCX writer returns XML. Word's HTML importer expects HTML spans
// instead of m:t. Only copy Office Math structure, never literal markup
// from the document. Split mixed tokens so e.g. x2 keeps an upright 2.
function officeFromXml(xml,face){
 const ns='http://schemas.openxmlformats.org/officeDocument/2006/math'
 const root=new DOMParser().parseFromString('<m:oMath xmlns:m="'+ns+'" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'+xml+'</m:oMath>','application/xml').documentElement
 if(root.namespaceURI!==ns)throw Error('Word 公式结构无效')
 function render(node){
  if(node.namespaceURI!==ns)return ''
  const tag=node.localName
  if(tag==='r'){
   const children=Array.from(node.children)
   const text=children.find(n=>n.localName==='t')?.textContent
   if(text==null)throw Error('公式缺少文字')
   const pr=children.find(n=>n.localName==='rPr')
   const sty=pr?.getElementsByTagNameNS(ns,'sty')[0]?.getAttributeNS(ns,'val')
   const normal=sty==='p'||sty==='b'||!!pr?.getElementsByTagNameNS(ns,'nor').length
   const special=!!pr?.getElementsByTagNameNS(ns,'scr').length
   return text.split(/([0-9]+(?:[.,][0-9]+)*%?)/).filter(Boolean).map(token=>{
    if(/\d/.test(token))return mathRun(token,face,false,sty==='b'||sty==='bi')
    if(!special&&/^[\p{L}%]+$/u.test(token))return mathRun(token,face,!normal,sty==='b'||sty==='bi')
    return '<m:r>'+(pr?render(pr):'')+'<span>'+mathEscape(token).replaceAll(' ','&#160;')+'</span></m:r>'
   }).join('')
  }
  const attrs=Array.from(node.attributes).filter(a=>a.namespaceURI===ns)
   .map(a=>' m:'+a.localName+'="'+mathEscape(a.value)+'"').join('')
  const content=Array.from(node.children,render).join('')
  return '<m:'+tag+attrs+(content?'>'+content+'</m:'+tag+'>':'/>')
 }
 return Array.from(root.children,render).join('')
}
const mathParts={
 msub:['sSub','e','sub'],msup:['sSup','e','sup'],
 msubsup:['sSubSup','e','sub','sup'],mfrac:['f','num','den']
}
function officePart(el,face){
 const tag=el.localName,kids=Array.from(el.children),part=x=>officePart(x,face)
 if(tag==='semantics'&&kids.length)return part(kids[0])
 if(['math','mrow','msqrt'].includes(tag)){
  if([...el.childNodes].some(x=>x.nodeType===3&&x.data.trim()))throw Error('mixed')
  const body=kids.map(part).join('')
  return tag==='msqrt'?'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>'+body+'</m:e></m:rad>':body
 }
 if(tag==='mroot'&&kids.length===2)return '<m:rad><m:deg>'+part(kids[1])+'</m:deg><m:e>'+part(kids[0])+'</m:e></m:rad>'
 if(Object.hasOwn(mathParts,tag)&&!el.hasAttribute('linethickness')){
  const [name,...args]=mathParts[tag]
  if(args.length===kids.length)return '<m:'+name+'>'+args.map((a,i)=>'<m:'+a+'>'+part(kids[i])+'</m:'+a+'>').join('')+'</m:'+name+'>'
 }
 if(tag==='mspace'){
  const w=(el.getAttribute('width')||'').replace(/\.0+em$/,'em')
  if(['0.167em','0.222em','0.278em','0.333em','1em','2em'].includes(w))
   return '<m:r><span>'+({'1em':'\u2003','2em':'\u2003\u2003','0.333em':'\u2004'}[w]||'\u2009')+'</span></m:r>'
 }
 const variant=el.getAttribute('mathvariant')
 if(kids.length||!['mn','mi','mo','mtext'].includes(tag)||variant&&variant!=='normal')throw Error('unsupported')
 const text=el.textContent,letters=/^\p{L}+$/u.test(text)
 const value=mathEscape(text)
 if(/\d/.test(text))return mathRun(text,face)
 if(tag==='mo'||tag==='mi'&&!variant&&text!=='%'&&!letters)return '<m:r><span>'+value+'</span></m:r>'
 return mathRun(text,face,tag==='mi'&&!variant&&letters&&[...text].length===1)
}
function wordEquation(table){
 const cells=Array.from(table.rows[0]?.cells||[])
 if(cells.length!==3||table.rows.length!==1||!cells[1].querySelector('math[display=block]'))return
 const formulaFace=defaultFormulaFace(table.style.fontSize==='10.5pt'?10.5:12)
 paint(table,config.tableStyle+'border:none;mso-padding-alt:0cm 0cm 0cm 0cm;')
 table.setAttribute('border','0');table.setAttribute('cellpadding','0')
 paint(table.rows[0],'page-break-inside:avoid;')
 const cols=table.querySelector('colgroup')||table.insertBefore(document.createElement('colgroup'),table.firstChild)
 cols.replaceChildren()
 cells.forEach((cell,i)=>{
  const a=['left','center','right'][i],width=[8,84,8][i],nowrap=i===2?'white-space:nowrap;':''
  const col=document.createElement('col');col.width=width+'%';col.style.width=col.width;cols.append(col)
  const p=document.createElement('p')
  p.setAttribute('align',a)
  cell.setAttribute('width',width+'%');cell.setAttribute('valign','middle')
  paint(p,formulaFace+'margin:0cm;text-indent:0cm;line-height:normal;text-align:'+a+';'+nowrap)
  if(!i)cell.textContent='\xa0'
  p.append(...cell.childNodes);cell.append(p)
  paint(cell,'width:'+width+'%;mso-width-percent:'+width*10+';border:none;padding:0cm;vertical-align:middle;text-align:'+a+';'+nowrap)
 })
}
// Cache only small results in this session. One IPC call per copy operation,
// regardless of how many distinct complex formulas the user selected.
const officeCache=new Map()
async function officeBranches(root,latin){
 const requests=new Map()
 const branches=all('math',root).map((m,index)=>{
  // Give every equation the same native Office branch, including variables
  // and subscripts without digits. The preview already carries the text face.
  const style=m.querySelector('mn,mi')?.getAttribute('style')||''
  const family=/font-family:\s*'([^']+)'/i.exec(style)?.[1]
  const face=safeWordFont(family)?family:latin
  try{return officePart(m,face)}catch{
   const tex=m.querySelector('annotation[encoding="application/x-tex"]')?.textContent
   if(!tex)return ''
   const kind=m.getAttribute('display')==='block'?'DisplayMath':'InlineMath'
   const key=JSON.stringify([face,kind,tex])
   if(officeCache.has(key))return officeCache.get(key)
   if(!requests.has(key))requests.set(key,{kind,tex,face,indices:[]})
   requests.get(key).indices.push(index)
   return ''
  }
 })
 if(!requests.size)return branches
 const equations=Array.from(requests.values(),({kind,tex})=>({kind,tex}))
 let parts
 try{parts=await api('math',{equations})}catch{return branches}
 let i=0
 for(const [key,request] of requests){
  const xml=parts[i++]
  if(!xml)continue
  try{
   const html=officeFromXml(xml,request.face)
   if(!html)continue
   for(const index of request.indices)branches[index]=html
   if(key.length+html.length<32768){
    if(officeCache.size>=96)officeCache.delete(officeCache.keys().next().value)
    officeCache.set(key,html)
   }
  }catch{/* Keep the presentation MathML for this expression only. */}
 }
 return branches
}
function wordParagraphs(root){
 // Work on the clipboard clone only. CSSOM serialisation can lose mso-*
 // properties, so keep the original inline CSS, especially gd line units.
 for(const el of all('p,h1,h2,h3,h4,h5,h6,li,td,th',root)){
  let css=el.getAttribute('style')||''
  if(!css)continue
  const face=/font-family:\s*'([^']+)'/i.exec(css)?.[1]
  if(safeWordFont(face)&&!css.includes('mso-ascii-font-family:'))
   css+="mso-ascii-font-family:'"+face+"';mso-hansi-font-family:'"+face+"';"
  const size=/font-size:\s*([\d.]+)pt/.exec(css)
  if(size)css=css.replace(/text-indent:\s*([\d.]+)em;/,(_,em)=>
   'text-indent:'+Number((Number(em)*Number(size[1])).toFixed(3))+'pt;')
  if(el.style.textAlign==='justify')css+='text-justify:inter-ideograph;'
  for(const edge of ['top','bottom']){
   const margin=el.style.getPropertyValue('margin-'+edge)
   if(!margin)continue
   const value=parseFloat(margin)===0?'0pt':margin
   // As in Word's saved HTML, pair each point fallback with its own gd
   // override. A later margin shorthand would reset both line-unit values.
   const line=css.match(new RegExp('mso-para-margin-'+edge+':[\\d.]+gd;'))
   if(line)css=css.replace(line[0],'')
   css+='margin-'+edge+':'+value+';'+(line?.[0]||'mso-margin-'+edge+'-alt:'+value+';')
  }
  paint(el,css)
 }
}
function cleanWordMath(root){
 // Consume the TeX annotations in officeBranches first. Some Word versions
 // expose them as duplicate text when importing the MathML fallback.
 for(const n of all('math annotation,math annotation-xml',root))n.remove()
 for(const n of all('math semantics',root)){
  if(n.firstElementChild)n.replaceWith(n.firstElementChild)
  else n.replaceWith(...n.childNodes)
 }
 for(const m of all('math',root))m.setAttribute('xmlns','http://www.w3.org/1998/Math/MathML')
}
async function clipboardHtml(html,latin=cfg.latin){
 if(!safeWordFont(latin))latin='Times New Roman'
 const t=document.createElement('template')
 // A selected caption may be copied without its containing table.
 const fragment=/^\s*<caption\b/i.test(html)
 t.innerHTML=fragment?'<table>'+html+'</table>':html
 const root=t.content
 for(const a of all('a[data-link]',root)){a.setAttribute('href',a.dataset.link);delete a.dataset.link}
 for(const span of all('span[data-remote]',root)){
  const img=root.ownerDocument.createElement('img')
  for(const k of ['width','height','style'])if(span.hasAttribute(k))img.setAttribute(k,span.getAttribute(k))
  img.alt=span.dataset.alt;img.setAttribute('src',span.dataset.remote);span.replaceWith(img)
 }
 for(const cap of all('caption,figcaption',root)){
  const p=document.createElement('p'),span=document.createElement('span')
  const style=cap.getAttribute('style')||'',table=cap.closest('table')
  p.className='md2word-'+(cap.localName==='caption'?'table':'figure')+'-caption'
  p.setAttribute('align',cap.style.textAlign||'center');paint(p,style);paint(span,style.split('text-align:')[0])
  all('p',cap).forEach(el=>el.replaceWith(...el.childNodes))
  span.append(...cap.childNodes);p.append(span)
  if(table&&cap.localName==='caption'){table.before(p);cap.remove()}else cap.replaceWith(p)
 }
 if(fragment)root.querySelector('table')?.remove()
 for(const img of all('figure>img',root)){
  const p=document.createElement('p'),a=img.parentElement.style.textAlign||'center'
  p.setAttribute('align',a);paint(p,'text-align:'+a+';text-indent:0;margin:0;line-height:normal;page-break-after:avoid;')
  img.parentElement.removeAttribute('style');img.before(p);p.append(img)
 }
 all('table.md2word-equation',root).forEach(wordEquation)
 for(const cell of all('th,td',root)){
  if(cell.querySelector('p,div,ul,ol,table,pre'))continue
  const p=document.createElement('p')
  p.setAttribute('align',cell.getAttribute('align')||'center')
  const style=(cell.getAttribute('style')||'').split('vertical-align:')[0]
  paint(p,style.includes('margin-top:')?style:style+'margin:0;')
  p.append(...cell.childNodes);cell.append(p)
 }
 // Word may discard colgroup and shrink the citation column when importing HTML.
 for(const table of all('table',root)){
  if(!table.tHead?.querySelector('.mdw-citation'))continue
  const widths=all(':scope > colgroup > col',table).map(col=>col.style.width)
  if(!widths.length||widths.some(w=>!w.endsWith('%'))||table.querySelector('[colspan],[rowspan]'))continue
  for(const row of table.rows){
   if(row.cells.length!==widths.length)continue
   Array.from(row.cells).forEach((cell,i)=>{
    cell.setAttribute('width',widths[i])
    paint(cell,'width:'+widths[i]+';'+cell.getAttribute('style'))
   })
  }
 }
 wordParagraphs(root)
 if(!root.querySelector('math'))return t.innerHTML
 const branches=await officeBranches(root,latin)
 cleanWordMath(root)
 let index=0
 return t.innerHTML.replace(/<math\b[^>]*>.*?<\/math>/gs,original=>{
  const body=branches[index++]
  return body?'<!--[if gte msEquation 12]><m:oMath>'+body+'</m:oMath><![endif]--><![if !msEquation]>'+original+'<![endif]>':original
 })
}
function plainText(html){
 const t=document.createElement('template');t.innerHTML=html
 for(const m of all('math',t.content))m.replaceWith(m.querySelector('annotation')?.textContent??m.textContent)
 for(const el of all('br,p,div,h1,h2,h3,h4,h5,h6,li,tr,table,blockquote,section',t.content))el.after('\n')
 for(const td of all('td,th',t.content))if(td.nextElementSibling)td.after('\t')
 return t.content.textContent.replace(/[ \t]+\n/g,'\n').replace(/\n{3,}/g,'\n\n').trim()
}
