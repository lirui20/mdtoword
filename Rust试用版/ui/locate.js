'use strict'

// The preview is rebuilt on conversion. Keep links in memory, outside the HTML
// used for copying and exporting. Index only when the user asks to navigate.
let locator=null,requestedOffset=null
function updateLocator(){
 const unavailable=locked||!!output||!!activeFrame?.hidden||!/^markdown(?:[+-]|$)/.test(by('format').value.trim()||'markdown')
 by('toPreview').disabled=unavailable||!src.value.trim()
 by('toSource').disabled=unavailable||!previewKey||!locator
}
function resetLocator(){
 locator=null
 requestedOffset=null
}
function finishLocator(){
 const pos=requestedOffset
 requestedOffset=null
 if(pos!=null)locator?.forward(pos)
}
for(const button of by('locator').children)button.onmousedown=e=>e.preventDefault()
action('toPreview',async()=>{
 if(activeFrame?.contentDocument.querySelector('main textarea,main input'))return notice('请先完成或取消右侧编辑',true)
 const pos=src.selectionDirection==='backward'?src.selectionStart:src.selectionEnd
 if(locator&&previewKey)return locator.forward(pos)
 requestedOffset=pos
 if(rendering?.ver===version)return
 clearTimeout(refreshTimer)
 statusBar.textContent='正在更新预览并定位…'
 await refresh()
})
action('toSource',()=>locator?.backward())

// Ignore formatting and whitespace but retain UTF-16 offsets for textarea/Range.
// A formula or image occupies one position regardless of its rendered size.
function sourceIndex(raw,base,targets){
 const keys=[],offsets=[],ends=[]
 function add(key,start,end){
  keys.push(key);offsets.push(base+start);ends.push(base+end)
 }
 function text(value,start){
  for(const m of value.matchAll(/[\p{L}\p{N}\p{So}]/gu))add(m[0][0],start+m.index,start+m.index+m[0].length)
 }
 let from=0
 // Let the tokenizer see inline math inside a level-one heading, too.
 for(const m of raw.replace(/^#(?=[ \t])/gm,' ').matchAll(tokenRE)){
  const g=m.groups
  const math=g.inline||g.eq||g.code&&/^ *[\x60~]+math\b/.test(m[0])
  if(!math&&!g.fig&&!g.ref)continue
  text(raw.slice(from,m.index),from)
  from=m.index+m[0].length
  if(math||g.fig)add(math?'\x01':'\x02',m.index,from)
  if(g.fig)text(g.alt,m.index+m[0].indexOf('[')+1)
  if(g.ref){
   const ref=targets.get(g.ref.split('{')[1].slice(0,-1))||''
   for(const ch of ref)if(/[\p{L}\p{N}]/u.test(ch))add(ch,m.index,from)
  }
 }
 text(raw.slice(from),from)
 return {keys:keys.join(''),offsets,ends}
}

// Resynchronize around generated numbers, changed captions and hidden markup.
// Match in document order, so identical paragraphs keep distinct destinations.
function alignPositions(source,view,visit){
 let i=0,j=0
 while(i<source.length&&j<view.length){
  if(source[i]===view[j]){visit(i++,j++);continue}
  const a=source.slice(i,i+128),b=view.slice(j,j+128)
  let best=Infinity,skipA=1,skipB=1
  for(let k=0;k<Math.min(a.length,b.length,24,best);k++){
   const width=Math.min(5,a.length-k,b.length-k)
   const x=a.indexOf(b.slice(k,k+width)),y=b.indexOf(a.slice(k,k+width))
   if(x>=0&&x+k<best){best=x+k;skipA=x;skipB=k}
   if(y>=0&&k+y<best){best=k+y;skipA=k;skipB=y}
  }
  i+=skipA;j+=skipB
 }
}
function buildLocatorIndex(main,meta,edit){
 const points=[],nodes=new WeakMap()
 function index(root,raw,base){
  // A trailing Markdown caption is displayed before the table. Match it
  // independently so a caption or its inline math cannot shift subsequent rows.
  if(root.localName!=='caption'&&root.querySelector('caption')){
   const captions=all('caption',root)
   const titles=captionGroups(raw).map(g=>g[3]).filter(Boolean)
   if(captions.length===titles.length)for(const [i,[start,line]] of titles.entries()){
    const title=line.replace(/^(?:Table)?:/,'').trimStart().replace(/\{#tbl:[^}]+\}\s*$/,'')
    index(captions[i],title,base+start+line.indexOf(title))
    raw=raw.slice(0,start)+' '.repeat(line.length)+raw.slice(start+line.length)
   }
  }
  const source=sourceIndex(raw,base,meta.targets)
  const keys=[],items=[]
  function scan(node){
   if(node.nodeType===3){
    for(const m of node.data.matchAll(/[\p{L}\p{N}\p{So}]/gu)){
     keys.push(m[0][0]);items.push({node,offset:m.index})
    }
    return
   }
   if(node.nodeType!==1||node.matches('nav,header,.pageNo,thead[data-repeat],.md2word-equation td:last-child'))return
   if(node.localName==='caption'&&node!==root&&nodes.has(node))return
   if(node.matches('math,img')){
    keys.push(node.localName==='math'?'\x01':'\x02');items.push({node,offset:0})
    return
   }
   for(const child of node.childNodes)scan(child)
  }
  scan(root)
  alignPositions(source.keys,keys.join(''),(i,j)=>{
   const point=items[j]
   point.pos=source.offsets[i];point.end=source.ends[i]
   points.push(point)
   const node=point.node
   let list=nodes.get(node)
   if(!list){
    list=[];nodes.set(node,list)
    for(let el=node.parentElement;el&&!el.matches('main,.content,.paper,.sheet')&&!nodes.has(el);el=el.parentElement)
     nodes.set(el,list)
   }
   list.push(point)
  })
 }
 if(edit){
  for(const box of main.children){
   const block=meta.spans[Number(box.className.slice(4))]
   if(block)index(box,block.raw,block.a)
  }
 }else index(main,src.value,0)
 points.sort((a,b)=>a.pos-b.pos)
 function fromSource(pos){
  let lo=0,hi=points.length
  while(lo<hi){
   const mid=(lo+hi)>>1
   if(points[mid].pos<pos)lo=mid+1
   else hi=mid
  }
  const before=points[lo-1],after=points[lo]
  if(!before||!after)return before||after
  if(after.pos===pos)return after
  if(before.end>pos||src.value.slice(pos,after.pos).includes('\n'))return before
  return after
 }
 function fromPreview(el,x,y){
  const d=main.ownerDocument
  const repeated=el.closest('thead[data-repeat]')
  if(repeated){
   const table=repeated.closest('table'),id=table.dataset.logicalTable
   const first=main.querySelector('table[data-logical-table="'+id+'"]')
   el=first?.tHead?.rows[0]?.cells[el.closest('th,td')?.cellIndex]||first||el
  }
  const object=el.closest('math,img,.md2word-equation')
  if(object)return nodes.get(object)?.[0]
  const range=d.caretRangeFromPoint(x,y)
  if(range&&el.contains(range.startContainer)&&range.startContainer.nodeType===3){
   const list=nodes.get(range.startContainer)
   if(list)return list.find(p=>p.offset>=range.startOffset)||list.at(-1)
  }
  return nodes.get(el)?.[0]
 }
 return {fromSource,fromPreview,points}
}

function revealSource(pos,focus){
 const prefix=src.value.slice(0,pos),line=prefix.split('\n').length
 if(focus)src.focus({preventScroll:true})
 src.setSelectionRange(pos,pos)
 mark(line)
 syncScroll()
 const row=mirror.children[line-1]
 if(!row||editor.classList.contains('plain'))return
 // The caret may be several screens down a single soft-wrapped line.
 let column=pos-prefix.lastIndexOf('\n')-1
 const walker=document.createTreeWalker(row,NodeFilter.SHOW_TEXT)
 for(let n=walker.nextNode();n;n=walker.nextNode()){
  if(column>n.length){column-=n.length;continue}
  const range=document.createRange()
  range.setStart(n,column);range.collapse(true)
  const r=range.getBoundingClientRect(),box=src.getBoundingClientRect()
  if(r.height&&(r.top<box.top+15||r.bottom>box.bottom-15)){
   src.scrollTop+=r.top-box.top-box.height*.4;syncScroll()
  }
  break
 }
}

function previewRange(point){
 const {node,offset}=point
 if(node.nodeType===1)return node
 const range=node.ownerDocument.createRange()
 range.setStart(node,offset);range.setEnd(node,offset+(node.data.codePointAt(offset)>65535?2:1))
 return range
}
function attachLocator(frame,main,meta,ver,edit){
 locator=null
 if(output||!meta.spans)return
 const w=frame.contentWindow,d=frame.contentDocument
 let index,last,flash
 const getIndex=()=>index??=buildLocatorIndex(main,meta,edit)
 const current=()=>frame===activeFrame&&ver===version&&previewKey&&!frame.hidden
 function show(point){
  if(!point)return notice('没有找到对应的预览内容',true)
  last=point
  const range=previewRange(point),rect=range.getBoundingClientRect()
  const x=rect.left+rect.width/2,y=rect.top+rect.height/2
  w.scrollBy(x<w.innerWidth*.1||x>w.innerWidth*.9?x-w.innerWidth/2:0,y-w.innerHeight*.42)
  const el=point.node.nodeType===1?point.node:point.node.parentElement
  const target=el.closest('.md2word-equation,math,img,td,th,p,li,pre,h1,h2,h3,h4,h5,h6,caption,figcaption')||el
  // Highlight the precise character as well as its paragraph. Do not wrap
  // text nodes or alter the user's current clipboard selection.
  if(w.CSS.highlights&&w.Highlight){
   const highlights=w.CSS.highlights
   highlights.delete('located')
   if(point.node.nodeType===3){
    const hit=new w.Highlight(range)
    highlights.set('located',hit)
    w.setTimeout(()=>{if(highlights.get('located')===hit)highlights.delete('located')},1800)
   }
  }
  flash?.cancel()
  flash=target.animate([
   {backgroundColor:'#ffdf83ad',outline:'2px solid #e7a021',outlineOffset:'2px'},
   {backgroundColor:'#ffdf8300',outline:'2px solid transparent',outlineOffset:'2px'}
  ],{duration:1800,easing:'ease-in'})
 }
 function clicked(e){
  if(!current()||e.target.closest('button,input,textarea,.edit-actions,.formula-editor,#copyMenu')||main.querySelector('textarea,input'))return
  const point=getIndex().fromPreview(e.target,e.clientX,e.clientY)
  if(point)last=point
  return point
 }
 main.addEventListener('click',clicked,true)
 main.addEventListener('dblclick',e=>{
  if(e.target.closest('button,input,textarea,.edit-actions,.formula-editor'))return
  if(!current()){
   e.stopPropagation()
   if(frame===activeFrame&&!output&&!locked)notice('原文已变化，请先点右箭头更新预览',true)
   return
  }
  const point=clicked(e)
  if(!point)return
  if(!edit){e.preventDefault();w.getSelection().removeAllRanges()}
  revealSource(point.pos,!edit)
 },true)
 locator={
  forward(pos){
   const top=src.scrollTop
   mark(src.value.slice(0,pos).split('\n').length)
   src.scrollTop=top;syncScroll()
   show(getIndex().fromSource(pos))
  },
  backward(){
   if(!current())return
   if(last&&main.querySelector('textarea,input'))return revealSource(last.pos,true)
   if(last?.node.isConnected){
    const r=previewRange(last).getBoundingClientRect()
    if(r.bottom>=0&&r.top<w.innerHeight)return revealSource(last.pos,true)
   }
   const x=w.innerWidth/2,y=w.innerHeight*.42
   const el=d.elementFromPoint(x,y)
   const map=getIndex()
   let point=el&&map.fromPreview(el,x,y)
   if(!point){
    // Page margins and gaps have no text. Find the nearest rendered line.
    let lo=0,hi=map.points.length
    while(lo<hi){
     const mid=(lo+hi)>>1
     if(previewRange(map.points[mid]).getBoundingClientRect().bottom<y)lo=mid+1
     else hi=mid
    }
    point=map.points[lo]||map.points.at(-1)
   }
   if(point)revealSource(point.pos,true)
  }
 }
}
