'use strict'

// Read only the rendered document. Keep inline formatting inside a word,
// and keep paragraph/table boundaries out of both character totals.
const resultBreaks=new Set('p div section article h1 h2 h3 h4 h5 h6 br hr pre blockquote li dt dd tr th td caption figcaption figure'.split(' '))
const resultSkip='annotation,annotation-xml,mphantom,style,script,[hidden],.pageNo,thead[data-repeat],.source-row,.edit-actions,.formula-title,.live-math,.number-hint,input,button,textarea'
function resultStats(root){
 const parts=[]
 let formulas=0
 function read(n,math=false,pre=false){
  if(n.nodeType===3){
   // Inside equations, ellipses and Greek symbols belong to the math run.
   const value=math?n.data.replace(/…/g,'⋯'):n.data
   parts.push(pre?value:value.replace(/[\t\r\n ]+/g,' '))
   return
  }
  if(n.nodeType===1&&n.matches(resultSkip))return
  const tag=n.localName,block=resultBreaks.has(tag)
  if(block)parts.push('\n')
  if(tag==='math'){formulas++;math=true}
  if(tag==='pre')pre=true
  // Word counts equation operands. Fraction bars, radicals, accents
  // and large operators are structural in Office Math.
  if(math&&tag==='mo'&&/^[∑∏∫∬∭∮¯]$/.test(n.textContent))return
  for(let child=n.firstChild;child;child=child.nextSibling){
   if(math&&child.nodeType===3&&!child.data.trim()&&tag!=='mtext')continue
   read(child,math,pre)
  }
  if(block)parts.push('\n')
 }
 read(root)
 const text=parts.join('').replace(/[\u200b-\u200f\u2060-\u2064\ufeff]/g,'')
  .replace(/ *\n+ */g,'\n').trim()
 let asian=0,words=0,chars=0,spaces=0,inWord=false
 for(const ch of text){
  if(/\s/u.test(ch)){
   if(ch!=='\n'&&ch!=='\r')spaces++
   inWord=false
   continue
  }
  chars++
  if(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}“”‘’…·\u3001-\u303f\uff01-\uff60]/u.test(ch)){
   asian++;words++;inWord=false
  }else if(/[—–]/u.test(ch))inWord=false
  else if(!inWord){words++;inWord=true}
 }
 return {words,chars,withSpaces:chars+spaces,asian,formulas}
}
const wordButton=by('wordCount')
let renderedCounts=null
function updateResultCount(main){
 renderedCounts=main?resultStats(main):null
 wordButton.disabled=!renderedCounts
 const [words,chars]=wordButton.querySelectorAll('b')
 words.textContent=renderedCounts?.words.toLocaleString('zh-CN')??'—'
 chars.textContent=renderedCounts?.chars.toLocaleString('zh-CN')??'—'
 wordButton.title=renderedCounts?'字符数不计空格，点击查看全文和预览选区统计':'转换后查看字数统计'
}
function previewSelectionStats(){
 const s=activeFrame?.contentWindow.getSelection()
 if(!s?.rangeCount||s.isCollapsed)return null
 const range=s.getRangeAt(0),parent=range.commonAncestorContainer
 const el=parent.nodeType===1?parent:parent.parentElement
 if(el?.closest(resultSkip))return null
 return resultStats(range.cloneContents())
}
wordButton.onmousedown=e=>e.preventDefault()
action('wordCount',()=>{
 if(!renderedCounts)return
 const selected=previewSelectionStats()
 const labels={words:'字数',chars:'字符数（不计空格）',withSpaces:'字符数（计空格）',asian:'亚洲语言字符数',formulas:'公式'}
 by('countRows').replaceChildren(...Object.entries(labels).map(([key,label])=>{
  const row=document.createElement('tr')
  for(const value of [label,renderedCounts[key],selected?.[key]??'—'])row.insertCell().textContent=value
  return row
 }))
 by('counts').showModal()
})
by('closeCounts').onclick=()=>by('counts').close()

const findBar=by('findBar'),query=by('query'),replacement=by('replacement')
let hits=[],hit=-1,searchStart=0
function editorTextChanged(){
 if(!findBar.hidden)search(src.selectionStart,false)
}
function showReplace(open){
 by('replaceRow').hidden=!open
 const toggle=by('expandReplace')
 toggle.setAttribute('aria-expanded',String(open))
 toggle.textContent=open?'⌄':'›'
}
function openFind(replace){
 const selected=src.value.slice(src.selectionStart,src.selectionEnd)
 if(selected&&!selected.includes('\n')&&selected.length<512)query.value=selected
 searchStart=src.selectionStart
 findBar.hidden=false;showReplace(replace)
 by('findOpen').classList.add('active')
 query.focus();query.select()
 search(searchStart,true)
}
function closeFind(){
 findBar.hidden=true;by('findOpen').classList.remove('active')
 CSS.highlights?.delete('search-hit')
 hits=[];hit=-1
 src.focus({preventScroll:true})
}
function findShortcut(e){
 if(e.isComposing||e.altKey||document.querySelector('dialog[open]'))return
 const k=e.key.toLowerCase()
 if(e.ctrlKey&&(k==='f'||k==='h')){
  e.preventDefault();openFind(k==='h')
 }else if(k==='f3'){
  e.preventDefault()
  if(findBar.hidden)openFind(false)
  else stepHit(e.shiftKey?-1:1)
 }else if(k==='escape'&&!findBar.hidden&&e.currentTarget===window){
  e.preventDefault();closeFind()
 }
}
window.addEventListener('keydown',findShortcut,true)
action('findOpen',()=>openFind(true))
action('findClose',closeFind)
action('expandReplace',()=>showReplace(by('replaceRow').hidden))
function renderHits(){
 const n=hits.length
 by('hits').textContent=!query.value?'':n?(hit+1)+' / '+n:'无匹配'
 for(const id of ['matchPrev','matchNext','replaceOne','replaceAll'])by(id).disabled=!n
}
function search(pos,select){
 const term=query.value
 hits=[];hit=-1
 by('replaceStatus').textContent=''
 if(term){
  const pattern=new RegExp(term.replace(/[.*+?^$()|[\]\\]/g,'\\$&'),by('matchCase').checked?'gu':'giu')
  for(const m of src.value.matchAll(pattern))hits.push(m.index)
  if(hits.length)hit=Math.max(0,hits.findIndex(i=>i>=pos))
 }
 renderHits()
 if(select&&hit>=0)selectHit()
 else{
  CSS.highlights?.delete('search-hit')
  if(select)src.setSelectionRange(pos,pos)
 }
}
function paintMatch(){
 if(!CSS.highlights)return
 CSS.highlights.delete('search-hit')
 if(findBar.hidden||hit<0||src.selectionStart!==hits[hit]||editor.classList.contains('plain'))return
 const prefix=src.value.slice(0,hits[hit])
 const row=mirror.children[prefix.split('\n').length-1]
 if(!row)return
 let start=prefix.length-prefix.lastIndexOf('\n')-1,end=start+query.value.length
 const range=document.createRange(),walker=document.createTreeWalker(row,NodeFilter.SHOW_TEXT)
 for(let n=walker.nextNode();n;n=walker.nextNode()){
  if(start>=0&&start<n.length)range.setStart(n,start)
  if(end<=n.length){
   range.setEnd(n,end)
   CSS.highlights.set('search-hit',new Highlight(range))
   const rect=range.getBoundingClientRect(),box=src.getBoundingClientRect()
   if(rect.top<box.top||rect.bottom>box.bottom){
    src.scrollTop+=rect.top-box.top-box.height*.4;syncScroll()
   }
   break
  }
  start-=n.length;end-=n.length
 }
}
function selectHit(){
 const at=hits[hit]
 if(at==null)return
 src.setSelectionRange(at,at+query.value.length)
 renderHits();paintMatch()
}
function stepHit(step){
 if(!hits.length)return
 hit=(hit+step+hits.length)%hits.length
 selectHit()
}
function replaceMatches(allMatches){
 if(hit<0||locked)return
 const before=src.value,at=hits[hit],term=query.value,value=replacement.value
 const a=src.selectionStart,b=src.selectionEnd,top=src.scrollTop
 if(!allMatches&&(a!==at||b!==at+term.length)){selectHit();return}
 const positions=allMatches?hits:[at]
 const parts=[]
 let end=0
 for(const i of positions){parts.push(before.slice(end,i),value);end=i+term.length}
 parts.push(before.slice(end))
 const after=parts.join(''),caret=positions[0]+value.length
 if(before!==after){
  rememberEdit({before,after,a,b,top,caret})
  src.value=after;src.setSelectionRange(caret,caret);src.scrollTop=top
  changed({inputType:'insertReplacementText'})
 }else search(at+term.length,false)
 if(!allMatches&&hit>=0)selectHit()
 by('replaceStatus').textContent=before===after?'内容相同':'已替换 '+positions.length+' 处，可撤销'
 if(document.activeElement!==replacement)src.focus({preventScroll:true})
}
query.oninput=by('matchCase').onchange=()=>search(searchStart,true)
findBar.addEventListener('keydown',e=>{
 if(e.isComposing||e.key!=='Enter'||e.target.tagName!=='INPUT')return
 e.preventDefault()
 if(e.target===replacement)replaceMatches(false)
 else stepHit(e.shiftKey?-1:1)
})
action('matchPrev',()=>stepHit(-1))
action('matchNext',()=>stepHit(1))
action('replaceOne',()=>replaceMatches(false))
action('replaceAll',()=>replaceMatches(true))
