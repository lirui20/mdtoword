'use strict'

function initSplitter(testing){
 const workspace=by('workspace'),bar=by('splitter'),input=workspace.firstElementChild
 const key='workspace-split',initial=.4
 const css=getComputedStyle(workspace)
 const min=parseFloat(css.getPropertyValue('--input-min')),right=parseFloat(css.getPropertyValue('--preview-min'))
 let ratio=initial,drag=null,raf=0
 if(!testing)try{
  const stored=Number(localStorage.getItem(key))
  if(stored>0&&stored<1)ratio=stored
 }catch{}
 const available=()=>workspace.clientWidth-bar.offsetWidth
 const clamp=(width,total)=>Math.min(total-right,Math.max(min,width))
 function save(){
  if(!testing)try{localStorage.setItem(key,String(ratio))}catch{}
 }
 function updateRange(){
  const total=available()
  if(!bar.offsetWidth||!total)return
  const percent=width=>Math.round(100*width/total)
  bar.setAttribute('aria-valuemin',percent(min))
  bar.setAttribute('aria-valuemax',percent(total-right))
  bar.setAttribute('aria-valuenow',percent(input.offsetWidth))
 }
 // Keep the same source line and preview page in view when text rewraps.
 function anchor(blocks,y){
  const node=blockAt(blocks,y)
  if(!node)return
  const r=node.getBoundingClientRect()
  const part=(y-r.top)/(r.height||1)
  return ()=>{
   if(!node.isConnected)return 0
   const next=node.getBoundingClientRect()
   return next.top+next.height*part-y
  }
 }
 function anchors(){
  const line=!editor.classList.contains('plain')&&anchor(mirror.children,src.getBoundingClientRect().top+12)
  const frame=activeFrame,w=frame?.contentWindow,main=w?.document.querySelector('main')
  const page=main&&anchor(main.children,w.innerHeight*.38)
  return ()=>{
   syncScroll()
   if(line){src.scrollTop+=line();syncScroll()}
   if(page&&frame===activeFrame){
    if(w.mdPager)scalePreview(w,main)
    w.scrollBy(0,page())
   }
  }
 }
 function setRatio(value,restore){
  ratio=value
  workspace.style.setProperty('--split',ratio)
  restore?.()
  updateRange()
 }
 setRatio(ratio)
 new ResizeObserver(updateRange).observe(input)
 function move(){
  raf=0
  if(!drag)return
  const total=available()
  const width=clamp(drag.width+drag.x-drag.start,total)
  setRatio(width/total,drag.restore)
 }
 function finish(cancel=false){
  if(!drag)return
  if(raf){cancelAnimationFrame(raf);raf=0}
  if(cancel)setRatio(drag.original,drag.restore)
  else if(drag.moved){move();save()}
  const id=drag.id
  drag=null
  workspace.classList.remove('dragging')
  if(bar.hasPointerCapture(id))bar.releasePointerCapture(id)
 }
 bar.onpointerdown=e=>{
  if(drag||e.button!==0||!e.isPrimary)return
  e.preventDefault()
  bar.setPointerCapture(e.pointerId)
  drag={id:e.pointerId,start:e.clientX,x:e.clientX,width:input.getBoundingClientRect().width,
   original:ratio,restore:anchors(),moved:false}
  workspace.classList.add('dragging')
 }
 bar.onpointermove=e=>{
  if(drag?.id!==e.pointerId||e.clientX===drag.x)return
  drag.x=e.clientX
  drag.moved=true
  if(!raf)raf=requestAnimationFrame(move)
 }
 bar.onpointerup=e=>{
  if(drag?.id!==e.pointerId)return
  if(e.clientX!==drag.start){drag.x=e.clientX;drag.moved=true}
  finish()
 }
 bar.onpointercancel=bar.onlostpointercapture=e=>{if(drag?.id===e.pointerId)finish(true)}
 window.addEventListener('blur',()=>finish(true))
 window.addEventListener('keydown',e=>{
  if(drag&&e.key==='Escape'){e.preventDefault();finish(true)}
 },true)
 function reset(){setRatio(initial,anchors());save()}
 bar.ondblclick=reset
 bar.onkeydown=e=>{
  if(drag||e.ctrlKey||e.metaKey||e.altKey)return
  if(e.key==='Enter'){e.preventDefault();reset();return}
  const step=e.shiftKey?48:12,total=available()
  const positions={ArrowLeft:input.offsetWidth-step,ArrowRight:input.offsetWidth+step,Home:min,End:total-right}
  if(!Object.hasOwn(positions,e.key))return
  e.preventDefault()
  setRatio(clamp(positions[e.key],total)/total,anchors());save()
 }
}
