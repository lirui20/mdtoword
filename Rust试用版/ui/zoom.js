'use strict'

// Keep zoom in the outer window. A conversion replaces the preview iframe.
const editor=src.parentElement
const sourceZoom=by('sourceZoom'),previewZoom=by('previewZoom')
let sourcePercent=100,previewPercent=100

function showZoom(button,percent){
 button.textContent=percent+'%'
 button.classList.toggle('changed',percent!==100)
}

function zoomWheel(target,change){
 let pending=0,last=-Infinity,direction=0
 target.addEventListener('wheel',e=>{
  if(!e.ctrlKey||e.altKey||!e.deltaY||e.defaultPrevented)return
  e.preventDefault()
  // Respond to the first notch immediately, then group small trackpad deltas.
  const sign=Math.sign(e.deltaY)
  const first=e.timeStamp-last>180||direction!==sign
  direction=sign
  last=e.timeStamp
  pending+=Math.abs(e.deltaY)
  if(!first&&!e.deltaMode&&pending<50)return
  change(-sign*10,e)
  pending=0
 },{passive:false})
}

// Find the logical line or page under the pointer without scanning the document.
function blockAt(blocks,y){
 let lo=0,hi=blocks.length
 while(lo<hi){
  const mid=(lo+hi)>>1
  if(blocks[mid].getBoundingClientRect().top<=y)lo=mid+1
  else hi=mid
 }
 return blocks[Math.max(0,lo-1)]
}

function zoomSource(percent,event){
 percent=Math.max(70,Math.min(200,percent))
 if(percent===sourcePercent)return
 const bounds=src.getBoundingClientRect()
 const y=event?.clientY??bounds.top+bounds.height/2
 syncScroll()
 const line=!editor.classList.contains('plain')&&blockAt(mirror.children,y)
 const old=line&&line.getBoundingClientRect()
 const offset=y-bounds.top
 const fraction=(src.scrollTop+offset)/src.scrollHeight
 sourcePercent=percent
 editor.style.setProperty('--size',15*percent/100+'px')
 editor.style.setProperty('--line',Math.round(28*percent/100)+'px')
 // A new scrollbar changes the wrapping width of both layers.
 syncScroll()
 if(old){
  const now=line.getBoundingClientRect()
  src.scrollTop+=now.top+(y-old.top)*now.height/old.height-y
 }else src.scrollTop=fraction*src.scrollHeight-offset
 syncScroll()
 showZoom(sourceZoom,percent)
}

function scalePreview(w,main){
 if(w.mdPager)w.mdPager.setZoom(previewPercent/100)
 else{
  // Keep the formula controls accessible even in the narrowest window.
  main.style.minWidth='min(420px, 100vw - 44px)'
  main.style.zoom=previewPercent/100
 }
}
function zoomPreview(percent,event){
 percent=Math.max(50,Math.min(300,percent))
 if(percent===previewPercent||!activeFrame||activeFrame.hidden)return
 const w=activeFrame.contentWindow,main=w.document.querySelector('main')
 const x=event?.clientX??w.innerWidth/2,y=event?.clientY??w.innerHeight/2
 const block=blockAt(main.children,y)||main
 const old=block.getBoundingClientRect()
 previewPercent=percent
 scalePreview(w,main)
 const now=block.getBoundingClientRect()
 w.scrollBy(now.left+(x-old.left)*now.width/(old.width||1)-x,
            now.top+(y-old.top)*now.height/(old.height||1)-y)
 showZoom(previewZoom,percent)
}
function attachPreviewZoom(frame,main){
 const w=frame.contentWindow
 previewZoom.hidden=false
 if(previewPercent!==100)scalePreview(w,main)
 zoomWheel(w,(step,e)=>zoomPreview(previewPercent+step,e))
 w.addEventListener('keydown',resetZoom)
}

// A wheel event need not move keyboard focus. Prefer the pane under the pointer.
function resetZoom(e){
 if(!e.ctrlKey||e.altKey||e.shiftKey||e.key!=='0'||document.querySelector('dialog[open]'))return
 const overPreview=activeFrame?.matches(':hover')||previewZoom.matches(':hover')
 const overSource=editor.matches(':hover')||sourceZoom.matches(':hover')
 if(!overSource&&!overPreview&&e.currentTarget===window&&![src,sourceZoom,previewZoom].includes(e.target))return
 e.preventDefault()
 if(overPreview||(!overSource&&e.currentTarget!==window)||e.target===previewZoom)zoomPreview(100)
 else zoomSource(100)
}
zoomWheel(editor,(step,e)=>zoomSource(sourcePercent+step,e))
sourceZoom.onclick=()=>zoomSource(100)
previewZoom.onclick=()=>zoomPreview(100)
window.addEventListener('keydown',resetZoom)
