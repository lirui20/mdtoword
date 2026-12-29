'use strict'

const conversionKey='conversion-v1'
let conversionMode='copy',wordDestination=null

function showConversionMode(){
 const inserting=conversionMode==='word',target=by('wordDestination')
 const name=wordDestination?.name||'选择 Word 文档'
 const path=wordDestination?.path||name
 by('convert').textContent=inserting?'转换并插入 Word':'转换并复制'
 by('convert').title=inserting&&wordDestination?.name?'插入到 '+path+' 的当前光标处':''
 by('copyChoice').setAttribute('aria-checked',String(!inserting))
 by('insertWord').setAttribute('aria-checked',String(inserting))
 target.hidden=!inserting
 by('sourceSpace').hidden=inserting
 target.querySelector('span').textContent=name
 target.title=path+' · 点击切换 Word 文档'
 by('switchWord').title=wordDestination?.name?'上次选择 · '+path:'仅选择目标文档，不插入内容'
}

function rememberConversion(mode,item){
 conversionMode=mode
 if(item){
  // Never cache a selection. Each use needs a fresh Word range and current permissions.
  const {name,path,pid,handle}=item
  wordDestination={name,path,pid,handle}
 }
 showConversionMode()
 if(!verify)try{
  // A new untitled window can have exactly the same name after a restart.
  const target=wordDestination&&!wordDestination.path?{unsaved:true}:wordDestination
  localStorage.setItem(conversionKey,JSON.stringify({mode,target}))
 }catch{}
}

function restoreConversion(testing){
 conversionMode='copy';wordDestination=null
 if(!testing)try{
  const saved=JSON.parse(localStorage.getItem(conversionKey))
  const t=saved?.target
  if(t?.path&&typeof t.path==='string'&&typeof t.name==='string')wordDestination=t
  else if(t)wordDestination={unsaved:true}
  if(saved?.mode==='word')conversionMode='word'
 }catch{}
 showConversionMode()
}

function findWordDestination(rows,previous=wordDestination){
 if(!previous||previous.unsaved)return null
 const sameWindow=rows.find(row=>row.handle&&row.handle===previous.handle&&row.pid===previous.pid&&
  row.name===previous.name&&row.path===previous.path)
 if(sameWindow)return sameWindow
 if(!previous.path)return null
 const sameFile=rows.filter(row=>row.path===previous.path)
 return sameFile.length===1?sameFile[0]:null
}

function chooseWordTarget(items,request,switchOnly=false){
 const match=findWordDestination(items)
 if(!switchOnly){
  if(match&&!match.reason)return Promise.resolve(match)
  if(!wordDestination&&items.length===1&&!items[0].reason)return Promise.resolve(items[0])
 }
 const dialog=by('wordDialog'),list=by('wordList'),help=by('wordHelp')
 const refresh=by('wordRefresh'),confirm=by('wordConfirm')
 confirm.textContent=switchOnly?'设为目标文档':'插入到光标处'
 return new Promise(resolve=>{
  let selected=null,accepted=null,preferred=wordDestination
  function show(rows){
   selected=null
   confirm.disabled=true
   list.replaceChildren()
   const current=findWordDestination(rows),pick=findWordDestination(rows,preferred)||(!preferred?rows[0]:null)
   help.textContent=!rows.length?'请在桌面版 Word 中打开文档，单击插入位置，再刷新列表。':
    switchOnly?'只切换目标文档。下次点击主按钮时，将插入到该文档的最新光标处。':
    wordDestination&&!current?'上次的目标文档已关闭或无法确认，请重新选择。':
    '确认后会记住此文档。下次直接点击主按钮即可插入。'
   by('wordTitle').textContent=!rows.length?'未找到 Word 文档':switchOnly?'切换 Word 文档':'选择 Word 文档'
   rows.forEach((item,index)=>{
    const row=document.createElement('label'),radio=document.createElement('input')
    const description=document.createElement('span')
    const line=(type,text,cls='')=>{
     const node=document.createElement(type)
     node.textContent=text;node.className=cls;description.append(node)
    }
    radio.type='radio';radio.name='wordTarget';radio.disabled=!!item.reason
    const same=rows.filter(x=>x.name===item.name&&x.path===item.path).length>1
    const title=item.name||'Word 窗口'
    const badge=item===current?'　上次选择':!index&&!item.reason?'　最近使用':''
    line('strong',title+(same?' · 窗口 '+(index+1):'')+(item.page?' · 第 '+item.page+' 页':'')+badge)
    if(item.path)line('small',item.path)
    else if(item.handle)line('small','尚未保存')
    if(item.reason)line('small',item.reason,'unavailable')
    radio.onchange=()=>{selected=preferred=item;confirm.disabled=false}
    if(item===pick&&!item.reason){radio.checked=true;radio.onchange()}
    row.append(radio,description);list.append(row)
   })
  }
  dialog.onclose=()=>{
   dialog.onclose=refresh.onclick=confirm.onclick=by('wordCancel').onclick=null
   list.replaceChildren();refresh.disabled=false
   resolve(accepted)
  }
  by('wordCancel').onclick=()=>dialog.close()
  confirm.onclick=()=>{if(selected){accepted=selected;dialog.close()}}
  refresh.onclick=async()=>{
   refresh.disabled=confirm.disabled=true
   selected=null;list.replaceChildren();help.textContent='正在读取 Word 窗口…'
   const handler=refresh.onclick
   try{
    const rows=await request('word_targets')
    if(dialog.open&&handler===refresh.onclick)show(rows)
   }catch(e){
    if(dialog.open&&handler===refresh.onclick)help.textContent=e.message||String(e)
   }finally{if(handler===refresh.onclick)refresh.disabled=false}
  }
  show(items)
  dialog.showModal()
 })
}

function runConversion(request=api){
 return conversionMode==='word'?insertIntoWord(request):job(()=>convertSource())
}

// A .doc may display editable math until the first save. Warn before writing,
// once per document window in this session if the user elects to continue.
const legacyAllowed=new Set()
async function confirmLegacyMath(target,html){
 if(!/\.doc$/i.test(target.path||target.name)||!/<math[\s>]/i.test(html))return true
 const key=JSON.stringify([target.pid,target.handle,target.path,target.name])
 if(legacyAllowed.has(key))return true
 const dialog=by('legacyWord')
 by('legacyName').textContent=target.name
 dialog.returnValue=''
 const accepted=await new Promise(resolve=>{
  dialog.onclose=()=>{dialog.onclose=null;resolve(dialog.returnValue==='insert')}
  dialog.showModal()
 })
 if(accepted)legacyAllowed.add(key)
 return accepted
}

function insertIntoWord(request=api,switchOnly=false){
 return job(async()=>{
  if(!switchOnly&&!src.value.trim()){notice('请先输入 Markdown',true);return}
  const original=statusBar.textContent,ver=version
  statusBar.textContent='正在读取 Word 窗口…'
  const readOnly=src.readOnly
  try{
   const rows=await request('word_targets')
   const target=await chooseWordTarget(rows,request,switchOnly)
   if(ver!==version){notice('内容已修改，请重新插入',true);return}
   if(!target){statusBar.textContent=original;return}
   rememberConversion('word',target)
   if(switchOnly){
    statusBar.textContent=original
    notice('已选择「'+target.name+'」，下次转换时插入')
    return
   }
   src.readOnly=true
   await convertSource(target,request)
  }catch(e){
   const msg=e.message||String(e)
   statusBar.textContent=msg;notice(msg,true)
  }finally{src.readOnly=readOnly}
 })
}

function initConvertMenu(testing){
 restoreConversion(testing)
 const group=by('convertActions'),more=by('convertMore'),menu=by('convertMenu')
 const choices=all('button',menu)
 function toggle(open){
  menu.hidden=!open
  more.setAttribute('aria-expanded',String(open))
  if(open)by(conversionMode==='word'?'copyChoice':'insertWord').focus()
 }
 more.onclick=()=>toggle(menu.hidden)
 by('copyChoice').onclick=()=>{
  toggle(false);rememberConversion('copy')
  if(src.value.trim())return by('convert').onclick()
 }
 by('insertWord').onclick=()=>{
  toggle(false)
  if(!src.value.trim()){rememberConversion('word');return}
  return insertIntoWord()
 }
 by('switchWord').onclick=by('wordDestination').onclick=()=>{
  toggle(false);return insertIntoWord(api,true)
 }
 group.addEventListener('keydown',e=>{
  if(e.key==='Escape'&&!menu.hidden){
   e.preventDefault();toggle(false);more.focus()
  }else if(['ArrowDown','ArrowUp'].includes(e.key)){
   e.preventDefault()
   if(menu.hidden){toggle(true);return}
   const i=choices.indexOf(document.activeElement)
   choices[(i+(e.key==='ArrowDown'?1:-1)+choices.length)%choices.length].focus()
  }
 })
 document.addEventListener('pointerdown',e=>{
  if(!menu.hidden&&e.target!==more&&!more.contains(e.target)&&!menu.contains(e.target))toggle(false)
 })
 group.addEventListener('focusout',e=>{if(!group.contains(e.relatedTarget))toggle(false)})
 window.addEventListener('blur',()=>toggle(false))
}
