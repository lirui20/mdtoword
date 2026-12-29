'use strict'

const conversionKey='conversion-v1'
let conversionMode='copy',wordDestination=null,wordPreview=null

function wordSettings(){return JSON.stringify([options(),overrides])}
function currentWordPreview(){
 return conversionMode==='word'&&wordPreview&&wordPreview.ver===version&&
  wordPreview.frame===activeFrame&&previewKey&&!linked&&!output&&
  wordPreview.text===src.value&&wordPreview.settings===wordSettings()
}
function updateWordInsert(){
 const button=by('confirmInsert')
 button.hidden=conversionMode!=='word'||!!output
 button.disabled=locked||!currentWordPreview()
 button.title=!currentWordPreview()?'请先在左侧点击「转换并预览」':
  wordDestination&&!wordDestination.unsaved?'插入到「'+(wordDestination.path||wordLabel(wordDestination))+'」的当前光标处':
  '选择 Word 文档并插入已预览的内容'
}

// Labels are for display only. Preserve Word's raw name, path and window
// identity for matching and for the final check before writing.
function wordLabel(item){
 const path=item.path?.trim(),name=item.name?.trim()
 if(!path&&item.handle)return '临时文档'
 return name||path?.split(/[\\/]/).pop()||'Word 窗口'
}

function showConversionMode(){
 const inserting=conversionMode==='word',target=by('wordDestination')
 const selected=wordDestination&&!wordDestination.unsaved
 const name=selected?wordLabel(wordDestination):'选择 Word 文档'
 const path=wordDestination?.path||[name,wordDestination?.name?.trim()].filter(Boolean).join(' · ')
 by('convert').textContent=inserting?'转换并预览':'转换并复制'
 by('convert').title=inserting?'仅生成预览，核对后在右侧确认插入 Word':''
 by('copyChoice').setAttribute('aria-checked',String(!inserting))
 by('insertWord').setAttribute('aria-checked',String(inserting))
 target.hidden=!inserting
 by('sourceSpace').hidden=inserting
 target.querySelector('span').textContent=name
 target.title=path+' · 点击切换 Word 文档'
 by('switchWord').title=selected?'上次选择 · '+path:'仅选择目标文档，不插入内容'
 updateWordInsert()
}

function rememberConversion(mode,item){
 if(mode!==conversionMode)wordPreview=null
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
 conversionMode='copy';wordDestination=null;wordPreview=null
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
 if(!switchOnly&&match&&!match.reason)return Promise.resolve(match)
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
    switchOnly?'这里只选择目标文档。核对预览后，点击右侧「确认插入 Word」。':
    wordDestination&&!current?'上次的目标文档已关闭或无法确认，请重新选择。':
    '请核对目标文档和光标位置。下次确认插入时将使用这份文档。'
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
    const title=wordLabel(item)
    const badge=item===current?'　上次选择':!index&&!item.reason?'　最近使用':''
    line('strong',title+(same?' · 窗口 '+(index+1):'')+(item.page?' · 第 '+item.page+' 页':'')+badge)
    if(item.path)line('small',item.path)
    else if(item.handle)line('small',[item.name?.trim(),'尚未保存'].filter(Boolean).join(' · '))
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

// A .doc may display editable math until the first save. Warn before writing,
// once per document window in this session if the user elects to continue.
const legacyAllowed=new Set()
async function confirmLegacyMath(target,hasMath){
 if(!/\.doc$/i.test(target.path||target.name)||!hasMath)return true
 const key=JSON.stringify([target.pid,target.handle,target.path,target.name])
 if(legacyAllowed.has(key))return true
 const dialog=by('legacyWord')
 by('legacyName').textContent=wordLabel(target)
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
  if(!switchOnly&&!currentWordPreview()){notice('请先转换并预览最新内容',true);return}
  const original=statusBar.textContent,ver=version
  statusBar.textContent='正在读取 Word 窗口…'
  const readOnly=src.readOnly
  try{
   const rows=await request('word_targets')
   const target=await chooseWordTarget(rows,request,switchOnly)
   if(ver!==version||(!switchOnly&&!currentWordPreview())){notice('内容已修改，请重新预览',true);return}
   if(!target){statusBar.textContent=original;return}
   rememberConversion('word',target)
   if(switchOnly){
    statusBar.textContent=original
    notice('已选择「'+wordLabel(target)+'」，确认插入后才会写入')
    return
   }
   src.readOnly=true
   if(!await confirmLegacyMath(target,wordPreview.hasMath)){
    statusBar.textContent='已取消插入 · 可另存为 .docx 后切换目标文档'
    return
   }
   if(!currentWordPreview()){statusBar.textContent='内容已修改，请重新预览';return}
   const {args}=build(wordPreview.text,'docx')
   // Consume the preview before the write. A double click or uncertain COM
   // response must never send the same insertion twice.
   wordPreview=null
   statusBar.textContent='正在插入 Word…'
   const result=await request('word_insert',{...args,target})
   const name=wordLabel(target)
   statusBar.textContent='已插入 · '+name
   notice('已插入「'+name+'」'+(result.moved?'，可在 Word 中按 Ctrl+Z 撤销':'，请在 Word 中确认光标位置'))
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
 function chooseMode(mode){
  toggle(false);rememberConversion(mode)
  if(mode==='word')showTab(false)
  statusBar.textContent=mode==='copy'?'点击「转换并复制」复制内容':
   currentWordPreview()?'预览就绪 · 尚未插入':'请先转换并预览，再确认插入'
 }
 by('copyChoice').onclick=()=>chooseMode('copy')
 by('insertWord').onclick=()=>chooseMode('word')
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
