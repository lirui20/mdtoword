'use strict'
const src=by('source'),mirror=by('mirror'),statusBar=by('status'),viewer=by('viewer')
const defaults=config.presets['默认文档']
let cfg={...defaults},overrides={},version=0,linked=false,rendering=false,pending=false,refreshTimer=0,output=null,previewKey='',lastMeta=null,locked=false,verify=false
let toastClock,focusLine=0,activeFrame=null,scrollPos=0
function notice(msg,bad=false){
 const t=by('toast')
 const host=document.querySelector('dialog[open]')||document.body
 if(t.parentElement!==host)host.append(t)
 t.hidden=false;t.classList.toggle('bad',bad)
 t.textContent=(bad?'!  ':'✓  ')+String(msg).slice(0,210);clearTimeout(toastClock);toastClock=setTimeout(()=>t.hidden=true,bad?6000:3500)
}
by('toast').onclick=()=>by('toast').hidden=true
function failure(e){notice(e.message||e,true);statusBar.textContent='请检查输入或转换日志';by('log').textContent+='\n'+String(e)}
function action(id,fn){by(id).onclick=async e=>{try{await fn(e)}catch(ex){failure(ex)}}}
const busyIds=['convert','convertMore','insertWord','copyChoice','switchWord','wordDestination','export','edit','run','retry','merge','settings','paste','clear','insert','add','addDir','remove','removeAll','check']
function buttons(){
 for(const id of busyIds)by(id).disabled=locked
 for(const id of ['recursive','same','tree','overwrite','dir','chooseDir','chooseWord','math','format','template','extra','toc','all','outputFiles'])by(id).disabled=locked
 if(!locked)directoryMode()
 by('merge').disabled=locked||!doneFiles.length
 by('export').disabled=locked||(!output&&!src.value.trim())
 by('edit').disabled=locked||!!output
 updateWordInsert()
 by('retry').disabled=locked||!files.some(x=>x.failed)
 by('edit').classList.toggle('primary',linked);by('edit').textContent=linked?'退出编辑':'双向编辑'
 updateLocator()
}
async function job(fn){
 if(locked)return
 locked=true;buttons()
 try{return await fn()}finally{locked=false;buttons()}
}
function showTab(batch){
 by('showPreview').classList.toggle('active',!batch);by('showBatch').classList.toggle('active',batch)
 by('preview').hidden=batch;by('batch').hidden=!batch
}
action('showPreview',()=>showTab(false));action('showBatch',()=>showTab(true))
function syncScroll(){mirror.scrollTop=src.scrollTop;mirror.style.setProperty('--scroll',(src.offsetWidth-src.clientWidth)+'px')}
// Let the native textarea paint immediately. Color the mirror in bounded batches
// after the input event, cancelling any unfinished work on a newer edit.
let paintTimer=0,paintEpoch=0,caretLine=0
function highlight(defer=false){
 editorTextChanged()
 const epoch=++paintEpoch
 clearTimeout(paintTimer)
 const text=src.value
 let inMath=false,fence=false
 function lineHtml(line,i){
 const code=/^ {0,3}(\x60{3,}|~{3,})/.test(line),math=/^\s*(\$\$|\\\[|\\\])/.test(line)
 const cls=(fence||code?'code':inMath||math?'math':/^#{1,6}\s/.test(line)?'head':'')+(focusLine===i+1?' current':'')
 if(code)fence=!fence
 if(!fence&&math&&(!line.startsWith('$$')||line.split('$$').length===2)&&!(/\\\[.*\\\]/.test(line)))inMath=!inMath
 let content=quote(line)
 if(!cls.trim())content=content.replace(/\$[^$\n]+\$|\\\(.*?\\\)|\x60[^\x60]+\x60/g,m=>'<span class="'+(m.startsWith('\x60')?'code':'math')+'">'+m+'</span>')
 return '<div data-line="'+(i+1)+'" class="'+cls+'">'+(content||'<br>')+'</div>'

 }
 const deferred=text.length>0&&(defer||text.length>=8000)
 const editor=src.parentElement
 editor.classList.toggle('plain',deferred)
 function render(){
  if(epoch!==paintEpoch)return
  const lines=text.split('\n')
  let i=0
  function step(){
   if(epoch!==paintEpoch)return
   const start=i,end=deferred?Math.min(lines.length,i+320):lines.length
   let html=''
   for(;i<end;i++)html+=lineHtml(lines[i],i)
   if(!start)mirror.innerHTML=html
   else mirror.insertAdjacentHTML('beforeend',html)
   if(i<lines.length){paintTimer=setTimeout(step,5);return}
   editor.classList.remove('plain')
   if(caretLine){
    const el=mirror.children[caretLine-1]
    if(el&&(el.offsetTop<src.scrollTop||el.offsetTop+el.offsetHeight>src.scrollTop+src.clientHeight))
     src.scrollTop=el.offsetTop-src.clientHeight/3
    caretLine=0
   }
   syncScroll()
   paintMatch()
  }
  step()
 }
 if(deferred)paintTimer=setTimeout(render,70)
 else render()
}
src.onscroll=syncScroll
new ResizeObserver(syncScroll).observe(src)
function mark(line){
 mirror.querySelector('.current')?.classList.remove('current')
 focusLine=line
 if(src.parentElement.classList.contains('plain')){caretLine=line;return}
 const el=mirror.children[line-1];if(!el)return
 el.classList.add('current')
 if(el.offsetTop<src.scrollTop||el.offsetTop+el.offsetHeight>src.scrollTop+src.clientHeight)src.scrollTop=el.offsetTop-src.clientHeight/3
}
function invalidate(){
 resetLocator()
 wordPreview=null
 version++;clearTimeout(refreshTimer);pending=false;previewKey='';updateResultCount();buttons()
}
function reset(){
 by('previewZoom').hidden=true
 activeFrame=null;viewer.replaceChildren();const el=document.createElement('div');el.id='empty'
 el.innerHTML='<strong>等待转换</strong>在左侧粘贴 Markdown，点击下方的转换按钮。';viewer.append(el)
 statusBar.textContent='';by('pages').textContent='A4 快速预览';by('prev').disabled=by('next').disabled=true
}
function changed(e){
 output=null;by('outputFiles').hidden=true;focusLine=0;highlight(e?.inputType==='insertFromPaste');invalidate()
 if(!src.value.trim()){overrides={};reset();return}
 if(linked)queue(240);else statusBar.textContent=conversionMode==='word'?'输入已修改，请重新预览':'输入已修改，请重新转换'
}
src.oninput=changed
// Programmatic textarea replacement is fast for multi-line text, but WebView2
// doesn't put setRangeText edits on its native undo stack. Keep only paste and
// clear boundaries. Ordinary typing, IME and their undo stay in the browser.
const replacements=[],redone=[]
function rememberEdit(op){
 redone.length=0
 replacements.push(op)
 let chars=0
 for(let i=replacements.length-1;i>=0;i--){
  chars+=replacements[i].before.length+replacements[i].after.length
  if(i<replacements.length-1&&(chars>4000000||replacements.length-i>20)){
   replacements.splice(0,i+1);break
  }
 }
}
function showReplacement(start,end,top){
 const text=src.value
 src.setSelectionRange(start,end)
 caretLine=end!==text.length?text.slice(0,end).split('\n').length:0
 changed({inputType:'insertFromPaste'})
 src.scrollTop=top??(end===text.length?src.scrollHeight:src.scrollTop)
}
function undoReplacement(event,redo){
 if(src.readOnly||event.isComposing||!event.cancelable)return
 const from=redo?redone:replacements,to=redo?replacements:redone
 const op=from.at(-1)
 if(!op||src.value!==(redo?op.before:op.after))return
 event.preventDefault()
 to.push(from.pop())
 src.value=redo?op.after:op.before
 if(redo)showReplacement(op.caret,op.caret)
 else showReplacement(op.a,op.b,op.top)
}
src.addEventListener('keydown',e=>{
 if(!(e.ctrlKey||e.metaKey)||e.altKey)return
 const key=e.key.toLowerCase()
 if(key==='z'||key==='y')undoReplacement(e,key==='y'||e.shiftKey)
})
src.addEventListener('beforeinput',e=>{
 if(e.inputType==='historyUndo'||e.inputType==='historyRedo')undoReplacement(e,e.inputType==='historyRedo')
})
src.addEventListener('input',e=>{
 if(!['historyUndo','historyRedo'].includes(e.inputType))redone.length=0
})
function insert(text,clear=false){
 if(src.readOnly||(!clear&&!text))return
 src.focus({preventScroll:true})
 const before=src.value,a=src.selectionStart,b=src.selectionEnd,top=src.scrollTop
 const value=text.replace(/\r\n?/g,'\n')
 src.setRangeText(value,clear?0:a,clear?before.length:b,'end')
 const caret=src.selectionEnd,after=src.value
 if(before!==after)rememberEdit({before,after,a,b,top,caret})
 showReplacement(caret,caret)
}
src.addEventListener('paste',e=>{
 const text=e.clipboardData?.getData('text/plain')
 if(!text||e.defaultPrevented)return
 e.preventDefault()
 insert(text)
})
action('clear',()=>insert('',true))
action('paste',async()=>insert(await api('paste')))
function options(){
 // A custom template can share the handbook's base preset and all its settings.
 const superscriptCitations=profileName===config.handbook&&cfg.preset===config.handbook
 return {math:by('math').checked,format:by('format').value.trim()||'markdown',toc:by('toc').checked,template:by('template').value.trim(),extra:by('extra').value.trim(),cfg,superscriptCitations}
}
function build(text,mode,folder='',rules=overrides){
 const opts=options(),edit=mode==='edit'
 if(!/^markdown(?:[+-]|$)/.test(opts.format)){
  if(edit)throw Error('双向编辑需要使用 Markdown 输入格式')
  return {meta:{},args:{...opts,text,mode,folder}}
 }
 const meta=prepare(text,cfg,rules,mode)
 const problems=meta.issues.filter(x=>/找不到引用|标签重复/.test(x.msg))
 if(problems.length)throw Error(problems.map(p=>p.msg).join('\n'))
 return {meta,args:{...opts,text:meta.text,mode:edit?'html':mode,folder}}
}
let copySerial=0
async function copy(html,text){
 const serial=++copySerial
 if(!text)text=plainText(html||'')
 const rich=html?await clipboardHtml(html):''
 if(serial!==copySerial)return
 return api('copy',{html:rich,text})
}
let lastCopySize=0
async function mount(html,meta,ver,edit){
 if(ver!==version)return false
 const frame=document.createElement('iframe')
 frame.title=edit?'双向编辑':'A4 格式预览'
 frame.style.cssText='position:absolute;inset:0;visibility:hidden;'
 const loaded=new Promise((resolve,reject)=>{frame.onload=resolve;frame.onerror=reject})
 frame.src='paper.html';viewer.append(frame);await loaded
 if(ver!==version){frame.remove();return false}
 const w=frame.contentWindow,d=w.document,main=d.querySelector('main')
 if(!main||!w.startPreview){frame.remove();throw Error('预览脚本加载失败')}
 main.innerHTML=html
 layoutCitationTables(main)
 const style=d.createElement('style')
 style.textContent='.paper{padding:'+cfg.top+'cm '+cfg.right+'cm '+cfg.bottom+'cm '+(cfg.left+cfg.gutter)+'cm}.pageNo{right:'+cfg.right+'cm}'
 d.head.append(style)
 if(edit){
 const source=d.createElement('div');source.hidden=true;source.id='mdw-source'
 source.dataset.lines=JSON.stringify(meta.spans.map(x=>x.line));source.dataset.version=ver;source.dataset.auto=Object.keys(meta.series).length?'1':'0'
 source.textContent=JSON.stringify(meta.spans.map(x=>x.raw));d.body.prepend(source)
 }
 w.previewBridge={postMessage:raw=>{try{bridge(JSON.parse(raw),frame,meta).catch(failure)}catch(e){failure(e)}}}
 lastMeta=meta;activeFrame=frame;frame.style.visibility='visible'
 for(const other of [...viewer.children])if(other!==frame)other.remove()
 by('prev').disabled=by('next').disabled=true
 by('pages').textContent=edit?'连续编辑':'A4 快速预览'
 // Count once, before the pager adds page numbers and repeated table headings.
 updateResultCount(main)
 w.startPreview()
 attachPreviewZoom(frame,main)
 // Restore the viewport after applying zoom, when the scroll range is final.
 if(edit)w.scrollTo(0,scrollPos)
 attachLocator(frame,main,meta,ver,edit)
 w.addEventListener('keydown',findShortcut,true)
 previewKey='doc-'+ver;buttons()
 return true
}
async function bridge(m,frame,meta){
 if(frame!==activeFrame)return
 const w=frame.contentWindow
 if(m.type==='pages'){by('pages').textContent='第 '+m.page+' / '+m.count+' 页';by('prev').disabled=m.page<=1;by('next').disabled=m.page>=m.count;return}
 if(m.type==='error')throw Error(m.message)
 if(m.type==='copy'||m.type==='text'){await copy(m.html,m.text);notice('已复制到剪贴板');return}
 if(!linked||m.version!==version)return
 const b=meta.spans[m.index];if(!b)return
 if(m.type==='edit-line'){mark(m.line);return}
 if(m.type==='edit-number'){
 try{
 const change=renumber(meta.series,overrides,m.current,m.value)
 w.finishNumberEdit(version,change,'');updateResultCount(w.document.querySelector('main'));statusBar.textContent='编号和引用已更新'
 }catch(e){w.finishNumberEdit(version,null,e.message)}
 return
 }
 if(m.type==='math-preview'){
 let result='',error=''
 try{const html=await api('math',formula(m.text,m.caret));result=formatted(html,cfg)}catch(e){error=String(e.message||e)}
 if(m.version===version&&activeFrame===frame)w.showLiveMath?.(version,m.index,m.seq,result,error)
 return
 }
 if(m.type==='edit'){
 if(src.value.slice(b.a,b.b)!==m.text){
 const top=src.scrollTop
 src.setRangeText(m.text,b.a,b.b,'preserve');b.b=b.a+m.text.length
 highlight();src.scrollTop=top;statusBar.textContent='已同步到左侧';previewKey='';updateResultCount();buttons()
 }
 if(m.done){scrollPos=w.scrollY;mark(0);invalidate();queue(20,true)}
 }
}
function queue(delay,finish=false){
 clearTimeout(refreshTimer)
 if(!src.value.trim()){reset();return}
 statusBar.textContent=linked?'正在同步…':'正在排版…'
 refreshTimer=setTimeout(()=>refresh(finish),delay)
}
async function refresh(finish=false){
 if(rendering){pending=true;return}
 const ver=version,edit=linked;rendering={ver}
 try{
 const {meta,args}=build(src.value,edit?'edit':'html')
 const markup=await api('convert',args)
 if(ver!==version)return
 if(edit&&!markup.includes('class="mdw-'))throw Error('双向编辑需要使用 Markdown 输入格式')
 if(await mount(formatted(markup,cfg),meta,ver,edit)){
  statusBar.textContent=edit?'双击编辑并定位左侧原文':conversionMode==='word'?'插入前请点击「转换并预览」':'双击预览定位左侧原文'
  finishLocator()
 }
 }catch(e){if(ver===version){resetLocator();failure(e);if(finish)activeFrame?.contentWindow.resumeBlockEdit?.(version)}}finally{rendering=false;if(pending){pending=false;queue(10,finish)}}
}
action('edit',()=>{linked=!linked;scrollPos=0;mark(0);invalidate();queue(10)})
action('prev',()=>activeFrame?.contentWindow.mdPager?.go(-1))
action('next',()=>activeFrame?.contentWindow.mdPager?.go(1))
async function convertSource(forWord=false){
 const text=src.value;if(!text.trim())throw Error('请先输入 Markdown')
 if(forWord)showTab(false)
 linked=false;mark(0);output=null;by('outputFiles').hidden=true;invalidate();const ver=version
 statusBar.textContent='正在转换…';by('convert').textContent='转换中…'
 try{
 const {meta,args}=build(text,'html')
 const html=formatted(await api('convert',args),cfg)
 if(ver!==version)return
 if(forWord){
  if(!await mount(html,meta,ver,false)||ver!==version)return
  wordPreview={ver,text,frame:activeFrame,settings:wordSettings(),hasMath:/<math[\s>]/i.test(html)}
  statusBar.textContent='预览就绪 · 尚未插入'
  return
 }
 let error
 try{lastCopySize=await copy(html)}catch(e){error=e}
 if(await mount(html,meta,ver,false)){
 statusBar.textContent=error?'已转换，复制失败':'已复制 · Word 保留源格式（依次按 Alt、H、V、K）'
 notice(error?'剪贴板正忙，请重试':'转换成功，已复制到剪贴板',!!error)
 }
 }finally{showConversionMode()}
}
action('convert',()=>job(()=>convertSource(conversionMode==='word')))
action('confirmInsert',()=>insertIntoWord())
async function exportTo(dst){
 if(output?.doc)return api('savecopy',{src:output.doc,dst})
 const {args}=build(output?.text??src.value,'docx','',output?{}:overrides)
 return api('convert',{...args,dst,overwrite:true})
}
function exportName(text){
 if(output?.doc)return output.doc.split(/[\\/]/).pop().replace(/\.docx$/i,' - 副本.docx')
 const heading=(text.match(/^ {0,3}#{1,6}[ \t]+(.+)$/m)?.[1]||'').replace(/^[ #*\t\r]+|[ #*\t\r]+$/g,'')
 let name=Array.from(heading.replace(/[<>:"/\\|?*\x00-\x1f]/g,'_')).slice(0,80).join('').replace(/[. ]+$/,'')
 if(!name||/^(CON|PRN|AUX|NUL|COM\d|LPT\d)(\.|$)/i.test(name))name='转换文档'
 return name+'.docx'
}
action('export',()=>job(async()=>{
 const name=exportName(output?.text??src.value)
 const dst=await api('pick',{kind:'save',name});if(!dst)return
 await exportTo(dst);notice('Word 文档已导出');statusBar.textContent='已导出 · '+dst.split('\\').pop()
 if(!linked&&!previewKey&&!output)queue(10)
}))
const preset=by('preset'),form=by('form')
let draft={},profiles={},drafts={},tab=0,profileName=defaults.preset,draftName=profileName
// Validate stored values before using them in any HTML style or file path.
function loadProfiles(raw){
 const saved=raw&&typeof raw==='object'?raw:{}
 const active=saved.activeProfile||saved.preset
 const resource=typeof saved.resource==='string'?saved.resource:''
 const result={}
 const names=new Set([...Object.keys(config.presets),...Object.keys(saved.profiles||{})])
 for(const name of names){
  const data=active===name?saved:saved.profiles?.[name]
  const builtIn=Object.hasOwn(config.presets,name)
  if(!builtIn&&(!validTemplateName(name)||!Object.hasOwn(config.presets,data?.preset)))continue
  const base=config.presets[builtIn?name:data.preset]
  const value={...base,resource}
  if(data?.preset===base.preset){
   for(const k of Object.keys(base)){
    const v=data[k]
    if(k==='resource'||k==='preset'||typeof v!==typeof base[k])continue
    if(config.options[k]&&!config.options[k].includes(v))continue
    if(config.limits[k]){
     const [lo,hi,step]=config.limits[k]
     if(!Number.isFinite(v)||v<lo||v>hi||step===1&&!Number.isInteger(v))continue
    }
    value[k]=v
   }
   const textStyles=checkedTextStyles(data.textStyles)
   if(textStyles){
    setTextStyles(value,textStyles)
    if(validGridPitch(data.gridPitch))value.gridPitch=data.gridPitch
   }
   for(const kind of ['tableStyles','captionStyles']){
    const rows=checkedTextStyles(data[kind],kind)
    if(rows)setObjectStyles(value,kind,rows)
   }
   const lines=checkedTableLines(data.tableLines)
   if(lines)value.tableLines=lines
   // Discard old factory heading sizes only during migration from layout-v2.
   if(!saved.profiles&&name===defaults.preset){
    for(const [k,v] of Object.entries({h1:19,h2:15.5,h3:13.5}))if(value[k]===v)value[k]=base[k]
   }
  }
  result[name]=value
 }
 const profileName=Object.hasOwn(result,active)?active:defaults.preset
 return {cfg:{...result[profileName]},profiles:result,profileName}
}
function sizeChoice(k){
 const el=document.createElement('select')
 function update(){
  el.replaceChildren(...Object.entries(config.sizes).map(([label,v])=>new Option(label,v)))
  if(!Object.values(config.sizes).includes(draft[k]))el.add(new Option('自定义',draft[k]))
  el.add(new Option('其他字号…','custom'))
  el.value=draft[k]
 }
 update()
 el.onchange=()=>{
  if(el.value!=='custom'){draft[k]=Number(el.value);return}
  const dlg=by('fontDialog'),field=by('pointSize')
  field.value=draft[k];dlg.returnValue=''
  dlg.onclose=()=>{
   if(dlg.returnValue==='apply'&&field.checkValidity())draft[k]=field.valueAsNumber
   update();el.focus()
  }
  dlg.showModal();field.select()
 }
 return el
}
by('cancelSize').onclick=()=>by('fontDialog').close()
const formulaTab=config.tabs.findIndex(([title])=>title==='公式和引用')
function sample(){
 if(tab!==formulaTab)return
 const active=draft.numbering!=='保留原编号',chapter=draft.numbering==='按章编号',custom=draft.chapter_mode==='自定义章节号'
 const prefix=chapter?(custom?draft.chapter:3)+(draft.separator.startsWith('点号')?'.':'-'):''
 by('sample').textContent=active?'编号示例　'+[0,1,2].map(i=>'('+prefix+(draft.start+i)+')').join('　'):'关闭自动编号，保留手写编号和引用标签'
 for(const k of ['numbering','start','chapter_mode','chapter','separator'])by('set_'+k).disabled=!active||(!chapter&&['chapter_mode','chapter','separator'].includes(k))||k==='chapter'&&!custom
}
function settingsTab(i){
 tab=i
 
 all('#groups button').forEach((el,j)=>el.classList.toggle('active',j===i))
 form.replaceChildren()
 if(i===0&&draft.textStyles)return editTextStyles()
 if(config.tabs[i][0]==='表格格式'&&draft.tableStyles)return editTextStyles(0,'tableStyles')
 const separateCaptions=config.tabs[i][0]==='图片和题注'&&draft.captionStyles
 if(separateCaptions)form.append(imageSettingsTabs())
 const control=(el,txt)=>{const l=document.createElement('label');l.append(el,txt);return l}
 if(i===formulaTab){
 const ch=document.createElement('input');ch.type='checkbox';ch.checked=draft.numbering!=='保留原编号'
 ch.onchange=()=>{draft.numbering=ch.checked?by('set_numbering').value:'保留原编号';sample()}
 form.append(control(ch,'公式自动编号'),document.createElement('p'))
 }
 const grid=document.createElement('div');grid.className='cols';form.append(grid)
 for(const [k,label] of config.tabs[i][1]){
 if(separateCaptions&&['caption','bold'].includes(k))continue
 const l=document.createElement('label');l.textContent=label;l.htmlFor='set_'+k;grid.append(l)
 if(config.fontFields.includes(k)){
  const el=sizeChoice(k);el.id='set_'+k;grid.append(el);continue
 }
 const el=document.createElement(config.options[k]?'select':'input')
 const bool=typeof defaults[k]==='boolean'
 if(config.options[k]){
 for(const v of config.options[k])if(k!=='numbering'||v!=='保留原编号')el.add(new Option(v,v))
 el.value=k==='numbering'&&draft[k]==='保留原编号'?'按章编号':draft[k]
 }else if(bool){el.type='checkbox';el.checked=draft[k]}
 else{const [min,max,step]=config.limits[k];Object.assign(el,{type:'number',min,max,step:step===1?1:'any',value:draft[k]})}
 el.id='set_'+k
 el.oninput=()=>{if(el.type==='number'&&!el.checkValidity())return;draft[k]=bool?el.checked:el.type==='number'?+el.value:el.value;sample()}
 if(el.type==='number')el.onchange=()=>{if(!el.value||!el.checkValidity())el.value=draft[k]}
 grid.append(bool?control(el,'启用'):el)
 }
 if(config.tabs[i][0]==='图片和题注'){
 const r=document.createElement('div');r.className='row'
 r.innerHTML='图片目录<input type="text" class="grow"><button>浏览</button>';const field=r.querySelector('input');field.value=draft.resource
 field.oninput=()=>draft.resource=field.value
 r.querySelector('button').onclick=async()=>{const t=await api('pick',{kind:'folder'});if(t)field.value=draft.resource=t}
 form.append(r)
 }
 const hint=document.createElement('div');hint.id='sample';form.append(hint)
 const p=document.createElement('p');p.textContent=config.notes[i];form.append(p);sample()
}
config.tabs.forEach(([name],i)=>{const b=document.createElement('button');b.textContent=name;b.onclick=()=>settingsTab(i);by('groups').append(b)})
action('settings',()=>{
 drafts=structuredClone(profiles);draft={...cfg}
 selectTemplate(profileName);by('layout').showModal()
})
preset.onchange=()=>{
 drafts[draftName]=draft
 selectTemplate(preset.value)
}
action('restore',()=>{draft={...config.presets[draft.preset],resource:draft.resource};settingsTab(tab)})
action('dismiss',()=>by('layout').close())
action('apply',()=>{
 drafts[draftName]={...draft}
 if(!verify)localStorage.setItem('layout-v3',JSON.stringify({...draft,activeProfile:draftName,profiles:drafts}))
 const changed=profileName!==draftName||JSON.stringify(cfg)!==JSON.stringify(draft)
 profiles=drafts;profileName=draftName
 if(['numbering','start','chapter_mode','chapter','separator'].some(k=>cfg[k]!==draft[k]))overrides={}
 cfg={...draft};by('settings').title=profileName
 by('layout').close()
 if(changed)refreshOptions()
 notice('排版设置已保存')
})
function listDialog(title,items,fn){
 const d=by('choices');by('choiceTitle').textContent=title;by('choiceList').replaceChildren()
 items.forEach((v,i)=>{const b=document.createElement('button');b.textContent=v;b.onclick=()=>{d.close();fn(i)};by('choiceList').append(b)})
 d.showModal()
}
action('closeChoice',()=>by('choices').close())
action('check',()=>{
 if(!src.value.trim())return notice('请先输入 Markdown',true)
 const errors=prepare(src.value,cfg,overrides).issues
 if(!errors.length)return notice('未发现编号、引用或定界符问题')
 listDialog('公式和引用检查 · '+errors.length+' 项',errors.map(x=>x.msg),i=>{
 const j=errors[i].line-1,lines=src.value.split('\n'),start=lines.slice(0,j).join('\n').length+(j?1:0)
 src.focus();src.setSelectionRange(start,start+lines[j].length);mark(j+1)
 })
})
action('insert',()=>by('insertMenu').hidden=!by('insertMenu').hidden)
document.addEventListener('click',e=>{if(!e.target.closest('#insert'))by('insertMenu').hidden=true})
all('#insertMenu button').forEach((b,i)=>b.onclick=async()=>{
 const names=[...new Set(Array.from(src.value.matchAll(/\\label\s*\{([^{}]+)\}|\{#((?:tbl|fig):[^{}]+)\}/g),m=>m[1]||m[2]))]
 if(i===3){if(!names.length)return notice('请先插入带标签的公式、图片或表格',true)
 listDialog('选择引用目标',names,k=>insert((names[k].startsWith('eq:')?'\\eqref{':'\\ref{')+names[k]+'}'));return}
 let j=1;const prefix=['eq:','tbl:','fig:'][i];while(src.value.includes(prefix+j))j++
 const key=prefix+j
 let v=i===0?'$$E=mc^2\\label{'+key+'}$$':'| 参数 | 数值 |\n| --- | ---: |\n| 转速 | 1450 |\n\n: 参数表 {#'+key+'}'
 if(i===2){const p=await api('pick',{kind:'image'});if(!p)return;v='!['+p.split('\\').pop().replace(/\.[^.]+$/,'').replace(/[[\]]/g,'')+'](<'+p.replaceAll('\\','/')+'>){#'+key+'}'}
 insert('\n\n'+v+'\n\n')
})
let files=[],doneFiles=[]
function fileTable(){
 by('emptyList').hidden=files.length>0
 by('files').innerHTML=files.map((f,i)=>'<tr><td><input type="checkbox" data-i="'+i+'" '+(f.checked?'checked':'')+'></td><td>'+quote(f.name)+'<br><small>'+quote(f.folder)+'</small></td><td>'+quote(f.status||'等待转换')+'</td></tr>').join('')
 buttons()
}
by('files').onchange=e=>{files[+e.target.dataset.i].checked=e.target.checked;by('all').checked=files.every(f=>f.checked)}
by('files').onclick=e=>{
 if(e.target.matches('input')||locked)return
 const row=e.target.closest('tr'),field=row?.querySelector('input')
 if(!field)return
 if(!e.ctrlKey)files.forEach(f=>f.checked=false)
 files[+field.dataset.i].checked=!files[+field.dataset.i].checked
 fileTable()
}
by('all').onchange=e=>{files.forEach(x=>x.checked=e.target.checked);fileTable()}
async function addPaths(paths){
 if(!paths?.length)return
 const rows=await api('files',{paths,recursive:by('recursive').checked})
 const seen=new Set(files.map(x=>x.src.toLowerCase()))
 for(const row of rows)if(!seen.has(row.src.toLowerCase())){files.push(row);seen.add(row.src.toLowerCase())}
 fileTable();showTab(true)
}
action('add',async()=>addPaths(await api('pick',{kind:'files'})))
action('addDir',async()=>{const p=await api('pick',{kind:'folder'});if(p)await addPaths([p])})
function removeFiles(allFiles){
 files=allFiles?[]:files.filter(f=>!f.checked)
 doneFiles=doneFiles.filter(f=>files.includes(f))
 if(output){output=null;invalidate();reset();by('outputFiles').hidden=true}
 fileTable();by('all').checked=false
 if(!files.length){by('log').textContent='等待添加任务';by('progress').value=0}
}
action('remove',()=>removeFiles(false))
action('removeAll',()=>removeFiles(true))
function directoryMode(){for(const id of ['dir','chooseDir','tree'])by(id).disabled=by('same').checked}
by('same').onchange=directoryMode
action('chooseDir',async()=>{const d=await api('pick',{kind:'folder'});if(d){by('dir').value=d;by('same').checked=false;directoryMode()}})
action('chooseWord',async()=>{const d=await api('pick',{kind:'word'});if(d){by('template').value=d;by('template').dispatchEvent(new Event('change'))}})
action('open',()=>api('open',{src:by('same').checked?files[0]?.folder:by('dir').value}))
function refreshOptions(){
 if(output?.doc){
  const i=doneFiles.findIndex(x=>x.dst===output.doc)
  if(i>=0)return readOutput(i).catch(failure)
 }
 invalidate()
 if(output?.text){
  const ver=version
  api('convert',build(output.text,'html','',{}).args).then(html=>{
   if(ver===version)return mount(formatted(html,cfg),{},ver,false)
  }).catch(e=>{if(ver===version)failure(e)})
 }else if(src.value.trim())queue(100)
}
for(const id of ['math','format','toc','extra','template'])by(id).onchange=refreshOptions
function batchOutput(value){
 output=value;linked=false;mark(0);invalidate();showTab(false)
}
// Keep at most one Pandoc reader active. Rapid combobox changes only retain
// the newest requested document; a stale conversion must never replace it.
let reading=null,nextRead=null
function readOutput(i){
 const f=doneFiles[i];if(!f)return Promise.resolve()
 batchOutput({doc:f.dst})
 nextRead={i,ver:version,src:f.dst}
 statusBar.textContent='读取 Word…'
 if(!reading)reading=drainReads()
 return reading
}
async function drainReads(){
 try{
  while(nextRead){
   const {i,ver,src}=nextRead;nextRead=null
   if(ver!==version)continue
   try{
    const html=await api('convert',{mode:'read',src,cfg})
    if(ver===version&&await mount(formatted(html,cfg),{},ver,false))
     statusBar.textContent='Word 文档 · '+(i+1)+' / '+doneFiles.length
   }catch(e){if(ver===version)throw e}
  }
 }finally{reading=null}
}
by('outputFiles').onchange=e=>readOutput(e.target.selectedIndex).catch(failure)
async function batch(retry=false){
 const items=files.filter(f=>!retry||f.failed)
 if(!items.length)throw Error('请先添加文件')
 const plan=await api('plan',{items:files,same:by('same').checked,tree:by('tree').checked,dir:by('dir').value,overwrite:by('overwrite').checked})
 if(!retry){
  doneFiles=[];by('log').textContent=''
  if(output){output=null;invalidate();reset();by('outputFiles').hidden=true}
 }
 by('progress').max=items.length;by('progress').value=0
 let ok=0,fail=0,skip=0
 for(const f of items){
 const idx=files.indexOf(f),target=plan[idx];f.target=target
 f.failed=false;f.status='转换中…';fileTable()
 try{
 if(target.skip){f.status='已跳过';skip++}
 else{
 const source=await api('read',f)
 const {args}=build(source,'docx',f.folder,{})
 f.dst=await api('convert',{...args,...target});f.status=target.renamed?'成功（同名另存）':'成功';doneFiles.push(f);ok++
 }
 }catch(e){f.failed=true;f.status='失败';fail++;by('log').textContent+='\n'+String(e)}
 by('log').textContent+='\n'+f.status+'　'+f.name+' → '+target.dst;by('log').scrollTop=by('log').scrollHeight
 by('progress').value++;fileTable()
 }
 if(doneFiles.length){
 const list=by('outputFiles');list.replaceChildren(...doneFiles.map((x,i)=>new Option(x.dst.split('\\').pop(),i)));list.hidden=doneFiles.length<2
 await readOutput(0)
 }
 notice('成功 '+ok+'　跳过 '+skip+'　失败 '+fail,fail>0)
 return {ok,fail,skip}
}
action('run',()=>job(()=>batch()));action('retry',()=>job(()=>batch(true)))
async function mergedMarkdown(raw,folder){
 const re=/^ {0,3}(?<fence>\x60{3,}|~{3,})[^\n]*\n.*?^ {0,3}\k<fence>[ \t]*$|\x60+[^\x60\n]+\x60+|^ {4}[^\n]+$|(?<start>!\[[^\]\n]*\]\([ \t]*|^ {0,3}\[[^\]\n]+\]:[ \t]*)(?<path><[^>\n]+>|(?:[^\s()]+|\([^()\n]*\))+)/gms
 const names=new Set()
 for(const m of raw.matchAll(re)){
  const name=m.groups.path?.replace(/^<|>$/g,'')
  if(name&&!/^[a-zA-Z][\w+.-]*:|^[/\\#]/.test(name)&&/\.(png|jpe?g|gif|bmp|webp|svg|tiff?)$/i.test(name))names.add(name)
 }
 if(!names.size)return raw
 const found=await api('image_paths',{folder,names:[...names]})
 return raw.replace(re,(match,...args)=>{
  const {start,path}=args.at(-1),value=path&&found[path.replace(/^<|>$/g,'')]
  return value?start+'<'+value+'>':match
 })
}
async function merge(){
 const selected=doneFiles.filter(f=>f.checked)
 const items=selected.length?selected:doneFiles
 if(!items.length)throw Error('还没有可复制的转换结果。')
 const texts=[],pages=[]
 for(const f of items){
  const raw=await api('read',f)
  texts.push(await mergedMarkdown(raw,f.folder))
  pages.push(await api('convert',build(raw,'html',f.folder,{}).args))
 }
 const text=texts.join('\n\n')
 const html=formatted(pages.join('\n'),cfg)
 await copy(html);batchOutput({text});by('outputFiles').hidden=true
 await mount(html,{},version,false);statusBar.textContent='已合并并复制';notice('转换成功，已复制到剪贴板')
}
action('merge',()=>job(merge))
async function start(){
 const info=await api('init')
 verify=info.verify
 initConvertMenu(verify)
 initSplitter(verify)
 let saved
 if(!verify)try{saved=JSON.parse(localStorage.getItem('layout-v3')||localStorage.getItem('layout-v2')||'{}')}catch{}
 ;({cfg,profiles,profileName}=loadProfiles(saved))
 by('settings').title=profileName
 directoryMode();highlight();buttons()
 window.__TAURI__.event.listen('tauri://drag-drop',e=>{if(!locked)addPaths(e.payload.paths).catch(failure)}).catch(()=>{})
 await window.__TAURI__.core.invoke('ready',{report:''})
 if(verify)await runTests(info)
}
window.addEventListener('DOMContentLoaded',()=>start().catch(async e=>{
 await window.__TAURI__.core.invoke('ready',{report:verify?JSON.stringify({error:String(e),stack:e.stack}):''})
 failure(e)
}))
