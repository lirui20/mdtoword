'use strict'
const src=by('source'),mirror=by('mirror'),statusBar=by('status'),viewer=by('viewer')
const defaults=config.presets['默认文档']
let cfg={...defaults},overrides={},version=0,linked=false,rendering=false,pending=false,refreshTimer=0,output=null,previewKey='',lastMeta=null,locked=false,pdfCache=null,pdfVersion=0,verify=false
let toastClock,focusLine=0,activeFrame=null,scrollPos=0
function notice(msg,bad=false){
 const t=by('toast');t.hidden=false;t.classList.toggle('bad',bad)
 t.textContent=(bad?'!  ':'✓  ')+String(msg).slice(0,210);clearTimeout(toastClock);toastClock=setTimeout(()=>t.hidden=true,bad?6000:3500)
}
by('toast').onclick=()=>by('toast').hidden=true
function failure(e){notice(e.message||e,true);statusBar.textContent='请检查输入或转换日志';by('log').textContent+='\n'+String(e)}
function action(id,fn){by(id).onclick=async e=>{try{await fn(e)}catch(ex){failure(ex)}}}
const busyIds=['convert','export','edit','run','retry','merge','settings','paste','clear','insert','add','addDir','remove','removeAll','check']
function buttons(){
 for(const id of busyIds)by(id).disabled=locked
 by('export').disabled=locked||(!output&&!src.value.trim())
 by('edit').disabled=locked||!!output
 by('retry').disabled=locked||!files.some(x=>x.failed)
 by('pdf').disabled=linked||!previewKey||locked
 by('edit').classList.toggle('primary',linked);by('edit').textContent=linked?'退出编辑':'双向编辑'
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
function highlight(){
 let inMath=false,fence=false
 mirror.innerHTML=src.value.split('\n').map((line,i)=>{
 const code=/^ {0,3}(\x60{3,}|~{3,})/.test(line),math=/^\s*(\$\$|\\\[|\\\])/.test(line)
 const cls=(fence||code?'code':inMath||math?'math':/^#{1,6}\s/.test(line)?'head':'')+(focusLine===i+1?' current':'')
 if(code)fence=!fence
 if(!fence&&math&&(!line.startsWith('$$')||line.split('$$').length===2)&&!(/\\\[.*\\\]/.test(line)))inMath=!inMath
 let content=quote(line)
 if(!cls.trim())content=content.replace(/\$[^$\n]+\$|\\\(.*?\\\)|\x60[^\x60]+\x60/g,m=>'<span class="'+(m.startsWith('\x60')?'code':'math')+'">'+m+'</span>')
 return '<div data-line="'+(i+1)+'" class="'+cls+'">'+(content||'<br>')+'</div>'
 }).join('')
 syncScroll()
}
src.onscroll=syncScroll
new ResizeObserver(syncScroll).observe(src)
function mark(line){
 mirror.querySelector('.current')?.classList.remove('current')
 focusLine=line
 const el=mirror.children[line-1];if(!el)return
 el.classList.add('current')
 if(el.offsetTop<src.scrollTop||el.offsetTop+el.offsetHeight>src.scrollTop+src.clientHeight)src.scrollTop=el.offsetTop-src.clientHeight/3
}
function clearPDF(){
 pdfVersion++;by('pdf').textContent='Word 实际分页'
 viewer.querySelector('embed')?.remove();if(activeFrame)activeFrame.hidden=false
 if(pdfCache?.url)URL.revokeObjectURL(pdfCache.url)
 pdfCache=null
}
function invalidate(){
 version++;clearTimeout(refreshTimer);previewKey='';clearPDF();buttons()
}
function reset(){
 activeFrame=null;viewer.replaceChildren();const el=document.createElement('div');el.id='empty'
 el.innerHTML='<strong>等待转换</strong>在左侧粘贴 Markdown，点击“转换并复制”后查看排版。';viewer.append(el)
 statusBar.textContent='';by('pages').textContent='A4 快速预览';by('prev').disabled=by('next').disabled=true
}
function changed(){
 output=null;by('outputFiles').hidden=true;focusLine=0;highlight();invalidate()
 if(!src.value.trim()){overrides={};reset();return}
 if(linked)queue(240);else statusBar.textContent='输入已修改，请重新转换'
}
src.oninput=changed
function insert(text){
 src.focus();if(!document.execCommand('insertText',false,text)){src.setRangeText(text,src.selectionStart,src.selectionEnd,'end');changed()}
}
action('clear',()=>{src.focus();src.select();document.execCommand('delete');if(src.value)src.value='';changed()})
action('paste',async()=>insert(await api('paste')))
function options(){return {math:by('math').checked,format:by('format').value.trim()||'markdown',toc:by('toc').checked,template:by('template').value.trim(),extra:by('extra').value.trim(),cfg}}
function build(text,mode,folder='',rules=overrides){
 const opts=options(),edit=mode==='edit'
 const meta=prepare(text,{...cfg,numbering:opts.math?cfg.numbering:'保留原编号'},rules,mode==='print'?'docx':mode)
 const problems=meta.issues.filter(x=>/找不到引用|标签重复/.test(x.msg))
 if(problems.length)throw Error(problems.map(p=>p.msg).join('\n'))
 if(!opts.math||!opts.format.startsWith('markdown'))meta.text=cleanAI(edit?meta.spans.map((b,i)=>'::::: {.mdw-'+i+'}\n\n'+b.raw+'\n\n:::::').join('\n\n'):text)
 return {meta,args:{...opts,text:meta.text,mode:edit?'html':mode,folder}}
}
async function copy(html,text){
 if(!text){const temp=document.createElement('div');temp.innerHTML=html;for(const n of all('p,h1,h2,h3,tr,li',temp))n.after('\n');for(const n of all('annotation',temp))n.remove();text=temp.textContent}
 return api('copy',{html:html?clipboardHtml(html):'',text})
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
 const style=d.createElement('style')
 style.textContent='.paper{padding:'+cfg.top+'cm '+cfg.right+'cm '+cfg.bottom+'cm '+(cfg.left+cfg.gutter)+'cm}'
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
 w.startPreview()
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
 if(m.type==='edit-ready'){w.scrollTo(0,scrollPos);return}
 const b=meta.spans[m.index];if(!b)return
 if(m.type==='edit-line'){mark(m.line);return}
 if(m.type==='edit-number'){
 try{
 const change=renumber(meta.series,overrides,m.current,m.value)
 w.finishNumberEdit(version,change,'');clearPDF();statusBar.textContent='编号和引用已更新'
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
 highlight();src.scrollTop=top;statusBar.textContent='已同步到左侧';previewKey='';buttons()
 }
 if(m.done){scrollPos=m.scroll;mark(0);invalidate();queue(20,true)}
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
 rendering=true;const ver=version,edit=linked
 try{
 const {meta,args}=build(src.value,edit?'edit':'html')
 const markup=await api('convert',args)
 if(ver!==version)return
 if(edit&&!markup.includes('class="mdw-'))throw Error('双向编辑需要使用 Markdown 输入格式')
 if(await mount(formatted(markup,cfg),meta,ver,edit))statusBar.textContent=edit?'双击公式或编号可分别修改':'已更新排版'
 }catch(e){if(ver===version){failure(e);if(finish)activeFrame?.contentWindow.resumeBlockEdit?.(version)}}finally{rendering=false;if(pending){pending=false;queue(10,finish)}}
}
action('edit',()=>{linked=!linked;scrollPos=0;mark(0);invalidate();queue(10)})
action('prev',()=>activeFrame?.contentWindow.mdPager?.go(-1))
action('next',()=>activeFrame?.contentWindow.mdPager?.go(1))
action('convert',()=>job(async()=>{
 const text=src.value;if(!text.trim())throw Error('请先输入 Markdown')
 linked=false;mark(0);output=null;by('outputFiles').hidden=true;invalidate();const ver=version
 statusBar.textContent='正在转换…';by('convert').textContent='转换中…'
 try{
 const {meta,args}=build(text,'html')
 const html=formatted(await api('convert',args),cfg)
 if(ver!==version)return
 let error
 try{lastCopySize=await copy(html)}catch(e){error=e}
 if(await mount(html,meta,ver,false)){
 statusBar.textContent=error?'已转换，复制失败':'已复制 · Word 中选择“保留源格式”'
 notice(error?'剪贴板正忙，请重试':'转换成功，已复制到剪贴板',!!error)
 }
 }finally{by('convert').textContent='转换并复制'}
}))
async function exportTo(dst){
 if(output?.doc||pdfCache?.doc)return api('savecopy',{src:output?.doc||pdfCache.doc,dst})
 const {args}=build(output?.text??src.value,'docx','',output?{}:overrides)
 return api('convert',{...args,dst,overwrite:true})
}
action('export',()=>job(async()=>{
 const name=(src.value.match(/^#+\s+(.+)/m)?.[1]||'转换结果').replace(/[\\/:*?"<>|]/g,'_').slice(0,64)+'.docx'
 const dst=await api('pick',{kind:'save',name});if(!dst)return
 await exportTo(dst);notice('Word 文档已导出');statusBar.textContent='已导出 · '+dst.split('\\').pop()
 if(!linked&&!previewKey&&!output)queue(10)
}))
async function actualPages(){
 if(viewer.querySelector('embed')){viewer.querySelector('embed').remove();activeFrame.hidden=false;by('pdf').textContent='Word 实际分页';return}
 if(by('pdf').textContent==='取消预览'){pdfVersion++;by('pdf').textContent='Word 实际分页';return}
 const token=++pdfVersion
 try{
 by('pdf').textContent='取消预览'
 if(!pdfCache){
 const doc=output?.doc||await api('convert',build(output?.text??src.value,'print','',output?{}:overrides).args)
 if(token!==pdfVersion)return
 const bytes=await api('pdf',{src:doc})
 if(token!==pdfVersion)return
 const blob=new Blob([Uint8Array.from(atob(bytes),v=>v.charCodeAt(0))],{type:'application/pdf'})
 pdfCache={doc,url:URL.createObjectURL(blob)}
 }
 const el=document.createElement('embed');el.type='application/pdf';el.src=pdfCache.url
 activeFrame.hidden=true;viewer.append(el);by('pdf').textContent='返回 A4 预览'
 }catch(e){if(token===pdfVersion){by('pdf').textContent='Word 实际分页';throw e}}
}
action('pdf',actualPages)
