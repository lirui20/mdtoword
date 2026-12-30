async function runTests(info){
 const report={passed:[],failed:[],times:{},warnings:[]}
 const dir=info.dir+'\\',dest=dir+'验证.docx'
 const assert=(v,n='断言失败')=>{if(!v)throw Error(n)}
 const sleep=t=>new Promise(r=>setTimeout(r,t))
 async function wait(fn){for(let i=0;i<180;i++){if(fn())return;await sleep(35)}throw Error('等待超时 '+statusBar.textContent+' '+by('toast').textContent)}
 const test=async(n,fn)=>{const t=performance.now();try{await fn();report.passed.push(n)}catch(e){report.failed.push([n,String(e),e.stack?.slice(0,290)])}report.times[n]=Math.round(performance.now()-t)}
 const run=async(id)=>{await by(id).onclick({target:by(id)})}
 const sample='# 第2章 多普勒效应\n\n由式 \\eqref{eq:fd} 得到速度。见 \\ref{tbl:t}、\\ref{fig:plot}。\n\n$$x=1$$\n\n$$f_d=\\frac{2v_r}{\\lambda}\\label{eq:fd}$$\n\n$$y=2$$\n\n| 信噪比 | 正确率 |\n|---:|---:|\n| 5 | 95 |\n| 8 | 99 |\n\n: 检测数据 {#tbl:t}\n\n![试验图](样图.png){#fig:plot}\n\n# 第3章 计算\n\n$$z=3$$'
 const doc=()=>activeFrame.contentDocument
 const q=selector=>doc().querySelector(selector)
 const cells=()=>all('td.editable-number',doc()).map(x=>x.textContent.trim()).join(',')
 const dbl=x=>x.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}))
 const key=(x,k,ctrl=false)=>x.dispatchEvent(new KeyboardEvent('keydown',{key:k,ctrlKey:ctrl,bubbles:true}))
 const wheel=(x,deltaY,ctrlKey=true,clientY=180)=>{
  const e=new WheelEvent('wheel',{deltaY,ctrlKey,clientX:240,clientY,bubbles:true,cancelable:true})
  x.dispatchEvent(e)
  return e.defaultPrevented
 }
 const write=(x,v)=>{x.value=v;x.dispatchEvent(new Event('input',{bubbles:true}))}
 const set=text=>{src.value=text;changed()}
 const readyEdit=()=>!rendering&&!!activeFrame&&q('main.editing')&&!q('textarea')&&previewKey
 await test('启动后立即转换与便携临时目录',async()=>{
 const t=performance.now()
 const result=await api('convert',build('# 首次转换\n\n$$x=1$$','html').args)
 report.times.firstConversion=Math.round(performance.now()-t)
 assert(result.includes('首次转换')&&result.includes('<math'),'启动转换失败')
 assert(info.dir.replaceAll('\\','/').includes('/MDWordRust-Data/temp/mdw_rs_'),'临时目录未跟随程序')
 })
 await test('分隔栏调整、宽度限制、切换批量页和双击复位',()=>{
  const bar=by('splitter'),input=by('workspace').firstElementChild,preview=by('preview')
  const left=input.offsetWidth,right=preview.offsetWidth
  set('保留光标位置');src.setSelectionRange(2,4)
  try{
   assert(bar.offsetHeight===input.offsetHeight&&bar.offsetWidth>0)
   key(bar,'ArrowRight')
   assert(input.offsetWidth>left&&preview.offsetWidth<right)
   key(bar,'Home');assert(input.offsetWidth===302)
   key(bar,'End');assert(preview.offsetWidth===390)
   showTab(true);assert(!bar.offsetWidth&&!by('locator').offsetWidth)
   showTab(false);assert(preview.offsetWidth===390)
   dbl(bar);assert(input.offsetWidth===left&&preview.offsetWidth===right)
   assert(src.selectionStart===2&&src.selectionEnd===4&&by('locator').offsetWidth>0)
  }finally{showTab(false);dbl(bar);set('')}
 })
 await test('菜单立即转换并预览，插入必须另行确认，修改后旧预览失效',async()=>{
  const confirm=by('confirmInsert'),size=lastCopySize
  try{
   set('  ')
   await run('insertWord')
   assert(conversionMode==='word'&&!confirm.hidden&&confirm.disabled&&!wordPreview)
   set('第一版 $x$')
   by('convertMore').click()
   await run('insertWord')
   assert(by('convertMenu').hidden&&wordPreview&&q('math')&&!confirm.disabled&&lastCopySize===size)
   assert(!by('wordDialog').open&&statusBar.textContent.includes('尚未插入'))
   await run('convert')
   assert(wordPreview&&wordPreview.frame===activeFrame&&!confirm.disabled)
   set('第二版')
   assert(confirm.disabled&&!wordPreview)
   let calls=0
   await insertIntoWord(async()=>{calls++})
   assert(!calls)
   await run('convert')
   assert(!confirm.disabled&&q('main').textContent.includes('第二版'))
   refreshOptions()
   assert(confirm.disabled&&!wordPreview)
   assert(lastCopySize===size)
  }finally{restoreConversion(true);set('')}
 })
 await test('菜单选中转换并复制立即执行一次，空输入保留剪贴板',async()=>{
  const before=copySerial
  try{
   set('菜单复制测试')
   await run('insertWord')
   assert(copySerial===before&&wordPreview)
   by('convertMore').click()
   await run('copyChoice')
   assert(by('convertMenu').hidden&&by('confirmInsert').hidden&&conversionMode==='copy')
   assert(copySerial===before+1&&lastCopySize>0&&q('main').textContent.includes('菜单复制测试'))
   set('更新后的内容')
   await run('copyChoice')
   assert(copySerial===before+2&&q('main').textContent.includes('更新后的内容'))
   set('  ')
   await run('copyChoice')
   assert(copySerial===before+2)
  }finally{restoreConversion(true);set('')}
 })
 await test('预览与插入分开、单文档首次确认和多窗口切换',async()=>{
  const a={handle:1,name:'论文.docx',path:'A/论文.docx'},b={...a,handle:2,path:'B/论文.docx'}
  const calls=[]
  let rows=[a]
  const mock=async(op,data)=>{
   if(op==='word_targets')return rows
   assert(op==='word_insert'&&data.mode==='docx')
   calls.push(data.target.handle)
   return {name:data.target.name,moved:true}
  }
  try{
   by('convertMore').click()
   assert(!by('convertMenu').hidden&&by('convert').textContent==='转换并复制')
   key(by('insertWord'),'Escape');assert(by('convertMenu').hidden)
   set('正文 $x_{t,i}$')
   const size=lastCopySize
   await run('insertWord')
   const first=insertIntoWord(mock)
   await wait(()=>by('wordDialog').open)
   assert(calls.length===0&&all('#wordList input').length===1)
   by('wordConfirm').click();await first
   assert(!by('wordDialog').open&&calls.join()=== '1'&&lastCopySize===size)
   assert(by('confirmInsert').disabled)
   await run('convert')
   rows=[a,b,{name:'只读',reason:'只读文档'}]
   const next=insertIntoWord(mock,true)
   await wait(()=>by('wordDialog').open)
   const radios=all('#wordList input')
   assert(radios.length===3&&radios[0].checked&&radios[2].disabled)
   radios[1].click();by('wordConfirm').click();await next
   assert(calls.join()==='1'&&by('convert').textContent==='转换并预览')
   await insertIntoWord(mock)
   assert(calls.join()==='1,2'&&lastCopySize===size&&!src.readOnly)
   await run('convert')
   rows=[]
   const cancel=insertIntoWord(mock)
   await wait(()=>by('wordDialog').open)
   assert(by('wordConfirm').disabled)
   rows=[b];by('wordRefresh').click()
   await wait(()=>!by('wordConfirm').disabled)
   by('wordCancel').click();await cancel
   assert(calls.length===2&&!locked&&!by('confirmInsert').disabled)
  }finally{if(by('wordDialog').open)by('wordDialog').close();restoreConversion(true);set('')}
 })
 await test('记忆转换方式与目标文档，更新光标，失效时禁止自动改投其他文档',async()=>{
  const a={handle:5,pid:31,path:'A/论文.docx',name:'论文.docx',start:11}
  const b={...a,handle:6,path:'B/论文.docx'}
  const calls=[]
  let rows=[b,a]
  const mock=async(op,data)=>{
   if(op==='word_targets')return rows
   assert(op==='word_insert')
   calls.push([data.target.handle,data.target.start])
   return {name:data.target.name,moved:true}
  }
  try{
   set('光标跟随 $C_t$')
   await run('insertWord')
   const first=insertIntoWord(mock)
   await wait(()=>by('wordDialog').open)
   all('#wordList input')[1].click();by('wordConfirm').click();await first
   assert(!('start' in wordDestination)&&by('wordDestination').title.includes(a.path))
   rows=[b,{...a,start:43}]
   await run('convert')
   assert(calls.length===1)
   await Promise.all([insertIntoWord(mock),insertIntoWord(mock)])
   assert(JSON.stringify(calls)==='[[5,11],[5,43]]')
   rows=[b]
   await run('convert')
   const missing=insertIntoWord(mock)
   await wait(()=>by('wordDialog').open)
   assert(by('wordConfirm').disabled&&calls.length===2)
   by('wordCancel').click();await missing
   assert(wordDestination.path===a.path)
   await by('copyChoice').onclick()
   assert(by('convert').textContent==='转换并复制'&&wordDestination.path===a.path)
   assert(findWordDestination([{...a,handle:9}]).handle===9)
   assert(!findWordDestination([{...a,handle:8},{...a,handle:9}]))
   const blank={handle:3,pid:4,name:'文档 1',path:''}
   assert(findWordDestination([blank],blank)===blank)
   assert(!findWordDestination([{...blank,pid:7}],blank))
   assert(!findWordDestination([blank],{unsaved:true}))
  }finally{if(by('wordDialog').open)by('wordDialog').close();restoreConversion(true);set('')}
 })
 await test('未保存时显示临时文档，空名称不影响选择和插入',async()=>{
  const blank={handle:8,pid:1,name:'',path:''}
  const rows=[{...blank,handle:7},blank,{...blank,handle:9,name:'文档3'}]
  let inserted=null
  const mock=async(op,data)=>{
   if(op==='word_targets')return rows
   assert(op==='word_insert')
   inserted=data.target
   return {name:'',moved:true}
  }
  try{
   assert(wordLabel(rows[2])==='临时文档')
   assert(wordLabel({...blank,name:'  ',path:'D:\\工作\\报告.docx'})==='报告.docx')
   set('插入临时文档')
   const pick=insertIntoWord(mock,true)
   await wait(()=>by('wordDialog').open)
   const labels=all('#wordList strong')
   assert(labels[0].textContent.includes('临时文档 · 窗口 1')&&labels[1].textContent.includes('窗口 2'))
   all('#wordList input')[1].click();by('wordConfirm').click();await pick
   assert(by('toast').textContent.includes('已选择「临时文档」')&&!inserted)
   assert(by('wordDestination').textContent.trim()==='临时文档')
   const target=by('wordDestination'),icon=target.querySelector('svg')
   assert(icon.getBoundingClientRect().left-target.getBoundingClientRect().left<=7,'文档按钮左侧有多余的点击区域')
   assert(Math.abs(target.getBoundingClientRect().right-by('sourceSpace').getBoundingClientRect().right)<1,'文档按钮没有保持右对齐')
   await run('convert');await insertIntoWord(mock)
   assert(inserted===blank&&inserted.name===''&&inserted.path==='')
   assert(by('toast').textContent.includes('已插入「临时文档」')&&statusBar.textContent==='已插入 · 临时文档')
  }finally{if(by('wordDialog').open)by('wordDialog').close();restoreConversion(true);set('')}
 })
 await test('旧版 DOC 的公式提示可取消、可继续，DOCX 与纯文本不打扰',async()=>{
  const old={name:'兼容.DOC',path:'D:/兼容.DOC',handle:7,pid:9}
  let count=0
  const mock=async op=>{
   if(op==='word_targets')return [old]
   assert(op==='word_insert');count++
   return {name:old.name,moved:true}
  }
  try{
   assert(await confirmLegacyMath(old,false))
   assert(await confirmLegacyMath({...old,path:'D:/新文件.docx'},true))
   set('这里有公式 $x_{t,i}$')
   rememberConversion('word',old);await run('convert')
   const stop=insertIntoWord(mock)
   await wait(()=>by('legacyWord').open)
   assert(by('legacyName').textContent===old.name)
   by('legacyCancel').click();await stop
   assert(count===0&&!src.readOnly)
   const go=insertIntoWord(mock)
   await wait(()=>by('legacyWord').open)
   by('legacyContinue').click();await go
   assert(count===1&&await confirmLegacyMath(old,true))
  }finally{
   if(by('legacyWord').open)by('legacyWord').close()
   legacyAllowed.clear();restoreConversion(true);set('')
  }
 })
 await test('左侧批量粘贴、选区替换和撤销重做',async()=>{
 const old='前文和后文',plain='标题\r\n$$x=1$$\r\n正文',expected='前文标题\n$$x=1$$\n正文后文'
 set(old);src.focus();src.setSelectionRange(2,3)
 const paste=text=>{
 const data=new DataTransfer();data.setData('text/plain',text)
 const e=new ClipboardEvent('paste',{clipboardData:data,cancelable:true,bubbles:true})
 src.dispatchEvent(e);assert(e.defaultPrevented,'未接管原生粘贴')
 }
 const ctrl=key=>src.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,cancelable:true,bubbles:true}))
 paste(plain)
 assert(src.value===expected&&src.selectionStart===expected.length-2,src.value)
 ctrl('z');assert(src.value===old&&src.selectionStart===2&&src.selectionEnd===3)
 ctrl('y');assert(src.value===expected)
 await run('clear');assert(src.value==='')
 ctrl('z');assert(src.value===expected)
 await run('clear')
 paste('第一段\n');paste('第二段\n');ctrl('z');assert(src.value==='第一段\n');ctrl('y')
 await wait(()=>!src.parentElement.classList.contains('plain'))
 assert(src.value==='第一段\n第二段\n'&&mirror.children.length===3&&mirror.textContent==='第一段第二段')
 await run('clear')
 })
 await test('万字与十万字粘贴、行号高亮和中断刷新',async()=>{
 for(const n of [160,1600]){
 const text=('# 第2章 目标估计\n\n式中速度通过 $f_d$ 得到，雷达信号处理实验数据记录。\n\n$$x=\\sqrt{1+y^2}$$\n\n').repeat(n)
 const start=performance.now()
 insert(text)
 const h=src.scrollHeight
 report.times['pasteLayout'+text.length]=Math.round(performance.now()-start)
 assert(h>0&&src.value===text&&src.parentElement.classList.contains('plain'))
 assert(getComputedStyle(src).color!=='rgba(0, 0, 0, 0)')
 await wait(()=>!src.parentElement.classList.contains('plain'))
 assert(mirror.children.length===n*6+1&&mirror.children[4].classList.contains('math'))
 assert(Math.abs(src.scrollTop-mirror.scrollTop)<3,'左右滚动 '+src.scrollTop+' '+mirror.scrollTop)
 await run('clear')
 }
 insert('内容\n'.repeat(6000));await sleep(85)
 await run('clear');insert('新内容');await sleep(300)
 assert(mirror.textContent==='新内容'&&src.value==='新内容','旧高亮污染新内容')
 await run('clear')
 })
 await test('Ctrl + 滚轮缩放输入区、行号对齐和选区保留',()=>{
  const text=('正文 $x=1$ 测试长段落。'.repeat(4)+'\n').repeat(60)
  set(text);src.setSelectionRange(20,36);src.scrollTop=800;syncScroll()
  const y=src.getBoundingClientRect().top+150,anchor=blockAt(mirror.children,y)
  const original=getComputedStyle(src).fontSize,ver=version
  try{
   assert(!wheel(src,-120,false)&&getComputedStyle(src).fontSize===original,'普通滚轮被拦截')
   assert(wheel(src,-120,true,y)&&by('sourceZoom').textContent==='110%')
   const style=getComputedStyle(src)
   assert(parseFloat(style.fontSize)>parseFloat(original)&&style.fontSize===getComputedStyle(mirror).fontSize)
   assert(style.lineHeight===getComputedStyle(anchor,'::before').lineHeight)
   assert(Math.abs(src.scrollTop-mirror.scrollTop)<2&&blockAt(mirror.children,y)===anchor,'滚动位置漂移')
   assert(src.value===text&&src.selectionStart===20&&src.selectionEnd===36&&version===ver)
   for(let i=0;i<8;i++)wheel(src,120)
   assert(by('sourceZoom').textContent==='70%')
   key(src,'0',true)
   assert(getComputedStyle(src).fontSize===original)
  }finally{by('sourceZoom').click();set('')}
 })
 await test('转换结果字数、字符数和预览选区',async()=>{
  set('实验**中文**ABC 123.45 [test-value](https://example.org/unseen) 指标。')
  assert(wordButton.disabled&&!renderedCounts&&wordButton.previousElementSibling===by('next'))
  await run('toPreview')
  try{
   assert(renderedCounts.words===10&&renderedCounts.chars===26&&renderedCounts.withSpaces===29,JSON.stringify(renderedCounts))
   assert(wordButton.textContent==='字数 10 · 字符 26')
   src.setSelectionRange(0,src.value.length)
   const selection=doc().getSelection(),range=doc().createRange()
   range.selectNodeContents(q('strong'));selection.removeAllRanges();selection.addRange(range)
   await run('wordCount')
   const rows=by('countRows').rows
   assert(rows[0].cells[2].textContent==='2'&&rows[1].cells[2].textContent==='2')
   assert(rows[1].cells[1].textContent==='26'&&rows[2].cells[1].textContent==='29')
  }finally{by('counts').close();set('')}
  assert(wordButton.disabled&&!renderedCounts)
 })
 await test('公式只计排版内容，忽略 LaTeX、链接地址和标签',async()=>{
  set('# 标题\n\n$\\frac{a}{b}$')
  await run('toPreview')
  assert(q('math annotation')&&renderedCounts.formulas===1&&renderedCounts.words===3&&renderedCounts.chars===4,JSON.stringify(renderedCounts))
  set('修改后等待转换')
  assert(wordButton.disabled&&!renderedCounts&&!wordButton.textContent.includes('4'))
  set('')
 })
 await test('查找导航、大小写、字面替换及撤销重做',async()=>{
  const raw='a.b 中文 A.B\n中文 a.b'
  set(raw);src.setSelectionRange(0,3)
  try{
   key(src,'f',true)
   assert(!findBar.hidden&&by('replaceRow').hidden&&hits.length===3)
   await run('matchPrev');assert(src.selectionStart===raw.lastIndexOf('a.b'))
   key(query,'Enter');assert(src.selectionStart===0)
   key(query,'h',true);assert(!by('replaceRow').hidden)
   by('matchCase').click();assert(hits.length===2)
   write(replacement,'$&');await run('replaceAll')
   assert(src.value==='$& 中文 A.B\n中文 $&')
   const undo=k=>src.dispatchEvent(new KeyboardEvent('keydown',{key:k,ctrlKey:true,bubbles:true,cancelable:true}))
   undo('z');assert(src.value===raw);undo('y');assert(src.value.endsWith('$&'))
   write(query,'中文');write(replacement,'');await run('replaceOne')
   assert(src.value.split('中文').length===2)
   undo('z');assert(src.value.split('中文').length===3)
   write(query,'没有匹配');assert(by('replaceAll').disabled)
   key(query,'Escape');assert(findBar.hidden)
  }finally{closeFind();by('matchCase').checked=false;query.value=replacement.value='';set('')}
 })
 await test('两套预设、独立保存、五个设置页和字号',async()=>{
 await run('settings')
 assert(preset.length===2&&config.tabs.map(x=>x[0]).join('|')==='正文和标题|表格格式|公式和引用|页边距|图片和题注')
 for(let i=0;i<2;i++){
  preset.selectedIndex=i;preset.onchange()
  for(let j=0;j<5;j++){
   settingsTab(j)
   assert(config.tabs[j][1].every(([k])=>by('set_'+k)),'空白页面')
  }
  settingsTab(0);assert(draft.preset===preset.value&&by('set_body_align').value==='两端对齐')
  const size=by('set_size');assert(size.selectedOptions[0].text==='小四')
  if(!i){size.value='14';size.onchange()}
 }
 preset.selectedIndex=0;preset.onchange();assert(draft.size===14)
 preset.selectedIndex=1;preset.onchange();assert(draft.size===12&&draft.table==='三线表')
 await run('apply');await run('settings')
 preset.selectedIndex=0;preset.onchange();assert(draft.size===14)
 await run('restore');assert(draft.size===12)
 preset.selectedIndex=1;preset.onchange();await run('apply')
 const loaded=loadProfiles({...cfg,profiles})
 assert(loaded.cfg.line===22&&loaded.profiles['默认文档'].size===12)
 assert(loadProfiles({preset:'旧模板',font:'错误'}).cfg.font==='宋体')
 })
 await test('自定义模板新建、重命名、持久化、导入及删除',async()=>{
  const name='项目报告',renamed='周报模板'
  const confirm=v=>{by('presetName').value=v;by('presetConfirm').click()}
  try{
   await run('settings');settingsTab(0)
   assert(by('deletePreset').disabled&&draft.headingAfter===0.5)
   assert(by('newPreset').textContent==='新建模板')
   await run('newPreset')
   assert(by('presetDialog').open&&by('presetTitle').textContent==='新建模板'&&by('presetConfirm').textContent==='创建')
   confirm(name)
   assert(preset.value===name&&draftName===name&&!by('presetDialog').open)
   write(by('set_headingBefore'),'1');write(by('set_headingAfter'),'0.25')
   await run('renamePreset');confirm(renamed)
   assert(!Object.hasOwn(drafts,name)&&draftName===renamed)
   await run('apply')
   const loaded=loadProfiles(JSON.parse(JSON.stringify({...cfg,activeProfile:profileName,profiles})))
   assert(loaded.profileName===renamed&&loaded.cfg.headingBefore===1&&loaded.cfg.headingAfter===.25)
   assert(loaded.profiles[config.handbook].headingBefore===.5&&loaded.cfg.preset===config.handbook)
   const data=templateData(renamed,{...cfg,resource:'C:\\private'})
   assert(!Object.hasOwn(data.layout,'resource')&&importedLayout(data).headingAfter===.25)
   let bad=false
   try{importedLayout({...data,layout:{...data.layout,headingAfter:-1}})}catch{bad=true}
   assert(bad)
   await run('settings');await run('deletePreset');confirm('')
   await run('dismiss');assert(Object.hasOwn(profiles,renamed))
   await run('settings');await run('deletePreset');confirm('');await run('apply')
   assert(!Object.hasOwn(profiles,renamed)&&profileName===config.handbook)
  }finally{by('presetDialog').close();by('layout').close()}
 })
 await test('仅内置本科模板将正文和加粗表头的文献引用转为上标',async()=>{
  const raw=['**表 1-1 现有典型结构与本设计核心性能对比**','',
   '| **对比维度** | **传统专用固定吸具** | **串联式可摆动吸取器[3]** | **本设计模块化真空末端执行器** |',
   '| -------- | ------------ | ------------------ | ---------------------------------------------- |',
   '| 角度调节范围 | 固定不可调 | ±15° 小摆角 | 0°～90° 并行万向球头自由调节 |','',
   '已有研究[1, 3–5]和对比[2][6]。行内代码 `x[4]`，公式 $x[7]$，[[8]](https://example.com)。','',
   '## 参考文献','','[3] 作者，文献题名。','','## 附录','','补充说明[2，6]。'].join('\n')
  const saved={cfg,profileName}
  try{
   for(const name of [config.handbook,defaults.preset,'论文副本']){
    profileName=name
    cfg={...config.presets[name===defaults.preset?name:config.handbook]}
    const enabled=name===config.handbook
    const expected=enabled?'[3]|[1, 3–5]|[2]|[6]|[2，6]':''
    const page=formatted(await api('convert',build(raw,'html').args),cfg)
    for(const html of [page,await clipboardHtml(page),await api('convert',build(raw,'edit').args)]){
     const root=document.createElement('template')
     root.innerHTML=html
     assert(all('sup',root.content).map(x=>x.textContent).join('|')===expected,name+' 引用范围')
     assert(!!root.content.querySelector('th strong sup')===enabled,name+' 表头上标')
     assert(root.content.querySelector('th:nth-child(3)').textContent.trim()==='串联式可摆动吸取器[3]')
    }
    if(enabled){
     const frame=document.createElement('iframe')
     frame.style.cssText='visibility:hidden;position:absolute;width:850px'
     try{
      const loaded=new Promise(resolve=>frame.onload=resolve)
      frame.src='paper.html';document.body.append(frame);await loaded
      const d=frame.contentDocument,main=d.querySelector('main')
      main.className='paged'
      main.innerHTML='<div class="paper"><div class="content">'+page+'</div></div>'
      layoutCitationTables(main)
      const paper=main.firstElementChild
      paper.style.padding='2.5cm'
      const head=d.querySelector('th:nth-child(3)'),sup=head.querySelector('sup')
      for(const cm of [16,10]){
       paper.style.width=(cm+5)+'cm'
       const range=d.createRange(),tail=sup.previousSibling
       range.setStart(tail,tail.length-1);range.setEnd(tail,tail.length)
       const last=range.getBoundingClientRect(),ref=sup.getBoundingClientRect()
       assert(Math.abs(last.right-ref.left)<1&&ref.top<last.top&&ref.bottom>last.top,'上标与末字错位 '+cm)
       assert(head.scrollWidth<=head.clientWidth+1,'表头溢出')
       if(cm===16){
        range.setStart(head.firstElementChild.firstChild,0);range.setEnd(head.firstElementChild.firstChild,1)
        const first=range.getBoundingClientRect()
        assert(first.bottom>last.top&&first.top<last.bottom,'表头首末字未在同一行 '+[first.top,last.top,head.clientWidth,paper.clientWidth])
       }
      }
     }finally{frame.remove()}
    }
    const args=build(raw,'docx').args
    for(const mode of ['docx','word-fragment']){
     const src=dir+'引用-'+mode+'.docx'
     await api('convert',{...args,mode,dst:src,overwrite:true,fragment:{widthTwips:8100}})
     const parts=await api('word_layout',{src})
     const xml=new DOMParser().parseFromString(parts.document,'application/xml')
     const raised=Array.from(xml.getElementsByTagName('w:vertAlign')).filter(v=>v.getAttribute('w:val')==='superscript')
     assert(raised.map(v=>v.parentNode.parentNode.textContent).join('|')===expected,name+' '+mode)
    }
   }
  }finally{cfg=saved.cfg;profileName=saved.profileName}
 })
 await test('六级标题的剪贴板段前段后保留 Word 行单位',async()=>{
  const raw=Array.from({length:6},(_,i)=>'<h'+(i+1)+'>标题</h'+(i+1)+'>').join('')
  for(const c of [...Object.values(config.presets),{...cfg,headingBefore:1,headingAfter:.25}]){
   const html=await clipboardHtml(formatted(raw,c))
   assert(html.split('mso-para-margin-top:'+c.headingBefore+'gd;').length===7)
   assert(html.split('mso-para-margin-bottom:'+c.headingAfter+'gd;').length===7)
   assert((html.match(/margin-top:[\d.]+pt;mso-para-margin-top:[\d.]+gd;/g)||[]).length===6)
   assert(!html.includes('mso-margin-bottom-alt:'))
  }
 })
 await test('剪贴板无数字公式、数字公式和单独复制均提供原生公式',async()=>{
  const raw=String.raw`变量 $x_{t,i}$、$x_{t,i}+0$、$a$、$\frac{\alpha}{\beta}$、$\sqrt{x+y}$、$\overline{x}$。

$$\sum_{k\in S} x_k = y$$`
  const page=formatted(await api('convert',build(raw,'html').args),cfg)
  const html=await clipboardHtml(page)
  const native=html.match(/<m:oMath>.*?<\/m:oMath>/gs)||[]
  assert(native.length===7&&native[0].includes('<m:sSub>')&&native[3].includes('<m:f>')&&native[6].includes('<m:nary>'),'原生公式数 '+native.length)
  assert(!native[0].includes('>0<')&&native[1].includes('>0<')&&!native[0].includes('\u200b'))
  assert(!/<mn\b[^>]*>\u200b/.test(html))
  assert(page.includes('<annotation')&&!/<annotation|<semantics|x_\{t,i\}/.test(html))
  assert((html.match(/<math\b/g)||[]).length===7&&html.includes('mso-ascii-font-family:'))
  const first=page.match(/<math\b.*?<\/math>/s)[0]
  assert((await clipboardHtml(first)).includes(native[0]))
  const fallback=await clipboardHtml('<math><semantics><mover><mi>x</mi><mo>^</mo></mover><annotation>hidden source</annotation></semantics></math>')
  assert(fallback.includes('<mover>')&&!fallback.includes('hidden source'))
 })
 await test('表题行内公式、两张表的归属、手写图题和代码保护',()=>{
 const title='### 表 2 不同检测算法在多工况下的性能对比（$P_{\\mathrm{fa}} = 10^{-5},\\; N_{\\mathrm{ref}} = 24$）'
 const table='| 名称 | 比率 |\n| --- | --- |\n| 示例 | $94.6\\%$ |'
 const md='正文。\n\n'+title+'\n\n'+table
 const edit=prepare(md,cfg,{},'edit')
 assert(edit.spans.length===2&&edit.spans[1].raw===title+'\n\n'+table&&edit.text.includes(': 表2　不同')&&edit.text.includes('\\;'))
 assert(!captionGroups('表 2 给出结果。\n\n'+table).length)
 assert(!captionGroups('~~~\n'+title+'\n\n'+table+'\n~~~').length)
 assert(blocks(table+'\n\n: 表甲\n\n'+table+'\n\n: 表乙').length===2)
 assert(normalizeCaptions('![](a.png)\n\n**图 1 流程**')==='![图 1 流程](a.png)')
 for(const v of ['$a * b * c$','条件： $x * y * z$','x * y * z','~~~md\n条件： * a * b\n~~~'])assert(cleanAI(v)===v)
 })
 await test('Word 数字正体、变量斜体、根式与普通编号段落',async()=>{
 const markup='<p>说明 <math><msqrt><mi>x</mi><mo>+</mo><mn>9</mn></msqrt></math></p><ol start="7"><li>说明</li><li>结论</li></ol><h1>参考文献</h1><ol><li>文献</li></ol>'
 const page=formatted(markup,cfg),clip=await clipboardHtml(page)
 assert(clip.includes('msEquation 12')&&clip.includes('font-style:italic;">x')&&clip.includes('font-style:normal;">9')&&clip.includes('m:degHide'))
 assert(!page.includes('msEquation')&&page.includes('>7. 说明</p>')&&page.includes('>8. 结论</p>')&&page.includes('<ol'))
 assert(exportName('# 论文 *设计*')==='论文 _设计.docx'&&exportName('无标题')==='转换文档.docx')
 })
 await test('求和、连乘、极限及上划线内的数字使用新罗马正体',async()=>{
 const sample=String.raw`$$x[n,m]=\sum_{k=1}^K\gamma_k\exp\left(j2\pi(f_{b,k}nT_s+f_{d,k}mT_c)+j\varphi_k\right)+w[n,m]$$

$$X=\sum_{m=0}^{M-1}\sum_{n=0}^{N-1}x[n,m]\,\exp(-j2\pi n)$$

$$Y=\prod_{i=0}^{k-1}\frac{N-i}{N-i+2}\qquad z=3$$

$\overline{\mathrm{SNR}}=15\text{ dB}$，$\lim_{n\to 1}x_n$，$94.6\%$。

$$Y_0 \underset{H_0}{\overset{H_1}{\gtrless}} T$$

$$a=1\quad b=2\qquad c=\frac{3}{4}$$`
 const options={...cfg,latin:'Times New Roman'}
 const page=formatted(await api('convert',{...build(sample,'html').args,cfg:options}),options)
 const t=document.createElement('template');t.innerHTML=page
 const formulas=all('math',t.content)
 assert(formulas.length===8,'测试输入未全部解析')
 officeCache.clear()
 const mark=performance.now(),rich=await clipboardHtml(page)
 report.times.complexCopy=Math.round(performance.now()-mark)
 const groups=[...rich.matchAll(/<m:oMath>(.*?)<\/m:oMath>/gs)].map(m=>m[1])
 assert(groups.length===8,'公式丢失 '+groups.length)
 assert(groups[0].includes('<m:nary>')&&groups[0].includes('<m:sub>')&&groups[0].includes('<m:sup>'))
 assert((groups[1].match(/<m:nary>/g)||[]).length===2&&groups[2].includes('<m:f>')&&groups[3].includes('<m:bar>'))
 for(let i=0;i<groups.length;i++){
  const runs=[...groups[i].matchAll(/<m:r>(.*?)<\/m:r>/gs)].map(x=>x[1])
  const digits=runs.filter(run=>/>\d/.test(run))
  assert(digits.length&&digits.every(r=>r.includes('<m:nor/>')&&r.includes("font-family:'Times New Roman'")&&r.includes('font-style:normal;')),'字体 '+i)
  assert(!groups[i].includes('<m:t>'),'未转成 Word HTML')
 }
 const one=await clipboardHtml(formulas[0].outerHTML)
 assert(one.includes(groups[0])&&one.includes('>2</span>')&&one.includes('>1</span>'),'单独复制求和公式')
 const again=await clipboardHtml(page)
 assert(rich===again,'重复复制内容发生变化')
 const alternate=await clipboardHtml(formatted(await api('convert',build(sample,'html').args),{...options,latin:'Arial'}))
 const altEquations=alternate.match(/<m:oMath>.*?<\/m:oMath>/gs)||[]
 assert(altEquations.length===8&&altEquations.every(eq=>eq.includes("mso-ascii-font-family:'Arial'")&&!eq.includes("mso-ascii-font-family:'Times New Roman'")),'缓存未隔离字体')
 })
 await test('剪贴板链接、图片尺寸和预览安全',async()=>{
 const page=formatted('<script>bad()</script><a href="https://example.com/">链接</a><a href="javascript:test()">危险</a><figure><img src="https://example.com/s.png" style="width:60pt" onerror="bad()" alt="图"><figcaption>图题</figcaption></figure>',cfg)
 const clip=await clipboardHtml(page)
 assert(!/onerror|<script|<img| href=/.test(page)&&clip.includes('href="https://example.com/"')&&clip.includes('width="80"')&&clip.includes('md2word-figure-caption')&&!clip.includes('javascript:'))
 })
  cfg={...Object.values(config.presets)[1],resource:info.dir}
 await api('fixture',{text:'# 试验\n\n'+'$$E=mc^2$$\n\n![图](<同名 图.png>)'})
 await test('Markdown 检查与代码块',()=>{
 const p=prepare('~~~python\n$$x$$\n~~~\n\n$$a\\tag{1}$$\n\n$$b\\tag{1}$$\n\n\\ref{missing}',cfg)
 assert(Object.values(p.series)[0].count===2&&p.issues.length===2)
 assert(cleanAI('已知： * 功率 * 转速').includes('\n* 功率'))
 })
 await test('双向定位 · 未转换、相同段落和过期预览',async()=>{
  const raw=('相同的段落，含公式 $x=1$。\n\n').repeat(85)
  const copies=copySerial
  set(raw)
  const pos=raw.lastIndexOf('段落')
  src.setSelectionRange(pos,pos)
  assert(!by('toPreview').disabled&&by('toSource').disabled)
  await run('toPreview')
  const lines=all('.content p',doc()),last=lines.at(-1)
  assert(lines.length===85&&last.getBoundingClientRect().top<activeFrame.clientHeight,'未跳到最后一个同名段落')
  assert(copySerial===copies&&!by('toSource').disabled,'定位时不应改写剪贴板')
  dbl(lines[50].querySelector('math'))
  assert(src.selectionStart===raw.indexOf('$')+50*raw.length/85&&document.activeElement===src)
  set('新标题\n\n'+raw)
  assert(by('toSource').disabled)
  src.setSelectionRange(1,1);await run('toPreview')
  assert(q('.content p').textContent.includes('新标题')&&copySerial===copies)
 })
 await test('图片、引用、转换与剪贴板封装',async()=>{
 set(sample);await run('convert')
 assert(activeFrame&&lastCopySize>2000,by('toast').textContent)
 assert(q('img')?.src.startsWith('data:image/')&&q('math mfrac')&&doc().body.textContent.includes('(2.2)'))
 assert(all('table:not(.md2word-equation) td',doc()).every(x=>x.style.textAlign==='center'))
 })
 await test('双向定位 · 公式、图片、表题与单元格',async()=>{
  const before=q('main').innerHTML
  const target=all('math',doc())[1]
  const pos=sample.indexOf('frac')
  src.setSelectionRange(pos,pos)
  await run('toPreview')
  assert(doc().getAnimations().some(a=>a.effect.target===target),'分式没有高亮')
  assert(src.selectionStart===pos&&src.value===sample)
  await run('toSource')
  assert(src.selectionStart===sample.indexOf('$$f_d'),'未跳回分式')
  for(const [el,token] of [[q('caption'),'检测数据'],[q('img'),'!['],[all('table:not(.md2word-equation) td',doc()).at(-1),'99'],[all('math',doc()).at(-1),'$$z=3']]){
   dbl(el)
   assert(src.selectionStart===sample.indexOf(token),token+' '+src.selectionStart)
  }
  assert(q('main').innerHTML===before&&src.value===sample,'定位改变了文档')
 })
 await test('右键复制、选区与菜单',async()=>{
 const w=activeFrame.contentWindow;const log=[],orig=w.previewBridge.postMessage
 w.previewBridge.postMessage=s=>log.push(JSON.parse(s))
 try{
 q('math').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true}))
 const btn=s=>all('button',doc()).find(b=>b.textContent===s)
 btn('复制 LaTeX').click();btn('复制公式').click();btn('复制全部（含公式）').click()
 assert(log[0].text.includes('x=1')&&log[1].html.includes('math')&&log[2].html.includes('多普勒'))
 w.getSelection().selectAllChildren(q('h1'));doc().dispatchEvent(new Event('copy',{cancelable:true}))
 assert(log.at(-1).html.includes('多普勒'))
 }finally{w.previewBridge.postMessage=orig}
 })
 await test('双向编辑与独立编号',async()=>{
 await run('edit');await wait(readyEdit)
 assert(cells()==='(2.1),(2.2),(2.3),(3.1)',cells())
 const field=()=>q('.number-input')
 dbl(all('td.editable-number',doc())[1]);write(field(),'1');key(field(),'Enter')
 assert(q('.number-hint.invalid'));write(field(),'2.5');key(field(),'Enter')
 assert(renderedCounts.chars===resultStats(q('main')).chars)
 assert(cells()==='(2.4),(2.5),(2.6),(3.1)'&&q('.mdw-ref').textContent==='(2.5)'&&src.value===sample,cells())
 })
 await test('双向定位 · 保留双击编辑及撤销',async()=>{
  const pos=sample.indexOf('95')
  src.setSelectionRange(pos,pos)
  await run('toPreview')
  const cell=all('table:not(.md2word-equation) td',doc())[1]
  assert(doc().getAnimations().some(a=>a.effect.target===cell))
  dbl(cell)
  const t=q('textarea')
  assert(t&&t.value.trim()==='95'&&src.selectionStart===pos&&focusLine===sample.slice(0,pos).split('\n').length)
  key(t,'Escape');await sleep(80);await wait(readyEdit)
  assert(src.value===sample)
 })
 await test('Ctrl + 滚轮缩放双向编辑并保留公式输入',async()=>{
  dbl(q('math'))
  const field=q('textarea'),raw=field.value,start=field.selectionStart
  try{
   assert(wheel(field,-120)&&by('previewZoom').textContent==='110%')
   assert(q('textarea')===field&&field.value===raw&&field.selectionStart===start&&src.value===sample)
   key(field,'Escape');await sleep(80);await wait(readyEdit)
   assert(Math.abs(parseFloat(q('main').style.zoom)-1.1)<.001,'刷新后缩放丢失')
   for(let i=0;i<20;i++)wheel(q('main'),-120)
   dbl(q('math'))
   const controls=q('.edit-actions')
   assert(controls.scrollWidth<=controls.clientWidth+1,'放大后编辑按钮溢出')
   key(q('textarea'),'Escape');await sleep(80);await wait(readyEdit)
   key(q('main'),'0',true)
   assert(by('previewZoom').textContent==='100%')
  }finally{by('previewZoom').click()}
 })
 await test('实时分式、连续输入与取消',async()=>{
 dbl(q('math'));const t=q('textarea');assert(t)
 write(t,'$$a=\\frac{1}{2}$$')
 await wait(()=>q('.math-result mfrac'))
 for(let i=0;i<30;i++)write(t,'$$a=\\frac{'+i+'}{3}$$')
 await wait(()=>q('.math-result')?.textContent.includes('29'))
 assert(src.value.includes('{29}')&&q('textarea')===t)
 key(t,'Escape');await sleep(80);await wait(readyEdit);assert(src.value===sample)
 })
 await test('表格、正文编辑和反向同步',async()=>{
 dbl(q('table:not(.md2word-equation) td'));let t=q('textarea')
 write(t,' 55 ');key(t,'Enter',true);await sleep(80);await wait(readyEdit)
 assert(src.value.includes('| 55 |'))
 const head=q('main.editing .mdw-0 h1');dbl(head);t=q('textarea');assert(t,'标题无法编辑');write(t,'第2章 中文修订');key(t,'Enter',true)
 await sleep(80);await wait(readyEdit);assert(src.value.startsWith('# 第2章 中文修订'))
 src.value+='\n\n左侧新增';changed();await wait(readyEdit);assert(doc().body.textContent.includes('左侧新增'))
 })
 await test('Word 导出、原生公式和回读',async()=>{
 await exportTo(dest);await api('fixture',{exported:dest})
 const html=await api('convert',{mode:'read',src:dest,cfg})
 assert(html.includes('(2.5)')&&html.includes('math')&&html.includes('data:image'),html.slice(0,210))
 
 })
 await test('Word 模板识别、主题字体、继承及段落单位',()=>{
  const parts={
   document:'<w:document xmlns:w="urn:w"><w:body><w:p><w:pPr><w:pStyle w:val="xy"/><w:spacing w:before="156"/><w:ind w:firstLine="640"/></w:pPr><w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>目录以外的标题</w:t></w:r></w:p><w:p><w:r><w:t>正文内容</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>2.1 分节</w:t></w:r></w:p></w:body></w:document>',
   styles:'<w:styles xmlns:w="urn:w"><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia" w:asciiTheme="minorHAnsi"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="xy"><w:basedOn w:val="a"/><w:name w:val="标题 1"/><w:pPr><w:spacing w:beforeLines="50"/><w:ind w:firstLineChars="200"/></w:pPr></w:style></w:styles>',
   theme:'<a:theme xmlns:a="urn:a"><a:minorFont><a:latin typeface="Cambria"/><a:font script="Hans" typeface="仿宋"/></a:minorFont></a:theme>'
  }
  const rows=detectWordLayout(parts).text,h=rows[1].style
  assert(h.size===16&&h.font==='仿宋'&&h.latin==='Cambria'&&h.before===.5&&h.beforeUnit==='line')
  assert(h.indent===2&&h.indentUnit==='char'&&rows[2].source==='推测标题')
  assert(rows[3].source==='沿用当前'&&rows[0].style.size===12)
  assert(!safeWordFont("bad';color:red")&&!safeWordFont('a<b'))
 })
 await test('从 DOCX 创建模板、独立修改六级标题、复制及导出回读',async()=>{
  const before=JSON.stringify(cfg)
  try{
   await run('settings')
   const data=wordTemplateData(await api('word_layout',{src:dest}),'测试排版.docx',draft)
   assert(data.value.textStyles[1].beforeUnit==='line'&&data.value.textStyles[1].before===.5)
   editTemplate('word',data)
   assert(by('wordSummary').querySelectorAll('tbody tr').length===11)
   by('presetConfirm').click()
   assert(draftName==='测试排版'&&all('.styleLevels button').length===7)
   draft.gridPitch=312
   write(by('style_before'),'3');write(by('style_lineRule'),'auto');write(by('style_line'),'1.5')
   all('.styleLevels button')[6].click()
   write(by('style_font'),'楷体');write(by('style_latin'),'Cambria');write(by('style_size'),'13.5')
   write(by('style_after'),'8');by('style_afterUnit').value='pt';by('style_afterUnit').onchange()
   by('style_bold').click()
   const layout=importedLayout(JSON.parse(JSON.stringify(templateData(draftName,draft))))
   assert(layout.textStyles[6].font==='楷体'&&!layout.textStyles[6].bold&&layout.textStyles[1].font==='宋体')
   const html=await clipboardHtml(formatted('<h6>第六级</h6><p>正文</p>',layout))
   assert(html.includes('13.5pt')&&html.includes('楷体')&&html.includes('margin-bottom:8pt')&&html.includes('150.000%'))
   const raw='# 标题\n\n正文示例。\n\n###### 第六级'
   const src=await api('convert',{...build(raw,'docx').args,cfg:layout,dst:dir+'导入模板回读.docx',overwrite:true})
   const {text:rows,page}=detectWordLayout(await api('word_layout',{src}))
   const h=rows[6].style,b=rows[0].style
   assert(h.font==='楷体'&&h.latin==='Cambria'&&h.size===13.5&&h.after===8&&h.afterUnit==='pt'&&!h.bold,JSON.stringify(h))
   assert(page.gridPitch===312&&b.before===3&&b.line===1.5&&b.lineRule==='auto',JSON.stringify(b))
   assert(JSON.stringify(cfg)===before)
  }finally{by('presetDialog').close();by('layout').close()}
 })
 await test('多节页边距、表格样式继承和自动题注域',()=>{
  const parts={
   document:'<w:document xmlns:w="urn:w"><w:body><w:p><w:pPr><w:sectPr><w:pgMar w:top="800"/></w:sectPr></w:pPr><w:r><w:t>封面</w:t></w:r></w:p>'+
    '<w:p><w:r><w:t>普通正文。图 1 显示结果。</w:t></w:r></w:p>'+
    '<w:p><w:r><w:instrText> SEQ Figure </w:instrText><w:rPr><w:sz w:val="21"/></w:rPr><w:t>示例图片</w:t></w:r></w:p>'+
    '<w:p><w:fldSimple w:instr=" SEQ 表 "><w:r><w:rPr><w:sz w:val="26"/></w:rPr><w:t>样本统计</w:t></w:r></w:fldSimple></w:p>'+
    '<w:tbl><w:tblPr><w:tblStyle w:val="derived"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>列</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>值</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'+
    '<w:sectPr><w:pgMar w:top="1440" w:left="1800" w:gutter="144"/></w:sectPr></w:body></w:document>',
   styles:'<w:styles xmlns:w="urn:w"><w:style w:type="table" w:styleId="grid"><w:tblPr><w:tblBorders><w:insideV w:val="single"/><w:left w:val="single"/></w:tblBorders></w:tblPr></w:style><w:style w:type="table" w:styleId="derived"><w:basedOn w:val="grid"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:fill="D3E1FF"/></w:tcPr></w:tblStylePr></w:style></w:styles>'
  }
  const info=detectWordLayout(parts),c=styleFromWord(info,defaults)
  assert(info.sections===2&&c.top===2.54&&c.left===3.175&&c.gutter===.254)
  assert(c.captionStyles[0].size===10.5&&c.captionStyles[1].size===13)
  assert(c.table==='普通网格'&&c.tableStyles[0].bold&&c.tableStyles[0].fill==='#D3E1FF'&&!c.tableStyles[1].bold)
  assert(checkedTableLines(c.tableLines).outer.color==='auto')
  const blank=detectWordLayout({...parts,styles:null})
  assert(blank.table.kind==='无边框')
 })
 await test('三线表、图题表题独立编辑、JSON 和 DOCX 往返',async()=>{
  const original=JSON.stringify(cfg)
  try{
   await run('settings')
   const data=wordTemplateData(await api('word_layout',{src:dest}),'图表模板.docx',draft)
   assert(data.value.table==='三线表'&&data.value.left===2.5&&data.hasTable)
   assert(data.value.tableLines.outer.width===1.5&&data.value.tableLines.inside.width===.75)
   editTemplate('word',data);by('presetConfirm').click()
   settingsTab(1)
   write(by('style_font'),'黑体');write(by('style_size'),'13');write(by('cellFill'),'#d3e1ff')
   all('.styleLevels button')[1].click()
   write(by('style_font'),'仿宋');write(by('style_size'),'10');write(by('style_vertical'),'靠下')
   settingsTab(4)
   all('.styleLevels button')[1].click()
   write(by('style_font'),'楷体');write(by('style_size'),'10.5')
   all('.styleLevels button')[2].click()
   write(by('style_font'),'微软雅黑');write(by('style_size'),'12');write(by('style_align'),'左对齐')
   const layout=importedLayout(JSON.parse(JSON.stringify(templateData(draftName,draft))))
   const html=await clipboardHtml(formatted('<figure><figcaption>图 1</figcaption></figure><table><caption>表 1</caption><tr><th>标题</th></tr><tr><td>数据</td></tr></table>',layout))
   assert(html.includes('楷体')&&html.includes('微软雅黑')&&html.includes('仿宋')&&html.includes('#d3e1ff'))
   const src=await api('convert',{...build(sample,'docx').args,cfg:layout,dst:dir+'图表模板回读.docx',overwrite:true})
   const {table,captions}=detectWordLayout(await api('word_layout',{src}))
   assert(table.kind==='三线表'&&table.header.font==='黑体'&&table.header.size===13&&table.body.size===10&&table.body.vertical==='靠下',JSON.stringify(table))
   assert(table.lines.outer.width===1.5&&table.lines.inside.width===.75)
   assert(captions[0].style.font==='楷体'&&captions[1].style.font==='微软雅黑'&&captions[1].style.align==='左对齐',JSON.stringify(captions))
   assert(JSON.stringify(cfg)===original)
  }finally{by('presetDialog').close();by('layout').close()}
 })
 await test('缺图保护、输出参数校验',async()=>{
 for(const [raw,extra] of [['![图片](missing_abc.png)',''],['abc','--output=illegal.docx']]){
 let rejected=false
 try{await api('convert',{...build(raw,'docx').args,extra,dst:dest,overwrite:true})}catch{rejected=true}
 assert(rejected)
 }
 assert((await api('convert',{mode:'read',src:dest,cfg})).includes('(2.5)'))
 })
 await test('保留手写编号、章节自定义与表格样式',async()=>{
 const raw='$$q=1\\tag{6-2}$$\n\n$$q=2$$'
 const a=prepare(raw,{...cfg,numbering:'保留原编号'})
 assert(a.text.includes('\\tag{6-2}'))
 const b=prepare(raw,{...cfg,chapter_mode:'自定义章节号',chapter:9,start:3})
 assert(b.text.includes('mdw-number="9.3"')&&b.text.includes('mdw-number="9.4"')&&!b.text.includes('\\tag'),b.text)
 const code=formatted('<table><tr><td>1</td></tr></table>',{...cfg,cell_align:'右对齐'})
 assert(code.includes('text-align:right'),code.slice(-320))
 })
 await test('自定义模板、目录、参数及另存',async()=>{
 const dst=dir+'模板结果.docx'
 const p=await api('convert',{...build('# 实验\n\n段落 $x^2$','docx').args,dst,template:dest,toc:true,extra:'--number-sections'})
 const c=await api('savecopy',{src:p,dst:dir+'副本.docx'})
 assert((await api('convert',{mode:'read',src:c,cfg})).includes('实验'))
 })
 await test('A4 分页、长表续页',async()=>{
 linked=false;set('# 长表\n\n| 序号 | 说明 |\n|---|---|\n'+Array.from({length:96},(_,i)=>'| '+i+' | 测试 |').join('\n'))
 await run('convert');assert(all('.sheet',doc()).length>=3&&all('tbody tr',doc()).length===96&&q('thead[data-repeat]'))
 assert(renderedCounts.words===294&&resultStats(q('main')).words===294,JSON.stringify(renderedCounts))
 activeFrame.contentWindow.mdPager.go(1)
 })
 await test('Ctrl + 滚轮缩放 A4、页面定位和恢复适配',async()=>{
  const w=activeFrame.contentWindow,sheets=all('.sheet',doc()),page=sheets[1]
  const width=page.getBoundingClientRect().width,ver=version,raw=src.value
  w.scrollTo(0,page.offsetTop-12)
  const position=()=>{const r=page.getBoundingClientRect();return (180-r.top)/r.height}
  const original=position()
  try{
   assert(!wheel(page,120,false)&&wheel(page,-120))
   assert(Math.abs(page.getBoundingClientRect().width/width-1.1)<.005&&Math.abs(original-position())<.005,'锚点偏移')
   assert(by('sourceZoom').textContent==='100%'&&by('previewZoom').textContent==='110%')
   w.dispatchEvent(new Event('resize'))
   assert(Math.abs(page.getBoundingClientRect().width/width-1.1)<.005)
   assert(wheel(page,120)&&Math.abs(page.getBoundingClientRect().width-width)<1)
   for(let i=0;i<22;i++)wheel(page,-120)
   assert(by('previewZoom').textContent==='300%'&&doc().documentElement.scrollWidth>w.innerWidth)
   assert(version===ver&&src.value===raw&&all('.sheet',doc()).length===sheets.length&&q('.sheet')===sheets[0])
   await wait(()=>by('pages').textContent.startsWith('第 2 /'))
   const left=w.scrollX
   w.mdPager.go(1);await wait(()=>by('pages').textContent.startsWith('第 3 /'))
   assert(left>0&&w.scrollX===left,'翻页时横向位置丢失')
   w.mdPager.go(-1);await wait(()=>by('pages').textContent.startsWith('第 2 /'))
   by('previewZoom').click()
   assert(Math.abs(page.getBoundingClientRect().width-width)<1&&w.scrollX===0)
   await wait(()=>by('pages').textContent.startsWith('第 2 /'))
   w.mdPager.go(1);await wait(()=>by('pages').textContent.startsWith('第 3 /'))
  }finally{by('previewZoom').click()}
 })
 await test('双向定位 · 放大后跨页长表及重复表头',async()=>{
  const pos=src.value.indexOf('88 |')
  const cell=all('tbody td',doc()).find(x=>x.textContent.trim()==='88')
  wheel(q('.sheet'),-120)
  try{
   src.setSelectionRange(pos,pos);await run('toPreview')
   const r=cell.getBoundingClientRect()
   assert(r.top>0&&r.bottom<activeFrame.clientHeight&&by('previewZoom').textContent==='110%')
   dbl(q('thead[data-repeat] th'))
   assert(src.selectionStart===src.value.indexOf('序号'))
   dbl(cell);assert(src.selectionStart===pos)
  }finally{by('previewZoom').click()}
 })
 await test('行内、方括号、数学围栏及章节切换',async()=>{
 const raw='# 第三章\n\n行内 $x$ 与 \\(y\\) ，见式 \\eqref{eq:a}。\n\n$$a\\label{eq:a}$$\n\n\\[b\\]\n\n# 第4章\n\n~~~math\nc\n~~~'
 const opt=build(raw,'html','',{}).args
 const html=formatted(await api('convert',opt),cfg)
 const t=document.createElement('template');t.innerHTML=html
 const labels=all('.md2word-equation tr td:last-child',t.content).map(e=>e.textContent.trim())
 assert(labels.join(',')==='(3.1),(3.2),(4.1)'&&all('math',t.content).length===5,labels.join()+' '+all('math',t.content).length)
 })
 await test('批量递归、同名避让和已存在跳过',async()=>{
 files=[];await addPaths([info.dir]);assert(files.length===2)
 by('same').checked=by('tree').checked=false;by('dir').value=info.dir
 const r=await batch();assert(r.ok===2&&doneFiles[0].dst!==doneFiles[1].dst,JSON.stringify(r))
 })
 await test('切换批量结果及各自的同名图片',async()=>{
 const first=q('img').src;await readOutput(1);const second=q('img').src
 assert(first.startsWith('data:image/png')&&second.startsWith('data:image/png')&&first!==second)
 await Promise.all([readOutput(1),readOutput(0),readOutput(1),readOutput(0)])
 assert(q('img').src===first&&output.doc===doneFiles[0].dst&&!reading&&!nextRead)
 assert(renderedCounts.chars===resultStats(q('main')).chars)
 const b=await batch();assert(b.skip===1&&b.ok===1&&doneFiles[0].dst.endsWith(' (3).docx'))
 })
 await test('多目录合并与含空格图片路径',async()=>{
 by('same').checked=true
 const r=await batch();assert(r.ok===2)
 await merge();assert(output.text.includes('E=mc'))
 const imgs=all('img',doc());assert(imgs.length===2&&imgs[0].src!==imgs[1].src)
 const dest=dir+'合并多图.docx';await exportTo(dest)
 const result=await api('convert',{mode:'read',src:dest,cfg})
 assert((result.match(/data:image\/png/g)||[]).length===2)

 })
 await test('递归开关、保留目录和覆盖选项',async()=>{
 assert((await api('files',{paths:[info.dir],recursive:false})).length===0)
 const t=await api('plan',{items:files,tree:true,dir:info.dir,overwrite:true})
 assert(t[0].dst.endsWith('A\\同名.docx')&&t[1].dst.endsWith('B\\同名.docx')&&t[0].overwrite)
 })
 await test('批量失败重试',async()=>{
 by('same').checked=true;by('overwrite').checked=true;files[1].src=dir+'B\\失败.md'
 const r=await batch();assert(r.fail===1&&r.ok===1)
 files[1].src=dir+'B\\同名.md'
 const v=await batch(true);assert(v.ok===1)
 })
 await test('连续编号 160 式 × 40 轮',async()=>{
 output=null;linked=true;overrides={};cfg.numbering='全文连续'
 const text=Array.from({length:160},(_,i)=>'$$x_{'+i+'}=a+b$$').join('\n\n')
 set(text);await wait(readyEdit)
 const win=activeFrame;const start=performance.now()
 for(let k=0;k<40;k++){dbl(q('td.editable-number'));const f=q('.number-input');write(f,String(k+2));key(f,'Enter');assert(all('td.editable-number',doc())[159].textContent==='('+(161+k)+')')}
 report.times.renumber=Math.round(performance.now()-start)
 assert(win===activeFrame&&src.value===text)
 })
 await test('公式插入、引用选择、清空与撤销编辑',async()=>{
 await run('edit');await sleep(50);set('例子');src.focus();src.setSelectionRange(2,2)
 const click=i=>all('#insertMenu button')[i].click()
 click(0);await sleep(50);assert(src.value.includes('\\label{eq:1}'),src.value.slice(-90))
 click(3);await sleep(40);qChoice()
 function qChoice(){by('choiceList').querySelector('button').click()}
 assert(src.value.includes('\\eqref{eq:1}'))
 await run('clear');assert(!src.value&&!viewer.querySelector('iframe'))
 })
 await test('万字文档及导出',async()=>{
 linked=false;overrides={};set(('雷达信号处理实验数据记录。'.repeat(45)+'\n\n$$x=\\sqrt{1+y^2}$$\n\n').repeat(20))
 await run('convert');assert(all('.sheet',doc()).length>5)
 await exportTo(dir+'长文.docx')
 })
 for(const [caseIndex,item] of (info.cases||[]).entries()){
 await test('对照样本 '+item.name,async()=>{
  cfg={...item.cfg};profileName=item.activeProfile||cfg.preset;overrides={};linked=false;output=null
  set(item.md)
  const advanced=item.template?{template:item.template,toc:true,extra:'--number-sections'}:{}
  const source=build(item.md,'html')
  Object.assign(source.args,advanced)
  const page=formatted(await api('convert',source.args),cfg)
  const html=await clipboardHtml(page)
  const doc=await api('convert',{...build(item.md,'docx').args,...advanced,dst:dir+caseIndex+'.docx',overwrite:true})
  await api('fixture',{caseIndex,exported:doc,prepared:source.meta.text,page,html})
  if(item.name.includes('雷达全文')){
   assert((html.match(/<m:oMath>/g)||[]).length===141&&!html.includes('<annotation'),'全文原生公式未完全转换')
   await run('convert')
   assert(all('math',activeFrame.contentDocument).length===141&&all('caption',activeFrame.contentDocument).length===2,'全文公式和题注')
   report.times[item.name+'页数']=all('.sheet',activeFrame.contentDocument).length
   await run('edit');await wait(readyEdit)
   const cap=all('caption',activeFrame.contentDocument)[1]
   assert(cap.textContent.includes('不同检测算法')&&cap.querySelector('math'))
   const td=cap.closest('table').querySelector('tbody td')
   dbl(td);const field=q('textarea')
   assert(field.value.trim()==='固定门限检测','表格编辑行号 '+field.value.slice(0,70))
   write(field,' 修改值 ');key(field,'Enter',true);await sleep(80);await wait(readyEdit)
   assert(src.value.includes('| 修改值 |')&&src.value.includes('### 表 2 不同检测算法'))
   linked=false;invalidate()
  }
 })
 }
 await window.__TAURI__.core.invoke('ready',{report:JSON.stringify(report,null,2)})
}
