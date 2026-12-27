async function runTests(info){
 const report={passed:[],failed:[],times:{},warnings:[]}
 const dir=info.dir+'\\',dest=dir+'验证.docx'
 const assert=(v,n='断言失败')=>{if(!v)throw Error(n)}
 const sleep=t=>new Promise(r=>setTimeout(r,t))
 async function wait(fn){for(let i=0;i<180;i++){if(fn())return;await sleep(35)}throw Error('等待超时 '+statusBar.textContent+' '+by('toast').textContent)}
 const test=async(n,fn)=>{const t=performance.now();try{await fn();report.passed.push(n)}catch(e){report.failed.push([n,String(e),e.stack?.slice(0,290)])}report.times[n]=Math.round(performance.now()-t)}
 const run=async(id)=>{await by(id).onclick({target:by(id)})}
 const sample='# 第2章 多普勒效应\n\n由式 \\eqref{eq:fd} 得到速度。见表 \\ref{tbl:t}、\\ref{fig:plot}。\n\n$$x=1$$\n\n$$f_d=\\frac{2v_r}{\\lambda}\\label{eq:fd}$$\n\n$$y=2$$\n\n| 信噪比 | 正确率 |\n|---:|---:|\n| 5 | 95 |\n| 8 | 99 |\n\n: 检测数据 {#tbl:t}\n\n![试验图](样图.png){#fig:plot}\n\n# 第3章 计算\n\n$$z=3$$'
 const doc=()=>activeFrame.contentDocument
 const q=selector=>doc().querySelector(selector)
 const cells=()=>all('td.editable-number',doc()).map(x=>x.textContent.trim()).join(',')
 const dbl=x=>x.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}))
 const key=(x,k,ctrl=false)=>x.dispatchEvent(new KeyboardEvent('keydown',{key:k,ctrlKey:ctrl,bubbles:true}))
 const write=(x,v)=>{x.value=v;x.dispatchEvent(new Event('input',{bubbles:true}))}
 const set=text=>{src.value=text;changed()}
 const readyEdit=()=>!rendering&&!!activeFrame&&q('main.editing')&&!q('textarea')&&previewKey
 await test('四套预设及五个设置页',async()=>{
 await run('settings');for(let i=0;i<4;i++){preset.selectedIndex=i;preset.onchange();for(let j=0;j<5;j++)settingsTab(j);assert(draft.preset===preset.value)}
 preset.selectedIndex=1;preset.onchange();settingsTab(2);await run('apply');assert(cfg.table==='三线表')
 })
 cfg={...Object.values(config.presets)[1],resource:info.dir}
 await api('fixture',{text:'# 试验\n\n'+'$$E=mc^2$$'})
 await test('Markdown 检查与代码块',()=>{
 const p=prepare('~~~python\n$$x$$\n~~~\n\n$$a\\tag{1}$$\n\n$$b\\tag{1}$$\n\n\\ref{missing}',cfg)
 assert(Object.values(p.series)[0].count===2&&p.issues.length===2)
 assert(cleanAI('已知： * 功率 * 转速').includes('\n* 功率'))
 })
 await test('图片、引用、转换与剪贴板封装',async()=>{
 set(sample);await run('convert')
 assert(activeFrame&&lastCopySize>2000,by('toast').textContent)
 assert(q('img')?.src.startsWith('data:image/')&&q('math mfrac')&&doc().body.textContent.includes('(2.2)'))
 assert(all('table:not(.md2word-equation) td',doc()).every(x=>x.style.textAlign==='center'))
 })
 await test('双向编辑与独立编号',async()=>{
 await run('edit');await wait(readyEdit)
 assert(cells()==='(2.1),(2.2),(2.3),(3.1)',cells())
 const field=()=>q('.number-input')
 dbl(all('td.editable-number',doc())[1]);write(field(),'1');key(field(),'Enter')
 assert(q('.number-hint.invalid'));write(field(),'2.5');key(field(),'Enter')
 assert(cells()==='(2.4),(2.5),(2.6),(3.1)'&&q('.mdw-ref').textContent==='(2.5)'&&src.value===sample,cells())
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
 dbl(q('main.editing .mdw-0 h1'));t=q('textarea');write(t,'第2章 中文修订');key(t,'Enter',true)
 await sleep(80);await wait(readyEdit);assert(src.value.startsWith('# 第2章 中文修订'))
 src.value+='\n\n左侧新增';changed();await wait(readyEdit);assert(doc().body.textContent.includes('左侧新增'))
 })
 await test('Word 导出、原生公式和回读',async()=>{
 await exportTo(dest)
 const html=await api('convert',{mode:'read',src:dest,cfg})
 assert(html.includes('(2.5)')&&html.includes('math')&&html.includes('data:image'),html.slice(0,210))
 await api('fixture',{exported:dest})
 })
 await test('缺图保护、输出参数校验',async()=>{
 for(const [raw,extra] of [['![图片](missing_abc.png)',''],['abc','--output=illegal.docx']]){
 let rejected=false
 try{await api('convert',{...build(raw,'docx').args,extra,dst:dest,overwrite:true})}catch{rejected=true}
 assert(rejected)
 }
 assert((await api('convert',{mode:'read',src:dest,cfg})).includes('(2.5)'))
 })
 await test('A4 分页、长表续页',async()=>{
 linked=false;set('# 长表\n\n| 序号 | 说明 |\n|---|---|\n'+Array.from({length:96},(_,i)=>'| '+i+' | 测试 |').join('\n'))
 await run('convert');assert(all('.sheet',doc()).length>=3&&all('tbody tr',doc()).length===96&&q('thead[data-repeat]'))
 activeFrame.contentWindow.mdPager.go(1)
 })
 await test('批量递归、同名避让和已存在跳过',async()=>{
 files=[];await addPaths([info.dir]);assert(files.length===2)
 by('same').checked=by('tree').checked=false;by('dir').value=info.dir
 const r=await batch();assert(r.ok===2&&doneFiles[0].dst!==doneFiles[1].dst,JSON.stringify(r))
 const b=await batch();assert(b.skip>=1)
 await merge();assert(output.text.includes('E=mc'))
 })
 await test('批量失败重试',async()=>{
 by('same').checked=true;files[1].src=dir+'B\\失败.md'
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
 await test('万字文档及导出',async()=>{
 linked=false;overrides={};set(('雷达信号处理实验数据记录。'.repeat(45)+'\n\n$$x=\\sqrt{1+y^2}$$\n\n').repeat(20))
 await run('convert');assert(all('.sheet',doc()).length>5)
 await exportTo(dir+'长文.docx')
 })
 await test('Word 实际分页环境',async()=>{
 try{const data=await api('pdf',{src:dest});assert(data.startsWith('JVBER'));report.pdf=true}catch(e){report.warnings.push(String(e).slice(0,260));report.pdf=false;throw Error('未完成 Word PDF 验收')}
 })
 await window.__TAURI__.core.invoke('ready',{report:JSON.stringify(report,null,2)})
}