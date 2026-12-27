async function pasteBenchmark(record){
 const sleep=ms=>new Promise(r=>setTimeout(r,ms))
 for(const n of [20,160,600,1600]){
 for(const kind of ['direct','button']){
 src.value='';changed();src.focus();await sleep(100)
 const sample=('# 第2章 目标估计\n\n式中速度通过 $f_d$ 得到，雷达信号处理实验数据记录。\n\n$$x=\\sqrt{1+y^2}$$\n\n').repeat(n)
 const t=performance.now()
 if(kind==='button')insert(sample)
 else {src.value=sample;src.dispatchEvent(new InputEvent('input',{inputType:'insertFromPaste'}))}
 const raw=performance.now()
 const native=getComputedStyle(src).color!=='rgba(0, 0, 0, 0)'
 const h=src.scrollHeight
 const layout=performance.now()
 if(src.value!==sample||h<20||(!native&&mirror.children.length!==6*n+1))throw Error('粘贴内容不一致')
 record({kind,chars:src.value.length,lines:6*n,native,handler:Math.round(raw-t),layout:Math.round(layout-t)})
 await sleep(500)
 }
 }
 src.value='';changed()
}