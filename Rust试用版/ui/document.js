'use strict';
const all=(q,p=document)=>Array.from(p.querySelectorAll(q)), by=id=>document.getElementById(id)
const api=(op,a={})=>window.__TAURI__.core.invoke('api',{op,a})
const quote=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
const cnNum=s=>{
 let num=0,d=0
 for(const ch of s.replaceAll('〇','零').replaceAll('两','二')){
 if('十百'.includes(ch)){num+=(d||1)*(ch==='十'?10:100);d=0}else d='零一二三四五六七八九'.indexOf(ch)
 }return num+d
}
function cleanAI(text){
 let fence=null
 return text.split('\n').map(line=>{
 if(fence){if(line.trim().endsWith(fence))fence=null;return line}
 const m=line.match(/^ {0,3}(\x60{3,}|~{3,}|\$\$|\\\[)/)
 if(m){if(!line.trim().slice(m[1].length).endsWith(m[1]==='\\['?'\\]':m[1]))fence=m[1]==='\\['?'\\]':m[1];return line}
 if(/^(?:    |\t)/.test(line))return line
 line=line.replace(/^( {0,3})[•●]\s+/,'$1* ').replace(/^( *)(?:\\?\*){2}\s*(.+?[：:])\s*(?:\\?\*){2}/,'$1**$2**')
 if(/[：:](?:\*\*)?\s+[*•●]\s/.test(line)&&!line.includes('$'))line=line.replace(/\s+[*•●]\s+/g,'\n* ')
 return line
 }).join('\n').replace(/([^\n])\n---\s*\n(?=\*\*)/g,'$1\n\n---\n\n')
}
function blocks(text){
 const protectedSpans=Array.from(text.matchAll(tokenRE)).filter(m=>m.groups.eq||m.groups.code)
 let i=0,a=0,line=1,last=0,out=[]
 const add=b=>{if(text.slice(a,b).trim()){line+=text.slice(last,a).split('\n').length-1;last=a;out.push({a,b,line,raw:text.slice(a,b)})}}
 for(const m of text.matchAll(/\n(?:[ \t]*\n)+/g)){
 while(i<protectedSpans.length&&protectedSpans[i].index+protectedSpans[i][0].length<=m.index)i++
 const end=m.index+m[0].length
 if(i<protectedSpans.length&&protectedSpans[i].index<=m.index||/^(?:Table)?:[ \t]/.test(text.slice(end,end+8)))continue
 add(m.index);a=end
 }
 add(text.length);return out
}
function prepare(source,c,overrides={},mode='html'){
 const edit=mode==='edit', docx=mode==='docx',auto=c.numbering!=='保留原编号'
 const spans=edit?blocks(source):[]
 const text=cleanAI(edit?spans.map((b,i)=>'::::: {.mdw-'+i+'}\n\n'+b.raw+'\n\n:::::').join('\n\n'):source)
 const series={},issues=[],refs=[],targets=new Map(),changes=[],seen=new Set(),lastSeq={},manual=new Set()
 const tokens=Array.from(text.matchAll(tokenRE))
 if(!auto)for(const m of tokens)if(m.groups.eq||/^ *(?:\x60+|~+)math/.test(m[0]))for(const t of m[0].matchAll(/\\tag\s*\{([^{}]+)\}/g))manual.add(t[1].trim())
 let chap=0,fig=0,tbl=0,count=c.start,line=1,pos=0
 for(const m of tokens){
 const g=m.groups,raw=m[0]
 line+=text.slice(pos,m.index).split('\n').length-1;pos=m.index
 const problem=msg=>issues.push({line,msg:'第 '+line+' 行，'+msg})
 if(g.head){
 const h=raw.replace(/^#\s+/,'').trim()
 if(['摘要','目录','致谢','参考文献','附录','Abstract'].includes(h))continue
 const a=h.match(/^(?:第\s*)?(\d+)(?=[章节.、\s]|$)/),b=h.match(/^第\s*([零〇一二三四五六七八九十百两]+)\s*章/)
 chap=a?+a[1]:b?cnNum(b[1]):chap+1
 if(c.caption_chapters)fig=tbl=0
 continue
 }
 if(g.ref){refs.push({m,line,key:raw.split('{')[1].slice(0,-1)});continue}
 if(g.code&&!/^ *(?:\x60+|~+)math\s*\n/.test(raw))continue
 if(g.bad||g.single){problem('数学定界符未配对 '+raw);continue}
 let labels=[],value,out
 if(g.inline||g.eq||g.code){
 const braces=raw.replace(/\\[{}]/g,'')
 if(braces.split('{').length!==braces.split('}').length)problem('公式花括号不配对')
 if(g.inline)continue
 const tags=Array.from(raw.matchAll(/\\tag\s*\{([^{}]*)\}/g),x=>x[1].trim())
 labels=Array.from(raw.matchAll(/\\label\s*\{([^{}]+)\}/g),x=>x[1])
 if(tags.length>1||tags[0]==='')problem('编号为空或存在多个编号')
 if(!auto&&!tags.length&&!labels.length)continue
 let no=tags[0]
 if(no){
 if(seen.has(no))problem('公式编号 ('+no+') 重复')
 seen.add(no)
 const z=no.match(/^(.*?)(\d+)$/)
 if(z){if(+z[2]>lastSeq[z[1]]+1)problem('公式编号跳至 '+no);lastSeq[z[1]]=+z[2]}
 }
 if(auto){
 const key=c.numbering==='按章编号'?String(c.chapter_mode==='自定义章节号'?c.chapter:chap||1)+(c.separator.startsWith('点号')?'.':'-'):''
 const gr=series[key]??={prefix:overrides[key]?.prefix??key,start:overrides[key]?.start??c.start,count:0}
 no=gr.prefix+(gr.start+gr.count++)
 }else if(!no){while(manual.has(String(count)))count++;no=String(count++)}
 else count=Math.max(count+1,Number(no)+1||0)
 value='('+no+')'
 out=raw.replace(/\\label\s*\{[^{}]+\}/g,'')
 if(auto||!tags[0]){
 out=out.replace(/\\tag\s*\{[^{}]*\}/g,'')
 const attr='mdw-number="'+no+'"'
 out=g.code?out.replace(/^( *[\x60~]+)math[ \t]*\n/,'$1{.math '+attr+'}\n'):out.slice(0,-2).trimEnd()+out.slice(-2)+'[]{'+attr+'}'
 }
 }else{
 labels=Array.from(raw.matchAll(/\{#((?:fig|tbl):[-\w.:\u4e00-\u9fff]+)\}/g),x=>x[1])
 if(!c.figures&&!labels.length)continue
 const label=g.fig?'图':'表',num=(c.caption_chapters?(chap||1)+'-':'')+(g.fig?++fig:++tbl)
 const title=(g.fig?g.alt:raw.replace(/^ *(?:Table)?:\s*/,'')).replace(/\{#(?:fig|tbl):[^}]+\}/g,'').trim()
 const prior=title.match(/^[图表]\s*\d+(?:[-.]\d+)*/)
 value=prior?prior[0]:label+num
 const cap=prior?title:value+'  '+title
 out=g.fig?'!['+cap+raw.slice(raw.indexOf(']')).replace(/\{#fig:[^}]+\}/g,''):': '+cap
 }
 for(const key of labels){if(targets.has(key))problem('标签重复 '+key);targets.set(key,value)}
 changes.push([m.index,m.index+raw.length,out])
 }
 for(const [k,group] of Object.entries(series))if(group.prefix!==k&&series[group.prefix]){
 const fix={...overrides,[k]:{prefix:k,start:group.start}};return prepare(source,c,fix,mode)
 }
 const marks=new Map()
 for(const {m,key,line} of refs){
 let value=targets.get(key)
 if(!value){issues.push({line,msg:'第 '+line+' 行，找不到引用 '+key});continue}
 if(docx){if(!marks.has(value))marks.set(value,marks.size+1);value='['+value+'](#MDWref'+marks.get(value)+')'}
 else if(edit&&auto&&value.startsWith('('))value='['+value+']{.mdw-ref}'
 changes.push([m.index,m.index+m[0].length,value])
 }
 let result='';pos=0
 for(const [start,end,repl] of changes.sort((a,b)=>a[0]-b[0])){result+=text.slice(pos,start)+repl;pos=end}
 return {text:result+text.slice(pos),series,issues,spans,targets}
}
function renumber(groups,overrides,current,value){
 const parts=current.match(/^(\d+[.-])?(\d+)$/)
 const pair=Object.entries(groups).find(([k,g])=>g.prefix===(parts?.[1]||''))
 if(!pair||!parts)throw Error('请重新选择编号')
 const [key,g]=pair,idx=+parts[2]-g.start
 const m=value.trim().replace(/^[（(](.*)[）)]$/,'$1').match(/^(?:(\d{1,3})[.．－-])?(\d{1,9})$/)
 if(!m||m[1]&&(!key||!+m[1]))throw Error('请输入有效的正整数编号')
 const prefix=m[1]?Number(m[1])+key.slice(-1):g.prefix,start=Number(m[2])-idx
 if(idx<0||idx>=g.count||start<1||start>999)throw Error('这是第 '+(idx+1)+' 条公式，起始序号应在 1 至 999 之间')
 if(Object.entries(groups).some(([k,x])=>k!==key&&(k===prefix||x.prefix===prefix)))throw Error('该章节编号已经使用')
 const change=[g.prefix,g.start,prefix,start,g.count]
 overrides[key]={prefix,start};Object.assign(g,overrides[key]);return change
}
function formula(text,caret){
 const pos=Array.from(text).slice(0,caret).join('').length
 const list=Array.from(text.matchAll(tokenRE)).filter(m=>m.groups.eq||m.groups.inline||/^ *(?:\x60+|~+)math/.test(m[0]))
 const m=list.find(m=>m.index<=pos&&pos<=m.index+m[0].length)||list[0]
 if(!m)throw Error('公式尚未写完')
 const width=m[0].startsWith('$')&&!m[0].startsWith('$$')?1:2
 const tex=(m.groups.code?m[0].split('\n').slice(1,-1).join('\n'):m[0].slice(width,-width)).replace(/\\(?:label|tag)\s*\{[^{}]*\}/g,'').trim()
 if(!tex||tex.split('{').length!==tex.split('}').length)throw Error('公式尚未写完')
 return {tex,kind:m.groups.inline?'InlineMath':'DisplayMath'}
}
