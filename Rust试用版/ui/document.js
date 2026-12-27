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

function formatted(raw,c){
 const t=document.createElement('template');t.innerHTML=raw
 const root=t.content
 const allowed=new Set('p br h1 h2 h3 h4 h5 h6 div span section article header footer nav strong b i em u s del ins mark small sub sup a blockquote pre code kbd ol ul li dl dt dd figure figcaption table caption colgroup col thead tbody tfoot tr th td math semantics annotation mrow mi mn mo mtext mspace ms mfrac msqrt mroot mstyle merror mpadded mphantom menclose msub msup msubsup munder mover munderover mmultiscripts mprescripts none mtable mtr mtd mfenced img'.split(' '))
 for(const el of all('*',root)){
 const tag=el.localName
 if(!allowed.has(tag)){el.remove();continue}
 const cls=el.getAttribute('class')||'',url=el.getAttribute('src')||'',align=el.style?.textAlign
 for(const a of Array.from(el.attributes))if(!/^(?:start|colspan|rowspan|display|mathvariant|mathsize|stretchy|fence|separator|symmetric|largeop|movablelimits|accent|accentunder|linethickness|notation|encoding|columnalign|rowalign|xmlns|alt|scriptlevel|displaystyle)$/.test(a.name))el.removeAttribute(a.name)
 if(/^(mdw-\d+|md2word-equation|mdw-ref)$/.test(cls))el.setAttribute('class',cls)
 if(tag==='math')el.setAttribute('xmlns','http://www.w3.org/1998/Math/MathML')
 if(tag==='img'){
 if(!/^data:image\/(png|gif|jpeg|bmp|webp|jpg);base64,/i.test(url)){el.replaceWith(document.createTextNode('[图片：'+el.alt+']'));continue}
 el.src=url;el.style.maxWidth=c.image+'%'
 }
 if(['left','right','center'].includes(align))el.style.textAlign=align
 }
 const font="font-family:'"+c.latin+"','"+c.font+"',serif;font-size:"+c.size+"pt;color:#202b38;"
 const align=x=>({'左对齐':'left','右对齐':'right','居中':'center'}[x]||'center')
 for(const p of all('p,li,figcaption,caption',root)){
 const cap=p.matches('figcaption,caption')||p.closest('figcaption,caption')
 const pic=p.querySelector('img'),eq=p.querySelector('math[display=block]')
 const a=pic?align(c.align):eq||cap?'center':null
 p.style.cssText=font+'margin:0 0 '+c.after+'pt;line-height:'+(eq||pic?'normal':c.line+'pt')+';text-indent:'+(a||p.closest('ol,ul,table,blockquote')?0:c.indent)+'em;'
 if(a){p.style.textAlign=a;p.setAttribute('align',a)}
 if(cap){p.style.fontSize=c.caption+'pt';p.style.fontWeight=c.bold?'bold':'normal';p.style.margin='4pt 0'}
 }
 for(const h of all('h1,h2,h3,h4,h5,h6',root)){
 h.style.cssText='font-family:'+c.heading+',sans-serif;font-weight:bold;color:#202b38;text-indent:0;font-size:'+(c[h.localName]||12)+'pt;margin:12pt 0 6pt;line-height:1.5'
 if(c.chapter_break&&h.localName==='h1')h.style.pageBreakBefore='always'
 }
 for(const table of all('table',root)){
 const rows=Array.from(table.rows),cells=rows[0]?.cells
 const eq=table.classList.contains('md2word-equation')||rows.length===1&&cells?.length===3&&cells[1].querySelector('math[display=block]')&&cells[2].textContent.trim().startsWith('(')
 table.style.cssText='width:100%;border-collapse:collapse;margin:8pt 0;'+(eq?'table-layout:fixed;':'')
 table.setAttribute('width','100%')
 if(eq){
 table.className='md2word-equation'
 all('col',table).forEach((col,i)=>col.style.width=[8,84,8][i]+'%')
 Array.from(cells).forEach((el,i)=>{
 const a=['left','center','right'][i],w=[8,84,8][i]+'%'
 el.setAttribute('align',a);el.setAttribute('width',w);el.setAttribute('valign','middle')
 el.style.cssText=font+'width:'+w+';border:none;padding:0;text-align:'+a+';vertical-align:middle;text-indent:0;'+(i===2?'white-space:nowrap':'')
 if(el.children[0]?.localName==='p')el.children[0].replaceWith(...el.children[0].childNodes)
 })
 continue
 }
 const three=c.table==='三线表',grid=c.table==='普通网格'
 if(three){table.style.borderTop=table.style.borderBottom='1.5pt solid black'}
 const latin=c.cell_latin==='跟随正文'?c.latin:c.cell_latin,cn=c.cell_font==='跟随正文'?c.font:c.cell_font
 for(const cell of all('th,td',table)){
 const h=cell.localName==='th',style=h?c.header_style:c.cell_style
 const ha=h?c.header_align:c.cell_align,va=({'靠上':'top','靠下':'bottom'}[c.cell_vertical]||'middle'),a=ha==='跟随 Markdown'?cell.style.textAlign||(h?'center':'left'):align(ha)
 const common="font-family:'"+latin+"','"+cn+"',serif;font-size:"+c.cell+'pt;font-weight:'+(style.includes('加粗')?'bold':'normal')+';font-style:'+(style.includes('斜体')?'italic':'normal')+';text-indent:0;text-align:'+a+';'
 cell.style.cssText=common+'padding:4pt 6pt;vertical-align:'+va+';'+(grid?'border:0.75pt solid #b8c3cf;':three&&h?'border-bottom:.75pt solid black;':'border:none;')
 cell.setAttribute('align',a);cell.setAttribute('valign',va)
 for(const p of all('p',cell))p.style.cssText=common+'margin:0'
 }
 }
 return t.innerHTML
}
function clipboardHtml(html){
 const t=document.createElement('template');t.innerHTML=html
 for(const cell of all('th,td',t.content)){
 if(cell.closest('table.md2word-equation')){
 const a=cell.getAttribute('align')||'center',w=cell.getAttribute('width')||'8%'
 const table=cell.closest('table');table.setAttribute('style',table.style.cssText+';mso-table-layout-alt:fixed;mso-table-lspace:0pt;mso-table-rspace:0pt;')
 if(!cell.textContent.trim())cell.textContent='\xa0'
 cell.innerHTML='<p align="'+a+'" style="width:auto;margin:0;line-height:normal;text-indent:0;text-align:'+a+';'+(a==='right'?'white-space:nowrap;':'')+'">'+cell.innerHTML+'</p>'
 cell.setAttribute('style',cell.style.cssText+';mso-width-percent:'+(parseInt(w)*10)+';')
 }else if(!cell.querySelector('p,div,ul,ol,table,pre')){
 const p=document.createElement('p')
 for(const k of ['textAlign','fontFamily','fontSize','fontWeight','fontStyle'])p.style[k]=cell.style[k]
 p.style.margin='0';p.style.textIndent='0';p.setAttribute('align',cell.getAttribute('align')||'center')
 p.append(...cell.childNodes);cell.append(p)
 }}
 return t.innerHTML
}