'use strict'

const styleNames=['正文','一级标题','二级标题','三级标题','四级标题','五级标题','六级标题']
const tableNames=['表头','表内文字'],captionNames=['图题','表题']
const lineNames={auto:'多倍',exact:'固定',atLeast:'最小'}
const validGridPitch=pitch=>Number.isInteger(pitch)&&pitch>=20&&pitch<=31680
const safeWordFont=value=>typeof value==='string'&&/^[\p{L}\p{M}\p{N} ._()（）+-]{1,80}$/u.test(value)&&!!value.trim()
const wordStyleFields={
 font:safeWordFont,latin:safeWordFont,color:v=>typeof v==='string'&&/^#[A-Fa-f0-9]{6}$/.test(v),
 size:[1,400],bold:'boolean',italic:'boolean',align:Object.keys(config.align),
 before:[0,1600],after:[0,1600],beforeUnit:['line','pt'],afterUnit:['line','pt'],
 indent:[0,1600],indentUnit:['char','pt'],line:[.01,1600],lineRule:Object.keys(lineNames)
}
function validStyleField(key,v){
 const rule=wordStyleFields[key]
 if(typeof rule==='function')return rule(v)
 if(rule==='boolean')return typeof v==='boolean'
 return typeof rule[0]==='number'?Number.isFinite(v)&&v>=rule[0]&&v<=rule[1]:rule.includes(v)
}
function checkedTextStyles(rows,kind='textStyles'){
 if(!Array.isArray(rows)||rows.length!==(kind==='textStyles'?7:2))return null
 const clean=[]
 for(const row of rows){
  const style={}
  for(const key of Object.keys(wordStyleFields)){
   if(!validStyleField(key,row?.[key]))return null
   style[key]=row[key]
  }
  if(kind==='tableStyles'){
   if(!config.options.cell_vertical.includes(row.vertical)||!(row.fill===''||validStyleField('color',row.fill)))return null
   style.vertical=row.vertical;style.fill=row.fill
  }
  clean.push(style)
 }
 return clean
}
function setTextStyles(c,rows){
 // Use a fresh array on every edit so a cancelled draft cannot mutate its source.
 const [body,h1,h2,h3]=rows
 Object.assign(c,{textStyles:rows,font:body.font,latin:body.latin,size:body.size,body_align:body.align,
  heading:h1.font,h1:h1.size,h2:h2.size,h3:h3.size,fixed:body.lineRule==='exact',
  line:body.lineRule==='auto'?body.size*body.line:body.line,
  indent:body.indentUnit==='char'?body.indent:body.indent/body.size,
  after:body.afterUnit==='pt'?body.after:body.after*15.6})
}
function currentTextStyle(c,i){
 if(c.textStyles)return {...c.textStyles[i]}
 const size=[c.size,c.h1,c.h2,c.h3,12,11,10][i]
 return {font:i?c.heading:c.font,latin:c.latin,size,bold:!!i,italic:false,color:'#000000',
  align:i?(i===1&&c.preset===config.handbook?'居中':'左对齐'):c.body_align,
  before:i?c.headingBefore:0,beforeUnit:i?'line':'pt',after:i?c.headingAfter:c.after,afterUnit:i?'line':'pt',
  indent:i?0:c.indent,indentUnit:'char',line:i&&!c.fixed?roundEven(size*1.5):c.line,lineRule:c.fixed?'exact':'atLeast'}
}
function checkedTableLines(value){
 if(!value||!['普通网格','三线表'].includes(value.kind))return null
 const result={kind:value.kind}
 for(const key of ['outer','inside']){
  const line=value[key]
  if(!Number.isFinite(line?.width)||line.width<.25||line.width>12||
     (line.color!=='auto'&&!validStyleField('color',line.color)))return null
  result[key]={width:line.width,color:line.color}
 }
 return result
}
function setObjectStyles(c,kind,rows){
 c[kind]=rows
 if(kind==='captionStyles'){
  c.caption=rows[0].size;c.bold=rows[0].bold
 }else{
  const [header,body]=rows
  const style=r=>(r.bold?'加粗':'')+(r.italic?'斜体':'')||'常规'
  Object.assign(c,{cell:body.size,cell_font:body.font,cell_latin:body.latin,cell_vertical:body.vertical,
   cell_align:body.align,header_align:header.align,cell_style:style(body),header_style:style(header)})
 }
}
function objectDefault(c,kind,i){
 if(c[kind])return {...c[kind][i]}
 const table=kind==='tableStyles',style=i?c.cell_style:c.header_style
 const gap=table?0:4,ha=i?c.cell_align:c.header_align
 const r={font:c.font,latin:c.latin,size:table?c.cell:c.caption,color:'#000000',
  bold:table?style.includes('加粗'):c.bold,italic:table&&style.includes('斜体'),
  align:table&&ha!=='跟随 Markdown'?ha:'居中',indent:0,indentUnit:'char',
  before:gap,beforeUnit:'pt',after:gap,afterUnit:'pt',line:1,lineRule:'auto'}
 if(table){
  if(c.cell_font!=='跟随正文')r.font=c.cell_font
  if(c.cell_latin!=='跟随正文')r.latin=c.cell_latin
  r.vertical=c.cell_vertical;r.fill=''
 }
 return r
}
function styleFromWord(detected,c){
 const {text:rows,page,table,captions,imageAlign}=detected
 const next={...c,...page?.values}
 function merge(merged,style){
  for(const key of Object.keys(wordStyleFields))if(validStyleField(key,style?.[key]))merged[key]=style[key]
  return merged
 }
 if(rows[1].style?.chapterBreak!==undefined)next.chapter_break=rows[1].style.chapterBreak
 delete next.gridPitch
 if(validGridPitch(page?.gridPitch))next.gridPitch=page.gridPitch
 setTextStyles(next,rows.map(({style},i)=>merge(currentTextStyle(c,i),style)))
 if(imageAlign)next.align=imageAlign
 if(captions.some(x=>x.style)){
  const labels=captions.map(({style},i)=>merge(objectDefault(c,'captionStyles',i),style))
  setObjectStyles(next,'captionStyles',labels)
 }
 if(table){
  next.table=table.kind
  delete next.tableLines
  if(table.lines)next.tableLines=table.lines
  const cells=[table.header,table.body].map((style,i)=>{
   const cell=merge(objectDefault(c,'tableStyles',i),style)
   if(style){cell.fill=style.fill;cell.vertical=style.vertical}
   return cell
  })
  setObjectStyles(next,'tableStyles',cells)
 }
 return next
}
function wordStyleCss(r,gridPitch=312){
 const gap=(k,side)=>r[k+'Unit']==='line'?'margin-'+side+':'+(r[k]*gridPitch/20).toFixed(2)+'pt;mso-para-margin-'+side+':'+r[k]+'gd;':'margin-'+side+':'+r[k]+'pt;'
 const height=r.lineRule==='auto'?(r.line*100).toFixed(3)+'%;':r.line+'pt;mso-line-height-rule:'+(r.lineRule==='exact'?'exactly':'at-least')+';'
 const indent=r.indentUnit==='char'?r.indent+'em;mso-char-indent-count:'+r.indent+';':r.indent+'pt;'
 return textFace(r.latin,r.font,r.size)+'color:'+r.color+';font-weight:'+(r.bold?'bold':'normal')+
  ';font-style:'+(r.italic?'italic':'normal')+';text-align:'+alignCSS(r.align)+';text-indent:'+indent+
  'line-height:'+height+'margin:0;'+gap('before','top')+gap('after','bottom')
}
function showWordPreview(data){
 const box=by('wordSummary')
 box.replaceChildren()
 box.hidden=!data
 by('presetDialog').classList.toggle('wordImport',!!data)
 if(!data)return
 const c=data.value
 const details=document.createElement('div');details.className='wordDetails'
 function detail(label,value,source){
  const row=document.createElement('div'),title=document.createElement('b'),note=document.createElement('small')
  title.textContent=label;note.textContent=source
  if(source.includes('沿用'))note.className='checkStyle'
  row.append(title,document.createTextNode(value),note);details.append(row)
 }
 const margins=['top','bottom','left','right','gutter']
 const seen=margins.filter(k=>data.page&&Object.hasOwn(data.page,k))
 const summary=margins.map((k,i)=>['上','下','左','右','装订线'][i]+' '+c[k]).join('　')+' 厘米'
 detail('页边距',summary,seen.length===0?'沿用当前':(data.sections>1?'正文主要节':'文档页面')+(seen.length<5?' · 部分沿用':''))
 const lines=c.tableLines?.kind===c.table?c.tableLines:null
 const widths=lines?'　外线 '+lines.outer.width+' 磅 / 内线 '+lines.inside.width+' 磅':''
 detail('表格',c.table+widths+(c.tableStyles?'　垂直对齐　表头'+c.tableStyles[0].vertical+' / 表内'+c.tableStyles[1].vertical:''),data.hasTable?'实际表格':'沿用当前')
 detail('图片对齐',c.align,data.hasImage?'图片段落':'沿用当前')
 box.append(details)
 const t=document.createElement('table')
 const header=t.createTHead().insertRow()
 for(const label of ['类型','字体与字号','段前 / 段后','行距','识别来源']){
  const th=document.createElement('th');th.textContent=label;header.append(th)
 }
 const body=t.createTBody()
 const entries=[]
 for(const [kind,names] of [['textStyles',styleNames],['tableStyles',tableNames],['captionStyles',captionNames]]){
  names.forEach((name,i)=>entries.push({name,r:c[kind]?.[i]||objectDefault(c,kind,i)}))
 }
 entries.forEach(({name:label,r},i)=>{
  const row=body.insertRow()
  const gap=k=>r[k]+(r[k+'Unit']==='pt'?' 磅':' 行')
  const line=r.lineRule==='auto'?Number(r.line.toFixed(3))+' 倍':lineNames[r.lineRule]+' '+r.line+' 磅'
  const name=row.insertCell();name.textContent=label
  Object.assign(name.style,{fontFamily:r.font,fontWeight:r.bold?'bold':'normal',fontStyle:r.italic?'italic':'normal'})
  const fonts=row.insertCell()
  fonts.textContent=r.font+' · '+r.size+' 磅'+(r.bold?' · 加粗':'')
  const en=document.createElement('small');en.textContent=r.latin+' · '+r.align+(r.italic?' · 斜体':'');fonts.append(en)
  row.insertCell().textContent=gap('before')+' / '+gap('after')
  row.insertCell().textContent=line
  const from=row.insertCell()
  from.textContent=data.sources[i]
  if(['沿用当前','推测标题'].includes(from.textContent))from.className='checkStyle'
 })
 box.append(t)
}
function wordTemplateData(parts,path,c){
 const result=detectWordLayout(parts)
 const filename=path.split(/[\\/]/).pop().replace(/\.docx$/i,'').trim()
 let name=filename.slice(0,40).trim()||'Word 模板'
 for(let i=2;Object.hasOwn(drafts,name);i++)name=filename.slice(0,32)+' ('+i+')'
 const cells=[result.table?.header,result.table?.body].map(r=>r?'实际表格':'沿用当前')
 return {name,value:styleFromWord(result,c),page:result.page?.values,sections:result.sections,
  hasTable:!!result.table,hasImage:!!result.imageAlign,
  sources:[...result.text.map(r=>r.source),...cells,...result.captions.map(r=>r.source)]}
}
action('importWord',async()=>{
 const trigger=by('importWord'),layout=by('layout')
 trigger.disabled=true
 const current=draft
 try{
  const src=await api('pick',{kind:'word'})
  if(!src||!layout.open||draft!==current)return
  trigger.textContent='正在识别…'
  const parts=await api('word_layout',{src})
  if(layout.open&&draft===current)editTemplate('word',wordTemplateData(parts,src,draft))
 }finally{trigger.disabled=false;trigger.textContent='从 Word 导入'}
})

// Imported templates have independent paragraph formats for each level.
function editTextStyles(index=0,kind='textStyles'){
 const isTable=kind==='tableStyles',isCaption=kind==='captionStyles'
 const names=isTable?tableNames:isCaption?captionNames:styleNames
 form.replaceChildren()
 const tabs=document.createElement('div')
 tabs.className='tabs styleLevels'
 if(isCaption)tabs.append(imageSettingsButton())
 names.forEach((name,i)=>{
  const button=document.createElement('button')
  button.textContent=name;button.classList.toggle('active',index===i)
  button.onclick=()=>editTextStyles(i,kind);tabs.append(button)
 })
 const grid=document.createElement('div');grid.className='cols wordFields'
 form.append(tabs,grid)
 const example=document.createElement('div');example.className='styleExample'
 function sampleStyle(){
  const r=draft[kind][index]
  example.textContent=names[index]+'示例  ·  Example 123'
  example.setAttribute('style',wordStyleCss(r)+'margin:0;text-indent:0;font-size:'+Math.min(r.size,21)+'pt;line-height:1.4;')
  if(isTable)example.style.backgroundColor=r.fill||'transparent'
 }
 function edit(k,v){
  if(k==='chapter_break'){draft[k]=v;return}
  if(k==='vertical'){if(!config.options.cell_vertical.includes(v))return}
  else if(k==='fill'){if(v!==''&&!validStyleField('color',v))return}
  else if(!validStyleField(k,v))return
  const rows=draft[kind].slice()
  rows[index]={...rows[index],[k]:v}
  if(kind==='textStyles')setTextStyles(draft,rows)
  else setObjectStyles(draft,kind,rows)
  sampleStyle()
 }
 const row=draft[kind][index]
 function field(key,label,unit){
  const l=document.createElement('label');l.textContent=label;l.htmlFor='style_'+key
  const wrap=document.createElement('div');wrap.className='wordField'
  grid.append(l,wrap)
  const choices=key==='vertical'?config.options.cell_vertical:key==='align'?config.options.body_align:key==='lineRule'?Object.keys(lineNames):null
  const input=document.createElement(choices?'select':'input')
  input.id=l.htmlFor
  const toggle=key==='chapter_break'||wordStyleFields[key]==='boolean'
  const number=typeof row[key]==='number'
  if(choices)for(const v of choices)input.add(new Option(lineNames[v]||v,v))
  else if(toggle){input.type='checkbox';input.checked=key==='chapter_break'?draft[key]:row[key]}
  else if(number){
   const [min,max]=wordStyleFields[key]
   Object.assign(input,{type:'number',min,max,step:'any',required:true})
  }else if(key==='color')input.type='color'
  else{
   input.type='text';input.maxLength=80
   const list=document.createElement('datalist');list.id='fonts_'+key
   for(const font of new Set([row[key],...config.options[key]]))list.append(new Option(font,font))
   input.setAttribute('list',list.id);wrap.append(list)
  }
  if(!toggle)input.value=row[key]
  input.oninput=()=>edit(key,toggle?input.checked:number?input.valueAsNumber:input.value)
  input.onchange=()=>{
   if(key!=='vertical'&&!toggle&&!validStyleField(key,number?input.valueAsNumber:input.value)){
    input.value=draft[kind][index][key];notice('请输入有效的'+label,true)
   }
  }
  wrap.append(input)
  if(unit){
   const units=document.createElement('select')
   units.id='style_'+unit;units.setAttribute('aria-label',label+'单位')
   const values=key==='indent'?{char:'字符',pt:'磅'}:{line:'行',pt:'磅'}
   for(const [v,text] of Object.entries(values))units.add(new Option(text,v))
   units.value=row[unit];units.onchange=()=>edit(unit,units.value);wrap.append(units)
  }
  return input
 }
 field('font','中文字体');field('latin','英文和数字')
 field('size','字号 / 磅');field('align','段落对齐')
 field('before','段前','beforeUnit');field('after','段后','afterUnit')
 const rule=field('lineRule','行距类型')
 field('line',row.lineRule==='auto'?'行距 / 倍':'行距 / 磅')
 rule.onchange=()=>{
  if((row.lineRule==='auto')!==(rule.value==='auto')){
   const r=draft[kind][index]
   edit('line',Number((rule.value==='auto'?r.line/r.size:r.line*r.size).toFixed(3)))
  }
  edit('lineRule',rule.value);editTextStyles(index,kind)
 }
 field('indent','首行缩进','indentUnit');field('color','文字颜色')
 field('bold','加粗');field('italic','斜体')
 if(isTable){
  field('vertical','垂直对齐')
  const l=document.createElement('label');l.textContent='背景色';l.htmlFor='cellFill'
  const wrap=document.createElement('div');wrap.className='wordField'
  const fill=document.createElement('input');fill.type='color';fill.id='cellFill';fill.value=row.fill||'#ffffff'
  const clear=document.createElement('button');clear.textContent='无填充';clear.disabled=!row.fill
  fill.oninput=()=>{edit('fill',fill.value);clear.disabled=false}
  clear.onclick=()=>{edit('fill','');fill.value='#ffffff';clear.disabled=true}
  wrap.append(fill,clear);grid.append(l,wrap)
 }
 const foot=document.createElement('div');foot.className='styleFooter'
 if(isTable){
  const l=document.createElement('label');l.textContent='表格样式';l.htmlFor='set_table'
  const border=document.createElement('select');border.id='set_table'
  for(const v of config.options.table)border.add(new Option(v,v))
  border.value=draft.table;border.onchange=()=>draft.table=border.value
  foot.append(l,border)
 }else if(!isCaption){
 const label=document.createElement('label'),check=document.createElement('input')
 check.type='checkbox';check.checked=draft.chapter_break
 check.onchange=()=>edit('chapter_break',check.checked)
 label.append(check,'章节另起一页');foot.append(label)
 }
 foot.append(example);form.append(foot);sampleStyle()
}

function imageSettingsButton(){
 const button=document.createElement('button');button.textContent='图片和编号'
 button.onclick=()=>settingsTab(tab)
 return button
}
function imageSettingsTabs(){
 const tabs=document.createElement('div');tabs.className='tabs styleLevels'
 const first=imageSettingsButton();first.classList.add('active');tabs.append(first)
 captionNames.forEach((name,i)=>{
  const button=document.createElement('button');button.textContent=name
  button.onclick=()=>editTextStyles(i,'captionStyles');tabs.append(button)
 })
 return tabs
}
