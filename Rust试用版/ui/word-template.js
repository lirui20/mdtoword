'use strict'

const styleNames=['正文','一级标题','二级标题','三级标题','四级标题','五级标题','六级标题']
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
function checkedTextStyles(rows){
 if(!Array.isArray(rows)||rows.length!==7)return null
 const clean=[]
 for(const row of rows){
  const style={}
  for(const key of Object.keys(wordStyleFields)){
   if(!validStyleField(key,row?.[key]))return null
   style[key]=row[key]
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
function styleFromWord(rows,c){
 const next={...c}
 const styles=rows.map(({style},i)=>{
  const merged=currentTextStyle(c,i)
  for(const key of Object.keys(wordStyleFields))if(validStyleField(key,style?.[key]))merged[key]=style[key]
  return merged
 })
 if(rows[1].style?.chapterBreak!==undefined)next.chapter_break=rows[1].style.chapterBreak
 delete next.gridPitch
 if(validGridPitch(rows[0].gridPitch))next.gridPitch=rows[0].gridPitch
 setTextStyles(next,styles)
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
 const t=document.createElement('table')
 const header=t.createTHead().insertRow()
 for(const label of ['类型','字体与字号','段前 / 段后','行距','识别来源']){
  const th=document.createElement('th');th.textContent=label;header.append(th)
 }
 const body=t.createTBody()
 data.value.textStyles.forEach((r,i)=>{
  const row=body.insertRow()
  const gap=k=>r[k]+(r[k+'Unit']==='pt'?' 磅':' 行')
  const line=r.lineRule==='auto'?Number(r.line.toFixed(3))+' 倍':lineNames[r.lineRule]+' '+r.line+' 磅'
  const name=row.insertCell();name.textContent=styleNames[i]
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
 const rows=detectWordLayout(parts)
 const filename=path.split(/[\\/]/).pop().replace(/\.docx$/i,'').trim()
 let name=filename.slice(0,40).trim()||'Word 模板'
 for(let i=2;Object.hasOwn(drafts,name);i++)name=filename.slice(0,32)+' ('+i+')'
 return {name,value:styleFromWord(rows,c),sources:rows.map(r=>r.source)}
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
function editTextStyles(index=0){
 form.replaceChildren()
 const tabs=document.createElement('div')
 tabs.className='tabs styleLevels'
 styleNames.forEach((name,i)=>{
  const button=document.createElement('button')
  button.textContent=name;button.classList.toggle('active',index===i)
  button.onclick=()=>editTextStyles(i);tabs.append(button)
 })
 const grid=document.createElement('div');grid.className='cols wordFields'
 form.append(tabs,grid)
 const example=document.createElement('div');example.className='styleExample'
 function sampleStyle(){
  const r=draft.textStyles[index]
  example.textContent=styleNames[index]+'示例  ·  Example 123'
  example.setAttribute('style',wordStyleCss(r)+'margin:0;text-indent:0;font-size:'+Math.min(r.size,21)+'pt;line-height:1.4;')
 }
 function edit(k,v){
  if(k==='chapter_break'){draft[k]=v;return}
  if(!validStyleField(k,v))return
  const rows=draft.textStyles.slice()
  rows[index]={...rows[index],[k]:v}
  setTextStyles(draft,rows);sampleStyle()
 }
 const row=draft.textStyles[index]
 function field(key,label,unit){
  const l=document.createElement('label');l.textContent=label;l.htmlFor='style_'+key
  const wrap=document.createElement('div');wrap.className='wordField'
  grid.append(l,wrap)
  const choices=key==='align'?config.options.body_align:key==='lineRule'?Object.keys(lineNames):null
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
   if(!toggle&&!validStyleField(key,number?input.valueAsNumber:input.value)){
    input.value=draft.textStyles[index][key];notice('请输入有效的'+label,true)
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
   const r=draft.textStyles[index]
   edit('line',Number((rule.value==='auto'?r.line/r.size:r.line*r.size).toFixed(3)))
  }
  edit('lineRule',rule.value);editTextStyles(index)
 }
 field('indent','首行缩进','indentUnit');field('color','文字颜色')
 field('bold','加粗');field('italic','斜体')
 const foot=document.createElement('div');foot.className='styleFooter'
 const label=document.createElement('label'),check=document.createElement('input')
 check.type='checkbox';check.checked=draft.chapter_break
 check.onchange=()=>edit('chapter_break',check.checked)
 label.append(check,'章节另起一页');foot.append(label,example);form.append(foot);sampleStyle()
}
