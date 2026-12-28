'use strict'

// Keep the preset used by the formatter separate from the user's template name.
// options.js is generated from the shared Python settings.
for(const base of Object.values(config.presets)){
 base.headingBefore=base.headingAfter=0.5
}
config.tabs[0][1].splice(-1,0,['headingBefore','标题段前 / 行'],['headingAfter','标题段后 / 行'])
config.limits.headingBefore=config.limits.headingAfter=[0,10,0.01]
config.notes[0]='标题段前、段后适用于所有级别，单位为行。正文段后和行距使用磅。'
function validTemplateName(name){
 return typeof name==='string'&&name.trim()===name&&name.length>0&&name.length<=40&&
  !/[\x00-\x1f]/.test(name)&&!Object.hasOwn(Object.prototype,name)&&name!=='prototype'
}
function selectTemplate(name){
 draftName=name
 draft={...drafts[name],resource:draft.resource}
 preset.replaceChildren(...Object.keys(drafts).map(key=>new Option(key,key)))
 preset.value=name
 by('deletePreset').disabled=by('renamePreset').disabled=Object.hasOwn(config.presets,name)
 by('restore').title='恢复为“'+draft.preset+'”的初始排版'
 settingsTab(tab)
}
function templateData(name,value){
 const {resource,...layout}=value
 return {format:'MDWord-layout-1',name,layout}
}
function importedLayout(data){
 if(data?.format!=='MDWord-layout-1'||!Object.hasOwn(config.presets,data.layout?.preset))
  throw Error('请选择本软件导出的排版模板 JSON 文件')
 // Import only known layout fields. Never import another computer's image path.
 const base=config.presets[data.layout.preset]
 const value=loadProfiles({...data.layout,profiles:{},activeProfile:base.preset,resource:''}).cfg
 for(const key of Object.keys(base)){
  if(key!=='resource'&&Object.hasOwn(data.layout,key)&&data.layout[key]!==value[key])
   throw Error('模板设置值无效，请检查 '+key)
 }
 return value
}
function editTemplate(mode,data){
 const dlg=by('presetDialog'),name=by('presetName'),info=by('presetInfo')
 const deleting=mode==='delete',rename=mode==='rename'
 const builtin=Object.hasOwn(config.presets,draftName)
 if((deleting||rename)&&builtin)return
 by('presetTitle').textContent=({create:'另存为新模板',rename:'重命名模板',delete:'删除模板',import:'导入模板'})[mode]
 name.hidden=deleting
 name.value=rename?draftName:data?.name||''
 name.setCustomValidity('')
 info.textContent=deleting?'删除“'+draftName+'”？点击「应用并保存」后生效。':
  mode==='create'?'复制当前排版设置，新模板可独立修改。':'点击「应用并保存」后生效。'
 by('presetConfirm').textContent=deleting?'删除':'确定'
 name.oninput=()=>name.setCustomValidity('')
 dlg.querySelector('form').onsubmit=e=>{
  e.preventDefault()
  const key=name.value.trim()
  if(!deleting){
   if(!validTemplateName(key))name.setCustomValidity('请输入有效的模板名称，最多 40 个字符')
   else if(Object.hasOwn(drafts,key)&&!(rename&&key===draftName))name.setCustomValidity('名称已存在，请换一个名称')
   if(!name.reportValidity())return
  }
  if(deleting||rename)delete drafts[draftName]
  else drafts[draftName]={...draft}
  if(!deleting)drafts[key]={...(data?.value||draft)}
  selectTemplate(deleting?draft.preset:key)
  dlg.close()
 }
 dlg.showModal()
 if(deleting)by('presetCancel').focus()
 else name.select()
}
by('presetCancel').onclick=()=>by('presetDialog').close()
action('saveAsPreset',()=>editTemplate('create'))
action('renamePreset',()=>editTemplate('rename'))
action('deletePreset',()=>editTemplate('delete'))
action('importPreset',async()=>{
 const data=await api('layout_file')
 if(data!=null)editTemplate('import',{name:data.name,value:importedLayout(data)})
})
action('exportPreset',async()=>{
 if(await api('layout_file',{data:templateData(draftName,draft)}))notice('排版模板已导出')
})
