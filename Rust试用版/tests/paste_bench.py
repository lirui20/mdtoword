from pathlib import Path
import json,sys,tempfile,wx,wx.html2,os
root=Path(__file__).resolve().parents[1]
out=Path(sys.argv[1])
folder=root/'ui'
app=wx.App(False)
frame=wx.Frame(None,title='MDWord 输入计时',size=(1280,820),pos=(-5000,-5000))
view=wx.html2.WebView.New(frame,backend=wx.html2.WebViewBackendEdge)
html=(folder/'index.html').read_text('utf-8')
mock="""window.__TAURI__={core:{invoke:async(_,a)=>a?.op==='init'?{verify:false}:true},event:{listen:async()=>{}}}
window.perf=[];window.err='';window.onerror=(m)=>{window.err=m}
window.addEventListener('load',()=>setTimeout(()=>pasteBenchmark(row=>window.perf.push(row)).then(()=>window.done=true).catch(e=>window.err=String(e)),200))"""
html=html.replace('<head>','<head><base href="'+folder.as_uri()+'/"><script>'+mock+'\n'+(root/'tests/paste_bench.js').read_text('utf8')+'</script>')
with tempfile.TemporaryDirectory() as tmp:
    path=Path(tmp)/'bench.html'
    path.write_text(html,encoding='utf8')
    rows=[]
    def poll():
        ok,raw=view.RunScript("JSON.stringify({rows:window.perf,error:window.err,done:window.done})")
        if ok and raw.startswith('{'):
            state=json.loads(raw)
            if state.get('error'):
                print(state['error'],flush=True)
                frame.Close();return
            if len(state.get('rows',[]))>len(rows):
                for r in state['rows'][len(rows):]:print(r,flush=True)
                rows[:]=state['rows']
                out.write_text(json.dumps(rows,indent=2),encoding='utf8')
            if state.get('done'):frame.Close();return
        wx.CallLater(250,poll)
    frame.Show()
    view.LoadURL(path.as_uri())
    wx.CallLater(750,poll)
    wx.CallLater(80000,frame.Close)
    app.MainLoop()
    assert len(rows)==8,rows