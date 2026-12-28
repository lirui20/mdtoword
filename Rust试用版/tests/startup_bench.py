"""Measure fresh and warm launch to a visible, responsive Tauri window on Windows.
Uses a private temporary cache and only closes a process launched by this run.
"""
import os,sys,ctypes,time,subprocess,tempfile,json
from pathlib import Path
import win32gui as gui,win32process as proc,win32api
from ctypes import wintypes as wt
from time import perf_counter as tick
u=ctypes.windll.user32
u.SetProcessDPIAware()
def path_of(pid):
    try:
        handle=win32api.OpenProcess(0x1000,False,pid)
        buf=ctypes.create_unicode_buffer(4096);size=ctypes.c_ulong(len(buf))
        if ctypes.windll.kernel32.QueryFullProcessImageNameW(wt.HANDLE(int(handle)),0,buf,ctypes.byref(size)):
            return buf.value
    except Exception: pass
    return ''
def measure(exe,env):
    # Only accept this run's executable path under its own temporary directory.
    root=str(exe.parent).lower()+'\\'
    info=subprocess.STARTUPINFO();info.dwFlags |= subprocess.STARTF_USESHOWWINDOW;info.wShowWindow=0
    result={}
    found=[]
    def probe(h,_):
        # Both the current build and the archived comparison build use this prefix.
        if not gui.IsWindowVisible(h) or not gui.GetWindowText(h).startswith('Markdown → Word 批量转换器'):return
        pid=proc.GetWindowThreadProcessId(h)[1]
        path=path_of(pid).lower()
        if path.startswith(root) and path.endswith('\\mdword-rust.exe'):
            found.append((h,pid))
    t=tick()
    p=subprocess.Popen([str(exe)],env=env,startupinfo=info)
    def ms():return round(1000*(tick()-t))
    while ms()<30000:
        if p.poll() is not None:
            assert p.returncode==0,p.returncode
            result.setdefault('launcherExit',ms())
        gui.EnumWindows(probe,None)
        if found:break
        time.sleep(.01)
    if not found:raise RuntimeError('No new application window '+str(result))
    h,pid=found[0];result['visible']=ms()
    handle=win32api.OpenProcess(0x100000,False,pid)
    try:
        ok=u.SendMessageTimeoutW(wt.HWND(h),0,0,0,2,2500,None)
        assert ok
        result['responsive']=ms()
        print(result,flush=True)
        time.sleep(.5)
        if os.getenv('MDW_BENCH_REUSE'):
            t2=tick()
            q=subprocess.Popen([str(exe)],env=env,startupinfo=info)
            assert q.wait(timeout=15)==0
            result['secondClick']=round((tick()-t2)*1000)
            time.sleep(.25)
            found.clear();gui.EnumWindows(probe,None)
            assert len(found)==1 and found[0][1]==pid
    finally:
        gui.PostMessage(h,16,0,0)
    assert ctypes.windll.kernel32.WaitForSingleObject(wt.HANDLE(int(handle)),10000)==0
    assert p.wait(timeout=10)==0
    return result
def run(exe,out,count):
    rows=[]
    with tempfile.TemporaryDirectory(dir=exe.parent,prefix='mdw_bench_',ignore_cleanup_errors=True) as tmp:
        env=dict(os.environ,TEMP=tmp,TMP=tmp,MDWORD_MEASURE_STARTUP='1')
        data=exe.parent/'MDWordRust-Data'
        for i in range(count):
            row=measure(exe,env)
            row['cacheBytes']=sum(f.stat().st_size for f in data.glob('**/*.exe') if f.is_file())
            trace=(data/'startup.log').read_text('utf8').strip().splitlines()
            pid=trace[-1].split()[0]
            row['stages']={s:int(t) for x,s,t in (line.split() for line in trace) if pid==x}
            row['outsideCache']=(Path(tmp)/'MDWordRust').exists() or any(Path(tmp).glob('mdw_rs_*'))
            assert not row['outsideCache']
            rows.append(row)
            Path(out).write_text(json.dumps(rows,indent=2),encoding='utf8')
            time.sleep(1.5)
if __name__=='__main__':
    run(Path(sys.argv[1]).resolve(),sys.argv[2],int(sys.argv[3]))
