"""Alternate old and new builds with private data on the same local drive."""
from pathlib import Path
import os,tempfile,shutil,json,time
from startup_bench import measure
base=Path(__file__).resolve().parents[1]
target=(base/'target').resolve()
assert target.parent==base
import sys
with tempfile.TemporaryDirectory(dir=target,prefix='pair-',ignore_cleanup_errors=True) as tmp:
    d=Path(tmp)
    builds=[base/'tests/before-startup/MDWord-Rust.exe',Path(sys.argv[1]).resolve()]
    bench=[]
    for i,path in enumerate(builds):
        root=d/str(i)
        root.mkdir()
        exe=root/path.name
        shutil.copyfile(path,exe)
        sub=root/'scratch'
        sub.mkdir()
        env=dict(os.environ,TEMP=str(sub),TMP=str(sub),WEBVIEW2_USER_DATA_FOLDER=str(root/'MDWordRust-Data'/'WebView2'))
        bench.append((exe,env))
    rows=[]
    for i in range(4):
        for j in ([0,1] if i%2==0 else [1,0]):
            exe,env=bench[j]
            row=measure(exe,env)
            rows.append(dict(build=['before','after'][j],run=i,**row))
            (base/'tests/paired-startup.json').write_text(json.dumps(rows,indent=2),encoding='utf8')
            time.sleep(1.3)
