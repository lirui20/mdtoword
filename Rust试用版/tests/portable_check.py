"""Run against a disposable copy of the portable EXE on the project drive."""
import hashlib,json,os,shutil,subprocess,sys,tempfile,zipfile
from pathlib import Path
base=Path(__file__).resolve().parents[1]
target=(base/'target').resolve()
assert target.parent==base
target.mkdir(exist_ok=True)
package=Path(sys.argv[1]).resolve()
with zipfile.ZipFile(package) as z:
    expected=json.loads(z.read('hashes.json'))
with tempfile.TemporaryDirectory(prefix='cache-check-',dir=target,ignore_cleanup_errors=True) as tmp:
    private=Path(tmp).resolve()
    assert private.parent==target
    exe=private/package.name
    shutil.copyfile(package,exe)
    data=private/'MDWordRust-Data'
    # Only corrupt dummy files in this new isolated copy. The distribution and
    # the actual user's cached binaries are never opened for writing.
    digest=expected['pandoc.exe']
    dest=data/'pandoc'/digest[:20]/'pandoc.exe'
    dest.parent.mkdir(parents=True)
    dest.write_bytes(b'incomplete cache')
    env=dict(os.environ,MDWORD_MEASURE_STARTUP='1')
    info=subprocess.STARTUPINFO();info.dwFlags |= subprocess.STARTF_USESHOWWINDOW;info.wShowWindow=0
    subprocess.run([str(exe),'--verify'],env=env,check=True,timeout=130,startupinfo=info)
    results=json.loads((private/'verify.json').read_text(encoding='utf8'))
    assert '启动后立即转换与便携临时目录' in results['passed'],results['failed']
    assert all(f[0]=='Word 实际分页环境' for f in results['failed'])
    with dest.open('rb') as f:assert hashlib.file_digest(f,'sha256').hexdigest()==digest
    assert (data/'WebView2/EBWebView').is_dir()
    runner=next((data/'runtime').glob('*/mdword-rust.exe'))
    with runner.open('rb') as f:assert hashlib.file_digest(f,'sha256').hexdigest()==expected[runner.name]
    trace=(data/'startup.log').read_text(encoding='utf8')
    report=dict(repairedPandoc=True,verifiedRuntime=True,portableWebView=True,
                immediateConversion=True,passed=len(results['passed']),failed=[f[0] for f in results['failed']],
                timings={s:int(v) for pid,s,v in (r.split() for r in trace.splitlines())})
    print(report,flush=True)
    (base/'tests/cache-check.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf8')