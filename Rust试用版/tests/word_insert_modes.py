"""Exercise the native insertion path on disposable files in a separate desktop Word process."""
from pathlib import Path
import csv
import json
import os
import subprocess
import tempfile
import time
import uuid
import win32com.client as win

ROOT = Path(__file__).resolve().parents[1]
PRESETS = json.JSONDecoder().raw_decode(
    (ROOT/'ui/options.js').read_text(encoding='utf8').split('const config=',1)[1]
)[0]['presets']
DEFAULT, PAPER = PRESETS['默认文档'], PRESETS['本科毕业设计（论文）· 2019 手册']
SAMPLE = r"""# 第1级标题

## 第2级标题

### 第3级标题

#### 第4级标题

##### 第5级标题

###### 第6级标题

正文测试 English text，这是用于检查插入样式的中文正文。

当前可用容量 $C_t$ 与额定容量 $C_0$，检查 $x_{t,i}$ 和 $x_{t,i}+0$。

$$\frac{\frac{a}{b}}{\frac{c}{d}}\tag{1.1}$$

独立公式

$$\begin{bmatrix}\hat{x} & y\\z & \bar{w}\end{bmatrix}\tag{1.2}$$

表 1 示例表

| 项目 | 数值 |
|---|---|
| 甲 | 123 |
| 乙 | 456 |

![图 1 示例图](logo.png){width=18cm height=3cm}

插入结束。"""
MODES = [('2003',11,0,'doc'),('2007',12,12,'docx'),('2010',14,12,'docx'),
         ('2013',15,12,'docx'),('当前',0,12,'docx'),('当前',0,13,'docm')]


def runner():
    messages = subprocess.check_output(
        ['cargo','test','--locked','--release','--bin','mdword-rust',
         '--no-run','--message-format=json'],cwd=ROOT,encoding='utf8')
    return next(m['executable'] for m in map(json.loads,messages.splitlines())
                if m.get('executable') and m['profile']['test'])


def insert(binary, path, cfg, source=SAMPLE):
    job = dict(path=str(path),text=source,cfg=cfg,math=True,format='markdown',folder=str(ROOT/'ui'))
    env = dict(os.environ,MDWORD_QA_WORD=json.dumps([job],ensure_ascii=False))
    proc = subprocess.run([binary,'--ignored','--exact','word_insert::tests::live_word','--nocapture'],
                          cwd=ROOT,env=env,capture_output=True,timeout=90)
    if proc.returncode or b'1 passed' not in proc.stdout:
        raise RuntimeError((proc.stderr+proc.stdout).decode('utf8',errors='replace')[:550])


def prepare(word,folder,mode,layout):
    title,level,fmt,ext = mode
    doc = word.Documents.Add(Visible=False)
    try:
        name = folder/('MDWordQA-'+uuid.uuid4().hex+'.'+ext)
        if level:
            doc.SetCompatibilityMode(level)
        p = doc.PageSetup
        p.PageWidth = 595.3
        p.LeftMargin,p.RightMargin,p.Gutter = 96.4,90.75,15.8
        if layout == '双栏':
            p.TextColumns.SetCount(2)
        if layout == '已有样式':
            for idx in (-1,-2):
                st = doc.Styles(idx)
                st.Font.NameFarEast,st.Font.NameAscii = '黑体','Arial'
                st.Font.Size = 16
                f = st.ParagraphFormat
                f.SpaceBefore,f.SpaceAfter = 12,18
                f.LeftIndent,f.RightIndent = 18,9
                f.LineSpacingRule,f.LineSpacing = 4,30
        doc.Range(0,0).InsertAfter('前文测试\r\r后文测试')
        doc.Sections(1).Headers(1).Range.Text = '原有页眉'
        doc.Sections(1).Footers(1).Range.Text = '原有页脚'
        opts = dict(FileName=str(name),FileFormat=fmt,AddToRecentFiles=False)
        if level in (12,14,15):
            opts['CompatibilityMode'] = level
        doc.SaveAs2(**opts)
        w = doc.Windows(1)
        w.WindowState = 2
        w.Visible = True
        w.WindowState = 2
        w.Selection.SetRange(5,5)
        return doc,name
    except BaseException:
        doc.Close(0)
        raise


def page(doc):
    p = doc.PageSetup
    s = doc.Sections(1)
    return (p.PageWidth,p.LeftMargin,p.RightMargin,p.Gutter,p.TextColumns.Count,p.TextColumns(1).Width,
            doc.Sections.Count,s.Headers(1).Range.Text,s.Footers(1).Range.Text,
            doc.Styles(-1).Font.Size,doc.Styles(-2).Font.Size)


def inspect(d):
    d.Repaginate()
    text = d.Content.Text
    heads = [p for p in d.Paragraphs if '级标题' in p.Range.Text]
    p = next(p for p in d.Paragraphs if '正文测试' in p.Range.Text)
    f = p.Format
    run = p.Range.Characters(1).Font
    gap = sum(p.Format.LineUnitBefore == p.Format.LineUnitAfter == .5 for p in heads)
    tables = [round(sum(c.Width for c in t.Rows(1).Cells),2) for t in d.Tables]
    pics = [(round(v.Width,2),round(v.Height,2)) for v in d.InlineShapes]
    return dict(mode=d.CompatibilityMode,math=d.OMaths.Count,pictures=pics,
                source=any(s in text for s in (r'\frac',r'\hat','x_{t,i}',r'\tag','$C_')),
                spacing=gap,head=len(heads),font=run.NameFarEast,latin=run.NameAscii,pt=run.Size,
                left=f.LeftIndent,right=f.RightIndent,indent=f.CharacterUnitFirstLineIndent,
                line=f.LineSpacing,after=f.SpaceAfter,width=round(d.PageSetup.TextColumns(1).Width,2),
                tables=tables,around=text.startswith('前文测试\r') and text.endswith('后文测试\r'),
                sample=text.count('正文测试'),tag=text.count('(1.1)')+text.count('(1.2)'),
                headFont=heads[0].Range.Characters(1).Font.NameFarEast if heads else '',
                headPt=heads[0].Range.Characters(1).Font.Size if heads else 0)


def case(app,binary,folder,mode,layout,cfg):
    d,path = prepare(app,folder,mode,layout)
    try:
        orig = page(d)
        insert(binary,path,cfg)
        for stage in ['插入','重开']:
            if stage == '重开':
                d.Save()
                d.Close(0)
                d = None
                d = app.Documents.Open(FileName=str(path),ReadOnly=True,ConfirmConversions=False,
                                       AddToRecentFiles=False,Visible=False,OpenAndRepair=False,NoEncodingDialog=True)
            props = inspect(d)
            yield dict(version=str(app.Build),requested=mode[0],ext=mode[-1],
                       profile=cfg['preset'],layout=layout,stage=stage,unchanged=page(d)==orig,**props)
    finally:
        if d is not None:
            d.Close(0)


def check(row):
    cfg = PRESETS[row['profile']]
    old = row['ext'] == 'doc'
    old_saved = old and row['stage'] == '重开'
    image_width, image_height = max(row['pictures'],key=lambda p:p[0],default=(0,0))
    checks = {
        '模式': row['mode'] == {'2003':11,'2007':12,'2010':14,'2013':15,'当前':15}[row['requested']],
        '公式': row['math'] == (0 if old_saved else 6) and not row['source'] and row['tag']==2,
        '标题': row['head']==row['spacing']==6 and row['headFont']==cfg['heading'] and row['headPt']==cfg['h1'],
        '正文': row['font']==cfg['font'] and row['latin']==cfg['latin'] and row['pt']==cfg['size']
               and row['indent']==cfg['indent'] and row['left']==row['right']==0
               and row['line']==cfg['line'] and row['after']==cfg['after'],
        '宽度': len(row['tables'])==3 and all(abs(w-row['width'])<.06 for w in row['tables']),
        '图片': len(row['pictures'])>1 if old_saved else len(row['pictures'])==1,
        '图片尺寸': 0 < image_width <= row['width']+(.6 if old_saved else .06)
                   and abs(image_height-image_width/6)<(1 if old_saved else .1),
        '原文档': row['unchanged'] and row['around'] and row['sample']==1,
    }
    return [key for key,ok in checks.items() if not ok]


def check_repeated_insert(app,binary,folder):
    doc,path = prepare(app,folder,MODES[4],'单栏')
    try:
        doc.PageSetup.Orientation = 1
        page_setup = doc.PageSetup
        height = page_setup.PageHeight-page_setup.TopMargin-page_setup.BottomMargin
        insert(binary,path,PAPER,'''第一段

![竖图](logo.png){width=6cm height=38cm}

第二段

| 甲 | 乙 |
|---|---|
| A | ![](logo.png){width=21cm height=2cm} |

末尾''')
        # Each conversion starts numbering its local references at MDWref1.
        for label in ('1.1','2.1'):
            insert(binary,path,PAPER,rf'''参见式 [({label})](#MDWref1)。

$$x=y\tag{{{label}}}$$

结束''')
        for reopen in (False,True):
            if reopen:
                doc.Save()
                doc.Close(0)
                doc = None
                doc = app.Documents.Open(FileName=str(path),ReadOnly=True,ConfirmConversions=False,
                                         AddToRecentFiles=False,Visible=False,OpenAndRepair=False)
            doc.Fields.Update()
            assert [v.Result.Text for v in doc.Fields] == ['(1.1)','(2.1)']
            assert len({v.Code.Text for v in doc.Fields}) == 2
            assert doc.InlineShapes.Count == 2 and 0 < doc.InlineShapes(1).Height <= height
            cell = doc.Tables(1).Cell(2,2)
            assert 0 < doc.InlineShapes(2).Width <= cell.Width-cell.LeftPadding-cell.RightPadding+.06
        print('PASS: repeated references, portrait image, table image, save/reopen')
    finally:
        if doc is not None:
            doc.Close(0)


def write_csv(results,path):
    with path.open('w',encoding='utf-8-sig',newline='') as stream:
        out = csv.writer(stream)
        out.writerow(['本机 Word 内部版本','请求模式','读回模式','格式','模板','页面','阶段','原生公式数',
                      '可见公式源码','公式编号数','段前后均为半行的标题数','一级标题字体','一级标题字号',
                      '正文字体','西文字体','字号','行距(磅)','首行缩进(字符)','栏宽(磅)','表格实宽(磅)',
                      '最大图片宽度(磅)','页面与页眉页脚保留','前后文保留','结论'])
        for r in results:
            loss = r['ext']=='doc' and r['stage']=='重开'
            out.writerow([r['version'],r['requested'],r['mode'],r['ext'],r['profile'],r['layout'],
                          r['stage'],r['math'],'有' if r['source'] else '无',r['tag'],r['spacing'],
                          r['headFont'],r['headPt'],r['font'],r['latin'],r['pt'],r['line'],r['indent'],
                          r['width'],' / '.join(map(str,r['tables'])),max(p[0] for p in r['pictures']),
                          '是' if r['unchanged'] else '否','是' if r['around'] else '否',
                          '旧格式保存后公式变为图片' if loss else '通过'])


def run(jobs,report):
    binary = runner()
    tmp = tempfile.TemporaryDirectory(prefix='MDWordQA-')
    app = win.DispatchEx('Word.Application')
    try:
        app.Visible=False
        app.DisplayAlerts=0
        app.AutomationSecurity=3
        with report.open('w',encoding='utf8') as f:
            for mode,layout,cfg in jobs:
                print(mode[0],mode[-1],layout,cfg['preset'],flush=True)
                try:
                    for row in case(app,binary,Path(tmp.name),mode,layout,cfg):
                        row['fail'] = check(row)
                        if row['fail']:
                            print('CHECK',row['stage'],row['fail'],flush=True)
                        print(json.dumps(row,ensure_ascii=False),file=f,flush=True)
                except Exception as e:
                    print('ERROR',str(e)[:310],flush=True)
                    print(json.dumps(dict(error=str(e),mode=mode[0],layout=layout),ensure_ascii=False),file=f,flush=True)
        check_repeated_insert(app,binary,Path(tmp.name))
    finally:
        app.Quit(0)
        for i in range(20):
            try:
                tmp.cleanup()
                break
            except PermissionError:
                if i==19:
                    raise
                time.sleep(.25)

if __name__ == '__main__':
    jobs = [(m,'单栏',c) for m in MODES for c in (PAPER,DEFAULT)]
    jobs.extend((MODES[4],l,c) for l in ('双栏','已有样式') for c in (PAPER,DEFAULT))
    out = ROOT/'target'/'insert-compat-after.jsonl'
    run(jobs,out)
    results = [json.loads(l) for l in out.read_text(encoding='utf8').splitlines()]
    if len(results)!=len(jobs)*2 or any(r.get('error') or r.get('fail') for r in results):
        raise SystemExit('Inspect '+str(out))
    write_csv(results,ROOT/'tests'/'Word直插兼容性实测.csv')
    print('PASS',len(results),'observations. Legacy DOC converts native math to pictures on save.')
