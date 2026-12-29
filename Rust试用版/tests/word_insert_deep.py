"""Deep insertion checks. Operates only on our own temporary files and Word instance."""
from word_insert_modes import (Path, json, os, subprocess, tempfile, time, win, ROOT,
                               MODES, PAPER, prepare, runner)
import sys
import csv

GROUPS = {
    'protect': 'fieldcode fieldres link math mathend textcc lockcc selected protected readonly header footnote stale badimage missing',
    'paragraph': 'begin end empty middle atbreak docend blockstart head list style inline track comment note section',
    'objects': 'cellstart cellend cellblock celllast merged richcc ordered formula display linkmd footmd unicode long repeat',
}
LABELS = dict(zip(' '.join(GROUPS.values()).split(),
    '域代码 域结果 超链接内部 公式内部 公式右边界 纯文本控件 已锁定富文本控件 已选文字 受保护文档 只读文档 页眉 脚注区域 过期光标 缺失图片 转换文件丢失 '
    '段落开头行内 段落末尾行内 空文档 正文中间分段 段落末尾分段 文档末尾行内 段落开头分段 一级标题中间 自动编号中间 自定义段落中间 自定义段落行内 跟踪修订 保留已有批注 保留已有脚注 分节符前 '
    '单元格开头 单元格末尾 单元格中间分段 表尾单元格 合并单元格 可编辑富文本控件 有序列表 单独行内公式 独立分式 新增超链接 新增脚注 中英文及表情 长文与多公式 连续两次插入'.split()))
REASONS = dict(fieldcode='域',fieldres='域',link='域',math='公式',mathend='公式',
               textcc='控件',lockcc='锁定',selected='选中',protected='受保护',
               readonly='只读',header='正文',footnote='正文')
BLOCK = '## 新标题\n\n新正文'
MIDDLE = '甲乙丙丁\r尾段'
CARET = '插入'


def call(binary, path, case, text):
    job = dict(path=str(path),text=text,cfg=PAPER,math=True,folder=str(ROOT/'ui'),
               format='markdown',blocked=case in REASONS,reason=REASONS.get(case,''),
               stale=case=='stale',bad_input=case=='badimage',missing_file=case=='missing')
    run = subprocess.run([binary,'--ignored','--exact','word_insert::tests::live_word','--nocapture'],
                         cwd=ROOT,capture_output=True,timeout=65,
                         env=dict(os.environ,MDWORD_QA_WORD=json.dumps([job],ensure_ascii=False)))
    if run.returncode or b'1 passed' not in run.stdout:
        raise RuntimeError((run.stderr+run.stdout).decode('utf8',errors='replace')[:460])


def setup(d,k):
    pos,src = 2,CARET
    d.Content.Text = MIDDLE
    if k in ('missing','middle','atbreak','blockstart','head','list','style','track','comment',
             'note','section','cellblock','richcc'):
        src = BLOCK
    if k in ('begin','blockstart'): pos=0
    if k in ('end','atbreak'): pos=4
    if k=='docend': pos=d.Content.End-1
    if k=='empty':
        d.Content.Text=''
        pos=0
    if k=='head':
        d.Paragraphs(1).Range.Style=-2
    if k=='list':
        d.Content.ListFormat.ApplyNumberDefault()
    if k in ('style','inline','missing'):
        p=d.Paragraphs(1)
        p.Alignment=2
        p.Range.Font.Size=17
        p.Range.Font.Bold=True
        p.Format.SpaceAfter=15
    if k=='track':
        d.TrackRevisions=True
    if k in ('fieldcode','fieldres','link'):
        if k=='link':
            d.Hyperlinks.Add(d.Range(0,4),'https://example.org')
        else:
            d.Fields.Add(d.Range(0,0),-1,'QUOTE "测试域内容"',True)
        f=d.Fields(1)
        pos=(f.Code.Start if k=='fieldcode' else f.Result.Start)+2
    if k in ('math','mathend'):
        m=d.OMaths.Add(d.Range(0,4))
        pos=m.End if k=='mathend' else m.Start+2
    if k in ('textcc','lockcc','richcc'):
        cc=d.ContentControls.Add(1 if k=='textcc' else 0,d.Range(0,4))
        pos=cc.Range.Start+2
        if k=='lockcc': cc.LockContents=True
    if k=='comment': d.Comments.Add(d.Range(5,7),'原批注')
    if k in ('note','footnote'):
        note=d.Footnotes.Add(d.Range(6,6))
        note.Range.InsertAfter('原脚注')
        assert '原脚注' in d.Footnotes(1).Range.Text
    if k=='section':
        d.Range(4,4).InsertBreak(2)
        d.Sections(2).PageSetup.LeftMargin=114
        pos=4
    if k.startswith('cell') or k=='merged':
        t=d.Tables.Add(d.Range(0,0),2,2)
        t.AllowAutoFit=False
        if k=='merged': t.Cell(1,1).Merge(t.Cell(1,2))
        c=t.Cell(2,2) if k=='celllast' else t.Cell(1,1)
        c.Range.Text='原有内容'
        pos=c.Range.Start+dict(cellstart=0,cellend=4,celllast=4).get(k,2)
    if k=='protected': d.Protect(3,True,'')
    if k=='badimage': src='![缺失](no-such-image-mdword-qa.png)'
    if k=='ordered': src='1. 甲方\n2. 乙方\n3. 其他'
    if k=='formula': src='$x_{t,i}$'
    if k=='display': src=r'$$\frac{x}{y}$$'
    if k=='unicode': src='中文 🚀 **加粗** English'
    if k=='footmd': src='开头[^1]结束\n\n[^1]: 新脚注'
    if k=='linkmd': src='[链接](https://example.com)文字'
    if k=='long': src='\n\n'.join('测试段落'+str(i)+'：$x_{t,i}$ 和 $a_0$。' for i in range(75))
    return pos,src


def fmt(p):
    return (p.Range.Style.NameLocal,p.Format.Alignment,p.Format.SpaceAfter,
            p.Range.Characters(1).Font.Size,p.Range.Characters(1).Font.Bold)


def snapshot(d):
    return (d.Content.Text,fmt(d.Paragraphs(1)),d.Tables.Count,d.Sections.Count,
            d.OMaths.Count,d.Comments.Count,d.Footnotes.Count,d.Revisions.Count,
            d.Fields.Count,d.ContentControls.Count,d.Sections(1).Headers(1).Range.Text)


def check(d,k,src,initial,pos,delta):
    text=d.Content.Text
    p=d.Paragraphs
    def match(condition,why):
        if not condition: raise AssertionError(why+' '+repr(text[:100]))
    if k in ('begin','end','docend','inline','repeat'):
        match(text==initial[0][:pos]+src+initial[0][pos:],'行内内容')
    if k in ('cellstart','cellend','celllast','merged'):
        # Word positions count a cell boundary as one character. Content.Text
        # returns a two-character separator for the same boundary.
        offset=dict(cellstart=0,cellend=4,celllast=4,merged=2)[k]
        expected='原有内容'[:offset]+src+'原有内容'[offset:]
        match(text==initial[0].replace('原有内容',expected),'单元格内容')
    if k=='empty':match(text.rstrip('\r')==src,'空白文档')
    if k in ('middle','head','style','list','track','comment'):
        match(text=='甲乙\r新标题\r新正文\r丙丁\r尾段\r','分段')
    if k in ('head','style','inline'):
        match(fmt(p(1))==initial[1],'前半段样式')
        if k!='inline': match(fmt(p(4))==initial[1],'后半段样式')
    if k=='list':
        match([p(i).Range.ListFormat.ListString for i in (1,4,5)]==['1.','2.','3.'],'列表编号')
    if k=='track': match(d.TrackRevisions and d.Revisions.Count>0,'修订')
    if k=='atbreak': match(text=='甲乙丙丁\r新标题\r新正文\r尾段\r','段尾多空行')
    if k=='blockstart': match(text=='新标题\r新正文\r'+initial[0],'段首')
    if k=='comment':match(d.Comments.Count==1 and d.Comments(1).Scope.Text=='尾段','原批注')
    if k=='note':match(d.Footnotes.Count==1 and '原脚注' in d.Footnotes(1).Range.Text and '新标题' in text,'原脚注')
    if k=='section':match(d.Sections.Count==2 and '新正文' in d.Sections(1).Range.Text and d.Sections(2).PageSetup.LeftMargin==114,'分节')
    if k=='cellblock':match('原有\r新标题\r新正文\r内容' in d.Tables(1).Cell(1,1).Range.Text,'单元格分段')
    if k.startswith('cell') or k=='merged':match(d.Tables.Count==1 and d.Tables(1).Range.Cells.Count==(3 if k=='merged' else 4),'表格结构')
    if k=='richcc':match('新正文' in d.ContentControls(1).Range.Text and '丙丁' in text,'富文本')
    if k=='ordered':match([p(i).Range.ListFormat.ListString for i in (2,3,4)]==['1.','2.','3.'],'插入列表')
    if k in ('formula','display','long'):
        match(d.OMaths.Count==(150 if k=='long' else 1) and '$' not in text,'公式数量')
    if k=='long':match(text.count('测试段落')==75,'长文')
    if k=='unicode':match('中文 🚀 加粗 English' in text,'Unicode')
    if k=='footmd':match(d.Footnotes.Count==1 and '新脚注' in d.Footnotes(1).Range.Text,'新脚注')
    if k=='linkmd':match(d.Hyperlinks.Count==1 and d.Hyperlinks(1).Range.Text=='链接','新链接')
    match(text.endswith('尾段\r') or k in ('empty','note','docend'),'原尾段')
    match(delta>0 and d.Sections(1).Headers(1).Range.Text==initial[-1],'原页眉')


def case(app,binary,folder,k):
    d,path=prepare(app,folder,MODES[4],'单栏')
    try:
        pos,src=setup(d,k)
        d.Save()
        if k=='readonly':
            d.Close(0)
            d=None
            d=app.Documents.Open(str(path),False,True,False,Visible=False)
            assert d.ReadOnly, '未以只读方式打开'
            d.Windows(1).WindowState=2
            d.Windows(1).Visible=True
            d.Windows(1).WindowState=2
        w=d.Windows(1)
        w.Activate()
        if k in ('header','footnote'):
            area=d.Sections(1).Headers(1).Range if k=='header' else d.Footnotes(1).Range
            area.Collapse(1)
            area.Select()
            assert w.Selection.Range.StoryType!=1
        else:
            w.Selection.SetRange(pos,pos+(1 if k=='selected' else 0))
        old=snapshot(d)
        old_end=d.Content.End
        call(binary,path,k,src)
        if k in GROUPS['protect'].split():
            assert old==snapshot(d),'内容或格式改变'
            return '中止，原文保留'
        count=1
        if k=='repeat':
            call(binary,path,k,'再次')
            count=2
            src+='再次'
        delta=d.Content.End-old_end
        check(d,k,src,old,pos,delta)
        expected=pos+delta+int(k=='atbreak')
        assert w.Selection.Start==w.Selection.End==expected,('光标',expected,w.Selection.Start)
        for _ in range(count): d.Undo(1)
        assert snapshot(d)==old,('撤销',str(snapshot(d))[:155])
        return '插入、光标、撤销通过'
    finally:
        if d is not None:d.Close(0)


def main(group):
    cases=GROUPS.get(group,group).split()
    b=runner()
    tmp=tempfile.TemporaryDirectory(prefix='MDWordQA-')
    app=win.DispatchEx('Word.Application')
    app.Visible=False
    app.DisplayAlerts=0
    app.AutomationSecurity=3
    fail=0
    try:
        for k in cases:
            try:
                result=case(app,b,Path(tmp.name),k)
            except Exception as err:
                fail+=1
                result='失败 '+repr(err)[:370]
            print(k,LABELS[k],result,flush=True)
            out=ROOT/'target'/'word-insert-deep'
            out.mkdir(exist_ok=True)
            (out/(k+'.json')).write_text(json.dumps([LABELS[k],result],ensure_ascii=False),encoding='utf8')
    finally:
        app.Quit(0)
        for i in range(25):
            try:
                tmp.cleanup()
                break
            except PermissionError:
                if i==24:raise
                time.sleep(.25)
    if fail:raise SystemExit(str(fail)+' cases failed')


def report():
    records=[]
    for group,title in zip(GROUPS.values(),('保护与失败','段落与修订','对象与连续插入')):
        for k in group.split():
            row=json.loads((ROOT/'target'/'word-insert-deep'/(k+'.json')).read_text(encoding='utf8'))
            assert row[0]==LABELS[k] and not row[1].startswith('失败'),row
            records.append([title,*row])
    with (ROOT/'tests'/'Word直插深度检查.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f)
        w.writerow(['分组','场景','本机 Word 2021 实测结果'])
        w.writerows(records)
    print('PASS',len(records))


if __name__=='__main__':
    if len(sys.argv)>1:
        main(' '.join(sys.argv[1:]))
    else:
        for group in GROUPS:main(group)
        report()
