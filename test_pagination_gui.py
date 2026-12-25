"""Windows WebView2 integration smoke test. Never overwrite the user's clipboard."""
import json
import re
import sys
import threading
import time
import tempfile
import traceback
from pathlib import Path

import wx

import md2word as m


def sample():
    rows = [f"| R{i:03} | {1450+i} | " + ("长文本折行检查，核对记录顺序及跨页选区。" * 2 if i % 7 == 0 else "正常") + " |" for i in range(1, 97)]
    return ("# 分页核对\n\n复制起点\n\n| 试验编号 | 转速 | 记录 |\n|---|---|---|\n"
            + "\n".join(rows) + "\n\n复制终点\n\n传动比\n\n"
            + r"$$i=\frac{n_1}{n_2}$$" + "\n\n正文 $P_1$。")


def run():
    app = wx.App(False)
    system_clipboard = wx.TheClipboard
    f = m.MainFrame()
    card = f.preview
    assert not card.basic
    v = card.view
    f.SetPosition((-5000,-5000))
    f.ShowWithoutActivating()
    copies, messages, renders = [], [], []
    temp = tempfile.TemporaryDirectory()
    dst = Path(temp.name) / "分页测试.docx"
    # Exercise production wx data objects without modifying the Windows clipboard.
    class Clipboard:
        def Open(self): return True
        def Flush(self): return True
        def Close(self): pass
        def SetData(self, composite):
            fmt = wx.DataFormat("HTML Format")
            html = None
            if composite.IsSupported(fmt):
                data = composite.GetObject(fmt)
                raw = bytes(data.GetData())
                start, end = (int(re.search(label + br":(\d+)", raw)[1])
                              for label in (b"StartFragment", b"EndFragment"))
                html = raw[start:end].decode("utf8")
            plain = composite.GetObject(wx.DataFormat(wx.DF_UNICODETEXT)).GetText()
            copies.append((html,plain))
            return True
    wx.TheClipboard = Clipboard()
    wx.MessageBox = lambda *args, **kw: messages.append(args) or wx.YES
    class Dialog:
        def __init__(self,*args,**kw): pass
        def __enter__(self): return self
        def __exit__(self,*args): pass
        def ShowModal(self): return wx.ID_OK
        def GetPath(self): return str(dst)
    wx.FileDialog = Dialog

    def js(expr):
        ok, val = v.RunScript("JSON.stringify((()=>{" + expr + "})())")
        assert ok, val
        return json.loads(val)

    def wait(condition):
        for _ in range(150):
            if condition():
                return
            yield 100
        raise AssertionError((card.status.Label, card.note.Label, messages))

    def check_alignment():
        for left, right in ((f.input_title.GetParent(), card),
                            (f.input_title, card.title),
                            (f.txt_md, card.book)):
            a, b = left.GetScreenRect(), right.GetScreenRect()
            assert a.top == b.top, (a, b)
        assert f.input_title.GetScreenRect().height == card.title.GetScreenRect().height
        assert f.txt_md.GetScreenRect().bottom == card.book.GetScreenRect().bottom
        assert f.btn_md_convert.GetScreenRect().top == card.btn_export.GetScreenRect().top
        assert f.btn_md_paste.GetRect().right < f.btn_md_convert.GetRect().left
        assert card.next.GetRect().right < card.btn_word.GetRect().left

    def checks():
        yield 800
        assert not f.notice.IsShown()
        check_alignment()
        original_size = f.GetSize()
        source = "# 标题\n\n含 $x_1$ 的正文\n\n$$\ny=x\n$$\n\n" + "一段较长的文字" * 30
        f.txt_md.SetValue(source)
        yield 150
        assert f.txt_md.GetStyleAt(0) == 1
        assert f.txt_md.GetStyleAt(f.txt_md.PositionFromLine(2) + len("含 ".encode())) == 2
        assert f.txt_md.GetStyleAt(f.txt_md.PositionFromLine(5)) == 2
        assert f.txt_md.GetStyleAt(f.txt_md.PositionFromLine(8)) == 0
        assert f.txt_md.WrapCount(8) > 1
        assert f.txt_md.GetValue() == source
        f.btn_md_clear._emit()
        assert f.txt_md.IsEmpty()
        f.txt_md.Undo()
        assert f.txt_md.GetValue() == source
        for width, height in [(1920,1080), (1024,700), (2560,1440), (800,600), (1024,700)]:
            f.SetSize((width,height))
            yield 120
            check_alignment()
            assert f.txt_md.GetValue() == source
        f.btn_batch._emit()
        yield 100
        assert f.pages.GetSelection() == 1
        assert f.list.GetSize().height >= f.FromDIP(125)
        assert not f.txt_ref.IsShownOnScreen()
        f.btn_advanced._emit()
        yield 100
        assert f.txt_ref.IsShownOnScreen()
        assert f.list.GetSize().height >= f.FromDIP(125)
        f.btn_advanced._emit()
        f.SetSize(original_size)
        f.btn_preview._emit()
        yield 100
        assert f.pages.GetSelection() == 0
        check_alignment()
        preview_rect = card.GetScreenRect()
        f.txt_md.SetValue(sample())
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label)
        assert f.notice.IsShown() and f.notice.GetLabel() == "转换成功，已复制到剪贴板"
        assert not f.notice.AcceptsFocus() and not f.notice.CanAcceptFocusFromKeyboard()
        assert f.notice.GetSize().height >= f.btn_preview.Size.height
        assert f.notice.GetTextExtent(f.notice.GetLabel())[0] + f.notice.FromDIP(64) <= f.notice.Size.width
        assert abs(f.notice.Position.x + f.notice.Size.width // 2 - f.notice.GetParent().ClientSize.width // 2) <= 1
        assert f.notice.GetRect().bottom < f.pages.GetRect().top
        assert f.notice.GetRect().right < f.btn_preview.GetRect().left
        assert f.notice.GetScreenRect().bottom < f.txt_md.GetScreenRect().top
        check_alignment()
        assert card.GetScreenRect() == preview_rect and not messages
        yield 2550
        assert f.notice.IsShown()
        yield 1250
        assert not f.notice.IsShown() and card.GetScreenRect() == preview_rect
        check_alignment()
        print("PASS notice appeared, no focus/layout change, auto-dismiss", flush=True)
        info=js("""const q=s=>document.querySelectorAll(s);
        return [q('.sheet').length,q('thead[data-repeat]').length,q('tbody tr').length,
        [...q('.content')].filter(a=>a.scrollHeight>a.clientHeight+1).length,q('math').length]""")
        print('sheets, repeated headers, rows, overflow, formulas',info,flush=True)
        assert info[0]>=3 and info[1]>=2 and info[2:]==[96,0,2]
        assert card.next.IsEnabled()
        card.next._emit()
        yield from wait(lambda: '第 2 ' in card.note.Label)
        card.prev._emit()
        yield from wait(lambda: '第 1 ' in card.note.Label)
        menu=js("""const p=[...document.querySelectorAll('main p')],r=document.createRange();
        r.setStart(p.find(n=>n.textContent.includes('复制起点')).firstChild,0);
        r.setEndAfter(p.find(n=>n.textContent.includes('复制终点')));
        getSelection().removeAllRanges();getSelection().addRange(r);
        document.querySelector('td').dispatchEvent(new MouseEvent('contextmenu',{bubbles:true}));
        const b=[...document.querySelectorAll('#copyMenu button')];b[0].click();return b.map(x=>x.textContent)""")
        print('menu',menu,flush=True)
        yield from wait(lambda:len(copies)==2)
        assert f.notice.GetLabel() == "已复制到剪贴板" and f.notice.IsShown()
        rich, text = copies[-1]
        assert rich.count('<table')==1 and text.count('试验编号')==1 and 'pageNo' not in rich
        assert re.findall(r'R\d{3}',text)==[f'R{i:03}' for i in range(1,97)]
        assert text.startswith('复制起点') and text.endswith('复制终点')
        assert 'data-repeat' not in rich and 'sheet' not in rich
        js("""const cells=document.querySelectorAll('tbody tr'); const r=document.createRange();
        r.setStartBefore(cells[12]);r.setEndAfter(cells[70]);const s=getSelection();
        s.removeAllRanges();s.addRange(r);
        document.dispatchEvent(new Event('copy',{cancelable:true}));return true""")
        yield from wait(lambda:len(copies)==3)
        rich, text=copies[-1]
        assert rich.count('<table')==1 and '试验编号' not in text
        assert re.findall(r'R\d{3}',text)==[f'R{i:03}' for i in range(13,72)]
        for label in ['复制公式','复制 LaTeX','复制全部（含公式）']:
            n=len(copies)
            assert js("""getSelection().removeAllRanges();document.querySelector('math mi').dispatchEvent(
            new MouseEvent('contextmenu',{bubbles:true})); const b=[...document.querySelectorAll('#copyMenu button')];
            b.find(x=>x.textContent===%s).click();return true""" % json.dumps(label))
            yield from wait(lambda:len(copies)>n)
        assert copies[-3][0].count('<math ')==1 and 'xmlns=' in copies[-3][0]
        assert copies[-2]==(None,r'i=\frac{n_1}{n_2}'), copies[-2]
        assert copies[-1][0].count('<math ')==2 and copies[-1][1].count('试验编号')==1
        print('copy checks passed',flush=True)
        real = m._word_pdf
        pause = threading.Event()
        def render(docx,pdf):
            renders.append(docx.read_bytes())
            pause.wait(8)
            if '--word' in sys.argv:
                real(docx,pdf)
            else:
                # Without Word, exercise switching and the PDF viewer using a two-page fixture.
                import fitz
                with fitz.open() as stub:
                    for n in (1, 2):
                        stub.new_page(width=595, height=842).insert_text((60,60),f"A4 test {n}")
                    stub.save(pdf)
        m._word_pdf=render
        start=time.monotonic()
        card.btn_word._emit()
        print("Word click ms",round(1000*(time.monotonic()-start),1),flush=True)
        assert not f.busy and card.btn_export.IsEnabled() and f.btn_md_convert.IsEnabled()
        yield from wait(lambda:len(renders)==1)
        card.next._emit()
        yield from wait(lambda:'第 2 ' in card.note.Label)
        card.btn_export._emit()
        yield from wait(lambda:not f.busy and dst.exists())
        assert f.notice.GetLabel() == "Word 文档已导出" and f.notice.IsShown()
        assert card.btn_word.IsEnabled() and f._word_task
        card.btn_word._emit()
        assert not f._word_task and not f._word_cache
        pause.set()
        yield 300
        assert not f._word_cache and card.book.GetSelection()==0
        renders.clear()
        card.btn_word._emit()
        yield from wait(lambda:f._word_task is None)
        yield 1800
        print('pdf',card.book.GetSelection(),card.pdf.GetCurrentURL() if card.pdf else '',card.status.Label,messages,flush=True)
        assert card.book.GetSelection()==1 and card.pdf.GetCurrentURL().startswith('file:')
        card.btn_word._emit()
        assert card.book.GetSelection()==0 and '第' in card.note.Label
        card.btn_word._emit()
        yield 700
        print("reopened",len(renders),card.book.GetSelection(),card.status.Label,card.pdf.GetCurrentURL(),flush=True)
        assert len(renders)==1 and card.book.GetSelection()==1
        card.btn_export._emit()
        yield from wait(lambda:not f.busy)
        assert dst.read_bytes()==renders[0]
        f.txt_md.AppendText('新内容')
        assert not card.btn_word.IsEnabled() and card.book.GetSelection()==0 and f._word_cache is None
        f.btn_md_convert._emit()
        yield from wait(lambda:not f.busy)
        assert card.btn_word.IsEnabled()
        def fail(*a): raise RuntimeError("Word test failure")
        m._word_pdf=fail
        card.btn_word._emit()
        yield from wait(lambda:f._word_task is None)
        assert not f._word_cache and card.book.GetSelection()==0 and card.btn_export.IsEnabled()
        assert not messages and 'Word test failure' in card.status.GetToolTipText(), messages
        messages.clear()
        m._word_pdf=render
        card.btn_word._emit()
        f.txt_md.AppendText('排版中改动')
        yield from wait(lambda:not f.busy)
        assert not f._word_cache and card.book.GetSelection()==0 and not card.btn_word.IsEnabled()
        m._word_pdf=real
        print('PASS PDF viewer, export identical, invalidation, error, stale callback',flush=True)
        # Compare the final CF_HTML fragment from conversion, context menu and a partial selection.
        f.txt_md.SetValue("\n\n".join([
            r"$$T_1=9550\frac{P_1}{n_1}\tag{2-3}$$",
            r"$$T_2=9550\frac{P_1\eta}{n_2}\tag{2-4}$$",
            r"$$z_2=\mathrm{round}(i\cdot z_1),\beta\in[8^\circ,20^\circ]\tag{3-1}$$",
            r"$$d_1=\frac{m_nz_1}{\cos\beta},d_2=\frac{m_nz_2}{\cos\beta}\tag{3-2}$$",
        ]))
        n = len(copies)
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label and len(copies)>n)
        assert js("""const tables=document.querySelectorAll('main table.md2word-equation');
        tables[0].dispatchEvent(new MouseEvent('contextmenu',{bubbles:true}));
        document.querySelector('#copyMenu button').click();return tables.length""")==4
        yield from wait(lambda:len(copies)==n+2)
        js("""const tables=document.querySelectorAll('main table.md2word-equation');
        const r=document.createRange(); r.setStart(tables[0].querySelector('mi').firstChild,0);
        r.setEndAfter(tables[3]); getSelection().removeAllRanges();getSelection().addRange(r);
        document.dispatchEvent(new Event('copy',{cancelable:true}));return true""")
        yield from wait(lambda:len(copies)==n+3)
        for rich, _ in copies[-3:]:
            assert rich.count('mso-table-layout-alt:fixed')==4,rich[:300]
            # Isolate the clipboard fragment from the preview's own CSS.
            gaps=js("""const host=document.createElement('div'); document.body.append(host);
            const root=host.attachShadow({mode:'open'});root.innerHTML=%s;
            const gaps=[554,720].map(w=>{
              host.style.width=w+'px';
              return [...root.querySelectorAll('table')].map(t=>{
                const r=document.createRange();r.selectNodeContents(t.querySelector('td:last-child p'));
                return host.getBoundingClientRect().right-r.getBoundingClientRect().right
              })
            });host.remove();return gaps""" % json.dumps(rich))
            print('Number positions, gap to right (px)',gaps,flush=True)
            assert all(len(row)==4 and max(map(abs,row))<1 for row in gaps)
        original = f._set_clipboard_rich
        f._set_clipboard_rich = lambda *_: False
        f.btn_md_convert._emit()
        assert not f.notice.IsShown()
        yield from wait(lambda:not f.busy)
        assert f.notice.IsShown() and "复制失败" in f.notice.GetLabel() and not messages
        f._set_clipboard_rich = original
        f.btn_md_convert._emit()
        yield from wait(lambda:not f.busy)
        assert f.notice.GetLabel() == "转换成功，已复制到剪贴板" and f.notice.IsShown()
        print("PASS clipboard failure and fresh success", flush=True)
        f.txt_md.SetValue("# 机械设计\n\n标题后的首段\n\n含 $x$ 的正文\n\n$$y=1$$\n\n" + "长段测试" * 680)
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label)
        metrics = js("""const h=document.querySelector('main h1');
            const ps=[...document.querySelectorAll('.content > p')];
            const style=getComputedStyle(h);
            return [style.fontFamily,style.textIndent,ps.map(p=>getComputedStyle(p).textIndent)]""")
        print('Heading and paragraph indents',metrics,flush=True)
        assert 'SimHei' in metrics[0] and metrics[1]=='0px'
        assert metrics[2][:4]==['32px','32px','0px','32px']
        assert metrics[2][4:] and all(x=='0px' for x in metrics[2][4:])
    gen=checks()
    failed=[True]
    def step():
        try: delay=next(gen)
        except StopIteration: failed[0]=False
        except Exception: traceback.print_exc()
        else:
            wx.CallLater(delay,step)
            return
        f.Destroy()
    wx.CallAfter(step)
    wx.CallLater(65000,app.ExitMainLoop)
    app.MainLoop()
    wx.TheClipboard = system_clipboard
    temp.cleanup()
    return int(failed[0])

if __name__=='__main__':
    sys.exit(run())
