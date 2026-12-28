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
    m.enable_high_dpi()
    app = wx.App(False)
    system_clipboard = wx.TheClipboard
    f = m.MainFrame()
    from dataclasses import replace
    from thesis import DEFAULT, HANDBOOK, NUMBERS, SEPARATORS, load_layout
    assert f.layout == load_layout()
    manual = replace(HANDBOOK, numbering=NUMBERS[0])
    f.layout = manual
    card = f.preview
    assert not card.basic
    v = card.view
    f.SetPosition((-5000,-5000))
    f.ShowWithoutActivating()
    print("Window DPI / size", f.GetDPI(), f.GetSize(),flush=True)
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
        # WebView2 同时推送公式时，RunScript 可能先收到另一个异步调用的空结果。
        # 用本次断言的唯一标记匹配返回值，保证每条输入操作只执行一次。
        token = "test-" + str(time.monotonic_ns()) + ":"
        result = []
        def receive(event):
            event.Skip()
            value = event.GetString()
            if value.startswith(token):
                result.append(value[len(token):])
        v.Bind(wx.html2.EVT_WEBVIEW_SCRIPT_RESULT, receive)
        try:
            v.RunScriptAsync(json.dumps(token) + "+JSON.stringify((()=>{" + expr + "})())")
            deadline = time.monotonic() + 3
            while not result and time.monotonic() < deadline:
                wx.YieldIfNeeded()
                time.sleep(.002)
            assert result, expr[:120]
            return json.loads(result[0])
        finally:
            v.Unbind(wx.html2.EVT_WEBVIEW_SCRIPT_RESULT, handler=receive)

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
        # 留出调度余量，定时器可能晚于第一帧重绘。
        for _ in range(10):
            if not f.notice.IsShown(): break
            yield 50
        assert not f.notice.IsShown(), (f.notice.Label, f.notice._timer.IsRunning())
        assert card.GetScreenRect() == preview_rect, (card.GetScreenRect(), preview_rect)
        check_alignment()
        print("PASS notice appeared, no focus/layout change, auto-dismiss", flush=True)
        info=js("""const q=s=>document.querySelectorAll(s);
        return [q('.sheet').length,q('thead[data-repeat]').length,q('tbody tr').length,
        [...q('.content')].filter(a=>a.scrollHeight>a.clientHeight+1).length,q('math').length]""")
        print('sheets, repeated headers, rows, overflow, formulas',info,flush=True)
        assert info[0]>=3 and info[1]>=2 and info[2:]==[96,0,2]
        edges=js("""return [...document.querySelectorAll('main table')].map(t=>{
          const r=t.getBoundingClientRect(), area=t.closest('.content').getBoundingClientRect();
          return [(r.left-area.left)/area.width,(area.right-r.right)/area.width];
        })""")
        assert edges and all(abs(gap)<.001 for pair in edges for gap in pair), edges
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
            "在每个采样间隔内记录测量结果并检查每个采样点的质量标志以确定是否需要重新采集数据" * 2,
            r"$$T_1=9550\frac{P_1}{n_1}\tag{2-13}$$",
            r"$$T_2=9550\frac{P_1\eta}{n_2}\tag{2-4}$$",
            r"$$z_2=\mathrm{round}(i\cdot z_1),\beta\in[8^\circ,20^\circ]\tag{3-1}$$",
            r"$$d_1=\frac{m_nz_1}{\cos\beta},d_2=\frac{m_nz_2}{\cos\beta}\tag{3-2}$$",
        ]))
        n = len(copies)
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label and len(copies)>n)
        positions=js("""const text=document.querySelector('.content > p');
        const r=document.createRange(); r.selectNodeContents(text);
        const edge=r.getClientRects()[0].right;
        return [...document.querySelectorAll('main table.md2word-equation')].map(t=>{
          r.selectNodeContents(t.querySelector('td:last-child'));
          return edge-r.getBoundingClientRect().right;
        })""")
        print('Justified text minus number right edge (px)', positions, flush=True)
        assert len(positions)==4 and all(abs(gap)<1 for gap in positions), positions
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
            for row in gaps:
                assert len(row)==4 and all(abs(gap)<1 for gap in row), row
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
        # 用正文的实际段落框核对三线表边界，单独检查短中文参数不会只剩一个字换行。
        from thesis import TABLES
        f.layout = replace(DEFAULT, table=TABLES[1])
        f.txt_md.SetValue("| 参数 | 符号 | 设定值 | 用途 |\n|---|---|---|---|\n"
                          "| 接近方向径向速度 | $v_r$ | 15 m/s | 用于多普勒计算 |\n\n"
                          + "在这组参数下，一次发射只持续一微秒，下一次发射在三百五十微秒后开始。" * 3)
        n = len(copies)
        f.btn_md_convert._emit()
        yield from wait(lambda:not f.busy and '第' in card.note.Label and len(copies)>n)
        edges=js("""const measure=root=>{
            const table=root.querySelector('table'), p=root.querySelector('p[align=justify]');
            const rect=table.getBoundingClientRect(), body=p.getBoundingClientRect();
            const text=document.createRange(); text.selectNodeContents(table.querySelector('tbody td p') || table.querySelector('tbody td'));
            return [rect.left-body.left,rect.right-body.right,new Set([...text.getClientRects()].map(r=>r.top)).size];
        };
        const host=document.createElement('div');document.body.append(host);
        const root=host.attachShadow({mode:'open'});root.innerHTML=%s;
        const values=[measure(document.querySelector('main'))];
        for (const w of [554,720]) {host.style.width=w+'px'; values.push(measure(root));}
        host.remove(); return values;""" % json.dumps(copies[-1][0]))
        print("Three-line table vs body: left, right (px), first cell lines", edges, flush=True)
        assert all(abs(a)<1 and abs(b)<1 and lines==1 for a,b,lines in edges), edges
        f.layout = manual
        f.txt_md.SetValue("# 机械设计\n\n标题后的首段\n\n含 $x$ 的正文\n\n$$y=1$$\n\n" + "长段测试" * 680)
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label)
        metrics = js("""const h=document.querySelector('main h1');
            const ps=[...document.querySelectorAll('.content > p')];
            const style=getComputedStyle(h);
            return [style.fontFamily,style.textIndent,ps.map(p=>getComputedStyle(p).textIndent),
                    ps.map(p=>getComputedStyle(p).textAlign)]""")
        print('Heading and paragraph indents',metrics,flush=True)
        assert '宋体' in metrics[0] and metrics[1]=='0px'
        assert metrics[2][:4]==['32px','32px','0px','32px']
        assert metrics[2][4:] and all(x=='0px' for x in metrics[2][4:])
        assert metrics[3][2] == "center"
        assert all(a == "justify" for i,a in enumerate(metrics[3]) if i != 2)
        from layout_dialog import LayoutDialog
        from thesis import PRESETS, FONT_FIELDS, FONT_SIZES
        with LayoutDialog(f, f.layout) as dlg:
            assert dlg.presets.GetStrings() == list(PRESETS)
            assert set(dlg._pages) == {0} and dlg.result() == f.layout
            unvisited = replace(HANDBOOK, cell=14, chapter=8, left=3.65, caption=12, resource=temp.name)
            # 预建进行到一半时切预设、立即打开图片页，未完成的控件不能覆盖保存值。
            dlg._advance_page(1)
            dlg._advance_page(4)
            dlg.set_layout(unvisited)
            assert dlg.result() == unvisited and "resource" not in dlg.fields
            dlg.SetPosition((-5000,-5000))
            dlg.ShowWithoutActivating()
            dlg.book.SetSelection(4)
            assert dlg.fields["resource"].GetPath() == temp.name
            yield from wait(lambda: len(dlg._pages) == dlg.book.PageCount)
            for index in (2, 4, 3, 1, 0):
                dlg.book.SetSelection(index)
                assert index in dlg._pages and dlg.result() == unvisited, (index, dlg.result())
            assert len(dlg.fields) == 39 and not dlg._builders
            dlg.fields["line"].SetValue(27)
            dlg.Hide()
            dlg.reset(DEFAULT)
            assert dlg.result() == DEFAULT and dlg.book.Selection == 0
            print("PASS partial build, rapid tab switch, idle preparation and cancel", flush=True)
            dlg.set_layout(DEFAULT)
            dlg.fields["line"].SetValue(24)
            def choose(layout):
                dlg.presets.SetStringSelection(layout.preset)
                event = wx.CommandEvent(wx.EVT_COMBOBOX.typeId, dlg.presets.Id)
                dlg.presets.ProcessEvent(event)
                assert dlg.result().preset == layout.preset
            choose(HANDBOOK)
            dlg.fields["line"].SetValue(26)
            choose(DEFAULT)
            assert dlg.result().line == 24
            dlg._restore(None)
            assert dlg.result() == DEFAULT
            choose(HANDBOOK)
            assert dlg.result().line == 26
            dlg._restore(None)
            assert dlg.result() == HANDBOOK
            print("PASS switch, edit and restore both presets independently", flush=True)
            assert [dlg.fields[k].GetStringSelection() for k in FONT_FIELDS] == [
                "小四", "小三", "四号", "小四", "五号", "五号"]
            for label, points in FONT_SIZES.items():
                for key in FONT_FIELDS:
                    assert dlg.fields[key].SetStringSelection(label)
                result = dlg.result()
                assert all(getattr(result, key) == points for key in FONT_FIELDS)
            old = replace(DEFAULT, h1=19, h2=15.5, h3=13.5)
            dlg.set_layout(old)
            assert dlg.fields["h1"].GetStringSelection() == "自定义"
            assert dlg.result() == old
            print("PASS Chinese font sizes, 6 fields, 16 names and legacy sizes", flush=True)
            for layout in PRESETS.values():
                dlg.set_layout(layout)
                assert dlg.result() == layout, dlg.result()
            dlg.set_layout(DEFAULT)
            assert dlg.fields["body_align"].GetStringSelection() == "两端对齐"
            dlg.fields["body_align"].SetStringSelection("左对齐")
            assert dlg.result().body_align == "左对齐"
            dlg.set_layout(HANDBOOK)
            assert dlg.auto.GetValue()
            dlg.set_layout(manual)
            assert not dlg.auto.GetValue()
            dlg.auto.SetValue(True)
            dlg._number_preview()
            assert "(3.2)" in dlg.example.Label and not dlg.fields["chapter"].IsEnabled()
            dlg.fields["chapter_mode"].SetStringSelection("自定义章节号")
            dlg.fields["chapter"].SetValue(7)
            dlg._number_preview()
            assert "(7.1)" in dlg.example.Label and dlg.fields["chapter"].IsEnabled()
            dlg.fields["numbering"].SetStringSelection("全文连续")
            dlg._number_preview()
            assert "(1)" in dlg.example.Label and not dlg.fields["chapter"].IsEnabled()
        linked = "# 标题\n\n初始文字\n\n**表 1 参数**\n\n| 键 | 值 |\n|---|---|\n| 参数 | 12 |\n\n$$a=b$$"
        f.txt_md.SetValue(linked)
        card.btn_link._emit()
        def ready():
            if not f._linked or f._preview_input != f.txt_md.GetValue():
                return False
            ok, value = v.RunScript("!!document.querySelector('main.editing .mdw-1 p') && !document.querySelector('textarea')")
            return ok and value == "true"
        yield from wait(ready)
        assert js("return document.querySelector('.mdw-2 caption').textContent.includes('参数')")
        for selector, value, prev in [(".mdw-1 p","中文修订🔥","初始文字"),
                                      (".mdw-2 tbody td:last-child"," 395 "," 12 "),
                                      (".mdw-3","$$x=y$$","$$a=b$$")]:
            assert js("""const el=document.querySelector('%s');
            el.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}));
            const field=document.querySelector("textarea");
            if (!field) return false;
            field.value='%s';field.dispatchEvent(new Event("input"));return true;"""%(selector,value))
            linked = linked.replace(prev,value)
            yield from wait(lambda: f.txt_md.GetValue()==linked)
            js('document.querySelector(".edit-actions button:last-child").click();return true')
            yield from wait(ready)
        # 晚到的语法着色事件曾在第一个符号之后重载整个 WebView。
        def open_formula():
            assert js("""const box=document.querySelector(".mdw-3 math");
                box.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}));
                const t=document.querySelector('textarea');
                return t.selectionStart===t.selectionEnd && t.selectionStart===t.value.indexOf('$$',2);""")
        open_formula()
        generation, version = card.generation, f._version
        eq = "$$x=y$$"
        for i, ch in enumerate(r"+\frac{a}{b}"):
            assert js("""const t=document.querySelector('textarea');
                if (!t || t.readOnly || document.activeElement!==t) return false;
                t.setRangeText(%s,t.selectionStart,t.selectionEnd,'end');
                t.dispatchEvent(new InputEvent('input'));return true;""" % json.dumps(ch))
            new_eq = eq[:-2]+ch+"$$"
            linked = linked.replace(eq,new_eq)
            eq = new_eq
            yield from wait(lambda: f.txt_md.GetValue()==linked)
            yield 1050 if i in (0,5) else 35
            assert (card.generation, f._version) == (generation, version)
        assert js("""const t=document.querySelector("textarea");
            t.blur();t.focus();t.dispatchEvent(new KeyboardEvent("keydown",{key:"Enter"}));
            return !t.readOnly && t.value===%s;""" % json.dumps(eq))
        yield 650
        assert (card.generation, f._version) == (generation, version)
        # 不提交也必须看到分式，暂时不完整时保留上一帧，连续更新复用同一进程。
        yield from wait(lambda: js("return !!document.querySelector('.math-result mfrac')"))
        worker = f._math_session
        proc = worker.process
        def edit_tex(value):
            return js("""const t=document.querySelector('textarea');
                t.value=%s;t.dispatchEvent(new InputEvent('input'));return true;""" % json.dumps(value))
        edit_tex(r"$$\frac{1}{$$")
        yield from wait(lambda: js("return !!document.querySelector('.pending mfrac')"))
        assert js("return document.querySelector('.math-state').textContent.includes('上次结果')")
        assert js(r"""const t=document.querySelector('textarea');
            for (let i=0;i<40;i++) {
              t.value='$$\\sqrt{x_{'+i+'}}$$';
              t.dispatchEvent(new InputEvent('input'));
            }
            return true;""")
        yield from wait(lambda: js(r"""return !!document.querySelector('.math-result msqrt')
            && document.querySelector('.math-result annotation').textContent.includes('39')"""))
        assert f.txt_md.GetValue().endswith(r"$$\sqrt{x_{39}}$$")
        assert js("""window.showLiveMath(%d,3,1,"","旧错误");
            return !document.querySelector(".live-math.pending") &&
                document.querySelector('textarea')===document.activeElement;""" % version)
        edit_tex(eq)
        yield from wait(lambda: js("return !!document.querySelector('.math-result mfrac')"))
        assert f._math_session is worker and worker.process is proc
        assert (card.generation,f._version)==(generation,version)
        assert f.txt_md.GetValue()==linked
        print('PASS live fraction, invalid input, 40 updates, newest result, one process', flush=True)

        js("""document.querySelector("textarea").dispatchEvent(
            new KeyboardEvent("keydown",{ctrlKey:true,key:"Enter"}));return true""")
        yield from wait(ready)
        assert js("return !!document.querySelector('.mdw-3 mfrac')")
        yield from wait(lambda: proc.poll() is not None and not worker.thread.is_alive())
        assert f._math_session is None
        for undo in ['t.dispatchEvent(new KeyboardEvent("keydown",{key:"Escape"}))',
                     'document.querySelector(".edit-actions button").click()']:
            open_formula()
            js("""const t=document.querySelector("textarea");
                t.value='$$x=0$$';t.dispatchEvent(new Event("input"));return true""")
            yield from wait(lambda: "$$x=0$$" in f.txt_md.GetValue())
            js('const t=document.querySelector("textarea");'+undo+';return true')
            yield from wait(ready)
            assert f.txt_md.GetValue()==linked
        open_formula()
        js(r"""const t=document.querySelector('textarea');
            t.value+='\n\n'+'\\ref{fig:missing}';
            document.querySelector('.edit-actions button:last-child').click();return true""")
        yield from wait(lambda: "找不到引用" in card.status.Label)
        yield from wait(lambda: js("return !document.querySelector('textarea').readOnly"))
        js('document.querySelector(".edit-actions button").click();return true')
        yield from wait(ready)
        assert f.txt_md.GetValue()==linked
        print("PASS continuous equation typing, pause, blur, Ctrl+Enter, Esc, cancel and error recovery",flush=True)
        f.txt_md.SetValue(linked.replace("中文修订🔥","从左侧更新"))
        yield from wait(ready)
        yield from wait(lambda: js('return document.querySelector("main").textContent.includes("从左侧更新")'))
        # A burst of typing must coalesce into one render and show the newest revision.
        f.layout = replace(HANDBOOK, separator=SEPARATORS[1])
        calls = []
        original_render = f._run_pandoc_html
        def counted(*args):
            calls.append(time.perf_counter())
            return original_render(*args)
        f._run_pandoc_html = counted
        article = "# 第2章 试验\n\n" + ("正文核对。" * 24 + "\n\n$$x=y$$\n\n") * 140
        f.txt_md.SetValue(article)
        delays = []
        for i in range(24):
            t0 = time.perf_counter()
            f.txt_md.AppendText(str(i))
            yield 25
            delays.append(time.perf_counter()-t0)
        yield from wait(ready)
        yield from wait(lambda: js('return document.querySelector("main").textContent.includes("212223")'))
        assert len(calls) == 1, len(calls)
        assert js('return document.querySelector("main").textContent.includes("(2-140)")')
        print("PASS burst editing", len(article), "chars", len(calls), "renders, max 25 ms timer interval",
              round(max(delays)*1000), "ms", flush=True)
        f._run_pandoc_html = original_render
        f.txt_md.SetValue(linked)
        card.btn_link._emit()
        yield from wait(lambda: '第' in card.note.Label)
        print('PASS linked editor Chinese text, emoji, table, math, reverse sync and pagination',flush=True)
        from test_thesis import RADAR
        f.layout = HANDBOOK
        sample_title = r"### 表 2 不同检测算法在多工况下的性能对比（$P_{\mathrm{fa}} = 10^{-5},\; N_{\mathrm{ref}} = 24$）"
        f.txt_md.SetValue(sample_title + "\n\n| 检测算法 | 概率 |\n| --- | --- |\n| CA-CFAR | $P_d$ |")
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label)
        assert js("""const title=document.querySelector('main table caption');
            if (!title || !title.querySelector('math')) return false;
            const css=getComputedStyle(title);
            return css.textAlign==='center' && css.fontSize==='14px' && css.fontWeight==='700'
              && !document.querySelector('main h3') && title.innerText.includes('不同检测算法');""")
        assert 'md2word-table-caption' in copies[-1][0] and '不同检测算法' in copies[-1][0]
        print("PASS table 2 with inline math, 10.5pt, centered, CF_HTML", flush=True)
        numbered = "由表 2 数据可以得出以下定量结论：\n\n" + "\n".join(
            f"{i}. **{title}**：含 $x_2=94.6$ 的正文" + "这段用于检查换行位置" * 9 + "。"
            for i, title in enumerate(("均匀背景下的性能权衡", "多目标抗遮蔽能力", "杂波边缘抑制与实时性开销"), 1))
        f.txt_md.SetValue(numbered)
        f.btn_md_convert._emit()
        yield from wait(lambda: not f.busy and '第' in card.note.Label)
        positions = js("""return [...document.querySelectorAll('main .content > p')].slice(1).map(p=>{
          const left=p.closest('.content').getBoundingClientRect().left;
          const factor=p.getBoundingClientRect().width/p.offsetWidth;
          const range=document.createRange();
          range.selectNodeContents(p);
          const rects=[...range.getClientRects()];
          const first=rects[0];
          const second=rects.find(r=>r.top>=first.bottom+1);
          return [first,second].map(r=>r ? Math.round((r.left-left)/factor) : null);
        })""")
        print("Numbered paragraph first/second line offsets (px)",positions,flush=True)
        assert positions == [[32,0]]*3, positions
        assert js("""const ns=[...document.querySelectorAll("main .content math mn")];
            return ns.length===6 && ns.every(e=>getComputedStyle(e).fontStyle==="normal" &&
              getComputedStyle(e).fontFamily.includes("Times New Roman"));""")
        assert copies[-1][0].count("<m:oMath>")==3
        assert copies[-1][0].count('font-style:normal;">94.6</span>')==3
        assert copies[-1][0].count('font-style:italic;">x</span>')==3
        print("PASS upright Times New Roman numbers, CF_HTML native math",flush=True)
        assert f.txt_md.GetValue()==numbered
        assert copies[-1][0].count('text-indent:2em')==4 and '<ol' not in copies[-1][0]
        f.txt_md.SetValue(RADAR)
        card.btn_link._emit()
        yield from wait(ready)
        assert js("""const cells=[...document.querySelectorAll("main.editing table:not(.md2word-equation) :is(th,td)")];
            return cells.length===40 && cells.every(c=>getComputedStyle(c).textAlign==="center"
              && getComputedStyle(c).verticalAlign==="middle");""")
        js("""document.querySelector(".mdw-2 math").dispatchEvent(new MouseEvent("dblclick",{bubbles:true}));
            return true""")
        yield from wait(lambda: f.txt_md._formula_line == 4)
        assert js("""return document.querySelector(".formula-title").textContent.includes("(3.1)")
            && document.querySelector(".source-lines").childElementCount===1""")
        js(r"""const t=document.querySelector("textarea");
            t.value="$$\nx_1=1\n$$";t.setSelectionRange(8,8);
            t.dispatchEvent(new Event("input"));return true""")
        yield from wait(lambda: f.txt_md._formula_line == 5)
        yield from wait(lambda: js('return document.querySelector(".source-lines .current")?.innerText==="6"'))
        assert f.txt_md.MarkerGet(5) & 2
        js("""const t=document.querySelector("textarea");t.setRangeText("+1",8,8,"end");
            t.dispatchEvent(new Event("input"));return true""")
        yield from wait(lambda: "x_1=1+1" in f.txt_md.GetValue())
        assert f.txt_md.MarkerGet(5) & 2
        js("""const t=document.querySelector("textarea");t.setSelectionRange(0,0);
            t.dispatchEvent(new Event("keyup"));return true""")
        yield from wait(lambda: f.txt_md._formula_line == 4)
        js('document.querySelector(".edit-actions button").click();return true')
        yield from wait(ready)
        assert f.txt_md.GetValue() == RADAR and f.txt_md._formula_line is None
        from test_thesis import DOPPLER
        from zipfile import ZipFile
        f.txt_md.SetValue(DOPPLER)
        yield from wait(ready)
        generation, version = card.generation, f._version
        def open_number(i):
            return js("""const n=document.querySelectorAll("td.editable-number")[%d];
                n.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}));
                const t=document.querySelector(".number-input");
                return !document.querySelector("textarea") && document.activeElement===t && t.value;""" % i)
        def submit_number(value, key="Enter"):
            js("""const t=document.querySelector(".number-input");t.value=%s;
                t.dispatchEvent(new KeyboardEvent("keydown",{key:%s}));return true;""" %
                (json.dumps(value), json.dumps(key)))
        def number_list():
            return js('return Array.from(document.querySelectorAll("td.editable-number"),n=>n.textContent.trim())')
        assert open_number(1) == "2.2"
        submit_number("1")
        yield from wait(lambda: js('return !!document.querySelector(".number-hint.invalid")'))
        assert not f._number_overrides
        submit_number("2.5")
        yield from wait(lambda: js('return !document.querySelector(".number-input")'))
        assert number_list() == ["(2.4)", "(2.5)", "(2.6)", "(3.1)"]
        assert js('return document.querySelector(".mdw-1").innerText.includes("由式 (2.5) 得到径向速度。原始记录 (2.2)")')
        assert open_number(2) == "2.6"
        submit_number("8.8", "Escape")
        assert number_list()[2] == "(2.6)"
        assert (card.generation, f._version) == (generation, version)
        assert f.txt_md.GetValue() == DOPPLER
        js("""document.querySelector(".mdw-3 math").dispatchEvent(new MouseEvent("dblclick",{bubbles:true}));
            return true""")
        assert js(r"""const t=document.querySelector("textarea");return !t.value.includes("\\tag")
            && t.value.includes("\\label") && document.querySelector(".formula-title").innerText.includes("(2.5)")""")
        js('document.querySelector(".edit-actions button:last-child").click();return true')
        yield from wait(ready)
        assert number_list() == ["(2.4)", "(2.5)", "(2.6)", "(3.1)"]
        assert open_number(0) == "2.4"
        js("""document.querySelector(".number-input").value="7.3";
            document.body.dispatchEvent(new PointerEvent("pointerdown",{bubbles:true}));return true""")
        yield from wait(lambda: js('return !document.querySelector(".number-input")'))
        assert number_list() == ["(7.3)", "(7.4)", "(7.5)", "(3.1)"]
        assert f.txt_md.GetValue() == DOPPLER
        f.btn_md_convert._emit()
        yield from wait(lambda:not f.busy)
        html,plain = copies[-1]
        assert html.count("(7.4)") == 2 and "(7.3)" in plain and "(7.5)" in plain
        assert "mdw-number" not in html and r"\tag" not in html
        assert f.txt_md.GetValue() == DOPPLER
        card.btn_export._emit()
        yield from wait(lambda:not f.busy)
        with ZipFile(dst) as z:
            xml = z.read("word/document.xml").decode()
            assert xml.count("(7.4)") == 2 and "(7.3)" in xml and "(7.5)" in xml
            assert "mdw-number" not in xml and r"\tag" not in xml
        assert f._number_overrides and not f._common_pandoc_opts(from_input=False).equations.overrides
        f.on_md_clear(None)
        assert not f._number_overrides
        print("PASS independent number editing, continuous sequence, no reload, unchanged source, CF_HTML and DOCX",flush=True)
        f.layout = DEFAULT
        print("PASS table centering, numbering controls, source line tracking and cancel",flush=True)
        f.btn_batch._emit()
        f.chk_to_source.SetValue(False)
        f.chk_keep_struct.SetValue(False)
        f.chk_overwrite.SetValue(True)
        f.txt_outdir.SetValue(temp.name)
        for folder in ("A", "B"):
            src = Path(temp.name)/folder/"report.md"
            src.parent.mkdir()
            src.write_text("# 数据\n\n![试验图](plot.png)", encoding="utf8")
            if folder == "A":
                (src.parent/"plot.png").write_bytes((Path(__file__).parent/"logo/logo.png").read_bytes())
            assert f._add_entry(str(src), folder)
            assert not f._add_entry(str(src), folder)
        f.btn_convert._emit()
        yield from wait(lambda: not f.busy and not f._preview_running)
        assert f._failed_jobs == [str(src)] and f.btn_retry.IsEnabled(), f.log_ctrl.GetValue()
        first = Path(f.last_outputs[0])
        stamp = first.stat().st_mtime_ns
        (src.parent/"plot.png").write_bytes((Path(__file__).parent/"logo/logo.png").read_bytes())
        f.btn_retry._emit()
        yield from wait(lambda: not f.busy and not f._preview_running)
        assert [Path(p).name for p in f.last_outputs] == ["report.docx", "report (2).docx"], f.log_ctrl.GetValue()
        assert not f._failed_jobs and first.stat().st_mtime_ns == stamp
        yield from wait(lambda: '第' in card.note.Label)
        assert js('return document.querySelector("main img")?.naturalWidth > 0')
        print("PASS duplicate output, missing image, retry, original unchanged, DOCX preview", flush=True)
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
    wx.CallLater(90000,app.ExitMainLoop)
    app.MainLoop()
    wx.TheClipboard = system_clipboard
    temp.cleanup()
    return int(failed[0])

if __name__=='__main__':
    sys.exit(run())
