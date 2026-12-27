"""主窗口的排版、插入和双向编辑操作。"""
from pathlib import Path
import re
import json
import time
import live_math
import tempfile
import threading
import wx

from layout_dialog import LayoutDialog
from thesis import load_layout, save_layout, prepare, LABEL, CAPLABEL, EquationPlan
import linked_edit
from preview import preview_page


class WorkspaceTools:
    def init_tools(self):
        self.layout = load_layout()
        self._layout_dialog = None
        self._number_overrides = {}
        self._equations = EquationPlan()
        self._version = 0
        self._link_source = None
        self._finishing_edit = False
        self._linked = False
        self._patching = False
        self._rendering = False
        self._waiting = False
        self._scroll = 0
        self._math_session = self._math_key = None
        self._math_timer = wx.Timer(self)
        self.Bind(wx.EVT_TIMER, self._check_math_session, self._math_timer)
        self._refresh_timer = wx.Timer(self)
        self.Bind(wx.EVT_TIMER, self._start_refresh, self._refresh_timer)

    def on_layout(self, _event):
        dlg = self._layout_dialog
        if not dlg:
            self._layout_dialog = dlg = LayoutDialog(self, self.layout)
        elif dlg.IsModal():
            return
        else:
            dlg.reset(self.layout)
        if dlg.ShowModal() != wx.ID_OK:
            return
        layout = dlg.result()
        try:
            save_layout(layout, dlg.drafts)
        except OSError as exc:
            wx.MessageBox(str(exc), "排版设置保存失败", wx.ICON_ERROR, self)
            return
        if layout == self.layout:
            self.notice.notify("排版设置已保存")
            return
        if any(getattr(layout, k) != getattr(self.layout, k)
               for k in ("numbering", "start", "chapter_mode", "chapter", "separator")):
            self._number_overrides.clear()
        self.layout = layout
        self._discard_word_preview()
        self._preview_input = None
        self.preview.btn_word.Disable()
        self.btn_layout.SetToolTip(layout.preset)
        self.notice.notify("排版设置已保存")
        if self.txt_md.GetLength() and self.preview.files.GetSelection() == wx.NOT_FOUND and self._batch_copy_text is None:
            self.queue_refresh(60)

    def on_inspect(self, _event):
        text = self.txt_md.GetValue()
        if not text.strip():
            self.notice.notify("请先输入 Markdown", ok=False)
            return
        _, issues = prepare(text, self.layout, equations=EquationPlan(self._number_overrides))
        if not issues:
            self.notice.notify("未发现编号、引用或定界符问题")
            return
        with wx.SingleChoiceDialog(self, "选中问题可跳转到对应的 Markdown 行。",
                                   f"公式和引用检查 · {len(issues)} 项", issues) as dlg:
            if dlg.ShowModal() == wx.ID_OK:
                line = int(re.search(r"\d+", dlg.GetStringSelection())[0]) - 1
                self.txt_md.GotoLine(line)
                self.txt_md.SetSelection(self.txt_md.PositionFromLine(line),
                                         self.txt_md.GetLineEndPosition(line))
                self.txt_md.SetFocus()

    def on_insert(self, _event):
        with wx.Menu() as menu:
            for kind in ("独立公式", "表格与表题", "图片与图题", "交叉引用"):
                item = menu.Append(wx.ID_ANY, kind)
                menu.Bind(wx.EVT_MENU, lambda e, kind=kind: self.insert_item(kind), item)
            self.PopupMenu(menu)

    def insert_item(self, kind):
        text = self.txt_md.GetValue()
        if kind == "交叉引用":
            names = list(dict.fromkeys(LABEL.findall(text) + CAPLABEL.findall(text)))
            if not names:
                self.notice.notify("请先插入带标签的公式、图片或表格", ok=False)
                return
            with wx.SingleChoiceDialog(self, "选择要引用的标签", kind, names) as dlg:
                if dlg.ShowModal() != wx.ID_OK:
                    return
                key = dlg.GetStringSelection()
            insert = (r"\eqref" if key.startswith("eq:") else r"\ref") + "{" + key + "}"
        else:
            prefix = {"独立公式":"eq", "表格与表题":"tbl", "图片与图题":"fig"}[kind]
            n = 1
            while f"{prefix}:{n}" in text:
                n += 1
            key = f"{prefix}:{n}"
            if prefix == "eq":
                insert = r"$$E=mc^2\label{" + key + "}$$"
            elif prefix == "tbl":
                insert = "| 参数 | 数值 |\n| --- | ---: |\n| 转速 | 1450 |\n\n: 参数表 {#" + key + "}"
            else:
                with wx.FileDialog(self, "选择图片", wildcard="图片|*.png;*.jpg;*.jpeg;*.webp;*.gif;*.bmp",
                                   style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST) as dlg:
                    if dlg.ShowModal() != wx.ID_OK:
                        return
                    path = Path(dlg.GetPath())
                title = re.sub(r"[\[\]]", "", path.stem)
                insert = f"![{title}](<{path.as_posix()}>){{#{key}}}"
            insert = "\n\n" + insert + "\n\n"
        self.txt_md.ReplaceSelection(insert)
        self.txt_md.SetFocus()

    def _close_math_session(self):
        if self._math_session:
            self._math_timer.Stop()
            self._math_session.close()
            self._math_session = self._math_key = None

    def _check_math_session(self, event):
        session = self._math_session
        if not session:
            return
        now = time.monotonic()
        started = session.started
        if started is not None and now - started > 2:
            self._math_result(session, self._math_key, "", "预览超时，继续修改可重试")
        elif started is None and now - session.last_input > 15:
            self._close_math_session()

    def _preview_formula(self, msg, index):
        text, seq, caret = msg.get("text"), msg.get("seq"), msg.get("caret")
        if not (isinstance(text, str) and len(text) <= live_math.MAX_BLOCK
                and isinstance(seq, int) and isinstance(caret, int) and 0 <= caret <= len(text)):
            return
        if self._math_session is None:
            self._math_session = live_math.MathSession(
                self.pandoc, lambda *args: wx.CallAfter(self._math_result, *args))
            self._math_timer.Start(500)
        self._math_key = (self._version, index, seq)
        self._math_session.submit(self._math_key, text, caret)

    def _math_result(self, session, key, markup, error):
        if not self or session is not self._math_session:
            return
        if error and error != live_math.INCOMPLETE:
            key = self._math_key
            self._close_math_session()
        elif key != self._math_key:
            return
        if self._linked and key[0] == self._version:
            args = json.dumps([*key, markup, error])
            self.preview.view.RunScriptAsync("window.showLiveMath?.(..." + args + ")")

    def _stop_refresh(self):
        self._close_math_session()
        self.txt_md.mark_formula_line()
        self._version += 1
        self._link_source = None
        self._finishing_edit = False
        self._refresh_timer.Stop()
        self._waiting = False

    def set_linked(self, active):
        self._linked = active
        self._stop_refresh()
        self.preview.btn_link.SetLabel("退出编辑" if active else "双向编辑")
        self.preview.btn_link.SetPrimary(active)
        self._scroll = 0

    def on_link(self, event):
        if self.busy:
            return
        if self.preview.files.GetCount() or self._batch_copy_text is not None:
            self.notice.notify("批量结果只读，请先在左侧输入 Markdown", ok=False)
            return
        self.set_linked(not self._linked)
        self._discard_word_preview()
        self.queue_refresh(20)

    def queue_refresh(self, delay=480):
        self._stop_refresh()
        self._preview_input = None
        self.preview.btn_word.Disable()
        if not self.txt_md.GetLength():
            self.preview.reset()
            self.preview.status.SetLabel("请在左侧输入 Markdown" if self._linked else "")
            return
        if self._linked and self.txt_md.GetLength() > 180000:
            delay = max(delay, 1000)
        self.preview.status.SetLabel("正在同步…" if self._linked else "正在排版…")
        self._refresh_timer.StartOnce(delay)

    def _start_refresh(self, event=None):
        if self._rendering:
            self._waiting = True
            return
        if self.busy:
            return
        try:
            opts = self._common_pandoc_opts(linked=self._linked)
        except (OSError, ValueError) as exc:
            self.preview.status.SetLabel(str(exc))
            return
        self._rendering = True
        threading.Thread(target=self._render_background, args=(
            self._version, self.txt_md.GetValue(), self._linked, opts, self.preview.basic), daemon=True).start()

    def _render_background(self, version, text, edit, opts, basic):
        spans = []
        page = error = None
        try:
            spans = linked_edit.blocks(text) if edit else []
            with tempfile.TemporaryDirectory(prefix="mdw_link_") as tmp:
                src = Path(tmp) / "edit.md"
                src.write_text(linked_edit.wrapped(text, spans) if edit else text, encoding="utf8")
                markup = self._run_pandoc_html(str(src), opts)
                page = preview_page(markup, basic, opts.layout)
                if edit:
                    if spans and 'class="mdw-' not in page:
                        raise ValueError("请使用支持 fenced_divs 的 Markdown 输入格式进行双向编辑")
                    page = linked_edit.interactive(page, text, spans, version, bool(opts.equations.series))
        except Exception as exc:
            error = str(exc)
        wx.CallAfter(self._finish_refresh, version, text, spans, page, error, opts.equations)

    def _finish_refresh(self, version, text, spans, page, error, equations):
        if not self:
            return
        self._rendering = False
        if self._waiting:
            self._waiting = False
            self._start_refresh()
            return
        if version != self._version or self.busy:
            return
        if error:
            self.preview.status.SetLabel(error.splitlines()[0] if error.strip() else "预览失败，请检查转换日志")
            self.preview.status.SetToolTip(error)
            # 提交的局部源码无法排版时，原 WebView 和此块的左右边界依然有效。
            # 若左侧另有改动，上面的版本检查会先丢弃过时结果。
            if self._linked and self._finishing_edit:
                self._finishing_edit = False
                self._link_source = text
                self.preview.view.RunScriptAsync(f"window.resumeBlockEdit?.({version})")
            self.log(error)
            return
        self._finishing_edit = False
        self.preview.status.UnsetToolTip()
        self._preview_input = text
        self._link_source = text
        self._spans = spans
        self._equations = equations
        self._number_overrides = dict(equations.overrides)
        hint = "双击公式或编号可分别修改" if equations.series else "双击内容即可修改"
        self.preview.display(page, hint if self._linked else "已更新排版")
        if self._linked:
            self.preview.note.SetLabel("连续编辑")
            self.preview.btn_word.Disable()

    def _edit_number(self, msg):
        # 编辑页与当前文档同版本。仅更新编号和引用，不写左侧、不重跑 Pandoc。
        current, value = msg.get("current"), msg.get("value")
        if not all(isinstance(x, str) and len(x) <= 32 for x in (current, value)):
            return
        change, error = None, ""
        try:
            change = self._equations.renumber(current, value)
        except ValueError as exc:
            error = str(exc)
        else:
            self._number_overrides = dict(self._equations.overrides)
            self._discard_word_preview()
            self.preview.status.SetLabel("编号和引用已更新")
        args = json.dumps([self._version, change, error])
        self.preview.view.RunScriptAsync("window.finishNumberEdit?.(..." + args + ")")

    def on_edit_message(self, msg):
        if not self._linked or self.busy or self._version != msg.get("version"):
            return
        if msg["type"] == "edit-ready":
            self.preview.view.RunScriptAsync(f"window.scrollTo(0,{self._scroll})")
            return
        index = msg.get("index")
        if not isinstance(index, int) or not 0 <= index < len(self._spans):
            return
        if msg["type"] == "edit-number":
            if self._link_source is not None and self._link_source == self.txt_md.GetValue():
                self._edit_number(msg)
            return
        if msg["type"] == "edit-line":
            line = msg.get("line")
            if isinstance(line, int) and 1 <= line <= self.txt_md.GetLineCount():
                self.txt_md.mark_formula_line(line - 1)
            return
        if msg["type"] == "math-preview":
            self._preview_formula(msg, index)
            return
        value = msg.get("text")
        if not isinstance(value, str) or self._link_source is None:
            return
        if self.txt_md.GetValue() != self._link_source:
            self.queue_refresh()
            return
        a, b = self._spans[index]
        old = self._link_source[a:b]
        if "\r\n" in old:
            value = value.replace("\r\n", "\n").replace("\n", "\r\n")
        if old != value:
            self._patching = True
            try:
                start = len(self._link_source[:a].encode())
                self.txt_md.SetTargetStart(start)
                self.txt_md.SetTargetEnd(start + len(old.encode()))
                self.txt_md.ReplaceTarget(value)
                self._link_source = self._link_source[:a] + value + self._link_source[b:]
                self._spans[index] = (a, a + len(value))
                # ReplaceTarget 会清除多行公式内部的标记，光标仍在原行时也要恢复。
                line = self.txt_md._formula_line
                if line is None:
                    self.txt_md.ScrollRange(start, start + len(value.encode()))
                elif line < self.txt_md.GetLineCount():
                    self.txt_md.mark_formula_line(line)
                self._preview_input = None
                self.preview.status.SetLabel("已同步到左侧")
                self._update_export_button()
            finally:
                self._patching = False
        if msg.get("done"):
            self._scroll = max(0, int(msg.get("scroll", 0)))
            self.queue_refresh(40)
            self._finishing_edit = True
