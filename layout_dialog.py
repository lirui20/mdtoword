"""排版设置对话框。仅按下应用时才更新主窗口。"""
from dataclasses import replace
import wx
import wx.adv
from thesis import (PRESETS, load_layout, OPTIONS, LIMITS, NUMBERS, CHAPTERS,
                    FONT_FIELDS, FONT_RANGE, FONT_SIZES)

TABS = (
    ("正文和标题", (
        ("font", "中文字体"), ("latin", "英文和数字"), ("size", "正文字号"), ("indent", "首行缩进 / 字符"),
        ("body_align", "正文对齐"), ("after", "段后 / 磅"),
        ("line", "行距 / 磅"), ("fixed", "固定行距"),
        ("heading", "标题字体"), ("h1", "一级标题字号"), ("h2", "二级标题字号"), ("h3", "三级标题字号"),
        ("chapter_break", "章节另起一页"))),
    ("表格格式", (
        ("table", "表格样式"), ("cell", "表格字号"),
        ("cell_font", "中文字体"), ("cell_latin", "英文和数字"),
        ("header_align", "表头对齐"), ("header_style", "表头字形"),
        ("cell_align", "内容对齐"), ("cell_style", "内容字形"),
        ("cell_vertical", "垂直对齐"))),
    ("公式和引用", (
        ("numbering", "编号方式"), ("start", "起始序号"),
        ("chapter_mode", "章节来源"), ("chapter", "章节号"),
        ("separator", "分隔符"))),
    ("页边距", (
        ("left", "左边距 / 厘米"), ("right", "右边距 / 厘米"), ("top", "上边距 / 厘米"), ("bottom", "下边距 / 厘米"),
        ("gutter", "左侧装订 / 厘米"))),
    ("图片和题注", (
        ("align", "图片对齐"), ("image", "最大宽度 / %"), ("caption", "题注字号"),
        ("bold", "题注加粗"), ("figures", "图表自动编号"), ("caption_chapters", "图表按章编号"))),
)

HELP = {
    "正文和标题": "字号与 Word 的中文字号一致。关闭固定行距后，按最小行距排版。",
    "表格格式": "表头和内容默认水平、垂直居中。选择「跟随 Markdown」可保留各列的对齐标记。表格设置不影响独立公式和公式编号。",
    "公式和引用": (
        "双向编辑时可双击右侧编号，整章或全文会保持连续。关闭自动编号后恢复原文手写编号。"
        "自动识别「# 第3章」或「# 第三章」。自定义章节号跨标题连续。\n"
        r"在公式里加 \label{eq:T}，正文用 \eqref{eq:T} 引用。图表和引用也可以通过「插入」菜单添加。"),
    "页边距": "页面使用 A4 纸。左侧装订线会占用正文宽度。",
    "图片和题注": "表格上方可单独写「表 1 参数设置」，也可在表格下方空一行写「: 参数设置」自动编号。表题在表上方，图题在图下方。图片最大宽度按正文宽度计算。",
}


class LayoutChoice(wx.adv.OwnerDrawnComboBox):
    """列表由 wx 一次管理，避免 Windows 为每个选项反复计算下拉框尺寸。"""

    def __init__(self, parent, choices):
        super().__init__(parent, choices=choices, style=wx.CB_READONLY)


class FontSizeChoice(LayoutChoice):
    """常用字号直接选名称，旧版非标准字号原样保留。"""

    def __init__(self, parent):
        super().__init__(parent, choices=[*FONT_SIZES, "其他字号…"])
        self.Bind(wx.EVT_COMBOBOX, self._choose)

    def SetValue(self, points):
        self._points = points
        label = next((name for name, size in FONT_SIZES.items() if size == points), None)
        custom = self.FindString("自定义")
        if custom != wx.NOT_FOUND:
            self.Delete(custom)
        if label is None:
            label = "自定义"
            self.Insert(label, len(FONT_SIZES))
        self.SetStringSelection(label)

    def GetValue(self):
        return FONT_SIZES.get(self.GetStringSelection(), self._points)

    def _choose(self, event):
        if event.GetString() != "其他字号…":
            self.SetValue(self.GetValue())
            return
        with wx.Dialog(self, title="自定义字号") as dialog:
            lo, hi, step = FONT_RANGE
            field = wx.SpinCtrlDouble(dialog, min=lo, max=hi, initial=self._points, inc=step)
            field.SetDigits(1)
            box = wx.BoxSizer(wx.VERTICAL)
            box.Add(wx.StaticText(dialog, label="字号（磅）"), 0, wx.ALL, 12)
            box.Add(field, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 12)
            box.Add(dialog.CreateButtonSizer(wx.OK | wx.CANCEL), 0, wx.ALL, 12)
            dialog.SetSizerAndFit(box)
            dialog.CentreOnParent()
            accepted = dialog.ShowModal() == wx.ID_OK
            self.SetValue(round(field.GetValue() * 2) / 2 if accepted else self._points)


class LayoutDialog(wx.Dialog):
    def __init__(self, parent, layout):
        super().__init__(parent, title="排版设置", style=wx.DEFAULT_DIALOG_STYLE | wx.RESIZE_BORDER)
        self.SetFont(parent.GetFont())
        self.SetBackgroundColour("#F1F6FD")
        root = wx.BoxSizer(wx.VERTICAL)
        top = wx.BoxSizer(wx.HORIZONTAL)
        top.Add(wx.StaticText(self, label="排版预设"), 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 12)
        self.presets = LayoutChoice(self, choices=list(PRESETS))
        self.presets.Bind(wx.EVT_COMBOBOX, self._choose)
        self.drafts = {}
        top.Add(self.presets, 1, wx.ALIGN_CENTER_VERTICAL)
        root.Add(top, 0, wx.EXPAND | wx.ALL, 16)
        self.book = wx.Notebook(self, style=wx.NB_TOP | wx.NB_NOPAGETHEME | wx.CLIP_CHILDREN)
        self.fields = {}
        for title, _ in TABS:
            tab = wx.ScrolledWindow(self.book, style=wx.VSCROLL | wx.BORDER_NONE | wx.CLIP_CHILDREN)
            tab.SetScrollRate(0, 12)
            tab.SetBackgroundColour("WHITE")
            self.book.AddPage(tab, title)
        self.book.Bind(wx.EVT_LEFT_DOWN, self._tab_pressed)
        self.book.Bind(wx.EVT_NOTEBOOK_PAGE_CHANGING, self._changing)
        self.book.Bind(wx.EVT_NOTEBOOK_PAGE_CHANGED, self._changed)
        self._pages = set()
        self._builders = {}
        self.Bind(wx.EVT_IDLE, self._prepare_tabs)
        root.Add(self.book, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, 16)
        self.hint = wx.StaticText(self, label="Word 粘贴请选择「保留源格式」。如需同时应用页边距，请直接导出 Word。")
        self.hint.SetForegroundColour("#445E81")
        root.Add(self.hint, 0, wx.ALL, 16)
        actions = wx.BoxSizer(wx.HORIZONTAL)
        restore = wx.Button(self, label="恢复此预设")
        restore.Bind(wx.EVT_BUTTON, self._restore)
        actions.Add(restore)
        actions.AddStretchSpacer()
        actions.Add(wx.Button(self, wx.ID_CANCEL, label="取消"))
        apply = wx.Button(self, wx.ID_OK, label="应用并保存")
        apply.SetDefault()
        actions.Add(apply, 0, wx.LEFT, 10)
        root.Add(actions, 0, wx.EXPAND | wx.BOTTOM | wx.LEFT | wx.RIGHT, 16)
        self.SetSizer(root)
        self.SetSize(self.FromDIP((700, 570)))
        self.SetMinSize(self.FromDIP((665, 390)))
        self.reset(layout)

    def reset(self, layout):
        """复用窗口时只恢复已应用的值，不保留取消的草稿。"""
        self.drafts.clear()
        self.book.ChangeSelection(0)
        for index in self._pages:
            self.book.GetPage(index).Scroll(0, 0)
        self.set_layout(layout)
        self.CentreOnParent()

    def _prepare_tabs(self, event):
        """首屏显示后，在界面线程空闲时分步准备隐藏页。每次只做一个控件。"""
        event.Skip()
        if not self.IsShown() or len(self._pages) == len(TABS):
            return
        for index in (1, 4, 2, 3):
            if index not in self._pages:
                self._advance_page(index)
                event.RequestMore()
                break

    def _tab_pressed(self, event):
        # Windows 的原生标签若先清空旧页再通知切换，会短暂露白。
        # 在系统处理鼠标消息前备好目标页面，键盘切页仍走下面的事件。
        index, _ = self.book.HitTest(event.GetPosition())
        if 0 <= index < len(TABS):
            self._ensure_page(index)
        event.Skip()

    def _changing(self, event):
        # 此时旧页仍在屏幕上，优先完成用户选中的页，再让系统切换。
        index = event.GetSelection()
        if 0 <= index < len(TABS):
            self._ensure_page(index)
        event.Skip()

    def _changed(self, event):
        # 某些原生切页事件在 CHANGING 阶段尚未给出目标页索引。
        index = event.GetSelection()
        if 0 <= index < len(TABS):
            self._ensure_page(index)
            self.book.GetPage(index).Update()
        event.Skip()

    def _ensure_page(self, index):
        while index not in self._pages:
            self._advance_page(index)

    def _advance_page(self, index):
        if index not in self._builders:
            self._builders[index] = self._build_page(self.book.GetPage(index), *TABS[index])
        if next(self._builders[index], None) is None:
            del self._builders[index]
            self._pages.add(index)
            if len(self._pages) == len(TABS):
                self.Unbind(wx.EVT_IDLE, handler=self._prepare_tabs)

    def _build_page(self, tab, title, items):
        # 半成品不参与保存或切换预设。最后一步统一装入最新参数。
        fields = {}
        box = wx.BoxSizer(wx.VERTICAL)
        if title == "公式和引用":
            self._formula_keys = [key for key, _ in items]
            self.auto = wx.CheckBox(tab, label="公式自动编号")
            self.auto.Bind(wx.EVT_CHECKBOX, self._number_preview)
            box.Add(self.auto, 0, wx.TOP | wx.LEFT, 18)
        grid = wx.FlexGridSizer(cols=4, hgap=12, vgap=14)
        for col in (1, 3):
            grid.AddGrowableCol(col)
        for key, text in items:
            grid.Add(wx.StaticText(tab, label=text), 0, wx.ALIGN_CENTER_VERTICAL)
            if key in FONT_FIELDS:
                control = FontSizeChoice(tab)
            elif key in OPTIONS:
                choices = NUMBERS[1:] if key == "numbering" else OPTIONS[key]
                control = LayoutChoice(tab, choices=list(choices))
            elif key in LIMITS:
                lo, hi, step = LIMITS[key]
                control = wx.SpinCtrlDouble(tab, min=lo, max=hi, inc=step)
                control.SetDigits(0 if step == 1 else 3 if key in ("left", "right") else 2 if step < .1 else 1)
            else:
                control = wx.CheckBox(tab, label="启用")
            fields[key] = control
            grid.Add(control, 0, wx.EXPAND)
            yield True
        box.Add(grid, 0, wx.EXPAND | wx.ALL, 18)
        if title == "公式和引用":
            self.example = wx.StaticText(tab, label="")
            self.example.SetForegroundColour("#1855B1")
            self.example.SetFont(self.GetFont().Bold())
            box.Add(self.example, 0, wx.LEFT | wx.BOTTOM, 18)
            for key, _ in items:
                widget = fields[key]
                widget.Bind(wx.EVT_COMBOBOX if key in OPTIONS else wx.EVT_TEXT, self._number_preview)
        if title == "图片和题注":
            box.Add(wx.StaticText(tab, label="粘贴 Markdown 时的图片目录（相对路径）"), 0, wx.LEFT, 18)
            picker = wx.DirPickerCtrl(tab, style=wx.DIRP_USE_TEXTCTRL | wx.DIRP_DIR_MUST_EXIST)
            fields["resource"] = picker
            box.Add(picker, 0, wx.EXPAND | wx.ALL, 18)
            yield True
        note = wx.StaticText(tab, label=HELP[title])
        note.SetForegroundColour("#37567D")
        note.Wrap(self.FromDIP(580))
        box.Add(note, 0, wx.LEFT | wx.RIGHT | wx.BOTTOM, 18)
        tab.SetSizer(box)
        self.fields.update(fields)
        self._populate(fields)
        tab.Layout()
        tab.FitInside()

    def _number_preview(self, event=None):
        if event:
            event.Skip()
        if getattr(self, "_setting", True):
            return
        active = self.auto.GetValue()
        by_chapter = active and self.fields["numbering"].GetStringSelection() == NUMBERS[2]
        custom = self.fields["chapter_mode"].GetStringSelection() == CHAPTERS[1]
        for name in ("numbering", "start"):
            self.fields[name].Enable(active)
        for name in ("chapter_mode", "separator"):
            self.fields[name].Enable(by_chapter)
        self.fields["chapter"].Enable(by_chapter and custom)
        if active:
            layout = replace(self._value, **self._values(self._formula_keys))
            prefix = layout.equation_prefix(3)
            sample = "      ".join(f"({prefix}{layout.start+i})" for i in range(3))
            desc = "第 3 章示例" if by_chapter and not custom else "编号示例"
            self.example.SetLabel(f"{desc}      {sample}")
        else:
            self.example.SetLabel("关闭自动编号，保留手动编号和带引用标签的公式编号")
        self.example.GetParent().Layout()

    def _choose(self, event):
        self.drafts[self._active] = self.result()
        name = self.presets.GetStringSelection()
        self._switch(self.drafts.get(name) or load_layout(name))

    def _restore(self, event):
        self._switch(PRESETS[self._active])

    def _switch(self, layout):
        folder = self.fields["resource"].GetPath() if "resource" in self.fields else self._value.resource
        self.set_layout(replace(layout, resource=folder))

    def set_layout(self, value):
        self._value = value
        self._active = value.preset
        self.presets.SetStringSelection(value.preset)
        if self._pages:
            self._populate(self.fields)
        else:
            self._ensure_page(0)

    def _populate(self, keys):
        self._setting = True
        value = self._value
        if "numbering" in keys:
            self.auto.SetValue(value.numbering != NUMBERS[0])
        for name in keys:
            widget = self.fields[name]
            val = getattr(value, name)
            if name == "numbering" and val == NUMBERS[0]:
                val = NUMBERS[2]
            if name == "resource":
                widget.SetPath(val)
            elif name in OPTIONS:
                widget.SetStringSelection(val)
            else:
                widget.SetValue(val)
        self._setting = False
        if "numbering" in keys:
            self._number_preview()

    def _values(self, keys):
        values = {}
        for name in keys:
            widget = self.fields[name]
            if name in OPTIONS:
                values[name] = widget.GetStringSelection()
            elif name == "resource":
                values[name] = widget.GetPath()
            elif name in LIMITS and LIMITS[name][2] == 1:
                values[name] = int(widget.GetValue())
            else:
                values[name] = widget.GetValue()
        if "numbering" in keys and not self.auto.GetValue():
            values["numbering"] = NUMBERS[0]
        return values

    def result(self):
        # 尚未打开的标签页沿用该预设的值，不能被通用默认值覆盖。
        return replace(self._value, **self._values(self.fields))
