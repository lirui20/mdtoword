"""排版设置对话框。仅按下应用时才更新主窗口。"""
import wx
from thesis import (PRESETS, SOURCES, OPTIONS, LIMITS, NUMBERS, CHAPTERS, Layout,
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


class FontSizeChoice(wx.Choice):
    """常用字号直接选名称，旧版非标准字号原样保留。"""

    def __init__(self, parent):
        super().__init__(parent, choices=[*FONT_SIZES, "其他字号…"])
        self.Bind(wx.EVT_CHOICE, self._choose)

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
        self.presets = wx.Choice(self, choices=list(PRESETS))
        top.Add(self.presets, 1, wx.ALIGN_CENTER_VERTICAL)
        self.source = wx.Button(self, label="查看校方规范")
        top.Add(self.source, 0, wx.LEFT, 10)
        root.Add(top, 0, wx.EXPAND | wx.ALL, 16)
        self.book = wx.Notebook(self)
        self.fields = {}
        for title, items in TABS:
            tab = wx.ScrolledWindow(self.book, style=wx.VSCROLL | wx.BORDER_NONE)
            tab.SetScrollRate(0, 12)
            tab.SetBackgroundColour("WHITE")
            box = wx.BoxSizer(wx.VERTICAL)
            if title == "公式和引用":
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
                    control = wx.Choice(tab, choices=list(choices))
                elif key in LIMITS:
                    lo, hi, step = LIMITS[key]
                    control = wx.SpinCtrlDouble(tab, min=lo, max=hi, inc=step)
                    control.SetDigits(0 if step == 1 else 3 if key in ("left", "right") else 2 if step < .1 else 1)
                else:
                    control = wx.CheckBox(tab, label="启用")
                self.fields[key] = control
                grid.Add(control, 0, wx.EXPAND)
            box.Add(grid, 0, wx.EXPAND | wx.ALL, 18)
            if title == "公式和引用":
                self.example = wx.StaticText(tab, label="")
                self.example.SetForegroundColour("#1855B1")
                self.example.SetFont(self.GetFont().Bold())
                box.Add(self.example, 0, wx.LEFT | wx.BOTTOM, 18)
                for key, _ in items:
                    widget = self.fields[key]
                    widget.Bind(wx.EVT_CHOICE if key in OPTIONS else wx.EVT_TEXT, self._number_preview)
            if title == "图片和题注":
                box.Add(wx.StaticText(tab, label="粘贴 Markdown 时的图片目录（相对路径）"), 0, wx.LEFT, 18)
                picker = wx.DirPickerCtrl(tab, style=wx.DIRP_USE_TEXTCTRL | wx.DIRP_DIR_MUST_EXIST)
                self.fields["resource"] = picker
                box.Add(picker, 0, wx.EXPAND | wx.ALL, 18)
            note = wx.StaticText(tab, label=HELP[title])
            note.SetForegroundColour("#37567D")
            note.Wrap(self.FromDIP(580))
            box.Add(note, 0, wx.LEFT | wx.RIGHT | wx.BOTTOM, 18)
            tab.SetSizer(box)
            self.book.AddPage(tab, title)
        root.Add(self.book, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, 16)
        self.hint = wx.StaticText(self, label="外部 DOCX 参考样式优先。")
        self.hint.SetForegroundColour("#445E81")
        root.Add(self.hint, 0, wx.ALL, 16)
        actions = wx.BoxSizer(wx.HORIZONTAL)
        restore = wx.Button(self, label="恢复此预设")
        restore.Bind(wx.EVT_BUTTON, self._choose)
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
        self.CentreOnParent()
        self.presets.Bind(wx.EVT_CHOICE, self._choose)
        self.source.Bind(wx.EVT_BUTTON, lambda e: wx.LaunchDefaultBrowser(SOURCES[self.presets.Selection]))
        self.set_layout(layout)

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
            layout = self.result()
            prefix = layout.equation_prefix(3)
            sample = "      ".join(f"({prefix}{layout.start+i})" for i in range(3))
            desc = "第 3 章示例" if by_chapter and not custom else "编号示例"
            self.example.SetLabel(f"{desc}      {sample}")
        else:
            self.example.SetLabel("关闭自动编号，保留手动编号和带引用标签的公式编号")
        self.example.GetParent().Layout()

    def _choose(self, event):
        folder = self.fields["resource"].GetPath()
        self.set_layout(PRESETS[self.presets.GetStringSelection()])
        self.fields["resource"].SetPath(folder)

    def set_layout(self, value):
        self._setting = True
        self.auto.SetValue(value.numbering != NUMBERS[0])
        self.presets.SetStringSelection(value.preset)
        self.source.Enable(bool(SOURCES[self.presets.Selection]))
        self.hint.SetLabel("2019 手册预设采用居中章标题、三线表和按章编号。外部 DOCX 参考样式优先。"
                           if value.handbook else "英文和数字的字体同时用于标题和正文。外部 DOCX 参考样式优先。")
        for name, widget in self.fields.items():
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
        self._number_preview()

    def result(self):
        values = {}
        for name, widget in self.fields.items():
            if name in OPTIONS:
                values[name] = widget.GetStringSelection()
            elif name == "resource":
                values[name] = widget.GetPath()
            elif name in LIMITS and LIMITS[name][2] == 1:
                values[name] = int(widget.GetValue())
            else:
                values[name] = widget.GetValue()
        if not self.auto.GetValue():
            values["numbering"] = NUMBERS[0]
        return Layout(preset=self.presets.GetStringSelection(), **values)
