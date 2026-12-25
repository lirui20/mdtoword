#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
md2word.py —— 图形化将 Markdown 批量转换为 Word (.docx) 文档

依赖：
    - Python 3.x
    - wxPython  (pip install wxPython)
    - pandoc    (源码运行时需要；打包版已内置)

运行：
    python md2word.py

说明：
    转换后端使用 pandoc 命令行，因此在调用 pandoc 时本程序不占用界面线程，
    批量转换过程中窗口不会卡死。所有文件默认输出为同名 .docx。

    公式：pandoc 会把 LaTeX 数学（$...$、$$...$$、\(...\)、\[...\]）转换成
    Word 原生公式（OMML，可在 Word 里直接编辑）。
    注意：pandoc 的 texmath 不支持 LaTeX 的 \tag{}（会删掉编号，甚至导致整条
    公式转换失败）。因此本程序内置一个 Lua 过滤器，把带 \tag{X} 的块级公式转成
    无边框三列表格（公式居中、编号 (X) 右对齐），版式接近正式报告。

    复制：左侧粘贴框“转换并复制”与右侧“复制内容”会把结果写入剪贴板，粘贴到
    Word/WPS 时为原生可编辑公式，而不再是纯文本。做法是把结果作为带 MathML 的
    HTML 写入剪贴板，由 Word/WPS 在粘贴时把 MathML 转成原生公式，无需安装 Word。
"""

import html
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import wx
import wx.dataview
import wx.html
import wx.html2

from preview import HEADING_SIZES, clipboard_html, preview_page

# --------------------------------------------------------------------------- #
# 常量
# --------------------------------------------------------------------------- #
APP_TITLE = "Markdown → Word 批量转换器"
MD_EXTS = (".md", ".markdown", ".mdown", ".mkd", ".mkdn", ".mdwn", ".mdtxt", ".mdtext")


# --------------------------------------------------------------------------- #
# 视觉主题：冷灰白 + 墨蓝点缀
#
# 设计原则：低饱和中性底色、克制的细边框、统一的字阶与留白。
# 不使用渐变、霓虹或高饱和强调色，保持安静、耐看的工具气质。
# --------------------------------------------------------------------------- #
class T:
    """集中管理配色、圆角与内边距，便于整体微调。"""

    BG          = wx.Colour(0xEC, 0xEE, 0xF1)   # 窗口底色（冷灰）
    SURFACE     = wx.Colour(0xFF, 0xFF, 0xFF)   # 卡片
    SURFACE_ALT = wx.Colour(0xF5, 0xF6, 0xF8)   # 次级填充
    TRACK       = wx.Colour(0xE3, 0xE7, 0xEC)   # 进度轨道
    BORDER      = wx.Colour(0xDB, 0xDF, 0xE4)   # 细边框
    BORDER_HI   = wx.Colour(0xC2, 0xC9, 0xD1)   # 悬停边框
    TEXT        = wx.Colour(0x1F, 0x26, 0x2E)   # 主文字
    TEXT_MUTED  = wx.Colour(0x6B, 0x77, 0x85)   # 次要文字
    ACCENT      = wx.Colour(0x2E, 0x4A, 0x62)   # 墨蓝
    ACCENT_HI   = wx.Colour(0x25, 0x3C, 0x52)   # 墨蓝·悬停
    ACCENT_LO   = wx.Colour(0x1B, 0x2F, 0x44)   # 墨蓝·按下
    ACCENT_SOFT = wx.Colour(0xE8, 0xED, 0xF2)   # 墨蓝·浅底
    DISABLED    = wx.Colour(0xB3, 0xBC, 0xC5)   # 禁用
    FOCUS       = wx.Colour(0x54, 0x74, 0x93)   # 焦点描边

    OK   = wx.Colour(0x2F, 0x6B, 0x4F)          # 成功（墨绿）
    ERR  = wx.Colour(0xA3, 0x3A, 0x3A)          # 失败（暗红）
    SKIP = wx.Colour(0x8A, 0x6A, 0x2F)          # 跳过（赭石）

    ROW_ALT     = wx.Colour(0xF7, 0xF8, 0xFA)   # 列表交替行
    RADIUS_CARD = 6
    RADIUS_CTRL = 5
    PAD         = 14                            # 卡片内边距


COL_STATUS_OK = T.OK
COL_STATUS_ERR = T.ERR
COL_STATUS_SKIP = T.SKIP

_FACE_UI = None
_FACE_MONO = None


def _pick_face(names, default):
    """在系统已安装字体中挑选第一个可用的。"""
    try:
        available = set(wx.FontEnumerator.GetFacenames())
    except Exception:
        return default
    for name in names:
        if name in available:
            return name
    return default


def ui_font(pt=9.5, bold=False):
    """界面字体：优先微软雅黑 UI，跨平台依次回退。"""
    global _FACE_UI
    if _FACE_UI is None:
        _FACE_UI = _pick_face(
            ["Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC",
             "Noto Sans CJK SC", "Source Han Sans SC", "Segoe UI"],
            "Segoe UI")
    info = wx.FontInfo(pt).FaceName(_FACE_UI).Family(wx.FONTFAMILY_SWISS)
    if bold:
        info = info.Bold()
    return wx.Font(info)


def mono_font(pt=9.5):
    """等宽字体：用于 Markdown 输入框与日志。"""
    global _FACE_MONO
    if _FACE_MONO is None:
        _FACE_MONO = _pick_face(
            ["Cascadia Mono", "Cascadia Code", "Consolas", "JetBrains Mono",
             "Menlo", "DejaVu Sans Mono", "Courier New"],
            "Courier New")
    return wx.Font(wx.FontInfo(pt).FaceName(_FACE_MONO)
                   .Family(wx.FONTFAMILY_TELETYPE))


# --------------------------------------------------------------------------- #
# 自绘控件：wxPython 原生控件在 Windows 上外观陈旧且难以着色，这里用轻量的
# 自绘实现换取统一、克制的观感。
# --------------------------------------------------------------------------- #
class FlatButton(wx.Control):
    """扁平按钮。kind="primary" 为实心墨蓝，kind="secondary" 为白底细边框。"""

    def __init__(self, parent, label="", kind="secondary", size=(-1, 32)):
        super().__init__(parent, style=wx.BORDER_NONE)
        self._label = label
        self._kind = kind
        self._hover = False
        self._pressed = False
        self._focused = False
        self._min_height = size[1] if size and size[1] > 0 else 32
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.SetFont(ui_font(9.5))
        self.SetMinSize((-1, self._min_height))
        self.SetCursor(wx.Cursor(wx.CURSOR_HAND))
        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_ERASE_BACKGROUND, lambda _e: None)
        self.Bind(wx.EVT_ENTER_WINDOW, self._on_enter)
        self.Bind(wx.EVT_LEAVE_WINDOW, self._on_leave)
        self.Bind(wx.EVT_LEFT_DOWN, self._on_down)
        self.Bind(wx.EVT_LEFT_UP, self._on_up)
        self.Bind(wx.EVT_KEY_DOWN, self._on_key)
        self.Bind(wx.EVT_SET_FOCUS, self._on_focus)
        self.Bind(wx.EVT_KILL_FOCUS, self._on_blur)

    def DoGetBestSize(self):
        """按文字宽度自适应，左右各留 17px 内边距。"""
        try:
            tw, _th = self.GetTextExtent(self._label)
        except Exception:
            tw = 80
        return wx.Size(max(tw + 34, 64), self._min_height)

    # -- 外观 --
    def _palette(self):
        """返回 (底色, 文字色, 边框色)。边框为 None 表示不描边。"""
        if not self.IsEnabled():
            if self._kind == "primary":
                return T.DISABLED, T.SURFACE, None
            return T.SURFACE_ALT, T.DISABLED, T.BORDER
        if self._kind == "primary":
            if self._pressed:
                bg = T.ACCENT_LO
            elif self._hover:
                bg = T.ACCENT_HI
            else:
                bg = T.ACCENT
            return bg, T.SURFACE, None
        if self._pressed:
            bg = T.ACCENT_SOFT
        elif self._hover:
            bg = T.SURFACE_ALT
        else:
            bg = T.SURFACE
        border = T.FOCUS if self._focused else (T.BORDER_HI if self._hover else T.BORDER)
        return bg, T.TEXT, border

    def _on_paint(self, _evt):
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        w, h = self.GetClientSize()
        bg, fg, border = self._palette()
        dc.SetBrush(wx.Brush(bg))
        dc.SetPen(wx.Pen(border, 1) if border else wx.TRANSPARENT_PEN)
        dc.DrawRoundedRectangle(0, 0, max(w - 1, 1), max(h - 1, 1), T.RADIUS_CTRL)
        dc.SetFont(self.GetFont())
        dc.SetTextForeground(fg)
        dc.DrawLabel(self._label, wx.Rect(0, 0, w, h), wx.ALIGN_CENTER)

    def _repaint(self):
        self.Refresh(False)

    # -- 交互 --
    def _on_enter(self, evt):
        self._hover = True
        self._repaint()
        evt.Skip()

    def _on_leave(self, evt):
        self._hover = False
        self._pressed = False
        self._repaint()
        evt.Skip()

    def _on_down(self, _evt):
        if not self.IsEnabled():
            return
        self._pressed = True
        if self.CanAcceptFocus():
            self.SetFocus()
        self._repaint()

    def _on_up(self, _evt):
        pressed = self._pressed
        self._pressed = False
        self._repaint()
        if pressed and self.IsEnabled():
            if self.GetClientRect().Contains(self.ScreenToClient(wx.GetMousePosition())):
                self._emit()

    def _on_key(self, evt):
        if evt.GetKeyCode() in (wx.WXK_SPACE, wx.WXK_RETURN, wx.WXK_NUMPAD_ENTER):
            if self.IsEnabled():
                self._emit()
        else:
            evt.Skip()

    def _on_focus(self, evt):
        self._focused = True
        self._repaint()
        evt.Skip()

    def _on_blur(self, evt):
        self._focused = False
        self._repaint()
        evt.Skip()

    def _emit(self):
        evt = wx.CommandEvent(wx.wxEVT_BUTTON, self.GetId())
        evt.SetEventObject(self)
        self.GetEventHandler().ProcessEvent(evt)

    # -- 兼容 wx.Button 接口 --
    def SetLabel(self, label):
        self._label = label
        self.InvalidateBestSize()
        self._repaint()

    def GetLabel(self):
        return self._label

    def SetPrimary(self, primary):
        self._kind = "primary" if primary else "secondary"
        self._repaint()

    def Enable(self, enable=True):
        result = super().Enable(enable)
        self._repaint()
        return result


class Card(wx.Panel):
    """白色圆角面板，用作内容分组容器。"""

    def __init__(self, parent, radius=T.RADIUS_CARD):
        super().__init__(parent, style=wx.BORDER_NONE)
        self._radius = radius
        self.SetBackgroundColour(T.SURFACE)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_ERASE_BACKGROUND, lambda _e: None)

    def _on_paint(self, _evt):
        if not self or self.IsBeingDeleted():
            return
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        w, h = self.GetClientSize()
        dc.SetBrush(wx.Brush(T.SURFACE))
        dc.SetPen(wx.Pen(T.BORDER, 1))
        dc.DrawRoundedRectangle(0, 0, max(w - 1, 1), max(h - 1, 1), self._radius)


class TextField(wx.Panel):
    """细边框输入容器，内部为无边框 TextCtrl（焦点时边框转为墨蓝）。"""

    def __init__(self, parent, multiline=False, readonly=False, mono=False,
                 hint=None):
        super().__init__(parent, style=wx.BORDER_NONE)
        self._focused = False
        self.SetBackgroundColour(T.SURFACE)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)

        style = wx.BORDER_NONE
        if multiline:
            style |= wx.TE_MULTILINE | wx.TE_RICH2 | wx.HSCROLL
        if readonly:
            style |= wx.TE_READONLY

        self.text = wx.TextCtrl(self, style=style)
        self.text.SetBackgroundColour(T.SURFACE)
        self.text.SetForegroundColour(T.TEXT)
        self.text.SetFont(mono_font(9.5) if mono else ui_font(9.5))
        if hint:
            self.text.SetHint(hint)
        self.text.Bind(wx.EVT_SET_FOCUS, self._on_focus)
        self.text.Bind(wx.EVT_KILL_FOCUS, self._on_blur)

        inner = wx.BoxSizer(wx.HORIZONTAL)
        inner.Add(self.text, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, 8)
        box = wx.BoxSizer(wx.VERTICAL)
        box.Add(inner, 1, wx.EXPAND | wx.TOP | wx.BOTTOM, 4)

        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_ERASE_BACKGROUND, lambda _e: None)
        self.SetSizer(box)
        if not multiline:
            self.SetMinSize((-1, 32))

    def _on_focus(self, evt):
        self._focused = True
        self.Refresh(False)
        evt.Skip()

    def _on_blur(self, evt):
        self._focused = False
        self.Refresh(False)
        evt.Skip()

    def _on_paint(self, _evt):
        if not self or self.IsBeingDeleted():
            return
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        w, h = self.GetClientSize()
        dc.SetBrush(wx.Brush(T.SURFACE))
        dc.SetPen(wx.Pen(T.FOCUS if self._focused else T.BORDER, 1))
        dc.DrawRoundedRectangle(0, 0, max(w - 1, 1), max(h - 1, 1), T.RADIUS_CTRL)


class ProgressBar(wx.Control):
    """细圆角进度条（高 6px），接口与 wx.Gauge 的常用子集一致。"""

    def __init__(self, parent, size=(-1, 6)):
        super().__init__(parent, size=size, style=wx.BORDER_NONE)
        self._range = 100
        self._value = 0
        self._height = size[1] if size and size[1] > 0 else 6
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.SetMinSize((-1, self._height))
        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_ERASE_BACKGROUND, lambda _e: None)

    def SetRange(self, value):
        self._range = max(int(value), 1)
        if self._value > self._range:
            self._value = self._range
        self.Refresh(False)

    def GetRange(self):
        return self._range

    def SetValue(self, value):
        self._value = max(0, min(int(value), self._range))
        self.Refresh(False)

    def GetValue(self):
        return self._value

    def _on_paint(self, _evt):
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        w, h = self.GetClientSize()
        radius = h / 2.0
        dc.SetPen(wx.TRANSPARENT_PEN)
        dc.SetBrush(wx.Brush(T.TRACK))
        dc.DrawRoundedRectangle(0, 0, w, h, radius)
        filled = int(round(w * (self._value / float(self._range))))
        if filled > 0:
            dc.SetBrush(wx.Brush(T.ACCENT))
            dc.DrawRoundedRectangle(0, 0, max(filled, h), h, radius)

# 在 Markdown 解析后只移除分隔线，避免误删表格语法、标题下划线或代码。
LUA_NO_RULES = r"""
function HorizontalRule()
  return {}
end
"""

# 公式转换开启时，额外处理独立公式和 \tag 编号。
LUA_EQNO = LUA_NO_RULES + r"""
local TEMPLATE = "|  |  |  |\n|:--|:-:|--:|\n|  |  |  |\n"

local function build_numbered(math, tag)
  math.text = math.text:gsub("\\tag%s*{[^}]*}", ""):gsub("^%s+", ""):gsub("%s+$", "")
  local tbl = pandoc.read(TEMPLATE, "markdown").blocks[1]
  local row = tbl.bodies[1].body[1]
  row.cells[1].contents = {}
  row.cells[2].contents = { pandoc.Plain({ math }) }
  row.cells[3].contents = { pandoc.Plain({ pandoc.Str("(" .. tag .. ")") }) }
  tbl.colspecs = {
    { pandoc.AlignLeft,   0.08 },
    { pandoc.AlignCenter, 0.84 },
    { pandoc.AlignRight,  0.08 },
  }
  tbl.attr = pandoc.Attr("", { "md2word-equation" })
  return tbl
end

local function trim_inline_whitespace(inlines)
  while #inlines > 0 and
        (inlines[1].t == "Space" or inlines[1].t == "SoftBreak" or
         inlines[1].t == "LineBreak") do
    table.remove(inlines, 1)
  end
  while #inlines > 0 and
        (inlines[#inlines].t == "Space" or inlines[#inlines].t == "SoftBreak" or
         inlines[#inlines].t == "LineBreak") do
    table.remove(inlines)
  end
end

local function normalize_math_text(text)
  -- 兼容 AI/富文本编辑器常见的重复数学定界：$\(...\)$、$$\[...\]$$。
  -- Pandoc 已经根据外层 $ 生成 Math 节点，内层定界符必须去掉。
  local inner = text:match("^%s*\\%((.-)\\%)%s*$")
  if not inner then
    inner = text:match("^%s*\\%[(.-)\\%]%s*$")
  end
  if inner then
    text = inner
  end

  -- Markdown 转义有时会被带进公式，例如 \sum\_{i=1}^n；在数学环境中
  -- “下划线 + 花括号”应当是下标，而不是字面下划线。
  text = text:gsub("\\_(%b{})", "_%1")
  return text
end

function Math(el)
  local normalized = normalize_math_text(el.text)
  if normalized ~= el.text then
    el.text = normalized
    return el
  end
  return nil
end

-- Word 不会为段落内的 MathML 自动建立独立段落。普通段落和紧凑
-- 列表项（Plain）都要拆开，行内数学仍留在原来的文字中。
local function split_display_math(el)
  local blocks = {}
  local pending = {}
  local found = false

  local function flush_pending()
    trim_inline_whitespace(pending)
    if #pending > 0 then
      table.insert(blocks, pandoc.Para(pending))
    end
    pending = {}
  end

  for _, inline in ipairs(el.content) do
    if inline.t == "Math" and inline.mathtype == "DisplayMath" then
      flush_pending()
      found = true
      local tag = inline.text:match("\\tag%s*{([^}]*)}")
      if tag then
        table.insert(blocks, build_numbered(inline, tag))
      else
        table.insert(blocks, pandoc.Para({inline}))
      end
    else
      table.insert(pending, inline)
    end
  end

  if found then
    flush_pending()
    return blocks
  end
  return nil
end

Para = split_display_math
Plain = split_display_math

function CodeBlock(el)
  -- 常见 AI/编辑器会用 ```math ... ``` 表示公式，但 Pandoc 默认把它当
  -- 代码块。将 class=math 的围栏代码块显式提升为 DisplayMath。
  local is_math = false
  for _, class in ipairs(el.classes) do
    if class == "math" then
      is_math = true
      break
    end
  end
  if not is_math then
    return nil
  end

  local text = normalize_math_text(el.text):gsub("^%s+", ""):gsub("%s+$", "")
  local math = pandoc.Math("DisplayMath", text)
  local tag = text:match("\\tag%s*{([^}]*)}")
  if tag then
    return build_numbered(math, tag)
  end
  return pandoc.Para({ math })
end
"""


def resource_path(rel):
    """返回随程序分发的资源文件的绝对路径。

    源码运行时相对本脚本所在目录；PyInstaller 打包后相对解包目录
    （sys._MEIPASS），这样同一份代码在两种方式下都能找到图标资源。
    """
    base = getattr(sys, "_MEIPASS", None)
    if base:
        return os.path.join(base, rel)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), rel)


def find_pandoc():
    """优先使用打包内置的 pandoc，再查找系统安装。"""
    bundled = resource_path(os.path.join("pandoc", "pandoc.exe"))
    if os.path.isfile(bundled):
        return bundled
    p = shutil.which("pandoc")
    if p:
        return p
    candidates = []
    if sys.platform.startswith("win"):
        local = os.environ.get("LOCALAPPDATA", "")
        candidates = [
            os.path.join(local, "Pandoc", "pandoc.exe") if local else "",
            r"C:\Program Files\Pandoc\pandoc.exe",
            r"C:\Program Files (x86)\Pandoc\pandoc.exe",
        ]
    else:
        candidates = [
            "/usr/local/bin/pandoc",
            "/usr/bin/pandoc",
            "/opt/homebrew/bin/pandoc",
            "/snap/bin/pandoc",
        ]
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


_AI_LABEL = re.compile(
    r"^( {0,3})(\*\*|\\\*\\\*)[ \t\u3000]*([^*\\\r\n]{1,40}?[：:])[ \t\u3000]*\2")
_FENCE = re.compile(r"^ {0,3}(`{3,}|~{3,})")


_INLINE_TOKENS = re.compile(
    r"(?P<code>`+).*?(?P=code)|(?P<dollar>\${1,2})(?:\\.|[^$\\])+(?P=dollar)"
    r"|\\\(.*?\\\)|\\\[.*?\\\]|(?P<bullet>(?<=\s)[*•](?=\s+\S))")


def _split_ai_bullets(line):
    """还原千问将多项合到同一行的列表，跳过公式、代码、表格和普通乘法。"""
    if (" * " not in line and " • " not in line) or "|" in line:
        return line
    cuts = [m.start() for m in _INLINE_TOKENS.finditer(line) if m.group("bullet")]
    if not cuts:
        return line
    prefix = line[:cuts[0]].rstrip()
    if not prefix:
        return line
    first = line[cuts[0]+1:].lstrip()
    # 单个星号只有后接明确的粗体标签时才当项目符号。
    if not (first.startswith("**") or line[cuts[0]] == "•" or
            (len(cuts) >= 2 and (prefix.endswith(("：", ":", "。", "**", "$$"))
                                 or prefix.startswith(("* ", "- "))))):
        return line
    cuts.append(len(line))
    items = ["* " + line[a+1:b].strip() for a, b in zip(cuts, cuts[1:])]
    return "\n".join([prefix, *items])


def _normalize_ai_markdown(text):
    """修复千问等网页复制时紧邻加粗段落的分隔线，保留 YAML 和代码。"""
    lines = text.split("\n")
    fence = None
    math_end = None
    for i, line in enumerate(lines):
        if fence:
            if fence.fullmatch(line):
                fence = None
            continue
        if math_end:
            if math_end in line:
                math_end = None
            continue
        if line.count("$$") % 2 or (r"\[" in line and r"\]" not in line):
            math_end = "$$" if line.count("$$") % 2 else r"\]"
            continue
        opening = _FENCE.match(line)
        if opening:
            marker = opening[1]
            fence = re.compile(r" {0,3}" + marker[0] + r"{%d,}\s*" % len(marker))
            continue
        if line.startswith(("    ", "\t")):
            continue
        line = re.sub(r"^( {0,3})[•●]\s+", r"\1* ", line)
        lines[i] = line = _split_ai_bullets(line)
        if not line.lstrip(" ").startswith(("**", r"\*\*")):
            continue

        # 只修复段首标签，例如「\*\* 提示：\*\*」，不全局取消 Markdown 转义。
        lines[i] = _AI_LABEL.sub(r"\1**\3**", line)
        before = i - 1
        while before >= 0 and not lines[before].strip():
            before -= 1
        if before < 0 or lines[before].strip() != "---":
            continue
        # 分隔线后没有空行会触发 YAML 解析；上下两条线紧贴文字还会
        # 被当成单列表格或二级标题。保留分隔线，在正文一侧补空行。
        if before == i - 1:
            lines[i] = "\n" + lines[i]
        end = i + 1
        while end < len(lines) and lines[end].strip():
            if _FENCE.match(lines[end]):
                break
            if lines[end].strip() == "---":
                lines[end] = "\n---"
                break
            end += 1
    return "\n".join(lines)


def _run_markdown_conversion(cmd, timeout=None):
    """粘贴、复制和批量导出共用输入处理；仅在确有修正时用 stdin 传入副本。"""
    fmt = cmd[cmd.index("-f") + 1] if "-f" in cmd else "markdown"
    source = None
    if re.match(r"^markdown(?:[+-]|$)", fmt):
        raw = Path(cmd[1]).read_bytes()
        if b"*" in raw or "•".encode() in raw or "●".encode() in raw:
            text = raw.decode("utf-8-sig").replace("\r\n", "\n")
            cleaned = _normalize_ai_markdown(text)
            if cleaned != text:
                source = cleaned
                cmd = [cmd[0], "-", *cmd[2:]]
                if "-f" not in cmd:
                    cmd += ["-f", "markdown"]
    return subprocess.run(cmd, input=source, capture_output=True, text=True, timeout=timeout,
                          encoding="utf-8", errors="replace",
                          creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


# --------------------------------------------------------------------------- #
# 富文本剪贴板辅助：生成 Windows “HTML Format”(CF_HTML)，让 Word/WPS 粘贴时
# 把 MathML 转成原生可编辑公式。
# --------------------------------------------------------------------------- #
def _build_cf_html(html_doc):
    """把一段完整 HTML 文档封装成 CF_HTML 字节串（Windows 'HTML Format'）。"""
    marker_s = "<!--StartFragment-->"
    marker_e = "<!--EndFragment-->"

    doc = html_doc
    m = re.search(r"<body[^>]*>", doc, flags=re.I)
    if m:
        doc = doc[:m.end()] + marker_s + doc[m.end():]
    else:
        doc = marker_s + doc
    if re.search(r"</body>", doc, flags=re.I):
        doc = re.sub(r"</body>", marker_e + "</body>", doc, count=1, flags=re.I)
    else:
        doc = doc + marker_e

    header_fmt = ("Version:0.9\r\n"
                  "StartHTML:{:010d}\r\n"
                  "EndHTML:{:010d}\r\n"
                  "StartFragment:{:010d}\r\n"
                  "EndFragment:{:010d}\r\n")
    header_len = len(header_fmt.format(0, 0, 0, 0).encode("utf-8"))

    doc_bytes = doc.encode("utf-8")
    start_html = doc_bytes.find(b"<html")
    if start_html < 0:
        start_html = 0
    start_frag = doc_bytes.find(marker_s.encode("utf-8")) + len(marker_s)
    end_frag = doc_bytes.find(marker_e.encode("utf-8"))
    header = header_fmt.format(
        header_len + start_html,
        header_len + len(doc_bytes),
        header_len + start_frag,
        header_len + end_frag,
    )
    return header.encode("utf-8") + doc_bytes


def _html_to_text(html_doc):
    """把 HTML 粗略转成纯文本，作为剪贴板兜底格式。"""
    s = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", "", html_doc)
    s = re.sub(r"(?is)<br\s*/?>", "\n", s)
    s = re.sub(r"(?is)</(p|div|h[1-6]|li|tr|table|blockquote|section)>", "\n", s)
    s = re.sub(r"(?is)<[^>]+>", "", s)
    s = html.unescape(s)
    s = re.sub(r"[ \t]+\n", "\n", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def _merge_html_docs(docs):
    """把多份 pandoc HTML 文档合并成一份（复用第一份的样式）。"""
    if not docs:
        return ""
    if len(docs) == 1:
        return docs[0]
    m = re.search(r"(?is)<style[^>]*>.*?</style>", docs[0])
    style = m.group(0) if m else ""
    parts = []
    for d in docs:
        mb = re.search(r"(?is)<body[^>]*>(.*?)</body>", d)
        parts.append(mb.group(1) if mb else d)
    return ('<!DOCTYPE html><html><head><meta charset="utf-8">' + style
            + "</head><body>" + "\n".join(parts) + "</body></html>")


def _normalize_equation_tables_html(html_doc):
    """固定富文本中公式编号表的宽度、边距及水平/垂直对齐。"""
    table_re = re.compile(
        r'(?is)<table(?P<attrs>[^>]*\bclass="[^"]*\bmd2word-equation\b[^"]*"[^>]*)>'
        r'(?P<body>.*?)</table>')

    def fix_table(match):
        attrs = match.group("attrs")
        body = match.group("body")
        style_match = re.search(r'(?is)\bstyle="([^"]*)"', attrs)
        forced = ("width:100%;table-layout:fixed;border-collapse:collapse;"
                  "margin-left:0;margin-right:0")
        if style_match:
            old = re.sub(
                r'(?i)(?:width|table-layout|border-collapse|margin-left|margin-right)'
                r'\s*:[^;]+;?', "", style_match.group(1)).rstrip("; ")
            style = (old + ";" if old else "") + forced
            attrs = (attrs[:style_match.start()] + 'style="' + style + '"'
                     + attrs[style_match.end():])
        else:
            attrs += ' style="' + forced + '"'

        cells = list(re.finditer(r'(?is)<td(?P<attrs>[^>]*)>', body))
        aligns = ("left", "center", "right")
        for i, cell in reversed(list(enumerate(cells[:3]))):
            cell_attrs = cell.group("attrs")
            css = "padding:0;vertical-align:middle;text-align:%s" % aligns[i]
            sm = re.search(r'(?is)\bstyle="([^"]*)"', cell_attrs)
            if sm:
                old = re.sub(r'(?i)(?:padding|vertical-align|text-align)\s*:[^;]+;?',
                             "", sm.group(1)).rstrip("; ")
                new_style = (old + ";" if old else "") + css
                cell_attrs = (cell_attrs[:sm.start()] + 'style="' + new_style + '"'
                              + cell_attrs[sm.end():])
            else:
                cell_attrs += ' style="' + css + '"'
            body = body[:cell.start()] + "<td" + cell_attrs + ">" + body[cell.end():]
        return "<table" + attrs + ">" + body + "</table>"

    return table_re.sub(fix_table, html_doc)


def _preview_docx_styles(raw):
    """只调整 Pandoc 默认样式。用户指定的参考文档保持原样。"""
    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ET.register_namespace("w", ns)
    w = "{%s}" % ns
    root = ET.fromstring(raw)
    styles = {s.get(w + "styleId"): s for s in root.findall(w + "style")}

    def child(node, tag, **attrs):
        item = node.find(w + tag)
        if item is None:
            item = ET.SubElement(node, w + tag)
        for key, value in attrs.items():
            item.set(w + key, str(value))
        return item

    def font(style, latin, chinese, size, color, bold=False):
        run = child(style, "rPr")
        run.clear()
        child(run, "rFonts", ascii=latin, hAnsi=latin, eastAsia=chinese)
        if bold:
            child(run, "b")
        child(run, "color", val=color)
        child(run, "sz", val=int(size * 2))

    font(styles["Normal"], "Times New Roman", "宋体", 12, "202B38")
    for name, after in (("BodyText", 160), ("Compact", 40)):
        child(child(styles[name], "pPr"), "spacing", before=0, after=after,
              line=420, lineRule="atLeast")
    for level, size in enumerate(HEADING_SIZES, 1):
        style = styles["Heading%d" % level]
        child(child(style, "pPr"), "spacing", before=240, after=120)
        font(style, "Microsoft YaHei", "微软雅黑", size, "233D57", bold=True)
    table = styles["Table"]
    header = table.find(w + "tblStylePr[@" + w + "type='firstRow']")
    if header is not None:
        header[:] = []
        child(child(header, "rPr"), "b")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _normalize_equation_tables_docx(path, preview_styles=False):
    """强制编号公式表在 Word/WPS 中按正文宽度精确对齐。

    Pandoc 会生成正确的三列比例，但参考文档中的 Table 样式仍可能注入表格
    缩进、单元格边距或顶部对齐。本函数只修改“中间含 OMML、右侧为编号”的
    单行三列表格。直接导出且没有模板时，同时套用预览的文字样式和普通表格边框。
    """
    with zipfile.ZipFile(path, "r") as zin:
        infos = zin.infolist()
        files = {info.filename: zin.read(info.filename) for info in infos}

    name = "word/document.xml"
    raw = files.get(name)
    if not raw:
        return 0
    xml = raw.decode("utf-8")
    changed = 0
    if preview_styles:
        files["word/styles.xml"] = _preview_docx_styles(files["word/styles.xml"])
        borders = "<w:tblBorders>" + "".join(
            '<w:%s w:val="single" w:sz="6" w:color="B8C3CF" />' % edge
            for edge in ("top", "left", "bottom", "right", "insideH", "insideV")
        ) + "</w:tblBorders>"
        # 先给普通表格加边框，编号公式表由下方的 clean_tblpr 移除边框。
        xml = xml.replace("<w:tblLook ", borders + "<w:tblLook ")

    def force_ppr(cell, align):
        def update(match):
            ppr = match.group(0)
            ppr = re.sub(r'<w:jc\b[^>]*/>', "", ppr)
            ppr = re.sub(r'<w:ind\b[^>]*/>', "", ppr)
            ppr = re.sub(r'<w:spacing\b[^>]*/>', "", ppr)
            forced = ('<w:jc w:val="%s" />'
                      '<w:ind w:left="0" w:right="0" w:firstLine="0" />'
                      '<w:spacing w:before="0" w:after="0" />') % align
            return ppr.replace("<w:pPr>", "<w:pPr>" + forced, 1)

        if re.search(r'<w:pPr\s*/>', cell):
            forced = ('<w:pPr><w:jc w:val="%s" />'
                      '<w:ind w:left="0" w:right="0" w:firstLine="0" />'
                      '<w:spacing w:before="0" w:after="0" /></w:pPr>') % align
            return re.sub(r'<w:pPr\s*/>', forced, cell, count=1)
        if "<w:pPr>" in cell:
            return re.sub(r'<w:pPr>.*?</w:pPr>', update, cell,
                          count=1, flags=re.S)
        return cell.replace("<w:p>",
                            '<w:p><w:pPr><w:jc w:val="%s" />'
                            '<w:ind w:left="0" w:right="0" w:firstLine="0" />'
                            '<w:spacing w:before="0" w:after="0" />'
                            '</w:pPr>' % align, 1)

    def force_cell(cell, width, align):
        props = ('<w:tcW w:w="%d" w:type="pct" />'
                 '<w:vAlign w:val="center" />') % width
        if re.search(r'<w:tcPr\s*/>', cell):
            cell = re.sub(r'<w:tcPr\s*/>', '<w:tcPr>' + props + '</w:tcPr>',
                          cell, count=1)
        elif "<w:tcPr>" in cell:
            cell = re.sub(r'<w:tcW\b[^>]*/>|<w:vAlign\b[^>]*/>', "", cell)
            cell = cell.replace("<w:tcPr>", "<w:tcPr>" + props, 1)
        else:
            cell = cell.replace("<w:tc>", "<w:tc><w:tcPr>" + props + "</w:tcPr>", 1)
        return force_ppr(cell, align)

    def fix_table(match):
        nonlocal changed
        table = match.group(0)
        cells = re.findall(r'<w:tc>.*?</w:tc>', table, flags=re.S)
        if (len(cells) != 3 or "<m:oMath" not in cells[1] or
                not re.search(r'<w:t[^>]*>\s*\([^<]+\)\s*</w:t>', cells[2])):
            return table

        tbl_props = (
            '<w:tblW w:w="5000" w:type="pct" />'
            '<w:jc w:val="center" />'
            '<w:tblInd w:w="0" w:type="dxa" />'
            '<w:tblLayout w:type="fixed" />'
            '<w:tblCellMar>'
            '<w:top w:w="0" w:type="dxa" />'
            '<w:left w:w="0" w:type="dxa" />'
            '<w:bottom w:w="0" w:type="dxa" />'
            '<w:right w:w="0" w:type="dxa" />'
            '</w:tblCellMar>')
        def clean_tblpr(tblpr_match):
            inner = tblpr_match.group(0)[9:-10]
            for prop in ("tblW", "jc", "tblInd", "tblLayout", "tblCellMar", "tblBorders"):
                inner = re.sub(
                    r'<w:%s\b[^>]*/>|<w:%s\b[^>]*>.*?</w:%s>' %
                    (prop, prop, prop), "", inner, flags=re.S)
            return '<w:tblPr>' + tbl_props + inner + '</w:tblPr>'

        table = re.sub(r'<w:tblPr>.*?</w:tblPr>', clean_tblpr,
                       table, count=1, flags=re.S)

        old_cells = re.findall(r'<w:tc>.*?</w:tc>', table, flags=re.S)
        new_cells = [
            force_cell(old_cells[0], 400, "left"),
            force_cell(old_cells[1], 4200, "center"),
            force_cell(old_cells[2], 400, "right"),
        ]
        for old, new in zip(old_cells, new_cells):
            table = table.replace(old, new, 1)
        changed += 1
        return table

    xml = re.sub(r'<w:tbl>.*?</w:tbl>', fix_table, xml, flags=re.S)
    if not changed and not preview_styles:
        return 0
    files[name] = xml.encode("utf-8")

    tmp = path + ".layout.tmp"
    try:
        with zipfile.ZipFile(tmp, "w") as zout:
            for info in infos:
                zout.writestr(info, files[info.filename])
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return changed


def _suggest_docx_name(markdown):
    heading = re.search(r"^ {0,3}#{1,6}[ \t]+(.+)$", markdown, re.M)
    title = heading[1].strip(" #*\t\r") if heading else ""
    title = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", title)[:80].rstrip(". ")
    if not title or re.match(r"^(CON|PRN|AUX|NUL|COM\d|LPT\d)(\.|$)", title, re.I):
        title = "转换文档"
    return title + ".docx"


def _export_docx(dst, *, source=None, markdown=None, pandoc=None, opts=()):
    """先在目标目录旁写好完整文档。转换失败或文件被占用时保留原文件。"""
    dst = Path(dst)
    with tempfile.TemporaryDirectory(dir=dst.parent, prefix=".md2word_") as temp:
        output = Path(temp) / "result.docx"
        if source:
            if Path(source).resolve() == dst.resolve():
                if not dst.is_file():
                    raise FileNotFoundError(str(dst))
                return
            shutil.copyfile(source, output)
        else:
            src = Path(temp) / "input.md"
            src.write_text(markdown, encoding="utf-8")
            cmd = [pandoc, str(src), "-o", str(output), "--standalone", *opts]
            proc = _run_markdown_conversion(cmd)
            if proc.returncode or not output.is_file():
                raise RuntimeError(proc.stderr.strip() or "未生成 Word 文件，请检查转换参数。")
            custom = any(arg.split("=", 1)[0] == "--reference-doc" for arg in opts)
            _normalize_equation_tables_docx(str(output), preview_styles=not custom)
        os.replace(output, dst)


# --------------------------------------------------------------------------- #
# 主窗口
# --------------------------------------------------------------------------- #
class PreviewCard(Card):
    """只展示转换结果，WebView2 不可用时仍可查看基础排版。"""

    def __init__(self, parent):
        super().__init__(parent)
        layout = wx.BoxSizer(wx.VERTICAL)
        bar = wx.BoxSizer(wx.HORIZONTAL)
        self.status = wx.StaticText(self, label="转换结果", style=wx.ST_NO_AUTORESIZE)
        self.status.SetFont(ui_font(9.5, bold=True))
        self.status.SetForegroundColour(T.ACCENT)
        bar.Add(self.status, 1, wx.ALIGN_CENTER_VERTICAL)
        self.files = wx.Choice(self)
        self.files.SetFont(ui_font(9))
        self.files.SetMinSize((160, -1))
        self.files.Hide()
        bar.Add(self.files, 1, wx.ALIGN_CENTER_VERTICAL)
        layout.Add(bar, 0, wx.EXPAND | wx.ALL, T.PAD)

        self.view = None
        self._large_page = None
        edge = wx.html2.WebViewBackendEdge
        if wx.html2.WebView.IsBackendAvailable(edge):
            # 免安装版所在目录可能不可写，WebView2 缓存放到用户目录。
            os.environ.setdefault("WEBVIEW2_USER_DATA_FOLDER", os.path.join(
                os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "md2word", "WebView2"))
            try:
                self.view = wx.html2.WebView.New(self, backend=edge)
            except (RuntimeError, wx.wxAssertionError):
                pass
        self.basic = self.view is None
        if self.basic:
            self.view = wx.html.HtmlWindow(self, style=wx.html.HW_SCROLLBAR_AUTO)
            self.view.SetStandardFonts(11)
        else:
            self.view.EnableContextMenu(False)
            self.view.Bind(wx.html2.EVT_WEBVIEW_NEWWINDOW, lambda event: event.Veto())
            self.view.Bind(wx.html2.EVT_WEBVIEW_NAVIGATING, self._on_navigate)
        layout.Add(self.view, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, T.PAD)
        note = "字体和分页以 Word / WPS 为准。"
        if self.basic:
            note = "基础预览 · 公式以 TeX 显示。 " + note
        footer = wx.StaticText(self, label=note, style=wx.ST_ELLIPSIZE_END)
        footer.SetFont(ui_font(9))
        footer.SetForegroundColour(T.TEXT_MUTED)
        bottom = wx.BoxSizer(wx.HORIZONTAL)
        bottom.Add(footer, 1, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 8)
        self.btn_export = FlatButton(self, "导出 Word", kind="primary", size=(-1, 34))
        self.btn_export.Disable()
        bottom.Add(self.btn_export, 0)
        layout.AddSpacer(10)
        layout.Add(bottom, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, T.PAD)
        layout.AddSpacer(10)
        self.SetSizer(layout)
        self.reset()

    def _on_navigate(self, event):
        url = event.GetURL()
        if (url == "about:blank" or url.startswith("data:text/html") or
                (self._large_page and url == self._large_page.as_uri())):
            event.Skip()
        else:
            event.Veto()

    def display(self, page, status):
        self.status.SetLabel(status)
        if self.basic:
            self.view.SetPage(page)
            self.view.Scroll(0, 0)
        elif len(page.encode("utf-8")) < 1_900_000:
            self.view.SetPage(page, "")
        else:
            # WebView2 的 NavigateToString 有长度上限。
            try:
                if self._large_page is None:
                    self._temp = tempfile.TemporaryDirectory(prefix="md2word_preview_")
                    self._large_page = Path(self._temp.name) / "preview.html"
                self._large_page.write_text(page, encoding="utf-8")
                self.view.LoadURL(self._large_page.as_uri())
            except OSError:
                self.view.SetPage("", "")
                self.status.SetLabel("无法创建长文档预览，请检查临时目录")

    def reset(self):
        self.files.Clear()
        self.files.Hide()
        self.Layout()
        self.display(preview_page(None, self.basic), "转换结果")


class MainFrame(wx.Frame):
    def __init__(self):
        super().__init__(None, title=APP_TITLE, size=(1280, 820))
        self.pandoc = find_pandoc()
        # entries: [{"path": abspath, "rel": 相对子目录(用于保留结构，可为 "")}]
        self.entries = []
        self.busy = False
        self.last_outputs = []   # 本次成功生成的 .docx 路径
        self._dst_by_src = {}    # 源文件 -> 输出文件
        self._preview_request = None
        self._preview_running = False
        self._preview_input = None
        self._batch_copy_text = None
        self._export_dir = ""

        self._apply_icon()
        self._build_ui()
        self.Centre()

        if not self.pandoc:
            self.log("✗ 未找到 pandoc；源码运行请先安装，打包版请重新下载完整程序。",
                     COL_STATUS_ERR)
            wx.MessageBox(
                "未检测到 pandoc，转换功能不可用。\n"
                "若从源码运行，请安装 pandoc 并加入系统 PATH；\n"
                "若使用打包版，请重新下载完整的程序文件。",
                "缺少 pandoc", wx.OK | wx.ICON_ERROR)

    # ------------------------------------------------------------------ UI --
    def _apply_icon(self):
        """设置窗口图标：标题栏（左上角）、任务栏与 Alt+Tab 统一使用 logo。"""
        for rel in ("logo/logo.ico", "logo/logo.png"):
            path = resource_path(rel)
            if not os.path.isfile(path):
                continue
            kind = (wx.BITMAP_TYPE_ICO if path.lower().endswith(".ico")
                    else wx.BITMAP_TYPE_PNG)
            try:
                icon = wx.Icon(path, kind)
            except Exception:
                continue
            if icon.IsOk():
                self.SetIcon(icon)
                return

    def _build_ui(self):
        self.SetBackgroundColour(T.BG)
        panel = wx.Panel(self)
        panel.SetBackgroundColour(T.BG)

        outer = wx.BoxSizer(wx.HORIZONTAL)

        # ==================== 左栏：Markdown 粘贴输入 ====================
        left_card = Card(panel)
        lc = wx.BoxSizer(wx.VERTICAL)
        lc.Add(self._title(left_card, "Markdown 输入"), 0)
        hint = self._muted(
            left_card,
            "可直接导出 Word，或转换后预览并复制。")
        hint.Wrap(420)
        lc.Add(hint, 0, wx.TOP, 4)

        self._md_field = TextField(left_card, multiline=True, mono=True)
        self.txt_md = self._md_field.text
        lc.Add(self._md_field, 1, wx.EXPAND | wx.TOP, 12)

        md_tools = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_md_clear = FlatButton(left_card, "清空")
        self.btn_md_paste = FlatButton(left_card, "粘贴")
        md_tools.Add(self.btn_md_clear, 1, wx.RIGHT, 8)
        md_tools.Add(self.btn_md_paste, 1)
        lc.Add(md_tools, 0, wx.EXPAND | wx.TOP, 12)

        self.btn_md_convert = FlatButton(
            left_card, "转换并复制（含公式）", kind="primary", size=(-1, 34))
        lc.Add(self.btn_md_convert, 0, wx.EXPAND | wx.TOP, 10)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(lc, 1, wx.EXPAND | wx.ALL, T.PAD)
        left_card.SetSizer(wrap)
        outer.Add(left_card, 3, wx.EXPAND | wx.TOP | wx.BOTTOM | wx.LEFT, 12)

        # ==================== 右栏：格式预览 / 文件批量转换 ====================
        column = wx.BoxSizer(wx.VERTICAL)
        tabs = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_preview = FlatButton(panel, "格式预览", kind="primary")
        self.btn_batch = FlatButton(panel, "批量转换与设置")
        tabs.Add(self.btn_preview, 0, wx.RIGHT, 8)
        tabs.Add(self.btn_batch)
        column.Add(tabs, 0, wx.EXPAND | wx.BOTTOM, 10)
        self.pages = wx.Simplebook(panel)
        self.preview = PreviewCard(self.pages)
        self.pages.AddPage(self.preview, "格式预览")
        batch = wx.Panel(self.pages)
        batch.SetBackgroundColour(T.BG)
        right = wx.BoxSizer(wx.VERTICAL)

        # --- 待转换文件 ---
        files_card = Card(batch)
        fc = wx.BoxSizer(wx.VERTICAL)
        fc.Add(self._title(files_card, "待转换文件"), 0)

        bar = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_add_files = FlatButton(files_card, "添加文件…")
        self.btn_add_dir = FlatButton(files_card, "添加文件夹…")
        self.btn_remove = FlatButton(files_card, "移除选中")
        self.btn_clear = FlatButton(files_card, "清空列表")
        self.chk_recursive = self._checkbox(files_card, "递归子文件夹", checked=True)
        bar.Add(self.btn_add_files, 0, wx.RIGHT, 8)
        bar.Add(self.btn_add_dir, 0, wx.RIGHT, 8)
        bar.AddSpacer(20)
        bar.Add(self.btn_remove, 0, wx.RIGHT, 8)
        bar.Add(self.btn_clear, 0)
        bar.AddStretchSpacer(1)
        bar.Add(self.chk_recursive, 0, wx.ALIGN_CENTER_VERTICAL)
        fc.Add(bar, 0, wx.EXPAND | wx.TOP, 12)

        self.list = wx.dataview.DataViewListCtrl(
            files_card, style=wx.dataview.DV_SINGLE | wx.dataview.DV_ROW_LINES)
        self.list.SetBackgroundColour(T.SURFACE)
        self.list.SetFont(ui_font(9.5))
        self.list.AppendTextColumn("文件名", width=210)
        self.list.AppendTextColumn("所在目录", width=380)
        self.list.AppendTextColumn("状态", width=100)
        try:
            self.list.SetAlternateRowColour(T.ROW_ALT)
        except Exception:
            pass
        fc.Add(self.list, 1, wx.EXPAND | wx.TOP, 12)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(fc, 1, wx.EXPAND | wx.ALL, T.PAD)
        files_card.SetSizer(wrap)
        right.Add(files_card, 1, wx.EXPAND)

        # --- 转换选项 ---
        opt_card = Card(batch)
        oc = wx.BoxSizer(wx.VERTICAL)
        oc.Add(self._title(opt_card, "转换选项"), 0)

        grid = wx.FlexGridSizer(cols=3, vgap=10, hgap=10)
        grid.AddGrowableCol(1, 1)

        grid.Add(self._field_label(opt_card, "输出目录"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._out_field = TextField(opt_card, hint="留空时请勾选“输出到源文件所在目录”")
        self.txt_outdir = self._out_field.text
        grid.Add(self._out_field, 1, wx.EXPAND)
        self.btn_outdir = FlatButton(opt_card, "浏览…", size=(78, 32))
        grid.Add(self.btn_outdir, 0)

        grid.Add(self._field_label(opt_card, "输入格式"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._from_field = TextField(
            opt_card, hint="留空 = 自动识别（公式安全，默认按 markdown 处理）")
        self.txt_from = self._from_field.text
        grid.Add(self._from_field, 1, wx.EXPAND)
        grid.Add(self._blank(opt_card), 0)

        grid.Add(self._field_label(opt_card, "参考样式 docx"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._ref_field = TextField(opt_card, hint="可选：用某个 .docx 作为样式模板")
        self.txt_ref = self._ref_field.text
        grid.Add(self._ref_field, 1, wx.EXPAND)
        self.btn_ref = FlatButton(opt_card, "浏览…", size=(78, 32))
        grid.Add(self.btn_ref, 0)

        grid.Add(self._field_label(opt_card, "pandoc 额外参数"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._extra_field = TextField(opt_card, hint="可选：例如 --number-sections")
        self.txt_extra = self._extra_field.text
        grid.Add(self._extra_field, 1, wx.EXPAND)
        grid.Add(self._blank(opt_card), 0)

        oc.Add(grid, 0, wx.EXPAND | wx.TOP, 14)

        self.chk_math = self._checkbox(
            opt_card, "LaTeX 公式 → Word 原生公式（\\tag 编号右对齐）", checked=True)
        oc.Add(self.chk_math, 0, wx.TOP, 16)

        chkrow = wx.BoxSizer(wx.HORIZONTAL)
        self.chk_to_source = self._checkbox(opt_card, "输出到源文件所在目录")
        self.chk_keep_struct = self._checkbox(opt_card, "保留相对目录结构")
        self.chk_overwrite = self._checkbox(opt_card, "覆盖已存在的文件")
        self.chk_toc = self._checkbox(opt_card, "生成目录 (--toc)")
        for c in (self.chk_to_source, self.chk_keep_struct,
                  self.chk_overwrite, self.chk_toc):
            chkrow.Add(c, 0, wx.RIGHT, 22)
        oc.Add(chkrow, 0, wx.TOP, 12)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(oc, 1, wx.EXPAND | wx.ALL, T.PAD)
        opt_card.SetSizer(wrap)
        right.Add(opt_card, 0, wx.EXPAND | wx.TOP, 12)

        # --- 转换动作与日志 ---
        run_card = Card(batch)
        rc = wx.BoxSizer(wx.VERTICAL)

        actions = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_convert = FlatButton(run_card, "开始转换", kind="primary", size=(112, 32))
        self.btn_copy = FlatButton(run_card, "复制内容", size=(96, 32))
        self.btn_open = FlatButton(run_card, "打开输出目录", size=(116, 32))
        self.btn_copy.Enable(False)
        self.btn_open.Enable(False)
        actions.Add(self.btn_convert, 0, wx.RIGHT, 10)
        actions.Add(self.btn_copy, 0, wx.RIGHT, 10)
        actions.Add(self.btn_open, 0, wx.RIGHT, 18)
        self.gauge = ProgressBar(run_card, size=(-1, 6))
        actions.Add(self.gauge, 1, wx.ALIGN_CENTER_VERTICAL)
        rc.Add(actions, 0, wx.EXPAND)

        self._log_field = TextField(run_card, multiline=True, readonly=True, mono=True)
        self.log_ctrl = self._log_field.text
        self._log_field.SetMinSize((-1, 84))
        rc.Add(self._log_field, 0, wx.EXPAND | wx.TOP, 12)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(rc, 1, wx.EXPAND | wx.ALL, T.PAD)
        run_card.SetSizer(wrap)
        right.Add(run_card, 0, wx.EXPAND | wx.TOP, 12)

        batch.SetSizer(right)
        self.pages.AddPage(batch, "批量转换与设置")
        column.Add(self.pages, 1, wx.EXPAND)
        outer.Add(column, 5, wx.EXPAND | wx.ALL, 12)
        panel.SetSizer(outer)

        # --- 事件绑定 ---
        self.btn_preview.Bind(wx.EVT_BUTTON, lambda evt: self._show_page(0))
        self.btn_batch.Bind(wx.EVT_BUTTON, lambda evt: self._show_page(1))
        self.preview.files.Bind(wx.EVT_CHOICE, self._preview_selected_file)
        self.preview.btn_export.Bind(wx.EVT_BUTTON, self.on_export_word)
        self.txt_md.Bind(wx.EVT_TEXT, self._input_changed)
        self.btn_add_files.Bind(wx.EVT_BUTTON, self.on_add_files)
        self.btn_add_dir.Bind(wx.EVT_BUTTON, self.on_add_dir)
        self.btn_remove.Bind(wx.EVT_BUTTON, self.on_remove)
        self.btn_clear.Bind(wx.EVT_BUTTON, self.on_clear)
        self.btn_outdir.Bind(wx.EVT_BUTTON, self.on_pick_outdir)
        self.btn_ref.Bind(wx.EVT_BUTTON, self.on_pick_ref)
        self.btn_convert.Bind(wx.EVT_BUTTON, self.on_convert)
        self.btn_open.Bind(wx.EVT_BUTTON, self.on_open_outdir)
        self.btn_copy.Bind(wx.EVT_BUTTON, self.on_copy_content)
        self.btn_md_convert.Bind(wx.EVT_BUTTON, self.on_md_convert)
        self.btn_md_clear.Bind(wx.EVT_BUTTON, self.on_md_clear)
        self.btn_md_paste.Bind(wx.EVT_BUTTON, self.on_md_paste)
        self.chk_to_source.Bind(wx.EVT_CHECKBOX, self.on_toggle_outdir)
        self.on_toggle_outdir(None)
        self.Bind(wx.EVT_CLOSE, self.on_close)

    # ------------------------------------------------------------ 视图辅助 --
    def _show_page(self, index):
        self.pages.ChangeSelection(index)
        self.btn_preview.SetPrimary(index == 0)
        self.btn_batch.SetPrimary(index == 1)

    def _input_changed(self, evt):
        evt.Skip()
        if not self.busy and (self.preview.files.GetCount() or self._batch_copy_text is not None):
            self._batch_copy_text = None
            self._preview_request = None
            self.preview.reset()
        self._update_export_button()
        if self._preview_input is not None:
            self._preview_request = None
            if self.txt_md.IsEmpty():
                self._preview_input = None
                self.preview.reset()
            else:
                self.preview.status.SetLabel("输入已修改，请重新转换")

    def _preview_selected_file(self, _evt=None):
        index = self.preview.files.GetSelection()
        if index == wx.NOT_FOUND:
            return
        self._preview_input = None
        self._batch_copy_text = None
        self._preview_request = (self.last_outputs[index], index)
        self._update_export_button()
        self.preview.display("", "正在读取 Word 文档…")
        if not self._preview_running:
            self._start_file_preview()

    def _start_file_preview(self):
        # 快速切换时只保留最后一次请求，同时最多运行一个预览进程。
        self._preview_running = True
        threading.Thread(target=self._read_preview,
                         args=(self._preview_request, self.preview.basic), daemon=True).start()

    def _read_preview(self, request, basic):
        try:
            proc = subprocess.run(
                [self.pandoc, request[0], "-f", "docx", "-t", "html", "--mathml"],
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), timeout=45)
            if proc.returncode:
                raise RuntimeError(proc.stderr.strip() or "无法读取文档")
            page = preview_page(proc.stdout, basic)
            wx.CallAfter(self._file_preview_done, request, page, None)
        except Exception as ex:
            wx.CallAfter(self._file_preview_done, request, "", str(ex))

    def _file_preview_done(self, request, page, error):
        self._preview_running = False
        if not self or self._preview_request is None:
            return
        if request is not self._preview_request:
            self._start_file_preview()
            return
        if request[1] is None:
            self._preview_request = None
            if error:
                self.preview.status.SetLabel("已导出，预览加载失败")
            else:
                self.preview.display(page, "已导出 · " + os.path.basename(request[0]))
        elif error:
            self.log("预览失败：%s" % error, T.ERR)
            self.preview.display("", "预览失败，请查看转换日志")
        else:
            self.preview.display(page, "Word 文档   %d / %d" %
                                 (request[1] + 1, len(self.last_outputs)))

    @staticmethod
    def _title(parent, text):
        st = wx.StaticText(parent, label=text)
        st.SetFont(ui_font(10.5, bold=True))
        st.SetForegroundColour(T.TEXT)
        return st

    @staticmethod
    def _muted(parent, text):
        st = wx.StaticText(parent, label=text)
        st.SetFont(ui_font(9))
        st.SetForegroundColour(T.TEXT_MUTED)
        return st

    @staticmethod
    def _field_label(parent, text):
        st = wx.StaticText(parent, label=text)
        st.SetFont(ui_font(9.5))
        st.SetForegroundColour(T.TEXT_MUTED)
        return st

    @staticmethod
    def _blank(parent):
        return wx.StaticText(parent, label="")

    @staticmethod
    def _checkbox(parent, text, checked=False):
        cb = wx.CheckBox(parent, label=text)
        cb.SetValue(checked)
        cb.SetFont(ui_font(9.5))
        cb.SetForegroundColour(T.TEXT)
        return cb

    # ------------------------------------------------------------- 工具方法 --
    def log(self, msg, colour=None):
        def _do():
            if not self:
                return
            self.log_ctrl.SetDefaultStyle(
                wx.TextAttr(colour) if colour else wx.TextAttr())
            self.log_ctrl.AppendText(msg + "\n")
        wx.CallAfter(_do)

    @staticmethod
    def _is_md(path):
        return os.path.splitext(path)[1].lower() in MD_EXTS


    def _set_status(self, idx, text, colour=None):
        """更新列表中某一行的状态文本（需在主线程调用）。"""
        try:
            self.list.SetValue(text, idx, 2)
            if colour is not None:
                attr = wx.dataview.DataViewItemAttr()
                attr.SetColour(colour)
                self.list.SetAttr(idx, 2, attr)
        except Exception:
            pass
    def _add_entry(self, path, rel=""):
        path = os.path.abspath(path)
        if any(e["path"] == path for e in self.entries):
            return False
        self.entries.append({"path": path, "rel": rel})
        self.list.AppendItem([os.path.basename(path), os.path.dirname(path), "待转换"])
        return True

    def _set_busy(self, busy):
        self.busy = busy
        for w in (self.btn_add_files, self.btn_add_dir, self.btn_remove,
                  self.btn_clear, self.btn_convert, self.btn_md_convert,
                  self.btn_md_clear, self.btn_md_paste):
            w.Enable(not busy)
        self.chk_recursive.Enable(not busy)
        self.preview.files.Enable(not busy)
        self._update_export_button()
        self.on_toggle_outdir(None)

    # ---------------------------------------------------------------- 事件 --
    def on_add_files(self, _evt):
        dlg = wx.FileDialog(
            self, "选择 Markdown 文件", wildcard="Markdown (*.md;*.markdown)|*.md;*.markdown|所有文件 (*.*)|*.*",
            style=wx.FD_OPEN | wx.FD_MULTIPLE)
        if dlg.ShowModal() == wx.ID_OK:
            added = 0
            for p in dlg.GetPaths():
                if self._add_entry(p):
                    added += 1
            self.log("已添加 %d 个文件。" % added)
        dlg.Destroy()

    def on_add_dir(self, _evt):
        dlg = wx.DirDialog(self, "选择包含 Markdown 的文件夹")
        if dlg.ShowModal() == wx.ID_OK:
            folder = dlg.GetPath()
            recursive = self.chk_recursive.GetValue()
            added = 0
            if recursive:
                for dirpath, _dirs, files in os.walk(folder):
                    for fn in files:
                        if self._is_md(fn):
                            full = os.path.join(dirpath, fn)
                            rel = os.path.relpath(dirpath, folder)
                            if rel == ".":
                                rel = ""
                            if self._add_entry(full, rel):
                                added += 1
            else:
                for fn in os.listdir(folder):
                    full = os.path.join(folder, fn)
                    if os.path.isfile(full) and self._is_md(fn):
                        if self._add_entry(full, ""):
                            added += 1
            self.log("从文件夹添加 %d 个文件。" % added)
        dlg.Destroy()

    def on_remove(self, _evt):
        idx = self.list.GetSelectedRow()
        if idx == wx.NOT_FOUND or idx < 0 or idx >= len(self.entries):
            return
        self.list.DeleteItem(idx)
        del self.entries[idx]

    def on_clear(self, _evt):
        if self.preview.files.GetCount():
            self._preview_request = None
            self.preview.reset()
        self.list.DeleteAllItems()
        self.entries.clear()
        self.last_outputs = []
        self._dst_by_src = {}
        self.btn_copy.Enable(False)
        self._update_export_button()
        self.log("已清空列表。")

    def on_toggle_outdir(self, _evt):
        to_source = self.chk_to_source.GetValue()
        self.txt_outdir.Enable(not to_source and not self.busy)
        self.btn_outdir.Enable(not to_source and not self.busy)
        self._out_field.Refresh(False)

    def on_pick_outdir(self, _evt):
        dlg = wx.DirDialog(self, "选择输出目录")
        if dlg.ShowModal() == wx.ID_OK:
            self.txt_outdir.SetValue(dlg.GetPath())
        dlg.Destroy()

    def on_pick_ref(self, _evt):
        dlg = wx.FileDialog(
            self, "选择参考样式文档", wildcard="Word 文档 (*.docx)|*.docx",
            style=wx.FD_OPEN)
        if dlg.ShowModal() == wx.ID_OK:
            self.txt_ref.SetValue(dlg.GetPath())
        dlg.Destroy()

    def on_open_outdir(self, _evt):
        path = self._effective_base_outdir()
        if path and os.path.isdir(path):
            self._open_path(path)

    def _collect_copy_targets(self):
        """决定“复制内容”要复制哪些源 md。

        若列表中选中了某个已成功转换的文件，则只复制它；否则复制本次全部
        成功转换的文件。
        """
        outs = set(p for p in self.last_outputs if os.path.isfile(p))
        if not outs:
            return []
        idx = self.list.GetSelectedRow()
        if idx != wx.NOT_FOUND and 0 <= idx < len(self.entries):
            src = self.entries[idx]["path"]
            if self._dst_by_src.get(src) in outs:
                return [src]
        return [s for s, d in self._dst_by_src.items() if d in outs]

    def on_copy_content(self, _evt):
        if self.busy:
            return
        sources = self._collect_copy_targets()
        if not sources:
            wx.MessageBox("还没有可复制的转换结果。", "提示",
                          wx.OK | wx.ICON_INFORMATION)
            return
        self._start_rich_copy(sources)

    # ------------------------------------------------- 生成“可粘贴”富文本 --
    def _common_pandoc_opts(self):
        """粘贴预览和直接导出共用的 Pandoc 选项（在界面线程里取值）。"""
        opts = []
        from_fmt = self._resolve_from_format()
        if from_fmt:
            opts += ["-f", from_fmt]
        if self.chk_toc.GetValue():
            opts += ["--toc"]
        opts += ["--lua-filter", self._ensure_layout_filter()]
        extra = self.txt_extra.GetValue().strip()
        if extra:
            opts += self._split_args(extra)
        return opts

    def _run_pandoc_html(self, src, opts):
        """把单个 md 源文件转成带 MathML 的完整 HTML（在后台线程调用）。"""
        cmd = [self.pandoc, src, "-t", "html", "--standalone", "--mathml", "--wrap=none"] + opts
        proc = _run_markdown_conversion(cmd)
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            raise RuntimeError(err or ("pandoc 返回 %d" % proc.returncode))
        return _normalize_equation_tables_html(proc.stdout)

    def _start_rich_copy(self, sources, cleanup_dir=None, button=None):
        opts = self._common_pandoc_opts()
        self._copy_input = self.txt_md.GetValue() if button is self.btn_md_convert else None
        self._copy_button = button
        self._copy_label = button.GetLabel() if button is not None else None
        self._set_busy(True)
        if button is not None:
            button.SetLabel("转换中…")
        threading.Thread(target=self._copy_worker,
                         args=(sources, opts, cleanup_dir, self.preview.basic), daemon=True).start()

    def _copy_worker(self, sources, opts, cleanup_dir, basic):
        docs = []
        try:
            # 批量复制得到的合并预览没有对应的单个 DOCX，保留该次输入快照。
            batch_text = None if cleanup_dir else "\n\n".join(
                Path(src).read_text(encoding="utf-8-sig") for src in sources)
            for src in sources:
                docs.append(self._run_pandoc_html(src, opts))
            merged = _merge_html_docs(docs)
            rich = clipboard_html(merged)
            plain = _html_to_text(rich)
        except Exception as ex:
            wx.CallAfter(self._copy_done, None, str(ex))
            return
        finally:
            if cleanup_dir:
                shutil.rmtree(cleanup_dir, ignore_errors=True)
        try:
            page = preview_page(merged, basic)
        except Exception as ex:
            self.log("预览失败：%s" % ex, T.ERR)
            page = None
        wx.CallAfter(self._copy_done, (rich, plain, page, batch_text), None)

    def _copy_done(self, payload, err, retry=0):
        if not self:
            return
        if payload:
            html_doc, plain, page, batch_text = payload
            copied = self._set_clipboard_rich(html_doc, plain)
            if not copied and retry < 4:
                # 剪贴板管理器或 Office 可能正在读写，避免阻塞主线程。
                wx.CallLater(60 * (retry + 1), self._copy_done, payload, err, retry + 1)
                return
        converted_input, self._copy_input = self._copy_input, None
        self._set_busy(False)
        btn = getattr(self, "_copy_button", None)
        if btn is not None and getattr(self, "_copy_label", None):
            btn.SetLabel(self._copy_label)
        if not payload:
            self.log("✗ 生成可粘贴内容失败：%s" % err, COL_STATUS_ERR)
            wx.MessageBox("生成失败：\n%s" % err, "错误", wx.OK | wx.ICON_ERROR)
            return
        if copied:
            self.log("✓ 已复制富文本（含 Word 公式）到剪贴板（%d 字符）。" % len(plain),
                     COL_STATUS_OK)
        self._preview_request = None
        self._preview_input = converted_input
        self._batch_copy_text = batch_text
        self.preview.files.Clear()
        self.preview.files.Hide()
        self.preview.Layout()
        self._update_export_button()
        status = "已复制 · Word 中选「粘贴 ▾ → 保留源格式」" if copied else "已转换，复制失败"
        if converted_input is not None and converted_input != self.txt_md.GetValue():
            status = "输入已修改，请重新转换"
        self.preview.display(page or "", status if page else "预览失败，请查看转换日志")
        self._show_page(0)
        if not copied:
            wx.MessageBox("无法写入剪贴板。", "错误", wx.OK | wx.ICON_ERROR)

    def _set_clipboard_rich(self, html_doc, plain):
        """把 HTML(含 MathML) + 纯文本兜底写入剪贴板。"""
        data = _build_cf_html(html_doc)
        if not wx.TheClipboard.Open():
            return False
        try:
            composite = wx.DataObjectComposite()
            html_obj = wx.CustomDataObject(wx.DataFormat("HTML Format"))
            html_obj.SetData(data)
            composite.Add(html_obj, True)
            composite.Add(wx.TextDataObject(plain), False)
            if not wx.TheClipboard.SetData(composite):
                return False
            wx.TheClipboard.Flush()
        except Exception as ex:
            self.log("✗ 剪贴板写入失败：%s" % ex, COL_STATUS_ERR)
            return False
        finally:
            wx.TheClipboard.Close()
        return True

    def on_md_clear(self, _evt):
        """清空左侧 Markdown 输入框（误操作可用 Ctrl+Z 撤销）。"""
        if self.busy:
            return
        if not self.txt_md.GetValue():
            return
        self.txt_md.Clear()
        self.txt_md.SetFocus()

    def on_md_paste(self, _evt):
        """把剪贴板中的文本粘贴到输入框当前光标处。"""
        if self.busy:
            return
        text = self._clipboard_text()
        if not text:
            wx.MessageBox("剪贴板中没有可粘贴的文本。", "提示",
                          wx.OK | wx.ICON_INFORMATION)
            return
        self.txt_md.WriteText(text)
        self.txt_md.SetFocus()

    @staticmethod
    def _clipboard_text():
        """读取剪贴板中的纯文本；无法取到（含非文本内容）时返回空串。"""
        if not wx.TheClipboard.Open():
            return ""
        try:
            data = wx.TextDataObject()
            if wx.TheClipboard.GetData(data):
                return data.GetText()
        finally:
            wx.TheClipboard.Close()
        return ""

    def on_md_convert(self, _evt):
        """把左侧粘贴的 Markdown 转成富文本（含 Word 公式）并复制到剪贴板。"""
        if self.busy:
            return
        if not self.pandoc:
            wx.MessageBox("未找到 pandoc，无法转换。", "错误", wx.OK | wx.ICON_ERROR)
            return
        md = self.txt_md.GetValue()
        if not md.strip():
            wx.MessageBox("请先在左侧粘贴 Markdown 内容。", "提示",
                          wx.OK | wx.ICON_INFORMATION)
            return

        tmpdir = tempfile.mkdtemp(prefix="md2word_")
        md_path = os.path.join(tmpdir, "input.md")
        with open(md_path, "w", encoding="utf-8") as f:
            f.write(md)
        self._start_rich_copy([md_path], cleanup_dir=tmpdir, button=self.btn_md_convert)

    def _update_export_button(self):
        file_selected = self.preview.files.GetSelection() != wx.NOT_FOUND
        batch = file_selected or self._batch_copy_text is not None
        btn = self.preview.btn_export
        btn.Enable(not self.busy and (batch or not self.txt_md.IsEmpty()))
        hint = "另存当前预览的 Word 文档" if batch else "将左侧最新内容保存为 Word 文档"
        if btn.GetToolTipText() != hint:
            btn.SetToolTip(hint)

    def on_export_word(self, _evt):
        if self.busy:
            return
        index = self.preview.files.GetSelection()
        source = self.last_outputs[index] if index != wx.NOT_FOUND else None
        from_input = source is None and self._batch_copy_text is None
        markdown = self.txt_md.GetValue() if from_input else self._batch_copy_text
        opts = []
        if not source:
            if not markdown or not markdown.strip():
                wx.MessageBox("请先输入 Markdown 内容。", "导出 Word", wx.OK | wx.ICON_INFORMATION)
                return
            if not self.pandoc:
                wx.MessageBox("未找到 Pandoc，无法导出。", "导出 Word", wx.OK | wx.ICON_ERROR)
                return
            ref = self.txt_ref.GetValue().strip()
            if ref and not os.path.isfile(ref):
                wx.MessageBox("参考样式文档不存在：\n" + ref, "导出 Word", wx.OK | wx.ICON_ERROR)
                return
            try:
                opts = self._common_pandoc_opts()
            except OSError as ex:
                wx.MessageBox(str(ex), "导出失败", wx.OK | wx.ICON_ERROR)
                return
            if ref:
                opts += ["--reference-doc", ref]

        name = Path(source).stem + " - 副本.docx" if source else _suggest_docx_name(markdown)
        with wx.FileDialog(self, "导出 Word 文档", defaultDir=self._export_dir,
                           defaultFile=name, wildcard="Word 文档 (*.docx)|*.docx",
                           style=wx.FD_SAVE | wx.FD_OVERWRITE_PROMPT) as dialog:
            if dialog.ShowModal() != wx.ID_OK:
                return
            dst = Path(dialog.GetPath())
        if dst.suffix.lower() != ".docx":
            dst = Path(str(dst) + ".docx")
            if dst.exists() and wx.MessageBox(
                    f"文件已存在，是否替换？\n{dst}", "确认覆盖",
                    wx.YES_NO | wx.NO_DEFAULT | wx.ICON_QUESTION) != wx.YES:
                return
        self._set_busy(True)
        self.preview.btn_export.SetLabel("导出中…")
        threading.Thread(target=self._export_worker,
                         args=(dst, source, markdown, opts, from_input), daemon=True).start()

    def _export_worker(self, dst, source, markdown, opts, from_input):
        error = None
        try:
            _export_docx(dst, source=source, markdown=markdown, pandoc=self.pandoc, opts=opts)
        except PermissionError:
            error = "文件可能正在使用，或没有写入权限。请关闭占用文件的程序或选择其他位置。"
        except Exception as ex:
            error = str(ex)
        wx.CallAfter(self._export_done, dst, markdown, from_input, error)

    def _export_done(self, dst, markdown, from_input, error):
        if not self:
            return
        self.preview.btn_export.SetLabel("导出 Word")
        self._set_busy(False)
        if error:
            wx.MessageBox(f"{error}\n\n{dst}", "导出失败", wx.OK | wx.ICON_ERROR)
            return
        self._export_dir = str(dst.parent)
        self.log("✓ 已导出 Word 文档：" + str(dst), COL_STATUS_OK)
        status = self.preview.status
        status.SetToolTip(str(dst))
        if from_input and self.txt_md.GetValue() != markdown:
            status.SetLabel("已导出，后续修改尚未保存")
            return
        if from_input and self._preview_input != markdown:
            self._preview_input = markdown
            self._preview_request = (str(dst), None)
            self.preview.display("", "已导出，正在读取 Word 文档…")
            if not self._preview_running:
                self._start_file_preview()
        else:
            status.SetLabel("已导出 · " + dst.name)

    def on_close(self, evt):
        if self.busy:
            if wx.MessageBox("转换正在进行中，确定要退出吗？", "确认",
                             wx.YES_NO | wx.ICON_QUESTION) != wx.YES:
                return
        evt.Skip()

    # ------------------------------------------------------------ 转换逻辑 --
    def _effective_base_outdir(self):
        """用于“打开输出目录”的基准目录。"""
        if self.chk_to_source.GetValue():
            return os.path.dirname(self.entries[0]["path"]) if self.entries else ""
        return self.txt_outdir.GetValue().strip()

    def on_convert(self, _evt):
        if self.busy:
            return
        if not self.pandoc:
            wx.MessageBox("未找到 pandoc，无法转换。", "错误", wx.OK | wx.ICON_ERROR)
            return
        if not self.entries:
            wx.MessageBox("请先添加要转换的 Markdown 文件。", "提示", wx.OK | wx.ICON_INFORMATION)
            return

        to_source = self.chk_to_source.GetValue()
        outdir = self.txt_outdir.GetValue().strip()
        if not to_source:
            if not outdir:
                wx.MessageBox("请选择输出目录。", "提示", wx.OK | wx.ICON_INFORMATION)
                return
            if not os.path.isdir(outdir):
                try:
                    os.makedirs(outdir, exist_ok=True)
                except OSError as e:
                    wx.MessageBox("无法创建输出目录：\n%s" % e, "错误", wx.OK | wx.ICON_ERROR)
                    return

        ref = self.txt_ref.GetValue().strip()
        if ref and not os.path.isfile(ref):
            wx.MessageBox("参考样式文档不存在：\n%s" % ref, "错误", wx.OK | wx.ICON_ERROR)
            return

        jobs = self._build_jobs(to_source, outdir, ref)
        self._preview_request = None
        self._preview_input = None
        self._batch_copy_text = None
        self.preview.reset()
        self._dst_by_src = {j["src"]: j["dst"] for j in jobs}
        self.last_outputs = []
        self.btn_copy.Enable(False)

        self._set_busy(True)
        self.gauge.SetValue(0)
        self.gauge.SetRange(len(jobs))
        self.log_ctrl.Clear()
        self.log("开始转换，共 %d 个文件…" % len(jobs), COL_STATUS_OK)
        self.log("输入格式：%s" % (self._resolve_from_format() or "自动识别"), COL_STATUS_OK)
        threading.Thread(target=self._worker, args=(jobs,), daemon=True).start()

    def _ensure_layout_filter(self):
        """预览、复制及导出都去掉分隔线，公式处理由用户选项控制。"""
        math_enabled = self.chk_math.GetValue()
        name = "md2word_layout_math.lua" if math_enabled else "md2word_layout.lua"
        path = os.path.join(tempfile.gettempdir(), name)
        with open(path, "w", encoding="utf-8") as f:
            f.write(LUA_EQNO if math_enabled else LUA_NO_RULES)
        return path

    def _resolve_from_format(self):
        """根据“公式转换”选项，确保输入格式启用 LaTeX 数学解析。

        - Markdown 默认识别正文后紧跟的列表，允许显式关闭这一扩展。
        - 选项开启：在格式串上追加 tex_math_dollars / tex_math_single_backslash；
          若用户留空，则改用 markdown（其块级公式解析比 gfm 稳，gfm 会把
          单独一行的 `=` 误判为 setext 标题而打断 $$...$$）。
        """
        fmt = self.txt_from.GetValue().strip() or "markdown"
        if re.match(r"^markdown(?:[+-]|$)", fmt) and "lists_without_preceding_blankline" not in fmt:
            fmt += "+lists_without_preceding_blankline"
        if not self.chk_math.GetValue():
            return fmt
        base = fmt
        for ext in ("tex_math_dollars", "tex_math_single_backslash"):
            if ext not in base:
                base += "+" + ext
        return base

    def _build_jobs(self, to_source, outdir, ref):
        jobs = []
        keep_struct = (not to_source) and self.chk_keep_struct.GetValue()
        overwrite = self.chk_overwrite.GetValue()
        from_fmt = self._resolve_from_format()
        extra = self.txt_extra.GetValue().strip()
        toc = self.chk_toc.GetValue()
        layout_lua = self._ensure_layout_filter()

        for i, e in enumerate(self.entries):
            src = e["path"]
            if to_source:
                dest_dir = os.path.dirname(src)
            else:
                dest_dir = os.path.join(outdir, e["rel"]) if (keep_struct and e["rel"]) else outdir
            out_name = os.path.splitext(os.path.basename(src))[0] + ".docx"
            dst = os.path.join(dest_dir, out_name)

            cmd = [self.pandoc, src, "-o", dst, "--standalone"]
            if from_fmt:
                cmd += ["-f", from_fmt]
            if ref:
                cmd += ["--reference-doc", ref]
            if toc:
                cmd += ["--toc"]
            cmd += ["--lua-filter", layout_lua]
            if extra:
                # 粗略按空白切分，支持引号包裹的参数
                cmd += self._split_args(extra)

            jobs.append({"idx": i, "src": src, "dst": dst, "cmd": cmd,
                         "overwrite": overwrite})
        return jobs

    @staticmethod
    def _split_args(text):
        import shlex
        try:
            return shlex.split(text, posix=not sys.platform.startswith("win"))
        except ValueError:
            # 回退到简单空白切分
            return text.split()

    def _worker(self, jobs):
        ok = skip = fail = 0
        outputs = []
        for job in jobs:
            idx = job["idx"]
            dst = job["dst"]
            src = job["src"]
            wx.CallAfter(self._set_status, idx, "转换中…", T.TEXT_MUTED)

            # 目标目录
            try:
                os.makedirs(os.path.dirname(dst), exist_ok=True)
            except OSError as ex:
                fail += 1
                wx.CallAfter(self._set_status, idx, "失败", T.ERR)
                self.log("✗ 无法创建目录：%s (%s)" % (os.path.dirname(dst), ex), COL_STATUS_ERR)
                wx.CallAfter(self.gauge.SetValue, self.gauge.GetValue() + 1)
                continue

            # 覆盖判断
            if os.path.exists(dst) and not job["overwrite"]:
                skip += 1
                wx.CallAfter(self._set_status, idx, "已跳过", T.SKIP)
                self.log("• 已存在，跳过：%s" % os.path.basename(dst), COL_STATUS_SKIP)
                wx.CallAfter(self.gauge.SetValue, self.gauge.GetValue() + 1)
                continue

            try:
                proc = _run_markdown_conversion(job["cmd"])
            except Exception as ex:
                fail += 1
                wx.CallAfter(self._set_status, idx, "失败", T.ERR)
                self.log("✗ %s：%s" % (os.path.basename(src), ex), COL_STATUS_ERR)
                wx.CallAfter(self.gauge.SetValue, self.gauge.GetValue() + 1)
                continue

            if proc.returncode == 0 and os.path.isfile(dst):
                try:
                    _normalize_equation_tables_docx(dst)
                except Exception as ex:
                    fail += 1
                    wx.CallAfter(self._set_status, idx, "失败", T.ERR)
                    self.log("✗ %s：公式版式修正失败：%s" %
                             (os.path.basename(src), ex), COL_STATUS_ERR)
                else:
                    ok += 1
                    outputs.append(dst)
                    wx.CallAfter(self._set_status, idx, "成功", T.OK)
                    self.log("✓ %s → %s" %
                             (os.path.basename(src), os.path.basename(dst)), COL_STATUS_OK)
            else:
                fail += 1
                wx.CallAfter(self._set_status, idx, "失败", T.ERR)
                err = (proc.stderr or proc.stdout or "").strip()
                self.log("✗ %s：\n%s" % (os.path.basename(src), err), COL_STATUS_ERR)

            wx.CallAfter(self.gauge.SetValue, self.gauge.GetValue() + 1)

        # 完成
        summary = "转换完成：成功 %d，跳过 %d，失败 %d。" % (ok, skip, fail)
        self.log(("—" * 30) + "\n" + summary,
                 COL_STATUS_OK if fail == 0 else COL_STATUS_ERR)
        def _done():
            if not self:
                return
            self._set_busy(False)
            self.btn_open.Enable(True)
            self.last_outputs = outputs
            self.btn_copy.Enable(bool(outputs))
            if outputs:
                self.preview.files.SetItems([os.path.basename(p) for p in outputs])
                self.preview.files.SetSelection(0)
                self.preview.files.Show()
                self.preview.Layout()
                self._show_page(0)
                self._preview_selected_file()
            if fail or skip:
                wx.MessageBox(summary, "完成", wx.OK | wx.ICON_INFORMATION)
        wx.CallAfter(_done)

    # ------------------------------------------------------------ 打开目录 --
    @staticmethod
    def _open_path(path):
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])


# --------------------------------------------------------------------------- #
# 入口
# --------------------------------------------------------------------------- #
def main():
    app = wx.App(False)
    frame = MainFrame()
    frame.Show()
    app.MainLoop()


def _self_test_pandoc():
    """供打包验收使用：用内置 pandoc 实际生成一个临时 DOCX。"""
    pandoc = find_pandoc()
    if not pandoc:
        return 2
    try:
        with tempfile.TemporaryDirectory(prefix="md2word_selftest_") as tmpdir:
            src = os.path.join(tmpdir, "input.md")
            dst = os.path.join(tmpdir, "output.docx")
            with open(src, "w", encoding="utf-8") as f:
                f.write("# Pandoc self test\n\n$y = ax + b$\n\n---\n** 提示：** 公式测试\n---\n")
            lua = Path(tmpdir) / "layout.lua"
            lua.write_text(LUA_EQNO, encoding="utf-8")
            cmd = [pandoc, src, "-f", "markdown+tex_math_single_backslash",
                   "--lua-filter", str(lua)]
            html_result = _run_markdown_conversion(cmd + ["-t", "html", "--mathml"], timeout=30)
            if (html_result.returncode or "<hr" in html_result.stdout
                    or "<strong>提示：</strong>" not in html_result.stdout
                    or "<math " not in html_result.stdout):
                return 6
            _export_docx(dst, markdown=Path(src).read_text(encoding="utf-8"),
                         pandoc=pandoc, opts=cmd[2:])
            if not os.path.isfile(dst):
                return 4
            if os.path.getsize(dst) < 1000:
                return 5
    except Exception:
        return 3
    return 0


if __name__ == "__main__":
    if "--self-test-pandoc" in sys.argv:
        sys.exit(_self_test_pandoc())
    main()
