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
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path

def enable_high_dpi():
    """源码启动时在创建 wx.App 前设置 DPI。发布版由 EXE 清单负责。"""
    if sys.platform != "win32" or getattr(sys, "frozen", False):
        return
    import ctypes
    try:
        if ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)):
            return
    except (AttributeError, OSError):
        pass
    try:
        if ctypes.windll.shcore.SetProcessDpiAwareness(2) == 0:
            return
    except (AttributeError, OSError):
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except (AttributeError, OSError):
        pass


if __name__ == "__main__":
    enable_high_dpi()

import wx
import wx.dataview
import wx.html
import wx.html2
import wx.stc as stc
from conversion_io import assign_destinations, checked_result, convert_job, embed_images, merged_source, safe_extra

from markdown_editor import MarkdownEditor
from thesis import DEFAULT, Options, EquationPlan, prepare
from workspace_tools import WorkspaceTools

from preview import clipboard_html, copy_and_preview, preview_page, word_clipboard_layout
from offline_webview import prepare as prepare_webview
from word_layout import apply_layout

# --------------------------------------------------------------------------- #
# 常量
# --------------------------------------------------------------------------- #
APP_TITLE = "Markdown → Word 批量转换器  v1.1.7"
MD_EXTS = (".md", ".markdown", ".mdown", ".mkd", ".mkdn", ".mdwn", ".mdtxt", ".mdtext")


# --------------------------------------------------------------------------- #
# 视觉主题：蓝白工作区
# --------------------------------------------------------------------------- #
class T:
    BG           = wx.Colour(0xEB, 0xF2, 0xFC)
    SURFACE      = wx.Colour(0xFF, 0xFF, 0xFF)
    SURFACE_ALT  = wx.Colour(0xF4, 0xF8, 0xFF)
    TRACK        = wx.Colour(0xE2, 0xEA, 0xFA)
    BORDER       = wx.Colour(0xC6, 0xD4, 0xE7)
    BORDER_HI    = wx.Colour(0x8D, 0xAC, 0xE0)
    TEXT         = wx.Colour(0x16, 0x24, 0x3A)
    TEXT_MUTED   = wx.Colour(0x50, 0x64, 0x7D)
    ACCENT       = wx.Colour(0x11, 0x5B, 0xE1)
    ACCENT_HI    = wx.Colour(0x09, 0x4F, 0xCB)
    ACCENT_LO    = wx.Colour(0x09, 0x42, 0xA6)
    ACCENT_SOFT  = wx.Colour(0xDF, 0xEB, 0xFF)
    DISABLED     = wx.Colour(0x91, 0xA3, 0xB9)
    FOCUS        = wx.Colour(0x53, 0x8B, 0xF1)
    OK           = wx.Colour(0x08, 0x74, 0x55)
    ERR          = wx.Colour(0xAF, 0x31, 0x4D)
    SKIP         = wx.Colour(0x8A, 0x6A, 0x2F)
    ROW_ALT      = wx.Colour(0xF6, 0xF9, 0xFF)
    RADIUS_CARD  = 10
    RADIUS_CTRL  = 6
    PAD          = 14
    ACTION_H     = 36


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
def _resized(event):
    # Windows 调整窗口时可能保留旧像素。让整个自绘表面失效，
    # 交给消息循环合并重绘，避免在拖动过程中同步刷新 WebView。
    event.GetEventObject().Refresh(False)
    event.Skip()


def _draw_icon(gc, kind, x, y, size, colour):
    """按控件当前尺寸绘制矢量线性图标。"""
    gc.PushState()
    gc.Translate(x, y)
    gc.Scale(size / 20, size / 20)
    gc.SetPen(wx.Pen(colour, 2))
    gc.SetBrush(wx.TRANSPARENT_BRUSH)

    def path(*points):
        line = gc.CreatePath()
        line.MoveToPoint(*points[0])
        for point in points[1:]:
            line.AddLineToPoint(*point)
        gc.StrokePath(line)

    if kind == "page":
        path((3, 2), (12, 2), (17, 7), (17, 18), (3, 18), (3, 2))
        path((12, 2), (12, 7), (17, 7))
        path((7, 10), (13, 10))
        path((7, 14), (13, 14))
    elif kind == "download":
        path((10, 2), (10, 13))
        path((5, 8), (10, 13), (15, 8))
        path((2, 13), (2, 18), (18, 18), (18, 13))
    elif kind == "copy":
        gc.DrawRoundedRectangle(2, 6, 12, 12, 2)
        path((6, 3), (6, 2), (18, 2), (18, 14), (17, 14))
    elif kind == "prev":
        path((12, 4), (6, 10), (12, 16))
    elif kind == "next":
        path((8, 4), (14, 10), (8, 16))
    gc.PopState()


def _page_icon(parent):
    size = parent.FromDIP(19)
    bmp = wx.Bitmap(size, size)
    dc = wx.MemoryDC(bmp)
    dc.SetBackground(wx.Brush(T.SURFACE))
    dc.Clear()
    gc = wx.GraphicsContext.Create(dc)
    _draw_icon(gc, "page", 0, 0, size, T.ACCENT)
    del gc
    dc.SelectObject(wx.NullBitmap)
    return wx.StaticBitmap(parent, bitmap=bmp)


class FlatButton(wx.Control):
    """工具栏、翻页及主要操作共用的自绘按钮。"""

    def __init__(self, parent, label="", kind="secondary", size=(-1, 32), icon=None, segment=None):
        super().__init__(parent, style=wx.BORDER_NONE | wx.FULL_REPAINT_ON_RESIZE)
        self._icon = icon
        self._segment = segment
        self.SetName(label)
        if icon in ("prev", "next"):
            self.SetToolTip(label)
        self._label = label
        self._kind = kind
        self._hover = False
        self._pressed = False
        self._focused = False
        self._min_height = size[1] if size and size[1] > 0 else 32
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.SetFont(ui_font(10.5 if icon or segment else 9.5, bold=kind == "primary" and not segment))
        self._min_height = max(self.FromDIP(self._min_height), self.GetCharHeight() + self.FromDIP(10))
        self.SetMinSize((-1, self._min_height))
        self.Bind(wx.EVT_SIZE, _resized)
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
        if self._icon in ("prev", "next"):
            return wx.Size(self._min_height, self._min_height)
        tw = self.GetTextExtent(self._label)[0]
        return wx.Size(tw + self.FromDIP(54 if self._icon else 28), self._min_height)

    # -- 外观 --
    def _palette(self):
        """返回 (底色, 文字色, 边框色)。边框为 None 表示不描边。"""
        if self._segment and self._kind == "primary":
            return T.ACCENT_SOFT, T.ACCENT_HI, T.FOCUS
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
        if w <= 1 or h <= 1:
            return
        gc = wx.GraphicsContext.Create(dc)
        gc.SetBrush(wx.Brush(bg))
        gc.SetPen(wx.Pen(border, 1) if border else wx.TRANSPARENT_PEN)
        radius = self.FromDIP(T.RADIUS_CTRL)
        extra = radius if self._segment else 0
        gc.DrawRoundedRectangle(.5 - (extra if self._segment == "right" else 0),
                                .5, w - 1 + extra, h - 1, radius)
        if self._segment:
            edge = w - .5 if self._segment == "left" else .5
            gc.StrokeLine(edge, 1, edge, h - 1)
        icon_only = self._icon in ("prev", "next")
        font = self.GetFont()
        dc.SetFont(font)
        reserve = self.FromDIP(24) if self._icon and not icon_only else 0
        text = "" if icon_only else wx.Control.Ellipsize(
            self._label, dc, wx.ELLIPSIZE_END, max(1, w - reserve - self.FromDIP(8)))
        x = (w - dc.GetTextExtent(text)[0] - reserve) // 2
        if self._icon:
            side = self.FromDIP(17)
            _draw_icon(gc, self._icon, (w-side)/2 if icon_only else x, (h-side)/2, side, fg)
        del gc
        dc.SetTextForeground(fg)
        if text:
            dc.DrawLabel(text, wx.Rect(x + reserve, 0, w, h), wx.ALIGN_CENTER_VERTICAL)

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
        self.SetName(label)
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


class CopyNotice(wx.Control):
    """主窗口上方居中的轻提示，不参与布局，不改变预览大小或键盘焦点。"""

    def __init__(self, parent, toolbar_button):
        super().__init__(parent, style=wx.BORDER_NONE)
        self.Bind(wx.EVT_SIZE, _resized)
        self._anchor = toolbar_button
        self.SetFont(ui_font(13, bold=True))
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self._timer = wx.Timer(self)
        self.Bind(wx.EVT_TIMER, lambda evt: self.dismiss(), self._timer)
        self.Bind(wx.EVT_PAINT, self._paint)
        self.Bind(wx.EVT_LEFT_DOWN, lambda evt: self.dismiss())
        # 等工具栏完成布局再定位，缩放窗口时直接跟随按钮的位置。
        toolbar_button.Bind(wx.EVT_MOVE, self._resize)
        self._ok = True
        self.Hide()

    def AcceptsFocus(self):
        return False

    def AcceptsFocusFromKeyboard(self):
        return False

    def _resize(self, event):
        event.Skip()
        if self.IsShown():
            self._position()

    def _position(self):
        # 只用预览区上方已有的工具栏空间，不覆盖输入框或预览内容。
        w = self.GetParent().GetClientSize().width
        button = self._anchor.GetRect()
        gap = self.FromDIP(8)
        right = max(1, button.left - gap)
        tw, _ = self.GetTextExtent(self.GetLabel())
        preferred = max(self.FromDIP(292), tw + self.FromDIP(86))
        width = max(1, min(preferred, right - gap))
        left = max(0, min((w-width)//2, right-width))
        pad = self.FromDIP(5)
        self.SetSize(left, max(2, button.top - pad), width, button.height + 2*pad)

    def notify(self, message, ok=True):
        self._ok = ok
        self.SetLabel(message)
        self.SetName(message)
        self._position()
        self.Show()
        self.Raise()
        self.Refresh(False)
        self._timer.StartOnce(3500 if ok else 4500)

    def dismiss(self):
        self._timer.Stop()
        self.Hide()

    def _paint(self, _event):
        dc = wx.AutoBufferedPaintDC(self)
        self._draw(dc)

    def _draw(self, dc):
        dc.SetBackground(wx.Brush(T.BG))
        dc.Clear()
        dc.SetFont(self.GetFont())
        w, h = self.GetClientSize()
        dip = self.FromDIP
        if w < dip(80) or h < 10:
            return
        text = wx.Control.Ellipsize(self.GetLabel(), dc, wx.ELLIPSIZE_END, w - dip(64))
        color = wx.Colour("#007651" if self._ok else "#B23135")
        x = (w - dc.GetTextExtent(text)[0] - dip(36)) // 2 + dip(12)
        y = h // 2
        dc.SetPen(wx.TRANSPARENT_PEN)
        dc.SetBrush(wx.Brush(color))
        dc.DrawRoundedRectangle(0, 0, w, h, dip(8))
        dc.SetBrush(wx.WHITE_BRUSH)
        dc.DrawCircle(x, y, dip(12))
        dc.SetPen(wx.Pen(color, dip(3)))
        if self._ok:
            dc.DrawLines([(x-dip(6), y), (x-dip(2), y+dip(4)), (x+dip(6), y-dip(5))])
        else:
            r = dip(4)
            dc.DrawLine(x-r, y-r, x+r, y+r)
            dc.DrawLine(x-r, y+r, x+r, y-r)
        dc.SetTextForeground(wx.WHITE)
        dc.DrawLabel(text, wx.Rect(x+dip(24), 0, w-x-dip(24), h), wx.ALIGN_CENTER_VERTICAL)


class Card(wx.Panel):
    """白色圆角面板，用作内容分组容器。"""

    def __init__(self, parent, radius=T.RADIUS_CARD):
        super().__init__(parent, style=wx.BORDER_NONE)
        self.Bind(wx.EVT_SIZE, _resized)
        self._radius = radius
        self.SetBackgroundColour(T.SURFACE)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)
        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_ERASE_BACKGROUND, lambda _e: None)

    def separator(self, sizer):
        rule = wx.Panel(self, size=(-1, 1), style=wx.BORDER_NONE)
        rule.SetBackgroundColour(T.BORDER)
        sizer.Add(rule, 0, wx.EXPAND | wx.LEFT | wx.RIGHT, 1)

    def heading(self, text, style=0):
        label = wx.StaticText(self, label=text, style=style)
        label.SetFont(ui_font(12, bold=True))
        label.SetForegroundColour(T.ACCENT_HI)
        return label

    def _on_paint(self, _evt):
        if not self or self.IsBeingDeleted():
            return
        dc = wx.AutoBufferedPaintDC(self)
        dc.SetBackground(wx.Brush(self.GetParent().GetBackgroundColour()))
        dc.Clear()
        w, h = self.GetClientSize()
        gc = wx.GraphicsContext.Create(dc)
        gc.SetBrush(wx.Brush(T.SURFACE))
        gc.SetPen(wx.Pen(T.BORDER, 1))
        gc.DrawRoundedRectangle(.5, .5, max(w-1, 1), max(h-1, 1), self._radius)
        del gc


class TextField(wx.Panel):
    """细边框输入容器，内部为无边框 TextCtrl（焦点时边框转为墨蓝）。"""

    def __init__(self, parent, multiline=False, readonly=False, mono=False,
                 hint=None):
        super().__init__(parent, style=wx.BORDER_NONE)
        self.Bind(wx.EVT_SIZE, _resized)
        self._focused = False
        self.SetBackgroundColour(T.SURFACE)
        self.SetBackgroundStyle(wx.BG_STYLE_PAINT)

        style = wx.BORDER_NONE
        if multiline:
            style |= wx.TE_MULTILINE | wx.TE_RICH2 | wx.TE_WORDWRAP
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
        inner.Add(self.text, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, self.FromDIP(8))
        box = wx.BoxSizer(wx.VERTICAL)
        box.Add(inner, 1, wx.EXPAND | wx.TOP | wx.BOTTOM, self.FromDIP(4))

        self.Bind(wx.EVT_PAINT, self._on_paint)
        self.Bind(wx.EVT_ERASE_BACKGROUND, lambda _e: None)
        self.SetSizer(box)
        if not multiline:
            self.SetMinSize((-1, self.FromDIP(32)))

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
        self.Bind(wx.EVT_SIZE, _resized)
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

  local skip = 0
  for i, inline in ipairs(el.content) do
    if i == skip then
      -- The adjacent empty span carries the number outside the math.
    elseif inline.t == "Math" and inline.mathtype == "DisplayMath" then
      flush_pending()
      found = true
      local tag = inline.text:match("\\tag%s*{([^}]*)}")
      local marker = el.content[i+1]
      if marker and marker.t == "Span" and #marker.content == 0 and marker.attributes["mdw-number"] then
        tag = marker.attributes["mdw-number"]
        skip = i+1
      end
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
  local tag = el.attributes["mdw-number"] or text:match("\\tag%s*{([^}]*)}")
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


def _run_markdown_conversion(cmd, timeout=120, settings=None, equations=None):
    """粘贴、复制和批量导出共用输入处理；仅在确有修正时用 stdin 传入副本。"""
    cmd = [str(x) for x in cmd]
    fmt = cmd[cmd.index("-f") + 1] if "-f" in cmd else "markdown"
    source = None
    if not any(x.startswith("--resource-path") for x in cmd):
        paths = [str(Path(cmd[1]).resolve().parent)]
        if settings and settings.resource:
            paths.append(settings.resource)
        cmd = [*cmd, "--resource-path=" + os.pathsep.join(paths)]
    if re.match(r"^markdown(?:[+-]|$)", fmt):
        raw = Path(cmd[1]).read_bytes()
        if settings or b"*" in raw or "•".encode() in raw or "●".encode() in raw:
            text = raw.decode("utf-8-sig").replace("\r\n", "\n")
            cleaned = _normalize_ai_markdown(text) if any(x in text for x in ("*", "•", "●")) else text
            if settings:
                cleaned, problems = prepare(cleaned, settings, docx="-o" in cmd, equations=equations)
                blocking = [p for p in problems if "找不到引用" in p or "标签" in p]
                if blocking:
                    raise ValueError("\n".join(blocking[:10]) + "\n请检查引用后重试。")
            if cleaned != text:
                source = cleaned
                cmd = [cmd[0], "-", *cmd[2:]]
                if "-f" not in cmd:
                    cmd += ["-f", "markdown"]
    try:
        return subprocess.run(cmd, input=source, capture_output=True, text=True, timeout=timeout,
                              encoding="utf-8", errors="replace",
                              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f"转换超过 {timeout} 秒，已停止。请检查外部图片或过滤器。") from exc


# --------------------------------------------------------------------------- #
# 富文本剪贴板辅助：生成 Windows “HTML Format”(CF_HTML)，让 Word/WPS 粘贴时
# 把 MathML 转成原生可编辑公式。
# --------------------------------------------------------------------------- #
def _build_cf_html(html_doc):
    """把一段完整 HTML 文档封装成 CF_HTML 字节串（Windows 'HTML Format'）。"""
    marker_s = "<!--StartFragment-->"
    marker_e = "<!--EndFragment-->"

    doc = word_clipboard_layout(html_doc)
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
    s = re.sub(r"(?is)<math\b[^>]*>.*?<annotation\b[^>]*>(.*?)</annotation>\s*</semantics>\s*</math>",
               lambda m: m[1], s)
    s = re.sub(r"(?is)</t[dh]>\s*(?=<t[dh]\b)", "\t", s)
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


def _normalize_equation_tables_docx(path, preview_styles=False, settings=None):
    """直接导出和批量转换共用默认排版，指定模板时沿用模板样式并限制表格宽度。"""
    with zipfile.ZipFile(path, "r") as zin:
        infos = zin.infolist()
        files = {info.filename: zin.read(info.filename) for info in infos}

    changed = apply_layout(files, preview_styles, settings)
    if not changed and not preview_styles:
        return 0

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


def _export_docx(dst, *, source=None, markdown=None, pandoc=None, opts=(), render=None):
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
            cfg = getattr(opts, "layout", None)
            proc = _run_markdown_conversion(cmd, settings=cfg, equations=getattr(opts, "equations", None))
            checked_result(proc)
            if not output.is_file():
                raise RuntimeError("未生成 Word 文件，请检查转换参数。")
            custom = any(arg.split("=", 1)[0] == "--reference-doc" for arg in opts)
            _normalize_equation_tables_docx(str(output), preview_styles=not custom, settings=cfg)
        os.replace(output, dst)
        if not source and render:
            return render(str(src))


def _word_pdf(docx, pdf):
    """用独立的本机 Word 实例排版，只读打开程序生成的临时副本。"""
    import pythoncom
    from win32com.client import DispatchEx

    pythoncom.CoInitialize()
    try:
        word = DispatchEx("Word.Application")
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            word.AutomationSecurity = 3
            doc = word.Documents.Open(str(docx), ConfirmConversions=False, ReadOnly=True,
                                      AddToRecentFiles=False, Visible=False, NoEncodingDialog=True)
            try:
                # 打印导出本身会完成分页，避免在导出前强制多做一次全篇排版。
                doc.ExportAsFixedFormat(str(pdf), 17)
            finally:
                doc.Close(0)
        finally:
            word.Quit(0)
    finally:
        pythoncom.CoUninitialize()
    if not pdf.is_file() or not pdf.stat().st_size:
        raise RuntimeError("Word 没有生成预览文件。")


class PreviewCard(Card):
    """只展示转换结果，WebView2 不可用时仍可查看基础排版。"""

    def __init__(self, parent):
        super().__init__(parent)
        layout = wx.BoxSizer(wx.VERTICAL)
        bar = wx.BoxSizer(wx.HORIZONTAL)
        self.title = self.heading("转换结果")
        bar.Add(_page_icon(self), 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, self.FromDIP(8))
        bar.Add(self.title, 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, self.FromDIP(14))
        self.status = wx.StaticText(self, label="", style=wx.ST_NO_AUTORESIZE | wx.ST_ELLIPSIZE_END)
        self.status.SetFont(ui_font(9))
        self.status.SetForegroundColour(T.TEXT_MUTED)
        self.status.SetMinSize((1, -1))
        bar.Add(self.status, 1, wx.ALIGN_CENTER_VERTICAL)
        self.files = wx.Choice(self)
        self.files.SetFont(ui_font(9))
        self.files.SetMinSize((self.FromDIP(160), -1))
        self.files.Hide()
        bar.Add(self.files, 1, wx.ALIGN_CENTER_VERTICAL)
        # 批量预览显示文件选择器时，左右标题和内容区仍保持对齐。
        self.btn_link = FlatButton(self, "双向编辑", size=(-1, 28))
        self.btn_link.SetToolTip("开启连续预览，双击右侧内容编辑；退出后恢复 A4 分页")
        bar.Add(self.btn_link, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT, self.FromDIP(8))
        self.header_height = max(self.title.GetBestSize().height, self.files.GetBestSize().height,
                                 self.btn_link.GetBestSize().height)
        bar.SetMinSize((-1, self.header_height))
        layout.Add(bar, 0, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        self.separator(layout)

        self.view = None
        self._large_page = None
        self._pagination_script = None
        self._view_loaded = False
        self._pending_page = None
        self.pdf = None
        self.pdf_url = None
        self.book = wx.Simplebook(self)
        self.generation = 0
        self._page_label = "A4 快速预览"
        self.has_document = False
        self.on_copy = None
        edge = wx.html2.WebViewBackendEdge
        if wx.html2.WebView.IsBackendAvailable(edge):
            # 免安装版所在目录可能不可写，WebView2 缓存放到用户目录。
            os.environ.setdefault("WEBVIEW2_USER_DATA_FOLDER", os.path.join(
                os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "md2word", "WebView2"))
            try:
                self.view = wx.html2.WebView.New(self.book, backend=edge)
            except (RuntimeError, wx.wxAssertionError):
                pass
        self.basic = self.view is None
        self.btn_link.Enable(not self.basic)
        if self.basic:
            self.view = wx.html.HtmlWindow(self.book, style=wx.html.HW_SCROLLBAR_AUTO)
            self.view.SetStandardFonts(11)
            self.view.Bind(wx.EVT_CONTEXT_MENU, self._basic_menu)
        else:
            self.view.EnableContextMenu(True)
            self.view.AddScriptMessageHandler("previewBridge")
            self.view.Bind(wx.html2.EVT_WEBVIEW_SCRIPT_MESSAGE_RECEIVED, self._message)
            self.view.Bind(wx.html2.EVT_WEBVIEW_LOADED, self._paginate)
            self.view.Bind(wx.html2.EVT_WEBVIEW_NEWWINDOW, lambda event: event.Veto())
            self.view.Bind(wx.html2.EVT_WEBVIEW_NAVIGATING, self._on_navigate)
        self.book.AddPage(self.view, "A4 预览")
        layout.Add(self.book, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, 1)
        self.separator(layout)
        bottom = wx.BoxSizer(wx.HORIZONTAL)
        self.prev = FlatButton(self, "上一页", size=(-1, T.ACTION_H), icon="prev")
        self.next = FlatButton(self, "下一页", size=(-1, T.ACTION_H), icon="next")
        self.note = wx.StaticText(self, label="", style=wx.ST_ELLIPSIZE_END | wx.ALIGN_CENTER)
        self.note.SetFont(ui_font(9.5))
        self.note.SetForegroundColour(T.TEXT_MUTED)
        self.note.SetMinSize((self.FromDIP(96), -1))
        self.note.SetToolTip("A4 快速预览")
        self.btn_word = FlatButton(self, "Word 实际分页", size=(-1, T.ACTION_H))
        self.btn_word.SetToolTip("用本机 Microsoft Word 生成只读打印预览，检查实际分页")
        bottom.Add(self.prev, 0, wx.ALIGN_CENTER_VERTICAL)
        bottom.Add(self.note, 0, wx.ALIGN_CENTER_VERTICAL | wx.LEFT | wx.RIGHT, self.FromDIP(5))
        bottom.Add(self.next, 0, wx.ALIGN_CENTER_VERTICAL)
        bottom.AddStretchSpacer()
        bottom.AddSpacer(self.FromDIP(12))
        bottom.Add(self.btn_word, 0, wx.RIGHT, self.FromDIP(10))
        self.prev.Bind(wx.EVT_BUTTON, lambda evt: self._go(-1))
        self.next.Bind(wx.EVT_BUTTON, lambda evt: self._go(1))
        if self.basic:
            for control in (self.prev, self.next, self.btn_word):
                control.Hide()
        self.btn_export = FlatButton(self, "导出 Word", kind="primary", size=(-1, T.ACTION_H), icon="download")
        self.btn_export.Disable()
        bottom.Add(self.btn_export, 0)
        layout.Add(bottom, 0, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        self.SetSizer(layout)
        self.reset()

    def _basic_menu(self, _event):
        with wx.Menu() as menu:
            item = menu.Append(wx.ID_COPY, "复制")
            item.Enable(bool(self.view.SelectionToText()))
            menu.Append(wx.ID_SELECTALL, "全选")
            menu.Bind(wx.EVT_MENU, lambda e: self.on_copy(None, self.view.SelectionToText()),
                      id=wx.ID_COPY)
            menu.Bind(wx.EVT_MENU, lambda e: self.view.SelectAll(), id=wx.ID_SELECTALL)
            self.view.PopupMenu(menu)

    def _paginate(self, _event):
        self._view_loaded = True
        if self._pending_page is not None:
            page, self._pending_page = self._pending_page, None
            self._load_page(page)
            return
        if self._pagination_script is None:
            self._pagination_script = Path(resource_path("pagination.js")).read_text(encoding="utf-8-sig")
        self.view.RunScriptAsync(self._pagination_script)

    def _go(self, delta):
        if not self.basic:
            self.view.RunScriptAsync("window.mdPager?.go(%d)" % delta)

    def _message(self, event):
        try:
            msg = json.loads(event.GetString())
        except ValueError:
            return
        if not isinstance(msg, dict):
            return
        kind = msg.get("type")
        if kind in ("edit", "edit-ready", "math-preview", "edit-line", "edit-number"):
            self.on_edit_message(msg)
        elif kind == "pages" and self.book.GetSelection() == 0:
            index, count = msg["page"], msg["count"]
            self._page_label = "第 %d / %d 页" % (index, count)
            self.note.SetLabel(self._page_label)
            self.note.SetToolTip("A4 快速预览 · " + self._page_label)
            self.prev.Enable(index > 1)
            self.next.Enable(index < count)
        elif kind == "error":
            self.note.SetLabel("分页失败，已切换为连续预览")
        elif kind in ("copy", "text") and self.on_copy:
            snippet = msg.get("html")
            if kind == "copy" and snippet:
                rich = '<html><head><meta charset="utf-8"></head><body>' + snippet + '</body></html>'
                wx.CallAfter(self.on_copy, rich, None)
            elif msg.get("text"):
                wx.CallAfter(self.on_copy, None, msg["text"])

    def prepare_pdf_view(self):
        if self.pdf is None:
            self.pdf = wx.html2.WebView.New(self.book, backend=wx.html2.WebViewBackendEdge)
            self.pdf.EnableContextMenu(True)
            self.pdf.Bind(wx.html2.EVT_WEBVIEW_NEWWINDOW, lambda evt: evt.Veto())
            self.pdf.Bind(wx.html2.EVT_WEBVIEW_NAVIGATING, self._pdf_navigation)
            self.pdf.Bind(wx.html2.EVT_WEBVIEW_ERROR, self._pdf_error)
            self.book.AddPage(self.pdf, "Word 实际分页")

    def show_pdf(self, path):
        self.prepare_pdf_view()
        url = path.as_uri()
        self.book.ChangeSelection(1)
        self.prev.Hide()
        self.next.Hide()
        self.note.SetLabel("Word 打印预览")
        self.note.SetToolTip("复制可编辑公式请返回 A4 快速预览")
        self.status.SetLabel("Word 实际分页 · 打印预览")
        self.btn_word.SetLabel("返回 A4 预览")
        self.Layout()
        if url != self.pdf_url:
            self.pdf_url = url
            self.pdf.LoadURL(url)

    def _pdf_navigation(self, event):
        if event.GetURL().split("#")[0] in ("about:blank", self.pdf_url):
            event.Skip()
        else:
            event.Veto()

    def _pdf_error(self, event):
        if (self.book.GetSelection() == 1 and self.pdf_url and
                event.GetURL().split("#")[0] == self.pdf_url):
            self.pdf_url = None
            self.show_paper()
            self.status.SetLabel("无法加载 Word 打印预览，已返回 A4 预览")

    def show_paper(self):
        if self.book.GetSelection() == 1:
            self.book.ChangeSelection(0)
            self.prev.Show()
            self.next.Show()
            self.btn_word.SetLabel("Word 实际分页")
            self.note.SetLabel(self._page_label)
            self.status.SetLabel("A4 快速预览")
            self.Layout()

    def _on_navigate(self, event):
        url = event.GetURL()
        if (url == "about:blank" or url.startswith("data:text/html") or
                (self._large_page and url == self._large_page.as_uri())):
            event.Skip()
        else:
            event.Veto()

    def display(self, page, status):
        self.generation += 1
        self.show_paper()
        self.prev.Disable()
        self.next.Disable()
        self.has_document = "<main>" in page
        self.btn_word.Enable(not self.basic and self.has_document)
        self._page_label = "基础预览 · 公式以 TeX 显示" if self.basic else "A4 快速预览"
        self.note.SetLabel(self._page_label)
        self.status.SetLabel(status)
        if self.basic:
            self.view.SetPage(page)
            self.view.Scroll(0, 0)
        elif self.generation > 1 and not self._view_loaded:
            # 首次初始化可能晚于 Pandoc，先保留最新一次请求，避免被初始空页覆盖。
            self._pending_page = page
        else:
            self._load_page(page)

    def _load_page(self, page):
        # 每个 Unicode 字符最多占 4 个 UTF-8 字节，小文档不必重复编码。
        if len(page) < 475_000 or (len(page) < 1_900_000 and len(page.encode("utf-8")) < 1_900_000):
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
        self.display(preview_page(None, self.basic), "")


class MainFrame(WorkspaceTools, wx.Frame):
    def __init__(self):
        super().__init__(None, title=APP_TITLE)
        self.pandoc = find_pandoc()
        # entries: [{"path": abspath, "rel": 相对子目录(用于保留结构，可为 "")}]
        self.entries = []
        self._entry_paths = set()
        self.busy = False
        self.last_outputs = []   # 本次成功生成的 .docx 路径
        self._dst_by_src = {}    # 源文件 -> 输出文件
        self._preview_request = None
        self._preview_running = False
        self._preview_input = None
        self._batch_copy_text = None
        self._word_cache = None
        self._word_task = None
        self._word_lock = threading.Lock()
        self._word_timer = wx.Timer(self)
        self.Bind(wx.EVT_TIMER, self._word_tick, self._word_timer)
        self.init_tools()
        self._copy_serial = 0
        self._selection_lock = threading.Lock()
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
        panel = wx.Panel(self, style=wx.TAB_TRAVERSAL | wx.CLIP_CHILDREN)
        panel.SetBackgroundColour(T.BG)

        # 工具栏横跨两栏，中间留给浮动提示，切换页面不影响卡片位置。
        root = wx.BoxSizer(wx.VERTICAL)
        tabs = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_layout = FlatButton(panel, "排版设置")
        self.btn_layout.SetToolTip(self.layout.preset)
        self.btn_check = FlatButton(panel, "公式检查")
        tabs.Add(self.btn_layout, 0, wx.RIGHT, self.FromDIP(8))
        tabs.Add(self.btn_check)
        tabs.AddStretchSpacer()
        self.btn_preview = FlatButton(panel, "格式预览", kind="primary", segment="left")
        self.btn_batch = FlatButton(panel, "批量转换与设置", segment="right")
        tabs.Add(self.btn_preview)
        tabs.Add(self.btn_batch)
        root.Add(tabs, 0, wx.EXPAND | wx.TOP | wx.LEFT | wx.RIGHT, self.FromDIP(12))
        root.AddSpacer(self.FromDIP(12))
        outer = wx.BoxSizer(wx.HORIZONTAL)

        # 左右两栏使用相同的标题栏、分隔线和底部工具栏高度。
        left_card = Card(panel)
        lc = wx.BoxSizer(wx.VERTICAL)
        input_bar = wx.BoxSizer(wx.HORIZONTAL)
        self.input_title = left_card.heading("Markdown 输入")
        input_bar.Add(_page_icon(left_card), 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, self.FromDIP(8))
        input_bar.Add(self.input_title, 1, wx.ALIGN_CENTER_VERTICAL)
        self.btn_insert = FlatButton(left_card, "插入 ▾", size=(-1, 28))
        input_bar.Add(self.btn_insert, 0, wx.ALIGN_CENTER_VERTICAL)
        lc.Add(input_bar, 0, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        left_card.separator(lc)
        self.txt_md = MarkdownEditor(left_card, ui_font(11), mono_font(10))
        lc.Add(self.txt_md, 1, wx.EXPAND | wx.LEFT | wx.RIGHT, 1)
        left_card.separator(lc)
        md_tools = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_md_clear = FlatButton(left_card, "清空", size=(-1, T.ACTION_H))
        self.btn_md_paste = FlatButton(left_card, "粘贴", size=(-1, T.ACTION_H))
        md_tools.Add(self.btn_md_clear, 0, wx.RIGHT, self.FromDIP(10))
        md_tools.Add(self.btn_md_paste)
        md_tools.AddStretchSpacer()
        self.btn_md_convert = FlatButton(
            left_card, "转换并复制", kind="primary", size=(-1, T.ACTION_H), icon="copy")
        self.btn_md_convert.SetToolTip("转换并复制到剪贴板，包含可编辑的 Word 公式")
        md_tools.Add(self.btn_md_convert, 0, wx.LEFT, self.FromDIP(8))
        lc.Add(md_tools, 0, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        left_card.SetSizer(lc)
        outer.Add(left_card, 2, wx.EXPAND | wx.LEFT, self.FromDIP(12))

        # 右栏：格式预览 / 文件批量转换
        self.pages = wx.Simplebook(panel)
        self.preview = PreviewCard(self.pages)
        input_bar.SetMinSize((-1, self.preview.header_height))
        self.pages.AddPage(self.preview, "格式预览")
        batch = wx.ScrolledWindow(self.pages, style=wx.HSCROLL | wx.VSCROLL | wx.BORDER_NONE)
        batch.SetScrollRate(12, 12)
        batch.SetBackgroundColour(T.BG)
        right = wx.BoxSizer(wx.VERTICAL)

        # --- 待转换文件 ---
        files_card = Card(batch)
        fc = wx.BoxSizer(wx.VERTICAL)
        files_head = wx.BoxSizer(wx.HORIZONTAL)
        files_head.Add(files_card.heading("待转换文件"))
        files_head.AddStretchSpacer()
        self.chk_recursive = self._checkbox(files_card, "递归子文件夹", checked=True)
        files_head.Add(self.chk_recursive, 0, wx.ALIGN_CENTER_VERTICAL)
        fc.Add(files_head, 0, wx.EXPAND)

        bar = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_add_files = FlatButton(files_card, "添加文件…")
        self.btn_add_dir = FlatButton(files_card, "添加文件夹…")
        self.btn_remove = FlatButton(files_card, "移除选中")
        self.btn_clear = FlatButton(files_card, "清空列表")
        bar.Add(self.btn_add_files, 0, wx.RIGHT, self.FromDIP(8))
        bar.Add(self.btn_add_dir, 0, wx.RIGHT, self.FromDIP(8))
        bar.AddStretchSpacer()
        bar.AddSpacer(self.FromDIP(8))
        bar.Add(self.btn_remove, 0, wx.RIGHT, self.FromDIP(8))
        bar.Add(self.btn_clear, 0)
        fc.Add(bar, 0, wx.EXPAND | wx.TOP, 12)

        self.list = wx.dataview.DataViewListCtrl(
            files_card, style=wx.dataview.DV_SINGLE | wx.dataview.DV_ROW_LINES)
        self.list.SetBackgroundColour(T.SURFACE)
        self.list.SetFont(ui_font(9.5))
        self.list.SetMinSize((1, self.FromDIP(135)))
        self.list.AppendTextColumn("文件名", width=210)
        self.list.AppendTextColumn("所在目录", width=380)
        self.list.AppendTextColumn("状态", width=100)
        self.list.Bind(wx.EVT_SIZE, self._fit_file_columns)
        try:
            self.list.SetAlternateRowColour(T.ROW_ALT)
        except Exception:
            pass
        fc.Add(self.list, 1, wx.EXPAND | wx.TOP, 12)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(fc, 1, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        files_card.SetSizer(wrap)
        right.Add(files_card, 1, wx.EXPAND)

        # --- 转换选项 ---
        opt_card = Card(batch)
        oc = wx.BoxSizer(wx.VERTICAL)
        options_head = wx.BoxSizer(wx.HORIZONTAL)
        options_head.Add(opt_card.heading("转换选项"), 0, wx.ALIGN_CENTER_VERTICAL)
        options_head.AddStretchSpacer()
        self.btn_advanced = FlatButton(opt_card, "高级选项", size=(-1, 28))
        self.btn_advanced.SetToolTip("输入格式、参考样式和 Pandoc 额外参数")
        options_head.Add(self.btn_advanced)
        oc.Add(options_head, 0, wx.EXPAND)

        output = wx.BoxSizer(wx.HORIZONTAL)
        output.Add(self._field_label(opt_card, "输出目录"), 0, wx.ALIGN_CENTER_VERTICAL | wx.RIGHT, 10)
        self._out_field = TextField(opt_card, hint="选择输出目录，或勾选下方选项")
        self.txt_outdir = self._out_field.text
        output.Add(self._out_field, 1, wx.EXPAND | wx.RIGHT, 10)
        self.btn_outdir = FlatButton(opt_card, "浏览…", size=(78, 32))
        output.Add(self.btn_outdir)
        oc.Add(output, 0, wx.EXPAND | wx.TOP, 10)

        grid = wx.FlexGridSizer(cols=3, vgap=10, hgap=10)
        grid.AddGrowableCol(1, 1)
        grid.Add(self._field_label(opt_card, "输入格式"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._from_field = TextField(opt_card, hint="留空自动识别，默认 Markdown")
        self.txt_from = self._from_field.text
        grid.Add(self._from_field, 1, wx.EXPAND)
        grid.Add(self._blank(opt_card), 0)

        grid.Add(self._field_label(opt_card, "参考样式 docx"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._ref_field = TextField(opt_card, hint="可选：用某个 .docx 作为样式模板")
        self.txt_ref = self._ref_field.text
        grid.Add(self._ref_field, 1, wx.EXPAND)
        self.btn_ref = FlatButton(opt_card, "浏览…", size=(78, 32))
        grid.Add(self.btn_ref, 0)

        grid.Add(self._field_label(opt_card, "Pandoc 参数"), 0, wx.ALIGN_CENTER_VERTICAL)
        self._extra_field = TextField(opt_card, hint="可选：例如 --number-sections")
        self.txt_extra = self._extra_field.text
        grid.Add(self._extra_field, 1, wx.EXPAND)
        grid.Add(self._blank(opt_card), 0)

        oc.Add(grid, 0, wx.EXPAND | wx.TOP, 10)
        oc.Hide(grid)

        def toggle_options(_event):
            expanded = not oc.IsShown(grid)
            oc.Show(grid, expanded)
            self.btn_advanced.SetLabel("收起选项" if expanded else "高级选项")
            opt_card.InvalidateBestSize()
            batch.FitInside()
            batch.Layout()
            opt_card.Layout()

        self.btn_advanced.Bind(wx.EVT_BUTTON, toggle_options)

        self.chk_math = self._checkbox(
            opt_card, "LaTeX 公式 → Word 原生公式（\\tag 编号右对齐）", checked=True)
        oc.Add(self.chk_math, 0, wx.TOP, 10)

        chkrow = wx.FlexGridSizer(cols=2, vgap=8, hgap=22)
        self.chk_to_source = self._checkbox(opt_card, "输出到源文件所在目录")
        self.chk_keep_struct = self._checkbox(opt_card, "保留相对目录结构")
        self.chk_overwrite = self._checkbox(opt_card, "覆盖已存在的文件")
        self.chk_toc = self._checkbox(opt_card, "生成目录 (--toc)")
        for c in (self.chk_to_source, self.chk_keep_struct,
                  self.chk_overwrite, self.chk_toc):
            chkrow.Add(c)
        oc.Add(chkrow, 0, wx.TOP, 8)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(oc, 1, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        opt_card.SetSizer(wrap)
        right.Add(opt_card, 0, wx.EXPAND | wx.TOP, 12)

        # --- 转换动作与日志 ---
        run_card = Card(batch)
        rc = wx.BoxSizer(wx.VERTICAL)

        actions = wx.BoxSizer(wx.HORIZONTAL)
        self.btn_convert = FlatButton(run_card, "开始转换", kind="primary", size=(112, 32))
        self.btn_retry = FlatButton(run_card, "重试失败")
        self.btn_retry.Disable()
        self._failed_jobs = []
        self.btn_retry.Bind(wx.EVT_BUTTON, lambda _: self.on_convert(None, retry=True))
        self.btn_copy = FlatButton(run_card, "复制内容", size=(96, 32))
        self.btn_open = FlatButton(run_card, "打开输出目录", size=(116, 32))
        self.btn_copy.Enable(False)
        self.btn_open.Enable(False)
        actions.Add(self.btn_convert, 0, wx.RIGHT, 10)
        actions.Add(self.btn_retry, 0, wx.RIGHT, 8)
        actions.Add(self.btn_copy, 0, wx.RIGHT, 10)
        actions.Add(self.btn_open, 0, wx.RIGHT, 18)
        self.gauge = ProgressBar(run_card, size=(-1, 6))
        actions.Add(self.gauge, 1, wx.ALIGN_CENTER_VERTICAL)
        rc.Add(actions, 0, wx.EXPAND)

        self._log_field = TextField(run_card, multiline=True, readonly=True, mono=True)
        self.log_ctrl = self._log_field.text
        self._log_field.SetMinSize((-1, self.FromDIP(64)))
        rc.Add(self._log_field, 0, wx.EXPAND | wx.TOP, 12)

        wrap = wx.BoxSizer(wx.VERTICAL)
        wrap.Add(rc, 1, wx.EXPAND | wx.ALL, self.FromDIP(T.PAD))
        run_card.SetSizer(wrap)
        right.Add(run_card, 0, wx.EXPAND | wx.TOP, 12)

        batch.SetSizer(right)
        self.pages.AddPage(batch, "批量转换与设置")
        # 批量页由滚动区域承载，避免它的最小宽度挤占 Markdown 编辑区。
        self.pages.SetMinSize((self.preview.GetBestSize().width, 1))
        outer.Add(self.pages, 3, wx.EXPAND | wx.LEFT | wx.RIGHT, self.FromDIP(12))
        root.Add(outer, 1, wx.EXPAND | wx.BOTTOM, self.FromDIP(12))
        panel.SetSizer(root)
        self.notice = CopyNotice(panel, self.btn_preview)
        min_width = lc.GetMinSize().width + self.preview.GetBestSize().width + self.FromDIP(36)
        self.SetMinClientSize((max(self.FromDIP(784), min_width), self.FromDIP(460)))
        initial = self.FromDIP(wx.Size(1280, 820))
        initial.DecTo(wx.Display(self).GetClientArea().GetSize())
        self.SetSize(initial)

        # --- 事件绑定 ---
        self.btn_preview.Bind(wx.EVT_BUTTON, lambda evt: self._show_page(0))
        self.btn_batch.Bind(wx.EVT_BUTTON, lambda evt: self._show_page(1))
        self.preview.files.Bind(wx.EVT_CHOICE, self._preview_selected_file)
        self.preview.btn_export.Bind(wx.EVT_BUTTON, self.on_export_word)
        self.preview.btn_word.Bind(wx.EVT_BUTTON, self.on_word_preview)
        self.preview.on_copy = self._copy_selection
        self.btn_layout.Bind(wx.EVT_BUTTON, self.on_layout)
        self.btn_check.Bind(wx.EVT_BUTTON, self.on_inspect)
        self.btn_insert.Bind(wx.EVT_BUTTON, self.on_insert)
        self.preview.btn_link.Bind(wx.EVT_BUTTON, self.on_link)
        self.preview.on_edit_message = self.on_edit_message
        for field in (self.txt_ref, self.txt_from, self.txt_extra):
            field.Bind(wx.EVT_TEXT, self._settings_changed)
        for field in (self.chk_math, self.chk_toc):
            field.Bind(wx.EVT_CHECKBOX, self._settings_changed)
        # STC_CHANGE 也会在延迟着色时发出，若据此重绘会中断右侧编辑。
        self.txt_md.Bind(stc.EVT_STC_MODIFIED, self._input_changed)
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
    def _fit_file_columns(self, event):
        event.Skip()
        available = self.list.GetClientSize().width - wx.SystemSettings.GetMetric(wx.SYS_VSCROLL_X)
        if available < 200:
            return
        status = min(available // 4, self.FromDIP(122))
        name = (available - status) * 2 // 5
        for i, width in enumerate((name, available - name - status, status)):
            col = self.list.GetColumn(i)
            if col.GetWidth() != width:
                col.SetWidth(width)

    def _show_page(self, index):
        self.pages.ChangeSelection(index)
        self.btn_preview.SetPrimary(index == 0)
        self.btn_batch.SetPrimary(index == 1)

    def _input_changed(self, evt):
        evt.Skip()
        if self._patching or not (evt.GetModificationType() &
                                 (stc.STC_MOD_INSERTTEXT | stc.STC_MOD_DELETETEXT)):
            return
        if self.txt_md.IsEmpty():
            self._number_overrides.clear()
        if self._linked:
            self._update_export_button()
            self.queue_refresh()
            return
        self._stop_refresh()
        self._discard_word_preview()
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
                self.preview.btn_word.Enable(not self.busy and not self.preview.basic and
                                             self.txt_md.GetValue() == self._preview_input)

    def _preview_selected_file(self, _evt=None):
        index = self.preview.files.GetSelection()
        if index == wx.NOT_FOUND:
            return
        self._discard_word_preview()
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
                         args=(self._preview_request, self.preview.basic, self.layout), daemon=True).start()

    def _read_preview(self, request, basic, settings):
        try:
            proc = subprocess.run(
                [self.pandoc, request[0], "-f", "docx", "-t", "html", "--mathml"],
                capture_output=True, text=True, encoding="utf-8", errors="replace",
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), timeout=45)
            if proc.returncode:
                raise RuntimeError(proc.stderr.strip() or "无法读取文档")
            page = preview_page(embed_images(proc.stdout, request[0]), basic, settings)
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
        if error:
            self.log("预览失败：%s" % error, T.ERR)
            self.preview.display("", "预览失败，请查看转换日志")
        else:
            self.preview.display(page, "Word 文档   %d / %d" %
                                 (request[1] + 1, len(self.last_outputs)))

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
        if path in self._entry_paths:
            return False
        self._entry_paths.add(path)
        self.entries.append({"path": path, "rel": rel})
        self.list.AppendItem([os.path.basename(path), os.path.dirname(path), "待转换"])
        return True

    def _set_busy(self, busy):
        self.busy = busy
        if busy:
            if self._linked:
                self.preview.reset()
                self._preview_input = None
            self.set_linked(False)
        self.preview.btn_link.Enable(not busy and not self.preview.basic)
        self.btn_retry.Enable(not busy and bool(self._failed_jobs))
        if busy:
            self.notice.dismiss()
        for w in (self.btn_layout, self.btn_check, self.btn_insert, self.btn_add_files, self.btn_add_dir, self.btn_remove,
                  self.btn_clear, self.btn_convert, self.btn_md_convert,
                  self.btn_md_clear, self.btn_md_paste):
            w.Enable(not busy)
        self.chk_recursive.Enable(not busy)
        self.preview.files.Enable(not busy)
        self.preview.btn_word.Enable(not busy and not self.preview.basic and self.preview.has_document
                                     and (self._preview_input is None or
                                          self._preview_input == self.txt_md.GetValue()))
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
                    if self._is_md(fn) and os.path.isfile(full):
                        if self._add_entry(full, ""):
                            added += 1
            self.log("从文件夹添加 %d 个文件。" % added)
        dlg.Destroy()

    def on_remove(self, _evt):
        idx = self.list.GetSelectedRow()
        if idx == wx.NOT_FOUND or idx < 0 or idx >= len(self.entries):
            return
        self.btn_retry.Disable()
        self._failed_jobs = []
        self.list.DeleteItem(idx)
        self._entry_paths.discard(self.entries.pop(idx)["path"])

    def on_clear(self, _evt):
        self.btn_retry.Disable()
        self._failed_jobs = []
        if self.preview.files.GetCount():
            self._preview_request = None
            self._discard_word_preview()
            self.preview.reset()
        self.list.DeleteAllItems()
        self.entries.clear()
        self._entry_paths.clear()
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
    def _common_pandoc_opts(self, *, from_input=True, linked=False):
        """粘贴预览和直接导出共用的 Pandoc 选项（在界面线程里取值）。"""
        opts = Options(self.layout)
        opts.equations = EquationPlan(self._number_overrides if from_input else None, linked)
        from_fmt = self._resolve_from_format()
        if from_fmt:
            opts += ["-f", from_fmt]
        if self.chk_toc.GetValue():
            opts += ["--toc"]
        opts += ["--lua-filter", self._ensure_layout_filter()]
        extra = self.txt_extra.GetValue().strip()
        if extra:
            opts += safe_extra(self._split_args(extra))
        return opts

    def _run_pandoc_html(self, src, opts):
        """把单个 md 源文件转成带 MathML 的完整 HTML（在后台线程调用）。"""
        cmd = [self.pandoc, src, "-t", "html", "--standalone", "--mathml", "--wrap=none"] + opts
        cfg = getattr(opts, "layout", DEFAULT)
        proc = _run_markdown_conversion(cmd, settings=cfg, equations=getattr(opts, "equations", None))
        warning = checked_result(proc)
        if warning:
            self.log(warning, T.SKIP)
        folder = next((a.split("=", 1)[1] for a in opts if a.startswith("--resource-path=")), None)
        return embed_images(_normalize_equation_tables_html(proc.stdout), src, folder or cfg.resource)

    def _start_rich_copy(self, sources, cleanup_dir=None, button=None):
        self._copy_serial += 1
        self._cancel_word_task()
        try:
            opts = self._common_pandoc_opts(from_input=button is self.btn_md_convert)
        except (ValueError, OSError) as exc:
            if cleanup_dir:
                shutil.rmtree(cleanup_dir, ignore_errors=True)
            self.notice.notify(str(exc), ok=False)
            return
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
                merged_source(src) for src in sources)
            for src in sources:
                docs.append(self._run_pandoc_html(src, opts))
            merged = _merge_html_docs(docs)
            try:
                rich, page = copy_and_preview(merged, basic, opts.layout)
            except Exception as ex:
                rich = clipboard_html(merged, opts.layout)
                self.log("预览失败：%s" % ex, T.ERR)
                page = None
            plain = _html_to_text(rich)
            data = _build_cf_html(rich)
        except Exception as ex:
            wx.CallAfter(self._copy_done, None, str(ex))
            return
        finally:
            if cleanup_dir:
                shutil.rmtree(cleanup_dir, ignore_errors=True)
        wx.CallAfter(self._copy_done, (data, plain, page, batch_text), None)

    def _copy_done(self, payload, err, retry=0):
        if not self:
            return
        if payload:
            data, plain, page, batch_text = payload
            copied = self._set_clipboard_rich(data, plain)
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
        self._discard_word_preview()
        self._preview_input = converted_input
        self._batch_copy_text = batch_text
        self.preview.files.Clear()
        self.preview.files.Hide()
        self.preview.Layout()
        self._update_export_button()
        status = "已复制 · Word 保留源格式（依次按 Alt、H、V、K）" if copied else "已转换，复制失败"
        if converted_input is not None and converted_input != self.txt_md.GetValue():
            status = "输入已修改，请重新转换"
        self.preview.display(page or "", status if page else "预览失败，请查看转换日志")
        if converted_input is not None and converted_input != self.txt_md.GetValue():
            self.preview.btn_word.Disable()
        self._show_page(0)
        if copied:
            self.notice.notify("转换成功，已复制到剪贴板")
        else:
            self.notice.notify("转换成功，复制失败，请重试", ok=False)

    def _copy_selection(self, rich, plain):
        """菜单与 Ctrl+C 复用同一条复制路径。只重试最近一次请求。"""
        if not self:
            return
        self._copy_serial += 1
        serial, generation = self._copy_serial, self.preview.generation

        def write(data, text, attempt=0):
            if not self or serial != self._copy_serial or generation != self.preview.generation:
                return
            if self._set_clipboard_rich(data, text):
                self.preview.status.SetLabel("已复制到剪贴板")
                self.notice.notify("已复制到剪贴板")
            elif attempt < 4:
                wx.CallLater(60 * (attempt + 1), write, data, text, attempt + 1)
            else:
                self.preview.status.SetLabel("剪贴板正忙，请重新复制")
                self.notice.notify("剪贴板正忙，请重新复制", ok=False)

        def prepare_selection():
            # 连续复制大选区时，取消排队的过期请求，避免同时编码多份长文。
            with self._selection_lock:
                if serial != self._copy_serial:
                    return
                data = _build_cf_html(rich)
                text = plain if plain is not None else _html_to_text(rich)
            wx.CallAfter(write, data, text)

        if not rich:
            write(None, plain)
        elif len(rich) < 32768:
            write(_build_cf_html(rich), plain if plain is not None else _html_to_text(rich))
        else:
            threading.Thread(target=prepare_selection, daemon=True).start()

    def _set_clipboard_rich(self, data, plain):
        """主线程只提交已编码的 CF_HTML 和纯文本。"""
        if not wx.TheClipboard.Open():
            return False
        try:
            composite = wx.DataObjectComposite()
            if data:
                html_obj = wx.CustomDataObject(wx.DataFormat("HTML Format"))
                html_obj.SetData(data)
                composite.Add(html_obj, True)
            composite.Add(wx.TextDataObject(plain), not data)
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
        self.txt_md.SelectAll()
        self.txt_md.ReplaceSelection("")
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
        self.txt_md.ReplaceSelection(text)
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

        tmpdir = None
        try:
            tmpdir = tempfile.mkdtemp(prefix="md2word_")
            md_path = os.path.join(tmpdir, "input.md")
            Path(md_path).write_text(md, encoding="utf-8")
        except OSError as ex:
            if tmpdir:
                shutil.rmtree(tmpdir, ignore_errors=True)
            self.log(str(ex), T.ERR)
            self.notice.notify("无法写入临时目录，请检查磁盘空间和权限", ok=False)
            return
        self._start_rich_copy([md_path], cleanup_dir=tmpdir, button=self.btn_md_convert)

    def _update_export_button(self):
        file_selected = self.preview.files.GetSelection() != wx.NOT_FOUND
        batch = file_selected or self._batch_copy_text is not None
        btn = self.preview.btn_export
        btn.Enable(not self.busy and (batch or not self.txt_md.IsEmpty()))
        hint = "另存当前预览的 Word 文档" if batch else "将左侧最新内容保存为 Word 文档"
        if btn.GetToolTipText() != hint:
            btn.SetToolTip(hint)

    def _discard_word_preview(self):
        self._cancel_word_task()
        self.preview.show_paper()
        if self.preview.pdf_url:
            self.preview.pdf_url = None
            self.preview.pdf.LoadURL("about:blank")
        self._word_cache = None

    def _settings_changed(self, event):
        event.Skip()
        if self._linked:
            self.queue_refresh()
        elif self.preview.files.GetSelection() == wx.NOT_FOUND:
            self._stop_refresh()
            self._preview_input = None
        if (self._word_cache or self._word_task) and self.preview.files.GetSelection() == wx.NOT_FOUND:
            self._discard_word_preview()
            self.preview.status.SetLabel("排版设置已修改，请重新核对分页")

    def _word_request(self):
        """实际分页和导出必须使用同一份 Markdown、模板及选项。"""
        index = self.preview.files.GetSelection()
        source = self.last_outputs[index] if index != wx.NOT_FOUND else None
        from_input = source is None and self._batch_copy_text is None
        markdown = self.txt_md.GetValue() if from_input else self._batch_copy_text
        opts = []
        ref = None
        if not source:
            if not markdown or not markdown.strip():
                raise ValueError("请先输入 Markdown 内容。")
            if not self.pandoc:
                raise ValueError("未找到 Pandoc，无法生成文档。")
            opts = self._common_pandoc_opts(from_input=from_input)
            ref = self.txt_ref.GetValue().strip()
            if ref:
                opts += ["--reference-doc", ref]
        stamp = None
        if source or ref:
            info = Path(source or ref).stat()
            stamp = (info.st_size, info.st_mtime_ns)
        key = (self.preview.generation, source, markdown, tuple(opts), stamp, self.layout,
               tuple(sorted(self._number_overrides.items())) if from_input else ())
        return key, source, markdown, opts, from_input

    def on_word_preview(self, _evt):
        if self.busy or self.preview.basic:
            return
        if self._word_task:
            self._cancel_word_task()
            self.preview.status.SetLabel("已取消预览 · 当前为 A4 快速预览")
            return
        if self.preview.book.GetSelection() == 1:
            self.preview.show_paper()
            return
        try:
            key, source, markdown, opts, from_input = self._word_request()
            if from_input and self._preview_input != markdown:
                self.preview.status.SetLabel("输入已修改，请重新转换")
                return
            if self._word_cache and self._word_cache[0] == key:
                self.preview.show_pdf(Path(self._word_cache[1].name) / "preview.pdf")
                return
        except (OSError, ValueError) as ex:
            wx.MessageBox(str(ex), "实际分页", wx.OK | wx.ICON_ERROR)
            return
        self._discard_word_preview()
        self._word_task = task = threading.Event()
        self._word_started = time.monotonic()
        self.preview.btn_word.SetLabel("取消预览")
        self.preview.status.SetLabel("正在准备 Word 文档，可继续使用 A4 预览…")
        self._word_timer.Start(1000)
        threading.Thread(target=self._word_worker, args=(task, key, source, markdown, opts),
                         daemon=True).start()
        wx.CallAfter(self._prepare_view, task)

    def _prepare_view(self, task):
        if self and self._word_task is task:
            self.preview.prepare_pdf_view()

    def _cancel_word_task(self):
        # Word 可能正在执行不可中断的 COM 调用。只撤销本次请求，不结束用户的 Word。
        if self._word_task:
            self._word_task.set()
            self._word_task = None
            self._word_timer.Stop()
            self.preview.btn_word.SetLabel("Word 实际分页")

    def _word_tick(self, _evt):
        if self._word_task and not self.busy:
            elapsed = int(time.monotonic() - self._word_started)
            self.preview.status.SetLabel("Word 后台排版中 · %d 秒 · 可继续翻页、复制或导出" % elapsed)

    def _word_worker(self, task, key, source, markdown, opts):
        temp = None
        try:
            with self._word_lock:
                if task.is_set():
                    return
                temp = tempfile.TemporaryDirectory(prefix="md2word_print_", ignore_cleanup_errors=True)
                folder = Path(temp.name)
                docx = folder / "preview.docx"
                _export_docx(docx, source=source, markdown=markdown, pandoc=self.pandoc, opts=opts)
                if task.is_set():
                    return
                _word_pdf(docx, folder / "preview.pdf")
        except Exception as ex:
            if not task.is_set():
                wx.CallAfter(self._word_ready, task, key, None, str(ex))
        else:
            if not task.is_set():
                wx.CallAfter(self._word_ready, task, key, temp, None)

    def _word_ready(self, task, key, temp, error):
        if not self or self._word_task is not task:
            return
        self._cancel_word_task()
        try:
            current = self._word_request()[0]
        except (OSError, ValueError):
            current = None
        if key != current:
            self.preview.status.SetLabel("内容或设置已变化，请重新预览")
            return
        if error is not None:
            self.log("Word 实际分页失败：" + error, COL_STATUS_ERR)
            self.preview.status.SetLabel("实际分页不可用，当前为 A4 快速预览")
            self.preview.status.SetToolTip("需安装并能启动 Microsoft Word。\n" + error)
            return
        self._word_cache = (key, temp)
        if not self.busy and self.pages.GetSelection() == 0:
            self.preview.show_pdf(Path(temp.name) / "preview.pdf")
        else:
            self.preview.status.SetLabel("排版完成，点击「Word 实际分页」查看")

    def on_export_word(self, _evt):
        if self.busy:
            return
        try:
            key, source, markdown, opts, from_input = self._word_request()
        except (OSError, ValueError) as ex:
            wx.MessageBox(str(ex), "导出 Word", wx.OK | wx.ICON_ERROR)
            return
        cache = self._word_cache
        if cache and cache[0] != key:
            self._discard_word_preview()
            self.preview.status.SetLabel("文档或模板已变化，请重新核对分页")
            return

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
        refresh = from_input and self._preview_input != markdown
        threading.Thread(target=self._export_worker,
                         args=(dst, source, markdown, opts, from_input, refresh, self.preview.basic, cache),
                         daemon=True).start()

    def _export_worker(self, dst, source, markdown, opts, from_input, refresh, basic, cache=None):
        def render(src):
            # 复用原始 Markdown，避免回读 DOCX 时给列表续段添加额外的项目符号。
            try:
                return preview_page(self._run_pandoc_html(src, opts), basic, opts.layout)
            except Exception as ex:
                self.log("文档已导出，预览失败：%s" % ex, T.ERR)
                return ""

        error = page = None
        if cache:
            # 让工作线程持有临时目录，避免导出时编辑输入框导致文件被回收。
            source = Path(cache[1].name) / "preview.docx"
        try:
            page = _export_docx(dst, source=source, markdown=markdown, pandoc=self.pandoc,
                                opts=opts, render=render if refresh else None)
        except PermissionError:
            error = "文件可能正在使用，或没有写入权限。请关闭占用文件的程序或选择其他位置。"
        except Exception as ex:
            error = str(ex)
        wx.CallAfter(self._export_done, dst, markdown, from_input, page, error)

    def _export_done(self, dst, markdown, from_input, page, error):
        if not self:
            return
        self.preview.btn_export.SetLabel("导出 Word")
        self._set_busy(False)
        if error:
            wx.MessageBox(f"{error}\n\n{dst}", "导出失败", wx.OK | wx.ICON_ERROR)
            return
        self._export_dir = str(dst.parent)
        self.log("✓ 已导出 Word 文档：" + str(dst), COL_STATUS_OK)
        self.notice.notify("Word 文档已导出")
        status = self.preview.status
        status.SetToolTip(str(dst))
        if from_input and self.txt_md.GetValue() != markdown:
            status.SetLabel("已导出，后续修改尚未保存")
            return
        if page is not None:
            self._preview_input = markdown if page else None
            self.preview.display(page, "已导出 · " + dst.name if page else "已导出，预览加载失败")
        else:
            status.SetLabel("已导出 · " + dst.name)

    def on_close(self, evt):
        if self.busy:
            if wx.MessageBox("转换正在进行中，确定要退出吗？", "确认",
                             wx.YES_NO | wx.ICON_QUESTION) != wx.YES:
                return
        self._stop_refresh()
        self._discard_word_preview()
        evt.Skip()

    # ------------------------------------------------------------ 转换逻辑 --
    def _effective_base_outdir(self):
        """用于“打开输出目录”的基准目录。"""
        if self.chk_to_source.GetValue():
            return os.path.dirname(self.entries[0]["path"]) if self.entries else ""
        return self.txt_outdir.GetValue().strip()

    def on_convert(self, _evt, retry=False):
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

        try:
            jobs = self._build_jobs(to_source, outdir, ref)
        except (ValueError, OSError) as exc:
            self.notice.notify(str(exc), ok=False)
            return
        if retry:
            jobs = [j for j in jobs if j["src"] in self._failed_jobs]
            if not jobs:
                return
        self._failed_jobs = []
        self._preview_request = None
        self._discard_word_preview()
        self._preview_input = None
        self._batch_copy_text = None
        self.preview.reset()
        if not retry:
            self.last_outputs = []
            self._dst_by_src.clear()
        self._dst_by_src.update({j["src"]: j["dst"] for j in jobs})
        self.btn_copy.Enable(False)

        self._set_busy(True)
        self.gauge.SetValue(0)
        self.gauge.SetRange(len(jobs))
        self.log_ctrl.Clear()
        self.log("开始转换，共 %d 个文件…" % len(jobs), COL_STATUS_OK)
        self.log("输入格式：%s" % (self._resolve_from_format() or "自动识别"), COL_STATUS_OK)
        for job in jobs:
            if job.get("renamed"):
                self.log("同名文件自动改名：" + job["src"] + " → " + job["dst"], T.SKIP)
        threading.Thread(target=self._worker, args=(jobs, self.last_outputs.copy()), daemon=True).start()

    def _ensure_layout_filter(self):
        """预览、复制及导出都去掉分隔线，公式处理由用户选项控制。"""
        math_enabled = self.chk_math.GetValue()
        name = "md2word_layout_math.lua" if math_enabled else "md2word_layout.lua"
        if not hasattr(self, "_filter_dir"):
            self._filter_dir = tempfile.TemporaryDirectory(prefix="md2word_lua_", ignore_cleanup_errors=True)
        path = os.path.join(self._filter_dir.name, name)
        if not os.path.isfile(path):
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
                cmd += safe_extra(self._split_args(extra))

            jobs.append({"idx": i, "src": src, "dst": dst, "cmd": cmd,
                         "overwrite": overwrite, "settings": self.layout})
        assign_destinations(jobs)
        return jobs

    @staticmethod
    def _split_args(text):
        import shlex
        try:
            return shlex.split(text, posix=not sys.platform.startswith("win"))
        except ValueError:
            # 回退到简单空白切分
            return text.split()

    def _worker(self, jobs, previous=()):
        ok = skip = fail = 0
        outputs = list(previous)
        failures = []
        for step, job in enumerate(jobs, 1):
            idx, dst, src = job["idx"], job["dst"], job["src"]
            wx.CallAfter(self._set_status, idx, "转换中…", T.TEXT_MUTED)
            try:
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                if os.path.exists(dst) and not job["overwrite"]:
                    skip += 1
                    wx.CallAfter(self._set_status, idx, "已跳过", T.SKIP)
                    self.log("已存在，跳过：" + dst, T.SKIP)
                    continue
                warnings = convert_job(job, _run_markdown_conversion, _normalize_equation_tables_docx)
                if warnings:
                    self.log(warnings, T.SKIP)
                ok += 1
                outputs.append(dst)
                wx.CallAfter(self._set_status, idx, "有警告" if warnings else "成功",
                             T.SKIP if warnings else T.OK)
                self.log("✓ " + os.path.basename(src) + " → " + os.path.basename(dst), T.OK)
            except Exception as ex:
                fail += 1
                failures.append(src)
                wx.CallAfter(self._set_status, idx, "失败", T.ERR)
                self.log(f"✗ {src}：{ex}", T.ERR)
            finally:
                wx.CallAfter(self.gauge.SetValue, step)

        # 完成
        summary = "转换完成：成功 %d，跳过 %d，失败 %d。" % (ok, skip, fail)
        self.log(("—" * 30) + "\n" + summary,
                 COL_STATUS_OK if fail == 0 else COL_STATUS_ERR)
        def _done():
            if not self:
                return
            self._failed_jobs = failures
            self._set_busy(False)
            self.btn_open.Enable(True)
            self.last_outputs = outputs
            self.btn_copy.Enable(bool(outputs))
            if outputs:
                self.preview.files.SetItems([os.path.basename(p) for p in outputs])
                self.preview.files.SetSelection(0)
                self.preview.files.Show()
                self.preview.Layout()
                if not fail:
                    self._show_page(0)
                self._preview_selected_file()
            if fail or skip:
                self.notice.notify(summary, ok=not fail)
            elif ok:
                self.notice.notify("转换成功，已生成 %d 份文档" % ok)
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
    failure = None
    dialog = None
    last = -1

    def progress(percent):
        nonlocal dialog, last
        if percent == last:
            return
        if dialog is None:
            dialog = wx.ProgressDialog("准备离线预览", "首次使用正在解压 WebView2，完成后自动打开。",
                                       maximum=100, style=wx.PD_AUTO_HIDE | wx.PD_SMOOTH)
        dialog.Update(percent)
        last = percent

    try:
        prepare_webview(resource_path(""), progress=progress)
    except (OSError, ValueError, RuntimeError, zipfile.BadZipFile, subprocess.SubprocessError) as ex:
        failure = str(ex)
    finally:
        if dialog is not None:
            dialog.Destroy()
    frame = MainFrame()
    if failure:
        frame.log("内置 WebView2 不可用：" + failure, COL_STATUS_ERR)
    frame.Show()
    app.MainLoop()


def _self_test_webview():
    """独立验收 EXE 的运行时、脚本、数学排版和跨页表格，不接触系统剪贴板。"""
    app = wx.App(False)
    try:
        if os.path.isfile(resource_path("WebView2.zip")):
            if not prepare_webview(resource_path(""), force="--auto-runtime" not in sys.argv):
                return 10
    except Exception:
        return 11
    frame = MainFrame()
    if frame.preview.basic:
        frame.Destroy()
        return 12
    frame.SetPosition((-5000, -5000))
    frame.ShowWithoutActivating()
    result = [13]
    source = ('<p><math display="block"><mfrac><mi>a</mi><mi>b</mi></mfrac></math></p>'
              '<table><thead><tr><th>数据</th></tr></thead><tbody>' +
              '<tr><td>示例</td></tr>' * 96 + '</tbody></table>')

    def check():
        if not frame:
            return
        ok, value = frame.preview.view.RunScript(
            "!!window.mdPager && document.querySelectorAll('.sheet').length >= 3 && "
            "document.querySelectorAll('tbody tr').length === 96 && "
            "!!document.querySelector('mfrac') && !!document.querySelector('#copyMenu')")
        if ok and value == "true" and "第" in frame.preview.note.Label:
            result[0] = 0
            frame.Destroy()
        else:
            wx.CallLater(250, check)

    wx.CallAfter(frame.preview.display, preview_page(source), "验收")
    wx.CallLater(1400, check)
    wx.CallLater(20000, app.ExitMainLoop)
    app.MainLoop()
    return result[0]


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
            # 使用打包的 Lua 过滤器验证独立编号、连续序号与交叉引用。
            from thesis import HANDBOOK
            opts = Options(HANDBOOK)
            opts.extend(cmd[2:])
            opts.equations = EquationPlan()
            sample = "# 第2章\n\n" + r"$$a\label{eq:a}$$" + "\n\n$$b$$\n\n" + r"\eqref{eq:a}"
            prepare(sample, HANDBOOK, equations=opts.equations)
            opts.equations.renumber("2.2", "2.5")
            _export_docx(dst, markdown=sample, pandoc=pandoc, opts=opts)
            with zipfile.ZipFile(dst) as z:
                xml = z.read("word/document.xml")
                if xml.count(b"(2.4)") != 2 or b"(2.5)" not in xml or b"mdw-number" in xml:
                    return 8
            # 同时校验打包的 Pandoc 能用本地 Lua 通道持续输出 MathML。
            from live_math import start_pandoc
            with start_pandoc(pandoc) as process:
                try:
                    payload = "".join(json.dumps({"kind": "DisplayMath", "tex": tex}) + "\n"
                                      for tex in (r"\frac{x}{2}", r"\sqrt{x}"))
                    output, _ = process.communicate(payload, timeout=10)
                    if "<mfrac>" not in output or "<msqrt>" not in output:
                        return 7
                finally:
                    if process.poll() is None:
                        process.kill()
    except Exception:
        return 3
    return 0


if __name__ == "__main__":
    if "--self-test-webview" in sys.argv:
        sys.exit(_self_test_webview())
    if "--self-test-pandoc" in sys.argv:
        sys.exit(_self_test_pandoc())
    main()
