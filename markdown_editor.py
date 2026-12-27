"""Markdown 源码区。样式仅在编辑器中显示，转换时读取原文。"""

import re

import wx
import wx.stc as stc


_HEADING = re.compile(rb"^ {0,3}#{1,6}[ \t]")
_INLINE = re.compile(rb"(?<!\\)(?:\$\$.*?\$\$|\$[^$\r\n]+\$|\\\(.*?\\\)|\\\[.*?\\\]|`[^`]+`)")
_FENCES = (b"```", b"~~~", b"$$", b"\\[")
_CLOSE = (*_FENCES[:3], b"\\]")


class MarkdownEditor(stc.StyledTextCtrl):
    """Scintilla 的位置和样式长度均以 UTF-8 字节为单位。"""

    def __init__(self, parent, font, margin_font):
        super().__init__(parent, style=wx.BORDER_NONE)
        self.SetCodePage(stc.STC_CP_UTF8)
        self.SetEOLMode(stc.STC_EOL_LF)
        self.SetWrapMode(stc.STC_WRAP_WORD)
        self.SetUseHorizontalScrollBar(False)
        self.SetEndAtLastLine(True)
        self.SetTabWidth(4)
        self.SetUseTabs(False)
        self.StyleSetFont(stc.STC_STYLE_DEFAULT, font)
        self.StyleSetForeground(stc.STC_STYLE_DEFAULT, "#1B293E")
        self.StyleSetBackground(stc.STC_STYLE_DEFAULT, "#FFFFFF")
        self.StyleClearAll()
        self.StyleSetForeground(1, "#1055CC")
        self.StyleSetBold(1, True)
        self.StyleSetForeground(2, "#087443")
        self.StyleSetForeground(3, "#7951A0")
        self.StyleSetFont(stc.STC_STYLE_LINENUMBER, margin_font)
        self.StyleSetForeground(stc.STC_STYLE_LINENUMBER, "#697D98")
        self.StyleSetBackground(stc.STC_STYLE_LINENUMBER, "#F3F7FC")
        self.SetSelBackground(True, "#CDDEFF")
        self.SetCaretForeground("#1055CC")
        self.SetExtraAscent(self.FromDIP(4))
        self.SetExtraDescent(self.FromDIP(4))
        self._formula_line = None
        self.MarkerDefine(1, stc.STC_MARK_BACKGROUND, "#1658D7", "#DFECFF")
        self.SetMarginType(0, stc.STC_MARGIN_NUMBER)
        self.SetMarginWidth(1, 0)
        self.SetMarginLeft(self.FromDIP(9))
        self.SetMarginRight(self.FromDIP(8))
        self._digits = 0
        self._margin()
        self.SetLexer(stc.STC_LEX_CONTAINER)
        self.Bind(stc.EVT_STC_STYLENEEDED, self._highlight)
        self.Bind(stc.EVT_STC_CHANGE, self._margin)

    def mark_formula_line(self, line=None):
        if self._formula_line == line and (line is None or self.MarkerGet(line) & 2):
            return
        if self._formula_line is not None:
            self.MarkerDeleteAll(1)
        self._formula_line = line
        if line is not None:
            self.MarkerAdd(line, 1)
            self.EnsureVisible(line)

    def _margin(self, event=None):
        if event:
            event.Skip()
        digits = max(2, len(str(self.GetLineCount())))
        if digits != self._digits:
            self._digits = digits
            self.SetMarginWidth(0, self.TextWidth(stc.STC_STYLE_LINENUMBER, "9" * digits)
                                + self.FromDIP(20))

    def _highlight(self, event):
        # 仅处理可见区请求的未着色行，跨行公式和代码块通过行状态衔接。
        first = self.LineFromPosition(self.GetEndStyled())
        last = self.LineFromPosition(max(0, event.GetPosition() - 1))
        start = self.PositionFromLine(first)
        state = self.GetLineState(first - 1) if first else 0
        styles = bytearray()
        for index in range(first, last + 1):
            end = self.PositionFromLine(index + 1) if index + 1 < self.GetLineCount() else self.GetLength()
            line = self.GetTextRangeRaw(start + len(styles), end)
            trimmed = line.strip()
            if not state and trimmed.startswith(_FENCES):
                state = next(i for i, token in enumerate(_FENCES, 1) if trimmed.startswith(token))
                tail = trimmed[len(_FENCES[state - 1]):]
            else:
                tail = trimmed
            if state:
                styles.extend(bytes([3 if state <= 2 else 2]) * len(line))
                if tail.endswith(_CLOSE[state - 1]):
                    state = 0
            else:
                offset = len(styles)
                styles.extend((b"\x01" if _HEADING.match(line) else b"\x00") * len(line))
                for token in _INLINE.finditer(line):
                    colour = b"\x03" if token[0].startswith(b"`") else b"\x02"
                    styles[offset + token.start():offset + token.end()] = colour * len(token[0])
            if state != self.GetLineState(index):
                self.SetLineState(index, state)
        if styles:
            self.StartStyling(start)
            self.SetStyleBytes(len(styles), bytes(styles))
