"""给预览与 Word 剪贴板生成相同的段落结构和内联格式。"""

import html
from html.parser import HTMLParser
import re


# Word 粘贴 HTML 时可能忽略 head 中的 CSS。排版写在各段本身，
# 预览页的样式表只保留画布、滚动和浏览器专用的显示细节。
_TEXT = ("font-family:'Times New Roman',SimSun,serif;mso-fareast-font-family:宋体;"
         "font-size:12pt;color:#202b38;")
_HEADING = ("font-family:'Microsoft YaHei UI','Microsoft YaHei',sans-serif;"
            "mso-fareast-font-family:微软雅黑;font-weight:bold;color:#233d57;"
            "margin:12pt 0 6pt;")
# Word 的百分比行距以字体的单倍行高为基准，浏览器则以字号为基准。
# 统一使用磅值并允许行高扩展，避免分式、根号被固定行距裁切。
_LINE = "line-height:21pt;mso-line-height-rule:at-least;"
_BLOCK = _TEXT + _LINE + "margin:0 0 8pt;"
_CELL = _TEXT + "border:solid #b8c3cf .75pt;padding:4pt 7.5pt;vertical-align:middle;"
HEADING_SIZES = (19, 15.5, 13.5, 12, 11, 10)
_STYLES = {
    **{"h%d" % i: _HEADING + "font-size:%spt;line-height:%dpt;" % (size, round(size * 1.5))
       for i, size in enumerate(HEADING_SIZES, 1)},
    "p": _BLOCK,
    "li": _TEXT + _LINE + "margin:0 0 2pt;",
    "ul": "margin:0 0 8pt;padding-left:36pt;",
    "ol": "margin:0 0 8pt;padding-left:36pt;",
    "blockquote": _BLOCK + "border-left:2pt solid #b2c4d5;padding-left:12pt;color:#54677a;",
    "table": "border-collapse:collapse;width:100%;margin:8pt 0;",
    "th": _CELL + "font-weight:bold;",
    "td": _CELL,
    "pre": "font:11pt Consolas,monospace;background-color:#f3f5f8;padding:9pt;white-space:pre-wrap;",
    "code": "font-family:Consolas,monospace;font-size:11pt;background-color:#f3f5f8;",
    "a": "color:#205e92;text-decoration:underline;",
}


class _PreviewParser(HTMLParser):
    # 输入可以包含原始 HTML。只重建排版标签，链接及图片地址仅供剪贴板使用。
    tags = frozenset("""
        p br h1 h2 h3 h4 h5 h6 div span section article header footer nav
        strong b i em u s del ins mark small sub sup a blockquote pre code kbd
        ol ul li dl dt dd figure figcaption table caption colgroup col thead
        tbody tfoot tr th td math semantics annotation mrow mi mn mo mtext
        mspace ms mfrac msqrt mroot mstyle merror mpadded mphantom menclose
        msub msup msubsup munder mover munderover mmultiscripts mprescripts
        none mtable mtr mtd mfenced
    """.split())
    attrs = frozenset("""
        start type colspan rowspan display mathvariant mathsize mathcolor
        stretchy fence separator symmetric largeop movablelimits accent
        accentunder linethickness columnalign rowalign columnspacing rowspacing
        scriptlevel displaystyle encoding lspace rspace form
        columnlines rowlines columnspan minsize maxsize notation
    """.split())

    def __init__(self, clipboard=False):
        super().__init__()
        self.parts = []
        self.hidden = None
        self.clipboard = clipboard
        self.tables = []
        self.list_level = 0

    def handle_starttag(self, tag, attrs):
        if self.hidden:
            return
        if tag in ("script", "style", "title"):
            self.hidden = tag
            return
        if tag == "img":
            attr = dict(attrs)
            alt = html.escape(attr.get("alt") or "未加载")
            src = attr.get("src") or ""
            if self.clipboard and re.match(r"^(https?://|data:image/(png|jpeg|gif);base64,)", src, re.I):
                self.parts.append('<img src="%s" alt="%s">' % (html.escape(src), alt))
            else:
                self.parts.append("[图片：%s]" % alt)
            return
        if tag not in self.tags:
            return
        self.parts.append("<" + tag)
        attr = dict(attrs)
        if tag in ("ul", "ol"):
            self.list_level += 1
        if tag == "table":
            self.tables.append("md2word-equation" in (attr.get("class") or "").split())
        style = _STYLES.get(tag, "")
        if tag == "math":
            self.parts.append(' xmlns="http://www.w3.org/1998/Math/MathML"')
        if tag == "p" and (self.list_level or self.tables):
            style = _TEXT + _LINE + "margin:0 0 2pt;"
        if tag == "p" and attr.get("class") == "md2word-display":
            style = _TEXT + "text-align:center;margin:8pt 0;line-height:normal;"
            self.parts.append(' align="center"')
        if self.tables and self.tables[-1]:
            if tag == "td":
                style = _TEXT + "border:none;padding:0;vertical-align:middle;"
            elif tag == "table":
                style += "table-layout:fixed;border:none;"
        if tag == "col":
            width = re.search(r"\bwidth:\s*(\d{1,3}(?:\.\d+)?%)", attr.get("style") or "")
            if width:
                style = "width:%s;" % width[1]
        for name, value in attrs:
            if not value:
                continue
            if (self.clipboard and tag == "a" and name == "href"
                    and re.match(r"^(?:https?://|mailto:|#)", value, re.I)):
                self.parts.append(' href="%s"' % html.escape(value))
            if name in self.attrs or (name == "class" and value == "md2word-equation"):
                self.parts.append(' %s="%s"' % (name, html.escape(value)))
            elif name == "style":
                align = re.search(r"text-align:\s*(left|right|center)\b", value)
                if align:
                    self.parts.append(' align="%s"' % align[1])
                    style += "text-align:%s;" % align[1]
            elif name == "width" and tag == "mspace" and re.fullmatch(r"-?[\d.]+em", value):
                self.parts.append(' width="%s"' % value)
        if style:
            self.parts.append(' style="%s"' % style)
        self.parts.append(">")

    def handle_endtag(self, tag):
        if self.hidden:
            if tag == self.hidden:
                self.hidden = None
        elif tag in self.tags and tag not in ("col", "br"):
            if tag == "table" and self.tables:
                self.tables.pop()
            if tag in ("ul", "ol"):
                self.list_level = max(0, self.list_level - 1)
            self.parts.append("</%s>" % tag)

    def handle_data(self, data):
        if not self.hidden:
            self.parts.append(html.escape(data, quote=False))


_CSS = """
* {box-sizing:border-box}
body {margin:0; background:#eef1f5; color:#202b38; font:16px/1.75
      "Times New Roman","SimSun",serif; overflow-wrap:anywhere}
main {margin:16px auto; width:calc(100% - 32px); max-width:794px;
      min-height:calc(100vh - 32px); padding:clamp(24px,7vw,68px) clamp(20px,calc(50% - 294px),120px);
      background:white; border:1px solid #dce1e6; box-shadow:0 2px 5px #23364a0a}
main > :first-child {margin-top:0 !important}
math {font-family:"Cambria Math",math}
math[display=block] {margin:0}
/* DOCX 回读后 Pandoc 会丢掉编号公式表的 class。 */
:is(.md2word-equation,table:has(>tbody>tr:only-child>td:empty:first-child
    +td>math[display=block])) td {border:0 !important; padding:0 !important}
:is(.md2word-equation,table:has(>tbody>tr:only-child>td:empty:first-child
    +td>math[display=block])) td:not(:nth-child(2)) {width:10%; white-space:nowrap}
td[align=right],th[align=right] {text-align:right}
td[align=center],th[align=center] {text-align:center}
td[align=left],th[align=left] {text-align:left}
aside {height:90vh; display:flex; flex-direction:column; justify-content:center; text-align:center;
       font:14px/2 "Microsoft YaHei UI",sans-serif; color:#647588}
aside strong {font-size:17px; color:#324e68}
"""


def _formatted_body(source, clipboard=False):
    # Pandoc 已把独立公式拆成段落；明确写入对齐方式，避免 Word 按行内处理。
    source = re.sub(r'<p>\s*(?=<math\b[^>]*\bdisplay="block")',
                    '<p class="md2word-display">', source, flags=re.I)
    parser = _PreviewParser(clipboard)
    parser.feed(source)
    parser.close()
    return "".join(parser.parts)


def clipboard_html(source):
    return ('<html lang="zh-CN"><head><meta charset="utf-8"></head><body>'
            + _formatted_body(source, clipboard=True) + '</body></html>')


def preview_page(source, basic=False):
    """返回安全的预览页。无 WebView2 时将 MathML 退化为可读的 TeX。"""
    if source is None:
        body = "<aside><strong>等待转换</strong><p>在左侧粘贴 Markdown，点击“转换并复制”后查看排版。</p></aside>"
    else:
        body = "<main>" + _formatted_body(source) + "</main>"
    if basic:
        def math_text(match):
            tex = re.search(r"<annotation\b[^>]*>(.*?)</annotation>", match[0], re.S)
            return "<code>%s</code>" % tex[1] if tex else match[0]

        return re.sub(r"<math\b[^>]*>.*?</math>", math_text, body, flags=re.S)
    return ('<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
            '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; '
            'style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">'
            '<style>' + _CSS + '</style></head><body>' + body + '</body></html>')
