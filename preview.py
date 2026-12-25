"""给预览与 Word 剪贴板生成相同的段落结构和内联格式。"""

import html
from html.parser import HTMLParser
import re


# Word 粘贴 HTML 时可能忽略 head 中的 CSS。排版写在各段本身，
# 预览页的样式表只保留画布、滚动和浏览器专用的显示细节。
_TEXT = ("font-family:'Times New Roman',SimSun,serif;mso-fareast-font-family:宋体;"
         "font-size:12pt;color:#202b38;")
_HEADING = ("font-family:SimHei,'黑体',sans-serif;mso-fareast-font-family:黑体;"
            "font-weight:bold;color:#233d57;text-indent:0;margin:12pt 0 6pt;")
# Word 的百分比行距以字体的单倍行高为基准，浏览器则以字号为基准。
# 统一使用磅值并允许行高扩展，避免分式、根号被固定行距裁切。
_LINE = "line-height:21pt;mso-line-height-rule:at-least;"
_BLOCK = _TEXT + _LINE + "margin:0 0 8pt;"
_INDENT = "text-indent:2em;mso-char-indent-count:2.0;"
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
    non_body = frozenset(("blockquote", "figure", "figcaption", "header", "footer", "nav", "dd"))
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
        self.non_body_depth = 0
        self.math_depth = 0
        self.prose_style = None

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
        if tag in self.non_body:
            self.non_body_depth += 1
        if tag == "table":
            self.tables.append("md2word-equation" in (attr.get("class") or "").split())
        style = _STYLES.get(tag, "")
        if tag == "math":
            self.math_depth += 1
            self.parts.append(' xmlns="http://www.w3.org/1998/Math/MathML"')
        if tag == "p" and (self.list_level or self.tables):
            style = _TEXT + _LINE + "margin:0 0 2pt;"
        if tag == "p" and attr.get("class") == "md2word-display":
            style = _TEXT + "text-indent:0;text-align:center;margin:8pt 0;line-height:normal;"
            if self.list_level and not self.tables:
                style += "margin-left:-%dpt;" % (36 * self.list_level)
            self.parts.append(' align="center"')
        if tag == "p" and attr.get("class") == "subtitle":
            style = _STYLES["h2"]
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
        if tag == "p":
            self.prose_style = (len(self.parts) if style == _BLOCK and not self.non_body_depth
                                else None)
        if style:
            self.parts.append(' style="%s"' % style)
        self.parts.append(">")

    def handle_endtag(self, tag):
        if self.hidden:
            if tag == self.hidden:
                self.hidden = None
        elif tag in self.tags and tag not in ("col", "br"):
            if tag == "p":
                self.prose_style = None
            if tag == "math":
                self.math_depth = max(0, self.math_depth - 1)
            if tag in self.non_body:
                self.non_body_depth = max(0, self.non_body_depth - 1)
            if tag == "table" and self.tables:
                self.tables.pop()
            if tag in ("ul", "ol"):
                self.list_level = max(0, self.list_level - 1)
            self.parts.append("</%s>" % tag)

    def handle_data(self, data):
        if not self.hidden:
            # 仅遇到数学对象以外的正文时缩进，跳过公式内部的文字和 LaTeX 注释。
            if self.prose_style is not None and not self.math_depth and data.strip():
                self.parts[self.prose_style] = ' style="%s"' % (_BLOCK + _INDENT)
                self.prose_style = None
            self.parts.append(html.escape(data, quote=False))


_CSS = """
* {box-sizing:border-box}
html {scrollbar-color:#b8c8dd #edf2f9; scrollbar-width:thin}
body {margin:0; background:#edf2f9; color:#202b38; font:16px/1.75
      "Times New Roman","SimSun",serif; overflow-wrap:anywhere}
main {margin:16px auto; width:calc(100% - 32px); max-width:794px;
      min-height:calc(100vh - 32px); padding:clamp(24px,7vw,68px) clamp(20px,calc(50% - 294px),120px);
      background:white; border:1px solid #dce1e6; box-shadow:0 2px 5px #23364a0a}
main > :first-child {margin-top:0 !important}
main.paged {--fit:1; width:auto; max-width:none; margin:0; padding:12px 0;
            background:none; border:none; box-shadow:none}
.sheet {width:calc(210mm * var(--fit)); height:calc(297mm * var(--fit));
        margin:0 auto 20px; position:relative; overflow:hidden;
        outline:1px solid #d4ddea; box-shadow:0 3px 10px #20375b21}
.paper {position:relative; width:210mm; height:297mm; padding:72pt 90pt;
        background:white; transform:scale(var(--fit)); transform-origin:top left}
.content {height:100%; display:flow-root}
.content > :first-child {margin-top:0 !important}
.content math[display=block] {max-width:100%; overflow:visible}
.content p:has(>math[display=block]), .content td:has(>math[display=block]) {
    overflow-x:auto; overflow-y:hidden; scrollbar-width:thin
}
.pageNo {position:absolute; right:90pt; bottom:28pt; user-select:none;
         color:#778494; font:10pt "Segoe UI",sans-serif; font-variant-numeric:tabular-nums}
.pageNo::after {content:attr(data-text)}
thead[data-repeat] {user-select:none}
#copyMenu {position:fixed; z-index:20; padding:5px; background:#fff; border-radius:7px;
           border:1px solid #d1d8df; box-shadow:0 5px 20px #172e4629; user-select:none}
#copyMenu button {background:none; display:block; border:0; color:#243747;
                  text-align:left; padding:7px 14px; min-width:168px; width:100%;
                  border-radius:4px; font:14px "Microsoft YaHei UI",sans-serif}
#copyMenu button:hover, #copyMenu button:focus {background:#e6eef5}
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
aside strong {font-size:18px; color:#30548c}
aside p {margin:4px 20px}
aside::before {content:""; align-self:center; width:37px; height:46px; margin-bottom:16px;
    border:2px solid #6693dd; border-radius:5px; box-shadow:0 3px 9px #233e7510;
    background:linear-gradient(#90afe1 0 0) 8px 12px/20px 2px no-repeat,
               linear-gradient(#90afe1 0 0) 8px 21px/20px 2px no-repeat,
               linear-gradient(#90afe1 0 0) 8px 30px/13px 2px no-repeat, white}
"""


def _formatted_body(source, clipboard=False):
    # Word 默认居中单独占一格的公式。保留 Markdown 显式对齐和混排文本。
    source = re.sub(
        r'<td(?![^>]*\b(?:align|style)=)([^>]*)>(?=\s*<math\b(?:(?!</math>).)*</math>\s*</td>)',
        r'<td\1 style="text-align:center">', source, flags=re.I | re.S)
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


# 仅匹配单行三列的编号公式。DOCX 回读、预览区选取的片段可能缺少
# class 或 colgroup，不能依赖它们，也不能改动带行内公式的普通表格。
_NUMBERED_ROW = re.compile(
    r'<table\b[^>]*>\s*(?:<colgroup\b[^>]*>(?:\s*<col\b[^>]*>)*\s*</colgroup>\s*)?'
    r'(?:<tbody\b[^>]*>\s*)?<tr\b[^>]*>\s*'
    r'<td\b[^>]*>\s*</td>\s*'
    r'<td\b[^>]*>\s*(?P<math><math\b[^>]*\bdisplay="block"[^>]*>'
    r'(?:(?!</math>).)*</math>)\s*</td>\s*'
    r'<td\b[^>]*>\s*(?P<number>\([^<>]+\))\s*</td>\s*'
    r'</tr>\s*(?:</tbody>\s*)?</table>', re.I | re.S)


def word_clipboard_layout(document):
    """在生成 CF_HTML 偏移量之前补全 Word 粘贴时需要的表格和段落属性。"""
    if '<math' not in document or '<table' not in document:
        return document

    def equation(match):
        # 与导出的 8 / 84 / 8 三列等比。Word 可能忽略 colgroup，
        # 还会为裸文本套用默认段落，因此同时指定 td 和 p 的对齐方式。
        cells = []
        widths = (8, 84, 8)
        for width, align, content in zip(widths, ('left', 'center', 'right'),
                                         ('&#160;', match['math'], match['number'])):
            nowrap = 'white-space:nowrap;' if align == 'right' else ''
            cells.append(
                f'<td width="{width}%" align="{align}" valign="middle" '
                f'style="width:{width}%;mso-width-percent:{width * 10};'
                f'border:none;padding:0cm;vertical-align:middle;text-align:{align};{nowrap}">'
                f'<p align="{align}" style="{_TEXT}margin:0cm;text-indent:0cm;'
                f'line-height:normal;text-align:{align};{nowrap}">{content}</p></td>')
        cols = ''.join(f'<col width="{w}%" style="width:{w}%;">' for w in widths)
        return (
            '<table class="md2word-equation" width="100%" border="0" cellpadding="0" '
            'cellspacing="0" style="width:100%;mso-width-percent:1000;table-layout:fixed;'
            'mso-table-layout-alt:fixed;border-collapse:collapse;border:none;'
            'mso-table-lspace:0pt;mso-table-rspace:0pt;mso-padding-alt:0cm 0cm 0cm 0cm;'
            'margin:8pt 0cm;"><colgroup>' + cols + '</colgroup>'
            '<tbody><tr style="page-break-inside:avoid;">' + ''.join(cells) +
            '</tr></tbody></table>')

    return _NUMBERED_ROW.sub(equation, document)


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
