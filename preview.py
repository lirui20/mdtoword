"""将 Pandoc 输出转换为只读、本地的预览页，不改动剪贴板内容。"""

import html
from html.parser import HTMLParser
import re


class _PreviewParser(HTMLParser):
    # 输入可能包含网页复制来的原始 HTML。只重建排版标签，不传递链接、
    # 事件、任意 CSS 或资源地址，基础预览器也使用相同的过滤规则。
    tags = frozenset("""
        p br hr h1 h2 h3 h4 h5 h6 div span section article header footer nav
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
        scriptlevel displaystyle encoding lspace rspace
    """.split())

    def __init__(self):
        super().__init__()
        self.parts = []
        self.hidden = None

    def handle_starttag(self, tag, attrs):
        if self.hidden:
            return
        if tag in ("script", "style", "title"):
            self.hidden = tag
            return
        if tag == "img":
            self.parts.append("[图片：%s]" % html.escape(dict(attrs).get("alt") or "未加载"))
            return
        if tag not in self.tags:
            return
        self.parts.append("<" + tag)
        for name, value in attrs:
            if not value:
                continue
            if name in self.attrs or (name == "class" and value == "md2word-equation"):
                self.parts.append(' %s="%s"' % (name, html.escape(value)))
            elif name == "style":
                align = re.search(r"text-align:\s*(left|right|center)\b", value)
                if align:
                    self.parts.append(' align="%s"' % align[1])
            elif name == "width" and tag == "mspace" and re.fullmatch(r"-?[\d.]+em", value):
                self.parts.append(' width="%s"' % value)
        self.parts.append(">")

    def handle_endtag(self, tag):
        if self.hidden:
            if tag == self.hidden:
                self.hidden = None
        elif tag in self.tags and tag not in ("col", "br", "hr"):
            self.parts.append("</%s>" % tag)

    def handle_data(self, data):
        if not self.hidden:
            self.parts.append(html.escape(data, quote=False))


_CSS = """
* {box-sizing:border-box}
body {margin:0; background:#eef1f5; color:#202b38; font:16px/1.75
      "Times New Roman","SimSun",serif; overflow-wrap:anywhere}
main {margin:16px auto; width:calc(100% - 32px); max-width:794px;
      min-height:calc(100vh - 32px); padding:clamp(24px,7vw,68px);
      background:white; border:1px solid #dce1e6; box-shadow:0 2px 5px #23364a0a}
main > :first-child {margin-top:0}
h1,h2,h3,h4,h5,h6 {font-family:"Microsoft YaHei UI",sans-serif; color:#233d57;
                    line-height:1.4; margin:1.2em 0 .5em}
h1 {font-size:1.6em} h2 {font-size:1.3em} h3 {font-size:1.1em}
p,ul,ol,dl,pre,blockquote,figure {margin:.65em 0}
ul,ol {padding-left:1.8em} li > p {margin:.2em 0}
a {color:#205e92; text-decoration:underline}
blockquote {border-left:3px solid #b2c4d5; padding-left:1em; color:#54677a}
pre,code,kbd {font-family:Consolas,"Microsoft YaHei",monospace;
              background:#f3f5f8; font-size:.92em}
pre {padding:12px; white-space:pre-wrap} pre code {font-size:inherit}
table {border-collapse:collapse; width:100%; margin:1em 0}
th,td {border:1px solid #b8c3cf; padding:5px 10px}
th {background:#edf2f7; font-family:"Microsoft YaHei UI",sans-serif}
td p,th p {margin:0}
math {font-family:"Cambria Math",math; font-size:1.12em}
math[display=block] {margin:.85em 0}
/* DOCX 回读后 Pandoc 会丢掉编号公式表的 class。 */
:is(.md2word-equation,table:has(>tbody>tr:only-child>td:empty:first-child
    +td>math[display=block])) td {border:0; padding:0}
:is(.md2word-equation,table:has(>tbody>tr:only-child>td:empty:first-child
    +td>math[display=block])) td:not(:nth-child(2)) {width:10%; white-space:nowrap}
td[align=right],th[align=right] {text-align:right}
td[align=center],th[align=center] {text-align:center}
td[align=left],th[align=left] {text-align:left}
aside {height:90vh; display:flex; flex-direction:column; justify-content:center; text-align:center;
       font:14px/2 "Microsoft YaHei UI",sans-serif; color:#647588}
aside strong {font-size:17px; color:#324e68}
"""


def preview_page(source, basic=False):
    """返回安全的预览页。无 WebView2 时将 MathML 退化为可读的 TeX。"""
    if source is None:
        body = "<aside><strong>等待转换</strong><p>在左侧粘贴 Markdown，点击“转换并复制”后查看排版。</p></aside>"
    else:
        parser = _PreviewParser()
        parser.feed(source)
        parser.close()
        body = "<main>" + "".join(parser.parts) + "</main>"
    if basic:
        def math_text(match):
            tex = re.search(r"<annotation\b[^>]*>(.*?)</annotation>", match[0], re.S)
            return "<code>%s</code>" % tex[1] if tex else match[0]

        return re.sub(r"<math\b[^>]*>.*?</math>", math_text, body, flags=re.S)
    return ('<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
            '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; '
            'style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">'
            '<style>' + _CSS + '</style></head><body>' + body + '</body></html>')
