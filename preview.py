"""给预览与 Word 剪贴板生成相同的段落结构和内联格式。"""

import base64
import html
from html.parser import HTMLParser
import re
import xml.etree.ElementTree as ET

from thesis import DEFAULT, ALIGN, TABLES, LATIN, note_paragraph


# Word 粘贴 HTML 时可能忽略 head 中的 CSS。排版写在各段本身，
# 预览页的样式表只保留画布、滚动和浏览器专用的显示细节。
_TEXT = ("font-family:'Times New Roman',SimSun,serif;mso-fareast-font-family:宋体;"
         "font-size:12pt;color:#202b38;")
# Word 的百分比行距以字体的单倍行高为基准，浏览器则以字号为基准。
# 统一使用磅值并允许行高扩展，避免分式、根号被固定行距裁切。
_LINE = "line-height:21pt;mso-line-height-rule:at-least;"
_BLOCK = _TEXT + _LINE + "margin:0 0 8pt;"
_INDENT = "text-indent:2em;mso-char-indent-count:2.0;"
_STYLES = {
    "ul": "margin:0 0 8pt;padding-left:36pt;",
    "ol": "margin:0 0 8pt;padding-left:36pt;",
    "blockquote": _BLOCK + "border-left:2pt solid #b2c4d5;padding-left:12pt;color:#54677a;",
    "pre": "font:11pt 'Times New Roman',SimSun,serif;background-color:#f3f5f8;padding:9pt;white-space:pre-wrap;",
    "code": "font-family:'Times New Roman',SimSun,serif;font-size:11pt;background-color:#f3f5f8;",
    "a": "color:#205e92;text-decoration:underline;",
}


# 使用相对宽度，复制到不同页边距的 Word 文档后仍与正文同宽。
_TABLE_STYLE = ("width:100%;mso-width-percent:1000;"
                "margin:8pt auto;border-collapse:collapse;table-layout:fixed;"
                "mso-table-layout-alt:fixed;mso-table-lspace:0pt;mso-table-rspace:0pt;")


def _image_size(attr, src, cfg):
    """把 Pandoc 输出的安全长度转换成 Word 能识别的绝对尺寸。"""
    usable = max(1, 21 - cfg.left - cfg.right - cfg.gutter) * 72 / 2.54
    limit = usable * cfg.image / 100
    units = {"cm":72/2.54, "mm":72/25.4, "in":72, "pt":1, "px":.75, "%":usable/100}
    def length(name):
        style = re.search(r"(?:^|;)\s*"+name+r"\s*:\s*([^;]+)", attr.get("style") or "", re.I)
        token = style[1] if style else attr.get(name)
        m = re.fullmatch(r"\s*(\d{1,6}(?:\.\d+)?)\s*(cm|mm|in|pt|px|%)?\s*", token or "", re.I)
        return float(m[1]) * units[(m[2] or "px").lower()] if m else 0

    width, height = length("width"), length("height")
    if not width and not height and src.startswith("data:"):
        # 只读图片头，避免对大图进行二次解码。Word 不支持 max-width。
        try:
            start = src.index(",")+1
            head = base64.b64decode(src[start:start+44])
            if head.startswith(b"\x89PNG"):
                width = int.from_bytes(head[16:20], "big") * .75
            elif head.startswith(b"GIF"):
                width = int.from_bytes(head[6:8], "little") * .75
        except ValueError:
            pass
    if not width and not height:
        return "", ""
    scale = min(1, limit / width) if width else 1
    attrs, css = "", ""
    for key, val in (("width", width), ("height", height)):
        if val:
            attrs += f' {key}="{max(1,round(val*scale/.75))}"'
            css += f"{key}:{val*scale:.3f}pt;"
    return attrs, css


class _PreviewParser(HTMLParser):
    non_body = frozenset(("blockquote", "figure", "caption", "figcaption", "header", "footer", "nav", "dd"))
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

    def __init__(self, clipboard=False, settings=DEFAULT):
        super().__init__()
        self.cfg = settings
        self.parts = []
        self.preview_changes = {}
        self.styles = dict(_STYLES)
        self.styles["table"] = _TABLE_STYLE
        self.cells = []
        self.formats = {key: settings.cell_format(key == "th") for key in ("th", "td")}
        self.first_heading = True
        self.in_references = False
        self.chapter_style = None
        c = settings
        font = f"font-family:'{c.latin}','{c.font}',serif;mso-fareast-font-family:{c.font};"
        self.small = font + "font-size:10.5pt;color:#000;"
        self.formula_text = self.small if c.handbook else _TEXT
        for tag in ("caption", "figcaption"):
            self.styles[tag] = (font + f"font-size:{c.caption}pt;font-weight:{700 if c.bold else 400};"
                                "text-align:center;text-indent:0;mso-char-indent-count:0;margin:4pt 0;"
                                + ("caption-side:top;page-break-after:avoid;" if tag == "caption" else "")
                                + ("line-height:normal;" if c.handbook else ""))
        text = font + f"font-size:{c.size}pt;color:#000;"
        rule = "exactly" if c.fixed else "at-least"
        self.block = text + f"line-height:{c.line}pt;mso-line-height-rule:{rule};margin:0 0 {c.after}pt;"
        self.indent = f"text-indent:{c.indent}em;mso-char-indent-count:{c.indent}.0;"
        self.styles["p"] = self.styles["li"] = self.block
        for index, size in enumerate(c.sizes):
            before, after = c.gap[index] if index < 3 else (12, 6)
            self.styles[f"h{index+1}"] = (f"font-family:'{c.latin}','{c.heading}',serif;"
                f"mso-fareast-font-family:{c.heading};font-size:{size}pt;"
                f"font-weight:bold;margin:{before}pt 0 {after}pt;text-indent:0;"
                f"line-height:{c.line if c.fixed else round(size*1.5)}pt;color:#000;")
            if c.handbook:
                self.styles[f"h{index+1}"] += ("text-align:center;" if not index else "text-align:left;")
                if c.fixed:
                    self.styles[f"h{index+1}"] += "mso-line-height-rule:exactly;"
        self.styles["figure"] = "margin:8pt 0;text-align:" + ("center","left","right")[ALIGN.index(c.align)] + ";"

        self.hidden = None
        self.clipboard = clipboard
        self.tables = []
        self.caption_tag = None
        self.list_level = 0
        self.decimal_list = None
        self.non_body_depth = 0
        self.math_depth = 0
        self.prose_style = None
        self.prose_text = []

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
            remote = self.clipboard and re.match(r"^https?://", src, re.I)
            if remote:
                self.preview_changes[len(self.parts)] = "[图片：%s]" % alt
            if remote or re.match(r"^data:image/(png|jpeg|gif|webp|bmp);base64,", src, re.I):
                dims, css = _image_size(attr, src, self.cfg)
                height = "" if "height:" in css else "height:auto;"
                self.parts.append(f'<img{dims} style="{css}max-width:{self.cfg.image}%;{height}" '
                                  f'src="{html.escape(src)}" alt="{alt}">')
            else:
                self.parts.append("[图片：%s]" % alt)
            return
        if tag not in self.tags:
            return
        opening = len(self.parts)
        self.parts.append("<" + tag)
        attr = dict(attrs)
        if (tag == "ol" and not self.list_level and not self.tables and not self.non_body_depth
                and not self.in_references and attr.get("type", "1") == "1"
                and re.fullmatch(r"-?[0-9]{1,9}", attr.get("start", "1") or "")):
            self.decimal_list = (opening, int(attr.get("start", "1")))
        elif tag in ("ol", "ul", "table", "pre", "blockquote", "figure", "div", "dl") or (
                tag == "math" and attr.get("display") == "block"):
            self.decimal_list = None
        if tag in ("ul", "ol"):
            self.list_level += 1
        if tag in self.non_body:
            self.non_body_depth += 1
        style = self.styles.get(tag, "")
        if tag == "table":
            equation = "md2word-equation" in (attr.get("class") or "").split()
            self.tables.append(equation)
            self.parts.append(' width="100%" align="center" cellspacing="0"')
        if tag == "h1":
            self.in_references = False
            if self.cfg.chapter_break and not self.first_heading:
                style += "page-break-before:always;"
            self.first_heading = False
        ordinary_cell = tag in ("th", "td") and not any(self.tables)
        if tag == "table" and not any(self.tables) and self.cfg.table == TABLES[1]:
            style += "border-top:1.5pt solid #000;border-bottom:1.5pt solid #000;"
        if ordinary_cell:
            fmt = self.formats[tag]
            align = fmt.align
            if not align:
                original = re.search(r"text-align:\s*(left|right|center)\b", attr.get("style") or "")
                align = original[1] if original else ("center" if tag == "th" else "left")
                if attr.get("align") in ("left", "center", "right"):
                    align = attr["align"]
            vertical = "middle" if fmt.vertical == "center" else fmt.vertical
            self.parts.append(f' align="{align}" valign="{vertical}"')
            font = (f"font-family:'{fmt.latin}','{fmt.font}',serif;mso-fareast-font-family:{fmt.font};"
                    f"font-size:{self.cfg.cell}pt;font-weight:{'bold' if fmt.bold else 'normal'};"
                    f"font-style:{'italic' if fmt.italic else 'normal'};text-align:{align};"
                    + ("line-height:normal;" if self.cfg.handbook else "") + "text-indent:0;")
            self.cells.append((align, font))
            style = font + f"vertical-align:{vertical};padding:4pt {self.cfg.cell_padding_pt}pt;"
            if self.cfg.table == TABLES[0]:
                style += "border:solid #b8c3cf .75pt;"
            elif self.cfg.table == TABLES[1] and tag == "th":
                style += "border-bottom:.75pt solid #000;"
        if tag == "math":
            self.math_depth += 1
            self.parts.append(' xmlns="http://www.w3.org/1998/Math/MathML"')
            if attr.get("display") == "block":
                style = "font-size:10.5pt;"
                if not attr.get("mathsize"):
                    self.parts.append(' mathsize="10.5pt"')
        if tag in ("mi", "mn"):
            style = f"font-family:'{self.cfg.latin}','Cambria Math',math;"
            if tag == "mn" and not attr.get("mathvariant"):
                # Word 读取 MathML 时忽略 CSS 的斜体设置，需显式指定数学样式。
                self.parts.append(' mathvariant="normal"')
                style += "font-style:normal;"
        if tag == "p" and (self.list_level or self.tables):
            style = self.block
        if tag in ("caption", "figcaption"):
            self.caption_tag = tag
        elif self.caption_tag and tag == "p":
            style = self.styles[self.caption_tag]
        cell_text = tag in ("p", "li") and self.cells and not any(self.tables)
        if cell_text:
            align, font = self.cells[-1]
            self.parts.append(f' align="{align}"')
            style = font + "margin:0;"
        if tag == "p" and not cell_text and attr.get("class") == "md2word-display":
            style = self.formula_text + "text-indent:0;text-align:center;margin:8pt 0;line-height:normal;"
            if self.list_level and not self.tables:
                style += "margin-left:-%dpt;" % (36 * self.list_level)
            self.parts.append(' align="center"')
        if tag == "p" and attr.get("class") == "subtitle":
            style = self.styles["h2"]
        if self.tables and self.tables[-1]:
            if tag == "td":
                style = self.formula_text + "border:none;padding:0;vertical-align:middle;"
                if self.cfg.handbook:
                    style += "line-height:normal;"
            elif tag == "table":
                style += "border:none;"
                if self.cfg.handbook:
                    style += "font-size:10.5pt;"
        if tag == "col":
            width = re.search(r"\bwidth:\s*(\d{1,3}(?:\.\d+)?%)", attr.get("style") or "")
            if width:
                style = "width:%s;" % width[1]
        for name, value in attrs:
            if not value:
                continue
            if (self.clipboard and tag == "a" and name == "href"
                    and re.match(r"^(?:https?://|mailto:|#)", value, re.I)):
                self.preview_changes[len(self.parts)] = ""
                self.parts.append(' href="%s"' % html.escape(value))
            if name in self.attrs or (name == "class" and (value in ("md2word-equation", "mdw-ref") or re.fullmatch(r"mdw-\d+", value))):
                self.parts.append(' %s="%s"' % (name, html.escape(value)))
            elif name == "style" and not ordinary_cell and not cell_text and not self.caption_tag:
                align = re.search(r"text-align:\s*(left|right|center)\b", value)
                if align:
                    self.parts.append(' align="%s"' % align[1])
                    style += "text-align:%s;" % align[1]
            elif name == "width" and tag == "mspace" and re.fullmatch(r"-?[\d.]+em", value):
                self.parts.append(' width="%s"' % value)
        if self.cfg.handbook and tag == "h1":
            self.chapter_style = len(self.parts)
        if self.in_references and tag in ("li","p") and not self.tables and not self.non_body_depth:
            style = self.small + f"line-height:{self.cfg.line}pt;mso-line-height-rule:exactly;text-indent:0;margin:0;"
        if tag == "p":
            self.prose_text.clear()
            self.prose_style = (len(self.parts) if style == self.block and not self.non_body_depth
                                else None)
        if style:
            self.parts.append(' style="%s"' % style)
        self.parts.append(">")
        if self.decimal_list and tag in ("ol", "li"):
            # 合并起始标签，后面可在原位置替换，不移动链接和图片的预览索引。
            self.parts[opening:] = ["".join(self.parts[opening:])]

    def _numbered_prose(self):
        """Word 导入 ol 会重新添加悬挂缩进。普通数字条目改用带原序号的正文段。"""
        start, number = self.decimal_list
        self.decimal_list = None
        self.parts[start] = ""
        align = self.cfg.body_alignment
        attr = "" if align == "center" else f' align="{align}"'
        paragraph = f'<p{attr} style="{self.block}{self.indent}text-align:{align};">'
        loose = False
        for i in range(start + 1, len(self.parts)):
            if self.parts[i].startswith("<li "):
                label = f"{number}. "
                number += 1
                j = i + 1
                while j < len(self.parts) and not self.parts[j].strip():
                    j += 1
                loose = j < len(self.parts) and self.parts[j] == "<p"
                self.parts[i] = "" if loose else paragraph + label
                if loose:
                    end = self.parts.index(">", j + 1)
                    self.parts[end] += label
            elif self.parts[i] == "</li>":
                self.parts[i] = "" if loose else "</p>"

    def _finish_prose(self):
        # 一个段落会被行内公式、粗体和链接拆成多段，不能只凭第一个文本片段判断。
        text = "".join(self.prose_text).strip()
        if not text:
            return
        align = self.cfg.body_alignment
        style = self.block + self.indent
        if self.cfg.handbook and note_paragraph(text):
            align = "left"
            style = self.small + "line-height:normal;margin:0;"
            style += _INDENT if text.startswith("式中") else "text-indent:0;"
        # 分页以 p[align=center] 识别独立公式，居中正文仅用 CSS 标记。
        attr = "" if align == "center" else f' align="{align}"'
        self.parts[self.prose_style] = f'{attr} style="{style}text-align:{align};"'

    def handle_endtag(self, tag):
        if self.hidden:
            if tag == self.hidden:
                self.hidden = None
        elif tag in self.tags and tag not in ("col", "br"):
            if tag == "p":
                if self.prose_style is not None:
                    self._finish_prose()
                self.prose_style = None
            if tag == "h1":
                self.chapter_style = None
            if tag in ("caption", "figcaption"):
                self.caption_tag = None
            if tag == "math":
                self.math_depth = max(0, self.math_depth - 1)
            if tag in self.non_body:
                self.non_body_depth = max(0, self.non_body_depth - 1)
            if tag in ("td", "th") and self.cells and not any(self.tables):
                self.cells.pop()
            if tag == "table" and self.tables:
                self.tables.pop()
            if tag in ("ul", "ol"):
                self.list_level = max(0, self.list_level - 1)
            if tag == "ol" and self.decimal_list:
                self._numbered_prose()
            else:
                self.parts.append("</%s>" % tag)

    def handle_data(self, data):
        if not self.hidden:
            if self.chapter_style is not None and data.strip():
                title = "".join(data.split())
                self.in_references = title == "参考文献"
                if title in ("参考文献", "致谢"):
                    i = self.chapter_style
                    self.parts[i] = self.parts[i].replace("font-weight:bold;", "font-weight:normal;")
                self.chapter_style = None
            if self.prose_style is not None and not self.math_depth:
                self.prose_text.append(data)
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
main.editing > div[class^=mdw-] {cursor:text; border-radius:4px; padding:1px 0}
main.editing > div[class^=mdw-]:hover {outline:1px dashed #709aed; background:#f3f7ff}
main.editing td.editable-number {position:relative; cursor:text; border-radius:4px}
main.editing td.editable-number:hover {background:#dbeaff; color:#154cbd; outline:1px solid #9abdfb}
main.editing td.number-edit {color:transparent; background:none}
main.editing td.number-edit:hover {color:transparent; outline:none}
main.editing .number-input {position:absolute; z-index:3; right:-4px; top:50%; transform:translateY(-50%);
    width:88px; height:32px; padding:3px 7px; text-align:center; font:16px "Segoe UI",sans-serif;
    background:white; border:1px solid #225fd2; border-radius:5px; color:#163663;
    outline:3px solid #c8dfff; box-sizing:border-box}
main.editing .number-hint {position:absolute; z-index:4; right:-5px; top:calc(50% + 22px);
    border-radius:5px; padding:6px 10px; background:#233d60; color:white; pointer-events:none;
    font:12px "Microsoft YaHei UI",sans-serif; white-space:normal; width:max-content; max-width:265px}
main.editing .number-hint.above {top:auto; bottom:calc(50% + 22px)}
main.editing .number-hint.invalid {background:#98351c}
main.editing textarea {display:block; width:100%; min-height:60px; padding:9px;
    border:1px solid #2764dc; border-radius:6px; color:#142748; background:#f7faff;
    font:15px/1.75 "Microsoft YaHei UI",sans-serif; resize:vertical}
main.editing .live-math {margin-top:6px; padding:8px 12px; border:1px solid #dce6f6;
    background:#f7faff; border-radius:6px; cursor:default; overflow-anchor:none}
main.editing .math-state {color:#285197; font:12px "Microsoft YaHei UI",sans-serif}
main.editing .math-result {overflow:auto; max-height:220px; min-height:48px; display:flex;
    align-items:safe center; padding:6px 0; font-size:19px; line-height:1.35; color:#112749}
main.editing .math-result math {margin:auto; flex:none; overflow-wrap:normal}
main.editing .live-math.pending .math-state {color:#975410}
main.editing .live-math.pending .math-result {opacity:.68}
main.editing .edit-actions {display:flex; align-items:center; gap:8px; padding:6px 0;
    font:12px "Microsoft YaHei UI",sans-serif}
main.editing .edit-actions small {margin-right:auto; color:#42618c; font:inherit}
main.editing .edit-actions button {padding:4px 13px; font:inherit; white-space:nowrap;
    border:1px solid #c8d6e9; border-radius:5px; color:#254166; background:white; cursor:pointer}
main.editing .edit-actions button:last-child {color:white; background:#1858d9; border-color:#1858d9}
main.editing .edit-actions button:hover {filter:brightness(.94)}
main.editing .edit-actions button:disabled {opacity:.5; cursor:default}
main.editing > .formula-editor[class^=mdw-] {
    margin:10px 0; padding:0; border:1px solid #93b4ed; border-radius:9px;
    overflow:hidden; background:#fff; cursor:default; box-shadow:0 2px 8px #245ba011}
main.editing > .formula-editor[class^=mdw-]:hover {outline:none; background:#fff}
.formula-title {display:flex; justify-content:space-between; align-items:center; gap:8px;
    background:#eef4ff; padding:9px 14px; font:12px "Microsoft YaHei UI";color:#455f86}
.formula-title strong {font-size:13px; color:#174895; white-space:pre}
.source-row {display:flex; position:relative; background:#f7f9fd; border-block:1px solid #dbe5f4}
.source-lines {position:absolute; inset:0 auto 0 0; overflow:hidden; text-align:right;
    width:5ch; padding:10px 8px 10px 0; font:13px/23px Consolas,monospace; color:#687c9c}
.source-lines .current {color:#0a52c9; font-weight:bold}
main.editing .source-row textarea, .source-row .measure-lines {
    padding:10px 12px; min-width:0; border:none; border-radius:0; resize:none; outline:none;
    font:14px/23px Consolas,"Microsoft YaHei UI",monospace; background:white; color:#152e4b;
    white-space:pre-wrap; word-break:break-all; overflow-wrap:anywhere; tab-size:4; margin:0}
main.editing .source-row textarea {margin-left:38px; flex:1; min-height:46px; border-left:1px solid #dbe5f4}
.source-row .measure-lines {position:absolute; visibility:hidden; pointer-events:none; top:0; left:0}
main.editing .formula-editor .live-math {margin:0; border:none; border-radius:0; padding:10px 14px; background:white}
main.editing .formula-editor .math-state {color:#536b8c}
main.editing .formula-editor .pending .math-state {color:#a25611}
main.editing .formula-editor .math-result {font-size:20px; padding:4px 0 8px}
main.editing .formula-editor .edit-actions {padding:8px 12px; border-top:1px solid #e5ebf4; background:#fafcff}
main.editing .formula-editor .edit-actions small {color:#5e7391}
aside strong {font-size:18px; color:#30548c}
aside p {margin:4px 20px}
aside::before {content:""; align-self:center; width:37px; height:46px; margin-bottom:16px;
    border:2px solid #6693dd; border-radius:5px; box-shadow:0 3px 9px #233e7510;
    background:linear-gradient(#90afe1 0 0) 8px 12px/20px 2px no-repeat,
               linear-gradient(#90afe1 0 0) 8px 21px/20px 2px no-repeat,
               linear-gradient(#90afe1 0 0) 8px 30px/13px 2px no-repeat, white}
"""


def _parse_body(source, clipboard, settings):
    # DOCX 回读时 Pandoc 会丢掉公式表的 class，先识别再设置普通表格对齐。
    if "<math" in source and "<table" in source:
        source = _NUMBERED_ROW.sub(lambda m: m[0] if "md2word-equation" in m[0].split(">", 1)[0]
                                   else m[0].replace("<table", '<table class="md2word-equation"', 1), source)
    # Pandoc 已把独立公式拆成段落；明确写入对齐方式，避免 Word 按行内处理。
    source = re.sub(r'<p>\s*(?=<math\b[^>]*\bdisplay="block")',
                    '<p class="md2word-display">', source, flags=re.I)
    parser = _PreviewParser(clipboard, settings)
    parser.feed(source)
    parser.close()
    return parser


def _formatted_body(source, clipboard=False, settings=DEFAULT):
    return "".join(_parse_body(source, clipboard, settings).parts)


def _clipboard_document(body):
    return '<html lang="zh-CN"><head><meta charset="utf-8"></head><body>' + body + '</body></html>'


def clipboard_html(source, settings=DEFAULT):
    return _clipboard_document(_formatted_body(source, True, settings))


def copy_and_preview(source, basic=False, settings=DEFAULT):
    """只解析一次。剪贴板可保留的链接和远程图片不进入预览页。"""
    parser = _parse_body(source, True, settings)
    body = "".join(parser.parts)
    rich = _clipboard_document(body)
    if parser.preview_changes:
        for index, replacement in parser.preview_changes.items():
            parser.parts[index] = replacement
        body = "".join(parser.parts)
    return rich, _preview_document(body, basic, settings)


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


# Word 可能套用目标文档的段落样式，简单单元格再显式写入段落对齐。
_SIMPLE_CELL = re.compile(
    r'(<t[dh]\b[^>]*\balign="(left|center|right)" valign="(?:middle|top|bottom)"'
    r'[^>]*\bstyle="([^"]*?text-indent:\s*0(?:px|pt)?;)[^"]*">)'
    r'((?:(?!</?t[dh]\b|<(?:p|div|ul|ol|table|pre)\b).)+)(?=</t[dh]>)', re.I | re.S)


# Word 粘贴时可能忽略 caption 和 figcaption 的样式。用独立段落保留题注格式。
_CAPTION_HTML = re.compile(
    r'(?P<table><table\b[^>]*>\s*)?'
    r'<(?P<tag>caption|figcaption)\b[^>]*\bstyle="(?P<style>[^"]*)"[^>]*>'
    r'(?P<text>.*?)</(?P=tag)>', re.I | re.S)


def _word_caption(match):
    style = match["style"]
    content = re.sub(r'</?p\b[^>]*>', '', match["text"], flags=re.I).strip()
    kind = "table" if match["tag"].lower() == "caption" else "figure"
    chars = style.split("text-align:", 1)[0]
    return (f'<p class="md2word-{kind}-caption" align="center" style="{style}">'
            f'<span style="{chars}">{content}</span></p>' + (match["table"] or ""))


# Word 粘贴 MathML 时会丢弃 font-family。用 Office 的公式分支保留数字字体，
# 其他程序仍读取原始 MathML。仅转换能完整表示的结构，未知节点整式回退。
_MATH_FRAGMENT = re.compile(r'<math\b[^>]*>.*?</math>', re.S)
_MATH_ARGS = {
    "msub": ("sSub", "e", "sub"), "msup": ("sSup", "e", "sup"),
    "msubsup": ("sSubSup", "e", "sub", "sup"), "mfrac": ("f", "num", "den"),
}


def _office_math_part(node, face):
    tag = node.tag.rsplit("}", 1)[-1]
    if tag == "semantics" and len(node):
        return _office_math_part(node[0], face)
    if tag in ("math", "mrow", "msqrt"):
        if (node.text or "").strip() or any((item.tail or "").strip() for item in node):
            raise ValueError("保留混合内容")
        # MathML 将根号内的多个子元素视作一行，Word 要求一个被开方数。
        body = "".join(_office_math_part(item, face) for item in node)
        if tag != "msqrt":
            return body
        return ('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                f'<m:deg/><m:e>{body}</m:e></m:rad>')
    if tag == "mroot" and len(node) == 2:
        return (f'<m:rad><m:deg>{_office_math_part(node[1], face)}</m:deg>'
                f'<m:e>{_office_math_part(node[0], face)}</m:e></m:rad>')
    if tag in _MATH_ARGS and "linethickness" not in node.attrib:
        name, *args = _MATH_ARGS[tag]
        if len(node) == len(args):
            parts = "".join(f"<m:{a}>{_office_math_part(item, face)}</m:{a}>"
                            for a, item in zip(args, node))
            return f"<m:{name}>{parts}</m:{name}>"
    if tag == "mspace":
        width = node.get("width", "")
        if width in ("0.167em", "0.222em", "0.278em", "0.333em", "1em", "2em"):
            space = {"1em":"\u2003", "2em":"\u2003\u2003", "0.333em":"\u2004"}.get(width, "\u2009")
            return f"<m:r><span>{space}</span></m:r>"
    variant = node.get("mathvariant")
    if len(node) or tag not in ("mn", "mi", "mo", "mtext") or variant not in (None, "normal"):
        raise ValueError("保留原始 MathML")
    text = node.text or ""
    value = html.escape(text, quote=False).replace("--", "&#45;&#45;")
    if tag == "mo" or (tag == "mi" and not variant and text != "%" and not text.isalpha()):
        # 运算符沿用原生数学字形和间距，负号不能按变量处理。
        return f"<m:r><span>{value}</span></m:r>"
    italic = tag == "mi" and not variant and len(text) == 1 and text.isalpha()
    slant = "italic" if italic else "normal"
    # m:nor 让 Word 采用文字字体，仍是同一个可编辑公式的一部分。
    if tag == "mtext":
        value = value.replace(" ", "&#160;")
    return ('<m:r><m:rPr><m:nor/></m:rPr>'
            f'<span style="font-family:\'{face}\',serif;font-style:{slant};">{value}</span></m:r>')


def _office_math(match):
    source = match[0]
    if "<mn " not in source:
        return source
    try:
        root = ET.fromstring(source)
        number = root.find(".//{*}mn")
        style = number.get("style", "") if number is not None else ""
        # 预览区选中复制后浏览器可能重新序列化引号。
        face = next((name for name in LATIN if name in style), None)
        if not face:
            return source
        runs = _office_math_part(root, face)
    except (ValueError, ET.ParseError, RecursionError):
        return source
    return ('<!--[if gte msEquation 12]><m:oMath>' + runs +
            '</m:oMath><![endif]--><![if !msEquation]>' + source + '<![endif]>')


def word_clipboard_layout(document):
    """在生成 CF_HTML 偏移量之前补全 Word 粘贴时需要的表格和段落属性。"""
    # 先识别编号公式行，再包裹 Office 条件注释，以免打断表格匹配。
    document = _word_block_layout(document)
    if "<mn " in document:
        document = _MATH_FRAGMENT.sub(_office_math, document)
        if "msEquation 12" in document:
            document = document.replace("<html", '<html xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"', 1)
    return document


def _word_block_layout(document):
    if "<caption" in document or "<figcaption" in document:
        document = _CAPTION_HTML.sub(_word_caption, document)
    if "<figure" in document:
        # Word 不识别 figure 的居中规则，把图片放进独立段落，题注留在段落外。
        document = re.sub(
            r'<figure\b[^>]*?text-align:\s*(left|right|center);[^>]*>\s*(<img\b[^>]*>)',
            r'<figure><p align="\1" style="text-align:\1;text-indent:0;margin:0;'
            r'line-height:normal;page-break-after:avoid;">\2</p>', document, flags=re.I)
    if '<table' not in document:
        return document
    document = _SIMPLE_CELL.sub(
        lambda m: f'{m[1]}<p align="{m[2]}" style="{m[3]}margin:0;">{m[4]}</p>', document)
    if '<math' not in document:
        return document

    def equation(match):
        # 与导出的 8 / 84 / 8 三列等比。Word 可能忽略 colgroup，
        # 还会为裸文本套用默认段落，因此同时指定 td 和 p 的对齐方式。
        cells = []
        small = re.search(r"font-size:\s*10\.5pt\b", match[0].partition(">")[0])
        text = _TEXT.replace("12pt", "10.5pt") if small else _TEXT
        widths = (8, 84, 8)
        for width, align, content in zip(widths, ('left', 'center', 'right'),
                                         ('&#160;', match['math'], match['number'])):
            nowrap = 'white-space:nowrap;' if align == 'right' else ''
            cells.append(
                f'<td width="{width}%" align="{align}" valign="middle" '
                f'style="width:{width}%;mso-width-percent:{width * 10};'
                f'border:none;padding:0cm;vertical-align:middle;text-align:{align};{nowrap}">'
                f'<p align="{align}" style="{text}margin:0cm;text-indent:0cm;'
                f'line-height:normal;text-align:{align};{nowrap}">{content}</p></td>')
        cols = ''.join(f'<col width="{w}%" style="width:{w}%;">' for w in widths)
        return (
            '<table class="md2word-equation" width="100%" align="center" border="0" '
            f'cellpadding="0" cellspacing="0" style="{_TABLE_STYLE}border:none;'
            'mso-padding-alt:0cm 0cm 0cm 0cm;"><colgroup>' + cols + '</colgroup>'
            '<tbody><tr style="page-break-inside:avoid;">' + ''.join(cells) +
            '</tr></tbody></table>')

    return _NUMBERED_ROW.sub(equation, document)


def preview_page(source, basic=False, settings=DEFAULT):
    """返回安全的预览页。无 WebView2 时将 MathML 退化为可读的 TeX。"""
    content = None if source is None else _formatted_body(source, False, settings)
    return _preview_document(content, basic, settings)


def _preview_document(content, basic, settings):
    if content is None:
        body = "<aside><strong>等待转换</strong><p>在左侧粘贴 Markdown，点击“转换并复制”后查看排版。</p></aside>"
    else:
        body = "<main>" + content + "</main>"
    if basic:
        def math_text(match):
            tex = re.search(r"<annotation\b[^>]*>(.*?)</annotation>", match[0], re.S)
            return "<code>%s</code>" % tex[1] if tex else match[0]

        return re.sub(r"<math\b[^>]*>.*?</math>", math_text, body, flags=re.S)
    style = _CSS
    c = settings
    style += (f".paper{{padding:{c.top}cm {c.right}cm {c.bottom}cm {c.left+c.gutter}cm}}"
              f".pageNo{{right:{c.right}cm}}")
    return ('<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
            '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; '
            'style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">'
            '<style>' + style + '</style></head><body>' + body + '</body></html>')
