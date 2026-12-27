"""将 Pandoc 输出的 Word 表格和段落对齐到程序预览，长度单位为 twip。"""
import re
import unicodedata
import xml.etree.ElementTree as ET

from thesis import DEFAULT, TABLES, ALIGN, bookmark, note_paragraph, CAPTION_NUMBER

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
# Pandoc 的 DOCX 读取器按标准前缀定位图片，保留绘图命名空间。
for prefix, namespace in (("wp", "wordprocessingDrawing"), ("a", "main"), ("pic", "picture")):
    ET.register_namespace(prefix, "http://schemas.openxmlformats.org/drawingml/2006/" + namespace)
ET.register_namespace("w", W[1:-1])
ET.register_namespace("m", M[1:-1])
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

# A4，左右各留 90 磅，正文 8306 twip，按 96 dpi 折合预览的 554 px。
PAGE_WIDTH, PAGE_HEIGHT, SIDE = 11906, 16838, 1800
TEXT_WIDTH = PAGE_WIDTH - 2 * SIDE


def _xml(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def child(node, tag, **attrs):
    item = node.find(W + tag)
    if item is None:
        item = ET.SubElement(node, W + tag)
    for key, value in attrs.items():
        item.set(W + key, str(value))
    return item


def _props(node, tag):
    props = node.find(W + tag)
    if props is None:
        props = ET.Element(W + tag)
        node.insert(0, props)
    return props


def _latin_font(fonts, face):
    # Word 的主题字体优先级高于 ascii / hAnsi。
    for key in ("asciiTheme", "hAnsiTheme"):
        fonts.attrib.pop(W+key, None)
    fonts.set(W+"ascii", face)
    fonts.set(W+"hAnsi", face)


def _styles(raw, cfg):
    root = ET.fromstring(raw)
    styles = {s.get(W + "styleId"): s for s in root.findall(W + "style")}
    for fonts in root.iter(W+"rFonts"):
        _latin_font(fonts, cfg.latin)
    for name, style in styles.items():
        if re.fullmatch(r"(?:Title|Subtitle|Heading[1-9])Char", name or ""):
            fonts = child(child(style, "rPr"), "rFonts")
            fonts.attrib.pop(W+"eastAsiaTheme", None)
            fonts.set(W+"eastAsia", cfg.heading)
            _latin_font(fonts, cfg.latin)

    def font(style, latin, chinese, size, color, bold=False):
        run = child(style, "rPr")
        run.clear()
        child(run, "rFonts", ascii=latin, hAnsi=latin, eastAsia=chinese)
        if bold:
            child(run, "b")
        child(run, "color", val=color)
        child(run, "sz", val=int(size * 2))

    colour = "000000" if cfg.thesis else "202B38"
    font(styles["Normal"], cfg.latin, cfg.font, cfg.size, colour)
    line = int(cfg.line * 20)
    rule = "exact" if cfg.fixed else "atLeast"
    for name, after in (("BodyText", cfg.after * 20), ("FirstParagraph", cfg.after * 20), ("Compact", 40)):
        if name in styles:
            child(child(styles[name], "pPr"), "spacing", before=0, after=int(after),
                  line=line, lineRule=rule)
    for name in ("ImageCaption", "TableCaption", "Caption"):
        if name in styles:
            font(styles[name], cfg.latin, cfg.font, cfg.caption, colour, cfg.bold)
    # 标题的中文、英文分别指定字体，避免标题数字继承黑体。
    heading_sizes = {f"Heading{i}": size for i, size in enumerate(cfg.sizes, 1)}
    for name, style in styles.items():
        if name not in ("Title", "Subtitle", "TOCHeading", "AbstractTitle") and not re.fullmatch(
                r"Heading[1-9]", name or ""):
            continue
        props = child(style, "pPr")
        if name in heading_sizes:
            size = heading_sizes[name]
            level = int(name[7:])
            before, after = cfg.gap[level - 1] if level <= 3 else (12, 6)
            child(props, "spacing", before=round(before*20), after=round(after*20),
                  line=line if cfg.fixed else round(size * 1.5) * 20, lineRule=rule)
            if cfg.handbook:
                jc = child(props, "jc", val="center" if level == 1 else "left")
                props.remove(jc)
                props.insert(next((i for i, el in enumerate(props) if el.tag == W+"outlineLvl"), len(props)), jc)
            font(style, cfg.latin, cfg.heading, size, "000000" if cfg.thesis else "233D57", bold=True)
        else:
            run = child(style, "rPr")
            fonts = child(run, "rFonts")
            fonts.clear()  # 清掉主题字体，否则 Word 会优先使用主题。
            fonts.attrib.update({W+"ascii": cfg.latin, W+"hAnsi": cfg.latin, W+"eastAsia": cfg.heading})
            run.remove(fonts)
            run.insert(0, fonts)
        indent = child(props, "ind", firstLine=0, firstLineChars=0)
        props.remove(indent)
        props.insert(next((i for i, el in enumerate(props) if el.tag in
                           (W+"contextualSpacing", W+"jc", W+"outlineLvl")), len(props)), indent)
    header = styles["Table"].find(W + "tblStylePr[@" + W + "type='firstRow']")
    if header is not None:
        header[:] = []
        if cfg.cell_format(True).bold:
            child(child(header, "rPr"), "b")
    return _xml(root)


def _numbered(rows):
    if len(rows) != 1:
        return False
    cells = rows[0].findall(W + "tc")
    return (len(cells) == 3 and not "".join(cells[0].itertext()).strip()
            and cells[1].find(".//" + M + "oMath") is not None
            and re.fullmatch(r"\([^)]+\)", "".join(cells[2].itertext()).strip()) is not None)


def _widths(grid, rows, total, equation):
    # Markdown 未指定列宽时 Pandoc 生成等宽网格。按各列最长内容估算
    # 浏览器自动布局，避免短单位列和长中文名称列均分宽度。
    weights = [int(col.get(W + "w", 0)) for col in grid]
    if equation:
        weights = [8, 84, 8]
    elif len(set(weights)) == 1:
        weights = [2.5] * len(grid)
        for row in rows:
            cells = row.findall(W + "tc")
            if len(cells) != len(grid):
                continue
            bold = 1.06 if row.find(W + "trPr/" + W + "tblHeader") is not None else 1
            for i, cell in enumerate(cells):
                text = "".join(n.text or "" for n in cell.iter() if n.tag in (W+"t", M+"t"))
                em = sum(1 if unicodedata.east_asian_width(c) in ("W", "F") else .52 for c in text)
                weights[i] = max(weights[i], min(24, em * bold + 1.32))
    base = sum(weights)
    sizes = [round(total * weight / base) for weight in weights]
    sizes[max(range(len(sizes)), key=sizes.__getitem__)] += total - sum(sizes)
    return sizes


def _cell_paragraph(p, pr, fmt, size, header):
    # Pandoc 会把 Markdown 的列对齐写成直接段落格式，需显式覆盖。
    if pr.find(W+"numPr") is None:
        child(pr, "ind", left=0, right=0, firstLine=0, firstLineChars=0)
    align = pr.find(W+"jc")
    if fmt.align or align is None:
        child(pr, "jc", val=fmt.align or ("center" if header else "left"))
    for run in p.iter(W+"r"):
        if run.find(W+"t") is None:
            continue
        props = _props(run, "rPr")
        fonts = child(props, "rFonts", ascii=fmt.latin, hAnsi=fmt.latin, eastAsia=fmt.font)
        for attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme"):
            fonts.attrib.pop(W+attr, None)
        # 保留单独标出的 **加粗** 和 *斜体*。
        if fmt.bold:
            child(props, "b", val=1)
        if fmt.italic:
            child(props, "i", val=1)
        child(props, "sz", val=round(size*2))


def _math_text(p, cfg, size=None):
    """仅给原生公式中的字母、数字指定西文字体，保留数学结构和运算符字体。"""
    for run in p.iter(M+"r"):
        token = run.find(M+"t")
        if token is None:
            continue
        latin = re.search("[A-Za-z0-9]", token.text or "")
        if not latin and size is None:
            continue
        props = run.find(W+"rPr")
        if props is None:
            props = ET.Element(W+"rPr")
            run.insert(list(run).index(token), props)
        if latin:
            _latin_font(child(props, "rFonts"), cfg.latin)
        if size is not None:
            child(props, "sz", val=round(size*2))


def _caption_text(p, cfg):
    """题号和题名可能被书签拆成多个文字段，逐段指定字体和字号。"""
    _math_text(p, cfg, cfg.caption)
    for run in p.iter(W+"r"):
        if run.find(W+"t") is None:
            continue
        props = _props(run, "rPr")
        fonts = child(props, "rFonts", eastAsia=cfg.font)
        fonts.attrib.pop(W+"eastAsiaTheme", None)
        _latin_font(fonts, cfg.latin)
        child(props, "b", val=int(cfg.bold))
        child(props, "sz", val=round(cfg.caption * 2))
        child(props, "szCs", val=round(cfg.caption * 2))


def _small_text(p, cfg):
    _math_text(p, cfg, 10.5)
    for run in p.iter(W+"r"):
        if run.find(W+"t") is not None:
            props = _props(run, "rPr")
            fonts = child(props, "rFonts", eastAsia=cfg.font)
            _latin_font(fonts, cfg.latin)
            child(props, "sz", val=21)


def _table(tbl, total, default, cfg):
    rows = tbl.findall(W + "tr")
    equation = _numbered(rows)
    # 表格和编号公式都以扣除页边距、装订线后的正文宽度为准。
    template_table = not default and not equation
    if template_table:
        preferred = tbl.find(W+"tblPr/"+W+"tblW")
        if preferred is not None:
            unit = preferred.get(W+"type")
            value = int(preferred.get(W+"w", "0"))
            if unit == "pct":
                value = round(total * value / 5000)
            if unit in ("pct", "dxa") and 0 < value <= total:
                return 0  # 明确指定的窄表沿用模板
    grid = tbl.findall(W + "tblGrid/" + W + "gridCol")
    if not grid or (equation and len(grid) != 3):
        return 0
    widths = _widths(grid, rows, total, equation)
    props = _props(tbl, "tblPr")
    reset = ("tblW", "jc", "tblCellSpacing", "tblInd", "tblLayout")
    if not template_table:
        reset += ("tblBorders", "tblCellMar")
    for tag in reset:
        for el in props.findall(W + tag):
            props.remove(el)
    child(props, "tblW", type="dxa", w=total)
    child(props, "jc", val="center")
    child(props, "tblCellSpacing", type="dxa", w=0)
    child(props, "tblInd", type="dxa", w=0)
    if not equation and not template_table:
        borders = child(props, "tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            if cfg.table == TABLES[0]:
                child(borders, edge, val="single", sz=6, color="B8C3CF")
            elif cfg.table == TABLES[1] and edge in ("top", "bottom"):
                child(borders, edge, val="single", sz=12, color="000000")
            else:
                child(borders, edge, val="nil")
    child(props, "tblLayout", type="fixed")
    if not template_table:
        margins = child(props, "tblCellMar")
        pad = round(cfg.cell_padding_pt * 20)
        for edge, width in zip(("top", "left", "bottom", "right"), (80, pad, 80, pad)):
            child(margins, edge, type="dxa", w=0 if equation else width)
    for look in props.findall(W + "tblLook"):
        props.remove(look)
        props.append(look)
    for col, width in zip(grid, widths):
        col.set(W + "w", str(width))
    formats = (cfg.cell_format(False), cfg.cell_format(True))
    for row in rows:
        if default:
            row_props = _props(row, "trPr")
            if row_props.find(W + "cantSplit") is None:
                row_props.insert(0, ET.Element(W + "cantSplit"))
        header = row.find(W + "trPr/" + W + "tblHeader") is not None
        index = 0
        for cell in row.findall(W + "tc"):
            tc = _props(cell, "tcPr")
            span = tc.find(W + "gridSpan")
            end = index + (int(span.get(W + "val")) if span is not None else 1)
            tcw = child(tc, "tcW", type="dxa", w=sum(widths[index:end]))
            tc.remove(tcw)
            tc.insert(0, tcw)
            if template_table:
                index = end
                continue
            if not equation and cfg.table != TABLES[0]:
                edges = child(tc, "tcBorders")
                for side in ("top", "left", "bottom", "right"):
                    outer = (side=="top" and row is rows[0]) or (side=="bottom" and row is rows[-1])
                    if cfg.table == TABLES[1] and (outer or (side=="bottom" and header)):
                        child(edges, side, val="single", sz=12 if outer else 6, color="000000")
                    else:
                        child(edges, side, val="nil")
            if equation and index == 2:
                child(tc, "noWrap", val=1)
            child(tc, "vAlign", val="center" if equation else formats[header].vertical)
            for p in cell.findall(W + "p"):
                pr = _props(p, "pPr")
                if default and cfg.handbook:
                    child(pr, "spacing", before=0, after=0, line=240, lineRule="auto")
                    if equation:
                        _small_text(p, cfg)
                else:
                    child(pr, "spacing", before=0, after=0, line=420, lineRule="atLeast")
                if equation:
                    child(pr, "ind", left=0, right=0, leftChars=0, rightChars=0, firstLine=0, firstLineChars=0)
                    child(pr, "jc", val=("left", "center", "right")[index])
                else:
                    _cell_paragraph(p, pr, formats[header], cfg.cell, header)
                    if cfg.handbook:
                        _math_text(p, cfg, cfg.cell)
            index = end
    return int(equation or template_table)


def _fit_images(body, limit):
    for drawing in body.iter(W+"drawing"):
        extent = drawing.find(".//{*}extent")
        if extent is None:
            continue
        w, h = int(extent.get("cx", 0)), int(extent.get("cy", 0))
        if w > limit:
            for dims in [extent, *drawing.findall(".//{*}xfrm/{*}ext")]:
                dims.set("cx", str(limit))
                dims.set("cy", str(round(h * limit / w)))


def _references(body):
    """Pandoc 内部链接转换为 Word 书签和可用 F9 更新的 REF 域。"""
    links = [(p, link) for p in body.iter(W+"p") for link in p.findall(W+"hyperlink")
             if re.fullmatch(r"MDW[0-9a-f]{20}", link.get(W+"anchor", ""))]
    if not links:
        return False
    targets = {}
    def add_target(number, paragraph):
        key = bookmark(number)
        # 同号目标无法确定指向，禁止把引用静默指到另一幅图或公式。
        targets[key] = paragraph if key not in targets else None

    for table in body.iter(W+"tbl"):
        rows = table.findall(W+"tr")
        if _numbered(rows):
            p = rows[0].findall(W+"tc")[2].find(W+"p")
            if p is not None:
                add_target("".join(p.itertext()).strip(), p)
    for p in body.iter(W+"p"):
        style = p.find(W+"pPr/"+W+"pStyle")
        if style is not None and style.get(W+"val") in ("ImageCaption", "TableCaption", "Caption"):
            prefix = CAPTION_NUMBER.match("".join(p.itertext()))
            if prefix:
                add_target(prefix[0], p)
    used = set()
    current = max((int(x.get(W+"id", 0)) for x in body.iter(W+"bookmarkStart")), default=0)
    for parent, link in links:
        key = link.get(W+"anchor")
        target = targets.get(key)
        if target is None:
            raise ValueError("无法唯一定位交叉引用，请检查题注或编号：" + "".join(link.itertext()))
        if key not in used:
            used.add(key)
            current += 1
            # 仅圈定题注编号，避免引用时带入整段图名。
            number = "".join(link.itertext())
            remaining = len(number)
            for run in list(target.findall(W+"r")):
                t = run.find(W+"t")
                if t is None:
                    continue
                value = t.text or ""
                if len(value) > remaining:
                    extra = ET.Element(W+"r")
                    rest = ET.SubElement(extra, W+"t", {"{http://www.w3.org/XML/1998/namespace}space":"preserve"})
                    t.text, rest.text = value[:remaining], value[remaining:]
                    target.insert(list(target).index(run)+1, extra)
                remaining -= len(value)
                if remaining <= 0:
                    break
            if remaining > 0:
                raise ValueError("无法匹配题注编号：" + number)
            target.insert(1, ET.Element(W+"bookmarkStart", {W+"id":str(current), W+"name":key}))
            target.insert(list(target).index(run)+1, ET.Element(W+"bookmarkEnd", {W+"id":str(current)}))
        link.tag = W+"fldSimple"
        link.attrib = {W+"instr": " REF " + key + " \\h "}
        for prop in link.iter(W+"rPr"):
            for style in prop.findall(W+"rStyle"):
                prop.remove(style)
    return True


def apply_layout(files, default, settings=None):
    """自定义模板沿用自己的版心和样式，校准公式与表格宽度。"""
    root = ET.fromstring(files["word/document.xml"])
    body = root.find(W + "body")
    section = child(body, "sectPr")
    cfg = settings or DEFAULT
    total = TEXT_WIDTH
    captions = []
    if default:
        files["word/styles.xml"] = _styles(files["word/styles.xml"], cfg)
        _math_text(body, cfg)
        child(section, "pgSz", w=PAGE_WIDTH, h=PAGE_HEIGHT)
        margins = {key: round(getattr(cfg, key) * 1440 / 2.54)
                   for key in ("left", "right", "top", "bottom", "gutter")}
        child(section, "pgMar", header=850 if cfg.thesis else 720,
              footer=992 if cfg.handbook else (850 if cfg.thesis else 720), **margins)
        total = PAGE_WIDTH - sum(margins[k] for k in ("left", "right", "gutter"))
        # Pandoc 缺少此设置时，Word 会以旧版兼容模式重新计算表格宽度。
        settings = files["word/settings.xml"]
        if b'compatibilityMode' not in settings:
            compat = (b'<w:compat><w:compatSetting w:name="compatibilityMode" '
                      b'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>')
            files["word/settings.xml"] = settings.replace(b"<w:rsids", compat + b"<w:rsids", 1)
        # 只将短说明与紧接的独立公式绑定，不把长段、连续公式一起推到下一页。
        for previous, following in zip(body, list(body)[1:]):
            if previous.tag != W + "p" or previous.find(M + "oMathPara") is not None:
                continue
            if not ((following.tag == W + "p" and following.find(M + "oMathPara") is not None)
                    or (following.tag == W + "tbl" and _numbered(following.findall(W + "tr")))):
                continue
            text = "".join(n.text or "" for n in previous.iter(W + "t")).strip()
            if 0 < len(text) <= 60 and previous.find(".//" + W + "br") is None:
                props = _props(previous, "pPr")
                child(props, "keepNext")
                child(props, "keepLines")
        in_references = False
        for index, p in enumerate(body):
            if p.tag != W+"p":
                continue
            pr = _props(p, "pPr")
            style = pr.find(W+"pStyle")
            name = style.get(W+"val") if style is not None else "Normal"
            if cfg.handbook and name == "Heading1":
                title = "".join("".join(p.itertext()).split())
                in_references = title == "参考文献"
                if title in ("参考文献", "致谢"):
                    for run in p.iter(W+"r"):
                        child(_props(run, "rPr"), "b", val=0)
            if index and cfg.chapter_break and name == "Heading1" and any(
                    el.tag in (W+"p", W+"tbl") for el in body[:index]):
                child(pr, "pageBreakBefore")
            if name in ("ImageCaption", "TableCaption", "Caption"):
                captions.append(p)
                child(pr, "jc", val="center")
                child(pr, "ind", left=0, right=0, leftChars=0, rightChars=0, firstLine=0, firstLineChars=0)
                child(pr, "spacing", before=80, after=80,
                      line=240 if cfg.handbook else round(cfg.line*20),
                      lineRule="auto" if cfg.handbook else "atLeast")
                if name=="TableCaption":
                    child(pr, "keepNext")
                continue
            if p.find(".//"+W+"drawing") is not None and not any(
                    (t.text or "").strip() for t in p.iter(W+"t")):
                child(pr, "jc", val=("center","left","right")[ALIGN.index(cfg.align)])
                child(pr, "spacing", line=240, lineRule="auto")
                child(pr, "ind", firstLine=0, firstLineChars=0)
                child(pr, "keepNext")
                continue
            if cfg.handbook and name in ("FirstParagraph", "BodyText", "Normal", "Compact", "Bibliography"):
                text = "".join(t.text or "" for t in p.iter(W+"t"))
                if text and (in_references or note_paragraph(text)):
                    _small_text(p, cfg)
                    child(pr, "spacing", before=0, after=0,
                          line=round(cfg.line*20) if in_references else 240,
                          lineRule="exact" if in_references else "auto")
                    if pr.find(W+"numPr") is None:
                        indent = 2 if text.lstrip().startswith("式中") else 0
                        child(pr, "ind", firstLineChars=indent*100, firstLine=indent*210)
                        child(pr, "jc", val="both" if in_references else "left")
                    continue
            if p.find(M + "oMathPara") is not None:
                if cfg.handbook:
                    _math_text(p, cfg, 10.5)
                child(pr, "keepLines")
                child(pr, "spacing", before=100, after=100, line=240, lineRule="auto")
                child(pr, "jc", val="center")
            elif pr.find(W + "numPr") is not None:
                child(pr, "spacing", before=0, after=40, line=420, lineRule="atLeast")
            else:
                # BodyText 也被表格和列表样式继承。只对正文中有实际文字的段落
                # 设置首行缩进和对齐，不影响独立公式或图片。
                if name in ("FirstParagraph", "BodyText", "Normal") and any(
                        (t.text or "").strip() for t in p.iter(W + "t")):
                    # 字符单位为百分之一字符。480 twip 是 12 磅正文的兼容值。
                    child(pr, "ind", firstLineChars=cfg.indent*100,
                          firstLine=round(cfg.indent*cfg.size*20))
                    child(pr, "spacing", before=0, after=int(cfg.after*20), line=int(cfg.line*20),
                          lineRule="exact" if cfg.fixed else "atLeast")
                    if pr.find(W+"jc") is None:
                        align = cfg.body_alignment
                        child(pr, "jc", val="both" if align == "justify" else align)
    else:
        page, margins = section.find(W + "pgSz"), section.find(W + "pgMar")
        if page is not None and margins is not None:
            total = int(page.get(W+"w", PAGE_WIDTH)) - sum(
                int(margins.get(W+k, SIDE)) for k in ("left", "right"))
            total -= int(margins.get(W+"gutter", 0))
    count = sum(_table(tbl, total, default, cfg) for tbl in body.findall(W + "tbl"))
    if default:
        _fit_images(body, total * 635 * cfg.image // 100)
    if _references(body):
        count += 1
    for p in captions:
        _caption_text(p, cfg)
    if count or default:
        files["word/document.xml"] = _xml(root)
    return count

