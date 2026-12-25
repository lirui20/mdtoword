"""将 Pandoc 输出的 Word 表格和段落对齐到程序预览，长度单位为 twip。"""
import re
import unicodedata
import xml.etree.ElementTree as ET

from preview import HEADING_SIZES

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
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


def _styles(raw):
    root = ET.fromstring(raw)
    styles = {s.get(W + "styleId"): s for s in root.findall(W + "style")}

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
    # 标题字体对中英文都生效。文档标题、目录和更深层级沿用原有字号与颜色。
    heading_sizes = {f"Heading{i}": size for i, size in enumerate(HEADING_SIZES, 1)}
    for name, style in styles.items():
        if name not in ("Title", "Subtitle", "TOCHeading", "AbstractTitle") and not re.fullmatch(
                r"Heading[1-9]", name or ""):
            continue
        props = child(style, "pPr")
        if name in heading_sizes:
            size = heading_sizes[name]
            child(props, "spacing", before=240, after=120,
                  line=round(size * 1.5) * 20, lineRule="atLeast")
            font(style, "SimHei", "黑体", size, "233D57", bold=True)
        else:
            run = child(style, "rPr")
            fonts = child(run, "rFonts")
            fonts.clear()  # 清掉主题字体，否则 Word 会优先使用主题。
            fonts.attrib.update({W+"ascii": "SimHei", W+"hAnsi": "SimHei", W+"eastAsia": "黑体"})
            run.remove(fonts)
            run.insert(0, fonts)
        indent = child(props, "ind", firstLine=0, firstLineChars=0)
        props.remove(indent)
        props.insert(next((i for i, el in enumerate(props) if el.tag in
                           (W+"contextualSpacing", W+"jc", W+"outlineLvl")), len(props)), indent)
    header = styles["Table"].find(W + "tblStylePr[@" + W + "type='firstRow']")
    if header is not None:
        header[:] = []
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


def _table(tbl, total, default):
    rows = tbl.findall(W + "tr")
    equation = _numbered(rows)
    if not default and not equation:
        return 0
    grid = tbl.findall(W + "tblGrid/" + W + "gridCol")
    if not grid or (equation and len(grid) != 3):
        return 0
    widths = _widths(grid, rows, total, equation)
    props = _props(tbl, "tblPr")
    for tag in ("tblW", "jc", "tblInd", "tblBorders", "tblLayout", "tblCellMar"):
        for el in props.findall(W + tag):
            props.remove(el)
    child(props, "tblW", type="dxa", w=total)
    child(props, "jc", val="center")
    if not equation:
        borders = child(props, "tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            child(borders, edge, val="single", sz=6, color="B8C3CF")
    child(props, "tblLayout", type="fixed")
    margins = child(props, "tblCellMar")
    for edge, width in zip(("top", "left", "bottom", "right"), (80, 150, 80, 150)):
        child(margins, edge, type="dxa", w=0 if equation else width)
    for look in props.findall(W + "tblLook"):
        props.remove(look)
        props.append(look)
    for col, width in zip(grid, widths):
        col.set(W + "w", str(width))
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
            child(tc, "vAlign", val="center")
            for p in cell.findall(W + "p"):
                pr = _props(p, "pPr")
                child(pr, "spacing", before=0, after=0, line=420, lineRule="atLeast")
                if equation:
                    child(pr, "ind", left=0, right=0, firstLine=0)
                    child(pr, "jc", val=("left", "center", "right")[index])
                elif header:
                    if pr.find(W + "jc") is None:
                        child(pr, "jc", val="center")
                    for run in p.findall(W + "r"):
                        child(_props(run, "rPr"), "b")
            index = end
    return int(equation)


def apply_layout(files, default):
    """自定义模板沿用自己的版心和样式，只校准编号公式。"""
    root = ET.fromstring(files["word/document.xml"])
    body = root.find(W + "body")
    section = child(body, "sectPr")
    total = TEXT_WIDTH
    if default:
        files["word/styles.xml"] = _styles(files["word/styles.xml"])
        child(section, "pgSz", w=PAGE_WIDTH, h=PAGE_HEIGHT)
        child(section, "pgMar", top=1440, right=SIDE, bottom=1440, left=SIDE,
              header=720, footer=720, gutter=0)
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
        for p in body.findall(W + "p"):
            pr = _props(p, "pPr")
            if p.find(M + "oMathPara") is not None:
                child(pr, "keepLines")
                child(pr, "spacing", before=100, after=100, line=240, lineRule="auto")
                child(pr, "jc", val="center")
            elif pr.find(W + "numPr") is not None:
                child(pr, "spacing", before=0, after=40, line=420, lineRule="atLeast")
            else:
                # BodyText 也被表格和列表样式继承。只对正文中有实际文字的段落
                # 设置首行缩进，不给单独的数学对象或图片增加偏移。
                style = pr.find(W + "pStyle")
                name = style.get(W + "val") if style is not None else "Normal"
                if name in ("FirstParagraph", "BodyText", "Normal") and any(
                        (t.text or "").strip() for t in p.iter(W + "t")):
                    # 字符单位为百分之一字符。480 twip 是 12 磅正文的兼容值。
                    child(pr, "ind", firstLineChars=200, firstLine=480)
    else:
        page, margins = section.find(W + "pgSz"), section.find(W + "pgMar")
        if page is not None and margins is not None:
            total = int(page.get(W+"w", PAGE_WIDTH)) - sum(
                int(margins.get(W+k, SIDE)) for k in ("left", "right"))
    count = sum(_table(tbl, total, default) for tbl in body.findall(W + "tbl"))
    if count or default:
        files["word/document.xml"] = _xml(root)
    return count

