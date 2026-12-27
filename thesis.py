"""论文预设与 Markdown 编号。原文、代码块和显式编号保留在编辑器中。"""
from dataclasses import asdict, dataclass, replace
import hashlib
import json
import os
from pathlib import Path
import re
import tempfile

FONTS = ("宋体", "黑体", "楷体", "仿宋", "微软雅黑")
# 采用中文 Word 的字号顺序。配置文件和转换器继续使用精确的磅值。
FONT_SIZES = {
    "初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18,
    "三号": 16, "小三": 15, "四号": 14, "小四": 12, "五号": 10.5, "小五": 9,
    "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5,
}
FONT_FIELDS = ("size", "h1", "h2", "h3", "cell", "caption")
NUMBERS = ("保留原编号", "全文连续", "按章编号")
CHAPTERS = ("识别一级标题", "自定义章节号")
SEPARATORS = ("点号  (3.2)", "短横线  (3-2)")
TABLES = ("普通网格", "三线表", "无边框")
ALIGN = ("居中", "左对齐", "右对齐")
BODY_ALIGN = {"两端对齐": "justify", "左对齐": "left", "居中": "center", "右对齐": "right"}
LATIN = ("Times New Roman", "Arial", "Calibri")
CELL_ALIGN = ALIGN + ("跟随 Markdown",)
VERTICAL = ("居中", "靠上", "靠下")
TEXT_STYLES = ("常规", "加粗", "斜体", "加粗斜体")
INHERIT = "跟随正文"
DESIGN_2019 = "本科毕业设计（论文）· 2019 手册"


def note_paragraph(text):
    """只对独立的注释使用五号单倍行距，后面接续分析的段落按正文排版。"""
    text = text.strip()
    if not re.match(r"^(?:式中|(?:图中|表中)?数据来源)\s*[：:]", text):
        return False
    return not re.search(r"[。！？!?]\s*\S", text)


@dataclass(frozen=True)
class CellFormat:
    font: str
    latin: str
    align: str
    vertical: str
    bold: bool
    italic: bool


@dataclass(frozen=True)
class Layout:
    preset: str = "默认文档"
    font: str = "宋体"
    size: float = FONT_SIZES["小四"]
    latin: str = "Times New Roman"
    heading: str = "黑体"
    h1: float = FONT_SIZES["小二"]
    h2: float = FONT_SIZES["三号"]
    h3: float = FONT_SIZES["四号"]
    line: float = 21
    fixed: bool = False
    body_align: str = "两端对齐"
    indent: int = 2
    after: float = 8
    top: float = 2.54
    bottom: float = 2.54
    left: float = 3.175
    right: float = 3.175
    gutter: float = 0
    chapter_break: bool = False
    table: str = TABLES[0]
    cell: float = 12
    cell_font: str = INHERIT
    cell_latin: str = INHERIT
    cell_align: str = ALIGN[0]
    header_align: str = ALIGN[0]
    cell_vertical: str = VERTICAL[0]
    cell_style: str = TEXT_STYLES[0]
    header_style: str = TEXT_STYLES[1]
    image: int = 100
    align: str = ALIGN[0]
    caption: float = 10.5
    bold: bool = True
    figures: bool = False
    caption_chapters: bool = False
    numbering: str = NUMBERS[0]
    start: int = 1
    chapter_mode: str = CHAPTERS[0]
    chapter: int = 1
    separator: str = SEPARATORS[0]
    resource: str = ""

    @property
    def body_alignment(self):
        return BODY_ALIGN[self.body_align]

    @property
    def sizes(self):
        return self.h1, self.h2, self.h3, 12, 11, 10

    @property
    def handbook(self):
        return self.preset == DESIGN_2019

    @property
    def gap(self):
        return ((self.line / 2, self.line / 2),) * 3 if self.handbook else ((12, 6),) * 3

    def equation_prefix(self, chapter):
        if self.numbering != NUMBERS[2]:
            return ""
        number = self.chapter if self.chapter_mode == CHAPTERS[1] else chapter or 1
        return str(number) + ("." if self.separator == SEPARATORS[0] else "-")

    @property
    def cell_padding_pt(self):
        """单元格左右内边距，不改变整表宽度。三线表没有竖线，保留更多文字空间。"""
        return 3 if self.table == TABLES[1] else 7.5

    def cell_format(self, header):
        align = self.header_align if header else self.cell_align
        style = self.header_style if header else self.cell_style
        return CellFormat(
            self.font if self.cell_font == INHERIT else self.cell_font,
            self.latin if self.cell_latin == INHERIT else self.cell_latin,
            ("center", "left", "right", "")[CELL_ALIGN.index(align)],
            ("center", "top", "bottom")[VERTICAL.index(self.cell_vertical)],
            "加粗" in style, "斜体" in style)

    def serial(self):
        return json.dumps(asdict(self), ensure_ascii=False)


DEFAULT = Layout()
HANDBOOK = replace(DEFAULT, preset=DESIGN_2019, heading="宋体", h1=FONT_SIZES["小三"],
                   h2=FONT_SIZES["四号"], h3=FONT_SIZES["小四"], line=22, fixed=True,
                   after=0, top=2.5, bottom=2.5, left=2.5, right=2.5, chapter_break=True,
                   table=TABLES[1], cell=FONT_SIZES["五号"], header_style=TEXT_STYLES[0],
                   figures=True, caption_chapters=True, numbering=NUMBERS[2])
PRESETS = {p.preset: p for p in (DEFAULT, HANDBOOK)}
OPTIONS = dict(font=FONTS, heading=FONTS, latin=LATIN, body_align=tuple(BODY_ALIGN),
               cell_font=(INHERIT, *FONTS), cell_latin=(INHERIT, *LATIN),
               header_align=CELL_ALIGN, cell_align=CELL_ALIGN, cell_vertical=VERTICAL,
               header_style=TEXT_STYLES, cell_style=TEXT_STYLES,
               table=TABLES, align=ALIGN, numbering=NUMBERS, chapter_mode=CHAPTERS, separator=SEPARATORS)
FONT_RANGE = (min(FONT_SIZES.values()), max(FONT_SIZES.values()), .5)
LIMITS = dict(indent=(0, 6, 1), line=(12, 48, .5), after=(0, 36, .5),
              top=(1, 6, .05), bottom=(1, 6, .05), left=(1, 6, .05),
              right=(1, 6, .05), gutter=(0, 2, .1),
              image=(10, 100, 1), start=(1, 999, 1), chapter=(1, 999, 1))
LIMITS.update(dict.fromkeys(FONT_FIELDS, FONT_RANGE))


def config_path():
    return Path(os.getenv("LOCALAPPDATA") or Path.home()) / "md2word" / "layout.json"


def load_layout(preset=None):
    """不指定名称时读取上次应用的预设，兼容旧版单份设置。"""
    fallback = PRESETS.get(preset, DEFAULT)
    try:
        saved = json.loads(config_path().read_text(encoding="utf8"))
        if not isinstance(saved, dict):
            return fallback
        profiles = saved.pop("profiles", {})
        resource = saved.get("resource", "")
        if not isinstance(resource, str):
            return fallback
        active = saved.get("preset")
        if preset is None:
            preset = active if active in PRESETS else DEFAULT.preset
        fallback = replace(PRESETS.get(preset, DEFAULT), resource=resource)
        if active != preset:
            saved = profiles.get(preset) if isinstance(profiles, dict) else None
            if not isinstance(saved, dict) or saved.get("preset") != preset:
                return fallback
        saved["resource"] = resource
        value = replace(fallback, **saved)
        for name, options in OPTIONS.items():
            if getattr(value, name) not in options:
                return fallback
        for name, (lo, hi, step) in LIMITS.items():
            item = getattr(value, name)
            if type(item) not in (float, int) or (step == 1 and type(item) is not int) or not lo <= item <= hi:
                return fallback
        for name, default in asdict(DEFAULT).items():
            if isinstance(default, bool) and type(getattr(value, name)) is not bool:
                return fallback
        return value
    except (OSError, ValueError, TypeError):
        return fallback


def save_layout(layout, drafts=None):
    # 保留当前布局的顶层字段，另存其他预设的自定义值。图片目录由两套预设共用。
    data = asdict(layout)
    profiles = {}
    for name in PRESETS:
        if name != layout.preset:
            other = (drafts or {}).get(name) or load_layout(name)
            profiles[name] = asdict(other)
            profiles[name].pop("resource")
    data["profiles"] = profiles
    dst = config_path()
    dst.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=dst.parent, delete=False) as f:
        f.write(json.dumps(data, ensure_ascii=False).encode("utf8"))
    os.replace(f.name, dst)


class Options(list):
    """在主线程拍下不可变设置，后台任务不读取 UI。"""
    def __init__(self, layout):
        super().__init__()
        self.layout = layout


# 切分且保护围栏代码、行内代码和转义定界符。
_INLINE_MATH = re.compile(r"(?<!\\)\$[^$\n]+(?<!\\)\$|\\\(.*?\\\)", re.S)
TOKEN = re.compile(
    r"(?P<code>^ {0,3}(?P<fence>\x60{3,}|~{3,})[^\n]*\n.*?^(?P=fence)[ \t]*$|"
    r"\x60+[^\n\x60]+\x60+|^ {4}[^\n]+$)"
    r"|(?P<head>^#(?!#)[ \t]+[^\n]+)"
    r"|(?P<eq>(?<!\\)\$\$.*?(?<!\\)\$\$|\\\[.*?\\\])"
    r"|(?P<bad>(?<!\\)\$\$|\\\[|\\\])"
    r"|(?P<fig>^ {0,3}!\[(?P<alt>[^\n\]]*)\]\([^\n]+\)(?:\{[^\n]*\})?[ \t]*$)"
    r"|(?P<tbl>^ {0,3}(?::|Table:)[ \t]+[^\n]+$)"
    r"|(?P<ref>\\(?:eq)?ref\{[^{}\n]+\})"
    rf"|(?P<inline>{_INLINE_MATH.pattern})"
    r"|(?P<single>(?<!\\)\$(?!\d))", re.M | re.S)
MATH_FENCE = re.compile(r"^ *(?:\x60{3,}|~{3,})math\s*\n")
TAG = re.compile(r"\\tag\s*\{([^{}]*)\}")
LABEL = re.compile(r"\\label\s*\{([^{}]+)\}")
CAPLABEL = re.compile(r"\{#((?:fig|tbl):[-\w.:]+)\}")
CAPTION_NUMBER = re.compile(r"([图表])\s*(\d+(?:[-.－–—．]\d+)*)")
_TABLE_RULE = re.compile(r"^\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$")


def _plain_caption(line):
    """仅去掉题名整体或编号外的加粗标记，保留题名内的行内格式。"""
    line = re.sub(r"^#{1,6}[ \t]+", "", line.strip())
    for mark in ("**", "__"):
        if line.startswith(mark) and line.endswith(mark) and line.count(mark) == 2:
            return line[2:-2].strip()
    return re.sub(r"^(\*\*|__)([图表]\s*\d+(?:[-.－–—．]\d+)*[：:]?)\1", r"\2", line)


def _manual_caption(line, label):
    if line.startswith(("    ", "\t")):
        return None
    title = _plain_caption(line)
    match = CAPTION_NUMBER.match(title)
    if not match or match[1] != label:
        return None
    # 只在公式外判断句末标点。LaTeX 的 \;、\! 等间距命令应原样传给 Pandoc。
    tail = _INLINE_MATH.sub("□", title[match.end():])
    # “表 1 给出了……”等正文引用不能变成题名。
    if (not tail.strip() or re.search(r"[。！？!?；;]", tail)
            or re.match(r"^\s*(?:所示|列出|给出|展示|显示|说明了|可见|中的|为本|是本|中[的可]|和表|与表)", tail)):
        return None
    return title


def caption_groups(text, protected=None):
    """返回题注与相邻图表的原文范围和供 Pandoc 解析的副本，供双向编辑共用。"""
    if not (("表" in text and "|" in text) or ("图" in text and "![" in text)
            or (": " in text and "|" in text)):
        return []
    lines = text.split("\n")
    starts = [0]
    for line in lines:
        starts.append(starts[-1] + len(line) + 1)
    if protected is None:
        protected = ((m.start(), m.end()) for m in TOKEN.finditer(text) if m["code"] or m["eq"])
    protected = iter(protected)
    span = next(protected, None)
    groups = []
    def begins_table(i):
        return (0 <= i < len(lines)-1 and "|" in lines[i] and "|" in lines[i+1]
                and _TABLE_RULE.fullmatch(lines[i+1].strip()))

    for i, line in enumerate(lines):
        if not line.strip():
            continue
        first = line.lstrip()
        if not (first.startswith("![") or begins_table(i-1)):
            continue
        while span and span[1] <= starts[i]:
            span = next(protected, None)
        if span and span[0] <= starts[i]:
            continue
        if first.startswith("!["):
            img = re.fullmatch(r" {0,3}!\[([^\]]*)\](\(.+\)(?:\{[^}]*\})?)\s*", line)
            if not img:
                continue
            j = i + 1
            while j < len(lines) and not lines[j].strip():
                j += 1
            title = _manual_caption(lines[j], "图") if j < len(lines) else None
            if not title or "]" in title or (img[1] and not title.endswith(img[1])):
                continue
            a, b = i, j
            replacement = f"![{title}]{img[2]}"
        else:
            a, b = i - 1, i
            while b + 1 < len(lines) and "|" in lines[b+1]:
                b += 1
            prev, after = a - 1, b + 1
            while prev >= 0 and not lines[prev].strip():
                prev -= 1
            while after < len(lines) and not lines[after].strip():
                after += 1
            if prev >= 0 and groups and starts[prev] < groups[-1][1]:
                prev = -1  # 前一张表已经使用了这行下置题注。
            if prev >= 0 and re.match(r"^(?:Table)?:[ \t]", lines[prev]):
                replacement = lines[prev] + "\n\n" + "\n".join(lines[a:b+1])
                a = prev
            elif (after < len(lines) and re.match(r"^(?:Table)?:[ \t]", lines[after])
                  and not (prev >= 0 and _manual_caption(lines[prev], "表"))):
                # 保持 Pandoc 下置题注和原表的关联，避免双向编辑时被下一张表取走。
                b = after
                replacement = "\n".join(lines[a:b+1])
            else:
                title = _manual_caption(lines[prev], "表") if prev >= 0 else None
                table_start, table_end = a, b
                if title:
                    a = prev
                elif after < len(lines):
                    following = after + 1
                    while following < len(lines) and not lines[following].strip():
                        following += 1
                    if begins_table(following):
                        continue  # 两表之间的表题优先归给下方的表
                    title = _manual_caption(lines[after], "表")
                    b = after
                if not title:
                    continue
                replacement = ": " + title + "\n\n" + "\n".join(lines[table_start:table_end+1])
            if a and lines[a-1].strip() and not lines[a-1].startswith(":::"):
                replacement = "\n" + replacement
        start, end = starts[a], starts[b] + len(lines[b].rstrip("\r"))
        if not groups or start >= groups[-1][1]:
            groups.append((start, end, replacement))
    return groups


REF = re.compile(r"\\(eq)?ref\{([^{}]+)\}")


def bookmark(text):
    return "MDW" + hashlib.sha1(text.encode()).hexdigest()[:20]


def chapter_number(heading, previous):
    arabic = re.match(r"(?:第\s*)?(\d+)(?=[章节.、\s]|$)", heading)
    if arabic:
        return int(arabic[1])
    chinese = re.match(r"第\s*([零〇一二三四五六七八九十百两]+)\s*章", heading)
    if not chinese:
        return previous + 1
    result = digit = 0
    for ch in chinese[1]:
        if ch in "十百":
            result += (digit or 1) * (10 if ch == "十" else 100)
            digit = 0
        else:
            digit = "零一二三四五六七八九".index(ch.replace("两", "二").replace("〇", "零"))
    return result + digit or previous + 1


@dataclass
class NumberSeries:
    prefix: str
    start: int
    count: int = 0


class EquationPlan:
    """只记录当前文档各组的起点，新增或删除公式时按出现顺序重新计数。"""
    def __init__(self, overrides=None, linked=False):
        self.overrides = dict(overrides or {})
        self.linked = linked
        self.series = {}

    def next_number(self, key, start):
        group = self.series.get(key)
        if group is None:
            group = self.series[key] = NumberSeries(*self.overrides.get(key, (key, start)))
        group.count += 1
        return group.prefix + str(group.start + group.count - 1)

    def renumber(self, current, typed):
        """current 不含括号。返回前后两组起点，供预览局部更新。"""
        match = re.fullmatch(r"(\d+[.-])?(\d+)", current)
        if not match:
            raise ValueError("请双击自动生成的编号")
        prefix = match[1] or ""
        key = next((k for k, g in self.series.items() if g.prefix == prefix), None)
        if key is None:
            raise ValueError("编号已更新，请重新选择")
        group = self.series[key]
        offset = int(match[2]) - group.start
        if not 0 <= offset < group.count:
            raise ValueError("编号已更新，请重新选择")
        typed = typed.strip().translate(str.maketrans("（）．－", "().-"))
        if typed.startswith("(") and typed.endswith(")"):
            typed = typed[1:-1].strip()
        value = re.fullmatch(r"(?:(\d{1,3})[.-])?(\d{1,9})", typed)
        if not value or (value[1] and not prefix):
            raise ValueError("请输入序号或章号和序号，如 2.5" if prefix else "请输入连续序号，如 5")
        new_prefix = prefix
        if value[1]:
            chapter = int(value[1])
            if chapter < 1:
                raise ValueError("章节号应为 1 到 999")
            new_prefix = str(chapter) + prefix[-1]
        if any(k != key and new_prefix in (k, g.prefix) for k, g in self.series.items()):
            raise ValueError("该章节号已使用，请换一个章节号")
        start = int(value[2]) - offset
        if start < 1:
            raise ValueError(f"这是第 {offset+1} 条公式，序号不能小于 {offset+1}")
        if start > 999:
            raise ValueError("反推的起始序号不能超过 999")
        change = (prefix, group.start, new_prefix, start, group.count)
        if (new_prefix, start) != (prefix, group.start):
            self.overrides[key] = (new_prefix, start)
            group.prefix, group.start = new_prefix, start
        return change


def _numbered_copy(raw, code, number):
    """只给 Pandoc 的临时输入添加独立属性。公式文本不携带自动编号。"""
    attr = f'mdw-number="{number}"'
    if code:
        return re.sub(r"^( *[\x60~]+)math[ \t]*\n", lambda m: m[1] + "{.math " + attr + "}\n", raw, count=1)
    return raw[:-2].rstrip() + raw[-2:] + "[]{" + attr + "}"


def prepare(text, layout, *, docx=False, equations=None):
    """两遍处理，先记录所有目标，允许正文前向引用。"""
    text = text.replace("\r\n", "\n")
    groups = caption_groups(text)
    if groups:
        parts, pos = [], 0
        for start, end, replacement in groups:
            parts.extend((text[pos:start], replacement))
            pos = end
        text = "".join(parts) + text[pos:]
    problems, edits, refs, targets = [], [], [], {}
    seen, counts = set(), dict(fig=0, tbl=0)
    next_label = layout.start
    chapter = 0
    previous = {}
    line, cursor = 1, 0
    auto = layout.numbering != NUMBERS[0]
    plan = equations if equations is not None else EquationPlan()
    plan.series.clear()
    reserved = set()
    if not auto and r"\tag" in text:
        for m in TOKEN.finditer(text):
            if m["eq"] or (m["code"] and MATH_FENCE.match(m[0])):
                reserved.update(tag.strip() for tag in TAG.findall(m[0]))
    for m in TOKEN.finditer(text):
        line += text.count("\n", cursor, m.start())
        cursor = m.start()
        raw = m[0]
        if m["head"]:
            heading = raw.lstrip("# \t")
            if "".join(heading.split()) in ("摘要", "目录", "致谢", "参考文献", "附录", "Abstract"):
                continue
            chapter = chapter_number(heading, chapter)
            if layout.caption_chapters:
                counts["fig"] = counts["tbl"] = 0
            continue
        if m["ref"]:
            refs.append((m, line))
            continue
        if m["code"] and not MATH_FENCE.match(raw):
            continue
        if m["bad"] or m["single"]:
            problems.append(f"第 {line} 行：检查未配对的数学定界符 {raw}")
            continue
        if m["inline"] or m["eq"] or m["code"]:
            content = raw
            braces = re.sub(r"\\[{}]", "", content)
            if braces.count("{") != braces.count("}"):
                problems.append(f"第 {line} 行：公式花括号不配对")
            if m["inline"]:
                continue
            tags = TAG.findall(raw)
            names = LABEL.findall(raw)
            if len(tags) > 1 or (tags and not tags[0].strip()):
                problems.append(f"第 {line} 行：公式编号为空或有多个编号")
            if not auto and not tags and not names:
                continue
            # 手写编号仍可检查。开启自动编号时只覆盖排版结果，保留原文。
            manual = tags[0].strip() if tags else ""
            if auto:
                number = plan.next_number(layout.equation_prefix(chapter), layout.start)
            else:
                while not manual and str(next_label) in reserved:
                    next_label += 1
                number = manual or str(next_label)
                next_label += 1
            checked = manual if auto else number
            if checked:
                if checked in seen:
                    problems.append(f"第 {line} 行：公式编号 ({checked}) 重复")
                seen.add(checked)
                digits = re.fullmatch(r"(.*?)(\d{1,12})", checked)
                if digits:
                    base, seq = digits[1], int(digits[2])
                    if base in previous and seq > previous[base] + 1:
                        problems.append(f"第 {line} 行：编号从 {base}{previous[base]} 跳至 {checked}")
                    previous[base] = seq
                    if not auto and not base:
                        next_label = max(next_label, seq + 1)
            out = LABEL.sub("", raw)
            if auto or not manual:
                out = _numbered_copy(TAG.sub("", out), m["code"], number)
            value = "(" + number + ")"
        else:
            kind = "fig" if m["fig"] else "tbl"
            names = CAPLABEL.findall(raw)
            if not layout.figures and not names:
                continue
            counts[kind] += 1
            separator = "." if layout.handbook else "-"
            prefix = f"{chapter or 1}{separator}" if layout.caption_chapters else ""
            number = prefix + str(counts[kind])
            title = m["alt"] if kind == "fig" else re.sub(r"^ *(?:Table)?:\s*", "", raw)
            title = CAPLABEL.sub("", title).strip()
            label = "图" if kind == "fig" else "表"
            title = _plain_caption(title)
            existing = CAPTION_NUMBER.match(title)
            if existing and existing[1] != label:
                existing = None
            value = existing[0] if existing else label + number
            space = "\u3000" if layout.handbook else "  "
            if existing and layout.handbook:
                value = label + existing[2]
                title = title[existing.end():].lstrip(" \t\u3000:：")
            caption = title if existing and not layout.handbook else (value + space + title).rstrip()
            if kind == "fig":
                out = "![" + caption + CAPLABEL.sub("", raw[raw.index("]"):])
            else:
                out = ": " + caption
        for name in names:
            if name in targets:
                problems.append(f"第 {line} 行：标签 {name} 重复")
            targets[name] = value
        edits.append((m.start(), m.end(), out))
    # 修改章号后若又插入同号的新章，原章回到自己的章号，避免重复编号和书签。
    conflicts = [key for key, group in plan.series.items()
                 if key != group.prefix and group.prefix in plan.series]
    if conflicts:
        for key in conflicts:
            plan.overrides[key] = (key, plan.series[key].start)
        return prepare(text, layout, docx=docx, equations=plan)
    for m, index in refs:
        key = REF.fullmatch(m[0])[2]
        if key not in targets:
            problems.append(f"第 {index} 行：找不到引用 {key}")
            continue
        value = targets[key]
        if docx:
            value = f"[{value}](#{bookmark(value)})"
        elif plan.linked and auto and value.startswith("("):
            value = f"[{value}]{{.mdw-ref}}"
        edits.append((m.start(), m.end(), value))
    parts, pos = [], 0
    for a, b, value in sorted(edits):
        parts.extend((text[pos:a], value))
        pos = b
    parts.append(text[pos:])
    return "".join(parts), problems
