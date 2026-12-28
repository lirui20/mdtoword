"""Regression checks for conversion, references and the editable preview."""
import dataclasses
import re
from pathlib import Path
import subprocess
import tempfile
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import md2word as app
import linked_edit
import live_math
import thesis
from conversion_io import assign_destinations, convert_job, embed_images, merged_source, safe_extra
from word_layout import W, M

GRAD = dataclasses.replace(thesis.HANDBOOK, separator=thesis.SEPARATORS[1], line=20)
MANUAL = thesis.DEFAULT
SAMPLE = r"""# 第2章 传动系统

轴的转矩见式 \eqref{eq:torque}。见\ref{fig:axis}、\ref{tbl:speed}。

$$T=9550\frac{P}{n}\label{eq:torque}$$

![传动系统](logo/logo.png){#fig:axis}

| 参数 | 数值 |
|---|---:|
| 转速 | 1450 |
| 功率 | 4 |

: 设计参数 {#tbl:speed}

$$a=b$$

# 第3章 校核

$$d=1$$"""


RADAR = r"""# 第三章 雷达性能分析

雷达最大探测距离的计算公式如下。

$$R_{\max}=\left[\frac{P_t G^2\lambda^2\sigma}{(4\pi)^3 S_{\min} L}\right]^{\frac{1}{4}}$$

| 信噪比/dB | 检测概率/% | 虚警概率/% | 距离均方根误差/m | 速度均方根误差/(m·s⁻¹) |
| ---: | ---: | ---: | ---: | ---: |
| -10 | 52.36 | 8.52 | 1.285 | 0.862 |
| -5 | 68.75 | 5.31 | 0.936 | 0.645 |
| 0 | 82.43 | 3.12 | 0.652 | 0.423 |
| 5 | 91.68 | 1.56 | 0.384 | 0.286 |
| 10 | 96.82 | 0.73 | 0.215 | 0.152 |
| 15 | 98.96 | 0.25 | 0.126 | 0.086 |
| 20 | 99.85 | 0.08 | 0.068 | 0.042 |

: 不同信噪比下的雷达检测性能"""


DOPPLER = r"""# 第2章 多普勒效应

由式 \eqref{eq:fd} 得到径向速度。原始记录 (2.2) 保持不变。

$$\lambda = \frac{c}{f_0}$$

$$f_d = \frac{2 v_r}{\lambda} = \frac{2 v_r f_0}{c}\label{eq:fd}$$

$$v_r=\frac{\lambda f_d}{2}$$

# 第3章 探测距离

$$R=\frac{ct}{2}$$"""


def numbers(text):
    return re.findall(r'mdw-number="([^"]+)"', text)


class EditingTests(unittest.TestCase):
    def test_live_formula_detection(self):
        text = r"输入 $P_i$，输出 \(\sqrt{x}\)。"
        self.assertEqual(("InlineMath", "P_i"), live_math.formula_at(text, 5))
        self.assertEqual(("InlineMath", r"\sqrt{x}"), live_math.formula_at(text, len(text)-4))
        self.assertEqual(("DisplayMath", r"T_1"), live_math.formula_at(
            r"\[T_1\label{eq:a}\tag{3-2}\]", 4))
        self.assertEqual(("DisplayMath", r"E=mc^2"), live_math.formula_at("~~~math\nE=mc^2\n~~~", 8))
        self.assertIsNone(live_math.formula_at("~~~python\nprint('$$x$$')\n~~~", 15))

    def test_config(self):
        with tempfile.TemporaryDirectory() as tmp, patch.object(thesis, "config_path", return_value=Path(tmp)/"layout.json"):
            cfg = dataclasses.replace(GRAD, size=12.0, line=21.5, resource=tmp)
            thesis.save_layout(cfg)
            self.assertEqual(cfg, thesis.load_layout())
            for size in thesis.FONT_SIZES.values():
                custom = dataclasses.replace(cfg, **dict.fromkeys(thesis.FONT_FIELDS, size))
                thesis.save_layout(custom)
                self.assertEqual(custom, thesis.load_layout())
            thesis.config_path().write_bytes(b'{"size":100}')
            self.assertEqual(thesis.DEFAULT, thesis.load_layout())

    def test_two_presets_keep_custom_settings(self):
        self.assertEqual(list(thesis.PRESETS), ["默认文档", thesis.DESIGN_2019])
        with tempfile.TemporaryDirectory() as tmp, patch.object(thesis, "config_path", return_value=Path(tmp)/"layout.json"):
            self.assertEqual(thesis.load_layout(), thesis.DEFAULT)
            plain = dataclasses.replace(thesis.DEFAULT, line=24, resource=tmp)
            paper = dataclasses.replace(thesis.HANDBOOK, h1=18, resource=tmp)
            for layout in (paper, plain):
                thesis.config_path().write_text(layout.serial(), encoding="utf8")
                self.assertEqual(thesis.load_layout(), layout)
            thesis.save_layout(paper)
            self.assertEqual(thesis.load_layout(), paper)
            self.assertEqual(thesis.load_layout(plain.preset), plain)
            thesis.save_layout(plain)
            self.assertEqual(thesis.load_layout(), plain)
            self.assertEqual(thesis.load_layout(paper.preset), paper)
            thesis.save_layout(thesis.DEFAULT, {paper.preset: thesis.HANDBOOK})
            self.assertEqual(thesis.load_layout(paper.preset), thesis.HANDBOOK)
            for name in ("通用学位论文 · 三线表", "旧预设"):
                old = dataclasses.replace(plain, preset=name)
                thesis.config_path().write_text(old.serial(), encoding="utf8")
                self.assertEqual(thesis.load_layout(), dataclasses.replace(thesis.DEFAULT, resource=tmp))

    def test_numbering(self):
        text = "# 第2章 计算\n\n" + r"$$x$$" + "\n\n" + r"$$a\tag{2-1}$$" + "\n\n# 第3章\n\n" + r"\[b\]"
        result, errors = thesis.prepare(text, GRAD)
        self.assertEqual(["2-1","2-2","3-1"], numbers(result))
        self.assertNotIn(r"\tag", result)
        self.assertIn(r"$$a\tag{2-1}$$", thesis.prepare(text, MANUAL)[0])
        self.assertFalse(errors)
        code = "~"*3 + "python\n\n" + text + "\n~~~"
        self.assertEqual((code, []), thesis.prepare(code, GRAD))
        self.assertEqual([(0, len(code))], linked_edit.blocks(code))

    def test_problems_and_refs(self):
        raw = r"$$x\tag{2}$$   $$y\tag{2}$$   $$z\tag{5}$$" + "\n" + r"\ref{missing}" + "\n$$p"
        _, problems = thesis.prepare(raw, GRAD)
        for word in ("重复", "跳至", "第 2 行", "第 3 行"):
            self.assertIn(word, str(problems))
        result, errors = thesis.prepare(SAMPLE, GRAD)
        self.assertFalse(errors)
        self.assertIn("见式 (2-1)。见图2.1、表2.1。", result)
        self.assertEqual(["2-1","2-2","3-1"], numbers(result))

    def test_equation_modes(self):
        text = r"""# 第三章
行内 $x$，见式 \eqref{eq:a}。

$$a\label{eq:a}$$

\[b\]

# 第4章
~~~math
c
~~~
"""
        self.assertEqual([], numbers(thesis.prepare("$$x$$", MANUAL)[0]))
        for settings, expected in (
            ({}, ["3.1", "3.2", "4.1"]),
            (dict(numbering="全文连续"), ["1", "2", "3"]),
            (dict(chapter_mode="自定义章节号", chapter=7, start=2), ["7.2", "7.3", "7.4"]),
            (dict(separator=thesis.SEPARATORS[1]), ["3-1", "3-2", "4-1"]),
        ):
            layout = dataclasses.replace(thesis.HANDBOOK, **settings)
            out, errors = thesis.prepare(text, layout)
            self.assertFalse(errors)
            self.assertEqual(expected, numbers(out))
            self.assertNotIn(r"\tag", out)
            self.assertIn(f"见式 ({expected[0]})", out)
            self.assertIn("见图2.1、表2.1", thesis.prepare(SAMPLE, layout)[0])

    def test_renumber_chapter(self):
        plan = thesis.EquationPlan(linked=True)
        def render(text=DOPPLER):
            doc, errors = thesis.prepare(text, thesis.HANDBOOK, equations=plan)
            self.assertFalse(errors)
            self.assertNotIn(r"\tag", doc)
            return numbers(doc)
        self.assertEqual(render(), ["2.1", "2.2", "2.3", "3.1"])
        for bad in ("1", "0", "2.0", "3.5", "-1", "2x5", "4.1001", ""):
            with self.assertRaises(ValueError):
                plan.renumber("2.2", bad)
        self.assertEqual({}, plan.overrides)
        plan.renumber("2.2", "（2.5）")
        self.assertEqual(render(), ["2.4", "2.5", "2.6", "3.1"])
        self.assertEqual(render(DOPPLER.replace("$$f_d", "$$a$$\n\n$$f_d")),
                         ["2.4", "2.5", "2.6", "2.7", "3.1"])
        self.assertEqual(render(DOPPLER.replace(r"$$\lambda = \frac{c}{f_0}$$", "")),
                         ["2.4", "2.5", "3.1"])
        plan.renumber("2.5", "7.8")
        self.assertEqual(render(), ["7.7", "7.8", "7.9", "3.1"])
        self.assertEqual(render(DOPPLER + "\n\n# 第7章\n\n$$e$$"),
                         ["2.7", "2.8", "2.9", "3.1", "7.1"])

    def test_renumber_document(self):
        for layout, prefix in ((dataclasses.replace(thesis.DEFAULT, numbering="全文连续"), ""),
                               (dataclasses.replace(GRAD, chapter_mode="自定义章节号", chapter=5), "5-")):
            plan = thesis.EquationPlan()
            thesis.prepare(DOPPLER, layout, equations=plan)
            plan.renumber(prefix+"3", "8")
            doc, problems = thesis.prepare(DOPPLER, layout, equations=plan)
            self.assertFalse(problems)
            self.assertEqual(numbers(doc), [prefix+str(i) for i in (6, 7, 8, 9)])
            self.assertIn("由式 ("+prefix+"7)", doc)
            self.assertIn("原始记录 (2.2)", doc)
            self.assertNotIn(r"\tag", doc)

    def test_duplicate_destinations(self):
        jobs = [dict(cmd=["pandoc", "-o", name], dst=name, overwrite=True)
                for name in ("A.docx","a.docx","A (2).docx","A.docx")]
        assign_destinations(jobs)
        self.assertEqual([j["dst"] for j in jobs], ["A.docx","a (3).docx","A (2).docx","A (4).docx"])
        self.assertFalse(jobs[1]["overwrite"])
        self.assertEqual(jobs[1]["cmd"][-1], jobs[1]["dst"])
        with self.assertRaises(ValueError):
            safe_extra(["--output=other.docx"])

    def test_timeout(self):
        with patch.object(subprocess, "run", side_effect=subprocess.TimeoutExpired("pandoc", 1)):
            with self.assertRaisesRegex(RuntimeError, "超过"):
                app._run_markdown_conversion(["pandoc", __file__], timeout=1)


@unittest.skipUnless(app.find_pandoc(), "Pandoc required")
class ConversionTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.dst = self.root / "结果.docx"
        lua = self.root / "filter.lua"
        lua.write_text(app.LUA_EQNO, encoding="utf8")
        self.opts = thesis.Options(dataclasses.replace(GRAD, resource=str(Path(__file__).resolve().parent)))
        self.opts.extend(["-f", "markdown+tex_math_single_backslash", "--lua-filter", str(lua)])
        self.pandoc = app.find_pandoc()

    def export(self, text):
        app._export_docx(self.dst, markdown=text, pandoc=self.pandoc, opts=self.opts)

    def test_named_sizes_in_preview_clipboard_and_word(self):
        from preview import preview_page
        source = ("# 标题\n\n## 二级\n\n### 三级\n\n正文文本\n\n"
                  "| 项目 | 数值 |\n|---|---|\n| 功率 | 15 |\n\n: 表格题注")
        raw = ("<h1>标题</h1><h2>二级</h2><h3>三级</h3><p>正文文本</p>"
               "<table><caption>表格题注</caption><tr><td>功率</td></tr></table>"
               "<figure><figcaption>图片题注</figcaption></figure>")
        named = dict(zip(thesis.FONT_FIELDS, ("小三", "二号", "小二", "三号", "五号", "小五")))
        custom = dataclasses.replace(thesis.DEFAULT, **{k:thesis.FONT_SIZES[v] for k,v in named.items()})
        for layout, sizes in ((thesis.DEFAULT, (12,18,16,14,12,10.5)),
                              (thesis.HANDBOOK, (12,15,14,12,10.5,10.5)), (custom, (15,22,18,16,10.5,9))):
            self.opts.layout = layout
            self.export(source)
            with ZipFile(self.dst) as z:
                doc = ET.fromstring(z.read("word/document.xml"))
                styles = ET.fromstring(z.read("word/styles.xml"))
            for name, size in zip(("Normal","Heading1","Heading2","Heading3","TableCaption"),
                                  (*sizes[:4],sizes[5])):
                style = styles.find(f"{W}style[@{W}styleId='{name}']")
                self.assertEqual(style.find(W+"rPr/"+W+"sz").get(W+"val"), str(int(size*2)))
            cell = next(doc.iter(W+"tc"))
            self.assertEqual(next(cell.iter(W+"sz")).get(W+"val"), str(int(sizes[4]*2)))
            rich = app._build_cf_html(app.clipboard_html(raw, layout)).decode("utf8")
            for copied, html in enumerate((preview_page(raw, settings=layout), rich)):
                for tag, size in zip(("p","h1","h2","h3","td","caption","figcaption"), (*sizes,sizes[5])):
                    pattern = fr"<{tag}\b[^>]*>"
                    if copied and tag in ("caption", "figcaption"):
                        kind = "table" if tag == "caption" else "figure"
                        pattern = fr'<p class="md2word-{kind}-caption"[^>]*>'
                    self.assertIn(f"font-size:{size}pt;", re.search(pattern, html)[0])

    def test_handbook_manual_captions(self):
        from preview import preview_page
        cfg = self.opts.layout = dataclasses.replace(thesis.PRESETS[thesis.DESIGN_2019],
                                                      resource=self.opts.layout.resource)
        table = "| 参数 | 符号 | 设定值 |\n|---|---|---|\n| 脉宽 | $t$ | 5 ms |"
        title = "表 1　贯穿全文的相干脉冲雷达算例参数"
        expected = title.replace("表 1", "表1")
        for label in (title, "**"+title+"**", "### "+title, ": "+title):
            source = "正文段落。\n\n" + label + "\n\n" + table
            spans = linked_edit.blocks(source)
            self.assertEqual([source[a:b] for a,b in spans], ["正文段落。", label+"\n\n"+table])
            self.assertIn(": "+expected+"\n\n"+table, thesis.prepare(source, cfg)[0])
        for prose in ("表 1 给出了参数", "表 1 中的参数如下。"):
            self.assertEqual(thesis.caption_groups(prose+"\n\n"+table), [])
        self.assertFalse(thesis.caption_groups("~~~\n"+title+"\n\n"+table+"\n~~~"))
        pair = table + "\n\n" + title + "\n\n" + table
        self.assertEqual(thesis.caption_groups(pair)[0][0], len(table)+2)
        tables = [table+"\n\n: 数据一", table+"\n\n: 数据二"]
        pair = "\n\n".join(tables)
        self.assertEqual([pair[a:b] for a,b in linked_edit.blocks(pair)], tables)
        source = "**"+title+"**\n\n"+table+"\n\n![](logo/logo.png)\n\n**图 1 示意图**"
        md = self.root / "题注.md"
        md.write_text(source, encoding="utf8")
        raw = app._run_markdown_conversion([self.pandoc,str(md),"-t","html","--mathml",
                                            "--wrap=none",*self.opts],settings=cfg).stdout
        raw = embed_images(raw, md, cfg.resource)
        page = preview_page(raw, settings=cfg)
        rich = app._build_cf_html(app.clipboard_html(raw, cfg)).decode()
        self.assertIn("</p><table", rich)
        self.assertLess(rich.index("<img"), rich.index("md2word-figure-caption"))
        self.export(source)
        with ZipFile(self.dst) as z:
            body = ET.fromstring(z.read("word/document.xml")).find(W+"body")
        self.assertEqual(body[1].tag, W+"tbl")
        table = body[1]
        edges = table.find(W+"tblPr/"+W+"tblBorders")
        for edge in ("top", "bottom"):
            self.assertEqual(edges.find(W+edge).get(W+"sz"), "12")
        header, data = table.findall(W+"tr")
        for border in header.iter(W+"tcBorders"):
            self.assertEqual([e.tag for e in border], [W+"bottom"])
        self.assertFalse(list(data.iter(W+"tcBorders")))
        for kind, tag, title in (("table","caption",expected), ("figure","figcaption","图1　示意图")):
            p = re.search(fr'<p class="md2word-{kind}-caption" align="center"[^>]*>.*?</p>', rich)[0]
            self.assertIn(title, p)
            for markup in (re.search(fr'<{tag}\b[^>]*>', page)[0], p):
                for rule in ("font-size:10.5pt;", "font-weight:700;", "text-align:center;",
                             "text-indent:0;", "line-height:normal;", "mso-fareast-font-family:宋体;"):
                    self.assertIn(rule, markup)
            para = next(p for p in body.findall(W+"p") if "".join(p.itertext()) == title)
            self.assertEqual(next(para.iter(W+"jc")).get(W+"val"), "center")
            self.assertEqual(next(para.iter(W+"ind")).get(W+"firstLineChars"), "0")
            self.assertEqual(next(para.iter(W+"spacing")).get(W+"line"), "240")
            for run in para.iter(W+"r"):
                self.assertEqual(next(run.iter(W+"sz")).get(W+"val"), "21")
                self.assertEqual(next(run.iter(W+"b")).get(W+"val"), "1")
                fonts = next(run.iter(W+"rFonts"))
                self.assertEqual((fonts.get(W+"eastAsia"), fonts.get(W+"ascii")), ("宋体","Times New Roman"))

    def test_table_caption_with_inline_math(self):
        from preview import copy_and_preview
        title = r"### 表 2 不同检测算法在多工况下的性能对比（$P_{\mathrm{fa}} = 10^{-5},\; N_{\mathrm{ref}} = 24$）"
        table = "| 检测算法 | 均匀背景检测概率 $P_d$ |\n|---|---|\n| CA-CFAR | $95.9\\%$ |"
        source = "各检测算法的综合性能对比见表 2。\n\n" + title + "\n\n" + table
        for prose in (title + "。", r"表 2 给出了 $x\;y$", "表 2 参数；如下"):
            self.assertFalse(thesis.caption_groups(prose + "\n\n" + table))
        for label in (title, r"表 2 对比（\(a\!b\;c\)）", r"**表 2 $a\!b$**"):
            self.assertEqual(len(thesis.caption_groups(label + "\n\n" + table)), 1)
        spans = linked_edit.blocks(source)
        self.assertEqual(source[slice(*spans[-1])], title + "\n\n" + table)
        md = self.root / "表题.md"
        for cfg in thesis.PRESETS.values():
            self.opts.layout = cfg
            for text in (source, linked_edit.wrapped(source, spans)):
                md.write_text(text, encoding="utf8")
                raw = app._run_markdown_conversion([self.pandoc, str(md), "-t", "html", "--mathml",
                    "--wrap=none", *self.opts], settings=cfg).stdout
                self.assertIn("<caption>", raw)
                self.assertNotIn("<h3", raw)
                rich, page = copy_and_preview(raw, False, cfg)
                for markup, tag in ((page, "caption"), (app._build_cf_html(rich).decode(), "p")):
                    pattern = r"<caption\b.*?</caption>" if tag == "caption" else r'<p class="md2word-table-caption".*?</p>'
                    cap = re.search(pattern, markup, re.S)[0]
                    for part in ("不同检测算法", "text-align:center", "font-size:10.5pt;", "<math", r"\;"):
                        self.assertIn(part, cap)
            self.export(source)
            with ZipFile(self.dst) as z:
                body = ET.fromstring(z.read("word/document.xml")).find(W+"body")
            caption = next(p for p in body.findall(W+"p") if "不同检测算法" in "".join(p.itertext()))
            self.assertEqual(caption.find(W+"pPr/"+W+"pStyle").get(W+"val"), "TableCaption")
            self.assertEqual(caption.find(W+"pPr/"+W+"jc").get(W+"val"), "center")
            self.assertEqual(len(list(caption.iter(M+"oMath"))), 1)
            self.assertIsNotNone(caption.find(W+"pPr/"+W+"keepNext"))

    def test_mixed_titles_in_every_preset(self):
        from preview import preview_page
        md = "\n\n".join("#" * i + f" 第{i}节 DSP 2026" for i in range(1, 7))
        raw = "".join(f"<h{i}>第{i}节 DSP 2026</h{i}>" for i in range(1, 7))
        for layout in thesis.PRESETS.values():
            with self.subTest(preset=layout.preset):
                self.opts.layout = layout
                self.export(md + "\n\n采集频率 2 GHz。")
                with ZipFile(self.dst) as z:
                    styles = ET.fromstring(z.read("word/styles.xml"))
                for name in ("Normal", "Title", "Subtitle", "TOCHeading", "TableCaption",
                             "ImageCaption", *(f"Heading{i}" for i in range(1,10)),
                             *(f"Heading{i}Char" for i in range(1,10))):
                    style = styles.find(f"{W}style[@{W}styleId='{name}']")
                    fonts = style.find(W+"rPr/"+W+"rFonts")
                    for attr in ("ascii", "hAnsi"):
                        self.assertEqual(fonts.get(W+attr), "Times New Roman")
                        self.assertIsNone(fonts.get(W+attr+"Theme"))
                    if name.startswith("Heading"):
                        self.assertEqual(fonts.get(W+"eastAsia"), layout.heading)
                for page in (preview_page(raw,settings=layout),
                             app._build_cf_html(app.clipboard_html(raw,layout)).decode()):
                    headings = re.findall(r"<h[1-6]\b[^>]*>", page)
                    self.assertEqual(len(headings), 6)
                    for tag in headings:
                        self.assertIn("font-family:'Times New Roman',", tag)
                        self.assertIn("mso-fareast-font-family:"+layout.heading, tag)

    def test_handbook_note_vs_prose(self):
        from preview import preview_page
        cfg = self.opts.layout = thesis.PRESETS[thesis.DESIGN_2019]
        source = (
            "式中，$t_{gate}$ 为接收时刻。以三百米目标为例，记录传播时延。\n\n"
            "当单次接收数据较长时，可以分块计算。\n\n"
            "式中：$x$ 为采样点。**接下来**比较不同采样长度的结果。\n\n"
            "**式中**：$x$ 为输入信号。\n\n表中数据来源：采集记录 A1。")
        src = self.root / "notes.md"
        src.write_text(source, encoding="utf8")
        raw = app._run_markdown_conversion([self.pandoc, src, "-t", "html", "--mathml",
                                            *self.opts], settings=cfg).stdout
        for html in (preview_page(raw, settings=cfg),
                     app._build_cf_html(app.clipboard_html(raw, cfg)).decode()):
            tags = re.findall(r"<p\b[^>]*>", html)
            self.assertEqual(len(tags), 5)
            self.assertEqual(tags[:3], [tags[1]] * 3)
            for rule in ("font-size:12pt", "line-height:22pt", "mso-line-height-rule:exactly",
                         "text-align:justify", "text-indent:2em"):
                self.assertIn(rule, tags[0])
            for tag in tags[3:]:
                self.assertIn("font-size:10.5pt", tag)
                self.assertIn("line-height:normal", tag)
        self.export(source)
        with ZipFile(self.dst) as z:
            paragraphs = ET.fromstring(z.read("word/document.xml")).find(W+"body").findall(W+"p")
        self.assertEqual(len(paragraphs), 5)
        for i, p in enumerate(paragraphs):
            props = p.find(W+"pPr")
            space = props.find(W+"spacing")
            self.assertEqual((space.get(W+"line"), space.get(W+"lineRule")),
                             ("440", "exact") if i < 3 else ("240", "auto"))
            if i < 3:
                self.assertEqual(props.find(W+"jc").get(W+"val"), "both")
                self.assertEqual(props.find(W+"ind").get(W+"firstLineChars"), "200")
                self.assertIsNone(p.find(".//"+W+"sz"))

    def test_design_handbook_2019(self):
        cfg = dataclasses.replace(thesis.PRESETS[thesis.DESIGN_2019], resource=self.opts.layout.resource)
        self.opts.layout = cfg
        source = SAMPLE + "\n\n式中：x 为输入。\n\n# 参考文献\n\n[1] DSP 2026\n\n# 致 谢\n\n正文恢复。"
        text, issues = thesis.prepare(source, cfg)
        self.assertFalse(issues)
        self.assertIn("图2.1　传动系统", text)
        self.assertIn("表2.1　设计参数", text)
        self.assertIn("见式 (2.1)。见图2.1、表2.1。", text)
        self.export(source)
        with ZipFile(self.dst) as z:
            body = ET.fromstring(z.read("word/document.xml")).find(W+"body")
            styles = ET.fromstring(z.read("word/styles.xml"))
        for i, size in enumerate((30, 28, 24), 1):
            h = styles.find(f"{W}style[@{W}styleId='Heading{i}']")
            self.assertEqual(h.find(W+"rPr/"+W+"sz").get(W+"val"), str(size))
            self.assertEqual(h.find(W+"pPr/"+W+"jc").get(W+"val"), "center" if i == 1 else "left")
            sp = h.find(W+"pPr/"+W+"spacing")
            self.assertEqual([sp.get(W+k) for k in ("before","after","line","lineRule")],
                             ["220","220","440","exact"])
        margins = body.find(W+"sectPr/"+W+"pgMar")
        self.assertEqual([margins.get(W+k) for k in ("left","right","top","bottom")], ["1417"]*4)
        self.assertEqual(len(list(body.iter(W+"fldSimple"))), 3)
        eq = next(body.iter(W+"tbl"))
        self.assertEqual(next(eq.iter(W+"sz")).get(W+"val"), "21")
        self.assertEqual(list(eq.iter(W+"jc"))[-1].get(W+"val"), "right")
        for start, line in (("式中", "240"), ("[1]", "440"), ("正文恢复", "440")):
            p = next(p for p in body.iter(W+"p") if "".join(p.itertext()).startswith(start))
            self.assertEqual(next(p.iter(W+"spacing")).get(W+"line"), line)
            if start != "正文恢复":
                self.assertEqual(next(p.iter(W+"sz")).get(W+"val"), "21")
        self.assertTrue(list(body.iter(W+"pageBreakBefore")))

    def test_radar_table_and_equation(self):
        self.opts.layout = thesis.HANDBOOK
        self.export(RADAR.replace("。", r"，见式 \eqref{eq:rad}。").replace("}$$", r"}\label{eq:rad}$$"))
        with ZipFile(self.dst) as z:
            root = ET.fromstring(z.read("word/document.xml"))
        eq, tbl = root.iter(W+"tbl")
        self.assertEqual("(3.1)", "".join(next(root.iter(W+"fldSimple")).itertext()))
        self.assertEqual("right", list(eq.iter(W+"jc"))[-1].get(W+"val"))
        for tag in ("jc", "vAlign"):
            self.assertEqual(["center"] * 40, [next(c.iter(W+tag)).get(W+"val") for c in tbl.iter(W+"tc")])
        raw = app._run_markdown_conversion([self.pandoc, str(self.dst), "-f", "docx", "-t", "html", "--mathml"])
        html = app._build_cf_html(app.clipboard_html(raw.stdout, self.opts.layout)).decode()
        self.assertEqual(41, html.count('<p align="center"'))  # 40 个普通单元格和一条公式
        self.assertEqual(1, html.count('<p align="right"'))

    def test_three_line_table_fits_text_area(self):
        self.opts.layout = dataclasses.replace(thesis.DEFAULT, table=thesis.TABLES[1],
                                               left=2.5, right=2, gutter=1)
        self.export("| 参数 | 符号 | 设定值 | 用途 |\n|---|---|---|---|\n"
                    "| 接近方向径向速度 | $v_r$ | 15 m/s | 用于多普勒计算 |")
        with ZipFile(self.dst) as z:
            root = ET.fromstring(z.read("word/document.xml"))
        section = root.find(".//"+W+"sectPr")
        margins = section.find(W+"pgMar")
        width = int(section.find(W+"pgSz").get(W+"w")) - sum(
            int(margins.get(W+k)) for k in ("left", "right", "gutter"))
        table = next(root.iter(W+"tbl"))
        props = table.find(W+"tblPr")
        self.assertEqual(int(props.find(W+"tblW").get(W+"w")), width)
        grid = [int(col.get(W+"w")) for col in table.iter(W+"gridCol")]
        self.assertEqual(sum(grid), width)
        for edge in ("left", "right"):
            self.assertEqual(props.find(W+"tblCellMar/"+W+edge).get(W+"w"), "60")
        self.assertGreaterEqual(grid[0], 8 * 12 * 20 + 120)

    def test_table_styles(self):
        self.opts.layout = dataclasses.replace(thesis.DEFAULT, cell_font="黑体", cell_latin="Arial",
            header_align="左对齐", cell_align="右对齐", cell_vertical="靠上",
            header_style="常规", cell_style="加粗斜体")
        self.export("| 参数 | 数据 |\n|:---|:---|\n| 数值 | 11 |")
        with ZipFile(self.dst) as z:
            tbl = next(ET.fromstring(z.read("word/document.xml")).iter(W+"tbl"))
        for i, c in enumerate(tbl.iter(W+"tc")):
            self.assertEqual("left" if i < 2 else "right", next(c.iter(W+"jc")).get(W+"val"))
            self.assertEqual("top", next(c.iter(W+"vAlign")).get(W+"val"))
            fonts = next(c.iter(W+"rFonts"))
            self.assertEqual(("黑体", "Arial"), (fonts.get(W+"eastAsia"), fonts.get(W+"ascii")))
            for tag in ("b", "i"):
                self.assertEqual(i >= 2, next(c.iter(W+tag), None) is not None)
        raw = '<table><tr><td style="text-align: right;">11</td></tr></table>'
        follow = dataclasses.replace(thesis.DEFAULT, cell_align="跟随 Markdown")
        self.assertIn('td align="right"', app.clipboard_html(raw, follow))
        self.assertIn('td align="center"', app.clipboard_html(raw))

    def test_upright_digits_in_math(self):
        from preview import copy_and_preview
        sample = (r"**摘要：** 77 GHz，$P_{\mathrm{fa}} = 10^{-5}$，检测率 $94.6\%$，"
                  r"提升 $16.4$，$4.2\times 10^{-1}$，$1.12\text{ dB}$。"
                  "\n\n" r"式中：$N_{\mathrm{ref}}-k=6$，$x_2$ 是样本。")
        src = self.root / "摘要.md"
        src.write_text(sample, encoding="utf8")
        for cfg in thesis.PRESETS.values():
            self.opts.layout = cfg
            raw = app._run_markdown_conversion([self.pandoc, src, "-t", "html", "--mathml",
                "--wrap=none", *self.opts], settings=cfg).stdout
            rich, page = copy_and_preview(raw, False, cfg)
            data = app._build_cf_html(rich)
            start, end = [int(re.search(k + br":(\d+)", data)[1])
                          for k in (b"StartFragment", b"EndFragment")]
            pasted = data[start:end].decode()
            expected = ["10", "5", "94.6", "16.4", "4.2", "10", "1", "1.12", "6", "2"]
            self.assertNotIn("msEquation", page)
            self.assertIn('xmlns:m=', data[:start].decode())
            for markup in (page, pasted):
                tags = re.findall(r'<mn ([^>]+)>([^<]+)</mn>', markup)
                self.assertEqual([v for _, v in tags], expected)
                for style, _ in tags:
                    self.assertIn("Times New Roman", style)
                    self.assertIn('mathvariant="normal"', style)
                    self.assertIn("font-style:normal", style)
            native = re.findall(r"<m:oMath>(.*?)</m:oMath>", pasted)
            self.assertEqual(len(native), 7)
            self.assertIn("<m:sSup>", native[0])
            self.assertIn("<m:sSub>", native[0])
            self.assertIn("<m:sSub>", native[-1])
            for letter in ("P", "N", "k", "x"):
                self.assertIn(f'font-style:italic;">{letter}</span>', pasted)
            self.assertIn('font-style:normal;">f</span>', native[0])
            self.assertIn('font-style:normal;">%</span>', native[1])
            self.assertEqual(re.findall(r"""<m:nor/></m:rPr><span style="font-family:'Times New Roman',serif;font-style:normal;">([0-9.]+)</span>""",
                                        pasted), expected)
            self.export(sample)
            with ZipFile(self.dst) as z:
                body = ET.fromstring(z.read("word/document.xml")).find(W+"body")
            self.assertEqual(len(list(body.iter(M+"oMath"))), 7)
            digits = []
            variables = []
            for run in body.iter(M+"r"):
                value = run.findtext(M+"t")
                if re.fullmatch("[0-9.]+", value):
                    digits.append(value)
                    self.assertIsNotNone(run.find(M+"rPr/"+M+"nor"))
                    self.assertEqual(run.find(W+"rPr/"+W+"i").get(W+"val"), "0")
                    fonts = run.find(W+"rPr/"+W+"rFonts")
                    for key in ("ascii", "hAnsi"):
                        self.assertEqual(fonts.get(W+key), "Times New Roman")
                if value in ("P", "N", "k", "x"):
                    variables.append(value)
                    self.assertIsNone(run.find(M+"rPr/"+M+"nor"))
                    self.assertIsNone(run.find(W+"rPr/"+W+"i"))
            self.assertEqual(variables, ["P", "N", "k", "x"])
            self.assertEqual(digits, expected)

    def test_word_radicals_and_display_digits(self):
        raw = ('<p><math><msqrt><mi>x</mi><mo>+</mo><mn>9</mn></msqrt></math></p>'
               '<p><math display="block"><mroot><mn>8</mn><mn>3</mn></mroot></math></p>')
        rich = app._build_cf_html(app.clipboard_html(raw)).decode()
        self.assertEqual(rich.count("<m:rad>"), 2)
        self.assertIn('<m:degHide m:val="1"/>', rich)
        self.assertRegex(rich, r"<m:deg>.*?>3</span></m:r></m:deg><m:e>.*?>8</span>")
        self.assertEqual(rich.count("<m:nor/>"), 4)

    def test_numbered_prose_indent(self):
        from preview import copy_and_preview
        text = ("由表 2 数据可以得出以下定量结论：\n\n"
                "7. **均匀背景下的性能权衡**：虚警率升至 $4.2\\times 10^{-1}$。\n"
                "8. **多目标抗遮蔽能力**：检测概率为 $94.6\\%$。\n"
                "9. **杂波边缘抑制与实时性开销**：计算时间较短。")
        md = self.root / "编号段落.md"
        md.write_text(text, encoding="utf8")
        for cfg in (thesis.DEFAULT, thesis.HANDBOOK, dataclasses.replace(thesis.HANDBOOK, indent=0)):
            self.opts.layout = cfg
            raw = app._run_markdown_conversion([self.pandoc, md, "-t", "html", "--mathml",
                "--wrap=none", *self.opts], settings=cfg).stdout
            rich, page = copy_and_preview(raw, False, cfg)
            for html in (page, app._build_cf_html(rich).decode()):
                self.assertNotIn("<ol", html)
                self.assertEqual(len(re.findall(fr'<p [^>]*text-indent:{cfg.indent}em;', html)), 4)
                self.assertEqual(re.findall(r'>(\d+)\. <strong>', html), ["7","8","9"])
                self.assertEqual(html.count("<math "), 2)
            self.export(text + "\n\n- 无序项目\n\n# 参考文献\n\n7. 参考条目")
            with ZipFile(self.dst) as z:
                body = ET.fromstring(z.read("word/document.xml")).find(W+"body")
                numbering = ET.fromstring(z.read("word/numbering.xml"))
            numbers = {node.get(W+"numId"): node for node in numbering.findall(W+"num")}
            for p in body.findall(W+"p")[1:4]:
                pr = p.find(W+"pPr")
                key = pr.find(W+"numPr/"+W+"numId").get(W+"val")
                override = numbers[key].find(f"{W}lvlOverride[@{W}ilvl='0']")
                self.assertEqual(override.find(W+"startOverride").get(W+"val"), "7")
                level = override.find(W+"lvl")
                self.assertEqual(level.find(W+"suff").get(W+"val"), "space")
                for props in (pr,level.find(W+"pPr")):
                    ind = props.find(W+"ind")
                    self.assertIsNone(ind.get(W+"hanging"))
                    self.assertEqual(ind.get(W+"left"), "0")
                    self.assertEqual(ind.get(W+"firstLineChars"), str(cfg.indent*100))
                self.assertEqual(pr.find(W+"jc").get(W+"val"), "both")
                self.assertEqual(pr.find(W+"spacing").get(W+"line"), str(round(cfg.line*20)))
            if cfg.handbook:
                paragraphs = body.findall(W+"p")
                for p in (paragraphs[4], paragraphs[6]):
                    key = p.find(W+"pPr/"+W+"numPr/"+W+"numId").get(W+"val")
                    self.assertIsNone(numbers[key].find(W+"lvlOverride/"+W+"lvl"))
        loose = '<ol start="3"><li><p>首项</p><p>续段</p></li><li><p>第二项</p></li></ol>'
        self.assertIn('>3. 首项</p>', app.clipboard_html(loose))
        self.assertIn('>4. 第二项</p>', app.clipboard_html(loose))
        for other in ('<ol><li>外层<ul><li>内层</li></ul></li></ol>',
                      '<ol type="a"><li>字母</li></ol>', '<h1>参考文献</h1><ol><li>张三</li></ol>'):
            self.assertIn("<ol", app.clipboard_html(other, thesis.HANDBOOK))

    def test_number_metadata(self):
        self.opts.layout = thesis.HANDBOOK
        self.opts.equations = thesis.EquationPlan({"2.": ("6.", 4)})
        self.export(DOPPLER + "\n\n~~~math\nv=1\n~~~\n\n" + r"\[x=y\]")
        with ZipFile(self.dst) as z:
            xml = z.read("word/document.xml")
            root = ET.fromstring(xml)
        self.assertNotIn(b"mdw-number", xml)
        self.assertNotIn(b"\\tag", xml)
        self.assertEqual(["(6.4)", "(6.5)", "(6.6)", "(3.1)", "(3.2)", "(3.3)"],
                         ["".join(list(t.iter(W+"tc"))[-1].itertext()) for t in root.iter(W+"tbl")])
        field = next(root.iter(W+"fldSimple"))
        self.assertEqual("(6.5)", "".join(field.itertext()))
        self.assertIn(field.get(W+"instr").split()[1], {b.get(W+"name") for b in root.iter(W+"bookmarkStart")})
        self.assertEqual(6, len(list(root.iter(M+"oMath"))))

    def test_live_math_process(self):
        with live_math.start_pandoc(self.pandoc) as proc:
            try:
                def display(tex):
                    return live_math.render(proc, "DisplayMath", tex)
                self.assertIn("<mfrac>", display(r"\frac{1}{2}"))
                self.assertEqual("", display(r"\frac{x}{"))
                self.assertIn("<msqrt>", display(r"\sqrt{1+x^2}"))
                self.assertIn("<mtable>", display(r"\begin{bmatrix}a&b\\c&d\end{bmatrix}"))
                self.assertNotIn("<script>", display(r"\text{<script>}"))
                self.assertIsNone(proc.poll())
            finally:
                proc.stdin.close()

    def test_thesis_doc(self):
        self.export(SAMPLE)
        with ZipFile(self.dst) as z:
            self.assertTrue(any(n.startswith("word/media/") for n in z.namelist()))
            root = ET.fromstring(z.read("word/document.xml"))
            xml = z.read("word/document.xml").decode()
        fields = list(root.iter(W+"fldSimple"))
        self.assertEqual(len(fields), 3)
        names = {b.get(W+"name") for b in root.iter(W+"bookmarkStart")}
        for field in fields:
            self.assertIn(field.get(W+"instr").split()[1], names)
        self.assertEqual(len(list(root.iter(M+"oMath"))), 3)
        self.assertIn('w:firstLineChars="200"', xml)
        self.assertIn('w:line="400"', xml)
        self.assertIn("w:pageBreakBefore", xml)
        self.assertIn('w:insideV w:val="nil"', xml)
        self.assertIn('w:bottom w:val="single" w:sz="6"', xml)
        self.assertLess(xml.index("表2.1</w:t></w:r><w:bookmarkEnd"), xml.index("1450"))
        proc = app._run_markdown_conversion([self.pandoc, self.dst, "-f","docx","-t","html","--mathml"])
        self.assertEqual(proc.returncode, 0)
        self.assertIn("data:image/png", app.preview_page(embed_images(proc.stdout, self.dst)))

    def test_preserve_output(self):
        self.dst.write_bytes(b"old")
        src = self.root / "in.md"
        src.write_text("![test](missing.png)", encoding="utf8")
        job = dict(dst=str(self.dst), cmd=[self.pandoc,str(src),"-o",str(self.dst),*self.opts],
                   overwrite=True, settings=GRAD)
        with self.assertRaisesRegex(RuntimeError, "missing.png"):
            convert_job(job, app._run_markdown_conversion, app._normalize_equation_tables_docx)
        with self.assertRaisesRegex(ValueError, "找不到引用"):
            self.export(r"见\ref{fig:missing}")
        self.assertEqual(self.dst.read_bytes(), b"old")
        self.assertFalse(list(self.root.glob(".md2word_*")))

    def test_merged_images(self):
        sources = []
        for folder in ["图 A","图 B"]:
            src = self.root/folder/"report.md"
            src.parent.mkdir()
            img = src.parent/"传动 图.png"
            img.write_bytes((Path(__file__).parent/"logo"/"logo.png").read_bytes())
            src.write_text("![图片](<传动 图.png>)", encoding="utf8")
            expanded = merged_source(src)
            self.assertIn(img.resolve().as_posix(), expanded)
            proc = app._run_markdown_conversion([self.pandoc,src,"-t","html",*self.opts],settings=GRAD)
            self.assertIn("data:image/png", embed_images(proc.stdout, src))
            sources.append(expanded)
        self.export("\n\n".join(sources))
        with ZipFile(self.dst) as z:
            self.assertEqual(2, z.read("word/document.xml").count(b"<w:drawing>"))
