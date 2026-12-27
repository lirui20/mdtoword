"""用 Pandoc 验证 Word 剪贴板和预览的结构及原生数学节点。"""
import re
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import md2word as app
from preview import clipboard_html, preview_page


class ExportTests(unittest.TestCase):
    def test_default_typography(self):
        from word_layout import W, M
        headings = "\n\n".join("#" * n + " 标题" + str(n) for n in range(1, 7))
        md = headings + ("\n\n首段文字\n\n含 $x_1$ 的正文\n\n$$x=1$$\n\n"
                         "公式下的文字\n\n$x_1$\n\n- 列表项\n\n> 引用文字\n\n"
                         "| 列名 | 数值 |\n|---|---|\n| 项目 | 5 |\n\n"
                         r"$$y=x^2\tag{2-3}$$")
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "sample.md"
            src.write_text(md, encoding="utf8")
            lua = src.with_suffix(".lua")
            lua.write_text(app.LUA_EQNO, encoding="utf8")
            opts = ["-f", "markdown", "--lua-filter", str(lua)]
            docx = src.with_suffix(".docx")
            app._export_docx(docx, markdown=md, pandoc=app.find_pandoc(), opts=opts)
            with zipfile.ZipFile(docx) as z:
                body = ET.fromstring(z.read("word/document.xml")).find(W+"body")
                styles = ET.fromstring(z.read("word/styles.xml"))
            for n in range(1, 7):
                h = styles.find(f"{W}style[@{W}styleId='Heading{n}']")
                self.assertEqual(h.find(W+"rPr/"+W+"rFonts").get(W+"eastAsia"), "黑体")
                self.assertEqual(h.find(W+"pPr/"+W+"ind").get(W+"firstLineChars"), "0")
            indented = []
            for p in body.iter(W+"p"):
                indent = p.find(W+"pPr/"+W+"ind")
                if indent is not None and indent.get(W+"firstLineChars") == "200":
                    self.assertEqual(indent.get(W+"firstLine"), "480")
                    self.assertEqual(p.find(W+"pPr/"+W+"jc").get(W+"val"), "both")
                    indented.append("".join(t.text or "" for t in p.iter(W+"t")))
            self.assertEqual(len(body.findall(f".//{W}jc[@{W}val='both']")), 3)
            self.assertEqual(indented, ["首段文字", "含  的正文", "公式下的文字"])
            self.assertEqual(len(list(body.iter(M+"oMath"))), 4)
            html = app._run_markdown_conversion([app.find_pandoc(), str(src), *opts,
                                                  "-t", "html", "--mathml"]).stdout
            for page in (preview_page(html), clipboard_html(html)):
                self.assertEqual(page.count("text-indent:2em"), 3)
                self.assertEqual(page.count("text-align:justify;"), 3)
                self.assertEqual(len(re.findall(r"<h[1-6] [^>]*mso-fareast-font-family:黑体",page)), 6)
                self.assertNotIn("text-indent:2em", page.split("<ul")[1])
            self.assertEqual(clipboard_html(html).count('<p align="justify"'), 3)

    def test_body_alignment_choices(self):
        from dataclasses import replace
        from thesis import DEFAULT, PRESETS, Options
        from word_layout import W
        for preset in PRESETS.values():
            self.assertEqual(preset.body_align, "两端对齐")
        for name, css, word in (("两端对齐", "justify", "both"), ("左对齐", "left", "left"),
                                ("居中", "center", "center"), ("右对齐", "right", "right")):
            cfg = replace(DEFAULT, body_align=name, indent=0)
            for page in (preview_page("<p>正文</p>", settings=cfg), clipboard_html("<p>正文</p>", cfg)):
                self.assertIn(f"text-align:{css};", page)
            with tempfile.TemporaryDirectory() as tmp:
                path = Path(tmp) / "正文.docx"
                opts = Options(cfg)
                opts.extend(["-f", "markdown"])
                app._export_docx(path, markdown="正文", pandoc=app.find_pandoc(), opts=opts)
                with zipfile.ZipFile(path) as z:
                    doc = ET.fromstring(z.read("word/document.xml"))
                self.assertEqual(doc.find(f".//{W}p/{W}pPr/{W}jc").get(W+"val"), word)

    def test_filename(self):
        self.assertEqual(app._suggest_docx_name("说明\n\n### 轴承/齿轮:设计"),
                         "轴承_齿轮_设计.docx")
        for source in ("无标题", "# CON", "## ..."):
            self.assertEqual(app._suggest_docx_name(source), "转换文档.docx")

    def test_export_word(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            lua = folder / "layout.lua"
            lua.write_text(app.LUA_EQNO, encoding="utf8")
            dst = folder / "设计说明书.docx"
            opts = ["-f", "markdown+lists_without_preceding_blankline",
                    "--lua-filter", str(lua)]
            md = ("### 设计说明书\n\n已知： * 输入功率 $P$ * 转速 $n$\n\n---\n\n"
                  "| 参数 | 符号 |\n|---|---|\n| 功率 | $P_1$ |\n\n"
                  r"$$i=\frac{n_1}{n_w}\tag{1}$$")
            app._export_docx(dst, markdown=md, pandoc=app.find_pandoc(), opts=opts)
            with zipfile.ZipFile(dst) as z:
                doc = ET.fromstring(z.read("word/document.xml"))
                styles = z.read("word/styles.xml").decode()
            self.assertIn('w:eastAsia="黑体"', styles)
            self.assertIn("000000", styles)
            self.assertEqual(len(doc.findall(".//{*}oMath")), 4)
            self.assertEqual(len(doc.findall(".//{*}f")), 1)
            self.assertEqual(len(doc.findall(".//{*}numPr")), 2)
            self.assertFalse(doc.findall(".//{*}pBdr"))
            table, equation = doc.findall(".//{*}tbl")
            self.assertIsNotNone(table.find(".//{*}tblBorders"))
            self.assertFalse(table.findall(".//{*}shd"))
            self.assertIsNone(equation.find(".//{*}tblBorders"))
            self.assertIn("(1)", "".join(equation.itertext()))
            w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            section = doc.find(".//{*}sectPr")
            margins = section.find(w + "pgMar")
            width = int(section.find(w + "pgSz").get(w + "w")) - sum(
                int(margins.get(w + edge)) for edge in ("left", "right"))
            self.assertEqual(width, 8306)
            for tbl in (table, equation):
                grid = [int(c.get(w + "w")) for c in tbl.findall(".//{*}gridCol")]
                self.assertEqual(sum(grid), width)
                props = tbl.find(w+"tblPr")
                self.assertEqual(int(props.find(w+"tblW").get(w+"w")), sum(grid))
                self.assertEqual(props.find(w+"jc").get(w+"val"), "center")
                for tag in ("tblInd", "tblCellSpacing"):
                    self.assertEqual(props.find(w+tag).get(w+"w"), "0")
                self.assertEqual(tbl.find(".//{*}tblLayout").get(w + "type"), "fixed")
                for row in tbl.findall(w + "tr"):
                    self.assertEqual([int(c.get(w + "w")) for c in row.findall(".//{*}tcW")], grid)
            self.assertEqual(grid[0], grid[-1])
            self.assertEqual(equation.find(".//{*}tblCellMar/"+w+"right").get(w+"w"), "0")
            number = equation.findall(".//{*}tc")[-1]
            self.assertEqual(number.find(".//{*}pPr/"+w+"ind").get(w+"right"), "0")
            self.assertEqual([j.get(w + "val") for j in equation.findall(".//{*}pPr/" + w + "jc")],
                             ["left", "center", "right"])
            for c in table.find(w + "tr").findall(w + "tc"):
                self.assertEqual(c.find(".//{*}jc").get(w + "val"), "center")
                self.assertIsNotNone(c.find(".//{*}b"))
            copy = folder / "副本.docx"
            app._export_docx(copy, source=dst)
            original = dst.read_bytes()
            self.assertEqual(copy.read_bytes(), original)
            with self.assertRaises(RuntimeError):
                app._export_docx(dst, markdown=md, pandoc=app.find_pandoc(),
                                 opts=["--invalid-option-for-test"])
            self.assertEqual(dst.read_bytes(), original)
            self.assertFalse(list(folder.glob(".md2word_*")))


class ClipboardTests(unittest.TestCase):
    def test_table_and_number_use_body_width(self):
        from dataclasses import replace
        from thesis import DEFAULT, PRESETS
        source = ('<p>正文示例</p><table><tbody><tr><td>测试</td><td>42</td></tr></tbody></table>'
                  '<table><tr><td></td><td><math display="block"><mi>x</mi></math></td>'
                  '<td>(2-13)</td></tr></table>')
        for cfg in [*PRESETS.values(), replace(DEFAULT, size=14, left=2.5, right=2, gutter=1)]:
            with self.subTest(preset=cfg.preset, size=cfg.size):
                rich=app._build_cf_html(clipboard_html(source,cfg)).decode('utf8')
                for data in (rich,preview_page(source,settings=cfg)):
                    tables=re.findall(r'<table\b[^>]*>',data)
                    self.assertEqual(len(tables),2)
                    for tag in tables:
                        self.assertIn('width="100%"',tag)
                        self.assertIn('mso-width-percent:1000;',tag)
                        self.assertIn('align="center"',tag)
                        self.assertIn('table-layout:fixed;',tag)
                self.assertEqual(rich.count('>(2-13)</p>'),1)

    def test_word_numbered_equation_clipboard(self):
        formulas = [
            r"T_1=9550\frac{P_1}{n_1}\ (\mathrm{N}\cdot\mathrm{m})\tag{2-3}",
            r"T_2=9550\frac{P_1\eta}{n_2}\ (\mathrm{N}\cdot\mathrm{m})\tag{2-4}",
            r"z_2=\mathrm{round}(i\cdot z_1),\beta\in[8^\circ,20^\circ]\tag{3-1}",
            r"d_1=\frac{m_nz_1}{\cos\beta},d_2=\frac{m_nz_2}{\cos\beta}\tag{3-2}",
        ]
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "压力测试.md"
            lua = src.with_suffix(".lua")
            lua.write_text(app.LUA_EQNO, encoding="utf8")
            md = "\n\n".join("$$" + expr + "$$" for expr in formulas)
            src.write_text(md, encoding="utf8")
            opts = ["-f", "markdown", "--lua-filter", str(lua)]
            pandoc = app.find_pandoc()
            raw = app._run_markdown_conversion([pandoc, str(src), *opts, "-t", "html", "--mathml"])
            docx = src.with_suffix(".docx")
            app._export_docx(docx, markdown=md, pandoc=pandoc, opts=opts)
            reread = app._run_markdown_conversion([pandoc, str(docx), "-f", "docx", "-t", "html", "--mathml"])
            for source in (app._normalize_equation_tables_html(raw.stdout), reread.stdout):
                rich = clipboard_html(source)
                data = app._build_cf_html(rich)
                start, end = [int(re.search(k + br":(\d+)", data)[1])
                              for k in (b"StartFragment", b"EndFragment")]
                fragment = data[start:end].decode("utf8")
                self.assertEqual(data[end:end+18], b"<!--EndFragment-->")
                self.assertEqual(re.findall(r"<math\b.*?</math>", fragment, re.S),
                                 re.findall(r"<math\b.*?</math>", rich, re.S))
                self.assertEqual(fragment.count("mso-table-layout-alt:fixed"), 4)
                self.assertEqual(re.findall(r'<td width="(\d+%)"', fragment), ["8%", "84%", "8%"]*4)
                self.assertEqual(re.findall(r'<p align="right"[^>]*>([^<]+)</p>', fragment),
                                 ["(2-3)", "(2-4)", "(3-1)", "(3-2)"])
                self.assertEqual(fragment.count('<p align="center"'), 4)

    def test_numbered_layout_leaves_ordinary_table_alone(self):
        source = ('<table><tbody><tr><td></td><td><math display="inline"><mi>x</mi>'
                  '</math></td><td>(3-1)</td></tr></tbody></table>')
        self.assertEqual(app.word_clipboard_layout(source), source)

    def test_cross_page_layout(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "sample.docx"
            table = "| 编号 | 数值 |\n|---|---|\n" + "".join(
                f"| R{i:03} | {i} |\n" for i in range(1, 97))
            app._export_docx(out, markdown=table + "\n传动比\n\n$$i=n_1/n_2$$",
                             pandoc=app.find_pandoc(), opts=["-f", "markdown"])
            with zipfile.ZipFile(out) as z:
                body = ET.fromstring(z.read("word/document.xml")).find("{*}body")
            rows = body.findall("{*}tbl/{*}tr")
            self.assertEqual(len(rows), 97)
            self.assertIsNotNone(rows[0].find("{*}trPr/{*}tblHeader"))
            self.assertTrue(all(row.find("{*}trPr/{*}cantSplit") is not None for row in rows))
            label, eq = body.findall("{*}p")[-2:]
            self.assertIsNotNone(label.find("{*}pPr/{*}keepNext"))
            self.assertIsNotNone(eq.find("{*}pPr/{*}keepLines"))
            self.assertIsNotNone(eq.find("{*}oMathPara"))

    def test_combined_render_keeps_preview_restrictions(self):
        from preview import copy_and_preview
        from thesis import PRESETS
        raw = ('<p><a href="https://example.org">网址</a><a href="#here">跳转</a>'
               '<img src="https://example.org/img.png" alt="测试图"><a href="javascript:void(0)">不安全</a>'
               '<math><semantics><mi>x</mi><annotation>x</annotation></semantics></math></p>')
        for cfg in PRESETS.values():
            for basic in (False, True):
                rich, page = copy_and_preview(raw, basic, cfg)
                self.assertEqual(rich, clipboard_html(raw, cfg))
                self.assertEqual(page, preview_page(raw, basic, cfg))
                self.assertNotIn("example.org", page)
                self.assertIn("example.org", rich)
                self.assertNotIn("javascript:", rich + page)

    def test_picture_size_and_word_alignment(self):
        for size in ('style="width:2cm"', 'style="width:20mm"', 'style="width:56.693pt"'):
            raw = '<figure><img src="data:image/png;base64,AAAA" '+size+'><figcaption>图1　图题</figcaption></figure>'
            for output in (preview_page(raw), app._build_cf_html(clipboard_html(raw)).decode()):
                self.assertIn('<img width="76" style="width:56.693pt;',output)
            self.assertIn('<figure><p align="center"',output)
            self.assertIn('</p><p class="md2word-figure-caption"',output)
        from thesis import HANDBOOK
        for value in ("999cm","500%","50000px"):
            output=clipboard_html(f'<img src="data:image/png;base64,AAAA" style="width:{value}">', HANDBOOK)
            self.assertIn('<img width="605"', output)

    def test_plain_table(self):
        self.assertEqual(app._html_to_text("<tr><td>R001</td><td>转速</td></tr>"),
                         "R001\t转速")

    def test_math_in_table_and_list(self):
        math = '<math display="inline"><mi>i</mi></math>'
        html = ('<table><tr><td>' + math + '</td><td>传动比 ' + math +
                '</td><td style="text-align:right">' + math + '</td></tr></table>'
                '<ul><li>传动比<p><math display="block"><mi>i</mi></math></p></li></ul>')
        for render in (preview_page, clipboard_html):
            output = render(html)
            self.assertEqual(output.count('<td align="center"'), 3)
            self.assertNotIn('<td align="right"', output)
            self.assertIn('margin-left:-36pt;', output)

    def test_remove_rules_only(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            src = folder / "sample.md"
            src.write_text(
                "设计说明书\n----\n\n说明文字\n\n---\n\n## 设计任务\n\n"
                "| 名称 | 符号 |\n|---|---|\n| 功率 | $P_1$ |\n\n"
                "***\n\n传动比\n\n___\n\n~~~\n---\n~~~\n", encoding="utf8")
            lua = folder / "layout.lua"
            out = folder / "result.docx"
            for rules in (app.LUA_NO_RULES, app.LUA_EQNO):
                lua.write_text(rules, encoding="utf8")
                cmd = [app.find_pandoc(), str(src), "-f", "markdown", "--lua-filter", str(lua)]
                html = app._run_markdown_conversion(cmd + ["-t", "html", "--mathml"])
                self.assertEqual(html.returncode, 0, html.stderr)
                self.assertNotIn("<hr", html.stdout)
                self.assertIn("<h2", html.stdout)
                self.assertIn("<table", html.stdout)
                self.assertIn("<code>---</code>", html.stdout)
                merged = app._merge_html_docs([html.stdout, html.stdout])
                self.assertNotIn("<hr", merged)
                for render in (preview_page, clipboard_html):
                    self.assertNotIn("<hr", render(merged + "<hr />"))
                result = app._run_markdown_conversion(cmd + ["-o", str(out)])
                self.assertEqual(result.returncode, 0, result.stderr)
                with zipfile.ZipFile(out) as z:
                    doc = ET.fromstring(z.read("word/document.xml"))
                self.assertEqual(len(doc.findall(".//{*}tbl")), 1)
                self.assertFalse(doc.findall(".//{*}pBdr"))
                self.assertFalse(doc.findall(".//{*}rect"))
                self.assertIn("传动比", "".join(doc.itertext()))

    def test_table_without_shading(self):
        source = '<table><tr><th>符号</th></tr><tr><td>功率</td></tr></table>'
        for render in (preview_page, clipboard_html):
            with self.subTest(render=render.__name__):
                table = render(source).split("<table", 1)[1].split("</table>", 1)[0]
                self.assertNotIn("background", table)
                self.assertNotIn("bgcolor", table)
                self.assertIn("font-weight:bold", table.split("</th>", 1)[0])
                self.assertEqual(table.count("border:solid"), 2)
                from thesis import HANDBOOK
                table = render(source, settings=HANDBOOK).split("<table", 1)[1].split("</table>", 1)[0]
                self.assertIn("font-weight:normal", table.split("</th>", 1)[0])
                self.assertEqual(table.count("border:solid"), 0)
                self.assertIn("border-top:1.5pt", table)
                self.assertIn("border-bottom:.75pt", table)
                self.assertIn("border-bottom:1.5pt", table)

    def test_list_input(self):
        normalize = app._normalize_ai_markdown
        self.assertEqual(normalize("条件： * 功率 * 转速"), "条件：\n* 功率\n* 转速")
        for s in ("$a * b * c$", "x * y * z", "~~~md\n条件： * a * b\n~~~",
                  "条件： $x * y * z$", "条件： " + chr(96) + "x * y * z" + chr(96),
                  "$$\na * b * c\n$$", "    条件： * a * b"):
            self.assertEqual(normalize(s), s)

    def test_preview_and_word(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            lua = folder / "eq.lua"
            lua.write_text(app.LUA_EQNO, encoding="utf8")
            src = folder / "test.md"
            out = folder / "test.docx"
            src.write_text(
                "### 减速器\n\n**已知条件：**\n* 功率 $P$\n* 转速 $n$\n\n"
                r"传动比： * **转速：** $$n=\frac{v}{D}$$ * **速比：** $$i=\frac{n_1}{n}$$"
                "\n\n---\n** 提示：** 结束\n---\n", encoding="utf8")
            cmd = [app.find_pandoc(), str(src), "-f",
                   "markdown+lists_without_preceding_blankline+tex_math_single_backslash",
                   "--lua-filter", str(lua), "--wrap=none"]
            proc = app._run_markdown_conversion(cmd + ["-t", "html", "--mathml", "--standalone"])
            self.assertEqual(proc.returncode, 0, proc.stderr)
            rich = clipboard_html(proc.stdout)
            page = preview_page(proc.stdout)
            self.assertEqual(rich.split("<body>")[1].split("</body>")[0],
                             page.split("<main>")[1].split("</main>")[0])
            data = app._build_cf_html(rich)
            def offset(name):
                return int(re.search(name + br":(\d+)", data)[1])
            body = data[offset(b"StartFragment"):offset(b"EndFragment")].decode()
            self.assertIn("减速器", body)
            self.assertIn("font-size:14pt;font-weight:bold;margin:12pt", body)
            self.assertEqual(body.count("<li "), 4)
            self.assertNotIn("<hr", proc.stdout)
            self.assertNotIn("<hr", body)
            self.assertIn("提示：", body)
            self.assertEqual(body.count('align="center"'), 2)
            self.assertEqual(body.count('xmlns="http://www.w3.org/1998/Math/MathML"'), 4)
            self.assertNotIn("<img", body)
            proc = app._run_markdown_conversion(cmd + ["-o", str(out)])
            self.assertEqual(proc.returncode, 0, proc.stderr)
            with zipfile.ZipFile(out) as z:
                doc = ET.fromstring(z.read("word/document.xml"))
            self.assertEqual(len(doc.findall(".//{*}oMath")), 4)
            self.assertEqual(len(doc.findall(".//{*}oMathPara")), 2)
            self.assertEqual(len(doc.findall(".//{*}numPr")), 4)


if __name__ == "__main__":
    unittest.main()
