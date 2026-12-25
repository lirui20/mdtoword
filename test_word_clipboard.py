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
            self.assertIn("微软雅黑", styles)
            self.assertIn("233D57", styles)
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
                self.assertEqual(tbl.find(".//{*}tblLayout").get(w + "type"), "fixed")
                for row in tbl.findall(w + "tr"):
                    self.assertEqual([int(c.get(w + "w")) for c in row.findall(".//{*}tcW")], grid)
            self.assertEqual(grid[0], grid[-1])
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
    def test_math_in_table_and_list(self):
        math = '<math display="inline"><mi>i</mi></math>'
        html = ('<table><tr><td>' + math + '</td><td>传动比 ' + math +
                '</td><td style="text-align:right">' + math + '</td></tr></table>'
                '<ul><li>传动比<p><math display="block"><mi>i</mi></math></p></li></ul>')
        for render in (preview_page, clipboard_html):
            output = render(html)
            self.assertEqual(output.count('<td align="center"'), 1)
            self.assertIn('<td align="right"', output)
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
            self.assertIn("#233d57", body)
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
