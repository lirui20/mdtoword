"""用 Pandoc 验证 Word 剪贴板和预览的结构及原生数学节点。"""
import re
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import md2word as app
from preview import clipboard_html, preview_page


class ClipboardTests(unittest.TestCase):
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
            self.assertEqual(body.count("<hr"), 2)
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
