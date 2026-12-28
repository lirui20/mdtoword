"""Run the two converters with identical input, and compare their actual outputs.

1. python -B tests/compare.py --prepare [--radar path/to/article.md]
2. target/accept/mdword-rust.exe --verify (wait for it to exit)
3. python -B tests/compare.py
Only for development. No Python dependencies in the distributed app.
"""
import argparse
import dataclasses
import json
import re
import sys
from collections import Counter
from html import unescape
from html.parser import HTMLParser
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
BASE = ROOT / 'target' / 'accept'
REF = BASE / 'expected'
APP = BASE / 'parity'
CASES = BASE / 'cases.json'

MIXED = r"""# 第 3 章 2D-FFT

**摘要：** 频率 77 GHz，检测概率 $94.6\%$，数值 $16.4$，损失 $1.12\text{ dB}$。
式中，$P_{\mathrm{fa}} = 10^{-5}$，$4.2 \times 10^{-1}$，$k=18$。

$$x=\frac{\sqrt[3]{a^2+b_1}}{2} \tag{3-6}$$

### 表 2 测试结果（$P_{\mathrm{fa}} = 10^{-5},\; N_{\mathrm{ref}} = 24$）

| 参数 | 符号 | 测量值 |
|:--|:-:|--:|
| 平均功率 | $P_d$ | 1.3 dB |
| 测试 | $z_1$ | 其他 |

注：上述为测量值。

1. **第一项**：换行后继续显示，$a+b=0$。
2. **第二项**：普通链接 [Markdown](https://example.org)。

- 无序列表
- 其他

> 引用文字

![图 1 波形](logo/logo.png)

## 3.1 结语

普通段落，内含 `abc` 代码与 *强调*。
"""

NOTES = r"""# 第2章 正文格式

式中，$t_{gate}$ 为接收时刻。以三百米目标为例，记录传播时延。

当单次接收数据较长时，可以分块计算。

式中：$x$ 为采样点。**接下来**比较不同采样长度的结果。

**式中**：$x$ 为输入信号。

表中数据来源：采集记录 A1。

7. **第一项** 测量 $x_1$。
8. **第二项** 测试 $1.12\text{ dB}$。
9. **第三项** 取值 $\Delta t$。

# 参考文献

7. 文献 A 2026
8. 文献 B 2025

[1] DSP，2026

# 致 谢

正文恢复。
"""

EQUATIONS = r"""# 第四章 公式

行内 \(s=2x\)，$\sqrt{a^2+12}$，$\frac{3}{4}$，$\alpha_2$，$\sin(2\pi t)$。

\[
t=\frac{a}{3}\label{eq:time}
\]

~~~math
a^2+b^2=c^2
~~~

由式 \eqref{eq:time} 得到。

$$P=\sum_{i=1}^{N} |s_i|^2 \tag{4.2}$$

## 4.1 子标题

- **数据**

  另起一行。

- **多层**

    - 内容一
    - 内容二

~~~~markdown
# 题注保护
$$x=1$$
~~~~

#### 三级以下

个人测试。
"""

def generate(radar):
    sys.path.insert(0, str(ROOT.parent))
    from test_thesis import ConversionTests, app, thesis, SAMPLE, RADAR, DOPPLER
    from preview import copy_and_preview

    inputs = [('图表引用', SAMPLE), ('表格宽度', RADAR), ('多普勒', DOPPLER), ('混排', MIXED),
              ('注释与文献', NOTES), ('定界符与列表', EQUATIONS)]
    if radar or (ROOT.parent / 'build/radarqa/radar.md').is_file():
        full = (radar or ROOT.parent / 'build/radarqa/radar.md').read_text(encoding='utf-8-sig')
        full = full.replace('多目标检测问题，完整推导了二维差频回波模型', '多目标检测难题，完整推导了二维差频回波信号模型')
        inputs.insert(0, ('雷达全文', full))
    suite = [(p.preset + ' ' + name, md, p) for name, md in inputs
             for p in (thesis.DEFAULT, thesis.HANDBOOK)]
    suite += [('自定义排版', MIXED, dataclasses.replace(thesis.DEFAULT, font='楷体', size=14,
              cell_align='跟随 Markdown', header_align='左对齐', cell_style='加粗斜体',
              cell_latin='Arial', cell_font='仿宋', cell_vertical='靠下', body_align='右对齐',
              table='无边框', cell=11, caption=12, image=60, align='右对齐', fixed=True,
              numbering=thesis.NUMBERS[2], chapter_mode=thesis.CHAPTERS[1],
              chapter=8, start=3, separator=thesis.SEPARATORS[1], gutter=.5, chapter_break=True))]
    suite.append(('自选模板与目录', MIXED, thesis.HANDBOOK))
    t = ConversionTests()
    t.setUp()
    t.log = lambda *args: None
    REF.mkdir(parents=True, exist_ok=True)
    cases = []
    try:
        t.opts[t.opts.index('-f') + 1] = 'markdown+lists_without_preceding_blankline+tex_math_single_backslash+tex_math_dollars'
        for i, (name, md, layout) in enumerate(suite):
            cfg = t.opts.layout = dataclasses.replace(layout, resource=str(ROOT.parent))
            t.dst = REF / f'{i}.docx'
            template = str(REF / '0.docx') if name == '自选模板与目录' else ''
            if template:
                t.opts.extend(['--toc', '--number-sections', '--reference-doc', template])
            t.export(md)
            src = REF / f'{i}.md'
            src.write_text(md, encoding='utf8')
            if template:
                del t.opts[-2:]
            raw = app.MainFrame._run_pandoc_html(t, str(src), t.opts)
            rich, page = copy_and_preview(raw, False, cfg)
            (REF / f'{i}.bin').write_bytes(app._build_cf_html(rich))
            (REF / f'{i}.html').write_text(page, encoding='utf8')
            src.write_text(thesis.prepare(app._normalize_ai_markdown(md), cfg)[0], encoding='utf8')
            cases.append(dict(name=name, md=md, cfg=dataclasses.asdict(cfg), template=template))
            print(i, name)
    finally:
        t.doCleanups()
    CASES.write_text(json.dumps(cases, ensure_ascii=False), encoding='utf8')


def doc_parts(p):
    with ZipFile(p) as z:
        assert z.testzip() is None
        for part in ('document', 'styles', 'numbering', 'settings'):
            root = ET.fromstring(z.read('word/' + part + '.xml'))
            ns = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
            names = [a.get(ns+'name') for a in root.iter(ns+'bookmarkStart')]
            names = {n: 'bookmark'+str(j) for j, n in enumerate(names) if n.startswith('MDW')}
            def field(m):
                return names[m[0]]
            lines = []
            def visit(node, level):
                tag = node.tag.replace(ns, 'w:').replace('{http://schemas.openxmlformats.org/officeDocument/2006/math}', 'm:')
                attrs = [(k.replace(ns,'w:'), re.sub(r'\bMDW\w+', field, v) if k in (ns+'instr',ns+'name') else v)
                         for k, v in sorted(node.attrib.items())]
                text = node.text if tag in ('w:t','m:t') else (node.text or '').strip()
                lines.append(f'{level} {tag} {attrs} {text!r}')
                for child in node:
                    visit(child, level+1)
            visit(root, 0)
            yield part, lines
        yield 'media', sorted(z.read(f) for f in z.namelist() if f.startswith('word/media/'))

class Rich(HTMLParser):
    """Compare styles, MathML/OMML, images and visible text independent of browser serialization."""
    def __init__(self):
        super().__init__()
        self.items = []
        self.tags = Counter()
        self.office = {}

    def handle_comment(self, text):
        # Word consumes the Office Math branch inside a conditional comment.
        if 'msEquation 12' in text:
            self.tags['m:omath'] += text.count('<m:oMath>')
            self.office[self.tags['math']] = text

    def handle_starttag(self, tag, attributes):
        self.tags[tag] += 1
        attrs = dict(attributes)
        # Safe preview stores destinations out of href; clipboard is checked with its actual links.
        if tag == 'a':
            attrs.pop('data-link', None)
        if 'style' in attrs:
            properties = {}
            for pair in attrs['style'].strip().split(';'):
                key, sep, value = pair.partition(':')
                if sep:
                    properties[key.strip()] = re.sub(r'(?<=\d)\.0+(?=pt\b)', '', value.strip())
            attrs['style'] = sorted(properties.items())
        self.items.append((tag, sorted(attrs.items())))

    def handle_endtag(self, tag):
        if tag not in ('img','br','hr','col','wbr','input'):
            self.items.append(('/'+tag, []))

    def handle_data(self, data):
        if data.strip():
            self.items.append(('#text', data.strip()))

def parse(p):
    data = p.read_bytes()
    if p.suffix == '.bin':
        head = dict((k.decode(), int(v)) for k, v in re.findall(br'(\w+):(\d+)',data[:105]))
        a,b,c,d = (head[k] for k in ('StartHTML','StartFragment','EndFragment','EndHTML'))
        assert data[a:b].startswith(b'<html') and data[a:b].endswith(b'<!--StartFragment-->')
        assert data[c:d].startswith(b'<!--EndFragment-->') and data[c:d].endswith(b'</html>')
        data = data[b:c]
    text = data.decode()
    if '<main>' in text:
        text = text.split('<main>',1)[1].split('</main>',1)[0]
    result = Rich()
    result.feed(text)
    result.close()
    return result

def check_math(py, rs, path, face):
    # The Python baseline uses only MathML for some complex expressions.
    # Preserve each existing native branch and validate every added one
    # against the actual digits in the corresponding MathML expression.
    for index, old in py.office.items():
        native = rs.office[index]
        native = re.sub(r"mso-(?:ascii|hansi)-font-family:'[^']+';", '', native)
        assert native == old, (path, index, old[:90], native[:90])
    formulas = re.findall(r'<math\b.*?</math>', path.read_text(encoding='utf8'), re.S)
    assert len(formulas) == rs.tags['math']
    count = 0
    for index, formula in enumerate(formulas):
        root = ET.fromstring(formula)
        # MathML orders the radicand before the root index, OMML after it.
        for radical in root.iter('{http://www.w3.org/1998/Math/MathML}mroot'):
            radical[:] = list(reversed(radical))
        tokens = [(t.text or '') for t in root.iter() if t.tag.rsplit('}',1)[-1] in ('mn','mi','mo','mtext')]
        digits = re.sub(r'\D', '', ''.join(tokens))
        if not digits:
            continue
        assert index in rs.office, (path, 'no Office Math', index)
        runs = re.findall(r'<m:r>(.*?)</m:r>', rs.office[index], re.S)
        actual = ''
        for run in runs:
            texts = re.findall(r'<span\b[^>]*>([^<]*)</span>', run)
            token = re.sub(r'\D', '', unescape(''.join(texts)))
            if token:
                assert '<m:nor/>' in run and 'font-style:normal;' in run, (path, index, run)
                for field in ('font-family','mso-ascii-font-family','mso-hansi-font-family'):
                    assert f"{field}:'{face}'" in run, (path, index, run)
                actual += token
                count += 1
        assert actual == digits, (path, index, actual, digits)
    return count

def compare():
    results = []
    for i, case in enumerate(json.loads(CASES.read_text(encoding='utf8'))):
        entry = dict(name=case['name'], differences=[])
        if (APP / f'{i}.docx').stat().st_mtime_ns < CASES.stat().st_mtime_ns:
            raise RuntimeError('样本已更新，请重新执行 --verify')
        def check(key, expected, actual):
            if expected == actual:
                return
            j = next((j for j, pair in enumerate(zip(expected,actual)) if pair[0] != pair[1]),
                     min(len(expected), len(actual)))
            entry['differences'].append(key)
            print(i, key, j, str(expected[j:j+1])[:390], ' != ', str(actual[j:j+1])[:390])
        files = lambda x: [p / f'{i}.{x}' for p in (REF,APP)]
        check('md', *(p.read_text(encoding='utf8').splitlines() for p in files('md')))
        py, rs = (dict(doc_parts(p)) for p in files('docx'))
        for key in py:
            check(key, py[key], rs[key])
        for key in ('html','bin'):
            py, rs = map(parse, files(key))
            check(key, py.items, rs.items)
            if key == 'bin':
                entry['number_runs'] = check_math(py, rs, files(key)[1], case['cfg']['latin'])
                entry['added_office_math'] = len(rs.office)-len(py.office)
            entry[key] = {k:rs.tags[k] for k in ('math','m:omath','caption','table','img')}
        results.append(entry)
    (BASE/'comparison.json').write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding='utf8')
    passed = sum(not row['differences'] for row in results)
    print(f'{passed}/{len(results)} matched')
    if passed != len(results):
        sys.exit(1)

if __name__ == '__main__':
    args = argparse.ArgumentParser()
    args.add_argument('--prepare', action='store_true')
    args.add_argument('--radar', type=Path)
    opt = args.parse_args()
    if opt.prepare:
        generate(opt.radar)
    else:
        compare()
