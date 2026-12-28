"""Run the two converters with identical input, and compare their actual outputs.

1. python -B tests/compare.py --prepare [--radar path/to/article.md]
2. target/accept/mdword-rust.exe --verify (wait for it to exit)
3. python -B tests/compare.py
Only for development. No Python dependencies in the distributed app.
"""
import argparse
import dataclasses
import difflib
import json
import re
import sys
from collections import Counter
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

def generate(radar):
    sys.path.insert(0, str(ROOT.parent))
    from test_thesis import ConversionTests, app, thesis, SAMPLE, RADAR, DOPPLER
    from preview import copy_and_preview

    inputs = [('图表引用', SAMPLE), ('表格宽度', RADAR), ('多普勒', DOPPLER), ('混排', MIXED)]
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
            t.export(md)
            src = REF / f'{i}.md'
            src.write_text(md, encoding='utf8')
            raw = app.MainFrame._run_pandoc_html(t, str(src), t.opts)
            rich, page = copy_and_preview(raw, False, cfg)
            (REF / f'{i}.bin').write_bytes(app._build_cf_html(rich))
            (REF / f'{i}.html').write_text(page, encoding='utf8')
            src.write_text(thesis.prepare(app._normalize_ai_markdown(md), cfg)[0], encoding='utf8')
            cases.append(dict(name=name, md=md, cfg=dataclasses.asdict(cfg)))
            print(i, name)
    finally:
        t.doCleanups()
    CASES.write_text(json.dumps(cases, ensure_ascii=False), encoding='utf8')

if __name__ == '__main__': generate(None)
