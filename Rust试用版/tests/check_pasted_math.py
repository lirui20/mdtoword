"""Check the two DOCX files saved by Word after pasting the sample in 测试说明.md."""
import argparse
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def check(path, numbered):
    with ZipFile(path) as doc:
        root = ET.fromstring(doc.read('word/document.xml'))
    equations = list(root.iter(M + 'oMath'))
    assert len(equations) == 5, (path, 'expected five editable equations')
    assert len(list(root.iter(M + 'nary'))) == 3, (path, 'missing sums')
    assert len(list(root.iter(M + 'bar'))) == 1, (path, 'missing overline')
    seen = []
    for equation in equations:
        content = []
        for run in equation.iter(M + 'r'):
            text = run.findtext(M + 't', '')
            if not re.search('[0-9]', text):
                continue
            assert run.find(M + 'rPr/' + M + 'nor') is not None, (path, text, 'math font')
            check_font(path, run, text)
            content.append(text)
        seen.append(re.sub(r'\D', '', ''.join(content)))
    assert seen == ['12', '105', '946', '15', '01012'], (path, seen)
    labels = []
    for run in root.iter(W + 'r'):
        text = run.findtext(W + 't', '').strip()
        if re.search('[0-9]', text):
            check_font(path, run, text)
            labels.append(text)
    assert ''.join(labels) == ('(1.1)(1.2)' if numbered else ''), (path, labels)
    print(path.name, 'OK', len(equations), 'equations', len(labels), 'number labels')


def check_font(path, run, text):
    props = run.find(W + 'rPr')
    assert props is not None, (path, text, 'missing properties')
    fonts = props.find(W + 'rFonts')
    assert fonts is not None, (path, text, 'inherited font')
    for name in ('ascii', 'hAnsi'):
        assert fonts.get(W + name) == 'Times New Roman', (path, text, name)
        assert W + name + 'Theme' not in fonts.attrib, (path, text, 'theme font')
    italic = props.find(W + 'i')
    assert italic is None or italic.get(W + 'val') in ('0', 'off', 'false'), (path, text, 'italic')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('default', type=Path)
    parser.add_argument('thesis', type=Path)
    args = parser.parse_args()
    check(args.default, False)
    check(args.thesis, True)
