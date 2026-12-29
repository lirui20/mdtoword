"""Optional Windows integration test. Requires desktop Word, pywin32 and Cargo."""
from contextlib import ExitStack
import json
import os
from pathlib import Path
import subprocess
import tempfile
import time
import uuid

import win32com.client as win

ROOT = Path(__file__).resolve().parents[1]
PROFILE = json.JSONDecoder().raw_decode(
    (ROOT / 'ui/options.js').read_text(encoding='utf8').split('const config=', 1)[1]
)[0]['presets']['本科毕业设计（论文）· 2019 手册']


def run_test():
    # The release GUI and the test runner can both be named mdword_rust-*.exe.
    # Ask Cargo for the test runner instead of launching whichever was built last.
    build = subprocess.check_output(
        ['cargo', 'test', '--locked', '--release', '--bin', 'mdword-rust',
         '--no-run', '--message-format=json'], cwd=ROOT, encoding='utf8')
    binary = next(msg['executable'] for msg in map(json.loads, build.splitlines())
                  if msg.get('executable') and msg['profile']['test'])
    marker = 'MDWordQA-' + uuid.uuid4().hex[:10]
    with ExitStack() as clean:
        tmp = tempfile.TemporaryDirectory(prefix=marker)
        folder = Path(tmp.name)

        def release():
            # Word may still hold file handles briefly after Quit.
            for i in range(30):
                try:
                    tmp.cleanup()
                    return
                except PermissionError:
                    if i == 29:
                        raise
                    time.sleep(.2)
        clean.callback(release)
        apps = []
        for _ in range(2):
            word = win.DispatchEx('Word.Application')
            clean.callback(word.Quit, 0)
            word.Visible = False
            word.DisplayAlerts = 0
            word.AutomationSecurity = 3
            apps.append(word)
        rows = []
        docs = []

        def create(instance, text, pos, source, *, selection=0, stale=False):
            doc = apps[instance].Documents.Add(Visible=False)
            clean.callback(doc.Close, 0)
            name = folder / f'{marker}-{len(rows)}.docx'
            doc.Range(0, 0).InsertAfter(text)
            doc.SaveAs2(str(name), FileFormat=12, AddToRecentFiles=False)
            window = doc.Windows(1)
            window.WindowState = 2
            window.Visible = True
            window.WindowState = 2
            window.Selection.SetRange(pos, pos+selection)
            rows.append(dict(path=str(name), text=source, cfg=PROFILE, math=True,
                             folder=str(ROOT/'ui'), format='markdown', stale=stale,
                             blocked=bool(selection)))
            docs.append((doc, text+'\r'))
            return doc

        inline = create(0, '前文后文', 2, '插入测试 $x_{t,i}$')
        body = create(0, '前文\r\r后文', 3, (ROOT/'tests/粘贴自测.md').read_text(encoding='utf8'))
        other = create(1, '另一个进程', 3, '独立窗口')
        selected = create(1, '保留选中的内容', 1, '不可写入', selection=3)
        moved = create(1, '光标检查', 2, '不可写入', stale=True)
        media = create(0, '开头结尾', 2, '| 甲 | 乙 |\n|---|---|\n| A | B |\n\n![图](logo.png)')
        sample = r"""前言

$$x[n,m]=\sum_{k=1}^K x_k+w[n,m]\tag{1.2}$$

表格

| 甲 | 乙 |
|---|---|
| A | B |

末尾"""
        layouts = []
        for kind in ('section', 'landscape', 'columns'):
            doc = create(1, '前文\r\r后文', 3, sample)
            if kind == 'section':
                doc.Range(3, 3).InsertBreak(2)
                pos = doc.Sections(2).Range.Start
                doc.Windows(1).Selection.SetRange(pos, pos)
            setup = doc.Sections.Last.PageSetup
            if kind == 'landscape':
                setup.Orientation = 1
            setup.LeftMargin, setup.RightMargin = 96.4, 90.75
            setup.Gutter = 15.8
            if kind == 'columns':
                setup.TextColumns.SetCount(2)
            doc.Save()
            docs[-1] = (doc, doc.Content.Text)
            layouts.append((doc, setup.TextColumns(1).Width, doc.Sections.Count))

        def execute(items):
            result = subprocess.run(
                [str(binary), '--ignored', '--exact', 'word_insert::tests::live_word', '--nocapture'],
                env=dict(os.environ, MDWORD_QA_WORD=json.dumps(items, ensure_ascii=False)),
                cwd=ROOT, timeout=90, stdout=subprocess.PIPE, stderr=subprocess.STDOUT
            )
            if result.returncode or b'1 passed' not in result.stdout:
                raise AssertionError(result.stdout.decode('utf8', errors='replace'))

        execute(rows)
        assert inline.OMaths.Count == 1 and inline.Content.Text.endswith('后文\r')
        assert inline.Windows(1).Selection.Start == inline.Content.End-3
        heads = [p for p in body.Paragraphs if '级标题' in p.Range.Text]
        assert len(heads) == 6 and all(
            p.Format.LineUnitBefore == p.Format.LineUnitAfter == .5 and p.Format.LineSpacing == 22
            for p in heads)
        assert body.OMaths.Count == 9
        assert other.Content.Text == '另一个独立窗口进程\r'
        assert selected.Saved and selected.Content.Text == '保留选中的内容\r'
        assert moved.Saved and moved.Content.Text == '光标检查\r'
        assert media.Tables.Count == 1 and media.InlineShapes.Count == 1
        assert media.Content.Text.startswith('开头\r') and media.Content.Text.endswith('结尾\r')
        for doc, width, count in layouts:
            assert doc.Sections.Count == count
            assert doc.Sections.Last.PageSetup.TextColumns(1).Width == width
            assert doc.Tables.Count == 2 and doc.OMaths.Count == 1
            for table in doc.Tables:
                cells = table.Rows(1).Cells
                assert abs(sum(c.Width for c in cells) - width) < .06
            eq = doc.Tables(1)
            assert eq.Cell(1, 1).Width == eq.Cell(1, 3).Width
            doc.Repaginate()
            tag = eq.Cell(1, 3).Range
            tag.End = tag.Start + len('(1.2)')  # omit the paragraph and end-of-cell marks
            assert tag.Text == '(1.2)'
            lines = tag.ComputeStatistics(1)  # wdStatisticLines
            assert lines == 1, (width, tag.Text, lines, eq.Cell(1, 3).Width)
        execute([dict(rows[2], text='再次插入')])
        assert other.Content.Text == '另一个独立窗口再次插入进程\r'
        other.Undo(1)
        for doc, original in docs:
            if not doc.Saved:
                doc.Undo(1)
            assert doc.Content.Text == original
    print('PASS: two Word processes, nine documents, sections, landscape, columns, equations, headings, image, table, cursor, repeat and undo')


if __name__ == '__main__':
    run_test()
