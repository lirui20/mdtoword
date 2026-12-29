"""Optional Windows integration test. Requires desktop Word, pywin32 and a built Rust test binary."""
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
        deps = Path(os.environ.get('CARGO_TARGET_DIR', str(Path(os.environ['TEMP'])/'mdword-rust-cargo'))) / 'release/deps'
        binary = max(deps.glob('mdword_rust-*.exe'), key=lambda p: p.stat().st_mtime)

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
        execute([dict(rows[2], text='再次插入')])
        assert other.Content.Text == '另一个独立窗口再次插入进程\r'
        other.Undo(1)
        for doc, original in docs:
            if not doc.Saved:
                doc.Undo(1)
            assert doc.Content.Text == original
    print('PASS: two Word processes, six documents, equations, headings, image, table, cursor, repeat and undo')


if __name__ == '__main__':
    run_test()
