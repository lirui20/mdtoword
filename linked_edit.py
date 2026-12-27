"""双向编辑以原始 Markdown 区间为准，避免把预览 HTML 反转为有损的 Markdown。"""
import html
import json
import re
from thesis import TOKEN, caption_groups


def blocks(source):
    # 不拆围栏、数学环境或与表格相邻的题注。空行、缩进和换行类型保留在原文里。
    protected = [(m.start(), m.end()) for m in TOKEN.finditer(source) if m["code"] or m["eq"]]
    protected.extend((a, b) for a, b, _ in caption_groups(source, protected))
    protected.sort()
    spans = []
    i = start = 0
    for sep in re.finditer(r"\r?\n(?:[ \t]*\r?\n)+", source):
        while i < len(protected) and protected[i][1] <= sep.start():
            i += 1
        if i < len(protected) and protected[i][0] <= sep.start():
            continue
        if (re.compile(r"(?:Table)?:[ \t]").match(source, sep.end())
                and not (i < len(protected) and protected[i][0] == sep.end())):
            continue
        if source[start:sep.start()].strip():
            spans.append((start, sep.start()))
        start = sep.end()
    if source[start:].strip():
        spans.append((start, len(source)))
    return spans


def wrapped(source, spans):
    return "\n\n".join(f"::::: {{.mdw-{i}}}\n\n{source[a:b]}\n\n:::::" for i, (a, b) in enumerate(spans))


def interactive(page, source, spans, version, auto=False):
    # 递增扫描，避免对每个块重复计数整篇文档。
    lines, previous, line = [], 0, 1
    for start, _ in spans:
        line += source.count("\n", previous, start)
        lines.append(line)
        previous = start
    data = json.dumps([source[a:b] for a, b in spans], ensure_ascii=False)
    meta = f'<div hidden id="mdw-source" data-version="{version}" data-auto="{int(auto)}" data-lines="{json.dumps(lines)}">{html.escape(data)}</div>'
    return page.replace("<main>", meta + "<main>", 1)
