"""局部公式预览。只向本地 Pandoc 发送光标附近的一条 TeX，不读取文件或运行用户过滤器。"""
import json
import re
import subprocess
import threading
import time

from preview import _formatted_body
from thesis import TOKEN, LABEL, TAG, MATH_FENCE


# 用户内容只通过标准输入中的 JSON 传递，不拼进 Lua 脚本。
_RENDER = r"""
local opts = pandoc.WriterOptions{html_math_method={method="mathml"}}
for line in io.lines() do
  local ok, result = pcall(function()
    local data = pandoc.json.decode(line)
    local doc = pandoc.Pandoc({pandoc.Plain({pandoc.Math(data.kind,data.tex)})})
    return pandoc.json.encode(pandoc.write(doc, "html", opts))
  end)
  io.write(ok and result or "null", "\n")
  io.flush()
end
"""

INCOMPLETE = "公式未写完或暂不支持"
UNAVAILABLE = "实时预览暂不可用"
MAX_BLOCK = 32768


def formula_at(text, caret):
    """支持独立、行内及 math 围栏。一个段落有多条公式时取离插入点最近的一条。"""
    best = None
    distance = len(text) + 1
    for match in TOKEN.finditer(text):
        raw = match[0]
        if match["eq"] or match["inline"]:
            n = 1 if match["inline"] and raw.startswith("$") else 2
            tex = raw[n:-n]
        elif match["code"] and MATH_FENCE.match(raw):
            tex = raw.split("\n", 1)[1].rsplit("\n", 1)[0]
        elif match["bad"] or match["single"]:
            tex = ""
        else:
            continue
        gap = max(match.start() - caret, caret - match.end(), 0)
        if gap < distance:
            distance = gap
            best = ("InlineMath" if match["inline"] else "DisplayMath", tex)
        if not gap:
            break
    if best is None:
        return None
    kind, tex = best
    tex = TAG.sub("", LABEL.sub("", tex)).strip()
    if (tex.startswith(r"\[") and tex.endswith(r"\]")) or (tex.startswith(r"\(") and tex.endswith(r"\)")):
        tex = tex[2:-2].strip()
    tex = re.sub(r"\\_(?=\{)", "_", tex)
    return kind, tex


def start_pandoc(exe):
    return subprocess.Popen(
        [exe, "lua", "-E", "-e", _RENDER], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL, encoding="utf-8", errors="replace",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def render(process, kind, tex):
    process.stdin.write(json.dumps({"kind": kind, "tex": tex}, ensure_ascii=False) + "\n")
    process.stdin.flush()
    line = process.stdout.readline(512 * 1024)
    if not line.endswith("\n"):
        raise OSError("Pandoc 未返回完整结果")
    html = json.loads(line)
    # Pandoc 对尚未写完的公式会返回普通 span。保留上次有效结果。
    if not isinstance(html, str) or not html.startswith("<math ") or not html.endswith("</math>"):
        return ""
    return _formatted_body(html)


class MathSession:
    """同一编辑块复用进程和线程。队列只保留最新请求，结束编辑时停止。"""
    def __init__(self, exe, callback):
        self.exe = exe
        self.callback = callback
        self.condition = threading.Condition()
        self.closed = False
        self.pending = self.process = self.started = None
        self.last_input = time.monotonic()
        self.thread = threading.Thread(target=self._work, name="math-preview", daemon=True)
        self.thread.start()

    def submit(self, key, text, caret):
        with self.condition:
            self.last_input = time.monotonic()
            self.pending = key, text, caret
            self.condition.notify()

    def close(self):
        with self.condition:
            self.closed = True
            self.condition.notify()
            process = self.process
        if process:
            try:
                process.kill()
            except OSError:
                pass

    def _work(self):
        process = None
        try:
            while True:
                with self.condition:
                    self.condition.wait_for(lambda: self.closed or self.pending is not None)
                    if self.closed:
                        return
                    key, text, caret = self.pending
                    self.pending = None
                    self.started = time.monotonic()
                markup, error = "", INCOMPLETE
                try:
                    formula = formula_at(text, caret)
                    if formula and formula[1]:
                        if process is None:
                            process = start_pandoc(self.exe)
                            with self.condition:
                                self.process = process
                                if self.closed:
                                    return
                        markup = render(process, *formula)
                        if markup:
                            error = ""
                except (OSError, ValueError, TypeError, subprocess.SubprocessError):
                    error = UNAVAILABLE
                self.started = None
                if not self.closed and (self.pending is None or error == UNAVAILABLE):
                    self.callback(self, key, markup, error)
                if error == UNAVAILABLE:
                    return
        finally:
            if process:
                if process.poll() is None:
                    process.kill()
                process.wait()
                process.stdin.close()
                process.stdout.close()
