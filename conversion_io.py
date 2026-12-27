"""I/O shared by the single-file and batch converters."""
import base64
import html
import os
from pathlib import Path
import re
import tempfile
from urllib.parse import unquote
from zipfile import ZipFile


def assign_destinations(jobs):
    # Reserve natural names first, including a real file called "report (2).md".
    def key(name):
        return os.path.normcase(os.path.abspath(name)).casefold()

    reserved = {key(j["dst"]) for j in jobs}
    seen = set()
    for job in jobs:
        path = Path(job["dst"])
        dest = path
        if key(path) in seen:
            i = 2
            while True:
                dest = path.with_name(f"{path.stem} ({i}){path.suffix}")
                i += 1
                if key(dest) not in reserved and not dest.exists():
                    break
            job["renamed"] = True
            job["overwrite"] = False
            job["dst"] = job["cmd"][job["cmd"].index("-o") + 1] = str(dest)
        seen.add(key(dest))
        reserved.add(key(dest))


def checked_result(proc):
    if proc.returncode:
        raise RuntimeError(proc.stderr.strip() or f"Pandoc 返回 {proc.returncode}")
    warnings = proc.stderr.strip()
    if re.search(r"could not (?:fetch|load|convert|read|determine image)|replacing image|"
                 r"couldn't find image|image.*not found|cannot convert", warnings, re.I):
        raise RuntimeError("图片或公式转换不完整，保留原文件。\n" + warnings[:1500])
    return warnings


def convert_job(job, run, layout):
    dst = Path(job["dst"])
    with tempfile.TemporaryDirectory(dir=dst.parent, prefix=".md2word_") as temp:
        result = Path(temp) / "result.docx"
        cmd = job["cmd"].copy()
        cmd[cmd.index("-o") + 1] = str(result)
        warnings = checked_result(run(cmd, settings=job.get("settings")))
        custom = any(x.split("=", 1)[0] == "--reference-doc" for x in cmd)
        layout(str(result), preview_styles=not custom, settings=job.get("settings"))
        # On Windows rename refuses to replace a file created by another process.
        if job["overwrite"]:
            os.replace(result, dst)
        elif os.name == "nt":
            os.rename(result, dst)
        else:
            os.link(result, dst)
        return warnings


_SRC = re.compile(r'(<img\b[^>]*?\bsrc=")([^"]+)(")', re.I)
_TYPES = {".png": "png", ".jpeg": "jpeg", ".jpg": "jpeg", ".gif": "gif",
          ".webp": "webp", ".bmp": "bmp"}


def embed_images(markup, source, folder=None):
    """只允许位图进入 WebView，不启用 file:、脚本或外部网络访问。"""
    source = Path(source)
    def replace(m):
        url = html.unescape(m[2])
        if url.lower().startswith(("data:", "https://", "http://")):
            return m[0]
        name = unquote(url if Path(url).is_absolute() else url.split("#")[0].split("?")[0])
        if name.startswith(("//", "\\\\")):
            raise ValueError("请先将网络图片保存为本地文件")
        path = Path(name)
        kind = _TYPES.get(path.suffix.lower())
        if not kind:
            raise ValueError("快速预览不支持此图片类型，请改用 PNG 或直接导出 Word：" + path.name)
        if source.suffix.lower() == ".docx":
            with ZipFile(source) as archive:
                data = archive.read("word/" + name.lstrip("/"))
        else:
            candidates = [source.parent / path]
            if folder:
                candidates.append(Path(folder) / path)
            found = next((p for p in candidates if p.is_file()), None)
            if not found:
                raise ValueError("找不到图片：" + name + "。请检查路径或选择图片目录。")
            data = found.read_bytes()
        payload = base64.b64encode(data).decode("ascii")
        return m[1] + "data:image/" + kind + ";base64," + payload + m[3]
    return _SRC.sub(replace, markup)


# Only rewrite local Markdown destinations, leaving examples and URLs intact.
_MERGED = re.compile(
    r"(?P<skip>^ {0,3}(?P<fence>\x60{3,}|~{3,})[^\n]*\n.*?^ {0,3}(?P=fence)[ \t]*$|"
    r"\x60+[^\x60\n]+\x60+|^ {4}[^\n]+$)"
    r"|(?P<start>!\[[^\]\n]*\]\([ \t]*|^ {0,3}\[[^\]\n]+\]:[ \t]*)"
    r"(?P<path><[^>\n]+>|(?:[^\s()]+|\([^()\n]*\))+)", re.M | re.S)


def merged_source(source):
    """合并后仍从每个文件自己的目录加载图片。"""
    source = Path(source).resolve()
    def local(m):
        if m["skip"]:
            return m[0]
        raw = m["path"].strip("<>")
        if re.match(r"^[a-zA-Z][\w+.-]*:|^[/\\#]", raw):
            return m[0]
        path = source.parent / unquote(raw)
        if path.suffix.lower() not in _TYPES and path.suffix.lower() not in (".svg", ".tif", ".tiff"):
            return m[0]
        if not path.is_file():
            return m[0]
        return m["start"] + "<" + path.as_posix() + ">"
    return _MERGED.sub(local, source.read_text(encoding="utf-8-sig"))


def safe_extra(args):
    for arg in args:
        if (arg == "--" or arg.startswith(("-o", "-t", "-d")) or
                arg.split("=")[0] in ("--output", "--to", "--write", "--defaults", "--extract-media")):
            raise ValueError("输出文件和类型由软件管理，请移除参数 " + arg)
    return args
