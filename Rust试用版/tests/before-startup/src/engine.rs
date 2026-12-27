use base64::prelude::*;
use regex::Regex;
use serde_json::{json, Value as V};
use std::{
    fs,
    io::{BufRead, BufReader, Read, Write},
    os::windows::process::CommandExt,
    path::{Path, PathBuf},
    process::{Child, ChildStdin, Command, Stdio},
    sync::{mpsc, Mutex, OnceLock},
    thread,
    time::{Duration, Instant},
};
use tempfile::{NamedTempFile, TempDir};
pub type Res<T> = std::result::Result<T, String>;
pub fn err(e: impl std::fmt::Display) -> String {
    e.to_string()
}
pub fn s<'a>(v: &'a V, k: &str) -> &'a str {
    v[k].as_str().unwrap_or("")
}
pub fn on(v: &V, k: &str) -> bool {
    v[k].as_bool() == Some(true)
}
pub fn scratch() -> &'static Path {
    static TMP: OnceLock<TempDir> = OnceLock::new();
    TMP.get_or_init(|| {
        tempfile::Builder::new()
            .prefix("mdw_rs_")
            .tempdir()
            .expect("无法创建临时目录")
    })
    .path()
}
pub fn cleanup() {
    if let Ok(mut c) = MATH.lock() {
        c.take();
    }
    if let Ok(items) = fs::read_dir(scratch()) {
        for f in items.flatten() {
            if f.path().is_file() {
                let _ = fs::remove_file(f.path());
            }
        }
    }
    let _ = fs::remove_dir(scratch());
}
fn pandoc() -> Command {
    let exe = std::env::current_exe()
        .unwrap()
        .with_file_name("pandoc.exe");
    let mut c = Command::new(if exe.exists() {
        exe
    } else {
        PathBuf::from("pandoc.exe")
    });
    c.creation_flags(0x08000000).current_dir(scratch());
    c
}
pub fn run(c: &mut Command, text: String, secs: u64) -> Res<String> {
    let mut p = c
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .map_err(err)?;
    let mut stdin = p.stdin.take().unwrap();
    let stdout = p.stdout.take().unwrap();
    let stderr = p.stderr.take().unwrap();
    let input = thread::spawn(move || stdin.write_all(text.as_bytes()));
    fn collect(mut stream: impl Read) -> String {
        let mut buf = Vec::new();
        let _ = stream.read_to_end(&mut buf);
        String::from_utf8_lossy(&buf).into_owned()
    }
    let out = thread::spawn(move || collect(stdout));
    let msg = thread::spawn(move || collect(stderr));
    let t = Instant::now();
    let status = loop {
        if let Some(e) = p.try_wait().map_err(err)? {
            break e;
        }
        if t.elapsed() > Duration::from_secs(secs) {
            let _ = p.kill();
            let _ = p.wait();
            return Err("转换超时，已停止。请检查图片和输入内容。".into());
        }
        thread::sleep(Duration::from_millis(6));
    };
    let note = msg.join().map_err(|_| "日志读取失败")?;
    if !status.success()
        || note.contains("Could not fetch resource")
        || note.contains("Could not load image")
    {
        return Err(if note.is_empty() {
            format!("进程异常退出 {status}")
        } else {
            note.chars().take(1200).collect()
        });
    }
    input.join().map_err(|_| "输入写入失败")?.map_err(err)?;
    out.join().map_err(|_| "转换结果读取失败".into())
}
struct Math {
    p: Child,
    input: ChildStdin,
    rx: mpsc::Receiver<String>,
    time: Instant,
}
impl Drop for Math {
    fn drop(&mut self) {
        let _ = self.p.kill();
        let _ = self.p.wait();
    }
}
static MATH: Mutex<Option<Math>> = Mutex::new(None);
pub fn math(a: &V) -> Res<V> {
    let mut g = MATH.lock().map_err(err)?;
    if g.is_none() {
        let mut p = pandoc()
            .args(["lua", "-E", "-e", include_str!("math.lua")])
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .stderr(Stdio::null())
            .spawn()
            .map_err(err)?;
        let input = p.stdin.take().unwrap();
        let out = p.stdout.take().unwrap();
        let (tx, rx) = mpsc::channel();
        thread::spawn(move || {
            for line in BufReader::new(out)
                .lines()
                .map_while(std::result::Result::ok)
            {
                if tx.send(line).is_err() {
                    break;
                }
            }
        });
        *g = Some(Math {
            p,
            input,
            rx,
            time: Instant::now(),
        });
        thread::spawn(|| loop {
            thread::sleep(Duration::from_secs(10));
            let Ok(mut q) = MATH.lock() else { break };
            if q.as_ref().is_none_or(|x| x.time.elapsed().as_secs() >= 15) {
                q.take();
                break;
            }
        });
    }
    let m = g.as_mut().unwrap();
    m.time = Instant::now();
    if writeln!(m.input, "{}", a).is_ok() {
        if let Ok(line) = m.rx.recv_timeout(Duration::from_secs(2)) {
            let html: V = serde_json::from_str(&line).map_err(err)?;
            if html.as_str().is_some_and(|x| x.starts_with("<math ")) {
                return Ok(html);
            }
            return Err("公式尚未写完或语法不受支持".into());
        }
    }
    g.take();
    Err("公式预览超时，继续输入可重试".into())
}
fn docx(p: &Path) -> Res<()> {
    if !p
        .extension()
        .is_some_and(|x| x.eq_ignore_ascii_case("docx"))
    {
        return Err("请选择 .docx 文件".into());
    }
    Ok(())
}
fn stage(dst: &Path, overwrite: bool, make: impl FnOnce(&Path) -> Res<()>) -> Res<()> {
    docx(dst)?;
    let dir = dst.parent().ok_or("缺少输出目录")?;
    fs::create_dir_all(dir).map_err(err)?;
    let tmp = NamedTempFile::new_in(dir).map_err(err)?;
    make(tmp.path())?;
    if !zip::ZipArchive::new(fs::File::open(tmp.path()).map_err(err)?)
        .map_err(err)?
        .file_names()
        .any(|x| x == "word/document.xml")
    {
        return Err("生成的 Word 文档不完整".into());
    }
    if overwrite {
        tmp.persist(dst)
    } else {
        tmp.persist_noclobber(dst)
    }
    .map_err(|e| format!("无法写入，请检查文件是否已打开或已存在。{e}"))?;
    Ok(())
}
pub fn save_copy(src: &Path, dst: &Path, overwrite: bool) -> Res<V> {
    docx(src)?;
    stage(dst, overwrite, |tmp| {
        fs::copy(src, tmp).map(|_| ()).map_err(err)
    })?;
    Ok(json!(dst))
}
fn images(
    html: String,
    roots: &[PathBuf],
    mut archive: Option<zip::ZipArchive<fs::File>>,
) -> Res<String> {
    let re = Regex::new(r#"(<img [^>]*?src=")([^"]+)""#).unwrap();
    let mut missing = String::new();
    let res = re
        .replace_all(&html, |c: &regex::Captures| {
            let u = &c[2];
            if u.starts_with("data:image/") {
                return c[0].to_string();
            }
            let src = percent_encoding::percent_decode_str(u)
                .decode_utf8_lossy()
                .replace("&amp;", "&");
            if src.contains("://") || src.starts_with("//") || src.starts_with(r"\\") {
                return "<img src=\"\"".into();
            }
            let file = Path::new(&src);
            let ext = file
                .extension()
                .and_then(|x| x.to_str())
                .unwrap_or("")
                .to_lowercase();
            let mime = match ext.as_str() {
                "png" => "png",
                "jpg" | "jpeg" => "jpeg",
                "gif" => "gif",
                "bmp" => "bmp",
                "webp" => "webp",
                _ => return "<img src=\"\"".into(),
            };
            if let Some(doc) = archive.as_mut() {
                if let Some(name) = src
                    .strip_prefix("media/")
                    .filter(|s| !s.contains(['/', '\\']))
                {
                    if let Ok(mut part) = doc.by_name(&format!("word/media/{name}")) {
                        let mut bytes = Vec::new();
                        if part.size() <= 64 * 1024 * 1024 && part.read_to_end(&mut bytes).is_ok() {
                            return format!(
                                "{}data:image/{};base64,{}\"",
                                &c[1],
                                mime,
                                BASE64_STANDARD.encode(bytes)
                            );
                        }
                    }
                }
            } else {
                for root in roots {
                    let p = root.join(file);
                    if p.is_file() {
                        if let Ok(data) = fs::read(&p) {
                            return format!(
                                "{}data:image/{};base64,{}\"",
                                &c[1],
                                mime,
                                BASE64_STANDARD.encode(data)
                            );
                        }
                    }
                }
            }
            missing = src;
            "<img src=\"\"".to_string()
        })
        .into_owned();
    if !missing.is_empty() {
        return Err(format!("找不到图片 {missing}，请检查图片目录"));
    }
    Ok(res)
}

pub fn convert(a: &V) -> Res<V> {
    let mode = s(a, "mode");
    let cfg = &a["cfg"];
    let mut cmd = pandoc();
    let mut roots = vec![];
    for dir in [s(a, "folder"), s(cfg, "resource")] {
        if !dir.is_empty() {
            roots.push(PathBuf::from(dir))
        }
    }
    roots.push(scratch().to_path_buf());
    cmd.arg("--resource-path")
        .arg(std::env::join_paths(&roots).map_err(err)?);
    if mode == "read" {
        let src = Path::new(s(a, "src"));
        docx(src)?;
        cmd.arg(src)
            .args(["-f", "docx", "-t", "html", "--mathml", "--wrap=none"]);
        return Ok(json!(images(
            run(&mut cmd, String::new(), 60)?,
            &roots,
            Some(zip::ZipArchive::new(fs::File::open(src).map_err(err)?).map_err(err)?)
        )?));
    }
    let fmt = s(a, "format");
    let mut fmt = if fmt.is_empty() {
        "markdown".to_string()
    } else {
        fmt.to_string()
    };
    if !fmt
        .chars()
        .all(|x| x.is_ascii_alphanumeric() || "+_-".contains(x))
    {
        return Err("输入格式无效".into());
    }
    if fmt.starts_with("markdown") && !fmt.contains("lists_without_preceding_blankline") {
        fmt.push_str("+lists_without_preceding_blankline")
    }
    let lua = if on(a, "math") {
        if fmt.starts_with("markdown") {
            for flag in [
                "tex_math_single_backslash",
                "tex_math_dollars",
                "bracketed_spans",
            ] {
                if !fmt.contains(flag) {
                    fmt.push('+');
                    fmt.push_str(flag)
                }
            }
        }
        include_str!("eq.lua")
    } else {
        "function HorizontalRule() return {} end"
    };
    let mut filter = tempfile::Builder::new()
        .suffix(".lua")
        .tempfile_in(scratch())
        .map_err(err)?;
    filter.write_all(lua.as_bytes()).map_err(err)?;
    cmd.args(["-f", &fmt, "--lua-filter"]).arg(filter.path());
    if on(a, "toc") {
        cmd.arg("--toc");
    }
    for arg in s(a, "extra").split_whitespace() {
        let k = arg.split('=').next().unwrap_or("");
        if !matches!(
            k,
            "--number-sections"
                | "--shift-heading-level-by"
                | "--toc-depth"
                | "--highlight-style"
                | "--no-highlight"
                | "--wrap"
                | "--columns"
                | "--preserve-tabs"
                | "--tab-stop"
                | "--strip-comments"
                | "--fail-if-warnings"
                | "--dpi"
                | "--strip-empty-paragraphs"
                | "--number-offset"
                | "--top-level-division"
                | "--citeproc"
                | "--standalone"
                | "--verbose"
                | "--quiet"
                | "--metadata"
                | "--variable"
                | "--eol"
                | "--track-changes"
                | "--listings"
                | "--incremental"
                | "--section-divs"
                | "-N"
        ) {
            return Err(format!(
                "请检查附加参数 {arg}，使用 --参数=值，输出位置由程序管理"
            ));
        }
        cmd.arg(arg);
    }
    let text = s(a, "text").to_owned();
    if mode == "html" {
        cmd.args(["-t", "html5", "--mathml", "--wrap=none"]);
        return Ok(json!(images(run(&mut cmd, text, 90)?, &roots, None)?));
    }
    let custom = s(a, "template");
    if !custom.is_empty() {
        docx(Path::new(custom))?;
        cmd.arg("--reference-doc").arg(custom);
    }
    let input = tempfile::Builder::new()
        .suffix(".docx")
        .tempfile_in(scratch())
        .map_err(err)?;
    cmd.args(["-t", "docx", "--standalone", "-o"])
        .arg(input.path());
    run(&mut cmd, text, 120)?;
    let dst = if mode == "print" {
        scratch().join(format!("word{}.docx", unique()))
    } else {
        PathBuf::from(s(a, "dst"))
    };
    stage(&dst, on(a, "overwrite"), |tmp| {
        crate::word::layout(input.path(), tmp, cfg, custom.is_empty())
    })?;
    Ok(json!(dst))
}
fn unique() -> usize {
    use std::sync::atomic::{AtomicUsize, Ordering};
    static ID: AtomicUsize = AtomicUsize::new(1);
    ID.fetch_add(1, Ordering::Relaxed)
}
pub fn pdf(a: &V) -> Res<V> {
    let src = Path::new(s(a, "src"));
    docx(src)?;
    let dst = scratch().join(format!("preview{}.pdf", unique()));
    let mut c = Command::new("powershell.exe");
    c.creation_flags(0x08000000)
        .env("MDW_IN", src)
        .env("MDW_OUT", &dst)
        .args([
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            include_str!("print.ps1"),
        ]);
    run(&mut c, String::new(), 90)
        .map_err(|e| format!("Word 实际分页失败，请确认已安装 Microsoft Word。{e}"))?;
    Ok(json!(BASE64_STANDARD.encode(fs::read(dst).map_err(err)?)))
}
