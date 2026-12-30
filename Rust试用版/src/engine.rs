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
static TMP: OnceLock<TempDir> = OnceLock::new();
pub fn scratch() -> &'static Path {
    TMP.get_or_init(|| {
        tempfile::Builder::new()
            .prefix("mdw_rs_")
            .tempdir_in(crate::runtime::root().join("temp"))
            .expect("无法创建临时目录")
    })
    .path()
}
pub fn cleanup() {
    if let Ok(mut c) = MATH.lock() {
        c.take();
    }
    if TMP.get().is_none() {
        return;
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
fn pandoc() -> Res<Command> {
    let mut c = Command::new(crate::runtime::pandoc()?);
    c.creation_flags(0x08000000).current_dir(scratch());
    Ok(c)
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
    if !status.success() {
        return Err(if note.is_empty() {
            format!("进程异常退出 {status}")
        } else {
            note.chars().take(1500).collect()
        });
    }
    static WARNING: OnceLock<Regex> = OnceLock::new();
    if !note.is_empty()&&WARNING.get_or_init(||Regex::new(r"(?i)could not (?:fetch|load|convert|read|determine image)|replacing image|couldn't find image|image.*not found|cannot convert").unwrap()).is_match(&note){
        return Err(format!("图片或公式转换不完整，保留原文件。\n{}",note.chars().take(1500).collect::<String>()));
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
        let mut p = pandoc()?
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
    let batch = a.get("equations").and_then(V::as_array);
    let timeout = Duration::from_secs(if batch.is_some() { 8 } else { 2 });
    if writeln!(m.input, "{}", a).is_ok() {
        if let Ok(line) = m.rx.recv_timeout(timeout) {
            let html: V = serde_json::from_str(&line).map_err(err)?;
            if let Some(items) = batch {
                if html.as_array().is_some_and(|values| {
                    values.len() == items.len() && values.iter().all(V::is_string)
                }) {
                    return Ok(html);
                }
                return Err("无法生成 Word 公式".into());
            }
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
// Read only the local parts used for style detection. Never extract the
// archive, execute macros or follow any external document relationships.
pub fn word_layout(p: &Path) -> Res<V> {
    docx(p)?;
    let file = fs::File::open(p).map_err(|e| format!("无法打开 Word 文档：{e}"))?;
    let mut archive = zip::ZipArchive::new(file)
        .map_err(|_| "无法读取此文档，请选择未加密的 .docx 文件")?;
    let mut parts = json!({});
    for (key, name, mib) in [
        ("document", "word/document.xml", 16),
        ("styles", "word/styles.xml", 4),
        ("theme", "word/theme/theme1.xml", 1),
    ] {
        if archive.index_for_name(name).is_none() {
            if key == "document" {
                return Err("文档缺少 Word 正文，请检查文件是否完整".into());
            }
            continue;
        }
        let part = archive.by_name(name).map_err(err)?;
        let limit = mib * 1024 * 1024;
        let mut xml = String::new();
        part.take(limit + 1).read_to_string(&mut xml)
            .map_err(|_| "无法读取 Word 排版数据，请将文档重新另存为 .docx")?;
        if xml.len() as u64 > limit {
            return Err("文档内容过大，请用包含正文和各级标题的节选导入".into());
        }
        if xml.contains("<!DOCTYPE") {
            return Err("不支持包含 DTD 的 Word 文档".into());
        }
        parts[key] = V::String(xml);
    }
    Ok(parts)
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
            if u.to_ascii_lowercase().starts_with("https://")
                || u.to_ascii_lowercase().starts_with("http://")
            {
                return c[0].to_owned();
            }
            let raw = if Path::new(u).is_absolute() {
                u
            } else {
                u.split(['#', '?']).next().unwrap_or(u)
            };
            let src = percent_encoding::percent_decode_str(raw)
                .decode_utf8_lossy()
                .replace("&amp;", "&");
            if src.contains("://") || src.starts_with("//") || src.starts_with(r"\\") {
                missing = "请先将网络图片保存为本地文件".to_owned();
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
                _ => {
                    missing =
                        format!("快速预览不支持此图片类型，请改用 PNG 或直接导出 Word：{src}");
                    return "<img src=\"\"".into();
                }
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
            missing = format!("找不到图片 {src}，请检查图片目录");
            "<img src=\"\"".to_string()
        })
        .into_owned();
    if !missing.is_empty() {
        return Err(missing);
    }
    Ok(res)
}

pub fn image_paths(a: &V) -> Res<V> {
    let root = Path::new(s(a, "folder"));
    let mut resolved = serde_json::Map::new();
    for item in a["names"].as_array().ok_or("缺少图片名称")? {
        let Some(name) = item.as_str() else { continue };
        let path = root.join(
            percent_encoding::percent_decode_str(name)
                .decode_utf8_lossy()
                .as_ref(),
        );
        if path.is_file() {
            resolved.insert(
                name.into(),
                json!(path.to_string_lossy().replace('\\', "/")),
            );
        }
    }
    Ok(V::Object(resolved))
}
// Only the advanced-options field supplies these arguments. Never parse
// document contents as options or pass arguments through a shell. As in
// conversion_io.safe_extra, the converter owns the output file and format.
fn extra_args(input: &str) -> Res<Vec<String>> {
    let mut args = vec![];
    let mut token = String::new();
    let mut quote = None;
    for ch in input.chars() {
        if Some(ch) == quote {
            quote = None
        } else if quote.is_none() && matches!(ch, '\'' | '"') {
            quote = Some(ch)
        } else if quote.is_none() && ch.is_whitespace() {
            if !token.is_empty() {
                args.push(std::mem::take(&mut token))
            }
        } else {
            token.push(ch)
        }
    }
    if quote.is_some() {
        return Err("附加参数的引号不完整".into());
    }
    if !token.is_empty() {
        args.push(token)
    }
    for arg in &args {
        let key = arg.split('=').next().unwrap_or_default();
        // Pandoc also accepts clustered short flags such as -soFILE.
        let short = arg
            .strip_prefix('-')
            .unwrap_or_default()
            .trim_start_matches(['s', 'N', 'i', 'p', 'q']);
        if arg == "--"
            || short.starts_with(['o', 't', 'd'])
            || matches!(
                key,
                "--output" | "--to" | "--write" | "--defaults" | "--extract-media"
            )
        {
            return Err(format!("输出文件和类型由软件管理，请移除参数 {arg}"));
        }
    }
    Ok(args)
}

#[cfg(test)]
mod tests {
    use super::extra_args;
    #[test]
    fn advanced_options_support_paths_and_metadata() {
        assert_eq!(
            extra_args(
                r#"--metadata "title=测试 123" --css="D:\my docs\print.css" -N --toc-depth=3"#
            )
            .unwrap(),
            [
                "--metadata",
                "title=测试 123",
                r"--css=D:\my docs\print.css",
                "-N",
                "--toc-depth=3"
            ]
        );
        assert!(extra_args(r#"--metadata "missing quote"#).is_err());
    }
    #[test]
    fn output_and_defaults_remain_managed() {
        for bad in [
            "--",
            "--output=a.docx",
            "-oa.docx",
            "-sofile",
            "--defaults config.yaml",
            "-dfile",
            "--to html",
            "--write=docx",
            "-tplain",
            "--extract-media=dir",
        ] {
            assert!(extra_args(bad).is_err(), "{bad}");
        }
    }
}
pub fn convert(a: &V) -> Res<V> {
    let mode = s(a, "mode");
    let cfg = &a["cfg"];
    let mut cmd = pandoc()?;
    let mut roots = vec![];
    let extra = extra_args(s(a, "extra"))?;
    for (i, arg) in extra.iter().enumerate() {
        let list = if arg == "--resource-path" {
            Some(extra.get(i + 1).ok_or("缺少资源路径")?.as_str())
        } else {
            arg.strip_prefix("--resource-path=")
        };
        if let Some(list) = list {
            roots.extend(std::env::split_paths(list))
        }
    }
    if roots.is_empty() {
        for dir in [s(a, "folder"), s(cfg, "resource")] {
            if !dir.is_empty() {
                roots.push(PathBuf::from(dir))
            }
        }
        roots.push(scratch().to_path_buf());
        cmd.arg("--resource-path")
            .arg(std::env::join_paths(&roots).map_err(err)?);
    }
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
    if fmt.split(['+', '-']).next() == Some("markdown")
        && !fmt.contains("lists_without_preceding_blankline")
    {
        fmt.push_str("+lists_without_preceding_blankline")
    }
    let lua = if on(a, "math") {
        for flag in ["tex_math_single_backslash", "tex_math_dollars"] {
            if !fmt.contains(flag) {
                fmt.push('+');
                fmt.push_str(flag)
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
    if on(a, "superscriptCitations") {
        // The Word fragment uses the actual target column, not the preview page.
        let margins: f64 = ["left", "right", "gutter"]
            .iter()
            .filter_map(|key| cfg[*key].as_f64())
            .sum();
        let width = a["fragment"]["widthTwips"]
            .as_i64()
            .map_or((21. - margins) * 72. / 2.54, |twips| twips as f64 / 20.);
        let font = cfg["cell"].as_f64().unwrap_or(10.5);
        let padding = if s(cfg, "table") == "三线表" { 6 } else { 15 };
        writeln!(
            filter,
            "\nlocal page_pt, cell_pt, pad_pt = {width}, {font}, {padding}\n{}",
            include_str!("citations.lua")
        )
        .map_err(err)?;
    }
    cmd.args(["-f", &fmt, "--lua-filter"]).arg(filter.path());
    if on(a, "toc") {
        cmd.arg("--toc");
    }
    let has_reference = extra
        .iter()
        .any(|x| x == "--reference-doc" || x.starts_with("--reference-doc="));
    cmd.args(extra);
    let text = s(a, "text").to_owned();
    if mode == "html" {
        cmd.args(["-t", "html5", "--standalone", "--mathml", "--wrap=none"]);
        let html = run(&mut cmd, text, 120)?;
        let fragment = html
            .split_once("<body>")
            .and_then(|(_, body)| body.rsplit_once("</body>"))
            .map(|(v, _)| v)
            .unwrap_or(&html);
        return Ok(json!(images(fragment.to_string(), &roots, None)?));
    }
    let custom = s(a, "template");
    if !custom.is_empty() {
        docx(Path::new(custom))?;
        if !Path::new(custom).is_file() {
            return Err(format!("参考样式文档不存在：{custom}"));
        }
        cmd.arg("--reference-doc").arg(custom);
    }
    let input = tempfile::Builder::new()
        .suffix(".docx")
        .tempfile_in(scratch())
        .map_err(err)?;
    cmd.args(["-t", "docx", "--standalone", "-o"])
        .arg(input.path());
    run(&mut cmd, text, 120)?;
    let dst = PathBuf::from(s(a, "dst"));
    let target = (mode == "word-fragment").then_some(&a["fragment"]);
    let mut inline = false;
    stage(&dst, on(a, "overwrite"), |tmp| {
        inline = crate::word::layout(
            input.path(),
            tmp,
            cfg,
            custom.is_empty() && !has_reference,
            target,
        )?;
        Ok(())
    })?;
    Ok(if target.is_some() {
        json!(inline)
    } else {
        json!(dst)
    })
}
