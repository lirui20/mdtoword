#![windows_subsystem = "windows"]
mod assets;
mod runtime;

mod engine;
mod word;
use engine::*;
use serde_json::{json, Value as V};
use std::{
    collections::HashSet,
    fs,
    os::windows::process::CommandExt,
    path::{Path, PathBuf},
    process::Command,
};
use tauri::Manager;
fn check_mode() -> bool {
    std::env::args().any(|v| v == "--verify")
}
fn md(file: &Path) -> bool {
    matches!(
        file.extension()
            .and_then(|x| x.to_str())
            .unwrap_or("")
            .to_lowercase()
            .as_str(),
        "md" | "markdown" | "mdown" | "mkd" | "mkdn" | "mdwn" | "mdtxt" | "mdtext" | "txt"
    )
}
fn pick(a: &V) -> Res<V> {
    let d = rfd::FileDialog::new();
    match s(a, "kind") {
        "folder" => Ok(json!(d.pick_folder())),
        "image" => Ok(json!(d
            .add_filter("图片", &["png", "jpg", "jpeg", "gif", "bmp", "webp"])
            .pick_file())),
        "word" => Ok(json!(d.add_filter("Word", &["docx"]).pick_file())),
        "save" => {
            let Some(mut p) = d
                .add_filter("Word", &["docx"])
                .set_file_name(s(a, "name"))
                .save_file()
            else {
                return Ok(V::Null);
            };
            if !p
                .extension()
                .is_some_and(|s| s.eq_ignore_ascii_case("docx"))
            {
                p.as_mut_os_string().push(".docx");
                // The save dialog did not check this amended path.
                if p.exists()
                    && rfd::MessageDialog::new()
                        .set_title("确认覆盖")
                        .set_description(format!("{} 已存在。要替换该文件吗？", p.display()))
                        .set_buttons(rfd::MessageButtons::YesNo)
                        .show()
                        != rfd::MessageDialogResult::Yes
                {
                    return Ok(V::Null);
                }
            }
            Ok(json!(p))
        }
        _ => Ok(json!(d
            .add_filter(
                "Markdown",
                &["md", "markdown", "mdown", "mkd", "mkdn", "mdwn", "mdtxt", "mdtext", "txt"]
            )
            .pick_files()
            .unwrap_or_default())),
    }
}
fn files(a: &V) -> Res<V> {
    let mut items = vec![];
    for item in a["paths"].as_array().ok_or("请选择文件")? {
        let base = Path::new(item.as_str().ok_or("路径无效")?);
        let depth = if on(a, "recursive") { usize::MAX } else { 1 };
        for e in walkdir::WalkDir::new(base)
            .max_depth(depth)
            .sort_by_file_name()
        {
            let entry = e.map_err(err)?;
            let p = entry.path();
            if entry.file_type().is_file() && md(p) {
                items.push(json!({"src":p,"rel":p.parent().and_then(|x|x.strip_prefix(base).ok()).unwrap_or(Path::new("")),"folder":p.parent(),"name":p.file_name().unwrap().to_string_lossy()}));
            }
        }
    }
    Ok(json!(items))
}
fn plan(a: &V) -> Res<V> {
    let mut natural = Vec::new();
    let mut reserved = HashSet::new();
    let mut out = Vec::new();
    for file in a["items"].as_array().ok_or("缺少输入")? {
        let src = Path::new(s(file, "src"));
        let mut root = if on(a, "same") {
            src.parent().ok_or("路径无效")?.to_path_buf()
        } else {
            PathBuf::from(s(a, "dir"))
        };
        if !on(a, "same") && on(a, "tree") {
            let rel = Path::new(s(file, "rel"));
            if !rel
                .components()
                .all(|x| matches!(x, std::path::Component::Normal(_)))
            {
                return Err("无效的相对路径".into());
            }
            root.push(rel);
        }
        if !root.is_absolute() {
            return Err("请选择输出目录".into());
        }
        let stem = src.file_stem().ok_or("无效文件名")?.to_string_lossy();
        let dst = root.join(format!("{stem}.docx"));
        reserved.insert(dst.to_string_lossy().to_lowercase());
        natural.push(dst);
    }
    let mut used = HashSet::new();
    for mut dst in natural {
        let renamed = !used.insert(dst.to_string_lossy().to_lowercase());
        if renamed {
            let stem = dst
                .file_stem()
                .ok_or("无效文件名")?
                .to_string_lossy()
                .to_string();
            for i in 2usize.. {
                dst.set_file_name(format!("{stem} ({i}).docx"));
                let key = dst.to_string_lossy().to_lowercase();
                if !reserved.contains(&key) && !dst.exists() && used.insert(key) {
                    break;
                }
            }
        }
        let overwrite = on(a, "overwrite") && !renamed;
        out.push(json!({"dst":dst,"overwrite":overwrite,"renamed":renamed,"skip":dst.exists()&&!overwrite}));
    }
    Ok(json!(out))
}
fn rich_data(html: &str) -> Res<Vec<u8>> {
    if html.is_empty() {
        return Ok(vec![]);
    }
    let begin = if html.contains("msEquation 12") {
        r#"<html xmlns:m="http://schemas.microsoft.com/office/2004/12/omml" lang="zh-CN"><head><meta charset="utf-8"></head><body><!--StartFragment-->"#
    } else {
        r#"<html lang="zh-CN"><head><meta charset="utf-8"></head><body><!--StartFragment-->"#
    };
    let end = "<!--EndFragment--></body></html>";
    let header = |i: usize, j: usize, x: usize, y: usize| {
        format!("Version:0.9\r\nStartHTML:{i:010}\r\nEndHTML:{j:010}\r\nStartFragment:{x:010}\r\nEndFragment:{y:010}\r\n")
    };
    let i = header(0, 0, 0, 0).len();
    let x = i + begin.len();
    let y = x + html.len();
    let data = format!("{}{begin}{html}{end}\0", header(i, y + end.len(), x, y)).into_bytes();
    if &data[x..y] != html.as_bytes() {
        return Err("剪贴板偏移量错误".into());
    }
    Ok(data)
}
fn copy(a: &V) -> Res<V> {
    let text = s(a, "text");
    let data = rich_data(s(a, "html"))?;
    if check_mode() {
        return Ok(json!(data.len()));
    }
    use clipboard_win::{options::NoClear, raw, Clipboard};
    let _guard = Clipboard::new_attempts(30).map_err(err)?;
    if data.is_empty() {
        raw::set_string(text).map_err(err)?;
    } else {
        let id = raw::register_format("HTML Format")
            .ok_or("无法注册富文本")?
            .get();
        raw::set(id, &data).map_err(err)?;
        raw::set_string_with(text, NoClear).map_err(err)?;
    }
    Ok(json!(true))
}
fn layout_file(a: &V) -> Res<V> {
    let dialog = rfd::FileDialog::new().add_filter("排版模板", &["json"]);
    if let Some(data) = a.get("data") {
        let Some(path) = dialog.set_file_name("排版模板.json").save_file() else {
            return Ok(V::Null);
        };
        if !path.extension().is_some_and(|s| s.eq_ignore_ascii_case("json")) {
            return Err("请选择 .json 格式的模板文件".into());
        }
        let json = serde_json::to_vec_pretty(data).map_err(err)?;
        let mut out = tempfile::NamedTempFile::new_in(path.parent().ok_or("无效目录")?).map_err(err)?;
        std::io::Write::write_all(&mut out, &json).map_err(err)?;
        out.persist(path).map_err(err)?;
        Ok(V::Bool(true))
    } else {
        let Some(path) = dialog.pick_file() else {
            return Ok(V::Null);
        };
        if fs::metadata(&path).map_err(err)?.len() > 131072 {
            return Err("模板文件过大，请选择本软件导出的 JSON 模板".into());
        }
        let data = fs::read_to_string(path).map_err(err)?;
        serde_json::from_str(data.trim_start_matches('\u{feff}')).map_err(|_| "无法解析排版模板".into())
    }
}
fn handle(op: &str, a: V) -> Res<V> {
    let p = Path::new(s(&a, "src"));
    match op {
        "convert" => convert(&a),
        "math" => math(&a),
        "pdf" => pdf(&a),
        "copy" => copy(&a),
        "paste" => clipboard_win::get_clipboard_string()
            .map(|x| json!(x))
            .map_err(err),
        "savecopy" => save_copy(p, Path::new(s(&a, "dst")), true),
        "pick" => pick(&a),
        "layout_file" => layout_file(&a),
        "files" => files(&a),
        "plan" => plan(&a),
        "read" if md(p) => fs::read_to_string(p)
            .map(|v| json!(v.trim_start_matches('\u{feff}')))
            .map_err(err),
        "open" if p.is_dir() => {
            Command::new("explorer.exe")
                .arg(p.canonicalize().map_err(err)?)
                .creation_flags(0x08000000)
                .spawn()
                .map_err(err)?;
            Ok(V::Null)
        }
        "stamp" if !p.as_os_str().is_empty() => {
            let meta = fs::metadata(p).map_err(err)?;
            Ok(json!(format!(
                "{}:{:?}",
                meta.len(),
                meta.modified().map_err(err)?
            )))
        }
        "image_paths" => image_paths(&a),
        "init" => {
            if check_mode() {
                Ok(json!({"verify":true,"dir":scratch(),"cases":qa_cases()?}))
            } else {
                Ok(json!({"verify":false}))
            }
        }
        "fixture" if check_mode() => fixture(&a),
        _ => Err("未知请求".into()),
    }
}
fn test_dir() -> PathBuf {
    std::env::var_os("MDWORD_TEST_OUT")
        .map(PathBuf::from)
        .unwrap_or_else(|| {
            std::env::current_exe()
                .unwrap()
                .parent()
                .unwrap()
                .to_owned()
        })
}
fn qa_cases() -> Res<V> {
    let file = test_dir().join("cases.json");
    if !file.is_file() {
        return Ok(json!([]));
    }
    serde_json::from_str(&fs::read_to_string(file).map_err(err)?).map_err(err)
}
fn fixture(a: &V) -> Res<V> {
    if let Some(idx) = a["caseIndex"].as_u64() {
        let dir = test_dir().join("parity");
        fs::create_dir_all(&dir).map_err(err)?;
        let src = Path::new(s(a, "exported"));
        if !src.starts_with(scratch()) || src.parent() != Some(scratch()) {
            return Err("样本路径无效".into());
        }
        fs::copy(src, dir.join(format!("{idx}.docx"))).map_err(err)?;
        fs::write(dir.join(format!("{idx}.bin")), rich_data(s(a, "html"))?).map_err(err)?;
        fs::write(dir.join(format!("{idx}.html")), s(a, "page")).map_err(err)?;
        fs::write(dir.join(format!("{idx}.md")), s(a, "prepared")).map_err(err)?;
        return Ok(V::Null);
    }
    let base = scratch();
    if let Some(p) = a["exported"].as_str() {
        let to = test_dir().join("validation.docx");
        fs::copy(p, to).map_err(err)?;
        return Ok(V::Null);
    }
    for dir in ["A", "B"] {
        fs::create_dir_all(base.join(dir)).map_err(err)?;
        fs::write(base.join(dir).join("同名.md"), s(a, "text")).map_err(err)?;
    }
    use base64::prelude::*;
    let pixel=BASE64_STANDARD.decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=").map_err(err)?;
    fs::write(base.join("A").join("同名 图.png"), pixel).map_err(err)?;
    fs::write(
        base.join("B").join("同名 图.png"),
        include_bytes!("../ui/logo.png"),
    )
    .map_err(err)?;
    fs::write(base.join("样图.png"), include_bytes!("../ui/logo.png")).map_err(err)?;
    Ok(json!(base))
}
#[tauri::command]
async fn api(op: String, a: V) -> Res<V> {
    tauri::async_runtime::spawn_blocking(move || handle(&op, a))
        .await
        .map_err(err)?
}
#[tauri::command]
fn ready(app: tauri::AppHandle, report: String) {
    let w = app.get_webview_window("main").unwrap();
    if report.is_empty() {
        if check_mode() {
            let _ = w.set_position(tauri::LogicalPosition::new(-5000., -5000.));
        }
        let _ = w.show();
        runtime::trace("interactive");
    } else if check_mode() {
        let dir = test_dir();
        let _ = fs::write(dir.join("verify.json"), report);
        app.exit(0)
    }
}
fn main() {
    if let Err(e) = runtime::init() {
        rfd::MessageDialog::new()
            .set_title("Markdown → Word 批量转换器")
            .set_description(format!("无法创建便携数据目录，请检查写入权限。{e}"))
            .show();
        return;
    }
    let built = tauri::Builder::default()
        .setup(|app| {
            runtime::trace("webview-start");
            tauri::WebviewWindowBuilder::from_config(app, &app.config().app.windows[0])?
                .data_directory(runtime::root().join("WebView2"))
                .build()?;
            runtime::trace("webview-created");
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![api, ready])
        .build(tauri::generate_context!());
    let app = match built {
        Ok(app) => app,
        Err(error) => {
            rfd::MessageDialog::new()
                .set_title("Markdown → Word 批量转换器 启动失败")
                .set_description(format!("无法启动窗口。请确认系统已安装 Microsoft Edge WebView2 运行时，并检查程序目录的写入权限。\n{error}"))
                .show();
            return;
        }
    };
    app.run(|_, e| {
        if matches!(e, tauri::RunEvent::Exit) {
            // Complete an in-flight extraction if the first window closes
            // immediately. This avoids leaving a partial cache file.
            if std::env::var_os("MDWORD_PACKAGE").is_some() {
                let _ = runtime::pandoc();
            }
            cleanup()
        }
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn collisions_and_skip() {
        let t = tempfile::tempdir().unwrap();
        let files =
            json!({"items":[{"src":"AA.md"},{"src":"aa.MD"},{"src":"AA.txt"}],"dir":t.path()});
        let a = plan(&files).unwrap();
        for i in 0..3 {
            assert_eq!(a[i]["skip"], false);
            fs::write(s(&a[i], "dst"), "old").unwrap();
        }
        let b = plan(&files).unwrap();
        for i in 0..3 {
            assert_eq!(b[i]["skip"], i == 0);
            if i > 0 {
                assert_ne!(a[i]["dst"], b[i]["dst"]);
            }
        }
    }
    #[test]
    fn preserve_natural_names_and_existing_files() {
        let t = tempfile::tempdir().unwrap();
        fs::write(t.path().join("A (3).docx"), b"old").unwrap();
        let a=plan(&json!({"items":[{"src":"A.md"},{"src":"a.MD"},{"src":"A (2).md"},{"src":"A.txt"}],"dir":t.path(),"overwrite":true})).unwrap();
        for (i, expected) in ["A.docx", "a (4).docx", "A (2).docx", "A (5).docx"]
            .iter()
            .enumerate()
        {
            assert_eq!(Path::new(s(&a[i], "dst")), t.path().join(expected));
            assert_eq!(a[i]["overwrite"], i % 2 == 0);
        }
    }
    #[test]
    fn offsets_include_math_namespace() {
        let fragment = "表2　复制<!--[if gte msEquation 12]><m:oMath>γ</m:oMath><![endif]-->";
        let data = rich_data(fragment).unwrap();
        let label = String::from_utf8(data.clone()).unwrap();
        let offsets: Vec<usize> = label
            .lines()
            .skip(1)
            .take(4)
            .map(|l| l.split_once(':').unwrap().1.parse().unwrap())
            .collect();
        assert!(label[offsets[0]..offsets[2]].contains("xmlns:m="));
        assert_eq!(&data[offsets[2]..offsets[3]], fragment.as_bytes());
        assert_eq!(offsets[1] + 1, data.len());
    }
    #[test]
    fn reject_parent() {
        let t = tempfile::tempdir().unwrap();
        assert!(plan(
            &json!({"items":[{"src":"sample.md","rel":".."}],"tree":true,"dir":t.path()})
        )
        .is_err());
    }
    #[test]
    fn bad_docx_preserves_target() {
        let t = tempfile::tempdir().unwrap();
        let src = t.path().join("bad.docx");
        let dst = t.path().join("keep.docx");
        fs::write(&src, "bad zip").unwrap();
        fs::write(&dst, "old").unwrap();
        assert!(save_copy(&src, &dst, true).is_err());
        assert_eq!(fs::read(&dst).unwrap(), b"old");
    }
    #[test]
    fn timeout_returns() {
        let mut cmd = Command::new("powershell.exe");
        cmd.args(["-NoProfile", "-NonInteractive", "-Command", "Start-Sleep 5"])
            .creation_flags(0x08000000);
        let start = std::time::Instant::now();
        assert!(run(&mut cmd, String::new(), 1)
            .unwrap_err()
            .contains("超时"));
        assert!(start.elapsed().as_secs() < 4);
    }
    #[test]
    fn markdown_input_only() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("demo.md");
        fs::write(&path, "# Hello").unwrap();
        let r = files(&json!({"paths":[dir.path()]})).unwrap();
        assert_eq!(r.as_array().unwrap().len(), 1);
        assert_eq!(handle("read", json!({"src":path})).unwrap(), "# Hello");
        assert!(handle("read", json!({"src":dir.path().join("other.exe")})).is_err());
    }
}
