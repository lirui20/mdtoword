#![windows_subsystem = "windows"]
#[path = "../assets.rs"]
mod assets;
use assets::{hex, install, valid_digest, Result};
use sha2::{Digest, Sha256};
use std::{
    env,
    fs::{self, File},
    io::Read,
    process::Command,
};

fn launch() -> Result<i32> {
    let exe = env::current_exe()?;
    let mut zip = zip::ZipArchive::new(File::open(&exe)?)?;
    let mut raw = String::new();
    zip.by_name("hashes.json")?.read_to_string(&mut raw)?;
    let key = hex(&Sha256::digest(raw.as_bytes()));
    let manifest: serde_json::Value = serde_json::from_str(&raw)?;
    let data = exe.with_file_name("MDWordRust-Data");
    let tmp = data.join("temp");
    fs::create_dir_all(&tmp)
        .map_err(|e| format!("请把 EXE 放到可写文件夹。无法创建 {}。{e}", tmp.display()))?;
    let dir = data.join("runtime").join(&key[..20]);
    for name in [
        "mdword-rust.exe",
        "WebView2Loader.dll",
        "COPYING.rtf",
        "COPYRIGHT.txt",
        "LICENSE",
    ] {
        let expected = valid_digest(manifest[name].as_str().ok_or("缺少组件校验值")?)?;
        install(&mut zip, &dir, name, expected)?;
    }
    let pandoc = valid_digest(
        manifest["pandoc.exe"]
            .as_str()
            .ok_or("缺少 Pandoc 校验值")?,
    )?;
    let mut app = Command::new(dir.join("mdword-rust.exe"));
    app.env("MDWORD_PACKAGE", &exe)
        .env("MDWORD_PANDOC_HASH", pandoc)
        .env("TMP", &tmp)
        .env("TEMP", &tmp)
        .env("TMPDIR", &tmp)
        .env("WEBVIEW2_USER_DATA_FOLDER", data.join("WebView2"));
    if env::args_os().any(|s| s == "--verify") {
        let report = tempfile::tempdir_in(&tmp)?;
        let status = app
            .env("MDWORD_TEST_OUT", report.path())
            .arg("--verify")
            .status()?;
        if !status.success() || !report.path().join("verify.json").exists() {
            return Err(format!("程序返回 {:?}，报告不存在或启动失败", status.code()).into());
        }
        for name in ["verify.json", "validation.docx"] {
            fs::copy(report.path().join(name), exe.with_file_name(name))?;
        }
        return Ok(status.code().unwrap_or(1));
    }
    app.spawn()?;
    Ok(0)
}
fn main() {
    match launch() {
        Ok(n) => std::process::exit(n),
        Err(e) => {
            if env::args_os().any(|s| s == "--verify") {
                if let Ok(p) = env::current_exe() {
                    let _ = fs::write(p.with_file_name("error.log"), e.to_string());
                }
            } else {
                rfd::MessageDialog::new()
                    .set_title("Markdown → Word 批量转换器")
                    .set_description(format!(
                        "启动失败，请检查文件、目录写入权限和磁盘空间。\n{e}"
                    ))
                    .show();
            }
            std::process::exit(1)
        }
    }
}
