#![windows_subsystem = "windows"]
use sha2::{Digest, Sha256};
use std::{
    env,
    fs::{self, File},
    io::{self, Read},
    path::Path,
    process::Command,
};
use tempfile::NamedTempFile;
type Result<T> = std::result::Result<T, Box<dyn std::error::Error>>;
fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|b| format!("{b:02x}")).collect()
}
fn hash(p: &Path) -> Result<String> {
    let mut f = File::open(p)?;
    let mut h = Sha256::new();
    let mut block = [0; 65536];
    loop {
        let n = f.read(&mut block)?;
        if n == 0 {
            break;
        }
        h.update(&block[..n]);
    }
    Ok(hex(&h.finalize()))
}
fn launch() -> Result<i32> {
    let exe = env::current_exe()?;
    let mut zip = zip::ZipArchive::new(File::open(&exe)?)?;
    let mut raw = String::new();
    zip.by_name("hashes.json")?.read_to_string(&mut raw)?;
    let key = hex(&Sha256::digest(raw.as_bytes()));
    let manifest: serde_json::Value = serde_json::from_str(&raw)?;
    let dir = env::temp_dir().join("MDWordRust").join(&key[..20]);
    fs::create_dir_all(&dir)?;
    let runner = dir.join("mdword-rust.exe");
    for name in [
        "mdword-rust.exe",
        "WebView2Loader.dll",
        "pandoc.exe",
        "COPYING.rtf",
        "COPYRIGHT.txt",
        "LICENSE",
    ] {
        let dst = dir.join(name);
        let expect = manifest[name].as_str().ok_or("缺少校验值")?;
        if dst.is_file() && hash(&dst).is_ok_and(|s| s == expect) {
            continue;
        }
        let mut item = zip.by_name(name)?;
        let mut tmp = NamedTempFile::new_in(&dir)?;
        io::copy(&mut item, &mut tmp)?;
        if hash(tmp.path())? != expect {
            return Err(format!("文件损坏 {name}").into());
        }
        if let Err(e) = tmp.persist(&dst) {
            if hash(&dst)? != expect {
                return Err(e.into());
            }
        }
    }
    let mut app = Command::new(runner);
    if env::args_os().any(|s| s == "--verify") {
        let report = tempfile::tempdir()?;
        let status = app
            .env("MDWORD_TEST_OUT", report.path())
            .arg("--verify")
            .status()
            .map_err(|e| format!("启动 {:?} {e}", dir))?;
        if !status.success() || !report.path().join("verify.json").exists() {
            return Err(format!(
                "子程序 {:?} 返回 {:?}，报告不存在或启动失败",
                dir,
                status.code()
            )
            .into());
        }
        for name in ["verify.json", "validation.docx"] {
            fs::copy(report.path().join(name), exe.with_file_name(name))
                .map_err(|e| format!("复制 {name} {e}"))?;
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
                    .set_title("MDWord Rust 试用版")
                    .set_description(format!(
                        "启动失败，请检查文件是否完整以及磁盘剩余空间。\n{e}"
                    ))
                    .show();
            }
            std::process::exit(1)
        }
    }
}
