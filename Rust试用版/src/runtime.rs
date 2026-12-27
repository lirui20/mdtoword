//! Portable directories and parallel initialization. Called before Tauri,
//! so the WebView, conversion tools and the main process use the same root.
use crate::{
    assets,
    engine::{err, Res},
};
use std::{
    env, fs,
    path::{Path, PathBuf},
    sync::OnceLock,
    time::Instant,
};
static ROOT: OnceLock<PathBuf> = OnceLock::new();
static PANDOC: OnceLock<Res<PathBuf>> = OnceLock::new();
static START: OnceLock<Instant> = OnceLock::new();

pub fn root() -> &'static Path {
    ROOT.get().expect("portable data directory")
}
pub fn trace(stage: &str) {
    if env::var_os("MDWORD_MEASURE_STARTUP").is_none() {
        return;
    }
    use std::io::Write;
    if let Ok(mut f) = fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(root().join("startup.log"))
    {
        let _ = writeln!(
            f,
            "{} {} {}",
            std::process::id(),
            stage,
            START.get().unwrap().elapsed().as_millis()
        );
    }
}
fn load_pandoc() -> assets::Result<PathBuf> {
    let Some(package) = env::var_os("MDWORD_PACKAGE") else {
        let path = env::current_exe()?.with_file_name("pandoc.exe");
        return Ok(if path.is_file() {
            path
        } else {
            PathBuf::from("pandoc.exe")
        });
    };
    let hash = env::var("MDWORD_PANDOC_HASH")?;
    let hash = assets::valid_digest(&hash)?;
    let dir = root().join("pandoc").join(&hash[..20]);
    let mut zip = zip::ZipArchive::new(fs::File::open(package)?)?;
    assets::install(&mut zip, &dir, "pandoc.exe", hash)
}
// Only the first operation that actually needs Pandoc waits for this worker.
// Tauri startup, editing and settings never join it on the event thread.
pub fn pandoc() -> Res<PathBuf> {
    PANDOC
        .get_or_init(|| {
            let result = load_pandoc()
                .map_err(|e| format!("Pandoc 准备失败，请检查文件和剩余空间并重启程序。{e}"));
            trace(if result.is_ok() {
                "pandoc-ready"
            } else {
                "pandoc-error"
            });
            result
        })
        .clone()
}

// The previous version stored layout-v2 in this app's own WebView2 local
// storage. Import the database on first use only. Leave the old copy alone.
fn import_settings(profile: &Path) -> std::io::Result<()> {
    let Some(local) = env::var_os("LOCALAPPDATA") else {
        return Ok(());
    };
    let relative = Path::new("EBWebView/Default/Local Storage/leveldb");
    let from = PathBuf::from(local)
        .join("cn.mdword.rusttrial")
        .join(relative);
    let to = profile.join(relative);
    if to.exists() || !from.join("CURRENT").is_file() {
        return Ok(());
    }
    let stage = tempfile::tempdir_in(root().join("temp"))?;
    for entry in fs::read_dir(&from)? {
        let entry = entry?;
        let name = entry.file_name();
        let n = name.to_string_lossy();
        if !entry.file_type()?.is_file()
            || !(n == "CURRENT"
                || n.starts_with("MANIFEST-")
                || n.ends_with(".log")
                || n.ends_with(".ldb")
                || n.ends_with(".sst"))
        {
            continue;
        }
        fs::copy(entry.path(), stage.path().join(&name))?;
    }
    fs::create_dir_all(to.parent().unwrap())?;
    fs::rename(stage.path(), to)
}
pub fn init() -> Res<()> {
    START.get_or_init(Instant::now);
    let exe = env::current_exe().map_err(err)?;
    let base = if let Some(package) = env::var_os("MDWORD_PACKAGE") {
        PathBuf::from(package).with_file_name("MDWordRust-Data")
    } else {
        exe.with_file_name("MDWordRust-Data")
    };
    let tmp = base.join("temp");
    let profile = base.join("WebView2");
    fs::create_dir_all(&tmp).map_err(err)?;
    ROOT.set(base).map_err(|_| "初始化重复")?;
    // Only the application and its child processes inherit these values.
    for key in ["TMP", "TEMP", "TMPDIR"] {
        env::set_var(key, &tmp)
    }
    env::set_var("WEBVIEW2_USER_DATA_FOLDER", &profile);
    trace("main");
    std::thread::spawn(|| {
        let _ = pandoc();
    });
    if !crate::check_mode() && !profile.exists() {
        let _ = import_settings(&profile);
    }
    Ok(())
}
