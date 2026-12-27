//! Shared package extraction. Executables are checked before use. No marker
//! files or timestamps stand in for the contents of a cached executable.
use sha2::{Digest, Sha256};
use std::{
    fs::{self, File},
    io::{Read, Write},
    path::{Path, PathBuf},
};
use tempfile::NamedTempFile;
pub type Result<T> = std::result::Result<T, Box<dyn std::error::Error>>;
pub fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|b| format!("{b:02x}")).collect()
}
fn matches_file(path: &Path, expected: &str) -> bool {
    let Ok(mut f) = File::open(path) else {
        return false;
    };
    let mut buf = [0; 65536];
    let mut h = Sha256::new();
    loop {
        match f.read(&mut buf) {
            Ok(0) => break,
            Ok(n) => h.update(&buf[..n]),
            Err(_) => return false,
        }
    }
    hex(&h.finalize()) == expected
}
pub fn install(
    zip: &mut zip::ZipArchive<File>,
    dir: &Path,
    name: &str,
    expected: &str,
) -> Result<PathBuf> {
    let dst = dir.join(name);
    if matches_file(&dst, expected) {
        return Ok(dst);
    }
    fs::create_dir_all(dir)?;
    let mut item = zip.by_name(name)?;
    let mut tmp = NamedTempFile::new_in(dir)?;
    let mut buf = [0; 65536];
    let mut h = Sha256::new();
    loop {
        let n = item.read(&mut buf)?;
        if n == 0 {
            break;
        }
        h.update(&buf[..n]);
        tmp.write_all(&buf[..n])?;
    }
    if hex(&h.finalize()) != expected {
        return Err(format!("发行包文件损坏 {name}").into());
    }
    if let Err(e) = tmp.persist(&dst) {
        if !matches_file(&dst, expected) {
            return Err(e.into());
        }
    }
    Ok(dst)
}
pub fn valid_digest(s: &str) -> Result<&str> {
    if s.len() != 64 || !s.bytes().all(|v| v.is_ascii_hexdigit()) {
        return Err("无效的组件校验值".into());
    }
    Ok(s)
}
