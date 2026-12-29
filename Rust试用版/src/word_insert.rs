//! Bind to a specific visible Word document window, including separate
//! WINWORD processes. Never use ActiveDocument or the system clipboard.
use crate::engine::{convert, err, s, scratch, Res};
use serde_json::{json, Value as V};
use std::{path::Path, thread, time::Duration};
use windows::{
    core::{Interface, BOOL, BSTR, GUID, PCWSTR},
    Win32::{
        Foundation::{HWND, LPARAM},
        System::{Com::*, Variant::VARIANT},
        UI::{
            Accessibility::AccessibleObjectFromWindow, Input::KeyboardAndMouse::IsWindowEnabled,
            WindowsAndMessaging::*,
        },
    },
};

struct Object(IDispatch);
impl Object {
    fn invoke(&self, name: &str, flags: DISPATCH_FLAGS, args: &mut [VARIANT]) -> Res<VARIANT> {
        let wide: Vec<_> = name.encode_utf16().chain([0]).collect();
        let mut id = 0;
        let mut result = VARIANT::default();
        args.reverse(); // IDispatch takes positional parameters right-to-left.
        let params = DISPPARAMS {
            rgvarg: args.as_mut_ptr(),
            cArgs: args.len() as u32,
            ..Default::default()
        };
        unsafe {
            self.0
                .GetIDsOfNames(&GUID::zeroed(), &PCWSTR(wide.as_ptr()), 1, 0x400, &mut id)
                .map_err(err)?;
            self.0
                .Invoke(
                    id,
                    &GUID::zeroed(),
                    0x400,
                    flags,
                    &params,
                    Some(&mut result),
                    None,
                    None,
                )
                .map_err(|e| format!("Word {name} ({:08X})", e.code().0))?;
        }
        Ok(result)
    }
    fn get(&self, key: &str) -> Res<VARIANT> {
        self.invoke(key, DISPATCH_PROPERTYGET, &mut [])
    }
    fn object(&self, key: &str) -> Res<Self> {
        IDispatch::try_from(&self.get(key)?).map(Self).map_err(err)
    }
    fn int(&self, key: &str) -> Res<i32> {
        i32::try_from(&self.get(key)?).map_err(err)
    }
    fn boolean(&self, key: &str) -> Res<bool> {
        bool::try_from(&self.get(key)?).map_err(err)
    }
    fn text(&self, key: &str) -> Res<String> {
        BSTR::try_from(&self.get(key)?)
            .map(|v| v.to_string())
            .map_err(err)
    }
    fn method(&self, key: &str, args: &mut [VARIANT]) -> Res<()> {
        self.invoke(key, DISPATCH_METHOD, args).map(|_| ())
    }
}

fn class(h: HWND) -> String {
    let mut buf = [0u16; 64];
    let n = unsafe { GetClassNameW(h, &mut buf) };
    String::from_utf16_lossy(&buf[..n as usize])
}
fn caption(h: HWND) -> String {
    let mut buf = [0u16; 512];
    let n = unsafe { GetWindowTextW(h, &mut buf) };
    String::from_utf16_lossy(&buf[..n as usize])
}
fn pid(h: HWND) -> u32 {
    let mut p = 0;
    unsafe {
        GetWindowThreadProcessId(h, Some(&mut p));
    }
    p
}
fn windows(parent: Option<HWND>) -> Vec<HWND> {
    unsafe extern "system" fn collect(h: HWND, data: LPARAM) -> BOOL {
        // Both enumeration calls are synchronous; the Vec outlives the callback.
        let items = &mut *(data.0 as *mut Vec<HWND>);
        items.push(h);
        BOOL(1)
    }
    let mut items = Vec::new();
    let data = LPARAM(&mut items as *mut Vec<HWND> as isize);
    unsafe {
        if parent.is_some() {
            let _ = EnumChildWindows(parent, Some(collect), data);
        } else {
            let _ = EnumWindows(Some(collect), data);
        }
    }
    items
}
fn roots() -> Vec<HWND> {
    windows(None)
        .into_iter()
        .filter(|&h| unsafe { IsWindowVisible(h).as_bool() } && class(h) == "OpusApp")
        .collect()
}
fn pane(root: HWND) -> Res<Object> {
    if unsafe { IsHungAppWindow(root).as_bool() || !IsWindowEnabled(root).as_bool() } {
        return Err("Word 正忙，请先关闭 Word 中的对话框".into());
    }
    for h in windows(Some(root))
        .into_iter()
        .filter(|h| class(*h) == "_WwG")
    {
        let mut raw = std::ptr::null_mut();
        unsafe {
            if AccessibleObjectFromWindow(h, OBJID_NATIVEOM.0 as u32, &IDispatch::IID, &mut raw)
                .is_ok()
                && !raw.is_null()
            {
                return Ok(Object(IDispatch::from_raw(raw)));
            }
        }
    }
    Err("无法访问此窗口，请先打开可编辑的 Word 文档".into())
}

struct Destination {
    info: V,
    window: Object,
    doc: Object,
    range: Object,
}

fn inspect(h: HWND) -> Res<Destination> {
    let window = pane(h)?;
    let doc = window.object("Document")?;
    let name = doc.text("Name")?;
    let path = if doc.text("Path")?.is_empty() {
        String::new()
    } else {
        doc.text("FullName")?
    };
    let selection = window.object("Selection")?;
    let range = selection.object("Range")?;
    let start = range.int("Start")?;
    let end = range.int("End")?;
    let story = range.int("StoryType")?;
    let para = range
        .object("Paragraphs")?
        .object("First")?
        .object("Range")?;
    let left = start > para.int("Start")?;
    let inline = left || start + 1 < para.int("End")?;
    let reason = if doc.boolean("ReadOnly")? {
        "文档为只读，请先启用编辑"
    } else if doc.int("ProtectionType")? != -1 {
        "文档受保护，请先解除编辑限制"
    } else if story != 1 {
        "请把光标放在 Word 正文或表格中"
    } else if start != end {
        "选中了内容，请先在 Word 中单击插入位置"
    } else {
        ""
    };
    let info = json!({"handle":h.0 as usize,"pid":pid(h),"name":name,"path":path,
        "start":start,"end":end,"story":story,"left":left,"inline":inline,"reason":reason});
    Ok(Destination {
        window,
        doc,
        range,
        info,
    })
}

// Changes to window activation order must not retarget an in-progress conversion.
fn validate(chosen: &V, current: &V) -> Res<()> {
    if ["handle", "pid", "name", "path"]
        .iter()
        .any(|&k| chosen[k] != current[k])
    {
        return Err("目标文档已关闭或更改，请重新选择 Word 文档".into());
    }
    if !s(current, "reason").is_empty() {
        return Err(s(current, "reason").into());
    }
    if ["start", "end", "story", "inline", "left"]
        .iter()
        .any(|&k| chosen[k] != current[k])
    {
        return Err("Word 光标位置已变化，本次未插入，请确认位置后重试".into());
    }
    Ok(())
}
fn find(chosen: &V) -> Res<Destination> {
    let h = roots()
        .into_iter()
        .find(|h| {
            Some(h.0 as u64) == chosen["handle"].as_u64()
                && Some(pid(*h) as u64) == chosen["pid"].as_u64()
        })
        .ok_or("目标 Word 窗口已关闭，请重新选择")?;
    let dest = inspect(h)?;
    validate(chosen, &dest.info)?;
    Ok(dest)
}
fn list() -> Res<V> {
    let items: Vec<_> = roots()
        .into_iter()
        .map(|h| {
            inspect(h)
                .map(|dest| {
                    let mut info = dest.info;
                    // wdActiveEndPageNumber = 3. Some Word views do not paginate.
                    if let Ok(value) =
                        dest.range
                            .invoke("Information", DISPATCH_PROPERTYGET, &mut [3i32.into()])
                    {
                        if let Ok(page) = i32::try_from(&value) {
                            if page > 0 {
                                info["page"] = json!(page);
                            }
                        }
                    }
                    info
                })
                .unwrap_or_else(|reason| {
                    let title = caption(h);
                    let msg = if reason.starts_with("Word ") || reason.starts_with("无法访问") {
                        reason
                    } else {
                        "请确认 Word 可编辑，或关闭弹窗后刷新".into()
                    };
                    json!({"name":title,"reason":msg})
                })
        })
        .collect();
    Ok(V::Array(items))
}

fn insert(dest: Destination, file: &Path, inline: bool) -> Res<V> {
    let Destination {
        range,
        window,
        doc,
        info,
    } = dest;
    let start = range.int("Start")?;
    let old_end = doc.object("Content")?.int("End")?;
    let mut args = vec![VARIANT::from(file.to_str().ok_or("临时路径无效")?)];
    if inline {
        args.push("MDWordFragment".into())
    }
    // Only the captured, collapsed Range is ever written to. Do not retry a
    // failed COM write: the server may already have performed the insertion.
    if start != range.int("End")? || start as i64 != info["start"].as_i64().unwrap_or(-1) {
        return Err("Word 光标已移动，请重试".into());
    }
    range
        .method("InsertFile", &mut args)
        .map_err(|e| format!("Word 无法插入，请检查只读状态和光标位置，重试前请先核对文档。{e}"))?;
    // InsertFile does not expand the Range. Advance the caret without selecting
    // the inserted text or saving the user's file.
    let delta = doc.object("Content")?.int("End")? - old_end;
    if delta <= 0 {
        return Err("未能确认插入结果，请先检查 Word 文档再重试".into());
    }
    let moved = (|| -> Res<()> {
        let pos = start + delta;
        window.method("Activate", &mut [])?;
        window
            .object("Selection")?
            .method("SetRange", &mut [pos.into(), pos.into()])
    })()
    .is_ok();
    Ok(json!({"name":info["name"],"moved":moved}))
}

fn sta(f: impl FnOnce() -> Res<V> + Send + 'static, read_only: bool) -> Res<V> {
    let (tx, rx) = std::sync::mpsc::sync_channel(1);
    thread::spawn(move || {
        let result = unsafe {
            if CoInitializeEx(None, COINIT_APARTMENTTHREADED).is_err() {
                Err("无法初始化 Word 接口".into())
            } else {
                let value = f();
                CoUninitialize();
                value
            }
        };
        let _ = tx.send(result);
    });
    if read_only {
        rx.recv_timeout(Duration::from_secs(10))
            .map_err(|_| "Word 未响应，请关闭 Word 弹窗后重试".to_string())?
    } else {
        rx.recv()
            .map_err(|_| "Word 连接中断，请核对插入结果".to_string())?
    }
}
pub fn targets() -> Res<V> {
    sta(list, true)
}
pub fn send(mut a: V) -> Res<V> {
    let chosen = a["target"].take();
    let tmp = tempfile::tempdir_in(scratch()).map_err(err)?;
    let file = tmp.path().join("fragment.docx");
    a["mode"] = json!("word-fragment");
    a["dst"] = json!(file);
    a["fragment"] = chosen.clone();
    let inline = convert(&a)?.as_bool() == Some(true);
    sta(
        move || {
            let _keep = tmp;
            let dest = find(&chosen)?;
            insert(dest, &file, inline)
        },
        false,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    #[ignore = "requires disposable Word documents created by the integration test"]
    fn live_word() {
        let vars = std::env::var("MDWORD_QA_WORD").unwrap();
        let job: V = serde_json::from_str(&vars).unwrap();
        crate::runtime::init().unwrap();
        let items = targets().unwrap();
        let rows = items.as_array().unwrap();
        for test in job.as_array().unwrap() {
            let path = s(test, "path");
            assert!(path.contains("MDWordQA-") && path.ends_with(".docx"));
            let target = rows
                .iter()
                .find(|t| s(t, "path") == path)
                .expect("QA document not found");
            if test["blocked"] == true {
                assert!(!s(target, "reason").is_empty());
                continue;
            }
            assert!(s(target, "reason").is_empty());
            let mut args = test.clone();
            args["target"] = target.clone();
            if test["stale"] == true {
                args["target"]["start"] = json!(-1);
                assert!(send(args).is_err());
            } else {
                let res = send(args).unwrap();
                assert_eq!(res["moved"], true);
            }
        }
        crate::engine::cleanup()
    }
    #[test]
    fn reject_stale_or_unsafe_target() {
        let a = json!({"pid":1,"handle":2,"name":"报告","path":"D:/报告","start":4,"end":4,"story":1,"left":true,"inline":true,"reason":""});
        assert!(validate(&a, &a).is_ok());
        for key in [
            "pid", "handle", "name", "path", "start", "end", "story", "left", "inline",
        ] {
            let mut b = a.clone();
            b[key] = json!("changed");
            assert!(validate(&a, &b).is_err(), "{key}");
        }
        let mut b = a.clone();
        b["reason"] = json!("只读");
        assert!(validate(&a, &b).is_err());
    }
}
