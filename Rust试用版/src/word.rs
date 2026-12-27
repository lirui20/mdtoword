use crate::engine::*;
use quick_xml::{escape::escape, events::Event, Reader};
use serde_json::Value as V;
use std::{
    collections::HashMap,
    fs::File,
    io::{Read, Write},
    path::Path,
};
use zip::{write::SimpleFileOptions, ZipArchive, ZipWriter};
#[derive(Default, Clone)]
struct X {
    name: String,
    attrs: Vec<(String, String)>,
    kids: Vec<X>,
    txt: String,
}
impl X {
    fn new(n: &str) -> Self {
        Self {
            name: n.into(),
            ..Default::default()
        }
    }
    fn read(data: &str) -> Res<Self> {
        let mut r = Reader::from_str(data);
        r.expand_empty_elements(true);
        let mut stack = vec![Self::default()];
        loop {
            match r.read_event().map_err(err)? {
                Event::Start(e) => {
                    let mut x = X::new(&String::from_utf8_lossy(e.name().as_ref()));
                    for a in e.attributes() {
                        let a = a.map_err(err)?;
                        x.attrs.push((
                            String::from_utf8_lossy(a.key.as_ref()).into_owned(),
                            a.unescape_value().map_err(err)?.into_owned(),
                        ))
                    }
                    stack.push(x)
                }
                Event::End(_) => {
                    let x = stack.pop().ok_or("XML 层级异常")?;
                    stack.last_mut().ok_or("XML 层级异常")?.kids.push(x)
                }
                Event::Text(t) => {
                    let x = stack.last_mut().unwrap();
                    if x.name.ends_with(":t") || !t.iter().all(|v| v.is_ascii_whitespace()) {
                        x.txt.push_str(&t.unescape().map_err(err)?)
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        stack.remove(0).kids.pop().ok_or("Word XML 为空".into())
    }
    fn dump(&self, out: &mut String) {
        out.push('<');
        out.push_str(&self.name);
        for (k, v) in &self.attrs {
            out.push(' ');
            out.push_str(k);
            out.push_str("=\"");
            out.push_str(&escape(v));
            out.push('"')
        }
        if self.kids.is_empty() && self.txt.is_empty() {
            out.push_str("/>");
            return;
        }
        out.push('>');
        out.push_str(&escape(&self.txt));
        for x in &self.kids {
            x.dump(out)
        }
        out.push_str("</");
        out.push_str(&self.name);
        out.push('>')
    }
    fn attr(&self, k: &str) -> &str {
        self.attrs
            .iter()
            .find(|a| a.0 == k)
            .map(|a| a.1.as_str())
            .unwrap_or("")
    }
    fn set(&mut self, k: &str, v: impl ToString) -> &mut Self {
        if let Some(a) = self.attrs.iter_mut().find(|a| a.0 == k) {
            a.1 = v.to_string()
        } else {
            self.attrs.push((k.into(), v.to_string()))
        }
        self
    }
    fn find(&self, n: &str) -> Option<&X> {
        self.kids.iter().find(|x| x.name == n)
    }
    fn get(&mut self, n: &str) -> &mut X {
        if let Some(i) = self.kids.iter().position(|x| x.name == n) {
            return &mut self.kids[i];
        }
        if n.ends_with("Pr") {
            self.kids.insert(0, X::new(n));
            &mut self.kids[0]
        } else {
            self.kids.push(X::new(n));
            self.kids.last_mut().unwrap()
        }
    }
    fn val(&mut self, n: &str, v: impl ToString) {
        self.get(n).set("w:val", v);
    }
    fn drop(&mut self, n: &str) {
        self.kids.retain(|x| x.name != n)
    }
    fn has(&self, n: &str) -> bool {
        self.name == n || self.kids.iter().any(|x| x.has(n))
    }
    fn text(&self) -> String {
        if self.name == "w:t" {
            return self.txt.clone();
        }
        self.kids.iter().map(|x| x.text()).collect()
    }
    fn style(&self) -> &str {
        self.find("w:pPr")
            .and_then(|x| x.find("w:pStyle"))
            .map(|x| x.attr("w:val"))
            .unwrap_or("Normal")
    }
    fn each(&mut self, n: &str, f: &mut impl FnMut(&mut X)) {
        if self.name == n {
            f(self)
        } else {
            for c in &mut self.kids {
                c.each(n, f)
            }
        }
    }
}
fn n(c: &V, k: &str) -> f64 {
    c[k].as_f64().unwrap_or(0.)
}
fn size(c: &V, k: &str) -> i32 {
    (n(c, k) * 2.).round() as i32
}
fn fonts(x: &mut X, cn: &str, en: &str, pt: i32, style: &str) {
    let r = x.get("w:rPr");
    let f = r.get("w:rFonts");
    f.attrs.retain(|(k, _)| !k.ends_with("Theme"));
    f.set("w:eastAsia", cn)
        .set("w:ascii", en)
        .set("w:hAnsi", en)
        .set("w:cs", en);
    if style.contains("加粗") {
        r.val("w:b", 1)
    }
    if style.contains("斜体") {
        r.val("w:i", 1)
    }
    r.val("w:sz", pt);
    r.val("w:szCs", pt);
}
fn styles(x: &mut X, c: &V) {
    for st in &mut x.kids {
        let id = st.attr("w:styleId").to_string();
        if id == "Normal" || id == "BodyText" || id == "FirstParagraph" || id == "Compact" {
            fonts(st, s(c, "font"), s(c, "latin"), size(c, "size"), "");
            st.get("w:rPr").val("w:color", "202B38");
        } else if let Some(i) = id
            .strip_prefix("Heading")
            .and_then(|x| x.parse::<usize>().ok())
        {
            let pt = match i {
                1..=3 => size(c, &format!("h{i}")),
                4 => 24,
                5 => 22,
                _ => 20,
            };
            let r = st.get("w:rPr");
            r.attrs.clear();
            r.kids.clear();
            fonts(st, s(c, "heading"), s(c, "heading"), pt, "加粗");
            st.get("w:rPr").val("w:color", "000000");
            st.get("w:pPr")
                .get("w:ind")
                .set("w:firstLine", 0)
                .set("w:firstLineChars", 0);
        } else if id.ends_with("Caption") {
            st.get("w:rPr").kids.clear();
            fonts(
                st,
                s(c, "font"),
                s(c, "latin"),
                size(c, "caption"),
                if on(c, "bold") { "加粗" } else { "" },
            );
        }
    }
}
fn align(t: &str) -> &str {
    match t {
        "左对齐" => "left",
        "右对齐" => "right",
        _ => "center",
    }
}
fn eq(t: &X) -> bool {
    let mut rows = t.kids.iter().filter(|x| x.name == "w:tr");
    let Some(row) = rows.next() else { return false };
    let cells: Vec<_> = row.kids.iter().filter(|x| x.name == "w:tc").collect();
    rows.next().is_none()
        && cells.len() == 3
        && cells[0].text().trim().is_empty()
        && cells[1].has("m:oMath")
        && cells[2].text().trim().starts_with('(')
}
fn table(t: &mut X, c: &V, width: i32, default: bool) {
    let equation = eq(t);
    if !default && !equation {
        return;
    }
    let num = t.find("w:tblGrid").map_or(0, |x| x.kids.len());
    if num == 0 {
        return;
    }
    let mut weights = vec![3.; num];
    if equation && num == 3 {
        weights = vec![8., 84., 8.]
    } else {
        for row in t.kids.iter().filter(|x| x.name == "w:tr") {
            for (i, cell) in row
                .kids
                .iter()
                .filter(|x| x.name == "w:tc")
                .take(num)
                .enumerate()
            {
                let len = cell
                    .text()
                    .chars()
                    .map(|x| if x.is_ascii() { 1 } else { 2 })
                    .sum::<i32>()
                    .min(36) as f64;
                weights[i] = f64::max(weights[i], len.sqrt() * 2.0);
            }
        }
    }
    let sum: f64 = weights.iter().sum();
    let mut cols: Vec<i32> = weights
        .iter()
        .map(|z| (*z * width as f64 / sum).round() as i32)
        .collect();
    cols[num - 1] += width - cols.iter().sum::<i32>();
    for (i, el) in t.get("w:tblGrid").kids.iter_mut().enumerate() {
        el.set("w:w", cols[i]);
    }
    let pr = t.get("w:tblPr");
    pr.get("w:tblW").set("w:type", "dxa").set("w:w", width);
    pr.val("w:jc", "center");
    pr.get("w:tblLayout").set("w:type", "fixed");
    let grid = !equation && s(c, "table") == "普通网格";
    let triple = !equation && s(c, "table") == "三线表";
    let edges = [
        "w:top",
        "w:bottom",
        "w:left",
        "w:right",
        "w:insideH",
        "w:insideV",
    ];
    for edge in edges {
        pr.get("w:tblBorders")
            .get(edge)
            .set("w:val", if grid { "single" } else { "nil" })
            .set("w:sz", 6)
            .set("w:color", "B8C3CF");
    }
    for edge in &edges[..4] {
        pr.get("w:tblCellMar")
            .get(edge)
            .set("w:type", "dxa")
            .set("w:w", if equation { 0 } else { 70 });
    }
    let rows = t.kids.iter().filter(|x| x.name == "w:tr").count();
    for (i, row) in t.kids.iter_mut().filter(|x| x.name == "w:tr").enumerate() {
        let head = row.has("w:tblHeader");
        row.get("w:trPr").get("w:cantSplit");
        let mut col = 0usize;
        for cell in row.kids.iter_mut().filter(|x| x.name == "w:tc") {
            let tc = cell.get("w:tcPr");
            let span = tc
                .find("w:gridSpan")
                .and_then(|v| v.attr("w:val").parse().ok())
                .unwrap_or(1usize);
            let end = col.saturating_add(span).min(num);
            tc.get("w:tcW")
                .set("w:type", "dxa")
                .set("w:w", cols[col..end].iter().sum::<i32>());
            tc.val(
                "w:vAlign",
                if equation {
                    "center"
                } else {
                    match s(c, "cell_vertical") {
                        "靠上" => "top",
                        "靠下" => "bottom",
                        _ => "center",
                    }
                },
            );
            tc.drop("w:shd");
            if !grid {
                for edge in &edges[..4] {
                    let outer =
                        (*edge == "w:top" && i == 0) || (*edge == "w:bottom" && i + 1 == rows);
                    let line = triple && (outer || (*edge == "w:bottom" && head));
                    tc.get("w:tcBorders")
                        .get(edge)
                        .set("w:val", if line { "single" } else { "nil" })
                        .set("w:sz", if outer { 12 } else { 6 })
                        .set("w:color", "000000");
                }
            }
            if equation && col == 2 {
                tc.val("w:noWrap", 1)
            }
            for p in cell.kids.iter_mut().filter(|x| x.name == "w:p") {
                let pr = p.get("w:pPr");
                pr.get("w:spacing")
                    .set("w:before", 0)
                    .set("w:after", 0)
                    .set("w:line", if equation { 420 } else { size(c, "cell") * 14 })
                    .set("w:lineRule", "atLeast");
                pr.get("w:ind")
                    .set("w:firstLine", 0)
                    .set("w:firstLineChars", 0);
                let a = s(c, if head { "header_align" } else { "cell_align" });
                if equation {
                    pr.val("w:jc", ["left", "center", "right"][col.min(2)])
                } else {
                    if a != "跟随 Markdown" {
                        pr.val("w:jc", align(a))
                    }
                    let style = s(c, if head { "header_style" } else { "cell_style" });
                    let font = |k, b| {
                        if s(c, k) == "跟随正文" {
                            s(c, b)
                        } else {
                            s(c, k)
                        }
                    };
                    p.each("w:r", &mut |r| {
                        if r.has("w:t") {
                            fonts(
                                r,
                                font("cell_font", "font"),
                                font("cell_latin", "latin"),
                                size(c, "cell"),
                                style,
                            )
                        }
                    });
                }
            }
            col = end;
        }
    }
}

fn references(body: &mut X) -> Res<()> {
    let mut targets = HashMap::new();
    body.each("w:hyperlink", &mut |l| {
        let key = l.attr("w:anchor").to_owned();
        if key.starts_with("MDWref") && key[6..].chars().all(|x| x.is_ascii_digit()) {
            let val = l.text();
            targets.insert(val, key.clone());
            l.name = "w:fldSimple".into();
            l.attrs.clear();
            l.set("w:instr", format!(" REF {key} \\h "));
            l.each("w:rPr", &mut |p| p.drop("w:rStyle"));
        }
    });
    if targets.is_empty() {
        return Ok(());
    }
    let mut id = 0;
    body.each("w:bookmarkStart", &mut |x| {
        id = id.max(x.attr("w:id").parse::<i32>().unwrap_or(0))
    });
    let mut hits = HashMap::new();
    let mut target = |p: &mut X| {
        let all = p.text();
        let Some((val, key)) = targets
            .iter()
            .filter(|(k, _)| all.as_str() == k.as_str() || all.starts_with(&format!("{k} ")))
            .max_by_key(|(k, _)| k.len())
        else {
            return;
        };
        let mut left = val.chars().count();
        for j in 0..p.kids.len() {
            if p.kids[j].name != "w:r" || !p.kids[j].has("w:t") {
                continue;
            }
            let t = p.kids[j].get("w:t");
            let len = t.txt.chars().count();
            if len < left {
                left -= len;
                continue;
            }
            if len > left {
                let suffix: String = t.txt.chars().skip(left).collect();
                t.txt = t.txt.chars().take(left).collect();
                let mut more = X::new("w:r");
                more.get("w:t").set("xml:space", "preserve").txt = suffix;
                p.kids.insert(j + 1, more);
            }
            id += 1;
            let mut start = X::new("w:bookmarkStart");
            start.set("w:name", key).set("w:id", id);
            let mut end = X::new("w:bookmarkEnd");
            end.set("w:id", id);
            p.kids.insert(j + 1, end);
            let at = p.kids.iter().position(|x| x.name == "w:r").unwrap_or(0);
            p.kids.insert(at, start);
            *hits.entry(key.clone()).or_insert(0) += 1;
            break;
        }
    };
    body.each("w:tbl", &mut |t| {
        if eq(t) {
            if let Some(cell) = t
                .get("w:tr")
                .kids
                .iter_mut()
                .filter(|x| x.name == "w:tc")
                .nth(2)
            {
                target(cell.get("w:p"))
            }
        }
    });
    body.each("w:p", &mut |p| {
        if p.style().ends_with("Caption") {
            target(p)
        }
    });
    for (val, k) in targets {
        if hits.get(&k) != Some(&1) {
            return Err(format!("无法唯一定位引用 {val}，请检查标签和题注"));
        }
    }
    Ok(())
}
fn document(x: &mut X, c: &V, default: bool) -> Res<()> {
    let body = x.get("w:body");
    let mut width = 8306;
    if default {
        let sec = body.get("w:sectPr");
        sec.get("w:pgSz").set("w:w", 11906).set("w:h", 16838);
        let margins = sec.get("w:pgMar");
        width = 11906;
        for k in ["top", "bottom", "left", "right", "gutter"] {
            let d = (n(c, k) * 1440. / 2.54).round() as i32;
            margins.set(&format!("w:{k}"), d);
            if !matches!(k, "top" | "bottom") {
                width -= d
            }
        }
        if width < 1400 {
            return Err("页边距过宽，请调整版心".into());
        }
        let lim = (width as f64 * 635. * n(c, "image") / 100.) as i64;
        for tag in ["wp:extent", "a:ext"] {
            body.each(tag, &mut |v| {
                let w = v.attr("cx").parse::<i64>().unwrap_or(0);
                let h = v.attr("cy").parse::<i64>().unwrap_or(0);
                if w > lim {
                    v.set("cx", lim).set("cy", h.saturating_mul(lim) / w);
                }
            })
        }
        let mut i = 0;
        while i + 1 < body.kids.len() {
            if body.kids[i].name == "w:tbl"
                && !eq(&body.kids[i])
                && body.kids[i + 1].style() == "TableCaption"
            {
                body.kids.swap(i, i + 1)
            }
            i += 1
        }
        for i in 0..body.kids.len() {
            let follow = body
                .kids
                .get(i + 1)
                .is_some_and(|x| x.has("m:oMathPara") || eq(x));
            let p = &mut body.kids[i];
            if p.name != "w:p" {
                continue;
            }
            let st = p.style().to_string();
            let len = p.text().chars().count();
            let pic = p.has("w:drawing");
            let math = p.has("m:oMathPara");
            let list = p.has("w:numPr");
            let pr = p.get("w:pPr");
            if follow && len > 0 && len <= 60 {
                pr.val("w:keepNext", 1)
            }
            let heading = st.starts_with("Heading");
            let caption = st.ends_with("Caption");
            if !list
                && (pic
                    || math
                    || caption
                    || heading
                    || matches!(st.as_str(), "Normal" | "BodyText" | "FirstParagraph"))
            {
                let indent = if pic || math || caption || heading {
                    0
                } else {
                    n(c, "indent") as i32
                };
                pr.get("w:ind")
                    .set("w:firstLineChars", indent * 100)
                    .set("w:firstLine", indent * size(c, "size") * 10);
                if pic {
                    pr.val("w:jc", align(s(c, "align")));
                    pr.val("w:keepNext", 1)
                }
                if caption || math {
                    pr.val("w:jc", "center")
                }
                if st == "TableCaption" {
                    pr.val("w:keepNext", 1)
                }
                if heading {
                    if i > 0 && st == "Heading1" && on(c, "chapter_break") {
                        pr.val("w:pageBreakBefore", 1)
                    }
                    pr.val("w:keepNext", 1);
                    let (before, after) = if s(c, "preset").contains("研究生") {
                        match st.as_str() {
                            "Heading1" => (600, 720),
                            "Heading2" => (360, 480),
                            _ => (240, 300),
                        }
                    } else {
                        (240, 120)
                    };
                    pr.get("w:spacing")
                        .set("w:before", before)
                        .set("w:after", after)
                        .set("w:lineRule", "auto")
                        .set("w:line", 300);
                } else {
                    pr.get("w:spacing")
                        .set("w:before", if caption { 80 } else { 0 })
                        .set(
                            "w:after",
                            if caption {
                                80
                            } else {
                                (n(c, "after") * 20.) as i32
                            },
                        )
                        .set("w:line", (n(c, "line") * 20.) as i32)
                        .set(
                            "w:lineRule",
                            if !pic && !math && !caption && on(c, "fixed") {
                                "exact"
                            } else {
                                "atLeast"
                            },
                        );
                }
                if caption {
                    p.each("w:r", &mut |r| {
                        fonts(
                            r,
                            s(c, "font"),
                            s(c, "latin"),
                            size(c, "caption"),
                            if on(c, "bold") { "加粗" } else { "" },
                        )
                    });
                }
            }
        }
    }
    body.each("w:tbl", &mut |t| table(t, c, width, default));
    references(body)
}
pub fn layout(input: &Path, output: &Path, c: &V, default: bool) -> Res<()> {
    let mut z = ZipArchive::new(File::open(input).map_err(err)?).map_err(err)?;
    let mut dest = ZipWriter::new(File::create(output).map_err(err)?);
    for i in 0..z.len() {
        let mut file = z.by_index(i).map_err(err)?;
        let name = file.name().to_owned();
        if name != "word/document.xml"
            && (!default || !matches!(name.as_str(), "word/styles.xml" | "word/settings.xml"))
        {
            dest.raw_copy_file(file).map_err(err)?;
            continue;
        }
        let mut xml = String::new();
        file.read_to_string(&mut xml).map_err(err)?;
        if name.ends_with("settings.xml") {
            if !xml.contains("compatibilityMode") {
                xml=xml.replacen("<w:rsids",r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:rsids"#,1)
            }
        } else {
            let mut root = X::read(&xml)?;
            if name.ends_with("styles.xml") {
                styles(&mut root, c)
            } else {
                document(&mut root, c, default)?
            }
            xml = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            root.dump(&mut xml);
        }
        dest.start_file(name, SimpleFileOptions::default())
            .map_err(err)?;
        dest.write_all(xml.as_bytes()).map_err(err)?;
    }
    dest.finish().map_err(err)?;
    Ok(())
}
