#[path = "wide.rs"]
mod east_asian;
use crate::engine::*;
use east_asian::wide;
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
        if n.ends_with("Pr") && self.name != "w:style" && n != "w:sectPr" {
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
fn book(c: &V) -> bool {
    s(c, "preset") == "本科毕业设计（论文）· 2019 手册"
}
fn latin(fonts: &mut X, face: &str) {
    fonts
        .attrs
        .retain(|(k, _)| !matches!(k.as_str(), "w:asciiTheme" | "w:hAnsiTheme"));
    fonts.set("w:ascii", face).set("w:hAnsi", face);
}
fn face(props: &mut X, cn: &str, en: &str, pt: i32) {
    let fonts = props.get("w:rFonts");
    fonts.attrs.retain(|(k, _)| k != "w:eastAsiaTheme");
    latin(fonts, en);
    fonts.set("w:eastAsia", cn);
    props.val("w:sz", pt);
}
fn typeface(style: &mut X, c: &V, cn: &str, pt: i32, bold: bool) {
    let r = style.get("w:rPr");
    r.kids.clear();
    face(r, cn, s(c, "latin"), pt);
    if bold {
        r.get("w:b");
    }
    r.val("w:color", "000000");
    last(r, "w:sz");
}
fn last(x: &mut X, tag: &str) {
    if let Some(i) = x.kids.iter().position(|k| k.name == tag) {
        let el = x.kids.remove(i);
        x.kids.push(el);
    }
}
fn spacing(pr: &mut X, before: i32, after: i32, line: i32, rule: &str) {
    pr.get("w:spacing")
        .set("w:before", before)
        .set("w:after", after)
        .set("w:line", line)
        .set("w:lineRule", rule);
}
// Word stores paragraph gaps in hundredths of a line. Keep the point fallback
// separate from the paragraph's line spacing (e.g. the fixed 22 pt preset).
fn heading_gaps(pr: &mut X, c: &V) {
    let sp = pr.get("w:spacing");
    for (field, lines, points, automatic) in [
        ("headingBefore", "w:beforeLines", "w:before", "w:beforeAutospacing"),
        ("headingAfter", "w:afterLines", "w:after", "w:afterAutospacing"),
    ] {
        let gap = c[field].as_f64().unwrap_or(0.5).clamp(0., 10.);
        sp.attrs.retain(|(k, _)| k != automatic);
        sp.set(lines, (gap * 100.).round() as i32)
          .set(points, (gap * 312.).round() as i32);
    }
}
fn line(c: &V) -> i32 {
    (n(c, "line") * 20.).round_ties_even() as i32
}
fn rule(c: &V) -> &'static str {
    if on(c, "fixed") {
        "exact"
    } else {
        "atLeast"
    }
}
fn after(c: &V) -> i32 {
    (n(c, "after") * 20.).round_ties_even() as i32
}
// Imported Word styles keep the original spacing units at each level.
// Automatic line spacing uses 240ths of a line, paragraph gaps use 100ths.
fn imported_paragraph(pr: &mut X, row: &V, c: &V) {
    let sp = pr.get("w:spacing");
    sp.attrs.clear();
    for (field, unit, pt, lines) in [
        ("before", "beforeUnit", "w:before", "w:beforeLines"),
        ("after", "afterUnit", "w:after", "w:afterLines"),
    ] {
        let value = n(row, field);
        if s(row, unit) == "line" {
            sp.set(lines, (value * 100.).round() as i32)
                .set(pt, (value * c["gridPitch"].as_f64().unwrap_or(312.)).round() as i32);
        } else {
            sp.set(pt, (value * 20.).round() as i32);
        }
    }
    let rule = s(row, "lineRule");
    let scale = if rule == "auto" { 240. } else { 20. };
    sp.set("w:line", (n(row, "line") * scale).round() as i32)
        .set("w:lineRule", rule);
    let ind = pr.get("w:ind");
    ind.attrs.retain(|(k, _)| !matches!(k.as_str(),
        "w:firstLineChars" | "w:hanging" | "w:hangingChars"));
    let mut indent = n(row, "indent");
    if s(row, "indentUnit") == "char" {
        ind.set("w:firstLineChars", (indent * 100.).round() as i32);
        indent *= n(row, "size");
    }
    ind.set("w:firstLine", (indent * 20.).round() as i32);
    pr.val("w:jc", align(s(row, "align")));
    pr.drop("w:contextualSpacing");
    for tag in ["w:ind", "w:jc", "w:outlineLvl"] {
        last(pr, tag);
    }
}
fn imported_style(st: &mut X, row: &V, c: &V) {
    imported_paragraph(st.get("w:pPr"), row, c);
    let rp = st.get("w:rPr");
    rp.kids.clear();
    face(rp, s(row, "font"), s(row, "latin"), size(row, "size"));
    rp.val("w:b", on(row, "bold") as i32);
    rp.val("w:i", on(row, "italic") as i32);
    rp.val("w:color", s(row, "color").trim_start_matches('#'));
    last(rp, "w:sz");
    last(st, "w:rPr");
}
fn caption_style<'a>(c: &'a V, name: &str) -> Option<&'a V> {
    c["captionStyles"].get(usize::from(name == "TableCaption"))
}
fn imported_runs(p: &mut X, row: &V) {
    let pt = size(row, "size");
    math_text(p, row, Some(pt));
    p.each("w:r", &mut |r| {
        if r.find("w:t").is_none() {
            return;
        }
        let rp = r.get("w:rPr");
        face(rp, s(row, "font"), s(row, "latin"), pt);
        rp.val("w:b", i32::from(on(row, "bold")));
        rp.val("w:i", i32::from(on(row, "italic")));
        rp.val("w:color", s(row, "color").trim_start_matches('#'));
        last(rp, "w:sz");
        rp.val("w:szCs", pt);
    });
}
fn styles(x: &mut X, c: &V) {
    let en = s(c, "latin");
    x.each("w:rFonts", &mut |f| latin(f, en));
    for st in x.kids.iter_mut().filter(|k| k.name == "w:style") {
        let id = st.attr("w:styleId").to_owned();
        let heading = id
            .strip_prefix("Heading")
            .and_then(|a| a.parse::<usize>().ok())
            .filter(|i| (1..=9).contains(i));
        let level = match id.as_str() {
            "Normal" | "BodyText" | "FirstParagraph" => Some(0),
            _ => heading.filter(|i| *i <= 6),
        };
        if let Some(row) = level.and_then(|i| c["textStyles"].get(i)) {
            imported_style(st, row, c);
            continue;
        }
        match id.as_str() {
            "Normal" => typeface(st, c, s(c, "font"), size(c, "size"), false),
            "BodyText" | "FirstParagraph" | "Compact" => spacing(
                st.get("w:pPr"),
                0,
                if id == "Compact" { 40 } else { after(c) },
                line(c),
                rule(c),
            ),
            "ImageCaption" | "TableCaption" | "Caption" => {
                if let Some(row) = caption_style(c, &id) {
                    imported_style(st, row, c);
                } else {
                    typeface(st, c, s(c, "font"), size(c, "caption"), on(c, "bold"))
                }
            }
            "Table" => {
                if let Some(row) = st
                    .kids
                    .iter_mut()
                    .find(|v| v.name == "w:tblStylePr" && v.attr("w:type") == "firstRow")
                {
                    row.kids.clear();
                    if s(c, "header_style").contains("加粗") {
                        row.get("w:rPr").get("w:b");
                    }
                }
            }
            _ if id == "TitleChar"
                || id == "SubtitleChar"
                || id.starts_with("Heading") && id.ends_with("Char") =>
            {
                let fonts = st.get("w:rPr").get("w:rFonts");
                fonts.attrs.retain(|(k, _)| k != "w:eastAsiaTheme");
                fonts.set("w:eastAsia", s(c, "heading"));
                latin(fonts, en);
            }
            _ if heading.is_some()
                || matches!(
                    id.as_str(),
                    "Title" | "Subtitle" | "TOCHeading" | "AbstractTitle"
                ) =>
            {
                let pr = st.get("w:pPr");
                pr.get("w:ind")
                    .set("w:firstLine", 0)
                    .set("w:firstLineChars", 0);
                if let Some(i) = heading.filter(|i| *i <= 6) {
                    let pt = match i {
                        1..=3 => size(c, &format!("h{i}")),
                        4 => 24,
                        5 => 22,
                        _ => 20,
                    };
                    let h = if on(c, "fixed") {
                        line(c)
                    } else {
                        (pt as f64 * 0.75).round_ties_even() as i32 * 20
                    };
                    pr.get("w:spacing").set("w:line", h).set("w:lineRule", rule(c));
                    if book(c) {
                        pr.val("w:jc", if i == 1 { "center" } else { "left" });
                    }
                    typeface(st, c, s(c, "heading"), pt, true);
                } else {
                    let rp = st.get("w:rPr");
                    let fonts = rp.get("w:rFonts");
                    fonts.attrs.clear();
                    latin(fonts, en);
                    fonts.set("w:eastAsia", s(c, "heading"));
                    move_first(rp, "w:rFonts");
                }
                let pr = st.get("w:pPr");
                heading_gaps(pr, c);
                for k in ["w:ind", "w:contextualSpacing", "w:jc", "w:outlineLvl"] {
                    last(pr, k)
                }
            }
            _ => {}
        }
    }
}
fn move_first(x: &mut X, tag: &str) {
    if let Some(i) = x.kids.iter().position(|v| v.name == tag) {
        let el = x.kids.remove(i);
        x.kids.insert(0, el);
    }
}
// Keep mathematical glyphs, fractions, radicals and operators in OMML.
// Word otherwise italicises even decimals and exponents in a Latin typeface.
fn math_text(x: &mut X, c: &V, pt: Option<i32>) {
    x.each("m:r", &mut |r| {
        let Some(token) = r.find("m:t") else { return };
        let text = &token.txt;
        let latin_text = text.bytes().any(|b| b.is_ascii_alphanumeric()) || text == "%";
        if !latin_text && pt.is_none() {
            return;
        }
        let number = !text.is_empty()
            && text
                .bytes()
                .all(|b| b.is_ascii_digit() || b".,%".contains(&b));
        if latin_text {
            latin(r.get("w:rPr").get("w:rFonts"), s(c, "latin"));
            if number && pt.is_none() {
                let m = r.get("m:rPr");
                if m.find("m:sty").is_none_or(|v| v.attr("m:val") == "p") {
                    m.drop("m:sty");
                    m.get("m:nor");
                    r.get("w:rPr").val("w:i", 0)
                }
            }
        }
        if let Some(pt) = pt {
            r.get("w:rPr").val("w:sz", pt)
        }
        move_first(r, "m:rPr")
    });
}
fn small(x: &mut X, c: &V, caption: bool) {
    let pt = if caption { size(c, "caption") } else { 21 };
    math_text(x, c, Some(pt));
    x.each("w:r", &mut |r| {
        if r.find("w:t").is_none() {
            return;
        }
        let props = r.get("w:rPr");
        face(props, s(c, "font"), s(c, "latin"), pt);
        if caption {
            props.val("w:b", i32::from(on(c, "bold")));
            last(props, "w:sz");
            props.val("w:szCs", pt)
        }
    });
}
fn align(t: &str) -> &str {
    match t {
        "左对齐" => "left",
        "右对齐" => "right",
        "两端对齐" => "both",
        _ => "center",
    }
}
fn equation_tag(t: &X) -> Option<&X> {
    let mut rows = t.kids.iter().filter(|x| x.name == "w:tr");
    let row = rows.next()?;
    let cells: Vec<_> = row.kids.iter().filter(|x| x.name == "w:tc").collect();
    (rows.next().is_none()
        && cells.len() == 3
        && cells[0].text().trim().is_empty()
        && !cells[0].has("m:oMath")
        && cells[1].has("m:oMath")
        && cells[2]
            .text()
            .trim()
            .strip_prefix('(')
            .and_then(|s| s.strip_suffix(')'))
            .is_some_and(|s| !s.is_empty() && !s.contains(')')))
        .then(|| cells[2])
}
fn measure(x: &X) -> f64 {
    if matches!(x.name.as_str(), "w:t" | "m:t") {
        x.txt
            .chars()
            .map(|ch| if wide(ch) { 1. } else { 0.52 })
            .sum()
    } else {
        x.kids.iter().map(measure).sum()
    }
}
fn widths(t: &X, total: i32, tag_width: Option<i32>) -> Vec<i32> {
    let Some(grid) = t.find("w:tblGrid") else {
        return vec![];
    };
    let mut weights: Vec<f64> = grid
        .kids
        .iter()
        .map(|col| col.attr("w:w").parse().unwrap_or(0.))
        .collect();
    let num = weights.len();
    if num == 0 || tag_width.is_some() && num != 3 {
        return vec![];
    }
    if let Some(needed) = tag_width {
        // Keep equal side columns so a longer number or a narrow Word column
        // doesn't wrap a normal tag like (1.2) or shift the equation off centre.
        let side = (total as f64 * 0.08).round() as i32;
        let side = side.max(needed.min(total / 4));
        return vec![side, total - 2 * side, side];
    }
    if weights.iter().all(|w| *w == weights[0]) {
        weights.fill(2.5);
        for row in t.kids.iter().filter(|x| x.name == "w:tr") {
            let cells: Vec<_> = row.kids.iter().filter(|v| v.name == "w:tc").collect();
            if cells.len() != num {
                continue;
            }
            let bold = if row.has("w:tblHeader") { 1.06 } else { 1. };
            for (weight, cell) in weights.iter_mut().zip(cells) {
                *weight = weight.max((measure(cell) * bold + 1.32).min(24.));
            }
        }
    }
    let sum: f64 = weights.iter().sum();
    let mut cols: Vec<i32> = weights
        .iter()
        .map(|w| (*w * total as f64 / sum).round_ties_even() as i32)
        .collect();
    let max = cols.iter().max().unwrap();
    let widest = cols.iter().position(|n| n == max).unwrap();
    cols[widest] += total - cols.iter().sum::<i32>();
    cols
}
fn zero_indent(pr: &mut X) {
    pr.get("w:ind")
        .set("w:left", 0)
        .set("w:right", 0)
        .set("w:leftChars", 0)
        .set("w:rightChars", 0)
        .set("w:firstLine", 0)
        .set("w:firstLineChars", 0);
}
fn cell_paragraph(p: &mut X, c: &V, head: bool) {
    if let Some(row) = c["tableStyles"].get(usize::from(!head)) {
        imported_paragraph(p.get("w:pPr"), row, c);
        imported_runs(p, row);
        return;
    }
    let pr = p.get("w:pPr");
    if pr.find("w:numPr").is_none() {
        pr.get("w:ind")
            .set("w:left", 0)
            .set("w:right", 0)
            .set("w:firstLine", 0)
            .set("w:firstLineChars", 0);
    }
    let alignment = s(c, if head { "header_align" } else { "cell_align" });
    if alignment != "跟随 Markdown" {
        pr.val("w:jc", align(alignment))
    } else if pr.find("w:jc").is_none() {
        pr.val("w:jc", if head { "center" } else { "left" })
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
        if r.find("w:t").is_none() {
            return;
        }
        let pr = r.get("w:rPr");
        face(
            pr,
            font("cell_font", "font"),
            font("cell_latin", "latin"),
            size(c, "cell"),
        );
        if style.contains("加粗") {
            pr.val("w:b", 1)
        }
        if style.contains("斜体") {
            pr.val("w:i", 1)
        }
        last(pr, "w:sz");
    });
    if book(c) {
        math_text(p, c, Some(size(c, "cell")))
    }
}
fn table_line(side: &mut X, c: &V, inside: bool, size: i32, color: &str) {
    let lines = &c["tableLines"];
    let row = &lines[if inside { "inside" } else { "outer" }];
    let imported = s(lines, "kind") == s(c, "table") && row.is_object();
    let size = if imported { (n(row, "width") * 8.).round() as i32 } else { size };
    let color = if imported { s(row, "color").trim_start_matches('#') } else { color };
    side.set("w:val", "single").set("w:sz", size).set("w:color", color);
}
fn table(t: &mut X, c: &V, total: i32, default: bool, inserting: bool) {
    let tag = equation_tag(t);
    let equation = tag.is_some();
    let template = !default && !equation;
    if template && !inserting {
        if let Some(pref) = t.find("w:tblPr").and_then(|p| p.find("w:tblW")) {
            let value = pref.attr("w:w").parse::<i32>().unwrap_or_default();
            if value > 0
                && match pref.attr("w:type") {
                    "pct" => value <= 5000,
                    "dxa" => value <= total,
                    _ => false,
                }
            {
                return;
            }
        }
    }
    let tag_width = tag.map(|cell| {
        if !inserting {
            return 0;
        }
        let half_points = if default && book(c) { 21 } else { size(c, "size").max(22) };
        (measure(cell) * f64::from(half_points) * 10.).ceil() as i32
    });
    let cols = widths(t, total, tag_width);
    if cols.is_empty() {
        return;
    }
    let pr = t.get("w:tblPr");
    for tag in [
        "w:tblW",
        "w:jc",
        "w:tblCellSpacing",
        "w:tblInd",
        "w:tblLayout",
    ] {
        pr.drop(tag)
    }
    if !template {
        pr.drop("w:tblBorders");
        pr.drop("w:tblCellMar")
    }
    pr.get("w:tblW").set("w:type", "dxa").set("w:w", total);
    pr.val("w:jc", "center");
    for k in ["w:tblCellSpacing", "w:tblInd"] {
        pr.get(k).set("w:type", "dxa").set("w:w", 0);
    }
    let triple = s(c, "table") == "三线表";
    if !template && !equation {
        let border = pr.get("w:tblBorders");
        for edge in [
            "w:top",
            "w:left",
            "w:bottom",
            "w:right",
            "w:insideH",
            "w:insideV",
        ] {
            let side = border.get(edge);
            if s(c, "table") == "普通网格" {
                table_line(side, c, edge.starts_with("w:inside"), 6, "B8C3CF");
            } else if triple && matches!(edge, "w:top" | "w:bottom") {
                table_line(side, c, false, 12, "000000");
            } else {
                side.set("w:val", "nil");
            }
        }
    }
    pr.get("w:tblLayout").set("w:type", "fixed");
    if !template {
        let pad = if triple { 60 } else { 150 };
        for (k, v) in [
            ("w:top", 80),
            ("w:left", pad),
            ("w:bottom", 80),
            ("w:right", pad),
        ] {
            pr.get("w:tblCellMar")
                .get(k)
                .set("w:type", "dxa")
                .set("w:w", if equation { 0 } else { v });
        }
    }
    last(pr, "w:tblLook");
    for (el, width) in t.get("w:tblGrid").kids.iter_mut().zip(&cols) {
        el.set("w:w", width);
    }
    let rows = t.kids.iter().filter(|x| x.name == "w:tr").count();
    for (i, row) in t.kids.iter_mut().filter(|x| x.name == "w:tr").enumerate() {
        let head = row.has("w:tblHeader");
        if default {
            let rp = row.get("w:trPr");
            rp.get("w:cantSplit");
            move_first(rp, "w:cantSplit")
        }
        let mut col = 0usize;
        for cell in row.kids.iter_mut().filter(|x| x.name == "w:tc") {
            let tc = cell.get("w:tcPr");
            let span = tc
                .find("w:gridSpan")
                .and_then(|v| v.attr("w:val").parse().ok())
                .unwrap_or(1usize);
            let end = col.saturating_add(span).min(cols.len());
            tc.get("w:tcW")
                .set("w:type", "dxa")
                .set("w:w", cols[col..end].iter().sum::<i32>());
            move_first(tc, "w:tcW");
            if template {
                col = end;
                continue;
            }
            if !equation && s(c, "table") != "普通网格" {
                tc.drop("w:tcBorders");
                if triple && head && i + 1 < rows {
                    table_line(tc.get("w:tcBorders").get("w:bottom"), c, true, 6, "000000");
                }
            }
            if equation && col == 2 {
                tc.val("w:noWrap", 1)
            }
            let format = c["tableStyles"].get(usize::from(!head)).filter(|_| !equation);
            if let Some(fmt) = format {
                tc.drop("w:shd");
                if let Some(fill) = s(fmt, "fill").strip_prefix('#') {
                    tc.get("w:shd").set("w:val", "clear").set("w:fill", fill);
                }
            }
            tc.val(
                "w:vAlign",
                if equation {
                    "center"
                } else {
                    match format.map_or(s(c, "cell_vertical"), |v| s(v, "vertical")) {
                        "靠上" => "top",
                        "靠下" => "bottom",
                        _ => "center",
                    }
                },
            );
            for p in cell.kids.iter_mut().filter(|x| x.name == "w:p") {
                if default && book(c) {
                    spacing(p.get("w:pPr"), 0, 0, 240, "auto");
                    if equation {
                        small(p, c, false)
                    }
                } else {
                    spacing(p.get("w:pPr"), 0, 0, 420, "atLeast")
                }
                if equation {
                    let pr = p.get("w:pPr");
                    zero_indent(pr);
                    pr.val("w:jc", ["left", "center", "right"][col.min(2)]);
                } else {
                    cell_paragraph(p, c, head)
                }
            }
            col = end;
        }
    }
}

fn references(body: &mut X, prefix: &str) -> Res<()> {
    let mut targets = HashMap::new();
    body.each("w:hyperlink", &mut |l| {
        let key = l.attr("w:anchor").to_owned();
        if key.len() > 6
            && key.starts_with("MDWref")
            && key[6..].chars().all(|x| x.is_ascii_digit())
        {
            // Word silently discards a duplicate bookmark on InsertFile.
            // Rename its REF field and bookmark together for this fragment.
            let key = format!("{prefix}{key}");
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
            .filter(|(k, _)| {
                all.strip_prefix(k.as_str()).is_some_and(|suffix| {
                    suffix.is_empty()
                        || !suffix.starts_with([
                            '0', '1', '2', '3', '4', '5', '6', '7', '8', '9', '.', '-', '－', '．',
                            '–', '—',
                        ])
                })
            })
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
        if equation_tag(t).is_some() {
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
fn first_line(pr: &mut X, c: &V) {
    let indent = pr.get("w:ind");
    indent
        .attrs
        .retain(|(k, _)| !matches!(k.as_str(), "w:hanging" | "w:hangingChars"));
    indent
        .set("w:left", 0)
        .set("w:leftChars", 0)
        .set("w:firstLineChars", n(c, "indent") as i32 * 100)
        .set("w:firstLine", n(c, "indent") as i32 * size(c, "size") * 10);
}
// Only override decimal lists actually used in normal prose, never the
// shared abstract definition (other lists may use it for references).
fn decimal_levels(numbers: &X) -> HashMap<String, X> {
    let mut levels = HashMap::new();
    for def in numbers.kids.iter().filter(|x| x.name == "w:abstractNum") {
        if let Some(level) = def
            .kids
            .iter()
            .find(|x| x.name == "w:lvl" && x.attr("w:ilvl") == "0")
        {
            if level
                .find("w:numFmt")
                .is_some_and(|x| x.attr("w:val") == "decimal")
            {
                levels.insert(def.attr("w:abstractNumId"), level);
            }
        }
    }
    let mut map = HashMap::new();
    for num in numbers.kids.iter().filter(|x| x.name == "w:num") {
        if let Some(level) = num
            .find("w:abstractNumId")
            .and_then(|x| levels.get(x.attr("w:val")))
        {
            map.insert(num.attr("w:numId").to_owned(), (*level).clone());
        }
    }
    map
}
fn level_override(num: &mut X, base: &X, c: &V) {
    let find = num
        .kids
        .iter()
        .position(|v| v.name == "w:lvlOverride" && v.attr("w:ilvl") == "0");
    let i = find.unwrap_or_else(|| {
        let mut local = X::new("w:lvlOverride");
        local.set("w:ilvl", 0);
        num.kids.push(local);
        num.kids.len() - 1
    });
    let local = &mut num.kids[i];
    if local.find("w:lvl").is_none() {
        local.kids.push(base.clone())
    }
    let level = local.get("w:lvl");
    if level.find("w:suff").is_none() {
        let i = level
            .kids
            .iter()
            .position(|v| v.name == "w:lvlText")
            .unwrap_or(level.kids.len());
        level.kids.insert(i, X::new("w:suff"));
    }
    level.val("w:suff", "space");
    first_line(level.get("w:pPr"), c);
    if level.find("w:rPr").is_none() {
        level.kids.push(X::new("w:rPr"))
    }
    latin(level.get("w:rPr").get("w:rFonts"), s(c, "latin"));
}
fn note(text: &str) -> bool {
    let text = text.trim();
    ["式中", "数据来源", "图中数据来源", "表中数据来源"]
        .iter()
        .any(|p| {
            text.strip_prefix(p)
                .is_some_and(|rest| rest.trim_start().starts_with(['：', ':']))
        })
        && text
            .find(['。', '！', '？', '!', '?'])
            .is_none_or(|i| text[i..].chars().count() == 1)
}
fn paragraph(
    p: &mut X,
    c: &V,
    refs: &mut bool,
    first: bool,
    follow: bool,
    levels: &HashMap<String, X>,
    used: &mut std::collections::HashSet<String>,
) {
    let st = p.style().to_owned();
    let text = p.text();
    let plain = text.trim();
    let standalone = p.find("m:oMathPara").is_some();
    let pic = p.has("w:drawing") && plain.is_empty();
    let body = matches!(st.as_str(), "FirstParagraph" | "BodyText" | "Normal");
    if book(c) && st == "Heading1" {
        let title: String = text.split_whitespace().collect();
        *refs = title == "参考文献";
        if c["textStyles"].is_null() && (*refs || title == "致谢") {
            p.each("w:r", &mut |r| r.get("w:rPr").val("w:b", 0))
        }
    }
    if follow && !standalone && !plain.is_empty() && plain.chars().count() <= 60 && !p.has("w:br") {
        p.get("w:pPr").get("w:keepNext");
        p.get("w:pPr").get("w:keepLines");
    }
    let pr = p.get("w:pPr");
    if on(c, "chapter_break") && st == "Heading1" && !first {
        pr.get("w:pageBreakBefore");
    }
    if matches!(st.as_str(), "ImageCaption" | "TableCaption" | "Caption") {
        if let Some(row) = caption_style(c, &st) {
            imported_paragraph(pr, row, c);
        } else {
            pr.val("w:jc", "center");
            zero_indent(pr);
            if book(c) {
                spacing(pr, 80, 80, 240, "auto")
            } else {
                spacing(pr, 80, 80, line(c), "atLeast")
            }
        }
        if st == "TableCaption" {
            pr.get("w:keepNext");
        }
    } else if pic {
        pr.val("w:jc", align(s(c, "align")));
        pr.get("w:spacing")
            .set("w:line", 240)
            .set("w:lineRule", "auto");
        pr.get("w:ind")
            .set("w:firstLine", 0)
            .set("w:firstLineChars", 0);
        pr.get("w:keepNext");
    } else if body && !standalone && pr.find("w:numPr").is_none() && c["textStyles"].is_array() {
        imported_paragraph(pr, &c["textStyles"][0], c);
    } else if book(c)
        && (body || st == "Compact" || st == "Bibliography")
        && !text.is_empty()
        && (*refs || note(&text))
    {
        if *refs {
            spacing(pr, 0, 0, line(c), "exact")
        } else {
            spacing(pr, 0, 0, 240, "auto")
        }
        if pr.find("w:numPr").is_none() {
            let indent = if plain.starts_with("式中") { 2 } else { 0 };
            pr.get("w:ind")
                .set("w:firstLineChars", indent * 100)
                .set("w:firstLine", indent * 210);
            pr.val("w:jc", if *refs { "both" } else { "left" });
        }
        small(p, c, false);
    } else if standalone {
        pr.get("w:keepLines");
        spacing(pr, 100, 100, 240, "auto");
        pr.val("w:jc", "center");
        if book(c) {
            math_text(p, c, Some(21))
        }
    } else if let Some(num) = pr.find("w:numPr") {
        let key = num.find("w:numId").map_or("", |v| v.attr("w:val"));
        let top = num.find("w:ilvl").is_none_or(|v| v.attr("w:val") == "0");
        if !*refs && top && (body || st == "Compact") && levels.contains_key(key) {
            used.insert(key.to_owned());
            first_line(pr, c);
            spacing(pr, 0, after(c), line(c), rule(c));
            pr.val("w:jc", align(s(c, "body_align")));
        } else {
            spacing(pr, 0, 40, 420, "atLeast")
        }
    } else if body && !plain.is_empty() {
        let indent = n(c, "indent") as i32;
        pr.get("w:ind")
            .set("w:firstLineChars", indent * 100)
            .set("w:firstLine", indent * size(c, "size") * 10);
        spacing(pr, 0, after(c), line(c), rule(c));
        if pr.find("w:jc").is_none() {
            pr.val("w:jc", align(s(c, "body_align")))
        }
    }
}
// Word reads both the inline drawing extent and the picture transform.
// Keep them identical. The inputs are in EMUs (635 EMUs per twip).
fn fit_drawings(root: &mut X, max_w: i64, max_h: i64) {
    root.each("w:drawing", &mut |drawing| {
        let mut size = None;
        drawing.each("wp:extent", &mut |v| {
            let w = v.attr("cx").parse::<i64>().unwrap_or(0);
            let h = v.attr("cy").parse::<i64>().unwrap_or(0);
            if w > 0 && h > 0 && (w > max_w || h > max_h) {
                let scale = (max_w as f64 / w as f64).min(max_h as f64 / h as f64);
                let scaled = |n| ((n as f64 * scale).round_ties_even() as i64).max(1);
                let dims = (scaled(w), scaled(h));
                v.set("cx", dims.0).set("cy", dims.1);
                size = Some(dims);
            }
        });
        if let Some((w, h)) = size {
            drawing.each("a:xfrm", &mut |trans| {
                if trans.find("a:ext").is_some() {
                    trans.get("a:ext").set("cx", w).set("cy", h);
                }
            });
        }
    });
}

fn fit_cell_drawings(table: &mut X, max_h: i64) {
    if !table.has("w:drawing") {
        return;
    }
    let padding = |pr: Option<&X>, side, fallback| {
        pr.and_then(|p| p.find(side))
            .and_then(|x| x.attr("w:w").parse::<i64>().ok())
            .unwrap_or(fallback)
    };
    let margins = table.find("w:tblPr").and_then(|p| p.find("w:tblCellMar"));
    let left = padding(margins, "w:left", 108);
    let right = padding(margins, "w:right", 108);
    table.each("w:tc", &mut |cell| {
        let Some(tc) = cell.find("w:tcPr") else { return };
        let tc_mar = tc.find("w:tcMar");
        let width = padding(Some(tc), "w:tcW", 0)
            - padding(tc_mar, "w:left", left)
            - padding(tc_mar, "w:right", right);
        if width > 0 {
            fit_drawings(cell, width * 635, max_h);
        }
    });
}

fn document(
    x: &mut X,
    c: &V,
    default: bool,
    numbers: Option<&mut X>,
    target: Option<&V>,
) -> Res<()> {
    let body = x.get("w:body");
    let mut width = 8306;
    if default {
        let sec = body.get("w:sectPr");
        sec.get("w:pgSz").set("w:w", 11906).set("w:h", 16838);
        if let Some(pitch) = c["gridPitch"].as_u64().filter(|p| (20..=31680).contains(p)) {
            sec.get("w:docGrid").set("w:type", "lines").set("w:linePitch", pitch);
            last(sec, "w:docGrid");
        }
        let margins = sec.get("w:pgMar");
        margins.set("w:header", 850).set("w:footer", 992);
        width = 11906;
        for k in ["top", "bottom", "left", "right", "gutter"] {
            let d = (n(c, k) * 1440. / 2.54).round_ties_even() as i32;
            margins.set(&format!("w:{k}"), d);
            if !matches!(k, "top" | "bottom") {
                width -= d
            }
        }
        math_text(body, c, None);
        let levels = numbers.as_deref().map(decimal_levels).unwrap_or_default();
        let mut used = std::collections::HashSet::new();
        let mut refs = false;
        let first = body
            .kids
            .iter()
            .position(|x| matches!(x.name.as_str(), "w:tbl" | "w:p"));
        for i in 0..body.kids.len() {
            if body.kids[i].name != "w:p" {
                continue;
            }
            let follow = body.kids.get(i + 1).is_some_and(|x| match x.name.as_str() {
                "w:p" => x.find("m:oMathPara").is_some(),
                "w:tbl" => equation_tag(x).is_some(),
                _ => false,
            });
            paragraph(
                &mut body.kids[i],
                c,
                &mut refs,
                Some(i) == first,
                follow,
                &levels,
                &mut used,
            );
        }
        if let Some(numbers) = numbers {
            for num in numbers.kids.iter_mut().filter(|x| x.name == "w:num") {
                let id = num.attr("w:numId");
                if used.contains(id) {
                    level_override(num, &levels[id], c)
                }
            }
        }
    } else if let Some(sec) = body.find("w:sectPr") {
        if let (Some(page), Some(m)) = (sec.find("w:pgSz"), sec.find("w:pgMar")) {
            width = page.attr("w:w").parse::<i32>().unwrap_or(11906)
                - m.attr("w:left").parse::<i32>().unwrap_or(1800)
                - m.attr("w:right").parse::<i32>().unwrap_or(1800)
                - m.attr("w:gutter").parse::<i32>().unwrap_or_default();
        }
    }
    // InsertFile discards the fragment's section. Both ordinary tables and
    // numbered equations need the destination width before calculating cells.
    if let Some(t) = target {
        width = t["widthTwips"].as_i64().and_then(|n| n.try_into().ok()).unwrap_or(width);
    }
    if width <= 0 {
        return Err("页边距过宽，请调整版心".into());
    }
    // Leave room for the picture's line and caption, even on landscape pages.
    let max_h = target.and_then(|t| t["heightTwips"].as_i64())
        .map(|h| (h - 2 * i64::from(line(c).max(240))).max(h / 2) * 635)
        .unwrap_or(i64::MAX);
    if default || target.is_some() {
        let pct = if default { n(c, "image").clamp(1., 100.) as i64 } else { 100 };
        fit_drawings(body, i64::from(width) * 635 * pct / 100, max_h);
    }
    for tbl in body.kids.iter_mut().filter(|v| v.name == "w:tbl") {
        table(tbl, c, width, default, target.is_some());
        if target.is_some() {
            fit_cell_drawings(tbl, max_h);
        }
    }
    references(body, target.map_or("", |t| s(t, "refPrefix")))?;
    if default {
        for p in body.kids.iter_mut().filter(|p| {
            p.name == "w:p" && matches!(p.style(), "ImageCaption" | "TableCaption" | "Caption")
        }) {
            if let Some(row) = caption_style(c, p.style()) {
                imported_runs(p, row)
            } else {
                small(p, c, true)
            }
        }
    }
    Ok(())
}
fn xml(x: &X) -> String {
    let mut data = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    x.dump(&mut data);
    data
}
// Word's InsertFile resolves built-in styles against the destination. Carry
// paragraph and character formatting on the fragment, leaving those styles alone.
fn direct_format(root: &mut X, styles: &X) {
    let defs: HashMap<_, _> = styles
        .kids
        .iter()
        .filter(|st| st.name == "w:style")
        .map(|st| (st.attr("w:styleId"), st))
        .collect();
    root.each("w:p", &mut |p| {
        let mut def = defs.get(p.style()).copied();
        let mut seen = std::collections::HashSet::new();
        let mut rp = X::new("w:rPr");
        while let Some(st) = def {
            if !seen.insert(st.attr("w:styleId")) {
                break;
            }
            if let Some(src) = st.find("w:pPr") {
                let pr = p.get("w:pPr");
                for field in &src.kids {
                    if matches!(
                        field.name.as_str(),
                        "w:spacing"
                            | "w:ind"
                            | "w:jc"
                            | "w:keepNext"
                            | "w:keepLines"
                            | "w:contextualSpacing"
                            | "w:outlineLvl"
                    ) && pr.find(&field.name).is_none()
                    {
                        pr.kids.push(field.clone())
                    }
                }
            }
            if let Some(src) = st.find("w:rPr") {
                for field in &src.kids {
                    if rp.find(&field.name).is_none() {
                        rp.kids.push(field.clone())
                    }
                }
            }
            def = st
                .find("w:basedOn")
                .and_then(|x| defs.get(x.attr("w:val")))
                .copied();
        }
        p.each("w:r", &mut |r| {
            if r.has("w:drawing") || r.has("w:rStyle") {
                return;
            }
            let pr = r.get("w:rPr");
            for field in &rp.kids {
                if field.name == "w:rFonts" {
                    let fonts = pr.get("w:rFonts");
                    for (key, value) in &field.attrs {
                        if fonts.attr(key).is_empty() {
                            fonts.set(key, value);
                        }
                    }
                } else if pr.find(&field.name).is_none() {
                    pr.kids.push(field.clone())
                }
            }
            move_first(pr, "w:rFonts");
        });
    });
}

fn fragment(doc: &mut X, styles: &mut X, target: &V) -> Res<bool> {
    let body = doc.get("w:body");
    body.drop("w:sectPr");
    if !body.has("w:p") && !body.has("w:tbl") {
        return Err("没有可插入的正文".into());
    }
    direct_format(body, styles);
    // Word drops direct spacing when identical to a built-in style in the
    // source, then resolves the style in the destination. Keep only the
    // explicit spacing on the paragraphs in this temporary file.
    for style in &mut styles.kids {
        if style.attr("w:type") == "paragraph" {
            if let Some(pr) = style.kids.iter_mut().find(|x| x.name == "w:pPr") {
                for key in ["w:spacing","w:ind","w:jc","w:contextualSpacing"] {
                    pr.drop(key);
                }
            }
        }
    }
    if on(target, "inline") && body.kids.len() == 1 {
        let p = &mut body.kids[0];
        if p.name == "w:p"
            && matches!(p.style(), "FirstParagraph" | "BodyText" | "Normal")
            && !["w:numPr", "w:drawing", "m:oMathPara", "w:bookmarkStart"]
                .iter()
                .any(|key| p.has(key))
        {
            // A named range omits the trailing paragraph mark in the middle of a sentence.
            let mut begin = X::new("w:bookmarkStart");
            begin.set("w:name", "MDWordFragment").set("w:id", 0);
            let mut end = X::new("w:bookmarkEnd");
            end.set("w:id", 0);
            p.kids.insert(usize::from(p.find("w:pPr").is_some()), begin);
            p.kids.push(end);
            return Ok(true);
        }
    }
    // Split the destination paragraph in Word. A leading empty paragraph
    // here would give the text before the caret the fragment's Normal style.
    Ok(false)
}
pub fn layout(input: &Path, output: &Path, c: &V, default: bool, target: Option<&V>) -> Res<bool> {
    let mut z = ZipArchive::new(File::open(input).map_err(err)?).map_err(err)?;
    let mut dest = ZipWriter::new(File::create(output).map_err(err)?);
    let mut part = |name: &str| -> Res<X> {
        let mut text = String::new();
        z.by_name(name)
            .map_err(err)?
            .read_to_string(&mut text)
            .map_err(err)?;
        X::read(&text)
    };
    let mut doc = part("word/document.xml")?;
    let mut style_root = if default || target.is_some() {
        Some(part("word/styles.xml")?)
    } else {
        None
    };
    if default {
        styles(style_root.as_mut().unwrap(), c);
    }
    let mut numbers =
        if default && doc.has("w:numPr") && z.index_for_name("word/numbering.xml").is_some() {
            let mut raw = String::new();
            z.by_name("word/numbering.xml")
                .map_err(err)?
                .read_to_string(&mut raw)
                .map_err(err)?;
            Some(X::read(&raw)?)
        } else {
            None
        };
    document(&mut doc, c, default, numbers.as_mut(), target)?;
    let inline = if let Some(target) = target {
        fragment(&mut doc, style_root.as_mut().unwrap(), target)?
    } else {
        false
    };
    for i in 0..z.len() {
        let mut file = z.by_index(i).map_err(err)?;
        let name = file.name().to_owned();
        let data = match name.as_str() {
            "word/document.xml" => xml(&doc),
            "word/numbering.xml" if numbers.is_some() => xml(numbers.as_ref().unwrap()),
            "word/styles.xml" if style_root.is_some() => xml(style_root.as_ref().unwrap()),
            "word/settings.xml" if default => {
                let mut data = String::new();
                file.read_to_string(&mut data).map_err(err)?;
                if !data.contains("compatibilityMode") {
                    data=data.replacen("<w:rsids",r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:rsids"#,1)
                }
                data
            }
            _ => {
                dest.raw_copy_file(file).map_err(err)?;
                continue;
            }
        };
        dest.start_file(name, SimpleFileOptions::default())
            .map_err(err)?;
        dest.write_all(data.as_bytes()).map_err(err)?;
    }
    dest.finish().map_err(err)?;
    Ok(inline)
}
