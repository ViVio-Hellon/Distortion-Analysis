//! xlsx の書き出し(Python 版 xlsx_io.py と同じ XML を書く)。

use crate::value::V;
use std::collections::BTreeMap;

pub fn col_letter(mut c: i64) -> String {
    let mut s = String::new();
    while c > 0 {
        let r = (c - 1) % 26;
        c = (c - 1) / 26;
        s.insert(0, (65 + r as u8) as char);
    }
    s
}

pub fn col_index(letters: &str) -> i64 {
    letters.chars().fold(0, |n, ch| n * 26 + (ch as i64 - 64))
}

pub fn split_ref(r: &str) -> Option<(i64, i64)> {
    let letters: String = r.chars().take_while(|c| c.is_ascii_uppercase()).collect();
    let rest = &r[letters.len()..];
    if letters.is_empty() || rest.is_empty() || !rest.chars().all(|c| c.is_ascii_digit()) {
        return None;
    }
    Some((rest.parse().ok()?, col_index(&letters)))
}

/// xml.sax.saxutils.escape
pub fn escape(s: &str) -> String {
    s.replace('&', "&amp;").replace('>', "&gt;").replace('<', "&lt;")
}

pub fn escape_q(s: &str) -> String {
    escape(s).replace('"', "&quot;")
}

/// Python の str(数値)(int はそのまま、float は repr)
pub fn pnum(v: &V) -> String {
    match v {
        V::Int(i) => i.to_string(),
        V::Num(f) => crate::pyjson::float_repr(*f),
        o => crate::vba::py_str(o),
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Style {
    pub bold: bool,
    pub size: V,
    pub color: String,
    pub fill: String,
    pub border: bool,
    pub num_fmt: String,
    pub align: String,
    pub wrap: bool,
    pub font: String,
    pub underline: bool,
    pub edges: Vec<String>,
    pub diag_up: bool,
    pub valign: String,
}

impl Default for Style {
    fn default() -> Self {
        Style {
            bold: false,
            size: V::Num(11.0),
            color: String::new(),
            fill: String::new(),
            border: false,
            num_fmt: String::new(),
            align: String::new(),
            wrap: false,
            font: "Meiryo UI".into(),
            underline: false,
            edges: Vec::new(),
            diag_up: false,
            valign: String::new(),
        }
    }
}

#[derive(Clone, Debug)]
pub struct XSheet {
    pub name: String,
    pub cells: BTreeMap<(i64, i64), (V, Style)>,
    pub col_widths: Vec<(i64, V)>,
    pub merges: Vec<String>,
    pub landscape: bool,
    pub fit_one_page: bool,
    pub print_area: String,
    pub header_left: String,
    pub header_right: String,
    pub hidden_cols: Vec<i64>,
    /// left right top bottom header footer(inch)
    pub margins: Vec<(String, V)>,
    pub row_heights: Vec<(i64, V)>,
    pub scale: i64,
    pub center_h: bool,
    pub shapes: Vec<serde_json::Value>,
}

impl XSheet {
    pub fn new(name: &str) -> XSheet {
        XSheet {
            name: name.chars().take(31).collect(),
            cells: BTreeMap::new(),
            col_widths: Vec::new(),
            merges: Vec::new(),
            landscape: true,
            fit_one_page: true,
            print_area: String::new(),
            header_left: String::new(),
            header_right: String::new(),
            hidden_cols: Vec::new(),
            margins: Vec::new(),
            row_heights: Vec::new(),
            scale: 0,
            center_h: false,
            shapes: Vec::new(),
        }
    }
    pub fn set(&mut self, r: i64, c: i64, v: V, st: Option<Style>) {
        self.cells.insert((r, c), (v, st.unwrap_or_default()));
    }
    pub fn set_ref(&mut self, r: &str, v: V, st: Option<Style>) {
        let (rr, cc) = split_ref(r).expect("番地");
        self.set(rr, cc, v, st);
    }
    pub fn col_width(&mut self, c: i64, w: V) {
        match self.col_widths.iter_mut().find(|x| x.0 == c) {
            Some(x) => x.1 = w,
            None => self.col_widths.push((c, w)),
        }
    }
    pub fn row_height(&mut self, r: i64, h: V) {
        match self.row_heights.iter_mut().find(|x| x.0 == r) {
            Some(x) => x.1 = h,
            None => self.row_heights.push((r, h)),
        }
    }
}

pub fn file_format_code(f: &str) -> String {
    let mut s = f.to_string();
    for (ja, en) in [("赤", "Red"), ("青", "Blue"), ("黒", "Black"), ("緑", "Green"), ("白", "White"), ("黄", "Yellow"), ("紫", "Magenta"), ("水", "Cyan")] {
        s = s.replace(&format!("[{ja}]"), &format!("[{en}]"));
    }
    s
}

fn emu(v: &serde_json::Value) -> i64 {
    let f = v.as_f64().unwrap_or(0.0) * 12700.0;
    crate::vba::py_round(f) as i64
}

fn drawing_xml(shapes: &[serde_json::Value]) -> String {
    let mut parts = String::new();
    for (i, sp) in shapes.iter().enumerate() {
        let g = |k: &str| sp.get(k).cloned().unwrap_or(serde_json::Value::Null);
        let text = escape(&match g("text") {
            serde_json::Value::Null => String::new(),
            v => crate::pyval::py_str(&v),
        });
        let size = crate::vba::py_round(g("size").as_f64().unwrap_or(11.0) * 100.0) as i64;
        let font = escape(sp.get("font").and_then(|v| v.as_str()).unwrap_or("Meiryo UI"));
        let run = if !text.is_empty() {
            format!(
                "<a:p><a:pPr algn=\"ctr\"/><a:r><a:rPr lang=\"ja-JP\" sz=\"{size}\" b=\"{}\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:latin typeface=\"{font}\"/><a:ea typeface=\"{font}\"/></a:rPr><a:t>{text}</a:t></a:r></a:p>",
                if crate::pyval::truthy(&g("bold")) { 1 } else { 0 }
            )
        } else {
            "<a:p><a:pPr algn=\"ctr\"/></a:p>".into()
        };
        let name = sp.get("name").and_then(|v| v.as_str()).map(|s| s.to_string()).unwrap_or_else(|| format!("図形 {}", i + 1));
        let line = (sp.get("line").and_then(|v| v.as_f64()).unwrap_or(1.5) * 12700.0).trunc() as i64;
        let (l, t, w, h) = (emu(&g("left")), emu(&g("top")), emu(&g("width")), emu(&g("height")));
        parts.push_str(&format!(
            "<xdr:absoluteAnchor><xdr:pos x=\"{l}\" y=\"{t}\"/><xdr:ext cx=\"{w}\" cy=\"{h}\"/><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{}\" name=\"{}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"{l}\" y=\"{t}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:ln w=\"{line}\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/>{run}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>",
            i + 2,
            escape(&name)
        ));
    }
    format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">{parts}</xdr:wsDr>")
}

#[derive(Default)]
pub struct Workbook {
    pub sheets: Vec<XSheet>,
}

const HDR: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

impl Workbook {
    pub fn add_sheet(&mut self, name: &str) -> &mut XSheet {
        self.sheets.push(XSheet::new(name));
        self.sheets.last_mut().unwrap()
    }

    /// 部品の名前と中身(Python と同じ順)
    pub fn parts(&self) -> Vec<(String, String)> {
        let mut styles: Vec<Style> = vec![Style::default()];
        fn sid(styles: &mut Vec<Style>, st: &Style) -> usize {
            if let Some(i) = styles.iter().position(|x| x == st) {
                return i;
            }
            styles.push(st.clone());
            styles.len() - 1
        }
        let mut shared: Vec<String> = Vec::new();
        let mut shared_idx: std::collections::HashMap<String, usize> = std::collections::HashMap::new();
        let mut sheet_xml = Vec::new();
        for sh in &self.sheets {
            let mut rows: BTreeMap<i64, Vec<String>> = BTreeMap::new();
            for ((r, c), (v, st)) in &sh.cells {
                let rf = format!("{}{}", col_letter(*c), r);
                let mut s = sid(&mut styles, st);
                let cell = match v {
                    V::Empty => format!("<c r=\"{rf}\" s=\"{s}\"/>"),
                    V::Str(t) if t.is_empty() => format!("<c r=\"{rf}\" s=\"{s}\"/>"),
                    V::Bool(b) => format!("<c r=\"{rf}\" s=\"{s}\" t=\"b\"><v>{}</v></c>", *b as i64),
                    V::Int(i) => format!("<c r=\"{rf}\" s=\"{s}\"><v>{}</v></c>", crate::pyjson::float_repr(*i as f64)),
                    V::Num(f) => format!("<c r=\"{rf}\" s=\"{s}\"><v>{}</v></c>", crate::pyjson::float_repr(*f)),
                    V::Dt(_) | V::Time(_) => {
                        if st.num_fmt.is_empty() {
                            let mut st2 = st.clone();
                            st2.num_fmt = match v {
                                V::Time(_) => "h:mm".into(),
                                V::Dt(d) => {
                                    use chrono::Timelike;
                                    if d.hour() != 0 || d.minute() != 0 {
                                        "yyyy/m/d h:mm".into()
                                    } else {
                                        "yyyy/m/d".into()
                                    }
                                }
                                _ => unreachable!(),
                            };
                            s = sid(&mut styles, &st2);
                        }
                        format!("<c r=\"{rf}\" s=\"{s}\"><v>{}</v></c>", crate::pyjson::float_repr(crate::vba::to_serial(v).unwrap_or(0.0)))
                    }
                    V::Str(t) => {
                        let idx = *shared_idx.entry(t.clone()).or_insert_with(|| {
                            shared.push(t.clone());
                            shared.len() - 1
                        });
                        format!("<c r=\"{rf}\" s=\"{s}\" t=\"s\"><v>{idx}</v></c>")
                    }
                };
                rows.entry(*r).or_default().push(cell);
            }
            let mut col_keys: Vec<i64> = sh.col_widths.iter().map(|x| x.0).chain(sh.hidden_cols.iter().cloned()).collect();
            col_keys.sort();
            col_keys.dedup();
            let cols = if col_keys.is_empty() {
                String::new()
            } else {
                let mut o = String::from("<cols>");
                for c in &col_keys {
                    let w = sh.col_widths.iter().find(|x| x.0 == *c);
                    o.push_str(&format!(
                        "<col min=\"{c}\" max=\"{c}\" width=\"{}\"{}{}/>",
                        w.map(|x| pnum(&x.1)).unwrap_or_else(|| "9".into()),
                        if w.is_some() { " customWidth=\"1\"" } else { "" },
                        if sh.hidden_cols.contains(c) { " hidden=\"1\"" } else { "" }
                    ));
                }
                o.push_str("</cols>");
                o
            };
            for (r, _) in &sh.row_heights {
                rows.entry(*r).or_default();
            }
            let body: String = rows
                .iter()
                .map(|(r, cs)| {
                    let ht = sh.row_heights.iter().find(|x| x.0 == *r).map(|x| format!(" ht=\"{}\" customHeight=\"1\"", pnum(&x.1))).unwrap_or_default();
                    format!("<row r=\"{r}\"{ht}>{}</row>", cs.concat())
                })
                .collect();
            let merges = if sh.merges.is_empty() {
                String::new()
            } else {
                format!("<mergeCells count=\"{}\">{}</mergeCells>", sh.merges.len(), sh.merges.iter().map(|m| format!("<mergeCell ref=\"{m}\"/>")).collect::<String>())
            };
            let fit = if sh.fit_one_page { "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>" } else { "" };
            let orient = if sh.landscape { "landscape" } else { "portrait" };
            let mut m: Vec<(String, V)> = [("left", 0.25), ("right", 0.25), ("top", 0.5), ("bottom", 0.3), ("header", 0.3), ("footer", 0.3)].iter().map(|(k, v)| (k.to_string(), V::Num(*v))).collect();
            for (k, v) in &sh.margins {
                if let Some(x) = m.iter_mut().find(|x| &x.0 == k) {
                    x.1 = v.clone();
                }
            }
            let mg = |k: &str| pnum(&m.iter().find(|x| x.0 == k).unwrap().1);
            let setup = format!(
                "{}<pageMargins left=\"{}\" right=\"{}\" top=\"{}\" bottom=\"{}\" header=\"{}\" footer=\"{}\"/><pageSetup paperSize=\"9\"{} orientation=\"{orient}\"{}/>",
                if sh.center_h { "<printOptions horizontalCentered=\"1\"/>" } else { "" },
                mg("left"),
                mg("right"),
                mg("top"),
                mg("bottom"),
                mg("header"),
                mg("footer"),
                if sh.scale != 0 && !sh.fit_one_page { format!(" scale=\"{}\"", sh.scale) } else { String::new() },
                if sh.fit_one_page { " fitToWidth=\"1\" fitToHeight=\"1\"" } else { "" }
            );
            let hf = if !sh.header_left.is_empty() || !sh.header_right.is_empty() {
                format!(
                    "<headerFooter><oddHeader>{}{}</oddHeader></headerFooter>",
                    if sh.header_left.is_empty() { String::new() } else { format!("&amp;L{}", escape(&sh.header_left)) },
                    if sh.header_right.is_empty() { String::new() } else { format!("&amp;R{}", escape(&sh.header_right)) }
                )
            } else {
                String::new()
            };
            sheet_xml.push(format!(
                "{HDR}<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">{fit}{cols}<sheetData>{body}</sheetData>{merges}{setup}{hf}{}</worksheet>",
                if sh.shapes.is_empty() { "" } else { "<drawing r:id=\"rId1\"/>" }
            ));
        }

        // styles.xml
        let mut fmts: Vec<(String, usize)> = Vec::new();
        for st in &styles {
            let f = file_format_code(&st.num_fmt);
            if !st.num_fmt.is_empty() && !fmts.iter().any(|x| x.0 == f) {
                let n = 164 + fmts.len();
                fmts.push((f, n));
            }
        }
        let mut fonts: Vec<String> = Vec::new();
        let mut fills: Vec<String> = vec!["<fill><patternFill patternType=\"none\"/></fill>".into(), "<fill><patternFill patternType=\"gray125\"/></fill>".into()];
        let mut borders: Vec<String> = vec![
            "<border><left/><right/><top/><bottom/><diagonal/></border>".into(),
            "<border><left style=\"thin\"><color auto=\"1\"/></left><right style=\"thin\"><color auto=\"1\"/></right><top style=\"thin\"><color auto=\"1\"/></top><bottom style=\"thin\"><color auto=\"1\"/></bottom><diagonal/></border>".into(),
        ];
        let mut xfs: Vec<String> = Vec::new();
        for st in &styles {
            let border_id = if st.border {
                1
            } else if st.edges.is_empty() && !st.diag_up {
                0
            } else {
                let mut e = st.edges.clone();
                e.resize(4.max(e.len()), String::new());
                let side = |tag: &str, w: &str| if w.is_empty() { format!("<{tag}/>") } else { format!("<{tag} style=\"{w}\"><color auto=\"1\"/></{tag}>") };
                let x = format!(
                    "<border{}>{}{}{}{}{}</border>",
                    if st.diag_up { " diagonalUp=\"1\"" } else { "" },
                    side("left", &e[0]),
                    side("right", &e[1]),
                    side("top", &e[2]),
                    side("bottom", &e[3]),
                    if st.diag_up { "<diagonal style=\"thin\"><color auto=\"1\"/></diagonal>" } else { "<diagonal/>" }
                );
                match borders.iter().position(|b| *b == x) {
                    Some(i) => i,
                    None => {
                        borders.push(x);
                        borders.len() - 1
                    }
                }
            };
            let font = format!(
                "<font>{}{}<sz val=\"{}\"/>{}<name val=\"{}\"/><family val=\"3\"/><charset val=\"128\"/></font>",
                if st.bold { "<b/>" } else { "" },
                if st.underline { "<u/>" } else { "" },
                pnum(&st.size),
                if st.color.is_empty() { String::new() } else { format!("<color rgb=\"FF{}\"/>", st.color) },
                escape(&st.font)
            );
            let font_id = match fonts.iter().position(|f| *f == font) {
                Some(i) => i,
                None => {
                    fonts.push(font);
                    fonts.len() - 1
                }
            };
            let mut fill_id = 0;
            if !st.fill.is_empty() {
                let fill = format!("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF{}\"/><bgColor indexed=\"64\"/></patternFill></fill>", st.fill);
                fill_id = match fills.iter().position(|f| *f == fill) {
                    Some(i) => i,
                    None => {
                        fills.push(fill);
                        fills.len() - 1
                    }
                };
            }
            let align = if !st.align.is_empty() || st.wrap || !st.valign.is_empty() {
                format!(
                    "<alignment{} vertical=\"{}\"{}/>",
                    if st.align.is_empty() { String::new() } else { format!(" horizontal=\"{}\"", st.align) },
                    if st.valign.is_empty() { "center" } else { &st.valign },
                    if st.wrap { " wrapText=\"1\"" } else { "" }
                )
            } else {
                String::new()
            };
            let nf = fmts.iter().find(|x| x.0 == file_format_code(&st.num_fmt)).map(|x| x.1).unwrap_or(0);
            xfs.push(format!(
                "<xf numFmtId=\"{nf}\" fontId=\"{font_id}\" fillId=\"{fill_id}\" borderId=\"{border_id}\" xfId=\"0\"{}{}",
                if st.num_fmt.is_empty() { "" } else { " applyNumberFormat=\"1\"" },
                if align.is_empty() { "/>".to_string() } else { format!(" applyAlignment=\"1\">{align}</xf>") }
            ));
        }
        let styles_xml = format!(
            "{HDR}<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{}<fonts count=\"{}\">{}</fonts><fills count=\"{}\">{}</fills><borders count=\"{}\">{}</borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"{}\">{}</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>",
            if fmts.is_empty() {
                String::new()
            } else {
                format!("<numFmts count=\"{}\">{}</numFmts>", fmts.len(), fmts.iter().map(|(f, i)| format!("<numFmt numFmtId=\"{i}\" formatCode=\"{}\"/>", escape_q(f))).collect::<String>())
            },
            fonts.len(),
            fonts.concat(),
            fills.len(),
            fills.concat(),
            borders.len(),
            borders.concat(),
            xfs.len(),
            xfs.concat()
        );
        let sst = format!(
            "{HDR}<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{n}\" uniqueCount=\"{n}\">{}</sst>",
            shared.iter().map(|t| format!("<si><t xml:space=\"preserve\">{}</t></si>", escape(t))).collect::<String>(),
            n = shared.len()
        );
        let wb_sheets: String = self.sheets.iter().enumerate().map(|(i, s)| format!("<sheet name=\"{}\" sheetId=\"{}\" r:id=\"rId{}\"/>", escape_q(&s.name), i + 1, i + 1)).collect();
        let names: Vec<(usize, &XSheet)> = self.sheets.iter().enumerate().filter(|(_, s)| !s.print_area.is_empty()).collect();
        let defined = if names.is_empty() {
            String::new()
        } else {
            format!(
                "<definedNames>{}</definedNames>",
                names.iter().map(|(i, s)| format!("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"{i}\">'{}'!{}</definedName>", escape(&s.name), s.print_area)).collect::<String>()
            )
        };
        let workbook = format!("{HDR}<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>{wb_sheets}</sheets>{defined}</workbook>");
        let n = self.sheets.len();
        let wb_rels = format!(
            "{HDR}<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{}<Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>",
            (0..n).map(|i| format!("<Relationship Id=\"rId{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{}.xml\"/>", i + 1, i + 1)).collect::<String>(),
            n + 1,
            n + 2
        );
        let content_types = format!(
            "{HDR}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>{}<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/><Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>{}</Types>",
            (0..n).map(|i| format!("<Override PartName=\"/xl/worksheets/sheet{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>", i + 1)).collect::<String>(),
            self.sheets.iter().enumerate().filter(|(_, s)| !s.shapes.is_empty()).map(|(i, _)| format!("<Override PartName=\"/xl/drawings/drawing{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>", i + 1)).collect::<String>()
        );
        let rels = format!("{HDR}<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
        let mut out = vec![
            ("[Content_Types].xml".to_string(), content_types),
            ("_rels/.rels".into(), rels),
            ("xl/workbook.xml".into(), workbook),
            ("xl/_rels/workbook.xml.rels".into(), wb_rels),
            ("xl/styles.xml".into(), styles_xml),
            ("xl/sharedStrings.xml".into(), sst),
        ];
        for (i, x) in sheet_xml.into_iter().enumerate() {
            out.push((format!("xl/worksheets/sheet{}.xml", i + 1), x));
        }
        for (i, s) in self.sheets.iter().enumerate() {
            if !s.shapes.is_empty() {
                out.push((
                    format!("xl/worksheets/_rels/sheet{}.xml.rels", i + 1),
                    format!("{HDR}<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing{}.xml\"/></Relationships>", i + 1),
                ));
                out.push((format!("xl/drawings/drawing{}.xml", i + 1), drawing_xml(&s.shapes)));
            }
        }
        out
    }

    pub fn to_bytes(&self) -> Vec<u8> {
        use std::io::Write;
        let mut buf = std::io::Cursor::new(Vec::new());
        {
            let mut z = zip::ZipWriter::new(&mut buf);
            let opt = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
            for (name, body) in self.parts() {
                z.start_file(name, opt).unwrap();
                z.write_all(body.as_bytes()).unwrap();
            }
            z.finish().unwrap();
        }
        buf.into_inner()
    }

    /// 一時ファイルに書いてから置き換える
    pub fn save(&self, path: &str) -> std::io::Result<()> {
        let t0 = std::time::Instant::now();
        let r = (|| {
            let dir = crate::pypath::dirname(path);
            std::fs::create_dir_all(if dir.is_empty() { "." } else { &dir })?;
            let data = self.to_bytes();
            let tmp = format!("{path}.tmp");
            std::fs::write(&tmp, data)?;
            std::fs::rename(&tmp, path)
        })();
        if let Err(e) = &r {
            crate::logs::save_failed(path, &e.to_string(), "Excel");
            return r;
        }
        let cells: usize = self.sheets.iter().map(|s| s.cells.len()).sum();
        crate::logs::data_saved(path, &format!("{}シート {}セル", self.sheets.len(), cells), t0.elapsed().as_secs_f64(), "Excel");
        Ok(())
    }
}
