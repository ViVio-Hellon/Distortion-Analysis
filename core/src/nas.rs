//! 検査機が NAS へ出すファイルの読み込み(Python 版 nas_data.py・jyouban.py と同じ)。

use crate::router::ApiError;
use crate::value::V;
use crate::vba;
use std::path::Path;
use std::time::Instant;

/// 検査機のテキストを読む。BOM があれば UTF-8、なければ CP932(読めなければ UTF-8)
pub fn read_text(path: &str) -> std::io::Result<String> {
    let t0 = Instant::now();
    let raw = std::fs::read(path)?;
    let text = decode(&raw);
    let n = text.matches('\n').count() + if !text.is_empty() && !text.ends_with('\n') { 1 } else { 0 };
    crate::logs::data_read(path, &format!("{n}行"), t0.elapsed().as_secs_f64(), "検査データ");
    Ok(text)
}

pub fn decode(raw: &[u8]) -> String {
    if raw.starts_with(b"\xef\xbb\xbf") {
        return String::from_utf8_lossy(&raw[3..]).to_string();
    }
    decode_cp932(raw).unwrap_or_else(|| String::from_utf8_lossy(raw).to_string())
}

/// CP932 で読む(読めない字があれば None)
pub fn decode_cp932(raw: &[u8]) -> Option<String> {
    let (s, _, bad) = encoding_rs::SHIFT_JIS.decode(raw);
    if bad {
        None
    } else {
        Some(s.into_owned())
    }
}

/// CP932 で読む(読めない字は置き換え。errors="replace")
pub fn decode_cp932_lossy(raw: &[u8]) -> String {
    encoding_rs::SHIFT_JIS.decode(raw).0.into_owned()
}

pub fn encode_cp932(s: &str) -> Vec<u8> {
    encoding_rs::SHIFT_JIS.encode(s).0.into_owned()
}

/// 補助2 `ReadCSVFile` と同じ読み方
pub fn vba_read_csv(path: &str) -> Result<Vec<Vec<Option<String>>>, String> {
    let text = read_text(path).map_err(|e| e.to_string())?;
    let t = text.replace('\r', "");
    let lines: Vec<&str> = t.split('\n').filter(|ln| !ln.trim_matches(' ').is_empty()).collect();
    if lines.is_empty() {
        return Err(format!("データがありません: {path}"));
    }
    let ncol = lines[0].split(',').count();
    Ok(lines
        .iter()
        .map(|ln| {
            let items: Vec<&str> = ln.split(',').collect();
            if items.len() == ncol {
                items.iter().map(|it| Some(it.replace(['"', '\''], ""))).collect()
            } else {
                vec![None; ncol]
            }
        })
        .collect())
}

/// 補助2 `GetCSVRowCount`(CR か CRLF で区切る行数)
pub fn vba_line_count(path: &str) -> usize {
    let Ok(raw) = std::fs::read(path) else { return 0 };
    if raw.is_empty() {
        return 0;
    }
    let mut text = Vec::with_capacity(raw.len());
    let mut i = 0;
    while i < raw.len() {
        if raw[i] == b'\r' && i + 1 < raw.len() && raw[i + 1] == b'\n' {
            text.push(b'\r');
            i += 2;
        } else {
            text.push(raw[i]);
            i += 1;
        }
    }
    let mut parts: Vec<&[u8]> = text.split(|b| *b == b'\r').collect();
    if parts.last().map(|p| p.is_empty()).unwrap_or(false) {
        parts.pop();
    }
    parts.len()
}

/// CSV を `Workbooks.Open` で開いたときのセル値(行ごと)
pub fn csv_rows_as_cells(path: &str) -> std::io::Result<Vec<Vec<V>>> {
    let text = read_text(path)?;
    let t = text.replace("\r\n", "\n").replace('\r', "\n");
    let mut rows: Vec<Vec<V>> = t.split('\n').map(|ln| if ln.is_empty() { Vec::new() } else { ln.split(',').map(vba::csv_cell).collect() }).collect();
    while rows.last().map(|r| r.is_empty()).unwrap_or(false) {
        rows.pop();
    }
    Ok(rows)
}

// ---------------------------------------------------------------------------
// ロット一覧(DIRINFO2)
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
pub struct LotEntry {
    pub folder_raw: String,
    pub lot: String,
    pub date_text: String,
    pub folder: String,
    pub label: String,
}

impl LotEntry {
    pub fn lot8(&self) -> String {
        self.lot.chars().take(8).collect()
    }
    /// e.__dict__ と同じ並び
    pub fn to_json(&self) -> serde_json::Value {
        serde_json::json!({"folder_raw": self.folder_raw, "lot": self.lot, "date_text": self.date_text, "folder": self.folder, "label": self.label})
    }
}

fn numeric_lt(text: &str, limit: f64) -> bool {
    let v = V::s(text);
    if vba::is_numeric(&v) {
        vba::to_double(&v).map(|x| x < limit).unwrap_or(false)
    } else {
        false
    }
}

fn folder_name(folder_raw: &str, lot: &str, test_mode: bool) -> String {
    let n = folder_raw.chars().count();
    if numeric_lt(folder_raw, 10.0) {
        return if n < 3 { format!("00{folder_raw}") } else { folder_raw.to_string() };
    }
    if numeric_lt(lot, 100.0) {
        if !test_mode {
            return if n == 2 { format!("0{folder_raw}") } else { folder_raw.to_string() };
        }
        return if n < 2 { format!("00{folder_raw}") } else { folder_raw.to_string() };
    }
    folder_raw.to_string()
}

/// 補助2 `SortArray(…, 2, True, vbDate)` = 3列目の日付で降順の安定ソート
pub fn sort_desc_by_date(rows: &mut [Vec<Option<String>>]) {
    let key = |r: &Vec<Option<String>>| -> f64 {
        match r.get(2).cloned().flatten() {
            Some(v) if !v.is_empty() => vba::parse_vba_datetime(&V::Str(v)).and_then(|d| vba::to_serial(&V::Dt(d))).unwrap_or(0.0),
            _ => 0.0,
        }
    };
    rows.sort_by(|a, b| key(b).partial_cmp(&key(a)).unwrap_or(std::cmp::Ordering::Equal));
}

/// `ロットのindex作成`
pub fn list_lots(data_dir: &str, test_mode: bool) -> Result<Vec<LotEntry>, String> {
    let mut rows = vba_read_csv(&crate::pypath::join(data_dir, "DIRINFO2.csv"))?;
    sort_desc_by_date(&mut rows);
    let mut out = Vec::new();
    for r in rows {
        if r.first().map(|x| x.is_none()).unwrap_or(true) {
            continue;
        }
        let get = |i: usize| r.get(i).cloned().flatten().unwrap_or_default();
        let (folder_raw, lot, date_text) = (get(0), get(1), get(2));
        if date_text.is_empty() {
            continue;
        }
        let first: String = lot.chars().take(1).collect();
        let first_is_num = !first.is_empty() && vba::is_numeric(&V::s(first.clone()));
        if test_mode != first_is_num {
            continue;
        }
        let folder = folder_name(&folder_raw, &lot, test_mode);
        if !Path::new(&crate::pypath::join_all(&[data_dir, &folder, "P001"])).is_dir() {
            continue;
        }
        let shown: String = if test_mode { lot.clone() } else { lot.chars().take(8).collect() };
        let label = format!("[{folder_raw}]  {date_text}  {shown}");
        out.push(LotEntry { folder_raw, lot, date_text, folder, label });
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// ロットの中身
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
pub struct LotInfo {
    pub fields: Vec<String>,
}

impl LotInfo {
    pub fn get(&self, i: usize) -> String {
        self.fields.get(i).cloned().unwrap_or_default()
    }
    pub fn material(&self) -> String {
        self.get(8)
    }
    pub fn temper(&self) -> String {
        self.get(9)
    }
    pub fn thickness_text(&self) -> String {
        vba::format_fixed(&V::s(self.get(10)), 3)
    }
    pub fn width_text(&self) -> String {
        vba::format_fixed(&V::s(self.get(11)), 1)
    }
    pub fn length_text(&self) -> String {
        vba::format_fixed(&V::s(self.get(12)), 1)
    }
    /// `LOTINFO読込` の LOTINFO(a)(1始まり)
    pub fn cell(&self, a: usize) -> V {
        vba::csv_cell(&self.get(a.saturating_sub(1)))
    }
}

pub fn read_lotinfo(path: &str) -> std::io::Result<LotInfo> {
    let text = read_text(path)?;
    let t = text.replace("\r\n", "\n").replace('\r', "\n");
    let first = t.split('\n').next().unwrap_or("");
    Ok(LotInfo { fields: first.split(',').map(|s| s.to_string()).collect() })
}

/// `ITAINFO読込2` の板名
pub fn plate_name_for(n: &V) -> String {
    let s = match n {
        V::Str(s) => s.clone(),
        other => vba::general_text(other),
    };
    match vba::to_double(n) {
        Ok(v) => {
            if v < 10.0 {
                format!("P00{s}")
            } else {
                format!("P0{s}")
            }
        }
        Err(_) => String::new(),
    }
}

pub struct LotState {
    pub has_itainfo: bool,
    pub plate_count_label: String,
    pub plates: Vec<String>,
    pub lotinfo: Option<LotInfo>,
}

pub fn lot_state(data_dir: &str, entry: &LotEntry) -> LotState {
    let base = crate::pypath::join(data_dir, &entry.folder);
    let itainfo = crate::pypath::join(&base, "ITAINFO.csv");
    let lotinfo = crate::pypath::join(&base, "LOTINFO.csv");
    let has_ita = Path::new(&itainfo).is_file();
    let mut plates = Vec::new();
    let mut count = String::new();
    if has_ita {
        count = vba_line_count(&itainfo).to_string();
        for a in 1..=50 {
            let p = format!("P0{a:02}");
            if Path::new(&crate::pypath::join(&base, &p)).is_dir() {
                plates.push(p);
            }
        }
    }
    let li = if Path::new(&lotinfo).is_file() { read_lotinfo(&lotinfo).ok() } else { None };
    LotState { has_itainfo: has_ita, plate_count_label: count, plates, lotinfo: li }
}

pub struct PlateState {
    pub plate: String,
    pub has_jyouban: bool,
    pub has_itaatsu: bool,
    pub has_freesori: bool,
    pub work_period: String,
    pub work_seconds: String,
}

impl PlateState {
    pub fn to_json(&self) -> serde_json::Value {
        serde_json::json!({"plate": self.plate, "has_jyouban": self.has_jyouban, "has_itaatsu": self.has_itaatsu,
            "has_freesori": self.has_freesori, "work_period": self.work_period, "work_seconds": self.work_seconds})
    }
}

fn cell_at(rows: &[Vec<V>], r: i64, c: usize) -> V {
    if r < 0 || r as usize >= rows.len() {
        return V::Empty;
    }
    rows[r as usize].get(c).cloned().unwrap_or(V::Empty)
}

fn last_row_col_a(rows: &[Vec<V>]) -> usize {
    for i in (0..rows.len()).rev() {
        if !cell_at(rows, i as i64, 0).is_blank() {
            return i + 1;
        }
    }
    0
}

fn cstr(v: &V) -> String {
    match v {
        V::Dt(d) => vba::vba_cstr_datetime(d),
        other => vba::general_text(other),
    }
}

/// `ComboBox3_Change` 相当
pub fn plate_state(data_dir: &str, entry: &LotEntry, plate: &str) -> PlateState {
    let base = crate::pypath::join(data_dir, &entry.folder);
    let pdir = crate::pypath::join(&base, plate);
    let f = |n: &str| Path::new(&crate::pypath::join(&pdir, n)).is_file();
    let mut st = PlateState {
        plate: plate.to_string(),
        has_jyouban: f("JYOUBAN.csv"),
        has_itaatsu: f("ITAATSU.csv"),
        has_freesori: f("FREESORI.csv"),
        work_period: String::new(),
        work_seconds: String::new(),
    };
    let itainfo = crate::pypath::join(&base, "ITAINFO.csv");
    if Path::new(&itainfo).is_file() {
        let rows = csv_rows_as_cells(&itainfo).unwrap_or_default();
        let max_row = last_row_col_a(&rows);
        for i in 0..max_row {
            let c1 = cell_at(&rows, i as i64, 0);
            if plate_name_for(&c1) == plate {
                let (start, end) = (cell_at(&rows, i as i64, 7), cell_at(&rows, i as i64, 8));
                st.work_period = format!("{}　～　{}", cstr(&start), cstr(&end));
                let calc = || -> Result<String, String> {
                    let ds = vba::to_double(&end)? - vba::to_double(&start)?;
                    let first_start = vba::to_double(&cell_at(&rows, 0, 7))?;
                    let last_end = vba::to_double(&cell_at(&rows, max_row as i64 - 1, 8))?;
                    Ok(format!(
                        "{}秒 ({}分)  (ロット作業時間 {}日/ﾛｯﾄ) ",
                        vba::format_fixed_f(ds * 24.0 * 60.0 * 60.0, 0),
                        vba::format_fixed_f(ds * 24.0 * 60.0, 1),
                        vba::format_fixed_f(last_end - first_start, 1)
                    ))
                };
                st.work_seconds = calc().unwrap_or_default();
            }
        }
    }
    st
}

/// `ITAINFO読込3`: ITAINFO(a, b) = Cells(a, b)(a=1..最終行, b=1..40)
pub fn read_itainfo_cells(path: &str) -> std::io::Result<Vec<Vec<V>>> {
    let rows = csv_rows_as_cells(path)?;
    let n = last_row_col_a(&rows);
    Ok((0..n).map(|i| (0..40).map(|b| cell_at(&rows, i as i64, b)).collect()).collect())
}

// ---------------------------------------------------------------------------
// JYOUBAN.csv
// ---------------------------------------------------------------------------

/// JYOUBAN の読み取りの失敗。Jyouban は「歪の部分が無い」(画面には「データがありません」)、
/// Value は数値にならない値(Python では想定外のエラー)
#[derive(Debug, Clone)]
pub enum JErr {
    Jyouban(String),
    Value(String),
}

impl From<JErr> for ApiError {
    fn from(e: JErr) -> ApiError {
        match e {
            JErr::Jyouban(_) => ApiError::new("データがありません", 422, "no_data"),
            JErr::Value(m) => ApiError::new(format!("処理中にエラーが起きました。{m}"), 500, "unexpected"),
        }
    }
}

pub const SECTION_NAMES: [&str; 8] = ["HABA", "TAKE", "LATERALBOW", "DIAGONAL", "HABASORI", "TAKESORI", "HIZUMI", "OBLIQUEHIZUMI"];

#[derive(Clone, Debug)]
pub struct Jyouban {
    pub lines: Vec<String>,
    pub sections: Vec<(String, usize)>,
}

impl Jyouban {
    /// DATA シートの Cells(r, c)(1始まり)
    pub fn cell(&self, r: i64, c: i64) -> V {
        if r < 1 || r as usize > self.lines.len() {
            return V::Empty;
        }
        let items: Vec<&str> = self.lines[r as usize - 1].split(',').collect();
        if c < 1 || c as usize > items.len() {
            return V::Empty;
        }
        vba::csv_cell(items[c as usize - 1])
    }
    pub fn find(&self, word: &str) -> Option<usize> {
        self.sections.iter().find(|(k, _)| k == word).map(|(_, r)| *r)
    }
    pub fn has_hizumi(&self) -> bool {
        self.find("HIZUMI").is_some()
    }
    pub fn has_dimensions(&self) -> bool {
        self.lines.first().map(|l| l.split(',').next() == Some("HABA")).unwrap_or(false)
    }
    pub fn section_rows(&self, name: &str) -> Vec<Vec<String>> {
        let Some(start) = self.find(name) else { return Vec::new() };
        let mut out = Vec::new();
        for ln in &self.lines[start..] {
            let head = ln.split(',').next().unwrap_or("");
            if SECTION_NAMES.contains(&head) {
                break;
            }
            if ln.is_empty() {
                continue;
            }
            out.push(ln.split(',').map(|s| s.to_string()).collect());
        }
        out
    }
    pub fn hizumi_header(&self) -> Result<(i64, i64), JErr> {
        let r = self.find("HIZUMI").ok_or_else(|| JErr::Jyouban("HIZUMI データがありません".into()))? as i64;
        let ny = vba::to_double(&self.cell(r + 1, 1)).map_err(JErr::Value)?;
        let nx = vba::to_double(&self.cell(r + 1, 2)).map_err(JErr::Value)?;
        Ok((ny.trunc() as i64, nx.trunc() as i64))
    }
    /// OBLIQUEHIZUMI の9値
    pub fn oblique(&self) -> Result<Vec<(String, V)>, JErr> {
        let r = self.find("OBLIQUEHIZUMI").ok_or_else(|| JErr::Jyouban("OBLIQUEHIZUMI データがありません".into()))? as i64;
        Ok((1..10)
            .map(|a| {
                let name = self.cell(r + a, 1);
                (if name.truthy() { vba::py_str(&name) } else { String::new() }, self.cell(r + a, 2))
            })
            .collect())
    }
}

pub fn parse_jyouban(text: &str) -> Jyouban {
    let t = text.replace("\r\n", "\n").replace('\r', "\n");
    let mut lines: Vec<String> = t.split('\n').map(|s| s.to_string()).collect();
    while lines.last().map(|l| l.is_empty()).unwrap_or(false) {
        lines.pop();
    }
    let mut sections: Vec<(String, usize)> = Vec::new();
    for (i, ln) in lines.iter().enumerate() {
        if SECTION_NAMES.contains(&ln.as_str()) && !sections.iter().any(|(k, _)| k == ln) {
            sections.push((ln.clone(), i + 1));
        }
    }
    Jyouban { lines, sections }
}
