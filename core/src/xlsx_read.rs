//! xlsx / xlsm の読み込み(Python 版 xlsx_io.read_sheet・sheet_names と同じ値を返す)。

use crate::value::V;
use once_cell::sync::Lazy;
use quick_xml::events::Event;
use quick_xml::Reader;
use regex::Regex;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::io::Read;

type Zip = zip::ZipArchive<std::fs::File>;

fn open(path: &str) -> Result<Zip, String> {
    let f = std::fs::File::open(path).map_err(|e| crate::pyerr::os_error(&e, path))?;
    zip::ZipArchive::new(f).map_err(|e| e.to_string())
}

fn part(z: &mut Zip, name: &str) -> Result<Option<String>, String> {
    match z.by_name(name) {
        Ok(mut f) => {
            let mut s = String::new();
            f.read_to_string(&mut s).map_err(|e| e.to_string())?;
            Ok(Some(s))
        }
        Err(zip::result::ZipError::FileNotFound) => Ok(None),
        Err(e) => Err(e.to_string()),
    }
}

fn local(name: &[u8]) -> String {
    let s = String::from_utf8_lossy(name).to_string();
    s.rsplit(':').next().unwrap_or("").to_string()
}

fn attrs(e: &quick_xml::events::BytesStart) -> HashMap<String, String> {
    let mut m = HashMap::new();
    for a in e.attributes().flatten() {
        let k = String::from_utf8_lossy(a.key.as_ref()).to_string();
        let v = a.unescape_value().map(|x| x.to_string()).unwrap_or_default();
        m.insert(k, v);
    }
    m
}

/// (シート名, r:id) の並び
fn sheets_of(wb: &str) -> Vec<(String, String)> {
    let mut r = Reader::from_str(wb);
    let mut out = Vec::new();
    loop {
        match r.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if local(e.name().as_ref()) == "sheet" => {
                let a = attrs(&e);
                out.push((a.get("name").cloned().unwrap_or_default(), a.get("r:id").cloned().unwrap_or_default()));
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

pub fn sheet_names(path: &str) -> Result<Vec<String>, String> {
    let mut z = open(path)?;
    let wb = part(&mut z, "xl/workbook.xml")?.ok_or("xl/workbook.xml がありません")?;
    Ok(sheets_of(&wb).into_iter().map(|x| x.0).collect())
}

static DATE_STRIP: Lazy<Regex> = Lazy::new(|| Regex::new(r#""[^"]*"|\[[^\]]*\]|\\."#).unwrap());
static DATE_CH: Lazy<Regex> = Lazy::new(|| Regex::new(r"(?i)[ymdhs]").unwrap());
static NOT_DATE: Lazy<Regex> = Lazy::new(|| Regex::new(r"^[0#.,_ ;\-()%E+]*$").unwrap());

fn is_date_format(code: &str) -> bool {
    let c = DATE_STRIP.replace_all(code, "");
    DATE_CH.is_match(&c) && !NOT_DATE.is_match(&c)
}

/// 共有文字列(ふりがな rPh の中の文字は除く)
fn shared_strings(x: &str) -> Vec<String> {
    let mut r = Reader::from_str(x);
    let mut out = Vec::new();
    let (mut in_si, mut in_rph, mut in_t) = (false, 0, false);
    let mut cur = String::new();
    loop {
        match r.read_event() {
            Ok(Event::Start(e)) => match local(e.name().as_ref()).as_str() {
                "si" => {
                    in_si = true;
                    cur.clear();
                }
                "rPh" => in_rph += 1,
                "t" => in_t = true,
                _ => {}
            },
            Ok(Event::Empty(e)) if local(e.name().as_ref()) == "si" => out.push(String::new()),
            Ok(Event::End(e)) => match local(e.name().as_ref()).as_str() {
                "si" => {
                    in_si = false;
                    out.push(std::mem::take(&mut cur));
                }
                "rPh" => in_rph -= 1,
                "t" => in_t = false,
                _ => {}
            },
            Ok(Event::Text(t)) if in_si && in_t && in_rph == 0 => cur.push_str(&t.unescape().map(|x| x.to_string()).unwrap_or_default()),
            Ok(Event::CData(t)) if in_si && in_t && in_rph == 0 => cur.push_str(&String::from_utf8_lossy(&t)),
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

fn date_styles(x: &str) -> BTreeSet<usize> {
    let mut r = Reader::from_str(x);
    let mut custom: HashMap<i64, String> = HashMap::new();
    let mut out = BTreeSet::new();
    let (mut in_xfs, mut idx) = (false, 0usize);
    let builtin = |f: i64| (14..23).contains(&f) || [45, 46, 47, 55, 56, 57, 58].contains(&f);
    loop {
        match r.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                let n = local(e.name().as_ref());
                if n == "numFmt" {
                    let a = attrs(&e);
                    if let (Some(i), Some(c)) = (a.get("numFmtId").and_then(|v| v.parse().ok()), a.get("formatCode")) {
                        custom.insert(i, c.clone());
                    }
                } else if n == "cellXfs" {
                    in_xfs = true;
                } else if n == "xf" && in_xfs {
                    let a = attrs(&e);
                    let fid: i64 = a.get("numFmtId").and_then(|v| v.parse().ok()).unwrap_or(0);
                    if builtin(fid) || custom.get(&fid).map(|c| is_date_format(c)).unwrap_or(false) {
                        out.insert(idx);
                    }
                    idx += 1;
                }
            }
            Ok(Event::End(e)) if local(e.name().as_ref()) == "cellXfs" => in_xfs = false,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

pub fn read_sheet(path: &str, name: &str) -> Result<BTreeMap<(i64, i64), V>, String> {
    let t0 = std::time::Instant::now();
    let out = read_sheet_inner(path, name)?;
    crate::logs::data_read(&format!("{path}「{name}」"), &format!("{}セル", out.len()), t0.elapsed().as_secs_f64(), "Excel");
    Ok(out)
}

fn read_sheet_inner(path: &str, name: &str) -> Result<BTreeMap<(i64, i64), V>, String> {
    let mut z = open(path)?;
    let wb = part(&mut z, "xl/workbook.xml")?.ok_or("xl/workbook.xml がありません")?;
    let rels = part(&mut z, "xl/_rels/workbook.xml.rels")?.unwrap_or_default();
    let mut rid_target: HashMap<String, String> = HashMap::new();
    let mut rr = Reader::from_str(&rels);
    loop {
        match rr.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) if local(e.name().as_ref()) == "Relationship" => {
                let a = attrs(&e);
                rid_target.insert(a.get("Id").cloned().unwrap_or_default(), a.get("Target").cloned().unwrap_or_default());
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    let mut target = None;
    for (n, rid) in sheets_of(&wb) {
        if n == name {
            target = rid_target.get(&rid).cloned();
        }
    }
    let target = target.ok_or_else(|| format!("'シート「{name}」がありません'"))?;
    let mut target = target.trim_start_matches('/').to_string();
    if !target.starts_with("xl/") {
        target = format!("xl/{target}");
    }
    let shared = part(&mut z, "xl/sharedStrings.xml")?.map(|s| shared_strings(&s)).unwrap_or_default();
    let dates = part(&mut z, "xl/styles.xml")?.map(|s| date_styles(&s)).unwrap_or_default();
    let sh = part(&mut z, &target)?.ok_or_else(|| format!("{target} がありません"))?;
    let mut out = BTreeMap::new();
    let mut r = Reader::from_str(&sh);
    // 1つのセルの状態
    let (mut in_c, mut in_v, mut in_t) = (false, false, false);
    let (mut cref, mut ctype, mut cs) = (String::new(), String::new(), 0usize);
    let (mut vtext, mut has_v, mut tt) = (String::new(), false, String::new());
    let mut finish = |cref: &str, ctype: &str, cs: usize, has_v: bool, vtext: &str, tt: &str, out: &mut BTreeMap<(i64, i64), V>| {
        let Some(k) = crate::xlsx::split_ref(cref) else { return };
        match ctype {
            "s" if has_v => {
                if let Some(s) = vtext.trim().parse::<usize>().ok().and_then(|i| shared.get(i)) {
                    out.insert(k, V::s(s.clone()));
                }
            }
            "inlineStr" => {
                out.insert(k, V::s(tt));
            }
            "b" if has_v => {
                out.insert(k, V::Bool(vtext == "1"));
            }
            "str" | "e" if has_v => {
                out.insert(k, V::s(vtext));
            }
            "s" | "b" | "str" | "e" => {}
            _ if has_v && !vtext.is_empty() => {
                if let Some(n) = crate::vba::py_float(vtext) {
                    if dates.contains(&cs) {
                        let d = crate::vba::from_serial(n);
                        out.insert(k, if n < 1.0 { V::Time(d.time()) } else { V::Dt(d) });
                    } else {
                        out.insert(k, V::Num(n));
                    }
                }
            }
            _ => {}
        }
    };
    loop {
        match r.read_event() {
            Ok(Event::Start(e)) => match local(e.name().as_ref()).as_str() {
                "c" => {
                    let a = attrs(&e);
                    in_c = true;
                    cref = a.get("r").cloned().unwrap_or_default();
                    ctype = a.get("t").cloned().unwrap_or_else(|| "n".into());
                    cs = a.get("s").and_then(|v| v.parse().ok()).unwrap_or(0);
                    vtext.clear();
                    tt.clear();
                    has_v = false;
                }
                "v" if in_c => {
                    in_v = true;
                    has_v = true;
                }
                "t" if in_c => in_t = true,
                _ => {}
            },
            Ok(Event::Empty(e)) => match local(e.name().as_ref()).as_str() {
                "c" => {
                    let a = attrs(&e);
                    let t = a.get("t").cloned().unwrap_or_else(|| "n".into());
                    finish(&a.get("r").cloned().unwrap_or_default(), &t, 0, false, "", "", &mut out);
                }
                "v" if in_c => has_v = true,
                _ => {}
            },
            Ok(Event::End(e)) => match local(e.name().as_ref()).as_str() {
                "c" => {
                    in_c = false;
                    finish(&cref, &ctype, cs, has_v, &vtext, &tt, &mut out);
                }
                "v" => in_v = false,
                "t" => in_t = false,
                _ => {}
            },
            Ok(Event::Text(t)) => {
                let s = t.unescape().map(|x| x.to_string()).unwrap_or_default();
                if in_v {
                    vtext.push_str(&s);
                } else if in_t {
                    tt.push_str(&s);
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(e.to_string()),
            _ => {}
        }
    }
    Ok(out)
}
