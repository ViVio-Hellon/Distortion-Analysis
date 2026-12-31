//! 画像検査の画像(板フォルダ P00n の直下)を、A・B・C × 1〜10 の一覧にする(Python 版 plate_images.py と同じ)。

use once_cell::sync::Lazy;
use regex::Regex;
use serde_json::{json, Value};
use std::collections::BTreeMap;
use std::io::{Read, Seek, SeekFrom};

const EXT_ORDER: [&str; 4] = [".png", ".jpg", ".jpeg", ".bmp"];
static NAME_RE: Lazy<Regex> = Lazy::new(|| Regex::new(r"(?i)^([FB])_([ABC])_(\d{2})(\.png|\.jpg|\.jpeg|\.bmp)$").unwrap());

fn rows_of(side: &str) -> [&'static str; 3] {
    if side == "F" {
        ["C", "B", "A"]
    } else {
        ["A", "B", "C"]
    }
}

struct Found {
    name: String,
    size: Option<(i64, i64)>,
    mtime: f64,
}

fn be16(b: &[u8]) -> u32 {
    ((b[0] as u32) << 8) | b[1] as u32
}

/// 画像の幅・高さ(PNG / JPEG / BMP の見出しだけを読む)
pub fn image_size(path: &str) -> Option<(i64, i64)> {
    let mut f = std::fs::File::open(path).ok()?;
    let mut head = vec![0u8; 32];
    let n = f.read(&mut head).ok()?;
    head.truncate(n);
    if head.len() >= 24 && &head[..8] == b"\x89PNG\r\n\x1a\n" && &head[12..16] == b"IHDR" {
        let w = u32::from_be_bytes(head[16..20].try_into().ok()?);
        let h = u32::from_be_bytes(head[20..24].try_into().ok()?);
        return Some((w as i64, h as i64));
    }
    if head.len() >= 26 && &head[..2] == b"BM" {
        let w = i32::from_le_bytes(head[18..22].try_into().ok()?);
        let h = i32::from_le_bytes(head[22..26].try_into().ok()?);
        return Some(((w as i64).abs(), (h as i64).abs()));
    }
    if head.len() >= 2 && &head[..2] == b"\xff\xd8" {
        f.seek(SeekFrom::Start(2)).ok()?;
        let mut one = [0u8; 1];
        loop {
            let mut b = if f.read(&mut one).ok()? == 1 { Some(one[0]) } else { None };
            while let Some(x) = b {
                if x == 0xFF {
                    break;
                }
                b = if f.read(&mut one).ok()? == 1 { Some(one[0]) } else { None };
            }
            while b == Some(0xFF) {
                b = if f.read(&mut one).ok()? == 1 { Some(one[0]) } else { None };
            }
            let marker = b?;
            if marker == 0xD8 || marker == 0x01 || (0xD0..=0xD7).contains(&marker) {
                continue;
            }
            let mut seg = [0u8; 2];
            if f.read(&mut seg).ok()? < 2 {
                return None;
            }
            let n = be16(&seg);
            if [0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF].contains(&marker) {
                let mut data = [0u8; 5];
                f.read_exact(&mut data).ok()?;
                let h = be16(&data[1..3]);
                let w = be16(&data[3..5]);
                return Some((w as i64, h as i64));
            }
            f.seek(SeekFrom::Current(n as i64 - 2)).ok()?;
        }
    }
    None
}

fn scan(plate_dir: &str) -> BTreeMap<&'static str, BTreeMap<(String, i64), Found>> {
    let mut out: BTreeMap<&'static str, BTreeMap<(String, i64), Found>> = BTreeMap::new();
    out.insert("F", BTreeMap::new());
    out.insert("B", BTreeMap::new());
    let Ok(rd) = std::fs::read_dir(plate_dir) else { return out };
    let mut best: BTreeMap<(String, String, i64), (usize, String)> = BTreeMap::new();
    for e in rd.flatten() {
        let name = e.file_name().to_string_lossy().to_string();
        let Some(m) = NAME_RE.captures(&name) else { continue };
        let side = m[1].to_uppercase();
        let row = m[2].to_uppercase();
        let col: i64 = m[3].parse().unwrap_or(0);
        let ext = m[4].to_lowercase();
        if !(1..=10).contains(&col) {
            continue;
        }
        let rank = EXT_ORDER.iter().position(|x| *x == ext).unwrap_or(9);
        let key = (side, row, col);
        if best.get(&key).map(|b| rank < b.0).unwrap_or(true) {
            best.insert(key, (rank, name));
        }
    }
    for ((side, row, col), (_r, name)) in best {
        let path = crate::pypath::join(plate_dir, &name);
        let Ok(md) = std::fs::metadata(&path) else { continue };
        if !md.is_file() {
            continue;
        }
        let mtime = md.modified().ok().and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok()).map(|d| d.as_secs_f64()).unwrap_or(0.0);
        let side_key: &'static str = if side == "F" { "F" } else { "B" };
        out.get_mut(side_key).unwrap().insert((row, col), Found { name, size: image_size(&path), mtime });
    }
    out
}

fn read_resolution(plate_dir: &str, side: &str) -> Option<(f64, f64)> {
    let raw = std::fs::read(crate::pypath::join(plate_dir, &format!("{side}_Image.dat"))).ok()?;
    let text = crate::nas::decode_cp932_lossy(&raw);
    let (mut rx, mut ry) = (None, None);
    for line in crate::pystr::splitlines(&text) {
        let (k, v) = line.split_once('=').unwrap_or((line.as_str(), ""));
        match k.trim() {
            "ResolutionX" => rx = crate::vba::py_float(v.trim()).or(rx),
            "ResolutionY" => ry = crate::vba::py_float(v.trim()).or(ry),
            _ => {}
        }
    }
    match (rx, ry) {
        (Some(x), Some(y)) if x > 0.0 && y > 0.0 => Some((x, y)),
        _ => None,
    }
}

fn read_positions(plate_dir: &str, side: &str) -> BTreeMap<String, (f64, f64)> {
    let mut out = BTreeMap::new();
    let Ok(raw) = std::fs::read(crate::pypath::join(plate_dir, &format!("{side}_HYOUMEN2.csv"))) else { return out };
    let text = crate::nas::decode_cp932_lossy(&raw);
    for line in crate::pystr::splitlines(&text).iter().skip(1) {
        let parts: Vec<String> = line.split(',').map(|p| p.trim().to_string()).collect();
        if parts.len() >= 3 {
            if let (Some(x), Some(y)) = (crate::vba::py_float(&parts[0]), crate::vba::py_float(&parts[1])) {
                out.insert(crate::pypath::splitext(&parts[2]).0.to_uppercase(), (x, y));
            }
        }
    }
    out
}

fn r2(x: f64) -> f64 {
    crate::pyval::round(x, 2)
}

type Rect = [f64; 4];

fn rects(side: &str, size: (i64, i64), res: Option<(f64, f64)>, pos: &BTreeMap<String, (f64, f64)>) -> (BTreeMap<(String, i64), Rect>, &'static str) {
    let (mut w, mut h) = (size.0 as f64, size.1 as f64);
    let unit = if res.is_some() { "mm" } else { "px" };
    if let Some((rx, ry)) = res {
        w *= rx;
        h *= ry;
    }
    let rows = rows_of(side);
    let stem = |r: &str, c: i64| format!("{side}_{r}_{c:02}");
    let mut pitch_x = w;
    let mut tops: BTreeMap<&str, f64> = rows.iter().enumerate().map(|(i, r)| (*r, i as f64 * h)).collect();
    if res.is_some() && !pos.is_empty() {
        let mut diffs = Vec::new();
        for r in rows {
            for c in 1..10 {
                if let (Some(a), Some(b)) = (pos.get(&stem(r, c)), pos.get(&stem(r, c + 1))) {
                    diffs.push(b.0 - a.0);
                }
            }
        }
        diffs.sort_by(|a, b| a.partial_cmp(b).unwrap());
        if !diffs.is_empty() {
            let mid = diffs[diffs.len() / 2];
            if mid > 0.0 {
                pitch_x = if (mid - w).abs() <= w * 0.02 { w } else { mid };
            }
        }
        let ys: Vec<(&str, Vec<f64>)> = rows.iter().map(|r| (*r, (1..=10).filter_map(|c| pos.get(&stem(r, c)).map(|p| p.1)).collect())).collect();
        if ys.iter().all(|(_, v)| !v.is_empty()) {
            let row_y: Vec<(&str, f64)> = ys.iter().map(|(r, v)| (*r, crate::pystr::py_sum(v.iter().cloned()) / v.len() as f64)).collect();
            let y0 = row_y.iter().map(|x| x.1).fold(f64::MIN, f64::max);
            tops = row_y.iter().map(|(r, y)| (*r, y0 - y)).collect();
        }
    }
    let mut out = BTreeMap::new();
    for r in rows {
        for c in 1..=10 {
            out.insert((r.to_string(), c), [r2((c - 1) as f64 * pitch_x), r2(tops[r]), r2(w), r2(h)]);
        }
    }
    (out, unit)
}

/// 画面に渡す一覧
pub fn layout(plate_dir: &str) -> Value {
    let found = scan(plate_dir);
    let mut sides = Vec::new();
    let mut total = 0;
    for side in ["F", "B"] {
        let cells = &found[side];
        let sizes: Vec<(i64, i64)> = cells.values().filter_map(|c| c.size).collect();
        // 一番多い大きさ(同じ数なら Python の set の並びで先のもの。pyset)
        let size = crate::pyset::most_common(&sizes);
        let res = if size.is_some() { read_resolution(plate_dir, side) } else { None };
        let pos = if res.is_some() { read_positions(plate_dir, side) } else { BTreeMap::new() };
        let (rc, unit) = rects(side, size.unwrap_or((1074, 2098)), res, &pos);
        let width = rc.values().map(|r| r[0] + r[2]).fold(f64::MIN, f64::max);
        let height = rc.values().map(|r| r[1] + r[3]).fold(f64::MIN, f64::max);
        let rows = rows_of(side);
        let row_centers: Vec<f64> = rows.iter().map(|r| r2(crate::pystr::py_sum((1..=10).map(|c| rc[&(r.to_string(), c)][1] + rc[&(r.to_string(), c)][3] / 2.0)) / 10.0)).collect();
        let col_centers: Vec<f64> = (1..=10).map(|c| r2(crate::pystr::py_sum(rows.iter().map(|r| rc[&(r.to_string(), c)][0] + rc[&(r.to_string(), c)][2] / 2.0)) / 3.0)).collect();
        let cell_list: Vec<Value> = cells
            .iter()
            .map(|((r, c), f)| json!({"row": r, "col": c, "name": f.name, "size": f.size.map(|s| json!([s.0, s.1])).unwrap_or(Value::Null),
                "rect": rc[&(r.clone(), *c)].to_vec(), "v": f.mtime.trunc() as i64}))
            .collect();
        total += cells.len();
        sides.push(json!({
            "side": side, "name": if side == "F" { "表面" } else { "裏面" }, "rows": rows, "cols": (1..=10).collect::<Vec<i64>>(),
            "count": cells.len(), "size": size.map(|s| json!([s.0, s.1])).unwrap_or(Value::Null), "unit": unit,
            "res": res.map(|r| json!([r.0, r.1])).unwrap_or(Value::Null), "width": r2(width), "height": r2(height),
            "row_centers": row_centers, "col_centers": col_centers, "cells": cell_list,
        }));
    }
    json!({"sides": sides, "total": total})
}

pub fn safe_name(name: &str) -> bool {
    NAME_RE.is_match(name) && crate::pypath::basename(name) == name
}

pub fn mime(name: &str) -> String {
    match crate::pypath::splitext(name).1.to_lowercase().as_str() {
        ".png" => "image/png",
        ".jpg" | ".jpeg" => "image/jpeg",
        ".bmp" => "image/bmp",
        _ => "application/octet-stream",
    }
    .into()
}
