//! 定盤ゼロ点データ出力(Python 版 zero_point.py と同じ)。

use crate::router::{ApiError, ApiResult, Ctx, Resp};
use crate::value::V;
use crate::vba;
use serde_json::{json, Value};

const ROWS: usize = 80;
const COLS: usize = 42;

fn median(vals: &[f64]) -> f64 {
    let mut s = vals.to_vec();
    s.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let n = s.len();
    if n % 2 == 1 {
        s[n / 2]
    } else {
        (s[n / 2 - 1] + s[n / 2]) / 2.0
    }
}

/// Excel `MODE`(同数なら先に出てくる値、重複なしは None)
fn mode(vals: &[f64]) -> Option<f64> {
    let count = |v: f64| vals.iter().filter(|x| **x == v).count();
    let mut uniq: Vec<f64> = Vec::new();
    for v in vals {
        if !uniq.contains(v) {
            uniq.push(*v);
        }
    }
    let best = uniq.iter().map(|v| count(*v)).max().unwrap_or(0);
    if best < 2 {
        return None;
    }
    vals.iter().find(|v| count(**v) == best).cloned()
}

pub fn analyze(path: &str, file_name: &str, threshold: &V) -> Result<Value, ApiError> {
    let rows = crate::nas::csv_rows_as_cells(path).map_err(|e| ApiError::refused(e.to_string()))?;
    let mut max_row = 0;
    for i in (0..rows.len()).rev() {
        if rows[i].first().map(|v| !v.is_blank()).unwrap_or(false) {
            max_row = i + 1;
            break;
        }
    }
    let mut hh = vec![vec![0.0f64; COLS + 1]; ROWS + 1];
    for a in 1..=max_row.min(ROWS) {
        let row = &rows[a - 1];
        for b in 1..=COLS {
            let v = row.get(b - 1).cloned().unwrap_or(V::Empty);
            hh[a][b] = if !v.is_blank() && vba::is_numeric(&v) { vba::f32r(vba::to_double(&v).unwrap_or(0.0)) } else { 0.0 };
        }
    }
    let grid: Vec<Vec<f64>> = (1..=ROWS).map(|a| (1..=COLS).map(|b| hh[a][b]).collect()).collect();
    let area: Vec<f64> = (1..ROWS).flat_map(|r| (1..COLS).map(move |c| (r, c))).map(|(r, c)| grid[r][c]).collect();
    let thr = vba::to_double(threshold).map_err(|_| ApiError::new("閾値は数値で入力してください", 400, "bad_value"))?;
    let mut hits = Vec::new();
    let mut marked = vec![vec![false; COLS]; ROWS];
    for a in 1..=ROWS {
        for b in 1..=COLS {
            if a >= 2 && b >= 2 && hh[a][b] <= thr {
                let g = |x: f64| vba::general_text(&V::Num(x));
                hits.push(json!({"row": g(hh[a][1]), "col": g(hh[1][b]), "value": g(hh[a][b])}));
                marked[a - 1][b - 1] = true;
            }
        }
    }
    let avg = crate::pystr::py_sum(area.iter().cloned()) / area.len() as f64;
    let mx = area.iter().cloned().fold(f64::MIN, f64::max);
    let mn = area.iter().cloned().fold(f64::MAX, f64::min);
    let f0 = |x: f64| vba::format_fixed_f(x, 0);
    Ok(json!({
        "file_name": file_name, "grid": grid, "marked": marked,
        "stats": {"average": f0(avg), "maximum": f0(mx), "minimum": f0(mn), "difference": f0(mx - mn),
                  "median": f0(median(&area)), "mode": mode(&area).map(f0).unwrap_or_else(|| "#N/A".into())},
        "threshold": vba::general_text(&V::Num(thr)), "hits": hits,
    }))
}

pub fn route(ctx: &Ctx) -> ApiResult {
    let name = ctx.arg("file", "");
    let files = crate::settings::get_list("hizumi_hosei_files");
    if name.is_empty() {
        return Ok(Resp::json(200, &json!({"files": files, "threshold": vba::general_text(&V::from_json(&crate::settings::get("zero_point_threshold")))})));
    }
    if !files.contains(&name) {
        return Err(ApiError::new("ファイルを選んでください", 400, "bad_value"));
    }
    let dir = crate::lot::need_reach(&crate::settings::get_str("hizumi_hosei_dir"), "定盤ゼロ点のフォルダ")?;
    let path = crate::pypath::join(&dir, &name);
    if !std::path::Path::new(&path).is_file() {
        return Err(ApiError::refused(format!("ファイルが見つかりません: {path}")));
    }
    let res = analyze(&path, &name, &V::s(ctx.arg("threshold", "0")))?;
    Ok(Resp::json(200, &json!({"files": files, "result": res})))
}
