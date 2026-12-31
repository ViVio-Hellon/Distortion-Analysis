//! 定盤歪の解析(Python 版 hizumi.py と同じ順で計算する)。

use crate::nas::{JErr, Jyouban};
use crate::value::V;
use crate::vba;
use serde_json::{json, Value};

pub const NY: usize = 41;
pub const NX: usize = 21;
pub const ANOMALY_HIGH: f64 = 100000.0;
pub const ANOMALY_LOW: f64 = 3500.0;
pub const POSITION_ORDER: [&str; 9] = ["LT", "LU", "LD", "UP", "CT", "DW", "RU", "RD", "RT"];

pub fn positions(k: &str) -> Vec<(i64, i64)> {
    match k {
        "LT" => (3..18).map(|c| (39, c)).collect(),
        "LU" => (0..7).map(|n| (23 + 2 * n, 8 - n)).collect(),
        "LD" => (0..7).map(|n| (23 + 2 * n, 12 + n)).collect(),
        "UP" => (13..28).map(|r| (r, 19)).collect(),
        "CT" => (3..18).map(|c| (20, c)).collect(),
        "DW" => (13..28).map(|r| (r, 1)).collect(),
        "RU" => (0..7).map(|n| (5 + 2 * n, 2 + n)).collect(),
        "RD" => (0..7).map(|n| (5 + 2 * n, 18 - n)).collect(),
        "RT" => (3..18).map(|c| (1, c)).collect(),
        _ => Vec::new(),
    }
}

pub const EXPLANATION: &str = "歪算出計算式について。左上を(0,0)とし、\n下記座標データの最大-最小を各ポイントの歪としています。\n2D対象座標LT=39,3 39,4 39,5 39,6 39,7 39,8 39,9 39,10 39,11 39,12 39,13 39,14 39,15 39,16 39,17\n2D対象座標LU=23,8 25,7 27,6 29,5 31,4 33,3 35,2\n2D対象座標LD=23,12 25,13 27,14 29,15 31,16 33,17 35,18\n2D対象座標UP=13,19 14,19 15,19 16,19 17,19 18,19 19,19 20,19 21,19 22,19 23,19 24,19 25,19 26,19 27,19\n2D対象座標CT=20,3 20,4 20,5 20,6 20,7 20,8 20,9 20,10 20,11 20,12 20,13 20,14 20,15 20,16 20,17\n2D対象座標DW=13,1 14,1 15,1 16,1 17,1 18,1 19,1 20,1 21,1 22,1 23,1 24,1 25,1 26,1 27,1\n2D対象座標RU=5,2 7,3 9,4 11,5 13,6 15,7 17,8\n2D対象座標RT=1,3 1,4 1,5 1,6 1,7 1,8 1,9 1,10 1,11 1,12 1,13 1,14 1,15 1,16 1,17\n2D対象座標RD=5,18 7,17 9,16 11,15 13,14 15,13 17,12";

#[derive(Clone, Debug)]
pub struct HizumiResult {
    pub grid: Vec<Vec<f64>>,
    pub anomaly: Vec<Vec<bool>>,
    pub x_axis: Vec<V>,
    pub y_axis: Vec<V>,
    pub average: f64,
    pub maximum: f64,
    pub minimum: f64,
    pub haba_rows: Vec<f64>,
    pub take_cols: Vec<f64>,
    pub haba_max: f64,
    pub take_max: f64,
    pub oblique: Vec<(String, V)>,
    pub remove_anomaly: bool,
    pub anomaly_count: i64,
    pub anomaly_found: i64,
}

impl HizumiResult {
    pub fn difference(&self) -> f64 {
        self.maximum - self.minimum
    }
    pub fn stat_text(&self, v: f64) -> String {
        vba::format_fixed_f(v, 0)
    }
    pub fn to_dict(&self) -> Value {
        let ax = |a: &Vec<V>| -> Vec<String> { a.iter().map(|x| if x.is_blank() { String::new() } else { vba::format_fixed(x, 0) }).collect() };
        let pos: serde_json::Map<String, Value> =
            POSITION_ORDER.iter().map(|k| (k.to_string(), json!(positions(k).iter().map(|(r, c)| json!([r, c])).collect::<Vec<_>>()))).collect();
        json!({
            "grid": self.grid, "anomaly": self.anomaly,
            "x_axis": ax(&self.x_axis), "y_axis": ax(&self.y_axis),
            "x_axis_raw": self.x_axis.iter().map(|v| v.to_json()).collect::<Vec<_>>(),
            "y_axis_raw": self.y_axis.iter().map(|v| v.to_json()).collect::<Vec<_>>(),
            "stats": {
                "average": self.stat_text(self.average), "maximum": self.stat_text(self.maximum),
                "minimum": self.stat_text(self.minimum), "difference": self.stat_text(self.difference()),
                "haba": vba::general_text(&V::Num(self.haba_max)), "take": vba::general_text(&V::Num(self.take_max)),
            },
            "oblique": self.oblique.iter().map(|(k, v)| json!({"name": k, "value": vba::general_text(v)})).collect::<Vec<_>>(),
            "positions": pos,
            "remove_anomaly": self.remove_anomaly, "anomaly_count": self.anomaly_count, "anomaly_found": self.anomaly_found,
            "notes": Vec::<String>::new(),
        })
    }
}

/// `歪解析`
pub fn analyze(j: &Jyouban, remove_anomaly: bool) -> Result<HizumiResult, JErr> {
    let hrow = j.find("HIZUMI").ok_or_else(|| JErr::Jyouban("HIZUMI データがありません".into()))? as i64;
    let st = hrow + 2;
    let (ny, nx) = j.hizumi_header()?;
    let end_data = (ny * nx) as usize;
    if (ny, nx) != (NY as i64, NX as i64) {
        return Err(JErr::Jyouban(format!("HIZUMI の点数が {ny}×{nx} です(41×21 のみ対応)")));
    }
    let oblique = j.oblique()?;
    let mut x_axis = vec![V::Empty; NX + 1];
    let mut y_axis = vec![V::Empty; NY + 1];
    for a in 1..=21i64 {
        x_axis[(22 - a) as usize] = j.cell(st + a - 1, 2);
        y_axis[(42 - a) as usize] = j.cell(st + (a - 1) * 21, 3);
        y_axis[(21 - a) as usize] = j.cell(st + (a + 20) * 21, 3);
    }
    let mut base = vec![0.0f64; end_data + 2];
    let mut found = 0;
    for a in 1..=end_data {
        let v = j.cell(st + a as i64 - 1, 4);
        let mut val = if v.is_blank() { 0.0 } else { vba::f32r(vba::to_double(&v).map_err(JErr::Value)?) };
        if val >= ANOMALY_HIGH || val <= ANOMALY_LOW {
            found += 1;
            if remove_anomaly {
                val = 0.0;
            }
        }
        base[a] = val;
    }
    let mut grid = vec![vec![0.0f64; NX]; NY];
    let mut anomaly = vec![vec![false; NX]; NY];
    let mut a = 1usize;
    let mut count = 0;
    for i in 0..NY {
        for jx in 0..NX {
            let (r, c) = (NY - 1 - i, NX - 1 - jx);
            if remove_anomaly && base[a] == 0.0 {
                base[a] = base[a - 1];
                if base[a - 1] == 0.0 {
                    base[a] = base[a + 1];
                }
                anomaly[r][c] = true;
                count += 1;
            }
            grid[r][c] = base[a];
            a += 1;
        }
    }
    let flat: Vec<f64> = grid.iter().flatten().cloned().collect();
    let avg = crate::pystr::py_sum(flat.iter().cloned()) / flat.len() as f64;
    let mx = flat.iter().cloned().fold(f64::MIN, f64::max);
    let mn = flat.iter().cloned().fold(f64::MAX, f64::min);
    let maxv = |xs: &[f64]| xs.iter().cloned().fold(f64::MIN, f64::max);
    let minv = |xs: &[f64]| xs.iter().cloned().fold(f64::MAX, f64::min);
    let haba_rows: Vec<f64> = grid.iter().map(|row| vba::f32r(maxv(row) - minv(row))).collect();
    let take_cols: Vec<f64> = (0..NX)
        .map(|c| {
            let col: Vec<f64> = (0..NY).map(|r| grid[r][c]).collect();
            vba::f32r(maxv(&col) - minv(&col))
        })
        .collect();
    let haba_max = haba_rows.iter().cloned().fold(0.0, |m, v| if v > m { v } else { m });
    let take_max = take_cols.iter().cloned().fold(0.0, |m, v| if v > m { v } else { m });
    Ok(HizumiResult {
        grid,
        anomaly,
        x_axis: x_axis[1..].to_vec(),
        y_axis: y_axis[1..].to_vec(),
        average: avg,
        maximum: mx,
        minimum: mn,
        haba_rows,
        take_cols,
        haba_max,
        take_max,
        oblique,
        remove_anomaly,
        anomaly_count: count,
        anomaly_found: found,
    })
}
