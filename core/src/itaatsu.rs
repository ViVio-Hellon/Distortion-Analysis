//! 板厚 3×3 点(ITAATSU.csv)の解析(Python 版 itaatsu.py と同じ)。

use crate::value::V;
use crate::vba;
use serde_json::{json, Value};

#[derive(Clone, Debug)]
pub struct ItaatsuResult {
    pub raw: Vec<Vec<f64>>,
    pub xs: Vec<f64>,
    pub ys: Vec<f64>,
    pub grid_mm: Vec<Vec<f64>>,
    pub average_mm: f64,
    pub max_mm: f64,
    pub max_diff_mm: f64,
    pub min_mm: f64,
    pub min_diff_mm: f64,
}

fn gt(x: f64) -> String {
    vba::general_text(&V::Num(x))
}

impl ItaatsuResult {
    pub fn to_dict(&self) -> Value {
        json!({
            "xs": self.xs.iter().map(|x| gt(*x)).collect::<Vec<_>>(),
            "ys": self.ys.iter().map(|y| gt(*y)).collect::<Vec<_>>(),
            "grid": self.grid_mm.iter().map(|r| r.iter().map(|v| vba::format_fixed_f(*v, 3)).collect::<Vec<_>>()).collect::<Vec<_>>(),
            "grid_raw": self.grid_mm,
            "average": gt(self.average_mm), "maximum": gt(self.max_mm), "max_diff": gt(self.max_diff_mm),
            "minimum": gt(self.min_mm), "min_diff": gt(self.min_diff_mm),
            "laser": laser_edges(self),
        })
    }
    /// ITAATSU シート B2:E9
    pub fn sheet_block(&self) -> Vec<Vec<V>> {
        let n = V::Num;
        let s = |t: &str| V::s(t);
        vec![
            vec![s("平均値"), n(self.average_mm), V::Empty, V::Empty],
            vec![s("最大値"), n(self.max_mm), n(self.max_diff_mm), V::Empty],
            vec![s("最小値"), n(self.min_mm), n(self.min_diff_mm), V::Empty],
            vec![V::Empty, V::Empty, V::Empty, V::Empty],
            vec![V::Empty, n(self.xs[0]), n(self.xs[1]), n(self.xs[2])],
            vec![n(self.ys[0]), n(self.grid_mm[0][0]), n(self.grid_mm[0][1]), n(self.grid_mm[0][2])],
            vec![n(self.ys[1]), n(self.grid_mm[1][0]), n(self.grid_mm[1][1]), n(self.grid_mm[1][2])],
            vec![n(self.ys[2]), n(self.grid_mm[2][0]), n(self.grid_mm[2][1]), n(self.grid_mm[2][2])],
        ]
    }
}

fn single(v: &V) -> Result<f64, String> {
    if v.is_blank() {
        return Ok(0.0);
    }
    Ok(vba::f32r(vba::to_double(v)?))
}

/// `ITAATSUCSV読込`
pub fn read(path: &str) -> Result<Vec<Vec<f64>>, String> {
    let rows = crate::nas::csv_rows_as_cells(path).map_err(|e| e.to_string())?;
    let mut out = Vec::new();
    for a in 0..10 {
        let row = rows.get(a).cloned().unwrap_or_default();
        let mut r = Vec::new();
        for b in 0..4 {
            r.push(match row.get(b) {
                Some(v) => single(v)?,
                None => 0.0,
            });
        }
        out.push(r);
    }
    Ok(out)
}

pub fn analyze_rows(it: Vec<Vec<f64>>) -> Result<ItaatsuResult, String> {
    let a = |x: usize, y: usize| it[x - 1][y - 1];
    let f = |v: f64| vba::f32r(v);
    let xs = vec![a(2, 2), a(5, 2), a(8, 2)];
    let ys = vec![a(2, 3), a(3, 3), a(4, 3)];
    let grid = vec![
        vec![f(a(2, 4) / 1000.0), f(a(5, 4) / 1000.0), f(a(8, 4) / 1000.0)],
        vec![f(a(3, 4) / 1000.0), f(a(6, 4) / 1000.0), f(a(9, 4) / 1000.0)],
        vec![f(a(4, 4) / 1000.0), f(a(7, 4) / 1000.0), f(a(10, 4) / 1000.0)],
    ];
    let mut b = 0.0;
    for x in 2..11 {
        b += a(x, 4);
    }
    let c = b / 9.0;
    let mut max_e = f(c);
    let mut min_e = f(c);
    for x in 2..11 {
        let d = a(x, 4);
        if d > max_e {
            max_e = f(d);
        } else if d < min_e {
            min_e = f(d);
        }
    }
    let to_mm = |v: f64| -> Result<f64, String> { Ok(vba::to_double(&V::s(vba::format_fixed_f(v, 0)))? / 1000.0) };
    Ok(ItaatsuResult {
        average_mm: to_mm(c)?,
        max_mm: to_mm(max_e)?,
        max_diff_mm: to_mm(max_e - c)?,
        min_mm: to_mm(min_e)?,
        min_diff_mm: to_mm(min_e - c)?,
        raw: it.clone(),
        xs,
        ys,
        grid_mm: grid,
    })
}

pub fn analyze(path: &str) -> Result<ItaatsuResult, String> {
    analyze_rows(read(path)?)
}

/// GOT 補正に使うレーザー値(点7・8・9 の値/1000 を "0.000")
pub fn laser_edges(res: &ItaatsuResult) -> Value {
    let it = &res.raw;
    json!({
        "north": vba::format_fixed_f(vba::f32r(it[7][3] / 1000.0), 3),
        "center": vba::format_fixed_f(vba::f32r(it[8][3] / 1000.0), 3),
        "south": vba::format_fixed_f(vba::f32r(it[9][3] / 1000.0), 3),
    })
}
