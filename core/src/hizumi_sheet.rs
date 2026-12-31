//! HIZUMI シート(歪情報+板厚情報)の印刷ページと Excel 保存(Python 版 hizumi_sheet.py と同じ)。

use crate::hizumi::{positions, HizumiResult, EXPLANATION};
use crate::itaatsu::ItaatsuResult;
use crate::printing::{color_scale_3, esc, render, PageSetup, Report};
use crate::value::V;
use crate::vba;
use crate::xlsx::{Style, Workbook};

fn f0(v: &V) -> String {
    if v.is_blank() {
        String::new()
    } else {
        vba::format_fixed(v, 0)
    }
}

fn f0f(x: f64) -> String {
    vba::format_fixed_f(x, 0)
}

fn fr(x: f64) -> String {
    crate::pyjson::float_repr(x)
}

pub fn wireframe_svg(res: &HizumiResult) -> String {
    let (width, height) = (520.0f64, 300.0f64);
    let g = &res.grid;
    let (ny, nx) = (g.len(), g[0].len());
    let (lo, hi) = (res.minimum, res.maximum);
    let span = if hi - lo != 0.0 { hi - lo } else { 1.0 };
    let proj = |r: usize, c: usize| -> (f64, f64) {
        let x = c as f64 / (nx - 1) as f64;
        let y = 1.0 - r as f64 / (ny - 1) as f64;
        let z = (g[r][c] - lo) / span;
        (40.0 + x * (width - 200.0) + y * 120.0, height - 40.0 - y * 90.0 - z * (height - 170.0))
    };
    let mut lines = String::new();
    for r in 0..ny {
        let pts: Vec<String> = (0..nx).map(|c| format!("{:.1},{:.1}", proj(r, c).0, proj(r, c).1)).collect();
        lines.push_str(&format!("<polyline points=\"{}\" fill=\"none\" stroke=\"#2f5f9e\" stroke-width=\"0.6\"/>", pts.join(" ")));
    }
    for c in 0..nx {
        let pts: Vec<String> = (0..ny).map(|r| format!("{:.1},{:.1}", proj(r, c).0, proj(r, c).1)).collect();
        lines.push_str(&format!("<polyline points=\"{}\" fill=\"none\" stroke=\"#b03a3d\" stroke-width=\"0.5\"/>", pts.join(" ")));
    }
    format!(
        "<svg viewBox=\"0 0 520 300\" width=\"520\" height=\"300\" xmlns=\"http://www.w3.org/2000/svg\" font-family=\"Meiryo UI\" font-size=\"10\"><text x=\"{w2}\" y=\"14\" text-anchor=\"middle\" font-size=\"12\" font-weight=\"bold\">定盤歪グラフ</text>{lines}<text x=\"6\" y=\"{h2}\" transform=\"rotate(-90 10 {h2})\" text-anchor=\"middle\">定盤から板上部までの距離（μm）</text><text x=\"{w2}\" y=\"292\" text-anchor=\"middle\">定盤位置座標（mm）　中心を（0,0）</text></svg>",
        w2 = fr(width / 2.0),
        h2 = fr(height / 2.0)
    )
}

fn grid_table(res: &HizumiResult, marks: Option<&str>) -> String {
    let flat: Vec<f64> = res.grid.iter().flatten().cloned().collect();
    let color = color_scale_3(&flat);
    let marked: Vec<(i64, i64)> = marks.map(positions).unwrap_or_default();
    let head: String = res.x_axis.iter().map(|x| format!("<th class=\"ax\">{}</th>", esc(&f0(x)))).collect();
    let mut rows = String::new();
    for (r, row) in res.grid.iter().enumerate() {
        let mut cells = String::new();
        for (c, v) in row.iter().enumerate() {
            let mut cls = Vec::new();
            if res.anomaly[r][c] {
                cls.push("anom");
            }
            if marked.contains(&(r as i64, c as i64)) {
                cls.push("mark");
            }
            cells.push_str(&format!("<td class=\"{}\" style=\"background:{}\">{}</td>", cls.join(" "), color.color(*v), esc(&f0f(*v))));
        }
        rows.push_str(&format!("<tr><th class=\"ax\">{}</th>{cells}</tr>", esc(&f0(&res.y_axis[r]))));
    }
    format!("<table class=\"g grid\"><tr><th class=\"ax\">座標(mm)</th>{head}</tr>{rows}</table>")
}

fn left_block(res: Option<&HizumiResult>, it: Option<&ItaatsuResult>) -> String {
    let mut parts = String::new();
    if let Some(res) = res {
        let st = [("平均値", res.average), ("最大値", res.maximum), ("最小値", res.minimum), ("差", res.difference())];
        let rows: String = st.iter().map(|(k, v)| format!("<tr><th>{k}</th><td class=\"r\">{}</td><td>μm</td></tr>", esc(&f0f(*v)))).collect();
        let gt = |x: f64| vba::general_text(&V::Num(x));
        let sori = format!(
            "<tr><th>幅反り</th><td class=\"r\">{}</td><td>μm</td></tr><tr><th>丈反り</th><td class=\"r\">{}</td><td>μm</td></tr>",
            esc(&gt(res.haba_max)),
            esc(&gt(res.take_max))
        );
        let obl: String = res.oblique.iter().map(|(k, v)| format!("<tr><th>{}</th><td class=\"r\">{}</td><td>μm</td></tr>", esc(k), esc(&vba::general_text(v)))).collect();
        parts.push_str(&format!(
            "<div class=\"b\">【歪情報】</div><table class=\"g s\">{rows}</table><table class=\"g s\" style=\"margin-top:2mm\">{sori}</table><div class=\"b\" style=\"margin-top:2mm\">歪算出</div><table class=\"g s\">{obl}</table>"
        ));
    }
    if let Some(it) = it {
        let blk = it.sheet_block();
        let mut body = String::new();
        for (i, row) in blk.iter().enumerate() {
            let mut row = row.clone();
            if i == 4 {
                row[0] = V::s("座標");
            }
            body.push_str("<tr>");
            for (j, v) in row.iter().enumerate() {
                body.push_str(&match v {
                    V::Empty => "<td></td>".to_string(),
                    V::Str(s) => format!("<th>{}</th>", esc(s)),
                    v if i >= 5 && j >= 1 => format!("<td class=\"r\">{}</td>", esc(&vba::format_fixed(v, 3))),
                    v => format!("<td class=\"r\">{}</td>", esc(&vba::general_text(v))),
                });
            }
            body.push_str("</tr>");
        }
        parts.push_str(&format!("<div class=\"b\" style=\"margin-top:3mm\">【板厚情報】</div><table class=\"g s\">{body}</table>"));
    }
    parts
}

const CSS: &str = "
.wrap{display:flex;gap:4mm;align-items:flex-start}
table.s th{font-weight:normal;text-align:left;background:#fff}
table.grid{font-size:6.2pt}
table.grid td{min-width:7.2mm;text-align:right;padding:0 2px;height:3.4mm}
table.grid th.ax{background:#000;color:#fff;font-weight:normal;padding:0 2px;text-align:right}
td.anom{outline:2px solid #ff0000;outline-offset:-2px}
td.mark{outline:2px solid #00ff00;outline-offset:-2px}
.legend{font-size:7pt;margin-bottom:1mm}
.legend i{display:inline-block;width:5mm;height:3mm;outline:2px solid #ff0000;outline-offset:-2px;vertical-align:middle;margin-right:2mm}
";

pub fn print_page(label: &str, res: Option<&HizumiResult>, it: Option<&ItaatsuResult>, marks: Option<&str>) -> String {
    let mut rep = Report::new(&format!("HIZUMI {label}"), PageSetup { header_left: label.into(), ..Default::default() }, CSS);
    let right = match res {
        Some(r) => format!("<div class=\"legend\"><i></i>異常値発生場所（データ置き換え済み）</div><div class=\"legend\">{}</div>{}", esc(label), grid_table(r, marks)),
        None => String::new(),
    };
    let left = left_block(res, it);
    let chart = res.map(wireframe_svg).unwrap_or_default();
    rep.add_sheet(format!("<div class=\"wrap\"><div>{left}<div style=\"margin-top:3mm\">{chart}</div></div><div>{right}</div></div>"));
    render(&rep, "")
}

fn st(size: i64) -> Style {
    Style { size: V::Int(size), ..Default::default() }
}

pub fn to_workbook(label: &str, res: Option<&HizumiResult>, it: Option<&ItaatsuResult>) -> Workbook {
    let mut wb = Workbook::default();
    let sh = wb.add_sheet("HIZUMI");
    let small = || Some(st(8));
    let medium4 = || vec!["medium".to_string(); 4];
    sh.set_ref("B2", V::s("【歪情報】"), small());
    if let Some(res) = res {
        sh.set_ref("H2", V::s("異常値発生場所（データ置き換え済み）"), small());
        sh.merges.extend(["H2:AB2".to_string(), "H3:AB3".to_string()]);
        sh.set_ref("G2", V::Empty, Some(Style { color: "FF0000".into(), edges: medium4(), ..st(8) }));
        sh.set_ref("H3", V::s(label), small());
        for (i, (k, v)) in [("平均値", res.average), ("最大値", res.maximum), ("最小値", res.minimum), ("差", res.difference())].iter().enumerate() {
            let r = 3 + i as i64;
            sh.set(r, 2, V::s(*k), small());
            sh.set(r, 3, V::Num(*v), Some(Style { num_fmt: "0".into(), ..st(8) }));
            sh.set(r, 4, V::s("μm"), small());
        }
        sh.set(8, 2, V::s("幅反り"), small());
        sh.set(8, 3, V::Num(res.haba_max), small());
        sh.set(8, 4, V::s("μm"), small());
        sh.set(9, 2, V::s("丈反り"), small());
        sh.set(9, 3, V::Num(res.take_max), small());
        sh.set(9, 4, V::s("μm"), small());
        sh.set(11, 2, V::s("歪算出"), small());
        for (i, (k, v)) in res.oblique.iter().enumerate() {
            let r = 12 + i as i64;
            sh.set(r, 2, V::s(k.clone()), small());
            sh.set(r, 3, v.clone(), small());
            sh.set(r, 4, V::s("μm"), small());
        }
        let axis = || Some(Style { color: "FFFFFF".into(), fill: "000000".into(), num_fmt: "0_ ".into(), ..st(8) });
        sh.set(4, 7, V::s("座標(mm)"), Some(Style { color: "FFFFFF".into(), fill: "000000".into(), ..st(8) }));
        for (c, x) in res.x_axis.iter().enumerate() {
            sh.set(4, 8 + c as i64, x.clone(), axis());
        }
        let flat: Vec<f64> = res.grid.iter().flatten().cloned().collect();
        let color = color_scale_3(&flat);
        for (r, row) in res.grid.iter().enumerate() {
            sh.set(5 + r as i64, 7, res.y_axis[r].clone(), axis());
            for (c, v) in row.iter().enumerate() {
                let fill = color.color(*v).trim_start_matches('#').to_uppercase();
                sh.set(
                    5 + r as i64,
                    8 + c as i64,
                    V::Num(*v),
                    Some(Style { num_fmt: "0_ ;[Red]-0 ".into(), fill, edges: if res.anomaly[r][c] { medium4() } else { Vec::new() }, ..st(8) }),
                );
            }
        }
        sh.set(47, 2, V::s(EXPLANATION), Some(Style { wrap: true, ..st(8) }));
        sh.merges.push("B47:AA59".into());
    }
    if let Some(it) = it {
        sh.set(22, 2, V::s("【板厚情報】"), small());
        for (i, row) in it.sheet_block().iter().enumerate() {
            for (j, v) in row.iter().enumerate() {
                if !v.is_empty() {
                    let nf = if i >= 5 && j >= 1 { "0.000_ ;[Red]-0.000 " } else { "" };
                    sh.set(23 + i as i64, 2 + j as i64, v.clone(), Some(Style { num_fmt: nf.into(), ..st(8) }));
                }
            }
        }
        sh.set(27, 2, V::s("座標"), small());
    }
    crate::xlsx_sheet::apply_template_to(sh, &crate::templates::template("HIZUMI(書式)", true));
    sh.print_area = "$B$2:$AC$45".into();
    sh.header_left = label.into();
    wb
}
