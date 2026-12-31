//! xlsx / xlsm の読み込み(旧ブックの取り込み・校正ファイル)。Python 版 xlsx_io.read_sheet と同じ値を返す。

use crate::value::V;
use std::collections::BTreeMap;

pub fn sheet_names(_path: &str) -> Result<Vec<String>, String> {
    Err("xlsx の読み込みはまだ移していません".into())
}

pub fn read_sheet(_path: &str, _name: &str) -> Result<BTreeMap<(i64, i64), V>, String> {
    Err("xlsx の読み込みはまだ移していません".into())
}
