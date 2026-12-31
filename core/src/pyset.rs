//! CPython の set の並び(反復の順番)を再現する。`max(set(xs), key=xs.count)` の同点の選び方を Python 版と同じにするため。
//! 対象は「整数2つの組」だけ(画像の大きさ)。CPython 3.8 以降の tuple の hash と、set の表の置き方。

const XXPRIME_1: u64 = 11400714785074694791;
const XXPRIME_2: u64 = 14029467366897019727;
const XXPRIME_5: u64 = 2870177450012600261;

fn int_hash(v: i64) -> u64 {
    // Python の hash(int)(小さな値はそのまま。-1 は -2)
    const MODULUS: i128 = (1i128 << 61) - 1;
    let mut h = (v as i128).rem_euclid(MODULUS) as i64;
    if v < 0 {
        h = -(((-(v as i128)) % MODULUS) as i64);
    }
    if h == -1 {
        h = -2;
    }
    h as u64
}

/// hash((a, b))
pub fn tuple_hash(items: &[i64]) -> i64 {
    let mut acc = XXPRIME_5;
    for v in items {
        let lane = int_hash(*v);
        acc = acc.wrapping_add(lane.wrapping_mul(XXPRIME_2));
        acc = acc.rotate_left(31);
        acc = acc.wrapping_mul(XXPRIME_1);
    }
    acc = acc.wrapping_add((items.len() as u64) ^ (XXPRIME_5 ^ 3527539));
    if acc == u64::MAX {
        return 1546275796;
    }
    acc as i64
}

const LINEAR_PROBES: usize = 9;
const PERTURB_SHIFT: u32 = 5;

fn insert(table: &mut [Option<((i64, i64), i64)>], key: (i64, i64), hash: i64) {
    let mask = table.len() - 1;
    let mut perturb = hash as u64;
    let mut i = (hash as u64 as usize) & mask;
    loop {
        let probes = if i + LINEAR_PROBES <= mask { LINEAR_PROBES } else { 0 };
        for k in 0..=probes {
            let j = i + k;
            if table[j].is_none() {
                table[j] = Some((key, hash));
                return;
            }
        }
        perturb >>= PERTURB_SHIFT;
        i = (i.wrapping_mul(5).wrapping_add(1).wrapping_add(perturb as usize)) & mask;
    }
}

/// set(xs) を反復したときの順番
pub fn set_order(xs: &[(i64, i64)]) -> Vec<(i64, i64)> {
    let mut table: Vec<Option<((i64, i64), i64)>> = vec![None; 8];
    let mut used = 0usize;
    let mut fill = 0usize;
    for x in xs {
        if table.iter().flatten().any(|(k, _)| k == x) {
            continue;
        }
        let h = tuple_hash(&[x.0, x.1]);
        insert(&mut table, *x, h);
        used += 1;
        fill += 1;
        let mask = table.len() - 1;
        if fill * 5 >= mask * 3 {
            let minused = if used > 50000 { used * 2 } else { used * 4 };
            let mut newsize = 8usize;
            while newsize <= minused {
                newsize <<= 1;
            }
            let old: Vec<((i64, i64), i64)> = table.iter().flatten().cloned().collect();
            table = vec![None; newsize];
            for (k, hh) in old {
                insert(&mut table, k, hh);
            }
            fill = used;
        }
    }
    table.into_iter().flatten().map(|(k, _)| k).collect()
}

/// `max(set(xs), key=xs.count)`
pub fn most_common(xs: &[(i64, i64)]) -> Option<(i64, i64)> {
    let order = set_order(xs);
    let mut best: Option<((i64, i64), usize)> = None;
    for k in order {
        let n = xs.iter().filter(|x| **x == k).count();
        if best.map(|b| n > b.1).unwrap_or(true) {
            best = Some((k, n));
        }
    }
    best.map(|b| b.0)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn pythonと同じ並び() {
        assert_eq!(tuple_hash(&[4, 4]), 3883364387212965600);
        assert_eq!(tuple_hash(&[30, 20]), -2211873820438546742);
        assert_eq!(tuple_hash(&[12, 8]), -5353040571124320547);
        assert_eq!(set_order(&[(30, 20), (4, 4)]), vec![(4, 4), (30, 20)]);
        assert_eq!(set_order(&[(10, 20), (12, 8)]), vec![(12, 8), (10, 20)]);
    }
}
