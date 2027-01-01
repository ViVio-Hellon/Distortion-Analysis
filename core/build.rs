//! 版の番号は config/app.json の version だけで決める(ほかはここから作る)。
fn main() {
    let p = "../config/app.json";
    println!("cargo:rerun-if-changed={p}");
    let v: serde_json::Value = serde_json::from_str(&std::fs::read_to_string(p).expect(p)).expect("app.json");
    println!("cargo:rustc-env=AIM_VERSION={}", v["version"].as_str().expect("version"));
}
