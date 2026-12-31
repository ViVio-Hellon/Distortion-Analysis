//! AIM検査データツールの中身(業務の処理と画面の振り分け)。窓(Tauri)には依存しない。
//! デスクトップ版(src-tauri)とブラウザ版(--browser、Axum)の両方がこれを使う。

pub mod clock;
pub mod config;
pub mod db;
pub mod logs;
pub mod pyjson;
pub mod pyval;
pub mod reach;
pub mod settings;
pub mod value;
pub mod vba;
pub mod api;
pub mod screens;
pub mod oplog;
pub mod pages;
pub mod pypath;
pub mod router;
pub mod routes;

static STARTED: once_cell::sync::Lazy<std::time::Instant> = once_cell::sync::Lazy::new(std::time::Instant::now);

/// プロセスが起きた時刻(health の稼働秒)
pub fn control_started() -> std::time::Instant {
    *STARTED
}
pub mod docs;
pub mod lot;
pub mod nas;
pub mod plate_images;
pub mod pyset;
pub mod pystr;
pub mod api_more;
pub mod analysis;
pub mod hizumi;
pub mod itaatsu;
pub mod api_got;
pub mod got;
pub mod zero_point;
pub mod sheet;
pub mod xlsx;
pub mod printing;
pub mod templates;
pub mod xlsx_sheet;
pub mod api_reports;
pub mod hizumi_sheet;
pub mod pyerr;
pub mod sheet_view;
pub mod calibration;
pub mod api_calib;
pub mod xlsx_read;
pub mod report_ops;
pub mod report;
pub mod shikake;
pub mod shikake_tables;
pub mod shikake_service;
pub mod hyoudai;
pub mod hyoudai_service;
pub mod app_config;
pub mod contract;
pub mod instance;
pub mod logging;
pub mod web;
pub mod legacy;
