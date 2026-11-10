"""画面の操作1つ1つに対応する業務処理の入口(設定・NAS・解析・DB をつなぐ)。

中身は機能ごとのファイルに分けてある(ここは名前をまとめて出すだけ。呼ぶ側は workspace.xxx のままでよい):
- lot_service.py      … ロット・板・写真・工程バー・業務上の断り(Refused)
- analysis_service.py … 歪・板厚・GOT 補正値・定盤ゼロ点
- calib_service.py    … 校正記録・旧ブックの取り込み
"""
from __future__ import annotations

from .lot_service import (  # noqa: F401
    Refused,
    need_reach,
    data_dir,
    lots,
    resolve,
    lot_detail,
    plate_path,
    plate_images,
    plate_image_file,
    plate_detail,
    lot_label_text,
    META_DATA,
    META_KOUSEI,
    _set_meta_json,
    _get_meta_json,
    _store_data_sheet,
    data_sheet_info,
    progress,
    _hiki_progress,
    _read_jyouban,
)
from .analysis_service import (  # noqa: F401
    jyouban_text,
    main_extract,
    auto_view,
    hizumi_only,
    itaatsu_only,
    analysis_for_print,
    itaatsu_for,
    GotContext,
    got_context,
    got_panel,
    zero_point_files,
    zero_point_analyze,
)
from .calib_service import (  # noqa: F401
    latest_kousei_folder,
    latest_file,
    _file_in_use,
    read_kousei_cells,
    calib_load,
    calib_state,
    calib_settings_info,
    calib_blank,
    calib_set_baselines,
    calib_set_settings,
    calib_save,
    calib_judge,
    calib_clear,
    calib_edit,
    import_workbook,
)
from . import nas_data  # noqa: F401,E402  (試験が workspace.nas_data を差し替える)
