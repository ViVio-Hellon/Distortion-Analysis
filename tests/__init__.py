"""テスト共通: データフォルダ(DB・設定・ログ)を一時フォルダへ向けてから読み込む。"""
import os
import tempfile

_TMP = tempfile.mkdtemp(prefix="aimtool_test_")
os.environ["INSPECTION_TOOL_DATA_DIR"] = _TMP

HERE = os.path.dirname(os.path.abspath(__file__))
FIXTURES = os.path.join(HERE, "fixtures")
NAS = os.path.join(FIXTURES, "nas")
VBA_XLSM = os.path.join(FIXTURES, "vba_output", "厚板校正・データ.xlsm")
AIM_XLSX = os.path.join(FIXTURES, "vba_output", "AIM.xlsx")
