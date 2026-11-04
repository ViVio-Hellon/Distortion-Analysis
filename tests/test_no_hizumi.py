"""歪(HIZUMI)のデータが無い板: エラー番号付きの想定外エラーにせず、「データがありません」を短く出す。"""
import unittest
from unittest import mock

from inspection_tool import hizumi
from inspection_tool.jyouban import JyoubanError

from .test_web import LOT, WebBase


def no_hizumi(*a, **k):
    raise JyoubanError("HIZUMI データがありません")


class 歪のデータが無い(WebBase):
    def test_ボタンは_データがありません_だけ(self):
        with mock.patch.object(hizumi, "analyze", side_effect=no_hizumi):
            for path in ("/api/analysis/main", "/api/analysis/hizumi"):
                r = self.post(path, dict(LOT, anomaly=True))
                j = r.get_json()
                self.assertEqual((r.status_code, j["error"]["code"], j["error"]["message"]), (422, "no_data", "データがありません"), path)
                self.assertNotIn("エラー番号", j["error"]["message"])

    def test_開いたときは板厚だけ出して1回知らせる(self):
        with mock.patch.object(hizumi, "analyze", side_effect=no_hizumi):
            r = self.post("/api/analysis/auto", dict(LOT, anomaly=True))
        j = r.get_json()
        self.assertEqual(r.status_code, 200)
        self.assertEqual((j["hizumi"], j["notice"], j["kind"]), (None, "歪のデータがありません", "itaatsu"))
        self.assertIsNotNone(j["itaatsu"])


if __name__ == "__main__":
    unittest.main()
