from io import BytesIO
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import app as web
from tests.pdf_fixtures import save_one_table


class InlineThread:
    """Run the job deterministically while retaining the real worker/converter."""

    def __init__(self, target, args=(), **_kwargs):
        self.target = target
        self.args = args

    def start(self):
        self.target(*self.args)


class WebConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.folder = Path(self.temp.name)
        source = self.folder / "input.pdf"
        save_one_table(source, [["Code", "Product", "Count"], ["001", "Green tea", "2"]])
        self.pdf_bytes = source.read_bytes()
        self.jobs = {}
        for patcher in (patch.object(web, "TMP_ROOT", str(self.folder / "jobs")),
                        patch.object(web, "ACCESS_CODE", "test-password"),
                        patch.object(web, "_jobs", self.jobs),
                        patch.object(web.threading, "Thread", InlineThread)):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.client = web.app.test_client()
        self.headers = {"X-Access-Code": "test-password"}

    def post(self, **fields):
        return self.client.post("/api/jobs", data={
            "files": (BytesIO(self.pdf_bytes), "sample.pdf"), **fields,
        }, headers=self.headers, content_type="multipart/form-data")

    def test_invalid_modes_are_rejected_without_creating_job(self):
        for fields in ({"parser": "invalid"}, {"strategy": "invalid"}):
            with self.subTest(fields=fields):
                response = self.post(**fields)
                self.assertEqual(400, response.status_code)
                self.assertFalse(response.get_json()["ok"])
                self.assertFalse(self.jobs)

    def test_default_auto_job_download_and_upload_cleanup(self):
        response = self.post()
        self.assertEqual(200, response.status_code)
        jid = response.get_json()["id"]
        event_response = self.client.get(f"/api/jobs/{jid}/events", headers=self.headers)
        data = event_response.get_json()
        self.assertFalse(data["busy"])
        done = next(event for event in data["events"] if event["type"] == "done")
        self.assertEqual(1, done["ok"], done)
        self.assertEqual(0, done["fail"], done)
        result = self.client.get(done["download"], headers=self.headers)
        self.addCleanup(result.close)
        self.assertEqual(200, result.status_code)
        workbook = load_workbook(BytesIO(result.data))
        self.addCleanup(workbook.close)
        rows = list(workbook.active.iter_rows(values_only=True))
        self.assertIn(("001", "Green tea", "2"), rows)
        self.assertFalse(list((self.folder / "jobs" / jid / "in").rglob("*.pdf")))

    def test_explicit_modes_reach_converter(self):
        with patch.object(web.cc, "convert", wraps=web.cc.convert) as convert:
            response = self.post(parser="generic", strategy="lines", layout="separate")
        self.assertEqual(200, response.status_code)
        self.assertEqual(1, convert.call_count)
        self.assertEqual("generic", convert.call_args.kwargs["parser_mode"])
        self.assertEqual("lines", convert.call_args.kwargs["table_strategy"])
        self.assertEqual("separate", convert.call_args.kwargs["layout_mode"])
        job = self.jobs[response.get_json()["id"]]
        done = next(event for event in job["events"] if event["type"] == "done")
        self.assertEqual(1, done["ok"], done)

    def test_access_code_is_still_required(self):
        response = self.client.post("/api/jobs", data={
            "files": (BytesIO(self.pdf_bytes), "sample.pdf"),
            "parser": "generic",
        }, content_type="multipart/form-data")
        self.assertEqual(403, response.status_code)
        self.assertFalse(self.jobs)


if __name__ == "__main__":
    unittest.main()
