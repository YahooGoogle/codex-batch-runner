import contextlib
import io
import json
import shutil
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from batch_task import runner as app


class BatchTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.out = self.root / "output"
        self.examples = app.PROJECT_ROOT / "examples"
        self.source = self.root / "tasks.xlsx"
        shutil.copy(self.examples / "tasks.xlsx", self.source)

    def batch(self, path=None, **options):
        with contextlib.redirect_stdout(io.StringIO()) as log:
            code = app.run_batch(path or self.source, None, self.out, self.root, **options)
        self.assertEqual(code, 0, log.getvalue()[-500:])
        return log.getvalue()

    def test_examples(self):
        for name in ("tasks.xlsx", "tasks.csv", "tasks.json", "tasks.txt", "prompts"):
            text = self.batch(self.examples / name, dry_run=True)
            self.assertIn("2 task(s)", text)
            self.assertIn("unit test", text)
            self.assertIn("workspace-write", text)
        self.assertFalse(self.out.exists())

    def test_validation(self):
        source = self.root / "tasks.txt"
        source.write_text("same\nsame")
        with self.assertRaisesRegex(ValueError, "duplicate"):
            self.batch(source)
        source = self.root / "tasks.json"
        source.write_text('[{"TaskID":"A","Prompt":"hello","OutputMode":"file"}]')
        self.assertIn("output=file", self.batch(source, dry_run=True, output_mode="text"))
        response = self.root / "result.json"
        response.write_text('{"status":"completed","conclusion":"ok","artifacts":[]}')
        for mode in ("auto", "text"):
            self.assertEqual(app.parse_final_response(response, self.root, mode).conclusion, "ok")
        with self.assertRaises(ValueError):
            app.parse_final_response(response, self.root, "file")

    @staticmethod
    def fake(record, *args, **kwargs):
        return {"status": "DONE", "conclusion": "=" + record.task_id}, True

    def test_reorder_and_sync(self):
        before = self.source.read_bytes()
        with patch.object(app, "run_one", self.fake):
            self.batch()
        self.assertEqual(before, self.source.read_bytes())
        book = load_workbook(self.source)
        ws = book.active
        for a, b in zip(ws[2], ws[3]):
            a.value, b.value = b.value, a.value
        book.save(self.source)
        book.close()
        self.batch(sync_only=True)
        book = load_workbook(self.source)
        ws = book.active
        col = app.header_locations(ws)["conclusion"]
        self.assertEqual(ws.cell(2, col).value, "=002")
        self.assertEqual(ws.cell(2, col).data_type, "s")
        book.close()
        self.assertIn("0 task(s)", self.batch(dry_run=True))

    def test_occupied_workbook(self):
        with patch.object(app, "run_one", self.fake), patch.object(
            app, "atomic_save", side_effect=PermissionError
        ), self.assertRaises(PermissionError):
            self.batch(write_back=True)
        self.batch(sync_only=True)
        self.assertIn("0 task(s)", self.batch(dry_run=True))

    def test_changed_and_interrupted(self):
        with patch.object(app, "run_one", self.fake):
            self.batch()
        book = load_workbook(self.source)
        book.active["B2"] = "changed"
        book.save(self.source)
        book.close()
        with self.assertRaisesRegex(ValueError, "CHANGED"):
            self.batch()
        with patch.object(app, "run_one", side_effect=KeyboardInterrupt), self.assertRaises(KeyboardInterrupt):
            self.batch(mode="new", task_ids=["001"])
        with self.assertRaisesRegex(ValueError, "INTERRUPTED"):
            self.batch()

    def test_thousand(self):
        source = self.root / "batch.json"
        tasks = [{"task_id": str(i), "prompt": str(i)} for i in range(1000)]
        source.write_text(json.dumps(tasks))
        calls = []
        lock = threading.Lock()
        first_wave = threading.Barrier(5, timeout=30)
        active = peak = 0

        def run(record, *args, **kwargs):
            nonlocal active, peak
            with lock:
                calls.append(record.task_id)
                active += 1
                peak = max(peak, active)
            if int(record.task_id) < 5:
                first_wave.wait()
            with lock:
                active -= 1
            return self.fake(record)

        with patch.object(app, "run_one", run):
            self.batch(source, task_ids=[str(i) for i in range(650)], max_workers=5)
            self.assertEqual(len(calls), 650)
            self.batch(source, max_workers=5)
        self.assertEqual(set(calls[650:]), {str(i) for i in range(650, 1000)})
        self.assertEqual(len(calls), 1000)
        self.assertEqual(peak, 5)
        self.assertEqual(len(json.loads((self.out / "summary.json").read_text())), 1000)
