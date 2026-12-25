import contextlib
import io
import json
import sys
import sysconfig
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from batch_task import runner as batch


class BatchFixture(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.input = self.root / "tasks.xlsx"
        self.template = self.root / "template.md"
        self.defaults = self.root / "defaults.json"
        self.output = self.root / "runs"
        config_patch = patch.object(batch, "DEFAULT_CONFIG", self.root / "auto.json")
        config_patch.start()
        self.addCleanup(config_patch.stop)

    def workbook(self, headers, rows):
        book = Workbook()
        sheet = book.active
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        book.save(self.input)
        book.close()

    def run_batch(self, **kwargs):
        with contextlib.redirect_stdout(io.StringIO()) as output:
            result = batch.run_batch(self.input, None, self.output, self.root, write_back=True, **kwargs)
        return result, output.getvalue()


class PromptTests(BatchFixture):
    def test_unicode_defaults_and_literal_syntax(self):
        self.workbook(["网站编号", " 内容 ", "数字", "布尔", "Prompt"],
                      [["S1", " ", 0, False, "IGNORE"],
                       ["S2", "第一行\n${不递归}", 2, True, "IGNORE"]])
        records = batch.read_records(self.input, template_mode=True)
        template = batch.PromptTemplate('${网站编号}/${task_id}/${内容}/${数字}/${布尔}/$$/{"a": 1}')
        rendered = batch.render_records(records, template, {"内容": "默认"})
        self.assertEqual(rendered[0].prompt, 'S1/S1/默认/0/False/$/{"a": 1}')
        self.assertIn("第一行\n${不递归}", rendered[1].prompt)
        self.assertNotIn("IGNORE", rendered[1].prompt)

    def test_legacy_and_preview_no_writes(self):
        self.workbook(["编号", "Prompt"], [["S1", "原提示词"]])
        before = self.input.read_bytes()
        with patch.object(batch.subprocess, "run") as process:
            result, preview = self.run_batch(dry_run=True)
        self.assertEqual(result, 0)
        self.assertIn(batch.input_for_task(batch.read_records(self.input)[0]), preview)
        process.assert_not_called()
        self.assertEqual(before, self.input.read_bytes())
        self.assertFalse(self.output.exists())

    def test_preflight_all_selected_before_side_effects(self):
        self.workbook(["编号", "地址"], [["S1", "ok"], ["S2", None], ["S3", None]])
        self.template.write_text("${地址}", encoding="utf-8")
        before = self.input.read_bytes()
        with patch.object(batch.subprocess, "run") as process:
            with self.assertRaises(ValueError) as error:
                self.run_batch(prompt_template=self.template)
        self.assertIn("S2", str(error.exception))
        self.assertIn("Excel row 3", str(error.exception))
        self.assertIn("S3", str(error.exception))
        process.assert_not_called()
        self.assertEqual(before, self.input.read_bytes())
        self.assertFalse(self.output.exists())

    def test_skip_start_and_resume(self):
        self.workbook(["编号", "地址", "Codex 状态", "Codex 会话 ID", "续跑指令"],
                      [["S0", None, None, None, None], ["S1", None, "DONE", None, None],
                       ["S2", None, None, "session", "继续检查"], ["S3", "url", None, None, None]])
        self.template.write_text("${地址}", encoding="utf-8")
        result, preview = self.run_batch(prompt_template=self.template, start_from="S1", dry_run=True)
        self.assertEqual(result, 0)
        self.assertNotIn("S0", preview)
        self.assertNotIn("S1", preview)
        self.assertIn("继续检查", preview)
        self.assertIn("url", preview)
        self.assertIn("2 task(s)", preview)

    def test_invalid_template_and_empty_render(self):
        record = batch.TaskRecord(4, "S4", "", "", "", "")
        for text in ("${坏-变量}", "${未关闭", "   "):
            with self.subTest(text=text), self.assertRaisesRegex(ValueError, "S4.*Excel row 4"):
                batch.render_records([record], batch.PromptTemplate(text), {})
        with self.assertRaisesRegex(ValueError, "Name"):
            batch.render_records([record], batch.PromptTemplate("${Name}"), {"name": "lower"})

    def test_duplicate_and_reserved_columns(self):
        for headers in (["编号", "地址", " 地址 "], ["编号", "task_id"]):
            with self.subTest(headers=headers):
                self.workbook(headers, [])
                with self.assertRaises(ValueError):
                    batch.read_records(self.input, template_mode=True)

    def test_excluded_columns_and_fixed_alias(self):
        self.workbook(["task_id", "Prompt", "续跑指令", "Codex 结论", "地址"],
                      [["S1", "old", "resume", "result", "url"]])
        record = batch.read_records(self.input, template_mode=True)[0]
        self.assertEqual(record.variables, {"task_id": "S1", "地址": "url"})
        rendered = batch.render_records([record], batch.PromptTemplate("${task_id}"), {"task_id": "bad"})
        self.assertEqual(rendered[0].prompt, "S1")

    def test_defaults_validation(self):
        for value in ([], {"x": []}, {"x": {}}, "bad"):
            self.defaults.write_text(json.dumps(value), encoding="utf-8")
            with self.subTest(value=value), self.assertRaises(ValueError):
                batch.load_prompt_defaults(self.defaults)
        self.defaults.write_text('{"x": null, "n": 0, "b": false}', encoding="utf-8")
        self.assertEqual(batch.load_prompt_defaults(self.defaults), {"x": "", "n": "0", "b": "False"})
        self.workbook(["编号", "Prompt"], [["S1", "legacy"]])
        self.assertEqual(self.run_batch(prompt_defaults=self.defaults, dry_run=True)[0], 0)

    def config(self, value, path=None):
        path = path or self.defaults
        path.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
        return path

    def test_auto_discovery_explicit_replacement_and_missing_config(self):
        self.workbook(["编号", "Prompt"], [["S1", "legacy"]])
        self.config({"execution": {"model": "auto", "max_workers": 2}}, batch.DEFAULT_CONFIG)
        _, preview = self.run_batch(dry_run=True)
        self.assertIn("Model: auto;", preview)
        self.assertIn("Max workers: 2", preview)
        self.config({"execution": {"model": "explicit"}})
        _, preview = self.run_batch(prompt_defaults=self.defaults, dry_run=True)
        self.assertIn("Model: explicit;", preview)
        self.assertIn("Max workers: 3", preview)
        with self.assertRaisesRegex(ValueError, "Could not read"):
            self.run_batch(prompt_defaults=self.root / "missing.json", dry_run=True)

    def test_config_relative_template_and_cli_override(self):
        self.workbook(["编号"], [["S1"]])
        self.template.write_text("${task_id}/${要求}", encoding="utf-8")
        self.config({"prompt_template": "template.md", "variables": {"要求": "default"},
                     "execution": {"model": "primary", "reasoning_effort": "high", "max_workers": 2}})
        # This relative filename exists beside the config, not the working directory.
        _, preview = self.run_batch(prompt_defaults=self.defaults, dry_run=True)
        self.assertIn(str(self.template.resolve()), preview)
        self.assertIn("S1/default", preview)
        override = self.root / "override.md"
        override.write_text("override ${task_id}", encoding="utf-8")
        _, preview = self.run_batch(prompt_defaults=self.defaults, prompt_template=override,
                                   model="cli:low", max_workers=1, dry_run=True)
        self.assertIn("override S1", preview)
        self.assertIn("Model: cli; reasoning effort: low", preview)
        self.assertIn("Max workers: 1", preview)

    def test_model_effort_precedence(self):
        for prefix in ("", "fallback_"):
            model_key, effort_key = prefix + "model", prefix + "reasoning_effort"
            self.config({"execution": {model_key: "configured:low", effort_key: "high"}})
            cases = [({}, ("configured", "high")),
                     ({model_key: "cli"}, ("cli", "high")),
                     ({model_key: "cli:medium"}, ("cli", "medium")),
                     ({model_key: "cli:medium", effort_key: "xhigh"}, ("cli", "xhigh")),
                     ({effort_key: "minimal"}, ("configured", "minimal"))]
            for overrides, expected in cases:
                with self.subTest(prefix=prefix, overrides=overrides):
                    config = batch.resolve_batch_config(self.defaults, None, **overrides)
                    self.assertEqual((config.execution[model_key], config.execution[effort_key]), expected)
        self.config({"execution": {"model": "configured:low", "reasoning_effort": None,
                                    "max_workers": None}})
        config = batch.resolve_batch_config(self.defaults, None)
        self.assertEqual(config.execution["reasoning_effort"], "low")
        self.assertEqual(config.execution["max_workers"], 3)

    def test_invalid_config_fails_before_side_effects(self):
        self.workbook(["编号", "Prompt"], [["S1", "legacy"]])
        before = self.input.read_bytes()
        invalid = [
            {"execution": {"reasoning_effort": "ultra"}},
            {"execution": {"reasoning_effort": []}},
            {"execution": {"fallback_reasoning_effort": False}},
            *({"execution": {"max_workers": value}} for value in (True, 0, -1, 1.5, "3")),
            *({"execution": {"model": value}} for value in ("", " ", 1, False, [])),
            {"execution": {"fallback_model": {}}},
            {"execution": {"models": "typo"}},
            {"execution": {}, "typo": 1}, {"execution": None},
            {"variables": []}, {"variables": {"x": []}}, {"prompt_template": 3},
        ]
        with patch.object(batch.subprocess, "run") as process:
            for value in invalid:
                self.config(value)
                with self.subTest(value=value), self.assertRaises(ValueError):
                    self.run_batch(prompt_defaults=self.defaults)
            process.assert_not_called()
        self.assertEqual(before, self.input.read_bytes())
        self.assertFalse(self.output.exists())

    def test_cli_does_not_supply_worker_default(self):
        with patch.object(batch.sys, "argv", ["batch"]):
            args = batch.parse_args()
        self.assertIsNone(args.max_workers)
        self.assertIsNone(args.model)

    def test_config_models_reach_primary_and_fallback_commands(self):
        self.workbook(["编号", "Prompt"], [["S1", "legacy"]])
        self.config({"execution": {"model": "primary:low", "reasoning_effort": "high",
                                    "fallback_model": "backup:medium", "max_workers": 1}})
        commands = []

        def fake_run(command, **kwargs):
            commands.append(command)
            kwargs["stdout"].write("session id: mock-session\n503 service unavailable\n")
            return subprocess.CompletedProcess(command, 1)

        with patch.object(batch, "resolve_codex_command", return_value="fake"), \
             patch.object(batch.subprocess, "run", side_effect=fake_run), \
             patch.object(batch.time, "sleep"):
            result, _ = self.run_batch(prompt_defaults=self.defaults)
        self.assertEqual(result, 1)
        self.assertEqual(len(commands), batch.MAX_TRANSIENT_RETRIES + 2)
        for command in commands[:-1]:
            self.assertEqual(command[command.index("--model") + 1], "primary")
            self.assertEqual(command[command.index("-c") + 1], 'model_reasoning_effort="high"')
        self.assertEqual(commands[-1][commands[-1].index("--model") + 1], "backup")
        self.assertEqual(commands[-1][commands[-1].index("-c") + 1], 'model_reasoning_effort="medium"')
        self.assertIn("resume", commands[-1])

    def test_execution_retry_archive_and_result_writeback(self):
        self.workbook(["编号", "地址"], [["S1", "url"]])
        self.template.write_text("${task_id}: ${地址}", encoding="utf-8")
        attempts = []

        def fake_run(command, **kwargs):
            attempts.append(kwargs["input"].decode("utf-8"))
            kwargs["stdout"].write("session id: mock-session\n")
            if len(attempts) == 1:
                kwargs["stdout"].write("503 service unavailable\n")
                return subprocess.CompletedProcess(command, 1)
            (self.root / "artifact.txt").write_text("result", encoding="utf-8")
            final = Path(command[command.index("--output-last-message") + 1])
            final.write_text(json.dumps({"status": "completed", "conclusion": "完成",
                                        "artifacts": [{"path": "artifact.txt", "description": "结果"}]}),
                             encoding="utf-8")
            self.assertIn("resume", command)
            return subprocess.CompletedProcess(command, 0)

        with patch.object(batch, "resolve_codex_command", return_value="fake"), \
             patch.object(batch.subprocess, "run", side_effect=fake_run), \
             patch.object(batch.time, "sleep"):
            result, _ = self.run_batch(prompt_template=self.template)
        self.assertEqual(result, 0)
        files = sorted(self.output.glob("runs/*/row_2_S1/prompts/*_attempt_*.txt"))
        self.assertEqual([p.read_text(encoding="utf-8") for p in files], attempts)
        self.assertIn("S1: url", attempts[0])
        self.assertIn(batch.DEFAULT_RESUME_MESSAGE, attempts[1])
        book = load_workbook(self.input)
        self.addCleanup(book.close)
        sheet = book.active
        columns = batch.header_locations(sheet, require_prompt=False)
        self.assertEqual(sheet.cell(2, columns["status"]).value, "DONE")
        self.assertEqual(sheet.cell(2, 2).value, "url")


class IterationTests(BatchFixture):
    """Behavioral checks using temporary workbooks and a simulated CLI."""

    def metadata(self):
        return sorted(self.output.glob("runs/*/row_*/metadata.json"))

    def fake_success(self, command, **kwargs):
        self.commands.append((command, kwargs["input"].decode("utf-8")))
        kwargs["stdout"].write("session id: new-session\n")
        artifact = self.root / "result.txt"
        self.artifact_version = getattr(self, "artifact_version", 0) + 1
        artifact.write_text(f"version {self.artifact_version}", encoding="utf-8")
        Path(command[command.index("--output-last-message") + 1]).write_text(
            json.dumps({"status": "completed", "conclusion": "done",
                        "artifacts": [{"path": "result.txt", "description": "result"}]}), encoding="utf-8")
        return subprocess.CompletedProcess(command, 0)

    def execute(self, **kwargs):
        self.commands = []
        with patch.object(batch, "resolve_codex_command", return_value="fake"), \
             patch.object(batch.subprocess, "run", side_effect=self.fake_success):
            return self.run_batch(**kwargs)

    def test_exact_selection_includes_done_and_retains_order(self):
        records = [batch.TaskRecord(i, name, "prompt", "", status, "")
                   for i, name, status in [(2, "S1", "DONE"), (3, "S2", ""), (4, "S3", "DONE")]]
        selected = batch.records_to_run(records, None, False, ["S3", "S1", "S3"])
        self.assertEqual([r.task_id for r in selected], ["S1", "S3"])
        with self.assertRaisesRegex(ValueError, "missing"):
            batch.records_to_run(records, None, False, ["S1", "missing"])
        with self.assertRaisesRegex(ValueError, "mutually exclusive"):
            batch.records_to_run(records, "S1", False, ["S1"])
        with patch.object(batch.sys, "argv", ["batch", "--task-id", "S1", "--start-from", "S2"]), \
             contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            batch.parse_args()
        with patch.object(batch.sys, "argv", ["batch", "--task-id", "S1", "--task-id", "S2", "--mode", "new"]):
            self.assertEqual(batch.parse_args().task_ids, ["S1", "S2"])

    def test_modes_send_correct_prompt_and_session(self):
        for mode in ("auto", "resume", "refresh", "new"):
            with self.subTest(mode=mode):
                self.output = self.root / mode  # independent first imports
                self.workbook(["编号", "地址", "续跑指令", "Codex 会话 ID", "Codex 状态"],
                              [["S1", "updated-url", "specific feedback", "old-session", "DONE"]])
                self.template.write_text("LATEST ${地址}", encoding="utf-8")
                result, _ = self.execute(mode=mode, task_ids=["S1"], prompt_template=self.template)
                self.assertEqual(result, 0)
                command, message = self.commands[0]
                self.assertEqual("resume" in command, mode != "new")
                self.assertEqual("LATEST updated-url" in message, mode in {"refresh", "new"})
                self.assertEqual("specific feedback" in message, mode != "new")
                self.assertNotIn("old-session", command if mode == "new" else [])
                metadata = json.loads(self.metadata()[-1].read_text(encoding="utf-8"))
                self.assertEqual(metadata["source_session_id"], "old-session")
                self.assertEqual(metadata["result_session_id"], "new-session")

    def test_preflight_mode_requirements_have_no_side_effects(self):
        self.workbook(["编号", "Prompt", "Codex 会话 ID"], [["S1", "valid", None], ["S2", None, "sid"]])
        before = self.input.read_bytes()
        for mode, ids, error in [("resume", ["S1"], "session"), ("refresh", ["S1"], "session"),
                                 ("resume", ["S2"], "续跑指令"), ("new", ["S2"], "Prompt"),
                                 ("new", ["unknown"], "not found")]:
            with self.subTest(mode=mode, ids=ids), patch.object(batch.subprocess, "run") as process:
                with self.assertRaisesRegex(ValueError, error):
                    self.run_batch(mode=mode, task_ids=ids)
                process.assert_not_called()
        self.assertEqual(before, self.input.read_bytes())
        self.assertFalse(self.output.exists())

    def test_unselected_missing_prompts_and_resume_without_prompt_header(self):
        self.workbook(["编号", "Prompt"], [["S1", "valid"], ["S2", None]])
        result, _ = self.run_batch(mode="new", task_ids=["S1"], dry_run=True)
        self.assertEqual(result, 0)
        self.workbook(["编号", "Codex 会话 ID", "续跑指令"], [["S1", "sid", "feedback"]])
        result, preview = self.run_batch(mode="resume", task_ids=["S1"], dry_run=True)
        self.assertEqual(result, 0)
        self.assertIn("mode=resume", preview)
        self.assertIn("session=sid", preview)
        self.assertIn("Artifact archive:", preview)
        self.assertFalse(self.output.exists())

    def test_refresh_validates_template_but_resume_ignores_variables(self):
        self.workbook(["编号", "Codex 会话 ID", "续跑指令"], [["S1", "sid", "feedback"]])
        self.template.write_text("${missing}", encoding="utf-8")
        self.run_batch(mode="resume", task_ids=["S1"], prompt_template=self.template, dry_run=True)
        with self.assertRaisesRegex(ValueError, "missing"):
            self.run_batch(mode="refresh", task_ids=["S1"], prompt_template=self.template, dry_run=True)
        self.assertFalse(self.output.exists())

    def test_two_rounds_preserve_outputs_and_previous_cells(self):
        self.workbook(["编号", "Prompt"], [["S1", "initial"]])
        self.execute(task_ids=["S1"], mode="new")
        first = self.metadata()[0]
        saved_files = {p: p.read_bytes() for p in first.parent.rglob("*") if p.is_file()}
        self.execute(task_ids=["S1"], mode="refresh")
        second = self.metadata()[1]
        self.assertNotEqual(first, second)
        for path, content in saved_files.items():
            self.assertEqual(path.read_bytes(), content)
        snapshot = json.loads((second.parent / "previous_result.json").read_text(encoding="utf-8"))
        self.assertEqual(snapshot["values"]["status"], "DONE")
        self.assertEqual(Path(snapshot["values"]["history_dir"]), first.parent)
        self.assertEqual((first.parent / "artifacts" / "result.txt").read_text(encoding="utf-8"), "version 1")
        self.assertEqual((second.parent / "artifacts" / "result.txt").read_text(encoding="utf-8"), "version 2")
        book = load_workbook(self.input)
        try:
            locations = batch.header_locations(book.active, require_prompt=False)
            self.assertEqual(Path(book.active.cell(2, locations["history_dir"]).value), second.parent)
            self.assertNotIn("Codex 历史目录", batch.records_from_sheet(book.active, template_mode=True)[0].variables)
        finally:
            book.close()

    def test_new_session_retry_never_uses_old_session(self):
        self.workbook(["编号", "Prompt", "Codex 会话 ID", "续跑指令"],
                      [["S1", "latest", "old-session", "old feedback"]])
        self.commands = []
        calls = []

        def fake(command, **kwargs):
            calls.append(command)
            if len(calls) == 1:
                kwargs["stdout"].write("session id: new-session\n503 service unavailable\n")
                Path(command[command.index("--output-last-message") + 1]).write_text("partial", encoding="utf-8")
                return subprocess.CompletedProcess(command, 1)
            return self.fake_success(command, **kwargs)

        with patch.object(batch, "resolve_codex_command", return_value="fake"), \
             patch.object(batch.subprocess, "run", side_effect=fake), patch.object(batch.time, "sleep"):
            result, _ = self.run_batch(mode="new")
        self.assertEqual(result, 0)
        self.assertNotIn("resume", calls[0])
        self.assertEqual(calls[1][-3:], ["resume", "new-session", "-"])
        self.assertNotIn("old-session", str(calls))
        self.assertNotIn("old feedback", self.commands[0][1])
        directory = self.metadata()[0].parent
        self.assertEqual(len(list(directory.glob("attempt_*.json"))), 2)
        self.assertEqual(len(list((directory / "logs").glob("attempt_*.log"))), 2)
        self.assertEqual((directory / "final_messages/attempt_1.json").read_text(encoding="utf-8"), "partial")

    def test_retry_uses_current_error_and_preserves_auto_feedback(self):
        self.workbook(["编号", "Prompt", "Codex 会话 ID", "续跑指令"],
                      [["S1", "prompt", "sid", "custom feedback"]])
        messages = []

        def fake(command, **kwargs):
            messages.append(kwargs["input"].decode("utf-8"))
            kwargs["stdout"].write("503 service unavailable\n" if len(messages) == 1 else "permanent error\n")
            return subprocess.CompletedProcess(command, 1)

        with patch.object(batch, "resolve_codex_command", return_value="fake"), \
             patch.object(batch.subprocess, "run", side_effect=fake), patch.object(batch.time, "sleep"):
            result, _ = self.run_batch()
        self.assertEqual(result, 1)
        self.assertEqual(len(messages), 2)
        self.assertTrue(all("custom feedback" in message for message in messages))

    def test_execution_exception_preserves_input_and_history(self):
        self.workbook(["编号", "Prompt", "Codex 会话 ID"], [["S1", "latest", "old-session"]])
        for exception_site in ("resolve", "subprocess"):
            with self.subTest(exception_site=exception_site):
                resolver = {"side_effect": FileNotFoundError("missing CLI")} if exception_site == "resolve" else {"return_value": "fake"}
                with patch.object(batch, "resolve_codex_command", **resolver), \
                     patch.object(batch.subprocess, "run", side_effect=OSError("start failed")):
                    result, _ = self.run_batch(mode="new", task_ids=["S1"])
                self.assertEqual(result, 1)
                history = self.metadata()[-1]
                data = json.loads(history.read_text(encoding="utf-8"))
                self.assertEqual(data["status"], "FAILED")
                self.assertEqual(data["result_session_id"], "")
                self.assertIn("latest", (history.parent / "input.txt").read_text(encoding="utf-8"))

    def test_archive_directories_overlap_and_failure(self):
        directory = self.root / "files"
        directory.mkdir()
        (directory / "one.txt").write_text("one", encoding="utf-8")
        entries = [{"path": "files/one.txt"}, {"path": "files"}]
        report = batch.archive_artifacts(entries, self.root, self.output / "artifacts", self.output)
        self.assertEqual(report["errors"], [])
        self.assertEqual(len(report["artifacts"]), 2)
        self.assertEqual((self.output / "artifacts/files/one.txt").read_text(encoding="utf-8"), "one")
        for path in (".", "../outside", "runs"):
            report = batch.archive_artifacts([{"path": path}], self.root, self.output / "copy", self.output)
            self.assertTrue(report["errors"])

    def test_archive_failure_preserves_execution_result(self):
        self.workbook(["编号", "Prompt"], [["S1", "prompt"]])
        with patch.object(batch.shutil, "copy2", side_effect=OSError("copy failed")):
            result, _ = self.execute()
        self.assertEqual(result, 1)
        metadata = json.loads(self.metadata()[0].read_text(encoding="utf-8"))
        self.assertEqual(metadata["status"], "ARCHIVE_FAILED")
        self.assertEqual(metadata["execution_result"]["status"], "DONE")
        self.assertIn("copy failed", metadata["result"]["error"])
        self.assertTrue(list(self.metadata()[0].parent.glob("final_messages/*.json")))

    def test_failed_blocked_invalid_and_unsafe_results_keep_history(self):
        self.workbook(["编号", "Prompt"], [["S1", "prompt"]])
        for status in ("blocked", "failed", "invalid", "unsafe"):
            self.commands = []

            def fake(command, **kwargs):
                result = self.fake_success(command, **kwargs)
                final = Path(command[command.index("--output-last-message") + 1])
                data = json.loads(final.read_text(encoding="utf-8"))
                if status == "invalid":
                    final.write_text("not json", encoding="utf-8")
                else:
                    if status == "unsafe":
                        data["artifacts"][0]["path"] = "../outside"
                    else:
                        data["status"] = status
                    final.write_text(json.dumps(data), encoding="utf-8")
                return result

            with self.subTest(status=status), patch.object(batch, "resolve_codex_command", return_value="fake"), \
                 patch.object(batch.subprocess, "run", side_effect=fake):
                result, _ = self.run_batch(mode="new", task_ids=["S1"])
            self.assertEqual(result, 1)
            path = self.metadata()[-1]
            data = json.loads(path.read_text(encoding="utf-8"))
            self.assertEqual(data["status"], status.upper() if status in {"blocked", "failed"} else "RESULT_INVALID")
            self.assertEqual((path.parent / "artifacts/result.txt").exists(), status in {"blocked", "failed"})
            self.assertTrue((path.parent / "final_messages/attempt_1.json").exists())

    def test_legacy_files_preserved_and_new_history_paths_do_not_collide(self):
        self.workbook(["编号", "Prompt", "Codex 日志", "Codex 结论"],
                      [["S/1", "prompt", "old-log-reference", "old conclusion"],
                       ["S?1", "prompt", None, None]])
        old_log = self.output / "logs/S_1.log"
        old_final = self.output / "final_messages/S_1.json"
        for path in (old_log, old_final):
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("legacy", encoding="utf-8")
        result, _ = self.execute(max_workers=1)
        self.assertEqual(result, 0)
        self.assertEqual(len(self.metadata()), 2)
        for path in (old_log, old_final):
            self.assertEqual(path.read_text(encoding="utf-8"), "legacy")
        first = self.metadata()[0].parent
        snapshot = json.loads((first / "previous_result.json").read_text(encoding="utf-8"))
        self.assertEqual(snapshot["values"]["conclusion"], "old conclusion")
        self.assertEqual(snapshot["values"]["log_file"], "old-log-reference")

    def test_archive_rejects_outside_links_and_cycles(self):
        source = self.root / "linked"
        source.mkdir()
        with tempfile.TemporaryDirectory() as outside:
            try:
                (source / "external").symlink_to(outside, target_is_directory=True)
            except OSError:
                self.skipTest("Creating symlinks requires host privileges")
            report = batch.archive_artifacts([{"path": "linked"}], self.root,
                                             self.output / "artifacts", self.output)
            self.assertTrue(report["errors"])
            (source / "external").unlink()
        (source / "cycle").symlink_to(source, target_is_directory=True)
        report = batch.archive_artifacts([{"path": "linked"}], self.root,
                                         self.output / "artifacts", self.output)
        self.assertTrue(report["errors"])


class ProjectLayoutTests(unittest.TestCase):
    def test_default_project_paths(self):
        root = Path(__file__).resolve().parents[1]
        self.assertEqual(batch.PROJECT_ROOT, root)
        self.assertEqual(batch.DEFAULT_INPUT, root / "examples" / "tasks.xlsx")
        self.assertEqual(batch.DEFAULT_CONFIG, root / "config" / "prompt_defaults.json")
        self.assertEqual(batch.default_output_dir(Path("elsewhere/tasks.xlsx")),
                         root / "output" / "tasks_codex_runs")

    def test_project_config_resolves_template(self):
        config = batch.load_batch_config(batch.PROJECT_ROOT / "config" / "prompt_defaults.example.json")
        self.assertEqual(config.prompt_template,
                         batch.PROJECT_ROOT / "examples" / "template.md")
        self.assertTrue(config.prompt_template.is_file())

    def test_all_entrypoints_from_another_working_directory(self):
        executable = Path(sys.executable)
        console = Path(sysconfig.get_path("scripts")) / ("batch-task.exe" if sys.platform == "win32" else "batch-task")
        commands = [
            [str(executable), str(batch.PROJECT_ROOT / "run_codex_prompt_batch.py")],
            [str(executable), "-m", "batch_task"],
            [str(console)],
        ]
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            workbook = root / "tasks.xlsx"
            book = Workbook()
            book.active.append(["TaskID", "Prompt"])
            book.active.append(["LAYOUT1", "https://example.com"])
            book.save(workbook)
            book.close()
            before = workbook.read_bytes()
            output_before = set((batch.PROJECT_ROOT / "output").rglob("*"))
            for command in commands:
                with self.subTest(entrypoint=command):
                    help_result = subprocess.run(command + ["--help"], cwd=root,
                                                 capture_output=True, timeout=30)
                    self.assertEqual(help_result.returncode, 0, help_result.stderr)
                    self.assertIn(b"--dry-run", help_result.stdout)
                    result = subprocess.run(
                        command + ["--input-file", "tasks.xlsx", "--dry-run",
                                   "--codex-command", "nonexistent-codex-for-dry-run"],
                        cwd=root, capture_output=True, timeout=30,
                    )
                    self.assertEqual(result.returncode, 0, result.stderr)
                    self.assertIn(b"LAYOUT1", result.stdout)
                    self.assertIn(b"https://example.com", result.stdout)
                    self.assertEqual(workbook.read_bytes(), before)
                    self.assertEqual(set(root.iterdir()), {workbook})
            self.assertEqual(set((batch.PROJECT_ROOT / "output").rglob("*")), output_before)


if __name__ == "__main__":
    unittest.main()
