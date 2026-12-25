"""Run and resume batches of Codex CLI tasks."""

from __future__ import annotations

import argparse
import csv
import sqlite3
from contextlib import nullcontext
from .inputs import read_rows
from .state import State, digest, writer
import json
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
from copy import copy
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from string import Template
from typing import Any, Iterable
from uuid import uuid4

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_INPUT = PROJECT_ROOT / "examples" / "tasks.xlsx"
DEFAULT_SHEET = None
DEFAULT_MAX_WORKERS = 3
DEFAULT_CONFIG = PROJECT_ROOT / "config" / "prompt_defaults.json"
DEFAULT_RESUME_MESSAGE = "请继续并完成原任务，不要重复已经完成的工作。"
FINAL_RESPONSE_INSTRUCTION = """
Report the result using the provided JSON schema in the user's language.
Only list actual output files inside the repository, using relative paths.
""".strip()

SESSION_ID_RE = re.compile(r"(?im)^\s*session\s+id:\s*([^\s]+)\s*$")
ANSI_ESCAPE_RE = re.compile(r"\x1b\[[0-?]*[ -/]*[@-~]")
# XLSX worksheet strings are XML 1.0 text and cannot contain most C0 control
# characters. Codex logs (and copied page content within them) can contain
# these bytes even after ANSI escape sequences have been removed.
ILLEGAL_EXCEL_CHARACTER_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
FILENAME_RE = re.compile(r"[^0-9A-Za-z._-]+")
TRANSIENT_ERROR_RE = re.compile(
    r"(?is)(?:\b(?:503|429)\b.*(?:service unavailable|too many requests|no available channel)?|"
    r"no available channel|connection (?:reset|refused|aborted)|"
    r"(?:timed out|timeout)|temporarily unavailable)"
)
MAX_TRANSIENT_RETRIES = 3
RETRY_DELAY_MIN_SECONDS = 1.0
RETRY_DELAY_MAX_SECONDS = 3.0
REASONING_EFFORTS = ("minimal", "low", "medium", "high", "xhigh")

INPUT_HEADER_ALIASES = {
    "task_id": {"网站编号", "网站编号id", "编号", "task_id", "task id", "website_no", "websiteno"},
    "output_mode": {"output_mode", "结果模式"},
    "prompt": {"prompt", "提示词", "任务prompt", "任务提示词"},
    "resume_message": {"codex续跑指令", "codex_resume_message", "resume_message", "续跑指令"},
}

RESULT_HEADERS = {
    "run_id": "Codex 运行 ID",
    "history_dir": "Codex 历史目录",
    "session_id": "Codex 会话 ID",
    "status": "Codex 状态",
    "started_at": "Codex 开始时间",
    "finished_at": "Codex 结束时间",
    "exit_code": "Codex 退出码",
    "log_file": "Codex 日志",
    "log_summary": "Codex 日志摘要",
    "conclusion": "Codex 结论",
    "artifacts": "Codex 产物",
    "error": "Codex 错误",
}

FINAL_RESPONSE_SCHEMA: dict[str, Any] = {
    "type": "object",
    "additionalProperties": False,
    "required": ["status", "conclusion", "artifacts"],
    "properties": {
        "status": {"type": "string", "enum": ["completed", "blocked", "failed"]},
        "conclusion": {"type": "string", "minLength": 1, "maxLength": 4000},
        "artifacts": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["path", "description"],
                "properties": {
                    "path": {"type": "string", "minLength": 1},
                    "description": {"type": "string", "minLength": 1, "maxLength": 1000},
                },
            },
        },
    },
}


@dataclass(frozen=True)
class TaskRecord:
    excel_row: int
    task_id: str
    prompt: str
    session_id: str
    status: str
    resume_message: str
    variables: dict[str, str] = field(default_factory=dict)
    output_mode: str = ""
    previous: dict = field(default_factory=dict)


@dataclass(frozen=True)
class TaskPlan:
    record: TaskRecord
    mode: str
    action: str
    source_session_id: str
    input_text: str


def prepare_tasks(records: list[TaskRecord], mode: str, template: PromptTemplate | None,
                  defaults: dict[str, str]) -> list[TaskPlan]:
    """Resolve and validate every selected task before producing side effects."""
    if mode not in {"auto", "resume", "refresh", "new"}:
        raise ValueError(f"Unknown execution mode: {mode}")
    plans = []
    errors = []
    for source in records:
        context = f"Task {source.task_id!r}, Excel row {source.excel_row}"
        try:
            if mode in {"resume", "refresh"} and not source.session_id:
                raise ValueError(f"{context}: {mode} requires a session id")
            if mode == "resume" and not source.resume_message:
                raise ValueError(f"{context}: resume requires a non-empty 续跑指令")
            full_prompt = mode in {"refresh", "new"} or not source.session_id
            record = source
            if full_prompt:
                record = replace(source, session_id="")
                if mode == "new":
                    record = replace(record, resume_message="")
                if template is not None:
                    record = render_records([record], template, defaults)[0]
                if not record.prompt:
                    raise ValueError(f"{context}: missing or empty Prompt")
                if mode == "refresh":
                    message = ("以下是本轮完整要求，替代历史中与之冲突的要求。\n\n"
                               + record.prompt)
                    if source.resume_message:
                        message += "\n\n以下反馈补充本轮要求：\n" + source.resume_message
                    record = replace(record, session_id=source.session_id, resume_message=message)
            action = "resume" if record.session_id else "run new task"
            plans.append(TaskPlan(record, mode, action, source.session_id, input_for_task(record)))
        except ValueError as exc:
            errors.append(str(exc))
    if errors:
        raise ValueError("Task preflight failed:\n" + "\n".join(errors))
    return plans


class PromptTemplate(Template):
    """String templates with case-sensitive Unicode (including Chinese) names."""

    idpattern = r"[^\W\d]\w*"
    flags = re.VERBOSE


@dataclass(frozen=True)
class BatchConfig:
    prompt_template: Path | None = None
    execution: dict[str, Any] = field(default_factory=dict)
    variables: dict[str, str] = field(default_factory=dict)


def validate_execution(values: dict[str, Any]) -> None:
    allowed = {"model", "reasoning_effort", "fallback_model", "fallback_reasoning_effort", "max_workers"}
    unknown = values.keys() - allowed
    if unknown:
        raise ValueError(f"Unknown execution fields: {', '.join(sorted(unknown))}")
    for name, value in values.items():
        if value is None:
            continue
        if name == "max_workers":
            if type(value) is not int or value < 1:
                raise ValueError("execution.max_workers must be a positive integer (not boolean)")
        elif name.endswith("reasoning_effort"):
            if not isinstance(value, str) or value not in REASONING_EFFORTS:
                raise ValueError(f"execution.{name} must be one of {REASONING_EFFORTS}, or null")
        elif not isinstance(value, str) or not value.strip():
            raise ValueError(f"execution.{name} must be a non-empty string or null")


def load_batch_config(path: Path | None) -> BatchConfig:
    if path is None:
        return BatchConfig()
    try:
        values = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, UnicodeError, ValueError) as exc:
        raise ValueError(f"Could not read prompt defaults {path}: {exc}") from exc
    if not isinstance(values, dict):
        raise ValueError("Prompt defaults/config must be a JSON object")
    reserved = {"prompt_template", "execution", "variables"}
    execution: dict[str, Any] = {}
    template_path = None
    if values.keys() & reserved:
        unknown = values.keys() - reserved
        if unknown:
            raise ValueError(f"Unknown config fields: {', '.join(sorted(unknown))}")
        execution = values.get("execution", {})
        if not isinstance(execution, dict):
            raise ValueError("execution must be a JSON object")
        validate_execution(execution)
        execution = {name: value.strip() if isinstance(value, str) else value
                     for name, value in execution.items() if value is not None}
        template_value = values.get("prompt_template")
        if template_value is not None:
            if not isinstance(template_value, str) or not template_value.strip():
                raise ValueError("prompt_template must be a non-empty path string or null")
            template_path = (path.resolve().parent / template_value.strip()).resolve()
        values = values.get("variables", {})
        if not isinstance(values, dict):
            raise ValueError("variables must be a JSON object")
    for name, value in values.items():
        if value is not None and not isinstance(value, (str, int, float, bool)):
            raise ValueError(f"Prompt default {name!r} must be a string, number, boolean, or null")
    return BatchConfig(template_path, execution, {name: clean(value) for name, value in values.items()})


def load_prompt_defaults(path: Path | None) -> dict[str, str]:
    """Read variables from either the legacy flat JSON or the structured config."""
    return load_batch_config(path).variables


def resolve_batch_config(
    config_path: Path | None, prompt_template: Path | None, **overrides: Any
) -> BatchConfig:
    selected_path = config_path
    if selected_path is None and DEFAULT_CONFIG.exists():
        selected_path = DEFAULT_CONFIG
    config = load_batch_config(selected_path)
    validate_execution(overrides)
    execution = dict(config.execution)
    # Resolve each source separately so CLI shorthand depth beats config depth,
    # while a CLI model without shorthand still inherits the configured depth.
    for model_key, effort_key in (("model", "reasoning_effort"),
                                  ("fallback_model", "fallback_reasoning_effort")):
        configured_model, configured_effort = split_model_spec(
            execution.get(model_key), execution.get(effort_key)
        )
        cli_model, cli_effort = split_model_spec(overrides.get(model_key), overrides.get(effort_key))
        execution[model_key] = cli_model if cli_model is not None else configured_model
        execution[effort_key] = cli_effort if cli_effort is not None else configured_effort
    workers = overrides.get("max_workers")
    execution["max_workers"] = workers if workers is not None else execution.get("max_workers", DEFAULT_MAX_WORKERS)
    template = prompt_template.resolve() if prompt_template is not None else config.prompt_template
    return BatchConfig(template, execution, config.variables)


def render_records(
    records: list[TaskRecord], template: PromptTemplate, defaults: dict[str, str]
) -> list[TaskRecord]:
    """Preflight every selected new task before any writes or subprocesses."""

    rendered: list[TaskRecord] = []
    errors: list[str] = []
    for record in records:
        if record.session_id:
            rendered.append(record)
            continue
        context = f"Task {record.task_id!r}, Excel row {record.excel_row}"
        if not template.is_valid():
            invalid = [match.start() for match in template.pattern.finditer(template.template)
                       if match.group("invalid") is not None]
            errors.append(f"{context}: invalid template placeholder at character(s) {invalid}; use ${{name}} or $$")
            continue
        values = dict(defaults)
        values.update({name: value for name, value in record.variables.items() if value})
        values["task_id"] = record.task_id
        missing = [name for name in template.get_identifiers() if not values.get(name)]
        if missing:
            errors.append(f"{context}: missing or empty template variables: {', '.join(missing)}")
            continue
        prompt = clean(template.substitute(values))
        if not prompt:
            errors.append(f"{context}: rendered prompt is empty (template variables: {template.get_identifiers()})")
            continue
        rendered.append(replace(record, prompt=prompt))
    if errors:
        raise ValueError("Prompt preflight failed:\n" + "\n".join(errors))
    return rendered


@dataclass(frozen=True)
class FinalResponse:
    status: str
    conclusion: str
    artifacts: tuple[tuple[str, str], ...]


def clean(value: object) -> str:
    """Normalize an Excel cell value to a stripped, LF-only string."""

    return str("" if value is None else value).strip().replace("\r\n", "\n").replace("\r", "\n")


def normalize_header(value: object) -> str:
    return re.sub(r"[\s_\-（）()]+", "", clean(value).lower())


def safe_filename(value: str) -> str:
    name = FILENAME_RE.sub("_", value)[:56].strip(".") or "task"
    if re.fullmatch(r"(?i)(con|prn|aux|nul|com[1-9]|lpt[1-9])", name.split(".")[0]):
        return "_" + name
    return name


def positive_int(value: str) -> int:
    """Parse a CLI value that must be a positive integer."""

    try:
        parsed = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("must be an integer") from exc
    if parsed < 1:
        raise argparse.ArgumentTypeError("must be at least 1")
    return parsed


def split_model_spec(
    model_spec: str | None, explicit_reasoning_effort: str | None = None
) -> tuple[str | None, str | None]:
    """Split ``model:reasoning_effort`` shorthand, honoring explicit overrides."""

    if not model_spec:
        return None, explicit_reasoning_effort
    model_name, separator, shorthand_effort = model_spec.rpartition(":")
    if separator and shorthand_effort in REASONING_EFFORTS and model_name:
        return model_name, explicit_reasoning_effort or shorthand_effort
    return model_spec, explicit_reasoning_effort


def timestamp() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def default_output_dir(input_path: Path) -> Path:
    name = input_path.stem if input_path.suffix.lower() == ".xlsx" else input_path.name
    return PROJECT_ROOT / "output" / f"{name}_codex_runs"


def header_locations(sheet: Worksheet, require_prompt: bool = True) -> dict[str, int]:
    """Return one-based columns for input and any existing result headers."""

    normalized = {
        normalize_header(cell.value): cell.column
        for cell in sheet[1]
        if clean(cell.value)
    }
    locations: dict[str, int] = {}
    for field, aliases in INPUT_HEADER_ALIASES.items():
        for alias in aliases:
            if column := normalized.get(normalize_header(alias)):
                locations[field] = column
                break
    for field, header in RESULT_HEADERS.items():
        if column := normalized.get(normalize_header(header)):
            locations[field] = column

    required = ("task_id", "prompt") if require_prompt else ("task_id",)
    missing = [field for field in required if field not in locations]
    if missing:
        values = [clean(cell.value) for cell in sheet[1]]
        raise ValueError(f"Missing required columns: {', '.join(missing)}; found: {values!r}")
    return locations


def records_from_sheet(sheet: Worksheet, template_mode: bool = False,
                       defer_prompt_validation: bool = False) -> list[TaskRecord]:
    locations = header_locations(sheet, require_prompt=not template_mode and not defer_prompt_validation)
    variable_columns: dict[str, int] = {}
    if template_mode:
        id_aliases = {normalize_header(alias) for alias in INPUT_HEADER_ALIASES["task_id"]}
        id_columns = [cell for cell in sheet[1] if normalize_header(cell.value) in id_aliases]
        if any(clean(cell.value) == "task_id" for cell in id_columns) and len(id_columns) > 1:
            raise ValueError("Variable 'task_id' conflicts with another task id column; keep one task id column")
        excluded = {normalize_header(alias)
                    for key in ("prompt", "resume_message", "output_mode")
                    for alias in INPUT_HEADER_ALIASES[key]}
        excluded.update(normalize_header(header) for header in RESULT_HEADERS.values())
        for cell in sheet[1]:
            name = clean(cell.value)
            if not name or normalize_header(name) in excluded:
                continue
            if name == "task_id" and cell.column != locations["task_id"]:
                raise ValueError(f"Column {cell.column}: variable 'task_id' conflicts with the fixed task id alias")
            if name in variable_columns:
                raise ValueError(f"Duplicate template variable column {name!r} at column {cell.column}")
            variable_columns[name] = cell.column
    records: list[TaskRecord] = []
    seen: set[str] = set()
    for row_number in range(2, sheet.max_row + 1):
        task_id = clean(sheet.cell(row_number, locations["task_id"]).value)
        prompt = clean(sheet.cell(row_number, locations["prompt"]).value) if "prompt" in locations else ""
        variables = {name: clean(sheet.cell(row_number, column).value)
                     for name, column in variable_columns.items()}
        if not task_id and not (any(variables.values()) if template_mode else prompt):
            continue
        if not task_id or (not template_mode and not defer_prompt_validation and not prompt):
            missing = "TaskID" if not task_id else "Prompt"
            raise ValueError(f"Row {row_number} is missing {missing}")
        if task_id in seen:
            raise ValueError(f"Duplicate task id {task_id!r} at row {row_number}")
        seen.add(task_id)
        records.append(
            TaskRecord(
                excel_row=row_number,
                task_id=task_id,
                prompt=prompt,
                session_id=clean(sheet.cell(row_number, locations["session_id"]).value)
                if "session_id" in locations
                else "",
                status=clean(sheet.cell(row_number, locations["status"]).value).upper()
                if "status" in locations
                else "",
                resume_message=clean(sheet.cell(row_number, locations["resume_message"]).value)
                if "resume_message" in locations
                else "",
                variables=variables,
                output_mode=clean(sheet.cell(row_number, locations["output_mode"]).value)
                if "output_mode" in locations else "",
                previous={key: sheet.cell(row_number, locations[key]).value
                          for key in RESULT_HEADERS if key in locations},
            )
        )
    return records


def first_sheet_name(input_path: Path) -> str:
    """Return the workbook's first worksheet name in workbook order."""

    try:
        workbook = load_workbook(input_path, data_only=False)
    except Exception as exc:
        raise RuntimeError(f"Could not open workbook: {input_path}") from exc
    try:
        if not workbook.sheetnames:
            raise ValueError(f"Workbook has no worksheets: {input_path}")
        return workbook.sheetnames[0]
    finally:
        workbook.close()


def read_records(input_path: Path, sheet_name: str | None = None, template_mode: bool = False,
                 defer_prompt_validation: bool = False) -> list[TaskRecord]:
    try:
        workbook = load_workbook(input_path, data_only=False)
    except Exception as exc:
        raise RuntimeError(f"Could not open workbook: {input_path}") from exc
    try:
        sheet_name = sheet_name or (workbook.sheetnames[0] if workbook.sheetnames else None)
        if sheet_name is None:
            raise ValueError(f"Workbook has no worksheets: {input_path}")
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Workbook has no sheet {sheet_name!r}; found: {workbook.sheetnames!r}")
        return records_from_sheet(workbook[sheet_name], template_mode=template_mode,
                                  defer_prompt_validation=defer_prompt_validation)
    finally:
        workbook.close()


def records_to_run(
    records: Iterable[TaskRecord], start_from: str | None, force: bool,
    task_ids: Iterable[str] | None = None,
) -> list[TaskRecord]:
    """Apply the start point and normal DONE-skipping policy."""

    selected = list(records)
    if task_ids is not None:
        if start_from:
            raise ValueError("--task-id and --start-from are mutually exclusive")
        requested = set(task_ids)
        missing = requested - {record.task_id for record in selected}
        if missing:
            raise ValueError(f"--task-id not found in workbook: {', '.join(sorted(missing))}")
        return [record for record in selected if record.task_id in requested]
    if start_from:
        try:
            start_index = next(index for index, record in enumerate(selected) if record.task_id == start_from)
        except StopIteration as exc:
            raise ValueError(f"--start-from task id not found in workbook: {start_from}") from exc
        selected = selected[start_index:]
    if force:
        return selected
    return [record for record in selected if record.status != "DONE"]


def ensure_result_columns(sheet: Worksheet) -> dict[str, int]:
    """Append missing result columns without altering the source task columns."""

    locations = header_locations(sheet, require_prompt=False)
    source_header = sheet.cell(row=1, column=sheet.max_column)
    for field, header in RESULT_HEADERS.items():
        if field in locations:
            continue
        column = sheet.max_column + 1
        target = sheet.cell(row=1, column=column, value=header)
        if source_header.value is not None:
            target._style = copy(source_header._style)
            target.font = copy(source_header.font)
            target.fill = copy(source_header.fill)
            target.border = copy(source_header.border)
            target.alignment = copy(source_header.alignment)
            target.number_format = source_header.number_format
            target.protection = copy(source_header.protection)
        sheet.column_dimensions[target.column_letter].width = 20
        locations[field] = column
    return locations


def excel_text(value: object, limit: int = 32767) -> str:
    text = ILLEGAL_EXCEL_CHARACTER_RE.sub("", clean(value))
    return text if len(text) <= limit else text[: limit - 15] + "\n[truncated]"


def atomic_save(workbook: Any, input_path: Path) -> None:
    temporary_path: str | None = None
    try:
        with tempfile.NamedTemporaryFile(
            suffix=input_path.suffix, dir=input_path.parent, delete=False
        ) as temporary_file:
            temporary_path = temporary_file.name
        workbook.save(temporary_path)
        os.replace(temporary_path, input_path)
        temporary_path = None
    finally:
        if temporary_path and os.path.exists(temporary_path):
            os.unlink(temporary_path)


def sync_excel(path, sheet_name, state, records):
    """Synchronize a batch once, looking up IDs again after any row moves."""
    book = load_workbook(path)
    try:
        sheet = book[sheet_name]
        current = records_from_sheet(sheet, defer_prompt_validation=True)
        positions = {r.task_id: r.excel_row for r in current}
        columns = ensure_result_columns(sheet)
        for record in records:
            key = record.task_id
            if key not in state.keys or state.rows[key].get("status") in {"CHANGED", "RUNNING"}:
                continue
            if key not in positions:
                raise ValueError(f"Task removed before write-back: {key}")
            for name, value in state.rows[key].items():
                if name not in RESULT_HEADERS:
                    continue
                cell = sheet.cell(positions[key], columns[name])
                cell.value = excel_text(value)
                cell.data_type = "s"
                cell.hyperlink = None
                if name == "log_file" and value:
                    cell.hyperlink = Path(value).resolve().as_uri()
                    cell.style = "Hyperlink"
                if name in {"log_summary", "conclusion", "artifacts", "error"}:
                    alignment = copy(cell.alignment)
                    alignment.wrap_text = True
                    cell.alignment = alignment
        atomic_save(book, path)
    finally:
        book.close()


def load_tasks(path, sheet, template):
    if sheet:
        return read_records(path, sheet, template_mode=bool(template), defer_prompt_validation=True)
    records = []
    seen = set()
    aliases = {normalize_header(alias): key for key, names in INPUT_HEADER_ALIASES.items()
               for alias in names}
    for index, row in enumerate(read_rows(path), 1):
        if any(isinstance(value, (dict, list)) for value in row.values()):
            raise ValueError(f"Expected flat fields at record {index}")
        fields = {aliases.get(normalize_header(k), k): clean(v) for k, v in row.items()}
        key = fields.get("task_id")
        if not key or key in seen or len(fields) != len(row):
            raise ValueError(f"Missing or duplicate task ID / field at record {index}: {key!r}")
        seen.add(key)
        prompt = fields.pop("prompt", "")
        feedback = fields.pop("resume_message", "")
        mode = fields.pop("output_mode", "")
        records.append(TaskRecord(index, key, prompt, "", "", feedback, fields, mode))
    return records


def restore(records, state, template, defaults, output_mode):
    restored, signatures = [], {}
    for row in records:
        key = row.task_id
        mode = row.output_mode.lower() or output_mode
        if mode not in {"text", "file", "auto"}:
            raise ValueError(f"Unknown output mode for {key}: {mode}")
        signature = digest([template.template, row.variables, defaults, mode] if template is not None
                           else [row.prompt, mode])
        signatures[key] = signature
        previous = state.rows.setdefault(key, {"status": "PENDING", **row.previous})
        status = clean(previous.get("status") or row.status).upper()
        if status == "RUNNING":
            status = "INTERRUPTED"
        if key in state.keys and state.keys[key] != signature:
            status = "CHANGED"
        restored.append(replace(row, status=status, output_mode=mode,
                                session_id=clean(previous.get("session_id", row.session_id))))
    return restored, signatures


def session_id_from_log(log_path: Path) -> str | None:
    try:
        content = log_path.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return None
    matches = SESSION_ID_RE.findall(ANSI_ESCAPE_RE.sub("", content))
    return matches[-1].strip() if matches else None


def log_summary(log_path: Path, limit: int = 4000) -> str:
    try:
        content = ANSI_ESCAPE_RE.sub("", log_path.read_text(encoding="utf-8", errors="replace")).strip()
    except OSError as exc:
        return f"Could not read log: {exc}"
    return content[-limit:] if len(content) > limit else content


def is_transient_failure(log_path: Path) -> bool:
    """Return whether the process log contains a retryable service/network error."""

    try:
        content = ANSI_ESCAPE_RE.sub("", log_path.read_text(encoding="utf-8", errors="replace"))
    except OSError:
        return False
    return bool(TRANSIENT_ERROR_RE.search(content))


def write_output_schema(output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    schema_path = output_dir / "codex_final_schema.json"
    schema_path.write_text(
        json.dumps(FINAL_RESPONSE_SCHEMA, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return schema_path


def resolve_codex_command(codex_command: str) -> str:
    """Find a launcher that ``subprocess.run`` can execute on Windows."""

    candidate = Path(codex_command)
    if candidate.parent != Path(".") or candidate.is_absolute():
        if candidate.is_file():
            return str(candidate)
        if sys.platform == "win32" and candidate.suffix.lower() not in {".cmd", ".exe", ".bat"}:
            for suffix in (".cmd", ".exe", ".bat"):
                with_suffix = Path(str(candidate) + suffix)
                if with_suffix.is_file():
                    return str(with_suffix)
        raise FileNotFoundError(f"Codex executable not found: {codex_command}")

    names = [codex_command]
    if sys.platform == "win32":
        names = [codex_command + suffix for suffix in (".cmd", ".exe", ".bat")] + names
    for name in names:
        if resolved := shutil.which(name):
            return resolved
    raise FileNotFoundError(
        f"Cannot find Codex CLI command {codex_command!r}. "
        "Run `Get-Command codex` and pass the .cmd path with --codex-command."
    )


def command_for_task(
    codex_command: str,
    repo: Path,
    sandbox_mode: str,
    schema_path: Path,
    final_message_path: Path,
    record: TaskRecord,
    model: str | None = None,
    reasoning_effort: str | None = None,
    allow_network: bool = False,
) -> list[str]:
    """Build a fresh or resumed non-interactive Codex command."""

    command = [
        codex_command,
        "exec",
        "--sandbox",
        sandbox_mode,
        "-C",
        str(repo),
        "--output-schema",
        str(schema_path),
        "--output-last-message",
        str(final_message_path),
    ]
    if allow_network and sandbox_mode == "workspace-write":
        command.extend(["-c", "sandbox_workspace_write.network_access=true"])
    if model:
        command.extend(["--model", model])
    if reasoning_effort:
        # Codex parses the value after -c as TOML, so quote this string value.
        command.extend(["-c", f"model_reasoning_effort={json.dumps(reasoning_effort)}"])
    if record.session_id:
        return [*command, "resume", record.session_id, "-"]
    return [*command, "-"]


def input_for_task(record: TaskRecord) -> str:
    if record.session_id:
        message = record.resume_message or DEFAULT_RESUME_MESSAGE
    else:
        message = record.prompt
    # The response schema is shared by all modes.
    rule = {"file": "Report at least one produced file.", "text": "Use an empty artifacts array.",
            "auto": "Use an empty artifacts array if no files were produced."}
    return f"{message}\n\n{FINAL_RESPONSE_INSTRUCTION}\n{rule[record.output_mode or 'auto']}\n"


def parse_final_response(final_message_path: Path, repo: Path, output_mode: str = "file") -> FinalResponse:
    try:
        data = json.loads(final_message_path.read_text(encoding="utf-8"))
    except OSError as exc:
        raise ValueError(f"Final response file is missing: {final_message_path}") from exc
    except json.JSONDecodeError as exc:
        raise ValueError(f"Final response is not valid JSON: {exc.msg}") from exc
    if not isinstance(data, dict):
        raise ValueError("Final response must be a JSON object")

    status = data.get("status")
    conclusion = data.get("conclusion")
    artifacts = data.get("artifacts")
    if status not in {"completed", "blocked", "failed"}:
        raise ValueError("Final response status must be completed, blocked, or failed")
    if not isinstance(conclusion, str) or not clean(conclusion):
        raise ValueError("Final response conclusion must be a non-empty string")
    if len(conclusion) > 4000:
        raise ValueError("Final response conclusion exceeds 4000 characters")
    if not isinstance(artifacts, list):
        raise ValueError("Final response artifacts must be a list")
    if output_mode == "text":
        artifacts = []
    if status == "completed" and output_mode == "file" and not artifacts:
        raise ValueError("Completed tasks must report at least one artifact")

    repo_root = repo.resolve()
    validated: list[tuple[str, str]] = []
    for index, artifact in enumerate(artifacts, start=1):
        if not isinstance(artifact, dict):
            raise ValueError(f"Artifact {index} must be an object")
        path_value = artifact.get("path")
        description = artifact.get("description")
        if not isinstance(path_value, str) or not clean(path_value):
            raise ValueError(f"Artifact {index} path must be a non-empty string")
        if not isinstance(description, str) or not clean(description):
            raise ValueError(f"Artifact {index} description must be a non-empty string")
        relative_path = Path(path_value)
        if relative_path.is_absolute():
            raise ValueError(f"Artifact {index} path must be relative to the repository")
        resolved_path = (repo_root / relative_path).resolve()
        try:
            normalized_path = resolved_path.relative_to(repo_root)
        except ValueError as exc:
            raise ValueError(f"Artifact {index} path escapes the repository: {path_value!r}") from exc
        if not resolved_path.exists() or (output_mode == "file" and not resolved_path.is_file()):
            raise ValueError(f"Artifact {index} does not exist: {normalized_path.as_posix()}")
        validated.append((normalized_path.as_posix(), clean(description)))
    return FinalResponse(status, clean(conclusion), tuple(validated))


def artifacts_for_cell(artifacts: Iterable[tuple[str, str]]) -> str:
    return "\n".join(f"{path}: {description}" for path, description in artifacts)


def write_json(path: Path, value: object) -> None:
    """Atomically replace a JSON record so interrupted writes remain readable."""
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    os.replace(temporary, path)


def archive_artifacts(artifacts: list[dict[str, str]], repo: Path, destination: Path,
                      history_root: Path) -> dict[str, Any]:
    """Copy declared outputs, checking directory contents before following links."""
    root = repo.resolve()
    history = history_root.resolve()
    copied: list[Path] = []
    mappings = []
    errors = []

    def check(path: Path, ancestors: frozenset[Path] = frozenset()) -> None:
        resolved = path.resolve()
        if not resolved.is_relative_to(root):
            raise ValueError(f"Artifact escapes repository: {path}")
        if resolved.is_relative_to(history) or history.is_relative_to(resolved):
            raise ValueError(f"Artifact includes archive output directory: {path}")
        if resolved in ancestors:
            raise ValueError(f"Artifact contains a link cycle: {path}")
        if path.is_dir():
            for child in path.iterdir():
                check(child, ancestors | {resolved})
        elif not path.is_file():
            raise ValueError(f"Artifact is not a regular file or directory: {path}")

    for artifact in sorted(artifacts, key=lambda item: len(Path(item["path"]).parts)):
        relative = Path(artifact["path"])
        target = destination / relative
        entry = {"path": artifact["path"], "archive_path": str(target)}
        try:
            if relative.is_absolute() or ".." in relative.parts:
                raise ValueError(f"Invalid artifact path: {relative}")
            if not any(relative.is_relative_to(parent) for parent in copied):
                source = root / relative
                check(source)
                target.parent.mkdir(parents=True, exist_ok=True)
                if source.is_dir():
                    shutil.copytree(source, target, dirs_exist_ok=True)
                else:
                    shutil.copy2(source, target)
                copied.append(relative)
            entry["status"] = "copied"
        except (OSError, ValueError, RuntimeError) as exc:
            entry.update(status="failed", error=str(exc))
            errors.append(f"{relative}: {exc}")
        mappings.append(entry)
    return {"artifacts": mappings, "errors": errors}


def run_one(
    record: TaskRecord, output_dir: Path, repo: Path, codex_command: str,
    sandbox_mode: str, schema_path: Path, model: str | None = None,
    reasoning_effort: str | None = None, fallback_model: str | None = None,
    fallback_reasoning_effort: str | None = None,
    allow_network: bool = False,
) -> tuple[dict[str, object], bool]:
    """Finalize history even when the executable or result processing fails."""
    metadata_path = output_dir / "metadata.json"
    metadata = json.loads(metadata_path.read_text(encoding="utf-8")) if metadata_path.exists() else {}
    output_dir.mkdir(parents=True, exist_ok=True)
    try:
        codex_command = resolve_codex_command(codex_command)
        values, succeeded = _execute_one(record, output_dir, repo, codex_command, sandbox_mode,
                                         schema_path, model, reasoning_effort,
                                         fallback_model, fallback_reasoning_effort,
                                         allow_network=allow_network)
    except Exception as exc:
        log_path = output_dir / "logs" / f"{safe_filename(record.task_id)}.log"
        values = {"status": "FAILED", "finished_at": timestamp(),
                  "session_id": session_id_from_log(log_path) or record.session_id,
                  "log_file": log_path, "error": f"Could not run Codex: {exc!r}"}
        succeeded = False
    metadata["execution_result"] = dict(values)
    validated = output_dir / "validated_result.json"
    if validated.exists():
        response = json.loads(validated.read_text(encoding="utf-8"))
        archive = archive_artifacts(response["artifacts"], repo, output_dir / "artifacts",
                                    Path(metadata.get("output_root", output_dir)))
        metadata["archive"] = archive
        if archive["errors"]:
            values["status"] = "ARCHIVE_FAILED"
            values["error"] = "; ".join(archive["errors"])
            succeeded = False
    else:
        metadata["archive"] = {"artifacts": [], "errors": [],
                               "note": "No validated final response; no artifacts copied"}
    values.update(run_id=metadata.get("run_id", ""), history_dir=str(output_dir))
    metadata["result"] = values
    metadata["status"] = values["status"]
    metadata["result_session_id"] = values.get("session_id", "")
    metadata["finished_at"] = timestamp()
    write_json(metadata_path, metadata)
    return values, succeeded


def _execute_one(
    record: TaskRecord,
    output_dir: Path,
    repo: Path,
    codex_command: str,
    sandbox_mode: str,
    schema_path: Path,
    model: str | None = None,
    reasoning_effort: str | None = None,
    fallback_model: str | None = None,
    fallback_reasoning_effort: str | None = None,
    allow_network: bool = False,
) -> tuple[dict[str, object], bool]:
    """Run one task and return workbook values plus whether it completed."""

    model, reasoning_effort = split_model_spec(model, reasoning_effort)
    fallback_model, fallback_reasoning_effort = split_model_spec(
        fallback_model, fallback_reasoning_effort
    )

    task_filename = safe_filename(record.task_id)
    log_path = output_dir / "logs" / f"{task_filename}.log"
    final_message_path = output_dir / "final_messages" / f"{task_filename}.json"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    final_message_path.parent.mkdir(parents=True, exist_ok=True)
    prompt_dir = output_dir / "prompts"
    prompt_dir.mkdir(parents=True, exist_ok=True)
    run_id = datetime.now().strftime("%Y%m%dT%H%M%S%f")

    with log_path.open("w", encoding="utf-8", newline="\n") as log:
        current_record = record
        current_model = model
        current_reasoning_effort = reasoning_effort
        transient_retries = 0
        fallback_used = False
        attempt_number = 0
        completed_process = None
        while True:
            attempt_number += 1
            final_message_path = output_dir / "final_messages" / f"attempt_{attempt_number}.json"
            if log.tell():
                log.write(f"\n--- Codex attempt {attempt_number} ({current_model or 'default model'}) ---\n")
                log.flush()
            command = command_for_task(
                codex_command,
                repo,
                sandbox_mode,
                schema_path,
                final_message_path,
                current_record,
                current_model,
                current_reasoning_effort,
                allow_network=allow_network,
            )
            input_text = input_for_task(current_record)
            prompt_path = prompt_dir / (
                f"row_{record.excel_row}_{task_filename}_{run_id}_attempt_{attempt_number}.txt"
            )
            prompt_path.write_text(input_text, encoding="utf-8", newline="\n")
            attempt_log = output_dir / "logs" / f"attempt_{attempt_number}.log"
            attempt_data = {"attempt": attempt_number, "command": command,
                            "model": current_model, "reasoning_effort": current_reasoning_effort,
                            "session_id": current_record.session_id, "started_at": timestamp(),
                            "prompt_file": str(prompt_path), "log_file": str(attempt_log),
                            "final_message_file": str(final_message_path)}
            try:
                with attempt_log.open("w", encoding="utf-8", newline="\n") as attempt_stream:
                    completed_process = subprocess.run(
                        command, cwd=repo, input=input_text.encode("utf-8"),
                        stdout=attempt_stream, stderr=subprocess.STDOUT, text=False, check=False,
                    )
                attempt_data["exit_code"] = completed_process.returncode
            except Exception as exc:
                attempt_data["error"] = repr(exc)
                raise
            finally:
                if attempt_log.exists():
                    log.write(attempt_log.read_text(encoding="utf-8", errors="replace"))
                log.flush()
                attempt_data["finished_at"] = timestamp()
                write_json(output_dir / f"attempt_{attempt_number}.json", attempt_data)
            if completed_process.returncode == 0:
                break

            session_id = session_id_from_log(attempt_log) or current_record.session_id
            if not session_id or not is_transient_failure(attempt_log):
                break
            if not fallback_used and transient_retries < MAX_TRANSIENT_RETRIES:
                transient_retries += 1
                time.sleep(random.uniform(RETRY_DELAY_MIN_SECONDS, RETRY_DELAY_MAX_SECONDS))
                current_record = replace(current_record, session_id=session_id)
                continue
            if fallback_model and not fallback_used and fallback_model != current_model:
                fallback_used = True
                current_model = fallback_model
                current_reasoning_effort = fallback_reasoning_effort
                log.write(f"\n--- Falling back to model {fallback_model} ---\n")
                log.flush()
                current_record = replace(current_record, session_id=session_id)
                continue
            break

    detected_session_id = session_id_from_log(log_path)
    session_id = detected_session_id or record.session_id
    values: dict[str, object] = {
        "session_id": session_id,
        "exit_code": completed_process.returncode,
        "log_file": log_path,
        "log_summary": log_summary(log_path),
        "finished_at": timestamp(),
        "conclusion": "",
        "artifacts": "",
        "error": "",
    }
    if completed_process.returncode != 0:
        error = f"Codex exited with code {completed_process.returncode}"
        if fallback_used:
            error += f" after fallback to model {fallback_model!r}"
        elif transient_retries:
            error += f" after {transient_retries} transient-error retries"
        values.update(
            {
                "status": "FAILED",
                "error": error,
            }
        )
        return values, False

    try:
        final_response = parse_final_response(final_message_path, repo, record.output_mode or "auto")
    except ValueError as exc:
        values.update({"status": "RESULT_INVALID", "error": str(exc)})
        return values, False

    values["conclusion"] = final_response.conclusion
    values["artifacts"] = artifacts_for_cell(final_response.artifacts)
    write_json(output_dir / "validated_result.json", {
        "status": final_response.status, "conclusion": final_response.conclusion,
        "artifacts": [{"path": path, "description": description}
                      for path, description in final_response.artifacts],
    })
    if final_response.status == "completed":
        values["status"] = "DONE"
        if not session_id:
            values["error"] = "Codex completed but its session id was not detected in the process log"
        return values, True
    if final_response.status == "blocked":
        values.update({"status": "BLOCKED", "error": "Codex reported the task as blocked"})
        return values, False
    values.update({"status": "FAILED", "error": "Codex reported the task as failed"})
    return values, False


def run_batch(
    input_path: Path,
    sheet_name: str | None,
    output_dir: Path,
    repo: Path,
    codex_command: str = "codex",
    sandbox_mode: str = "workspace-write",
    start_from: str | None = None,
    force: bool = False,
    dry_run: bool = False,
    model: str | None = None,
    reasoning_effort: str | None = None,
    fallback_model: str | None = None,
    fallback_reasoning_effort: str | None = None,
    max_workers: int | None = None,
    prompt_template: Path | None = None,
    prompt_defaults: Path | None = None,
    task_ids: Iterable[str] | None = None,
    mode: str = "auto",
    allow_network: bool = False,
    output_mode: str = "auto",
    write_back: bool = False,
    sync_only: bool = False,
) -> int:
    if input_path.is_dir() and output_dir.resolve().is_relative_to(input_path.resolve()):
        raise ValueError("Keep output outside the prompt directory")
    if sync_only and dry_run:
        raise ValueError("Cannot combine --sync-only and --dry-run")
    if not input_path.is_dir() and input_path.suffix.lower() == ".xlsx":
        selected_sheet = sheet_name or first_sheet_name(input_path)
    else:
        if sheet_name or write_back or sync_only:
            raise ValueError("--sheet, --write-back and --sync-only require Excel")
        selected_sheet = None
    if allow_network and sandbox_mode == "read-only":
        raise ValueError("--allow-network requires workspace-write or danger-full-access")
    config = resolve_batch_config(
        prompt_defaults, prompt_template, model=model, reasoning_effort=reasoning_effort,
        fallback_model=fallback_model, fallback_reasoning_effort=fallback_reasoning_effort,
        max_workers=max_workers,
    )
    prompt_template = config.prompt_template
    defaults = config.variables
    model = config.execution["model"]
    reasoning_effort = config.execution["reasoning_effort"]
    fallback_model = config.execution["fallback_model"]
    fallback_reasoning_effort = config.execution["fallback_reasoning_effort"]
    max_workers = config.execution["max_workers"]
    template = None
    if prompt_template is not None:
        try:
            template = PromptTemplate(prompt_template.read_text(encoding="utf-8-sig"))
        except (OSError, UnicodeError) as exc:
            raise ValueError(f"Could not read prompt template {prompt_template}: {exc}") from exc
    raw = load_tasks(input_path, selected_sheet, template)
    if not raw:
        raise ValueError("No input tasks")
    state = State(output_dir.resolve(), input_path, repo, selected_sheet)
    all_records, signatures = restore(raw, state, template, defaults, output_mode)
    if sync_only:
        if not state.keys:
            raise ValueError("No saved batch to synchronize")
        if any(row.status in {"CHANGED", "INTERRUPTED"} for row in all_records):
            raise ValueError("Cannot sync changed or interrupted tasks")
        sync_excel(input_path, selected_sheet, state, all_records)
        return 0
    records = records_to_run(all_records, start_from, force, task_ids)
    # A selective run must not export outdated results for other changed prompts.
    for row in all_records:
        if row.status == "CHANGED":
            state.rows[row.task_id] = {"status": "CHANGED"}
    for row in records:
        if row.status in {"CHANGED", "INTERRUPTED"} and mode == "auto":
            raise ValueError(f"{row.task_id}: {row.status}. Inspect history and select "
                             "--task-id with --mode new, refresh or resume")
    plans = prepare_tasks(records, mode, template, defaults)
    run_id = datetime.now().strftime("%Y%m%dT%H%M%S%f") + "_" + uuid4().hex[:12]

    def history_dir(record: TaskRecord) -> Path:
        return output_dir / "runs" / run_id / f"row_{record.excel_row}_{safe_filename(record.task_id)}"

    if dry_run:
        print(f"Input: {input_path} | Repository: {repo} | Sandbox: {sandbox_mode}")
        print(f"Prompt template: {prompt_template or '(input prompts)'}")
        print(f"Model: {model or '(Codex CLI default)'}; reasoning effort: {reasoning_effort or '(Codex CLI default)'}")
        print(f"Fallback model: {fallback_model or '(disabled)'}; reasoning effort: {fallback_reasoning_effort or '(Codex CLI default)'}")
        print(f"Max workers: {max_workers}")
        print(f"Network access: {'enabled' if allow_network or sandbox_mode == 'danger-full-access' else 'CLI configuration'}")
        for plan in plans:
            record = plan.record
            print(f"Would {plan.action} {record.task_id} from row {record.excel_row}; "
                  f"status={record.status or '(empty)'}; mode={plan.mode}; output={record.output_mode}; "
                  f"session={record.session_id or '(new)'}")
            print(f"Artifact archive: {history_dir(record) / 'artifacts'}")
            print(plan.input_text)
        print(f"Dry run: {len(records)} task(s) selected")
        return 0
    if not records:
        if state.keys:
            state.export(all_records, excel_text)
            if write_back:
                sync_excel(input_path, selected_sheet, state, all_records)
        print("No tasks selected")
        return 0

    schema_path = write_output_schema(output_dir / "runs" / run_id)
    record_iterator = iter(plans)

    def start_next_task(executor: ThreadPoolExecutor) -> tuple[object, TaskRecord] | None:
        try:
            plan = next(record_iterator)
        except StopIteration:
            return None
        record = plan.record
        task_dir = history_dir(record)
        task_dir.mkdir(parents=True, exist_ok=False)
        previous = state.rows[record.task_id]
        write_json(task_dir / "previous_result.json", {
            "values": previous,
            "note": "Previous artifact contents cannot be recovered retrospectively; legacy files remain in place",
        })
        (task_dir / "input.txt").write_text(plan.input_text, encoding="utf-8")
        write_json(task_dir / "metadata.json", {
            "run_id": run_id, "input_file": str(input_path.resolve()), "sheet": selected_sheet,
            "task_id": record.task_id, "excel_row": record.excel_row, "mode": plan.mode,
            "action": plan.action, "source_session_id": plan.source_session_id,
            "invocation_session_id": record.session_id, "repo": str(repo.resolve()),
            "output_root": str(output_dir.resolve()), "template": str(prompt_template) if prompt_template else None,
            "rendered_prompt": record.prompt if plan.mode in {"refresh", "new"} or not record.session_id else None,
            "input_text": plan.input_text, "execution": config.execution,
            "sandbox": sandbox_mode, "allow_network": allow_network,
            "started_at": timestamp(), "status": "RUNNING",
        })
        state.save(record.task_id, signatures[record.task_id],
            {
                "status": "RUNNING",
                "run_id": run_id,
                "history_dir": str(task_dir.resolve()),
                "session_id": record.session_id,
                "started_at": timestamp(),
                "exit_code": "",
                "log_file": "",
                "log_summary": "",
                "conclusion": "",
                "artifacts": "",
                "error": "",
            },
        )
        print(f"{'Resuming' if record.session_id else 'Running'} Codex task {record.task_id}")
        future = executor.submit(
            run_one,
            record,
            task_dir,
            repo,
            codex_command,
            sandbox_mode,
            schema_path,
            model,
            reasoning_effort,
            fallback_model,
            fallback_reasoning_effort,
            allow_network=allow_network,
        )
        return future, record

    completed = finished = 0
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures: dict[object, TaskRecord] = {}
        for _ in range(min(max_workers, len(records))):
            started = start_next_task(executor)
            if started is not None:
                future, record = started
                futures[future] = record

        while futures:
            done, _ = wait(futures, return_when=FIRST_COMPLETED)
            for future in done:
                record = futures.pop(future)
                try:
                    values, succeeded = future.result()
                except Exception as exc:  # Record worker failures while other tasks continue.
                    values = {
                        "status": "FAILED",
                        "finished_at": timestamp(),
                        "error": f"Could not run Codex: {exc!r}",
                    }
                    succeeded = False
                state.save(record.task_id, signatures[record.task_id], values)
                finished += 1
                completed += int(succeeded)
                print(f"[{finished}/{len(records)}] {values['status']}: {record.task_id}", flush=True)
                started = start_next_task(executor)
                if started is not None:
                    next_future, next_record = started
                    futures[next_future] = next_record
    state.export(all_records, excel_text)
    if write_back:
        sync_excel(input_path, selected_sheet, state, all_records)
    print(f"Codex completed successfully for {completed}/{len(records)} task(s)")
    print(f"Run files: {output_dir}")
    return 0 if completed == len(records) else 1


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "input_positional",
        nargs="?",
        type=Path,
        help="Input .xlsx workbook (legacy positional form)",
    )
    parser.add_argument(
        "--input",
        "--input-file",
        dest="input_option",
        type=Path,
        metavar="INPUT_FILE",
        help=f"XLSX, CSV, JSON, TXT or directory (preview: {DEFAULT_INPUT})",
    )
    parser.add_argument(
        "--sheet",
        default=DEFAULT_SHEET,
        help="Worksheet name (default: the first worksheet)",
    )
    parser.add_argument("--output-dir", type=Path, help="Directory for logs, final messages, and schema (default: project output/<workbook>_codex_runs)")
    parser.add_argument("--prompt-template", type=Path, help="UTF-8 Markdown template; overrides all Excel Prompt cells")
    parser.add_argument("--prompt-defaults", type=Path, help="JSON config (default: project config/prompt_defaults.json, if present)")
    parser.add_argument("--repo", type=Path, default=Path.cwd(), help="Repository passed to Codex with -C")
    parser.add_argument("--codex-command", default="codex", help="Codex executable name or full path")
    parser.add_argument("--model", help="Codex model for every selected task, as accepted by your CLI")
    parser.add_argument(
        "--fallback-model",
        help="Model to use in the same session after transient retries are exhausted",
    )
    parser.add_argument(
        "--reasoning-effort",
        choices=REASONING_EFFORTS,
        help="Override primary model reasoning effort (also supported as --model MODEL:high)",
    )
    parser.add_argument(
        "--fallback-reasoning-effort",
        choices=REASONING_EFFORTS,
        help="Override fallback model reasoning effort (also supported as --fallback-model MODEL:high)",
    )
    parser.add_argument(
        "--sandbox",
        choices=("read-only", "workspace-write", "danger-full-access"),
        default="workspace-write",
        help="Codex sandbox policy (default: workspace-write)",
    )
    parser.add_argument(
        "--allow-network",
        action="store_true",
        help="Allow network access for Codex commands in the workspace-write sandbox",
    )
    selection = parser.add_mutually_exclusive_group()
    selection.add_argument("--start-from", metavar="TASK_ID", help="Start at this task id, inclusive")
    selection.add_argument("--task-id", dest="task_ids", action="append", metavar="ID",
                           help="Run this exact task, including DONE; repeat for multiple ids")
    parser.add_argument("--mode", choices=("auto", "resume", "refresh", "new"), default="auto",
                        help="auto: existing behavior; resume: feedback; refresh: latest prompt; new: new session")
    parser.add_argument("--force", action="store_true", help="Also run rows already marked DONE")
    parser.add_argument(
        "--max-workers", "--workers",
        type=positive_int,
        default=None,
        help=f"Maximum concurrent Codex tasks (default: JSON config or {DEFAULT_MAX_WORKERS})",
    )
    parser.add_argument("--dry-run", action="store_true", help="Preview selected rows and complete inputs without writing or running Codex")
    parser.add_argument("--output-mode", choices=("auto", "file", "text"), default="auto")
    parser.add_argument("--write-back", action="store_true", help="Update Excel after execution")
    parser.add_argument("--sync-only", action="store_true", help="Sync saved results to Excel without running Codex")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.input_positional and args.input_option:
        print(
            "Batch failed: specify the input workbook only once, using either "
            "the positional argument or --input",
            file=sys.stderr,
        )
        return 2
    if not (args.input_option or args.input_positional or args.dry_run):
        print("Specify --input or use --dry-run to preview examples.", file=sys.stderr)
        return 2
    input_path = (args.input_option or args.input_positional or DEFAULT_INPUT).resolve()
    output_dir = (args.output_dir or default_output_dir(input_path)).resolve()
    repo = args.repo.resolve()
    if not input_path.exists():
        print(f"Input not found: {input_path}", file=sys.stderr)
        return 2
    if not repo.is_dir():
        print(f"Repository directory not found: {repo}", file=sys.stderr)
        return 2
    if input_path.is_dir() and output_dir.is_relative_to(input_path):
        print("Keep output outside the prompt directory", file=sys.stderr)
        return 2
    try:
        with nullcontext() if args.dry_run else writer(output_dir):
            return run_batch(
                input_path=input_path,
                sheet_name=args.sheet,
                output_dir=output_dir,
                repo=repo,
                codex_command=args.codex_command,
                sandbox_mode=args.sandbox,
                allow_network=args.allow_network,
                start_from=args.start_from,
                force=args.force,
                dry_run=args.dry_run,
                model=args.model,
                reasoning_effort=args.reasoning_effort,
                fallback_model=args.fallback_model,
                fallback_reasoning_effort=args.fallback_reasoning_effort,
                max_workers=args.max_workers,
                prompt_template=args.prompt_template,
                prompt_defaults=args.prompt_defaults,
                task_ids=args.task_ids,
                mode=args.mode,
                output_mode=args.output_mode,
                write_back=args.write_back,
                sync_only=args.sync_only,
            )
    except KeyboardInterrupt:
        print("Interrupted. Check task histories before restarting.", file=sys.stderr)
        return 130
    except (OSError, RuntimeError, ValueError, csv.Error, sqlite3.Error) as exc:
        print(f"Batch failed: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
