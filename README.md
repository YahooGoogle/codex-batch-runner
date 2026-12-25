# Codex Batch Runner

[English](README.md) · [简体中文](README.zh-CN.md)

[![Tests](https://github.com/YahooGoogle/codex-batch-runner/actions/workflows/tests.yml/badge.svg)](https://github.com/YahooGoogle/codex-batch-runner/actions/workflows/tests.yml) ![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-3776AB) [![MIT](https://img.shields.io/badge/license-MIT-green)](LICENSE)

Run a queue of independent Codex CLI tasks from a spreadsheet or a folder of prompts. Preview the exact requests, run several at once, then pick up where you left off. This is a community tool, unaffiliated with OpenAI.

## Preview two tasks offline

Use Python 3.11+ and Git. Keep the checkout in place for the editable install.

```sh
git clone https://github.com/YahooGoogle/codex-batch-runner.git
cd codex-batch-runner
python -m venv .venv
```

Activate the environment with the command for your shell.

```sh
# Windows PowerShell
.\.venv\Scripts\Activate.ps1

# Linux / macOS
source .venv/bin/activate
```

Install the runner and preview the [sample workbook](examples/tasks.xlsx).

```sh
python -m pip install -e .
batch-task --dry-run
```

Look for `Dry run: 2 task(s) selected`. Preview needs no Codex installation, sends no prompts and writes no task results. On Windows you can also run `.venv\Scripts\python.exe -m pip install -e .` and `.venv\Scripts\batch-task.exe --dry-run` without activating.

## Run one task

Install and sign in to [Codex CLI](https://github.com/openai/codex) separately. Check `codex --version`. The second command below sends one sample prompt and uses your Codex quota.

```sh
batch-task --input examples/tasks.xlsx --task-id 001 --sandbox read-only --dry-run
batch-task --input examples/tasks.xlsx --task-id 001 --sandbox read-only
```

Open `output/tasks_codex_runs/summary.xlsx` to see the conclusion. Repeating a command with an explicit task ID runs that task again, even if it finished.

## Bring your own prompts

Copy examples into the ignored `input/` folder. Save text as UTF-8. Use only trusted tasks. Start with one worker if two tasks could edit the same files.

| Source | Format |
| --- | --- |
| [Excel](examples/tasks.xlsx) | First sheet or `--sheet NAME`. Keep IDs as text to preserve leading zeros. |
| [CSV](examples/tasks.csv) | Header row and one task per record. Quote multiline fields. |
| [JSON](examples/tasks.json) | Array of flat objects, one per task. |
| [TXT](examples/tasks.txt) | One distinct prompt per nonempty line. IDs derive from content. Use explicit IDs for duplicates. |
| [Folder](examples/prompts) | Each nested .md or .txt file is one multiline prompt. Its relative path is its ID. Keep output outside this folder. |

In the first three formats use unique `task_id` and `prompt` fields. `TaskID` and `Prompt` also work. Optional fields include `output_mode` and `resume_message`.

```sh
batch-task --input examples/tasks.csv --dry-run
batch-task --input examples/tasks.json --dry-run
batch-task --input examples/tasks.txt --dry-run
batch-task --input examples/prompts --dry-run
batch-task --input examples/tasks.csv --prompt-defaults config/prompt_defaults.example.json --dry-run
```

The last command uses [a template](examples/template.md). A template replaces the prompt field. Use `${topic}` for a column, `${task_id}` for the identifier and `$$` for a dollar sign. Nonempty values override defaults. Paths inside [the config](config/prompt_defaults.example.json) resolve relative to it. Copy it to `config/prompt_defaults.json` only if you want it loaded automatically.

## Run, resume and export

Replace the paths and ID below. The third command starts a new session and the fourth writes saved results into your workbook.

```sh
batch-task --input input/jobs.xlsx --repo ../my-project --workers 3 --dry-run
batch-task --input input/jobs.xlsx --repo ../my-project --workers 3
batch-task --input input/jobs.xlsx --repo ../my-project --task-id 001 --mode new
batch-task --input input/jobs.xlsx --repo ../my-project --sync-only
```

- **Selection.** Repeat the normal batch command to skip DONE tasks. Use `--start-from ID` for a suffix, repeat `--task-id ID` for exact selection or use `--force` to include finished tasks. Automatic retries handle recognized transient errors when a session is available.
- **Sessions.** Auto continues a known session or starts one. Use `--mode resume` with feedback, `refresh` to send an updated prompt to the existing session or `new` for a clean start. Inspect changed or interrupted tasks before selecting them explicitly. A stopped process may already have modified files.
- **Results.** `--output-mode auto` accepts a successful conclusion and checks declared outputs. `text` uses only the conclusion. `file` requires existing files. Per-task settings win. Text mode does not prevent writes. Conclusions are limited to 4,000 characters.
- **Storage.** SQLite checkpoints live in `state.db` under the output directory. Sessions are scoped by input path, sheet and target repo. Moving inputs can start a new batch. Use distinct `--output-dir` paths to keep separate summaries. JSON and Excel summaries reflect the latest batch. Each round has its own prompts, logs, metadata and archived outputs in `runs/`.
- **Excel migration.** Existing Codex status and session columns are imported on first use. After that, saved state wins. Back up the workbook before using `--write-back` at batch end. If Excel locks it, close Excel and use `--sync-only` with the same source, repo and settings.
- **Limits.** Three workers by default. `--workers` aliases `--max-workers`. Choose a supported `--model`, `--reasoning-effort`, `--fallback-model` or `--fallback-reasoning-effort`. Check `batch-task --help` for all flags. The legacy positional input, `--input-file`, `python -m batch_task` and wrapper script remain available.

## Safety and troubleshooting

The default target is the current directory. Set `--repo` to a trusted Git checkout. The runner requests `workspace-write` for new and resumed Codex sessions. Use `--sandbox read-only` for review. `--allow-network` requests network access in workspace-write mode. Otherwise CLI configuration applies. Avoid `danger-full-access` unless you intentionally accept unrestricted execution. These settings apply to Codex, while the runner writes its own local records.

Keep logs, prompts, session IDs and artifacts private. Use separate worktrees for conflicting edits. If the CLI is missing, check PATH or pass `--codex-command`. If the database is locked, wait for the other runner to exit. Do not delete the database to fix a lock.

## Development

Run the offline suite including a simulated 1,000-task batch.

```sh
python -m unittest discover -s test -v
```

[Contributing](CONTRIBUTING.md) · [Changelog](CHANGELOG.md) · [MIT](LICENSE)
