# Codex Batch Runner

[English](README.md) · [简体中文](README.zh-CN.md)

[![Tests](https://github.com/YahooGoogle/codex-batch-runner/actions/workflows/tests.yml/badge.svg)](https://github.com/YahooGoogle/codex-batch-runner/actions/workflows/tests.yml) ![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-3776AB) [![MIT](https://img.shields.io/badge/license-MIT-green)](LICENSE)

从表格或提示词文件夹批量运行 Codex CLI 任务。可以先预览实际请求，再并发执行，中断后继续。此项目由社区维护，与 OpenAI 无隶属关系。

## 离线预览两个任务

准备 Python 3.11+ 和 Git。采用可编辑安装，请保留克隆的源代码目录。

```sh
git clone https://github.com/YahooGoogle/codex-batch-runner.git
cd codex-batch-runner
python -m venv .venv
```

根据所用终端选择一条激活命令。

```sh
# Windows PowerShell
.\.venv\Scripts\Activate.ps1

# Linux / macOS
source .venv/bin/activate
```

安装工具并预览[示例工作簿](examples/tasks.xlsx)。

```sh
python -m pip install -e .
batch-task --dry-run
```

看到 `Dry run: 2 task(s) selected` 即表示预览成功。预览无需安装 Codex，不发送提示词，也不写入执行结果。Windows 用户也可以跳过激活，直接用 `.venv\Scripts\python.exe -m pip install -e .` 和 `.venv\Scripts\batch-task.exe --dry-run`。

## 执行第一个任务

单独安装并登录 [Codex CLI](https://github.com/openai/codex)，用 `codex --version` 检查命令。下面第二条命令会发送一个示例任务，消耗 Codex 额度。

```sh
batch-task --input examples/tasks.xlsx --task-id 001 --sandbox read-only --dry-run
batch-task --input examples/tasks.xlsx --task-id 001 --sandbox read-only
```

打开 `output/tasks_codex_runs/summary.xlsx` 查看结论。指定编号会重新执行该任务，即使它已经完成。

## 导入自己的任务

将示例复制到 Git 忽略的 `input/` 目录。文本使用 UTF-8 编码。只运行来源可信的任务。多个任务会修改同一个文件时，先把并发数设为 1。

| 输入 | 格式 |
| --- | --- |
| [Excel](examples/tasks.xlsx) | 默认读取第一张表，可用 `--sheet 表名` 指定。编号列设为文本以保留前导零。 |
| [CSV](examples/tasks.csv) | 首行列名，每条记录一个任务。多行字段用双引号包裹。 |
| [JSON](examples/tasks.json) | 对象数组，每个对象代表一个任务，字段值不嵌套。 |
| [TXT](examples/tasks.txt) | 每个非空行一个提示词，编号由内容生成。重复任务请改用显式编号。 |
| [文件夹](examples/prompts) | 递归读取 .md 和 .txt，每个文件对应一条多行提示词，以相对路径为编号。输出目录应放在文件夹外。 |

前三种格式使用唯一的 `task_id` 和 `prompt` 字段，也支持 `TaskID` 和 `Prompt`。可选字段有 `output_mode` 和 `resume_message`。

```sh
batch-task --input examples/tasks.csv --dry-run
batch-task --input examples/tasks.json --dry-run
batch-task --input examples/tasks.txt --dry-run
batch-task --input examples/prompts --dry-run
batch-task --input examples/tasks.csv --prompt-defaults config/prompt_defaults.example.json --dry-run
```

最后一条命令使用[模板](examples/template.md)。启用模板后会替代原提示词。用 `${topic}` 引用列，`${task_id}` 引用编号，`$$` 表示美元符号。非空字段优先于默认变量。[配置文件](config/prompt_defaults.example.json)里的模板路径相对于配置所在目录解析。复制到 `config/prompt_defaults.json` 后会自动加载。

## 执行、续跑和导出

请替换下方路径和编号。第三条命令新建会话重做，第四条命令会将已保存的结果写入原表。

```sh
batch-task --input input/jobs.xlsx --repo ../my-project --workers 3 --dry-run
batch-task --input input/jobs.xlsx --repo ../my-project --workers 3
batch-task --input input/jobs.xlsx --repo ../my-project --task-id 001 --mode new
batch-task --input input/jobs.xlsx --repo ../my-project --sync-only
```

- **选择任务**　重复普通批次命令会跳过 DONE。用 `--start-from ID` 从某项开始，重复指定 `--task-id ID` 精确选择，或用 `--force` 包含已完成项。有可用会话时，程序会对识别出的临时故障自动重试。
- **会话**　默认延续已有会话，没有会话时新建。用 `--mode resume` 发送续跑反馈，`refresh` 将新提示词发到原会话，`new` 重新开始。提示词变化或任务中断时请先检查历史，再指定任务处理。中断前文件可能已经改变。
- **结果**　`--output-mode auto` 接受成功结论，并检查声明的产物。`text` 只使用结论，`file` 要求实际存在的文件。每个任务的设置优先。文本模式不限制写权限。结论最多 4000 个字符。
- **存储**　执行状态保存在输出目录的 SQLite 文件 `state.db`。输入路径、工作表和目标仓库共同区分会话。移动输入可能产生新批次。不同任务集建议使用独立的 `--output-dir`，因为 Excel 和 JSON 汇总表只展示最近一次汇总。每轮提示词、日志、元数据和归档文件保存在 `runs/`。
- **旧表迁移**　首次读取时导入原有 Codex 状态及会话列，后续以独立记录为准。使用 `--write-back` 在结束时回写前请备份原表。若文件被占用，关闭 Excel 后用相同输入、仓库和配置加 `--sync-only` 重新同步。
- **参数**　默认并发 3，`--workers` 和 `--max-workers` 等效。可设置 `--model`、`--reasoning-effort`、`--fallback-model` 和 `--fallback-reasoning-effort`。用 `batch-task --help` 查看全部参数。保留原位置参数、`--input-file`、`python -m batch_task` 和脚本入口。

## 安全和常见问题

默认目标是当前目录。请用 `--repo` 指定可信 Git 仓库。新任务和续跑均默认使用 `workspace-write`。审查任务建议用 `--sandbox read-only`。在工作区读写模式下，`--allow-network` 请求开启网络访问，否则沿用 CLI 配置。`danger-full-access` 会解除沙箱限制，请谨慎使用。沙箱参数作用于 Codex，工具本身仍会写入本地运行记录。

请保护日志、提示词、会话编号和文件产物。可能发生写入冲突的任务应分开执行或使用独立工作树。找不到 CLI 时检查 PATH 或指定 `--codex-command`。数据库锁定时请等待另一个进程退出，不要删除数据库。

## 开发与测试

离线测试包含模拟的 1000 条任务。

```sh
python -m unittest discover -s test -v
```

[贡献指南](CONTRIBUTING.md) · [版本记录](CHANGELOG.md) · [MIT 许可证](LICENSE)
