# Contributing

Use Python 3.11+ in a virtual environment and install with `python -m pip install -e .`.
Run `python -m unittest discover -s test -v` and `batch-task --dry-run`.
The tests use simulated Codex responses and need no credentials.

Include a regression test for changes to input, session or output behavior.
Update both guides for CLI changes. Use synthetic examples. Keep prompts, logs,
sessions, private workbooks and credentials out of issues and pull requests.
