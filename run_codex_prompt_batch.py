"""Compatibility entry point; install the project with pip install -e . first."""

from batch_task.runner import main

if __name__ == "__main__":
    raise SystemExit(main())
