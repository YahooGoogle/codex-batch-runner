"""Normalize supported sources to dictionaries without evaluating formulas."""
import csv
import json
from pathlib import Path

from .state import digest


def read_rows(path: Path):
    if path.is_dir():
        for file in sorted(path.rglob("*")):
            if file.is_file() and file.suffix.lower() in {".md", ".txt"}:
                if not file.resolve().is_relative_to(path.resolve()):
                    raise ValueError(f"Prompt outside input directory: {file}")
                yield {"task_id": file.relative_to(path).as_posix(),
                       "prompt": file.read_text(encoding="utf-8-sig")}
        return
    with path.open(encoding="utf-8-sig", newline="") as stream:
        match path.suffix.lower():
            case ".csv":
                reader = csv.DictReader(stream, strict=True)
                if not reader.fieldnames or len(set(reader.fieldnames)) != len(reader.fieldnames):
                    raise ValueError("Missing or duplicate CSV headers")
                for row in reader:
                    if None in row or None in row.values():
                        raise ValueError(f"Invalid CSV width at line {reader.line_num}")
                    yield row
            case ".json":
                rows = json.load(stream)
                if not isinstance(rows, list) or not all(isinstance(r, dict) for r in rows):
                    raise ValueError("Expected a JSON array of task objects")
                yield from rows
            case ".txt":
                for line in stream:
                    if prompt := line.strip():
                        yield {"task_id": digest(prompt)[:16], "prompt": prompt}
            case _:
                raise ValueError("Expected .xlsx, .csv, .json, .txt or a prompt directory")
