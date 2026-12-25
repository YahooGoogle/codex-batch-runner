"""One coordinator writes checkpoints. Workers never touch the database."""
import json
import sqlite3
from contextlib import closing, contextmanager
from hashlib import sha256

from openpyxl import Workbook


def digest(value):
    return sha256(json.dumps(value, sort_keys=True, default=str).encode()).hexdigest()


@contextmanager
def writer(directory):
    directory.mkdir(parents=True, exist_ok=True)
    # A separate lock allows per-task commits and is released on process death.
    with closing(sqlite3.connect(directory / "lock.db", timeout=0)) as lock:
        lock.execute("BEGIN IMMEDIATE")
        yield


class State:
    def __init__(self, directory, source, repo, sheet):
        self.directory = directory
        self.path = directory / "state.db"
        self.scope = digest([source.resolve(), repo.resolve(), sheet])
        self.rows = {}
        self.keys = {}
        if self.path.exists():
            with closing(sqlite3.connect(self.path.as_uri() + "?mode=ro", uri=True)) as db:
                for key, signature, data in db.execute(
                    "SELECT id,signature,data FROM tasks WHERE scope=?", (self.scope,)
                ):
                    self.keys[key] = signature
                    self.rows[key] = json.loads(data)

    def save(self, key, signature, update):
        data = {**self.rows.get(key, {}), **update}
        with closing(sqlite3.connect(self.path)) as db, db:
            db.execute("""CREATE TABLE IF NOT EXISTS tasks (
                scope TEXT, id TEXT, signature TEXT, data TEXT,
                PRIMARY KEY(scope,id))""")
            db.execute("INSERT OR REPLACE INTO tasks VALUES(?,?,?,?)",
                       (self.scope, key, signature, json.dumps(data, default=str)))
        self.rows[key] = data
        self.keys[key] = signature

    def export(self, records, sanitize):
        items = [{"task_id": r.task_id, **self.rows.get(r.task_id, {"status": "PENDING"})}
                 for r in records]
        for item in items:
            if item.get("status") == "RUNNING":
                item["status"] = "INTERRUPTED"
        target = self.directory / "summary.json"
        tmp = target.with_suffix(".tmp")
        tmp.write_text(json.dumps(items, ensure_ascii=False, indent=2, default=str), encoding="utf8")
        tmp.replace(target)
        book = Workbook()
        sheet = book.active
        fields = list(dict.fromkeys(key for item in items for key in item))
        sheet.append(fields)
        sheet.freeze_panes = "B2"
        for i, item in enumerate(items, 2):
            for j, key in enumerate(fields, 1):
                cell = sheet.cell(i, j, sanitize(item.get(key)))
                cell.data_type = "s"
        sheet.auto_filter.ref = sheet.dimensions
        book.save(self.directory / "summary.xlsx")
        book.close()
