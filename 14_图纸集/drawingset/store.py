"""每个工程一个 SQLite 文件，路径都相对工程目录。"""

from __future__ import annotations

import json
import sqlite3
import uuid
from datetime import datetime, timezone
from pathlib import Path

SCHEMA = """
CREATE TABLE IF NOT EXISTS project (
  id TEXT PRIMARY KEY,
  name TEXT NOT NULL,
  view_mode TEXT NOT NULL DEFAULT 'workshop',
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS workshop (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  name TEXT NOT NULL,
  sort_order INTEGER NOT NULL,
  UNIQUE(project_id, name)
);
CREATE TABLE IF NOT EXISTS discipline (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  name TEXT NOT NULL,
  sort_order INTEGER NOT NULL,
  UNIQUE(project_id, name)
);
CREATE TABLE IF NOT EXISTS drawing (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  workshop_id TEXT NOT NULL,
  discipline_id TEXT NOT NULL,
  number TEXT NOT NULL,
  title TEXT NOT NULL DEFAULT '',
  status TEXT NOT NULL DEFAULT 'active',
  created_at TEXT NOT NULL,
  UNIQUE(project_id, workshop_id, discipline_id, number)
);
CREATE TABLE IF NOT EXISTS version (
  id TEXT PRIMARY KEY,
  drawing_id TEXT NOT NULL,
  seq INTEGER NOT NULL,
  received_on TEXT,
  batch TEXT,
  owner_rev TEXT,
  plot_date TEXT,
  note TEXT,
  is_current INTEGER NOT NULL DEFAULT 0,
  kind TEXT NOT NULL,
  created_at TEXT NOT NULL,
  UNIQUE(drawing_id, seq)
);
CREATE TABLE IF NOT EXISTS sheet_file (
  id TEXT PRIMARY KEY,
  version_id TEXT NOT NULL,
  form TEXT NOT NULL,
  original_rel TEXT NOT NULL,
  working_rel TEXT NOT NULL,
  geometry_rel TEXT,
  source_name TEXT NOT NULL,
  boundary_json TEXT,
  visible_json TEXT,
  page_index INTEGER,
  region_json TEXT,
  UNIQUE(version_id, form)
);
CREATE TABLE IF NOT EXISTS audit (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  drawing_id TEXT,
  at TEXT NOT NULL,
  action TEXT NOT NULL,
  detail TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS import_file (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  original_rel TEXT NOT NULL,
  working_rel TEXT NOT NULL,
  geometry_rel TEXT,
  filename TEXT NOT NULL,
  kind TEXT NOT NULL,
  page_count INTEGER,
  imported_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS stage_sheet (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  import_id TEXT NOT NULL,
  workshop_id TEXT NOT NULL,
  discipline_id TEXT NOT NULL,
  number TEXT NOT NULL,
  title TEXT NOT NULL DEFAULT '',
  boundary_json TEXT,
  region_json TEXT,
  page_index INTEGER,
  note TEXT,
  created_at TEXT NOT NULL,
  UNIQUE(project_id, workshop_id, discipline_id, number)
);
CREATE TABLE IF NOT EXISTS snapshot (
  id TEXT PRIMARY KEY,
  project_id TEXT NOT NULL,
  parent_id TEXT,
  seq INTEGER NOT NULL,
  message TEXT NOT NULL,
  received_on TEXT,
  mode TEXT NOT NULL,
  created_at TEXT NOT NULL,
  UNIQUE(project_id, seq)
);
CREATE TABLE IF NOT EXISTS snapshot_entry (
  id TEXT PRIMARY KEY,
  snapshot_id TEXT NOT NULL,
  drawing_id TEXT NOT NULL,
  version_id TEXT,
  change TEXT NOT NULL,
  form TEXT,
  content_hash TEXT,
  content_hash_full TEXT,
  reliable INTEGER NOT NULL DEFAULT 0,
  reliable_full INTEGER NOT NULL DEFAULT 0,
  UNIQUE(snapshot_id, drawing_id)
);
"""


def now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def new_id() -> str:
    return uuid.uuid4().hex


def connect(db_path: Path) -> sqlite3.Connection:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.executescript(SCHEMA)
    return conn


def dumps(value) -> str | None:
    if value is None:
        return None
    return json.dumps(value, ensure_ascii=False)


def loads(value):
    if not value:
        return None
    return json.loads(value)
