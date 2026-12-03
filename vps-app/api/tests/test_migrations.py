"""alembic の 0001_initial_schema が models と食い違っていないか（SQLite で確かめる）。"""
from pathlib import Path

from alembic import command
from alembic.autogenerate import compare_metadata
from alembic.config import Config
from alembic.migration import MigrationContext
from alembic.script import ScriptDirectory
from sqlalchemy import create_engine, inspect

from app.db import Base
from app.models import FOUNDATION_TABLES, SHEET_TABLES

API_DIR = Path(__file__).resolve().parents[1]


def _config(url: str) -> Config:
    cfg = Config(str(API_DIR / "alembic.ini"))
    cfg.set_main_option("script_location", str(API_DIR / "alembic"))
    cfg.set_main_option("sqlalchemy.url", url)
    cfg.attributes["configure_logger"] = False
    return cfg


def test_single_initial_revision():
    script = ScriptDirectory.from_config(_config("sqlite://"))
    revisions = list(script.walk_revisions())
    assert [r.revision for r in revisions] == ["0001"]
    assert Path(revisions[0].path).name == "0001_initial_schema.py"


def test_upgrade_head_matches_models(tmp_path):
    url = f"sqlite:///{(tmp_path / 'm.db').as_posix()}"
    cfg = _config(url)
    command.upgrade(cfg, "head")

    engine = create_engine(url)
    with engine.connect() as conn:
        diff = compare_metadata(MigrationContext.configure(conn), Base.metadata)
        tables = set(inspect(conn).get_table_names())
        pk = inspect(conn).get_pk_constraint("reservations")["constrained_columns"]
    engine.dispose()
    assert diff == []
    assert set(SHEET_TABLES) | set(FOUNDATION_TABLES) | {"kv"} <= tables
    assert len(SHEET_TABLES) == 11
    assert sorted(pk) == ["date", "worker_code"]

    command.downgrade(cfg, "base")
