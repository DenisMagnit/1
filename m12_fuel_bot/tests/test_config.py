from pathlib import Path

from fuelbot.config import Settings


def test_amvera_uses_persistent_storage(monkeypatch):
    monkeypatch.setenv("BOT_TOKEN", "123:abc")
    monkeypatch.delenv("DB_PATH", raising=False)
    monkeypatch.setenv("AMVERA", "1")
    assert Settings.from_env().db_path == Path("/data/state.sqlite3")
    monkeypatch.setenv("DB_PATH", "/tmp/x.sqlite3")
    assert Settings.from_env().db_path == Path("/tmp/x.sqlite3")


def test_default_db_path_outside_amvera(monkeypatch):
    monkeypatch.setenv("BOT_TOKEN", "123:abc")
    monkeypatch.delenv("DB_PATH", raising=False)
    monkeypatch.delenv("AMVERA", raising=False)
    assert Settings.from_env().db_path.name == "state.sqlite3"
    assert Settings.from_env().db_path.parent.name == "data"
