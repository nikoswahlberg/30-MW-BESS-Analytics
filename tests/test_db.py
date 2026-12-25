import socket

import pandas as pd
import pytest
from sqlalchemy import create_engine

import db


def _sqlite(path):
    return create_engine(f"sqlite:///{path}")


def test_missing_sqlite_file_exits_without_creating_it(tmp_path):
    path = tmp_path / "bess_model.db"
    with pytest.raises(SystemExit, match="fetch_and_simulate"):
        db.load_tables(_sqlite(path))
    assert not path.exists()


def test_database_without_tables_exits(tmp_path):
    path = tmp_path / "bess_model.db"
    path.touch()
    with pytest.raises(SystemExit, match="fetch_and_simulate"):
        db.load_tables(_sqlite(path))


def test_round_trip(tmp_path):
    engine = _sqlite(tmp_path / "bess_model.db")
    ts = pd.date_range("2025-01-01", periods=3, freq="h")
    df = pd.DataFrame({"Timestamp": ts[::-1], "Price_Spot": [3.0, 2.0, 1.0]})
    for table in (db.PRICES_TABLE, db.SIM_TABLE):
        df.to_sql(table, engine, index=False)
    prices, sim = db.load_tables(engine)
    assert list(prices.index) == list(ts)  # sorted and indexed by Timestamp
    assert list(sim["Price_Spot"]) == [1.0, 2.0, 3.0]


def test_unreachable_postgres_exits_instead_of_falling_back(monkeypatch):
    with socket.socket() as s:  # find a port nothing listens on
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
    monkeypatch.setenv("DB_TYPE", "postgres")
    monkeypatch.setenv("POSTGRES_HOST", "127.0.0.1")
    monkeypatch.setenv("POSTGRES_PORT", str(port))
    monkeypatch.setenv("POSTGRES_PASSWORD", "test-password-not-real")
    with pytest.raises(SystemExit, match="docker compose up -d") as exc:
        db.get_engine()
    assert "test-password-not-real" not in str(exc.value)
