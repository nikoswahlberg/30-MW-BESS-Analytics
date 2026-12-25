"""
Database access shared by all scripts.

The default is a local SQLite file (no setup). Set DB_TYPE=postgres in .env to
use the Docker PostgreSQL container instead; it must then be running.
"""

import os
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv
from sqlalchemy import URL, create_engine, inspect, text
from sqlalchemy.exc import OperationalError

load_dotenv()

SQLITE_FILE = Path(__file__).parent / "bess_model.db"
PRICES_TABLE = "bess_revenues"
SIM_TABLE = "bess_soc_model"
NO_DATA = "No data yet: run `python fetch_and_simulate.py` first."


def get_engine():
    """Return the configured engine: PostgreSQL if DB_TYPE=postgres, else SQLite."""
    if os.getenv("DB_TYPE", "sqlite").lower() != "postgres":
        return create_engine(f"sqlite:///{SQLITE_FILE}")

    url = URL.create(
        "postgresql+psycopg2",  # the driver in requirements.txt (SQLAlchemy 2.1 defaults to psycopg 3)
        username=os.getenv("POSTGRES_USER"),
        password=os.getenv("POSTGRES_PASSWORD"),
        host=os.getenv("POSTGRES_HOST", "localhost"),
        port=int(os.getenv("POSTGRES_PORT", "5433")),
        database=os.getenv("POSTGRES_DB"),
    )
    engine = create_engine(url)
    try:
        with engine.connect() as conn:
            conn.execute(text("SELECT 1"))
    except OperationalError as e:
        reason = str(e.orig).strip().splitlines()[0][:120]
        raise SystemExit(
            f"PostgreSQL is not reachable at {url.host}:{url.port} ({reason}).\n"
            "Start it with `docker compose up -d`, or set DB_TYPE=sqlite in .env."
        ) from None
    return engine


def _read(engine, table: str) -> pd.DataFrame:
    df = pd.read_sql(f"SELECT * FROM {table}", engine)  # table names are constants
    df["Timestamp"] = pd.to_datetime(df["Timestamp"])
    return df.sort_values("Timestamp").set_index("Timestamp")


def load_tables(engine=None):
    """Return (prices, simulation) DataFrames indexed by Timestamp.

    Exits with a hint if step 1 has not stored any data yet.
    """
    engine = engine or get_engine()
    # Connecting to SQLite creates the file, so check that it exists first.
    if engine.dialect.name == "sqlite" and not Path(engine.url.database).exists():
        raise SystemExit(NO_DATA)
    if not all(inspect(engine).has_table(t) for t in (PRICES_TABLE, SIM_TABLE)):
        raise SystemExit(NO_DATA)
    return _read(engine, PRICES_TABLE), _read(engine, SIM_TABLE)
