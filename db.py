"""
Database access shared by all scripts.

Set DB_TYPE=postgres in .env to use the Docker PostgreSQL container; anything
else (or an unreachable container) uses a local SQLite file instead.
"""

import os
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv
from sqlalchemy import URL, create_engine, text

load_dotenv()

SQLITE_FILE = Path(__file__).parent / "bess_model.db"
PRICES_TABLE = "bess_revenues"
SIM_TABLE = "bess_soc_model"


def get_engine():
    """Return a working engine: PostgreSQL if configured and reachable, else SQLite."""
    if os.getenv("DB_TYPE", "sqlite").lower() == "postgres":
        url = URL.create(
            "postgresql",
            username=os.getenv("POSTGRES_USER"),
            password=os.getenv("POSTGRES_PASSWORD"),
            host=os.getenv("POSTGRES_HOST", "localhost"),
            port=int(os.getenv("POSTGRES_PORT", "5433")),
            database=os.getenv("POSTGRES_DB"),
        )
        try:
            engine = create_engine(url)
            with engine.connect() as conn:
                conn.execute(text("SELECT 1"))
            return engine
        except Exception as e:
            print(f"  [!] PostgreSQL unavailable ({str(e).splitlines()[0][:100]})")
            print("      Start it with `docker compose up -d`. Using SQLite for this run.")
    return create_engine(f"sqlite:///{SQLITE_FILE}")


def _read(engine, table: str) -> pd.DataFrame:
    df = pd.read_sql(f"SELECT * FROM {table}", engine)  # table names are constants
    df["Timestamp"] = pd.to_datetime(df["Timestamp"])
    return df.sort_values("Timestamp").set_index("Timestamp")


def load_tables(engine=None):
    """Return (prices, simulation) DataFrames indexed by Timestamp."""
    engine = engine or get_engine()
    return _read(engine, PRICES_TABLE), _read(engine, SIM_TABLE)
