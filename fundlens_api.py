import sqlite3

from contextlib import closing
from pathlib import Path
from typing import Literal

from fastapi import (
    FastAPI,
    HTTPException,
    Path as APIPath,
    Query,
)


# Find the database in the same folder as this file.
DB_FILE = Path(__file__).resolve().parent / "fundlens.db"


app = FastAPI(
    title="FundLens Read-Only API",
    version="1.0",
)


def connect_database():
    """Open the existing database in read-only mode."""

    if not DB_FILE.exists():
        raise HTTPException(
            status_code=503,
            detail="fundlens.db was not found in the project folder.",
        )

    try:
        address = DB_FILE.resolve().as_uri() + "?mode=ro"

        connection = sqlite3.connect(
            address,
            uri=True,
            timeout=5,
        )

        # This lets us access the results by column name.
        connection.row_factory = sqlite3.Row

        return connection

    except sqlite3.Error:
        raise HTTPException(
            status_code=503,
            detail="Could not open the FundLens database.",
        )


@app.get("/")
def home():
    """A simple message to check that the API is running."""

    return {
        "message": "FundLens API is running",
        "access": "read-only",
        "docs": "/docs",
    }


@app.get("/trades")
def get_trades(
    status: Literal["open", "closed", "unverified"] | None = None,
    limit: int = Query(default=100, ge=1, le=500),
):
    """Return saved trades, optionally filtered by status."""

    sql = """
        SELECT
            id,
            position,
            option_type,
            asset,
            strike,
            expiry,
            entry_premium,
            quantity,
            status,
            exit_premium
        FROM trades
    """

    try:
        with closing(connect_database()) as connection:

            if status is None:
                rows = connection.execute(
                    sql + " ORDER BY id LIMIT ?",
                    (limit,),
                ).fetchall()

            else:
                rows = connection.execute(
                    sql + " WHERE status = ? ORDER BY id LIMIT ?",
                    (status, limit),
                ).fetchall()

        trades = [
            dict(row)
            for row in rows
        ]

        return {
            "returned": len(trades),
            "trades": trades,
        }

    except sqlite3.Error:
        raise HTTPException(
            status_code=503,
            detail="Could not read trades from the database.",
        )


@app.get("/trades/{trade_id}")
def get_trade(
    trade_id: int = APIPath(gt=0),
):
    """Return one trade using its database ID."""

    sql = """
        SELECT
            id,
            position,
            option_type,
            asset,
            strike,
            expiry,
            entry_premium,
            quantity,
            status,
            exit_premium
        FROM trades
        WHERE id = ?
    """

    try:
        with closing(connect_database()) as connection:
            row = connection.execute(
                sql,
                (trade_id,),
            ).fetchone()

    except sqlite3.Error:
        raise HTTPException(
            status_code=503,
            detail="Could not read the trade from the database.",
        )

    if row is None:
        raise HTTPException(
            status_code=404,
            detail="Trade not found.",
        )

    return dict(row)