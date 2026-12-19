import sqlite3
from pathlib import Path


# Create the database in the same folder as this script.
DB_FILE = Path(__file__).resolve().parent / "fundlens.db"


REQUIRED_COLUMNS = {
    "id",
    "position",
    "option_type",
    "asset",
    "strike",
    "expiry",
    "entry_premium",
    "quantity",
    "status",
    "exit_premium",
    "original_sentence",
    "source_status",
    "source_sheet",
    "source_row",
}


def main():

    existed = DB_FILE.exists()

    connection = sqlite3.connect(DB_FILE)

    try:
        with connection:

            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS trades (
                    id INTEGER PRIMARY KEY,
                    position TEXT NOT NULL,
                    option_type TEXT NOT NULL,
                    asset TEXT NOT NULL,
                    strike TEXT NOT NULL,
                    expiry TEXT,
                    entry_premium TEXT NOT NULL,
                    quantity INTEGER,
                    status TEXT NOT NULL,
                    exit_premium TEXT,
                    original_sentence TEXT,
                    source_status TEXT,
                    source_sheet TEXT NOT NULL,
                    source_row INTEGER NOT NULL,
                    UNIQUE(source_sheet, source_row)
                )
                """
            )

            columns = {
                row[1]
                for row in connection.execute(
                    "PRAGMA table_info(trades)"
                )
            }

            missing = REQUIRED_COLUMNS - columns

            if missing:
                raise ValueError(
                    "Existing table is missing columns: "
                    + ", ".join(sorted(missing))
                )

            count = connection.execute(
                "SELECT COUNT(*) FROM trades"
            ).fetchone()[0]

        print("\nDatabase:", DB_FILE)

        if existed:
            print("Existing database kept.")
        else:
            print("New database created.")

        print(f"Trades currently stored: {count}")
        print("No existing trade records were deleted.")

    finally:
        connection.close()


if __name__ == "__main__":
    try:
        main()

    except (sqlite3.Error, ValueError) as error:
        print("Could not prepare the database:", error)