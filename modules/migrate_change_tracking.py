from __future__ import annotations

import sqlite3

from app import DB_PATH
from modules.change_tracking import ensure_tracking_schema, backfill_row_hashes


def main() -> None:
    connection = sqlite3.connect(DB_PATH)
    try:
        ensure_tracking_schema(connection)
        backfilled = backfill_row_hashes(connection)
        connection.commit()
        print(f"Tracking migration complete: backfilled {backfilled} row hashes")
    finally:
        connection.close()


if __name__ == "__main__":
    main()
