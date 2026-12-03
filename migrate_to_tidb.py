
import os
from pathlib import Path

import mysql.connector
from dotenv import load_dotenv

# Find the main project folder
PROJECT_DIR = Path(__file__).resolve().parent

# Load settings from flask_backend/.env
load_dotenv(PROJECT_DIR / "flask_backend" / ".env")


def get_local_connection():
    """Connect to the existing local MySQL database."""
    return mysql.connector.connect(
        host=os.getenv("DB_HOST"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        database=os.getenv("DB_NAME")
    )


def get_tidb_connection():
    """Connect securely to TiDB Cloud."""
    ca_path = Path(os.getenv("TIDB_CA_PATH"))

    if not ca_path.is_absolute():
        ca_path = PROJECT_DIR / ca_path

    return mysql.connector.connect(
        host=os.getenv("TIDB_HOST"),
        port=int(os.getenv("TIDB_PORT")),
        user=os.getenv("TIDB_USER"),
        password=os.getenv("TIDB_PASSWORD"),
        database=os.getenv("TIDB_DATABASE"),
        ssl_ca=str(ca_path),
        ssl_verify_cert=True,
        ssl_verify_identity=True
    )


def migrate_table(source, destination, table_name):
    """Copy all records while preserving their original IDs."""

    source_cursor = source.cursor()
    destination_cursor = destination.cursor()

    source_cursor.execute(f"SELECT * FROM {table_name}")
    rows = source_cursor.fetchall()

    columns = [item[0] for item in source_cursor.description]

    destination_cursor.execute(f"SELECT COUNT(*) FROM {table_name}")
    existing_count = destination_cursor.fetchone()[0]

    if existing_count != 0:
        raise Exception(
            f"TiDB table '{table_name}' is not empty. "
            "Migration stopped to prevent duplicate records."
        )

    if not rows:
        print(f"{table_name}: No records to copy.")
        return

    column_names = ", ".join(f"`{column}`" for column in columns)
    placeholders = ", ".join(["%s"] * len(columns))

    insert_sql = (
        f"INSERT INTO `{table_name}` "
        f"({column_names}) VALUES ({placeholders})"
    )

    destination_cursor.executemany(insert_sql, rows)

    print(f"{table_name}: {len(rows)} records copied.")

    source_cursor.close()
    destination_cursor.close()


def main():
    local_connection = None
    tidb_connection = None

    try:
        print("Connecting to local MySQL...")
        local_connection = get_local_connection()

        print("Connecting securely to TiDB Cloud...")
        tidb_connection = get_tidb_connection()

        print("Starting migration...")

        # Users must be copied before employees because
        # employees.user_id references users.id.
        migrate_table(local_connection, tidb_connection, "users")
        migrate_table(local_connection, tidb_connection, "employees")

        tidb_connection.commit()

        print("\nMigration completed successfully!")

    except Exception as error:
        if tidb_connection and tidb_connection.is_connected():
            tidb_connection.rollback()

        print("\nMigration failed:", error)
        print("No partial migration was committed.")

    finally:
        if local_connection and local_connection.is_connected():
            local_connection.close()

        if tidb_connection and tidb_connection.is_connected():
            tidb_connection.close()


if __name__ == "__main__":
    main()
