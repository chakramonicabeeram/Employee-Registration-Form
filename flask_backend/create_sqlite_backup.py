
import os
import sqlite3
from datetime import date, datetime
from decimal import Decimal

from app import get_db_connection


BASE_FOLDER = os.path.dirname(os.path.abspath(__file__))
SQLITE_FILE = os.path.join(BASE_FOLDER, "employee_backup.db")

TABLES_TO_COPY = ["users", "employees"]


def mysql_identifier(name):
    return "`" + name.replace("`", "``") + "`"


def sqlite_identifier(name):
    return '"' + name.replace('"', '""') + '"'


def convert_value(value):
    if isinstance(value, (date, datetime)):
        return value.isoformat()

    if isinstance(value, Decimal):
        return float(value)

    return value


def sqlite_type(mysql_type):
    mysql_type = mysql_type.lower()

    if any(word in mysql_type for word in [
        "int", "tinyint", "smallint", "bigint", "year", "bit"
    ]):
        return "INTEGER"

    if any(word in mysql_type for word in [
        "decimal", "numeric", "float", "double"
    ]):
        return "REAL"

    if any(word in mysql_type for word in [
        "blob", "binary"
    ]):
        return "BLOB"

    return "TEXT"


def create_backup():
    mysql_connection = None
    mysql_cursor = None

    try:
        print("Connecting to MySQL database...")

        mysql_connection = get_db_connection()
        mysql_cursor = mysql_connection.cursor()

        mysql_cursor.execute("SHOW TABLES")
        existing_tables = {
            row[0] for row in mysql_cursor.fetchall()
        }

        with sqlite3.connect(SQLITE_FILE) as sqlite_connection:

            for table in TABLES_TO_COPY:

                if table not in existing_tables:
                    raise RuntimeError(
                        f"MySQL table '{table}' was not found."
                    )

                print(f"\nCopying table: {table}")

                mysql_table = mysql_identifier(table)
                sqlite_table = sqlite_identifier(table)

                mysql_cursor.execute(f"DESCRIBE {mysql_table}")
                columns = mysql_cursor.fetchall()

                definitions = []

                for column in columns:
                    name = column[0]
                    mysql_data_type = column[1]
                    nullable = column[2]
                    key = column[3]
                    extra = column[5] or ""

                    column_type = sqlite_type(mysql_data_type)

                    if key == "PRI" and "auto_increment" in extra.lower():
                        definition = (
                            f"{sqlite_identifier(name)} "
                            "INTEGER PRIMARY KEY AUTOINCREMENT"
                        )
                    else:
                        definition = (
                            f"{sqlite_identifier(name)} {column_type}"
                        )

                        if nullable == "NO":
                            definition += " NOT NULL"

                        if key == "PRI":
                            definition += " PRIMARY KEY"

                    definitions.append(definition)

                sqlite_cursor = sqlite_connection.cursor()

                sqlite_cursor.execute(
                    f"DROP TABLE IF EXISTS {sqlite_table}"
                )

                create_sql = (
                    f"CREATE TABLE {sqlite_table} "
                    f"({', '.join(definitions)})"
                )

                sqlite_cursor.execute(create_sql)

                mysql_cursor.execute(
                    f"SELECT * FROM {mysql_table}"
                )

                records = mysql_cursor.fetchall()

                if records:
                    column_names = [
                        column[0] for column in columns
                    ]

                    column_list = ", ".join(
                        sqlite_identifier(name)
                        for name in column_names
                    )

                    placeholders = ", ".join(
                        ["?"] * len(column_names)
                    )

                    insert_sql = (
                        f"INSERT INTO {sqlite_table} "
                        f"({column_list}) VALUES ({placeholders})"
                    )

                    converted_records = [
                        tuple(convert_value(value) for value in record)
                        for record in records
                    ]

                    sqlite_cursor.executemany(
                        insert_sql,
                        converted_records
                    )

                print(
                    f"Successfully copied {len(records)} records "
                    f"from {table}."
                )

            sqlite_connection.commit()

        print("\nSQLite backup created successfully!")
        print("Database file:", SQLITE_FILE)

    except Exception as error:
        print("\nBackup failed:", error)
        raise

    finally:
        if mysql_cursor:
            mysql_cursor.close()

        if mysql_connection and mysql_connection.is_connected():
            mysql_connection.close()


if __name__ == "__main__":
    create_backup()
