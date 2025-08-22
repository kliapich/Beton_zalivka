import os
import sys
import sqlite3
import argparse
from typing import Optional, Tuple

try:
    import mysql.connector  # type: ignore
except Exception as e:  # pragma: no cover
    print("Install mysql-connector-python first: pip install mysql-connector-python")
    raise


def connect_sqlite(sqlite_path: str) -> sqlite3.Connection:
    if not os.path.exists(sqlite_path):
        raise FileNotFoundError(f"SQLite file not found: {sqlite_path}")
    return sqlite3.connect(sqlite_path)


def connect_mysql_from_env() -> mysql.connector.connection.MySQLConnection:
    host = os.getenv("mysql.railway.internal")
    port = int(os.getenv("3306"))
    user = os.getenv("root")
    password = os.getenv("PTOFzDoPfnbmiQDkkLNPDPdCsccChcgZ")
    database = os.getenv("railway")

    missing = [k for k, v in {
        'mysql.railway.internal': host,
        'root': user,
        'PTOFzDoPfnbmiQDkkLNPDPdCsccChcgZ': password,
        'railway': database,
    }.items() if not v]
    if missing:
        raise RuntimeError(f"Missing env vars: {', '.join(missing)}")

    return mysql.connector.connect(
        host=host,
        port=port,
        user=user,
        password=password,
        database=database,
        autocommit=False,
    )


def ensure_mysql_schema(conn) -> None:
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS organizations (
          id INT AUTO_INCREMENT PRIMARY KEY,
          name VARCHAR(255) NOT NULL UNIQUE,
          contact VARCHAR(255),
          phone VARCHAR(64)
        ) ENGINE=InnoDB
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS objects (
          id INT AUTO_INCREMENT PRIMARY KEY,
          org_id INT NOT NULL,
          name VARCHAR(255) NOT NULL,
          address VARCHAR(255),
          FOREIGN KEY (org_id) REFERENCES organizations(id)
        ) ENGINE=InnoDB
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS constructions (
          id INT AUTO_INCREMENT PRIMARY KEY,
          object_id INT NOT NULL,
          pour_date VARCHAR(32) NOT NULL,
          element VARCHAR(255),
          concrete_class VARCHAR(64),
          frost_resistance VARCHAR(64),
          water_resistance VARCHAR(64),
          supplier VARCHAR(255),
          concrete_passport VARCHAR(255),
          volume_concrete DOUBLE,
          cubes_count INT,
          cones_count INT,
          slump VARCHAR(64),
          temperature VARCHAR(64),
          temp_measurements INT,
          executor VARCHAR(255),
          act_number VARCHAR(128),
          request_number VARCHAR(128),
          invoice VARCHAR(128),
          FOREIGN KEY (object_id) REFERENCES objects(id)
        ) ENGINE=InnoDB
        """
    )
    conn.commit()


def maybe_truncate(conn, yes: bool) -> None:
    if not yes:
        return
    cur = conn.cursor()
    # Disable FK checks for truncation order safety
    cur.execute("SET FOREIGN_KEY_CHECKS = 0")
    for table in ("constructions", "objects", "organizations"):
        cur.execute(f"TRUNCATE TABLE {table}")
    cur.execute("SET FOREIGN_KEY_CHECKS = 1")
    conn.commit()


def migrate_table(sqlite_cur, mysql_conn, table: str, columns: Tuple[str, ...]) -> int:
    """Migrate one table with explicit id preservation.

    columns must include 'id' first to preserve PKs.
    """
    col_list = ", ".join(columns)
    placeholders = ", ".join(["%s"] * len(columns))

    sqlite_cur.execute(f"SELECT {col_list} FROM {table}")
    rows = sqlite_cur.fetchall()
    if not rows:
        return 0

    cur = mysql_conn.cursor()
    inserted = 0
    for row in rows:
        try:
            cur.execute(
                f"INSERT INTO {table} ({col_list}) VALUES ({placeholders})",
                tuple(row),
            )
            inserted += 1
        except mysql.connector.Error as e:
            # 1062 duplicate key -> skip
            if e.errno == 1062:
                continue
            raise
    mysql_conn.commit()
    return inserted


def main():
    parser = argparse.ArgumentParser(description="Migrate data from SQLite concrete.db to MySQL (Railway)")
    parser.add_argument("--sqlite", default="concrete.db", help="Path to SQLite DB (default: concrete.db)")
    parser.add_argument("--truncate", action="store_true", help="Truncate MySQL tables before import")
    args = parser.parse_args()

    sqlite_path = args.sqlite
    print(f"[MIGRATE] SQLite: {sqlite_path}")

    try:
        sq = connect_sqlite(sqlite_path)
    except Exception as e:
        print(f"[MIGRATE] SQLite connect failed: {e}")
        sys.exit(1)

    try:
        my = connect_mysql_from_env()
    except Exception as e:
        print(f"[MIGRATE] MySQL connect failed: {e}")
        sys.exit(2)

    try:
        ensure_mysql_schema(my)
        maybe_truncate(my, args.truncate)

        sq_cur = sq.cursor()

        print("[MIGRATE] organizations...")
        org_count = migrate_table(
            sq_cur,
            my,
            "organizations",
            ("id", "name", "contact", "phone"),
        )
        print(f"[MIGRATE] organizations inserted: {org_count}")

        print("[MIGRATE] objects...")
        obj_count = migrate_table(
            sq_cur,
            my,
            "objects",
            ("id", "org_id", "name", "address"),
        )
        print(f"[MIGRATE] objects inserted: {obj_count}")

        print("[MIGRATE] constructions...")
        con_count = migrate_table(
            sq_cur,
            my,
            "constructions",
            (
                "id", "object_id", "pour_date", "element", "concrete_class",
                "frost_resistance", "water_resistance", "supplier", "concrete_passport",
                "volume_concrete", "cubes_count", "cones_count", "slump", "temperature",
                "temp_measurements", "executor", "act_number", "request_number", "invoice",
            ),
        )
        print(f"[MIGRATE] constructions inserted: {con_count}")

        print("[MIGRATE] Done.")
    finally:
        try:
            sq.close()
        except Exception:
            pass
        try:
            my.close()
        except Exception:
            pass


if __name__ == "__main__":
    main()


