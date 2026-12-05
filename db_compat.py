
import os
import re
import sqlite3
import psycopg2
from psycopg2.extras import DictCursor


class CompatRow(dict):
    """Supports both row['name'] and row[0]."""

    def __init__(self, columns, values):
        super().__init__(zip(columns, values))
        self._values = values

    def __getitem__(self, key):
        if isinstance(key, int):
            return self._values[key]
        return super().__getitem__(key)


class CompatCursor:
    def __init__(self, cursor):
        self.cursor = cursor

    def execute(self, sql, params=()):
        sql = self._convert(sql)
        if params is None or len(params) == 0:
            self.cursor.execute(sql)
        else:
            self.cursor.execute(sql, params)
        return self

    def executemany(self, sql, params):
        self.cursor.executemany(self._convert(sql), params)
        return self

    def _convert(self, sql):
        pragma = re.fullmatch(
            r"\s*PRAGMA\s+table_info\((\w+)\)\s*;?",
            sql,
            flags=re.IGNORECASE
        )
        if pragma:
            table = pragma.group(1).lower()
            return (
                "SELECT (ordinal_position - 1) AS cid, "
                "column_name AS name FROM information_schema.columns "
                "WHERE table_schema = 'public' "
                f"AND table_name = '{table}' ORDER BY ordinal_position"
            )

        sql = re.sub(
            r"INTEGER\s+PRIMARY KEY\s+AUTOINCREMENT",
            "BIGSERIAL PRIMARY KEY",
            sql,
            flags=re.IGNORECASE
        )
        sql = sql.replace("datetime('now')", "CURRENT_TIMESTAMP")
        sql = sql.replace("MAX(stock - ?, 0)", "GREATEST(stock - ?, 0)")

        result = []
        quoted = False

        for char in sql:
            if char == "'":
                quoted = not quoted
            if char == "?" and not quoted:
                result.append("%s")
            else:
                result.append(char)

        return "".join(result)

    def fetchone(self):
        return self.cursor.fetchone()

    def fetchall(self):
        return self.cursor.fetchall()

    def close(self):
        self.cursor.close()

    @property
    def lastrowid(self):
        return None

    @property
    def rowcount(self):
        return self.cursor.rowcount


class CompatConnection:
    def __init__(self, url):
        self.conn = psycopg2.connect(
            url,
            sslmode="require",
            cursor_factory=DictCursor
        )

    def execute(self, sql, params=()):
        return self.cursor().execute(sql, params)

    def executemany(self, sql, params):
        return self.cursor().executemany(sql, params)

    def cursor(self):
        return CompatCursor(self.conn.cursor())

    def commit(self):
        self.conn.commit()

    def rollback(self):
        self.conn.rollback()

    def close(self):
        self.conn.close()

    @property
    def row_factory(self):
        return None

    @row_factory.setter
    def row_factory(self, value):
        pass


def get_connection():
    database_url = os.environ.get("DATABASE_URL")

    if database_url:
        return CompatConnection(database_url)

    conn = sqlite3.connect("database.db")
    conn.row_factory = sqlite3.Row
    return conn


DB_INTEGRITY_ERRORS = (sqlite3.IntegrityError, psycopg2.IntegrityError)
