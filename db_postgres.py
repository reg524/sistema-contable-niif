import os
import re
import pandas as pd
import psycopg2
import streamlit as st


class PgCursorWrapper:
    """Cursor compatible con llamadas estilo sqlite3 y pandas."""

    def __init__(self, cur):
        self._cur = cur
        self.lastrowid = None

    def _adapt_sql(self, sql: str) -> str:
        s = sql.strip()

        if s.upper().startswith("PRAGMA"):
            return "SELECT 1"

        # Convertir placeholders ? -> %s fuera de comillas simples
        s = re.sub(r"\?(?=(?:[^']*'[^']*')*[^']*$)", "%s", s)

        # INSERT OR IGNORE -> ON CONFLICT DO NOTHING
        es_insert_or_ignore = bool(
            re.match(r"^\s*INSERT\s+OR\s+IGNORE\s+INTO\s+", s, flags=re.IGNORECASE)
        )
        if es_insert_or_ignore:
            s = re.sub(
                r"^\s*INSERT\s+OR\s+IGNORE\s+INTO\s+",
                "INSERT INTO ",
                s,
                flags=re.IGNORECASE,
            )
            if "ON CONFLICT" not in s.upper():
                s = s.rstrip(";") + " ON CONFLICT DO NOTHING"

        # En INSERTs sin RETURNING, pedir id para emular lastrowid
        if (
            re.match(r"^\s*INSERT\s+INTO\s+", s, flags=re.IGNORECASE)
            and "RETURNING" not in s.upper()
        ):
            s = s.rstrip(";") + " RETURNING id"

        return s

    def execute(self, sql, params=None):
        adapted = self._adapt_sql(sql)
        if adapted == "SELECT 1":
            self._cur.execute(adapted)
            return self

        params_pg = None if params is None else tuple(params)

        try:
            if params_pg is None:
                self._cur.execute(adapted)
            else:
                self._cur.execute(adapted, params_pg)

            if (
                adapted.lstrip().upper().startswith("INSERT")
                and "RETURNING id" in adapted.upper()
            ):
                row = self._cur.fetchone()
                self.lastrowid = row[0] if row else None
        except psycopg2.ProgrammingError:
            if " RETURNING id" in adapted:
                sin_ret = adapted.replace(" RETURNING id", "")
                if params_pg is None:
                    self._cur.execute(sin_ret)
                else:
                    self._cur.execute(sin_ret, params_pg)
                self.lastrowid = None
            else:
                raise
        return self

    def executemany(self, sql, seq_of_params):
        adapted = self._adapt_sql(sql).replace(" RETURNING id", "")
        params_seq = [tuple(p) for p in seq_of_params]
        self._cur.executemany(adapted, params_seq)
        return self

    def fetchone(self):
        return self._cur.fetchone()

    def fetchmany(self, size=None):
        if size is None:
            return self._cur.fetchmany()
        return self._cur.fetchmany(size)

    def fetchall(self):
        return self._cur.fetchall()

    def close(self):
        try:
            self._cur.close()
        except Exception:
            pass

    @property
    def description(self):
        return self._cur.description

    @property
    def rowcount(self):
        return self._cur.rowcount

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()


class PgConnectionWrapper:
    """Conexión PostgreSQL con interfaz similar a sqlite3.Connection."""

    def __init__(self, dsn: str):
        self.dsn = dsn
        self.es_postgres = True
        self.conn = psycopg2.connect(dsn)
        self.conn.autocommit = False

    def _ensure_alive(self):
        if self.conn.closed != 0:
            self.conn = psycopg2.connect(self.dsn)
            self.conn.autocommit = False

    def cursor(self):
        self._ensure_alive()
        return PgCursorWrapper(self.conn.cursor())

    def execute(self, sql, params=None):
        cur = self.cursor()
        return cur.execute(sql, params)

    def commit(self):
        self._ensure_alive()
        self.conn.commit()

    def rollback(self):
        if self.conn.closed == 0:
            self.conn.rollback()

    def close(self):
        if self.conn.closed == 0:
            self.conn.close()


def obtener_database_url() -> str:
    try:
        if "DATABASE_URL" in st.secrets and str(st.secrets["DATABASE_URL"]).strip():
            return str(st.secrets["DATABASE_URL"]).strip()
    except Exception:
        pass
    env_url = os.getenv("DATABASE_URL", "").strip()
    if env_url:
        return env_url
    raise RuntimeError(
        "No se encontró DATABASE_URL en st.secrets ni en variables de entorno."
    )


def conectar_postgres() -> PgConnectionWrapper:
    dsn = obtener_database_url()
    if "sslmode=" not in dsn:
        sep = "&" if "?" in dsn else "?"
        dsn = f"{dsn}{sep}sslmode=require"
    return PgConnectionWrapper(dsn)


def leer_df(conn, sql: str, params=None) -> pd.DataFrame:
    """Lee un DataFrame de forma segura sobre PostgreSQL o SQLite."""
    if getattr(conn, "es_postgres", False) and hasattr(conn, "_ensure_alive"):
        conn._ensure_alive()

    sql_exec = sql
    params_exec = None
    if params is not None:
        if isinstance(params, (list, tuple)):
            params_exec = tuple(params)
        else:
            params_exec = (params,)

    try:
        if getattr(conn, "es_postgres", False):
            sql_pg = re.sub(r"\?(?=(?:[^']*'[^']*')*[^']*$)", "%s", sql_exec)
            raw_conn = conn.conn
            with raw_conn.cursor() as cur:
                if params_exec is None or len(params_exec) == 0:
                    cur.execute(sql_pg)
                else:
                    cur.execute(sql_pg, params_exec)
                cols = [desc[0] for desc in cur.description] if cur.description else []
                rows = cur.fetchall()
            return pd.DataFrame(rows, columns=cols)

        if params_exec is None or len(params_exec) == 0:
            return pd.read_sql_query(sql_exec, conn)
        return pd.read_sql_query(sql_exec, conn, params=params_exec)
    except Exception:
        if hasattr(conn, "rollback"):
            conn.rollback()
        raise
