"""
Camada de acesso ao banco de dados SQLite.
"""
import sqlite3
import os
import json
from contextlib import contextmanager

DB_PATH = os.environ.get("DB_PATH", "docfill.db")


@contextmanager
def get_conn():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def init_db():
    with get_conn() as conn:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS forms (
                id          TEXT PRIMARY KEY,
                config_name TEXT NOT NULL,
                config_json TEXT NOT NULL,
                template    BLOB NOT NULL,
                template_filename TEXT NOT NULL,
                notification_email TEXT NOT NULL,
                created_at  TEXT NOT NULL DEFAULT (datetime('now'))
            );

            CREATE TABLE IF NOT EXISTS responses (
                id          TEXT PRIMARY KEY,
                form_id     TEXT NOT NULL REFERENCES forms(id) ON DELETE CASCADE,
                values_json TEXT NOT NULL,
                submitted_at TEXT NOT NULL DEFAULT (datetime('now'))
            );
        """)


# ------------------------------------------------------------------ forms

def create_form(form_id: str, config_name: str, config_dict: dict,
                template_bytes: bytes, template_filename: str,
                notification_email: str):
    with get_conn() as conn:
        conn.execute(
            """INSERT INTO forms
               (id, config_name, config_json, template, template_filename, notification_email)
               VALUES (?, ?, ?, ?, ?, ?)""",
            (form_id, config_name, json.dumps(config_dict, ensure_ascii=False),
             template_bytes, template_filename, notification_email)
        )


def list_forms() -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute("""
            SELECT f.id, f.config_name, f.created_at,
                   COUNT(r.id) AS response_count
            FROM forms f
            LEFT JOIN responses r ON r.form_id = f.id
            GROUP BY f.id
            ORDER BY f.created_at DESC
        """).fetchall()
    return [dict(r) for r in rows]


def get_form(form_id: str) -> dict | None:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT * FROM forms WHERE id = ?", (form_id,)).fetchone()
    return dict(row) if row else None


def delete_form(form_id: str):
    with get_conn() as conn:
        conn.execute("DELETE FROM forms WHERE id = ?", (form_id,))


# ---------------------------------------------------------------- responses

def save_response(response_id: str, form_id: str, values: dict):
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO responses (id, form_id, values_json) VALUES (?, ?, ?)",
            (response_id, form_id, json.dumps(values, ensure_ascii=False))
        )


def list_responses(form_id: str) -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM responses WHERE form_id = ? ORDER BY submitted_at DESC",
            (form_id,)
        ).fetchall()
    return [dict(r) for r in rows]
