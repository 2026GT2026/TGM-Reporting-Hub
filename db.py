"""MySQL-backed storage for Reportly, swapped in for the old data/*.json files.

Keeps the exact same load_x()/save_x(data) interface the app already calls
(load returns a list of dicts, save takes the full list and persists it) so
app.py's route logic — which loads a list, mutates it in place, then saves
the whole thing back — didn't need to change at all. save_x() replaces the
table contents wholesale inside one transaction, which is fine at this
project's scale (a handful of roster members, ~20 projects, a few thousand
report rows at most).
"""

import os
import queue as _queue
import uuid
from datetime import datetime
from urllib.parse import quote

import pymysql
import pymysql.cursors

_MYSQL_POOL_MAX = 5


def _parse_mysql_url(url):
    """Parse mysql[+pymysql]://user:pass@host:port/dbname into pymysql.connect() kwargs."""
    url = url.strip()
    if url.startswith("mysql+pymysql://"):
        url = url[len("mysql+pymysql://"):]
    elif url.startswith("mysql://"):
        url = url[len("mysql://"):]
    user_pass, rest = url.split("@", 1)
    user, password = user_pass.split(":", 1)
    host_port, database = rest.split("/", 1)
    if ":" in host_port:
        host, port = host_port.split(":", 1)
        port = int(port)
    else:
        host, port = host_port, 3306
    return dict(host=host, port=port, user=user, password=password, database=database)


class _MySQLPool:
    def __init__(self, maxsize):
        self._pool = _queue.Queue(maxsize=maxsize)

    def _connect(self):
        kwargs = _parse_mysql_url(os.environ.get("DATABASE_URL", ""))
        return pymysql.connect(
            **kwargs, cursorclass=pymysql.cursors.DictCursor,
            charset="utf8mb4", autocommit=False,
        )

    def getconn(self):
        try:
            conn = self._pool.get_nowait()
        except _queue.Empty:
            return self._connect()
        try:
            conn.ping(reconnect=True)
        except Exception:
            try:
                conn.close()
            except Exception:
                pass
            return self._connect()
        return conn

    def putconn(self, conn, close=False):
        if close:
            try:
                conn.close()
            except Exception:
                pass
            return
        try:
            self._pool.put_nowait(conn)
        except _queue.Full:
            conn.close()


_pool = None


def _get_pool():
    global _pool
    if _pool is None:
        _pool = _MySQLPool(_MYSQL_POOL_MAX)
    return _pool


from contextlib import contextmanager
import re as _re
import sqlite3 as _sqlite3


# ── Local SQLite mode ─────────────────────────────────────────────────────────
# For running on a dev machine without MySQL: set DATABASE_URL=sqlite:///data/local.db
# Every SQL statement in this file is written for MySQL; the cursor below
# rewrites the few MySQL-only bits so the same statements run on SQLite.
# Production (a mysql:// URL) never touches any of this.

def _sqlite_path():
    url = os.environ.get("DATABASE_URL", "").strip()
    return url[len("sqlite:///"):] if url.startswith("sqlite:///") else None


def _mysql_to_sqlite(sql):
    s = sql.replace("%s", "?")
    s = _re.sub(r",\s*INDEX\s+\w+\s*\((?:[^()]|\(\d+\))*\)", "", s)        # inline indexes
    s = _re.sub(r"\)\s*CHARACTER SET \w+ COLLATE \w+\s*$", ")", s)
    s = s.replace("BIGINT AUTO_INCREMENT PRIMARY KEY", "INTEGER PRIMARY KEY AUTOINCREMENT")
    s = _re.sub(r"^\s*INSERT IGNORE", "INSERT OR IGNORE", s)
    s = _re.sub(r"^\s*UPDATE IGNORE", "UPDATE OR IGNORE", s)
    m = _re.search(r"ON DUPLICATE KEY UPDATE (.*)$", s, _re.S)
    if m:
        sets = _re.sub(r"(\w+)=VALUES\(\1\)", r"\1=excluded.\1", m.group(1))
        s = s[:m.start()] + f"ON CONFLICT(id) DO UPDATE SET {sets}"
    return s


class _SQLiteCursor:
    def __init__(self, conn):
        self._cur = conn.cursor()

    def execute(self, sql, args=()):
        self._cur.execute(_mysql_to_sqlite(sql), tuple(args))

    def executemany(self, sql, seq):
        self._cur.executemany(_mysql_to_sqlite(sql), seq)

    def fetchone(self):
        row = self._cur.fetchone()
        return dict(row) if row is not None else None

    def fetchall(self):
        return [dict(r) for r in self._cur.fetchall()]


@contextmanager
def _sqlite_db(path):
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    conn = _sqlite3.connect(path)
    conn.row_factory = _sqlite3.Row
    try:
        yield conn, _SQLiteCursor(conn)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


@contextmanager
def _db():
    path = _sqlite_path()
    if path:
        with _sqlite_db(path) as pair:
            yield pair
        return
    conn = _get_pool().getconn()
    broken = False
    try:
        cur = conn.cursor()
        yield conn, cur
        conn.commit()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            broken = True
        raise
    finally:
        _get_pool().putconn(conn, close=broken)


_SCHEMA = [
    """CREATE TABLE IF NOT EXISTS roster (
            id            VARCHAR(64) PRIMARY KEY,
            name          TEXT NOT NULL,
            role          VARCHAR(32) NOT NULL DEFAULT 'member',
            username      VARCHAR(255) NOT NULL UNIQUE,
            password_hash TEXT,
            email         VARCHAR(255) UNIQUE,
            disabled        TINYINT(1) NOT NULL DEFAULT 0,
            disabled_at     VARCHAR(32),
            disabled_by     VARCHAR(120),
            disabled_reason TEXT
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS reports (
            id            VARCHAR(64) PRIMARY KEY,
            name          TEXT NOT NULL,
            date          VARCHAR(32) NOT NULL,
            raw_work      TEXT,
            raw_pending   TEXT,
            `generated`   TEXT,
            status        VARCHAR(32) NOT NULL DEFAULT 'draft',
            submitted_at  VARCHAR(32),
            logged_by     VARCHAR(255),
            logged_at     VARCHAR(32),
            edited_by     VARCHAR(255),
            edited_at     VARCHAR(32),
            INDEX idx_reports_date (date),
            INDEX idx_reports_name (name(191))
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS projects (
            id                VARCHAR(64) PRIMARY KEY,
            name              TEXT NOT NULL,
            description       TEXT,
            owner             TEXT,
            secondary_owner   TEXT,
            progress_summary  TEXT,
            status            VARCHAR(32) NOT NULL DEFAULT 'Not Started',
            percent_complete  INT NOT NULL DEFAULT 0,
            start_date        VARCHAR(64),
            deadline          VARCHAR(64),
            risks             TEXT,
            next_action       TEXT,
            kpi               TEXT,
            created_at        VARCHAR(32),
            updated_at        VARCHAR(32)
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS attachments (
            id            VARCHAR(64) PRIMARY KEY,
            kind          VARCHAR(20) NOT NULL,
            project_id    VARCHAR(64),
            title         VARCHAR(255) NOT NULL,
            meeting_date  VARCHAR(20),
            typed_text    MEDIUMTEXT,
            filename      VARCHAR(255),
            mime          VARCHAR(120),
            content       LONGBLOB,
            audio_filename VARCHAR(255),
            audio_mime    VARCHAR(120),
            audio         LONGBLOB,
            transcript    MEDIUMTEXT,
            transcript_status  VARCHAR(20),
            transcript_error   VARCHAR(300),
            transcript_started VARCHAR(32),
            uploaded_by   VARCHAR(120) NOT NULL,
            uploaded_at   VARCHAR(32) NOT NULL,
            INDEX idx_attach_kind (kind, project_id)
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS attachment_projects (
            attachment_id VARCHAR(64) NOT NULL,
            project_id    VARCHAR(64) NOT NULL,
            PRIMARY KEY (attachment_id, project_id)
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS changes (
            id           VARCHAR(64) PRIMARY KEY,
            project_id   VARCHAR(64),
            change_type  VARCHAR(64),
            summary      TEXT,
            description  TEXT,
            status       VARCHAR(32) NOT NULL DEFAULT 'Live',
            added_by     VARCHAR(255),
            added_at     VARCHAR(32),
            edited_by     VARCHAR(255),
            edited_at     VARCHAR(32),
            INDEX idx_changes_project (project_id)
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS todos (
            id                     VARCHAR(64) PRIMARY KEY,
            project_id             VARCHAR(64),
            task                   TEXT,
            assignee               TEXT,
            start_date             VARCHAR(64),
            start_time             VARCHAR(8),
            duration_hours         FLOAT,
            comment                TEXT,
            notes                  TEXT,
            status                 VARCHAR(32) NOT NULL DEFAULT 'Not Started',
            completed_date         VARCHAR(64),
            completed_time         VARCHAR(8),
            priority               VARCHAR(32),
            user_view              VARCHAR(120),
            hours_estimate         FLOAT,
            hours_estimate_approved TINYINT(1) NOT NULL DEFAULT 0,
            hours_actual           FLOAT,
            justification          TEXT,
            added_by               VARCHAR(255),
            added_at               VARCHAR(32),
            edited_by              VARCHAR(255),
            edited_at              VARCHAR(32),
            INDEX idx_todos_project (project_id)
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
    """CREATE TABLE IF NOT EXISTS audit_log (
            id       BIGINT AUTO_INCREMENT PRIMARY KEY,
            at       VARCHAR(32) NOT NULL,
            actor    VARCHAR(255) NOT NULL,
            action   VARCHAR(64) NOT NULL,
            details  TEXT,
            INDEX idx_audit_at (at)
        ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci""",
]


def _run_migrations(cur):
    """Incremental schema changes for databases created before this column
    existed. Safe on every boot — swallows the "column already exists" error
    on every run after the first."""
    try:
        cur.execute("ALTER TABLE roster ADD COLUMN email VARCHAR(255) UNIQUE")
    except Exception:
        pass
    try:
        cur.execute("ALTER TABLE todos ADD COLUMN start_date VARCHAR(64)")
    except Exception:
        pass
    try:
        cur.execute("ALTER TABLE todos ADD COLUMN duration_days INT")
    except Exception:
        pass
    try:
        cur.execute("UPDATE todos SET start_date=timeline WHERE start_date IS NULL AND timeline IS NOT NULL")
    except Exception:
        pass
    try:
        cur.execute("ALTER TABLE todos DROP COLUMN timeline")
    except Exception:
        pass
    try:
        cur.execute("ALTER TABLE todos ADD COLUMN duration_hours FLOAT")
    except Exception:
        pass
    try:
        cur.execute("UPDATE todos SET duration_hours=duration_days*8 WHERE duration_hours IS NULL AND duration_days IS NOT NULL")
    except Exception:
        pass
    try:
        cur.execute("ALTER TABLE todos DROP COLUMN duration_days")
    except Exception:
        pass
    for stmt in [
        "ALTER TABLE roster ADD COLUMN disabled TINYINT(1) NOT NULL DEFAULT 0",
        "ALTER TABLE roster ADD COLUMN disabled_at VARCHAR(32)",
        "ALTER TABLE roster ADD COLUMN disabled_by VARCHAR(120)",
        "ALTER TABLE roster ADD COLUMN disabled_reason TEXT",
    ]:
        try:
            cur.execute(stmt)
        except Exception:
            pass
    for stmt in [
        "ALTER TABLE attachments ADD COLUMN audio_filename VARCHAR(255)",
        "ALTER TABLE attachments ADD COLUMN audio_mime VARCHAR(120)",
        "ALTER TABLE attachments ADD COLUMN audio LONGBLOB",
        "ALTER TABLE attachments ADD COLUMN transcript MEDIUMTEXT",
        "ALTER TABLE attachments ADD COLUMN transcript_status VARCHAR(20)",
        "ALTER TABLE attachments ADD COLUMN transcript_error VARCHAR(300)",
        "ALTER TABLE attachments ADD COLUMN transcript_started VARCHAR(32)",
    ]:
        try:
            cur.execute(stmt)
        except Exception:
            pass
    # Minutes can belong to several projects: move any single link into the link table
    try:
        cur.execute("INSERT IGNORE INTO attachment_projects (attachment_id, project_id) "
                    "SELECT id, project_id FROM attachments WHERE kind='minutes' AND project_id IS NOT NULL")
        cur.execute("UPDATE attachments SET project_id=NULL WHERE kind='minutes' AND project_id IS NOT NULL")
    except Exception:
        pass
    try:
        cur.execute("ALTER TABLE projects ADD COLUMN secondary_owner TEXT")
    except Exception:
        pass
    for stmt in [
        "ALTER TABLE todos ADD COLUMN priority VARCHAR(32)",
        "ALTER TABLE todos ADD COLUMN user_view VARCHAR(120)",
        "ALTER TABLE todos ADD COLUMN hours_estimate FLOAT",
        "ALTER TABLE todos ADD COLUMN hours_estimate_approved TINYINT(1) NOT NULL DEFAULT 0",
        "ALTER TABLE todos ADD COLUMN hours_actual FLOAT",
        "ALTER TABLE todos ADD COLUMN justification TEXT",
        "ALTER TABLE todos ADD COLUMN start_time VARCHAR(8)",
        "ALTER TABLE todos ADD COLUMN completed_time VARCHAR(8)",
    ]:
        try:
            cur.execute(stmt)
        except Exception:
            pass


def init_db():
    """Create tables if they don't exist. Idempotent, safe on every boot."""
    with _db() as (conn, cur):
        for stmt in _SCHEMA:
            cur.execute(stmt)
        _run_migrations(cur)


def _load_table(table, order_by=None):
    """Returns a plain list, never pymysql's raw fetchall() tuple — routes
    throughout app.py do `rows = load_x(); rows.append(...)`, which breaks on
    a tuple. Non-empty results happened to come back as lists already in
    practice, so this only ever bit an actually-empty table (e.g. adding the
    very first project/report/change/roster member on a fresh database)."""
    with _db() as (conn, cur):
        sql = f"SELECT * FROM {table}"
        if order_by:
            sql += f" ORDER BY {order_by}"
        cur.execute(sql)
        return list(cur.fetchall())


_RESERVED = {"generated"}


def _qcol(name):
    return f"`{name}`" if name in _RESERVED else name


def _save_table(table, columns, rows):
    """Replace the full contents of `table` with `rows` (list of dicts)."""
    with _db() as (conn, cur):
        cur.execute(f"DELETE FROM {table}")
        if rows:
            placeholders = ", ".join(["%s"] * len(columns))
            col_list = ", ".join(_qcol(c) for c in columns)
            sql = f"INSERT INTO {table} ({col_list}) VALUES ({placeholders})"
            values = [tuple(row.get(col) for col in columns) for row in rows]
            cur.executemany(sql, values)


ROSTER_COLUMNS   = ["id", "name", "role", "username", "password_hash", "email",
                     "disabled", "disabled_at", "disabled_by", "disabled_reason"]
REPORTS_COLUMNS  = ["id", "name", "date", "raw_work", "raw_pending", "generated",
                     "status", "submitted_at", "logged_by", "logged_at",
                     "edited_by", "edited_at"]
PROJECTS_COLUMNS = ["id", "name", "description", "owner", "secondary_owner", "progress_summary",
                     "status", "percent_complete", "start_date", "deadline",
                     "risks", "next_action", "kpi", "created_at", "updated_at"]
CHANGES_COLUMNS  = ["id", "project_id", "change_type", "summary", "description",
                     "status", "added_by", "added_at", "edited_by", "edited_at"]
TODOS_COLUMNS    = ["id", "project_id", "task", "assignee", "start_date", "start_time", "duration_hours",
                     "comment", "notes", "status", "completed_date", "completed_time", "priority", "user_view",
                     "hours_estimate", "hours_estimate_approved", "hours_actual", "justification",
                     "added_by", "added_at", "edited_by", "edited_at"]


def load_roster():
    return _load_table("roster")


def save_roster(data):
    # "disabled" can't be empty in the database, so anyone without a value is active
    for m in data:
        if m.get("disabled") is None:
            m["disabled"] = 0
    _save_table("roster", ROSTER_COLUMNS, data)


def load_reports():
    return _load_table("reports")


def save_reports(data):
    _save_table("reports", REPORTS_COLUMNS, data)


def load_projects():
    return _load_table("projects")


def save_projects(data):
    _save_table("projects", PROJECTS_COLUMNS, data)


def load_changes():
    return _load_table("changes")


def save_changes(data):
    _save_table("changes", CHANGES_COLUMNS, data)


def load_todos():
    return _load_table("todos")


def save_todos(data):
    _save_table("todos", TODOS_COLUMNS, data)


def upsert_projects(rows):
    """Insert new projects / update existing ones by id, leaving any project not
    present in `rows` untouched. Used by the spreadsheet-upload route so
    re-uploading a sheet doesn't wipe out projects added directly in the UI.
    Preserves each existing project's original created_at — only its other
    columns (including updated_at) move to the sheet's values."""
    if not rows:
        return
    with _db() as (conn, cur):
        col_list = ", ".join(PROJECTS_COLUMNS)
        placeholders = ", ".join(["%s"] * len(PROJECTS_COLUMNS))
        update_cols = [c for c in PROJECTS_COLUMNS if c not in ("id", "created_at")]
        update_clause = ", ".join(f"{c}=VALUES({c})" for c in update_cols)
        sql = (f"INSERT INTO projects ({col_list}) VALUES ({placeholders}) "
               f"ON DUPLICATE KEY UPDATE {update_clause}")
        values = [tuple(row.get(col) for col in PROJECTS_COLUMNS) for row in rows]
        cur.executemany(sql, values)


def upsert_reports(rows):
    """Match existing reports by (name, date) — reports have no natural ID in
    the spreadsheet, unlike projects — and update only raw_work/raw_pending
    from the sheet, leaving id/status/`generated`/submitted_at/etc. alone so a
    re-upload can't downgrade an already-submitted, possibly AI-polished
    report back to raw sheet text. A (name, date) pair with no existing match
    is inserted as a new submitted report."""
    if not rows:
        return
    with _db() as (conn, cur):
        for row in rows:
            cur.execute(
                "SELECT id FROM reports WHERE name=%s AND date=%s",
                (row["name"], row["date"]),
            )
            existing = cur.fetchone()
            if existing:
                cur.execute(
                    "UPDATE reports SET raw_work=%s, raw_pending=%s WHERE id=%s",
                    (row["raw_work"], row.get("raw_pending", ""), existing["id"]),
                )
            else:
                cur.execute(
                    "INSERT INTO reports (id, name, date, raw_work, raw_pending, "
                    "`generated`, status, submitted_at, logged_by, logged_at) "
                    "VALUES (%s, %s, %s, %s, %s, '', 'submitted', %s, %s, %s)",
                    (
                        str(uuid.uuid4())[:8], row["name"], row["date"],
                        row["raw_work"], row.get("raw_pending", ""),
                        f"{row['date']}T17:00:00",
                        "Spreadsheet Import", datetime.now().isoformat(),
                    ),
                )


def log_audit(actor, action, details=""):
    """Appends one row to the audit trail. Deliberately not built on the
    load_x()/save_x() whole-table-replace pattern the other tables use — that
    would mean re-reading and rewriting the entire, ever-growing audit log on
    every single tracked action. A single INSERT instead."""
    with _db() as (conn, cur):
        cur.execute(
            "INSERT INTO audit_log (at, actor, action, details) VALUES (%s, %s, %s, %s)",
            (datetime.now().isoformat(), actor, action, details),
        )


def load_audit_log(limit=300, offset=0):
    """Most recent entries first, one page at a time — this table only ever
    grows, so unlike everything else in this file it's never loaded in full."""
    with _db() as (conn, cur):
        cur.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT %s OFFSET %s", (limit, offset))
        return list(cur.fetchall())


def count_audit_log():
    with _db() as (conn, cur):
        cur.execute("SELECT COUNT(*) AS n FROM audit_log")
        row = cur.fetchone()
        return int(row["n"] if isinstance(row, dict) else row[0])


# ── Flowcharts and meeting minutes ─────────────────────────────────────────────
# One row at a time (never the whole-table replace used above), and lists never
# read the file contents.
_ATTACH_LIST = ("id, kind, project_id, title, meeting_date, filename, mime, "
                "audio_filename, audio_mime, transcript_status, uploaded_by, uploaded_at")


def _add_project_ids(cur, rows):
    """Gives each row a "project_ids" list (flowcharts have one, minutes any number)."""
    for r in rows:
        r["project_ids"] = [r["project_id"]] if r.get("project_id") else []
    by_id = {r["id"]: r for r in rows}
    if by_id:
        marks = ", ".join(["%s"] * len(by_id))
        cur.execute(f"SELECT attachment_id, project_id FROM attachment_projects "
                    f"WHERE attachment_id IN ({marks}) ORDER BY project_id", tuple(by_id))
        for link in cur.fetchall():
            by_id[link["attachment_id"]]["project_ids"].append(link["project_id"])
    return rows


def add_attachment(row, project_ids=()):
    cols = ["id", "kind", "project_id", "title", "meeting_date", "typed_text",
            "filename", "mime", "content", "audio_filename", "audio_mime", "audio",
            "uploaded_by", "uploaded_at"]
    with _db() as (conn, cur):
        cur.execute(f"INSERT INTO attachments ({', '.join(cols)}) "
                    f"VALUES ({', '.join(['%s'] * len(cols))})",
                    tuple(row.get(c) for c in cols))
        for pid in project_ids:
            cur.execute("INSERT INTO attachment_projects (attachment_id, project_id) VALUES (%s, %s)",
                        (row["id"], pid))


def list_attachments(kind, project_id=None, limit=500, offset=0):
    where, args = "kind=%s", [kind]
    if project_id is not None:
        where += " AND project_id=%s"
        args.append(project_id)
    with _db() as (conn, cur):
        cur.execute(f"SELECT {_ATTACH_LIST} FROM attachments WHERE {where} "
                    "ORDER BY uploaded_at DESC LIMIT %s OFFSET %s", (*args, limit, offset))
        return _add_project_ids(cur, list(cur.fetchall()))


def count_attachments(kind):
    with _db() as (conn, cur):
        cur.execute("SELECT COUNT(*) AS n FROM attachments WHERE kind=%s", (kind,))
        return int(cur.fetchone()["n"])


def get_attachment(attachment_id, with_content=False):
    cols = (_ATTACH_LIST + ", typed_text, transcript, transcript_error, transcript_started"
            + (", content" if with_content else ""))
    with _db() as (conn, cur):
        cur.execute(f"SELECT {cols} FROM attachments WHERE id=%s", (attachment_id,))
        row = cur.fetchone()
        return _add_project_ids(cur, [row])[0] if row else None


def get_attachment_audio(attachment_id):
    with _db() as (conn, cur):
        cur.execute("SELECT audio, audio_mime, audio_filename FROM attachments WHERE id=%s", (attachment_id,))
        return cur.fetchone()


def start_transcript(attachment_id, started):
    """Marks a recording as being transcribed. Any earlier text stays until new text arrives."""
    with _db() as (conn, cur):
        cur.execute("UPDATE attachments SET transcript_status='pending', transcript_error=NULL, "
                    "transcript_started=%s WHERE id=%s", (started, attachment_id))


def finish_transcript(attachment_id, text=None, error=None):
    with _db() as (conn, cur):
        if error:
            cur.execute("UPDATE attachments SET transcript_status='failed', transcript_error=%s WHERE id=%s",
                        (error[:300], attachment_id))
        else:
            cur.execute("UPDATE attachments SET transcript_status='done', transcript_error=NULL, "
                        "transcript=%s WHERE id=%s", (text, attachment_id))


def delete_attachment(attachment_id):
    with _db() as (conn, cur):
        cur.execute("DELETE FROM attachment_projects WHERE attachment_id=%s", (attachment_id,))
        cur.execute("DELETE FROM attachments WHERE id=%s", (attachment_id,))


def move_project_attachments(old_id, new_id):
    with _db() as (conn, cur):
        cur.execute("UPDATE attachments SET project_id=%s WHERE project_id=%s", (new_id, old_id))
        cur.execute("UPDATE IGNORE attachment_projects SET project_id=%s WHERE project_id=%s", (new_id, old_id))


def remove_project_attachments(project_id):
    """On project delete: its flowcharts go; meeting minutes are kept, just unlinked."""
    with _db() as (conn, cur):
        cur.execute("DELETE FROM attachments WHERE project_id=%s AND kind='flowchart'", (project_id,))
        cur.execute("DELETE FROM attachment_projects WHERE project_id=%s", (project_id,))
