"""Relational SQLite database backend (.hdb/.sqlite), Relationships, Saved Queries, Forms & Reports."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import closing, contextmanager
import csv
import json
from pathlib import Path
import re
import shutil
import sqlite3
import tempfile
from typing import Any
from urllib.parse import quote

from hms_office.axess.ddl import with_foreign_key, without_foreign_key
from hms_office.axess.values import (
    common_decimal_mark,
    decimal_mark,
    number_kind,
    parse_number,
    read_csv_rows,
    typed_value,
)
from hms_office.common.i18n import tr
from hms_office.common.safe_files import UserFileError, atomic_path, write_text_file

_META_TABLES = ("_hms_queries", "_hms_forms", "_hms_reports")


def safe_ident(name: str) -> str:
    """Quote a table or column name for SQL. Accents, spaces and dashes are fine."""
    if not name.strip() or "\0" in name:
        raise UserFileError(tr(f"Tên không hợp lệ: {name!r}", f"Not a valid name: {name!r}", f"올바른 이름이 아닙니다: {name!r}"))
    return '"' + name.replace('"', '""') + '"'


def _beside(path: Path, suffix: str) -> Path:
    return path.with_name(path.name + suffix)


def _open_elsewhere(path: Path) -> PermissionError:
    return PermissionError(13, "the database is in use by another program", str(path))


def file_stamp(path: Path) -> tuple[tuple[int, int] | None, ...]:
    """Changes when another program writes to the database, also when it only wrote to the log next to it."""
    marks = []
    for p in (path, _beside(path, "-wal")):
        try:
            st = p.stat()
            marks.append((st.st_mtime_ns, st.st_size) if st.st_size else None)
        except OSError:
            marks.append(None)
    return tuple(marks)


def _read_file(path: Path, into: sqlite3.Connection) -> None:
    """Copy a database file into ``into`` without changing it or leaving anything next to it."""
    with path.open("rb") as fh:
        head = fh.read(20)
    if head[4:19] in (b"Standard ACE DB", b"Standard Jet DB"):
        raise UserFileError(
            tr(
                "Đây là tệp Microsoft Access. HMS-EDATA không đọc được loại này: hãy mở bằng Access, xuất từng bảng ra Excel rồi dùng 'Nhập Excel/CSV'.",
                "This is a Microsoft Access file, which HMS-EDATA cannot read. Open it in Access, export the tables to Excel and use 'Import Excel/CSV'.",
                "Microsoft Access 파일은 읽을 수 없습니다. Access에서 테이블을 Excel로 내보낸 뒤 'Excel/CSV 가져오기'를 사용하세요.",
            )
        )

    def copy(name: str, uri: bool) -> None:
        with closing(sqlite3.connect(name, uri=uri, timeout=5)) as src:
            # Reading first gives a clear "locked" error; backup() alone would wait for ever
            src.execute("BEGIN")
            src.execute("SELECT count(*) FROM sqlite_master").fetchone()
            src.backup(into)

    logged = _beside(path, "-wal").exists()
    posix = quote(path.absolute().as_posix(), safe="/:")
    uri = f"file://{'' if posix.startswith('/') else '/'}{posix}?mode=ro"
    if head[18:19] == b"\x02" and not logged:
        uri += "&immutable=1"  # a log mode file: otherwise SQLite creates two files next to it
    try:
        if not logged or _beside(path, "-shm").exists():
            try:
                return copy(uri, True)
            except sqlite3.OperationalError as exc:
                if exc.sqlite_errorcode & 0xFF != sqlite3.SQLITE_READONLY:
                    raise
        # Its last program did not end properly. Reading repairs the file, so that is done to a copy
        with tempfile.TemporaryDirectory(prefix="hms-edata-", ignore_cleanup_errors=True) as tmp:
            for suffix in ("", "-wal", "-journal"):
                if _beside(path, suffix).exists():
                    shutil.copyfile(_beside(path, suffix), Path(tmp) / f"db{suffix}")
            copy(str(Path(tmp) / "db"), False)
    except sqlite3.OperationalError as exc:
        if exc.sqlite_errorcode & 0xFF in (sqlite3.SQLITE_BUSY, sqlite3.SQLITE_LOCKED):
            raise _open_elsewhere(path) from exc
        raise


def _finish_log(path: Path) -> None:
    """Bring a log left next to ``path`` into it: SQLite would apply it to the new file otherwise."""
    logs = [p for p in (_beside(path, "-wal"), _beside(path, "-journal")) if p.exists()]
    if not logs:
        return
    if path.exists():
        try:
            with closing(sqlite3.connect(str(path), timeout=5)) as con:
                con.execute("SELECT count(*) FROM sqlite_master").fetchone()
        except sqlite3.OperationalError as exc:
            raise _open_elsewhere(path) from exc
        if any(p.exists() and p.stat().st_size for p in logs):
            raise _open_elsewhere(path)
    for p in logs:
        p.unlink(missing_ok=True)


def _cell(value: Any) -> Any:
    """A value as Excel and CSV can hold it."""
    if isinstance(value, bytes):
        return f"[{len(value)} byte]"
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value) if isinstance(value, str) else value


def _sheet_name(name: str) -> str:
    return re.sub(r"[\\/*?:\[\]]", "_", name)[:31] or "Sheet1"


class AxessDatabase:
    """Relational database engine backing HMS-AXESS (.hdb / .sqlite).

    ``load_from`` gives a private working copy (kept by SQLite in memory, or in a temporary file when it is large).
    The user's file is only written by ``save_to_path``. Every method here commits, but only to that copy.
    """

    def __init__(self, db_path: Path | str = ":memory:", *, load_from: Path | None = None, seed: bool = True) -> None:
        self.db_path = Path(db_path) if load_from is None and str(db_path) != ":memory:" else None
        if self.db_path is not None:
            self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._may_attach = False
        self.conn = sqlite3.connect("" if load_from is not None else str(db_path))
        try:
            if load_from is not None:
                _read_file(load_from, self.conn)
            self.conn.row_factory = sqlite3.Row
            self.conn.execute("PRAGMA foreign_keys = ON")
            self.conn.set_authorizer(self._authorize)
            self._ensure_meta(seed=seed and load_from is None)
        except BaseException:
            self.conn.close()
            raise

    def _authorize(self, action: int, arg1: str | None, *_: Any) -> int:
        """SQL inside a database or a script must not write other files (ATTACH, VACUUM INTO)."""
        if action == sqlite3.SQLITE_ATTACH and arg1 != "" and not self._may_attach:
            return sqlite3.SQLITE_DENY
        return sqlite3.SQLITE_OK

    def change_mark(self) -> tuple[int, int]:
        """Different after anything was changed, whichever way."""
        return self.conn.total_changes, int(self.conn.execute("PRAGMA schema_version").fetchone()[0])

    @contextmanager
    def _all_or_nothing(self) -> Iterator[None]:
        """Undo everything on an error, also what a script committed itself."""
        self.conn.commit()
        with closing(sqlite3.connect("")) as before:
            self.conn.backup(before)
            try:
                yield
            except BaseException:
                self.conn.rollback()
                before.backup(self.conn)
                raise
            finally:
                self.conn.execute("PRAGMA foreign_keys = ON")

    @contextmanager
    def _transaction(self) -> Iterator[None]:
        self.conn.commit()
        self.conn.execute("BEGIN")
        try:
            yield
            self.conn.commit()
        except BaseException:
            self.conn.rollback()
            raise

    def _ensure_meta(self, *, seed: bool) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS _hms_queries (
                name TEXT PRIMARY KEY,
                sql_text TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS _hms_forms (
                name TEXT PRIMARY KEY,
                source_table TEXT NOT NULL,
                layout_json TEXT NOT NULL DEFAULT '{}'
            );
            CREATE TABLE IF NOT EXISTS _hms_reports (
                name TEXT PRIMARY KEY,
                source_sql TEXT NOT NULL,
                title TEXT NOT NULL DEFAULT ''
            );
            """
        )
        self.conn.commit()
        if seed and not self.list_tables():
            self.seed_sample_schema()

    def seed_sample_schema(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS KhachHang (
                MaKH INTEGER PRIMARY KEY AUTOINCREMENT,
                TenKH TEXT NOT NULL,
                Email TEXT DEFAULT '',
                DienThoai TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS DonHang (
                MaDH INTEGER PRIMARY KEY AUTOINCREMENT,
                MaKH INTEGER NOT NULL REFERENCES KhachHang(MaKH) ON DELETE CASCADE,
                SanPham TEXT NOT NULL,
                TongTien REAL NOT NULL DEFAULT 0
            );
            INSERT INTO KhachHang(TenKH, Email, DienThoai) VALUES
                ('Công ty HMS', 'contact@hms.local', '0909111222'),
                ('Khách hàng B', 'clientb@hms.local', '0912333444');
            INSERT INTO DonHang(MaKH, SanPham, TongTien) VALUES
                (1, 'Gói HMS-ESUITE Doanh nghiệp', 12500000),
                (2, 'Gói HMS-ECELL Pro', 3500000);
            INSERT OR REPLACE INTO _hms_queries(name, sql_text) VALUES
                ('DoanhThuTheoKhach', 'SELECT k.TenKH, COUNT(d.MaDH) AS SoDon, SUM(d.TongTien) AS TongCong FROM KhachHang k LEFT JOIN DonHang d ON k.MaKH = d.MaKH GROUP BY k.MaKH, k.TenKH');
            INSERT OR REPLACE INTO _hms_forms(name, source_table, layout_json) VALUES
                ('FormKhachHang', 'KhachHang', '{"title": "Quản lý Khách hàng"}');
            INSERT OR REPLACE INTO _hms_reports(name, source_sql, title) VALUES
                ('BaoCaoDonHang', 'SELECT d.MaDH, k.TenKH, d.SanPham, d.TongTien FROM DonHang d JOIN KhachHang k ON d.MaKH = k.MaKH ORDER BY d.MaDH', 'BÁO CÁO ĐƠN HÀNG HMS-EDATA');
            """
        )
        self.conn.commit()

    def list_tables(self) -> list[str]:
        rows = self.conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name"
        ).fetchall()
        return [str(r[0]) for r in rows]

    def table_columns(self, table: str) -> list[dict[str, Any]]:
        qt = safe_ident(table)
        return [dict(r) for r in self.conn.execute(f"PRAGMA table_info({qt})").fetchall()]

    def list_relationships(self) -> list[dict[str, Any]]:
        rels: list[dict[str, Any]] = []
        for t in self.list_tables():
            qt = safe_ident(t)
            for r in self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall():
                d = dict(r)
                rels.append({"from_table": t, "from_col": d["from"], "to_table": d["table"], "to_col": self._parent_col(d)})
        return rels

    def _parent_col(self, fk: dict[str, Any]) -> str:
        """``REFERENCES Cha`` without a column means the primary key of Cha."""
        if fk["to"]:
            return str(fk["to"])
        return next((str(c["name"]) for c in self.table_columns(str(fk["table"])) if c["pk"] == fk["seq"] + 1), "id")

    def tables_referring_to(self, table: str) -> list[str]:
        return sorted(
            {
                r["from_table"]
                for r in self.list_relationships()
                if r["to_table"].casefold() == table.casefold() and r["from_table"].casefold() != table.casefold()
            }
        )

    def count_linked_rows(self, table: str, rowid: int) -> int:
        """How many rows of other tables are deleted together with this row."""
        total = 0
        for t in self.list_tables():
            for fk in map(dict, self.conn.execute(f"PRAGMA foreign_key_list({safe_ident(t)})").fetchall()):
                if fk["table"].casefold() != table.casefold() or fk["on_delete"] != "CASCADE":
                    continue
                total += self.conn.execute(
                    f"SELECT count(*) FROM {safe_ident(t)} WHERE {safe_ident(fk['from'])} = "
                    f"(SELECT {safe_ident(self._parent_col(fk))} FROM {safe_ident(table)} WHERE {self._row_key(table)} = ?)",
                    (rowid,),
                ).fetchone()[0]
        return total

    def create_table(self, table: str, columns: list[tuple[str, str]]) -> None:
        qt = safe_ident(table)
        defs = [f"{safe_ident(col)} {ctype}" for col, ctype in columns]
        self.conn.execute(f"CREATE TABLE {qt} ({', '.join(defs)})")
        self.conn.commit()

    def add_foreign_key(self, child_table: str, child_col: str, parent_table: str, parent_col: str) -> None:
        """Add a real SQLite FOREIGN KEY constraint by safely rebuilding ``child_table`` in-place."""
        q_child = safe_ident(child_table)
        q_ccol = safe_ident(child_col)
        q_parent = safe_ident(parent_table)
        q_pcol = safe_ident(parent_col)
        cols = self.table_columns(child_table)
        col_names = [str(c["name"]) for c in cols]
        if child_col.strip() not in col_names:
            raise ValueError(f"Cột {child_col!r} không tồn tại trong bảng {child_table!r}")
        parent_cols = [str(c["name"]) for c in self.table_columns(parent_table)]
        if parent_col.strip() not in parent_cols:
            raise ValueError(f"Cột {parent_col!r} không tồn tại trong bảng {parent_table!r}")

        if any(
            r["from_col"] == child_col and r["to_table"] == parent_table and r["to_col"] == parent_col
            for r in self.list_relationships()
            if r["from_table"] == child_table
        ):
            return
        clause = f"FOREIGN KEY ({q_ccol}) REFERENCES {q_parent}({q_pcol}) ON DELETE CASCADE"
        self._rewrite_table_sql(child_table, with_foreign_key(self._table_sql(child_table), clause))

    def drop_foreign_key(self, child_table: str, child_col: str, parent_table: str, parent_col: str) -> bool:
        """Remove an existing foreign key; the other rules of the table stay as they are."""

        def rels() -> list[tuple[str, str, str]]:
            return [(r["from_col"], r["to_table"], r["to_col"]) for r in self.list_relationships() if r["from_table"] == child_table]

        gone = (child_col, parent_table, parent_col)
        before = rels()
        if gone not in before:
            return False
        before.remove(gone)
        self._rewrite_table_sql(
            child_table,
            without_foreign_key(self._table_sql(child_table), child_col, parent_table),
            lambda: sorted(rels()) == sorted(before),
        )
        return True

    def _table_sql(self, table: str) -> str:
        row = self.conn.execute("SELECT sql FROM sqlite_master WHERE type = 'table' AND name = ?", (table,)).fetchone()
        if row is None:
            raise UserFileError(tr(f"Không có bảng '{table}'", f"There is no table '{table}'", f"'{table}' 테이블이 없습니다"))
        return str(row[0])

    def _rewrite_table_sql(self, table: str, sql: str, is_right: Any = None) -> None:
        """Replace the CREATE TABLE text only, as SQLite recommends for rules that do not change stored rows.

        Rows, indexes, triggers, views, checks and calculated columns are not touched.
        """
        with self._transaction():
            try:
                version = int(self.conn.execute("PRAGMA schema_version").fetchone()[0])
                self.conn.execute("PRAGMA writable_schema = ON")
                self.conn.execute("UPDATE sqlite_master SET sql = ? WHERE type = 'table' AND name = ?", (sql, table))
                self.conn.execute(f"PRAGMA schema_version = {version + 1}")
            finally:
                self.conn.execute("PRAGMA writable_schema = RESET").fetchall()
            try:
                bad = self.conn.execute(f"PRAGMA foreign_key_check({safe_ident(table)})").fetchall()
            except sqlite3.OperationalError as exc:
                raise UserFileError(
                    tr(
                        "Cột tham chiếu ở bảng cha phải là khóa chính hoặc có chỉ mục Duy nhất.",
                        "The referenced column must be the primary key or have a UNIQUE index.",
                        "참조되는 열은 기본 키이거나 고유 인덱스가 있어야 합니다.",
                    )
                ) from exc
            if bad:
                raise UserFileError(
                    tr(
                        "Dữ liệu hiện có vi phạm ràng buộc khóa ngoại (có giá trị không khớp bảng cha).",
                        "The existing rows break this relationship (some values are missing in the parent table).",
                        "기존 데이터가 이 관계에 맞지 않습니다(상위 테이블에 없는 값이 있음).",
                    )
                )
            if is_right is not None and not is_right():
                raise UserFileError(tr("Không sửa được cấu trúc bảng này.", "The structure of this table cannot be changed.", "이 테이블 구조는 변경할 수 없습니다."))

    def add_column(
        self,
        table: str,
        col_name: str,
        col_type: str = "TEXT",
        *,
        not_null: bool = False,
        default_val: str | None = None,
    ) -> None:
        qt = safe_ident(table)
        qc = safe_ident(col_name)
        allowed = {"TEXT", "INTEGER", "REAL", "NUMERIC", "BLOB", "DATE"}
        clean_type = col_type.strip().upper()
        if clean_type not in allowed:
            raise ValueError(f"Kiểu dữ liệu không hỗ trợ: {col_type!r}")
        clause = f"{clean_type}"
        has_dflt = default_val is not None and str(default_val).strip() != ""
        if not_null and not has_dflt:
            dflt_sql = "0" if clean_type in ("INTEGER", "REAL", "NUMERIC") else "''"
            clause += f" NOT NULL DEFAULT {dflt_sql}"
        else:
            if not_null:
                clause += " NOT NULL"
            if has_dflt:
                raw_d = str(default_val).strip()
                if clean_type in ("INTEGER", "REAL", "NUMERIC"):
                    try:
                        float(raw_d)
                        clause += f" DEFAULT {raw_d}"
                    except ValueError:
                        esc = raw_d.replace("'", "''")
                        clause += f" DEFAULT '{esc}'"
                else:
                    esc = raw_d.replace("'", "''")
                    clause += f" DEFAULT '{esc}'"
        self.conn.execute(f"ALTER TABLE {qt} ADD COLUMN {qc} {clause}")
        self.conn.commit()

    def table_foreign_keys(self, table: str) -> dict[str, tuple[str, str]]:
        """Return mapping {from_col: (to_table, to_col)} for active table foreign keys."""
        qt = safe_ident(table)
        out: dict[str, tuple[str, str]] = {}
        for r in self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall():
            fc = str(r["from"] or "")
            tt = str(r["table"] or "")
            tc = self._parent_col(dict(r))
            if fc and tt:
                out[fc] = (tt, tc)
        return out

    def fk_lookup_options(self, parent_table: str, parent_col: str, limit: int = 200) -> list[tuple[Any, str]]:
        """Return [(key_value, 'key — display_label'), ...] for Access 16 Form View FK lookup combos."""
        qt = safe_ident(parent_table)
        qp = safe_ident(parent_col)
        cols = self.table_columns(parent_table)
        label_col = ""
        for c in cols:
            cn = str(c["name"])
            if cn != parent_col and ("TEXT" in str(c["type"]).upper() or not str(c["type"]).strip()):
                label_col = cn
                break
        if not label_col:
            for c in cols:
                if str(c["name"]) != parent_col:
                    label_col = str(c["name"])
                    break
        lim = max(1, min(1000, int(limit)))
        if label_col:
            ql = safe_ident(label_col)
            rows = self.conn.execute(f"SELECT {qp}, {ql} FROM {qt} ORDER BY {qp} LIMIT ?", (lim,)).fetchall()
            return [(r[0], f"{r[0]} — {r[1]}" if r[1] is not None and str(r[1]).strip() else str(r[0])) for r in rows]
        rows = self.conn.execute(f"SELECT {qp} FROM {qt} ORDER BY {qp} LIMIT ?", (lim,)).fetchall()
        return [(r[0], str(r[0])) for r in rows]

    def build_visual_query_sql(
        self,
        table: str,
        columns: list[str] | None = None,
        *,
        where_col: str = "",
        where_op: str = "=",
        where_val: str = "",
        order_col: str = "",
        order_desc: bool = False,
        limit: int = 100,
    ) -> str:
        """Build a safe, Access 16 Visual Query Designer SELECT SQL statement."""
        qt = safe_ident(table)
        valid_cols = {str(c["name"]) for c in self.table_columns(table)}
        chosen = [c for c in (columns or []) if c in valid_cols]
        sel_sql = ", ".join(safe_ident(c) for c in chosen) if chosen else "*"
        sql = f"SELECT {sel_sql} FROM {qt}"
        wcol = where_col.strip()
        wop = where_op.strip().upper()
        allowed_ops = {"=", "!=", ">", ">=", "<", "<=", "LIKE", "IS NULL", "IS NOT NULL"}
        if wcol and wcol in valid_cols and wop in allowed_ops:
            qw = safe_ident(wcol)
            if wop in ("IS NULL", "IS NOT NULL"):
                sql += f" WHERE {qw} {wop}"
            else:
                raw_v = str(where_val)
                if wop == "LIKE" and "%" not in raw_v:
                    raw_v = f"%{raw_v}%"
                ctype = next(str(c["type"]) for c in self.table_columns(table) if c["name"] == wcol)
                number = parse_number(raw_v) if wop != "LIKE" and number_kind(ctype) else None
                if number is not None:
                    sql += f" WHERE {qw} {wop} {number}"
                else:
                    esc = raw_v.replace("'", "''")
                    sql += f" WHERE {qw} {wop} '{esc}'"
        ocol = order_col.strip()
        if ocol and ocol in valid_cols:
            direction = "DESC" if order_desc else "ASC"
            sql += f" ORDER BY {safe_ident(ocol)} {direction}"
        lim = max(1, min(10000, int(limit)))
        sql += f" LIMIT {lim}"
        return sql

    def rename_column(self, table: str, old_col: str, new_col: str) -> None:
        qt = safe_ident(table)
        qo = safe_ident(old_col)
        qn = safe_ident(new_col)
        self.conn.execute(f"ALTER TABLE {qt} RENAME COLUMN {qo} TO {qn}")
        self.conn.commit()

    def drop_column(self, table: str, col_name: str) -> None:
        qt = safe_ident(table)
        cols = self.table_columns(table)
        target = next((c for c in cols if str(c["name"]) == col_name.strip()), None)
        if target is None:
            raise ValueError(f"Cột {col_name!r} không tồn tại trong bảng {table!r}")
        if target["pk"]:
            raise ValueError("Không thể xóa cột khóa chính (Primary Key).")
        if len(cols) <= 1:
            raise ValueError("Bảng phải giữ lại ít nhất 1 cột.")
        qc = safe_ident(col_name)
        self.conn.execute(f"ALTER TABLE {qt} DROP COLUMN {qc}")
        self.conn.commit()

    def create_index(self, table: str, col_name: str, *, unique: bool = False) -> str:
        qt = safe_ident(table)
        qc = safe_ident(col_name)
        idx_name = f"idx_{table.strip()}_{col_name.strip()}"
        qi = safe_ident(idx_name)
        uniq = "UNIQUE " if unique else ""
        self.conn.execute(f"CREATE {uniq}INDEX IF NOT EXISTS {qi} ON {qt} ({qc})")
        self.conn.commit()
        return idx_name

    def list_indexes(self, table: str) -> list[str]:
        qt = safe_ident(table)
        return [str(r["name"]) for r in self.conn.execute(f"PRAGMA index_list({qt})").fetchall()]

    def drop_index(self, idx_name: str) -> bool:
        clean = idx_name.strip()
        if not clean or clean.startswith("sqlite_autoindex_"):
            return False
        qi = safe_ident(clean)
        self.conn.execute(f"DROP INDEX IF EXISTS {qi}")
        self.conn.commit()
        return True

    def select_table_with_rowid(
        self, table: str, filter_text: str = "", sort_col: str = "", sort_desc: bool = False
    ) -> tuple[list[str], list[int | None], list[list[Any]]]:
        """All rows with their keys. The key is ``None`` in tables without one; such rows can only be read."""
        qt = safe_ident(table)
        order_clause = ""
        if sort_col:
            valid_cols = {str(c["name"]) for c in self.table_columns(table)}
            if sort_col in valid_cols:
                direction = "DESC" if sort_desc else "ASC"
                order_clause = f" ORDER BY {safe_ident(sort_col)} {direction}"
        cur = self.conn.execute(f"SELECT {self._row_key(table) or 'NULL'} AS __hms_rowid__, * FROM {qt}{order_clause}")
        all_cols = [d[0] for d in (cur.description or ())]
        cols = all_cols[1:]
        raw_rows = cur.fetchall()
        needle = filter_text.strip().lower()
        number = parse_number(needle) if needle else None
        rowids: list[int | None] = []
        rows: list[list[Any]] = []
        for r in raw_rows:
            vals = list(r)[1:]
            if needle and not any(needle in str("" if v is None else v).lower() or (number is not None and v == number) for v in vals):
                continue
            rowids.append(r[0])
            rows.append(vals)
        return cols, rowids, rows

    def _row_key(self, table: str) -> str | None:
        """The name under which SQLite gives the row number, or ``None`` if the table has none."""
        taken = {str(c["name"]).lower() for c in self.table_columns(table)}
        key = next((k for k in ("rowid", "_rowid_", "oid") if k not in taken), None)
        try:
            self.conn.execute(f"SELECT {key} FROM {safe_ident(table)} LIMIT 0")
        except sqlite3.OperationalError:
            return None
        return key

    def _where_row(self, table: str) -> str:
        key = self._row_key(table)
        if key is None:
            raise UserFileError(tr("Bảng này chỉ xem được.", "This table can only be viewed.", "이 테이블은 보기만 가능합니다."))
        return f"WHERE {key} = ?"

    def _coerce_value(self, table: str, col_name: str, value: Any, *, replaces: Any = None) -> Any:
        if not isinstance(value, str):
            return value
        if not value.strip() and col_name in self.table_foreign_keys(table):
            return None
        ctype = next((str(c["type"]) for c in self.table_columns(table) if c["name"] == col_name), "")
        # The user edits 1.125 as the grid shows it: there the dot is a decimal in every language
        shown_with_dot = isinstance(replaces, float) and decimal_mark(str(replaces)) is None
        return typed_value(value, ctype, col_name, "." if shown_with_dot else None)

    def fetch_row(self, table: str, rowid: int) -> dict[str, Any]:
        row = self.conn.execute(f"SELECT * FROM {safe_ident(table)} {self._where_row(table)}", (rowid,)).fetchone()
        return dict(row) if row is not None else {}

    def update_cell(self, table: str, rowid: int, col_name: str, value: Any) -> None:
        self.update_row(table, rowid, {col_name: value})

    def update_row(self, table: str, rowid: int, values: dict[str, Any]) -> None:
        if not values:
            return
        old = self.fetch_row(table, rowid)
        assignments = ", ".join(f"{safe_ident(k)} = ?" for k in values)
        params = [self._coerce_value(table, k, v, replaces=old.get(k)) for k, v in values.items()]
        params.append(int(rowid))
        with self.conn:
            self.conn.execute(f"UPDATE {safe_ident(table)} SET {assignments} {self._where_row(table)}", params)

    def insert_row(self, table: str, values: dict[str, str]) -> int:
        """Add a row from typed text. Empty fields get the default of the column."""
        given: dict[str, Any] = {}
        for c in self.table_columns(table):
            name = str(c["name"])
            text = values.get(name, "")
            if text.strip() or (c["notnull"] and c["dflt_value"] is None and not c["pk"]):
                given[name] = self._coerce_value(table, name, text)
        names = ", ".join(safe_ident(k) for k in given)
        what = f"({names}) VALUES ({', '.join('?' for _ in given)})" if given else "DEFAULT VALUES"
        with self.conn:
            cur = self.conn.execute(f"INSERT INTO {safe_ident(table)} {what}", list(given.values()))
        return int(cur.lastrowid or 0)

    def delete_row(self, table: str, rowid: int) -> None:
        qt = safe_ident(table)
        with self.conn:
            self.conn.execute(f"DELETE FROM {qt} {self._where_row(table)}", (int(rowid),))

    def duplicate_row(self, table: str, rowid: int) -> int:
        """Clone an existing row (omitting auto-increment integer PK) and return new rowid."""
        qt = safe_ident(table)
        cols = self.table_columns(table)
        copy_cols = [str(c["name"]) for c in cols if not (c["pk"] and "INT" in str(c["type"]).upper())]
        if not copy_cols:
            raise ValueError("Bảng chỉ có cột khóa chính tự tăng, không thể nhân bản trực tiếp.")
        cols_sql = ", ".join(safe_ident(c) for c in copy_cols)
        cur = self.conn.execute(
            f"INSERT INTO {qt} ({cols_sql}) SELECT {cols_sql} FROM {qt} {self._where_row(table)}",
            (int(rowid),),
        )
        self.conn.commit()
        return int(cur.lastrowid or 0)

    def export_sql_dump(self, dest: Path) -> int:
        """Export full SQLite schema and data statements to a UTF-8 ``.sql`` script."""
        dest.parent.mkdir(parents=True, exist_ok=True)
        lines = list(self.conn.iterdump())
        write_text_file(dest, "\n".join(lines) + "\n")
        return len(lines)

    def import_sql_script(self, path: Path) -> int:
        """Execute a UTF-8 ``.sql`` script file into the active database and return statement count.

        After an error the database is as it was before.
        """
        sql_text = path.read_text(encoding="utf-8-sig")
        stmts = [s.strip() for s in sql_text.split(";") if s.strip()]
        # A dump of HMS-EDATA creates the tables for queries, forms and reports that every database here has
        own = "|".join(_META_TABLES)
        sql_text = re.sub(rf'^CREATE TABLE "?({own})"?(?=\s*\()', r"CREATE TABLE IF NOT EXISTS \1", sql_text, flags=re.M)
        sql_text = re.sub(rf'^INSERT INTO "?({own})"?(?=[\s(])', r"INSERT OR REPLACE INTO \1", sql_text, flags=re.M)
        try:
            with self._all_or_nothing():
                self.conn.executescript(sql_text)
                self.conn.commit()
        except sqlite3.Error as exc:
            if not re.search(r"FOREIGN KEY|no such table: main\.", str(exc)):
                raise
            # Dumps list tables by name, so child rows can come before their parents: check at the end instead
            with self._all_or_nothing():
                self.conn.execute("PRAGMA foreign_keys = OFF")
                self.conn.executescript(sql_text)
                self.conn.commit()
                if self.conn.execute("PRAGMA foreign_key_check").fetchone() is not None:
                    raise
        return len(stmts)

    def find_replace_in_table(self, table: str, col_name: str, needle: str, repl: str) -> int:
        """Safely replace ``needle`` with ``repl`` inside ``table.col_name`` using bound SQLite parameters."""
        if not needle:
            return 0
        qt = safe_ident(table)
        qc = safe_ident(col_name)
        cur = self.conn.execute(
            f"UPDATE {qt} SET {qc} = REPLACE({qc}, ?, ?) WHERE instr(COALESCE({qc}, ''), ?) > 0",
            (needle, repl, needle),
        )
        self.conn.commit()
        return int(cur.rowcount or 0)

    def drop_table(self, table: str) -> None:
        qt = safe_ident(table)
        self.conn.execute(f"DROP TABLE IF EXISTS {qt}")
        self.conn.commit()

    def rename_table(self, old_name: str, new_name: str) -> None:
        qo = safe_ident(old_name)
        qn = safe_ident(new_name)
        self.conn.execute(f"ALTER TABLE {qo} RENAME TO {qn}")
        self.conn.execute("UPDATE _hms_forms SET source_table = ? WHERE source_table = ?", (new_name.strip(), old_name.strip()))
        self.conn.commit()

    def duplicate_table(self, src_table: str, dst_table: str) -> int:
        """Clone table structure (columns, PK, types, defaults) and all rows to ``dst_table``."""
        qs = safe_ident(src_table)
        qd = safe_ident(dst_table)
        cols = self.table_columns(src_table)
        if not cols:
            raise ValueError(f"Bảng nguồn không tồn tại: {src_table!r}")
        col_defs: list[str] = []
        pk_cols = [c for c in cols if c["pk"]]
        for c in cols:
            parts = [safe_ident(str(c["name"])), str(c["type"] or "TEXT")]
            if c["pk"] and len(pk_cols) == 1:
                parts.append("PRIMARY KEY")
                if "INT" in str(c["type"] or "").upper():
                    parts.append("AUTOINCREMENT")
            if c["notnull"] and not c["pk"]:
                parts.append("NOT NULL")
            if c["dflt_value"] is not None:
                parts.append(f"DEFAULT {c['dflt_value']}")
            col_defs.append(" ".join(parts))
        if len(pk_cols) > 1:
            pk_list = ", ".join(safe_ident(str(c["name"])) for c in sorted(pk_cols, key=lambda x: x["pk"]))
            col_defs.append(f"PRIMARY KEY ({pk_list})")
        self.conn.execute(f"CREATE TABLE {qd} ({', '.join(col_defs)})")
        col_names = ", ".join(safe_ident(str(c["name"])) for c in cols)
        cur = self.conn.execute(f"INSERT INTO {qd} ({col_names}) SELECT {col_names} FROM {qs}")
        self.conn.commit()
        return int(cur.rowcount or 0)

    def compact_and_repair(self) -> str:
        self.conn.commit()
        self.conn.execute("VACUUM")
        row = self.conn.execute("PRAGMA integrity_check").fetchone()
        return str(row[0] if row else "ok")

    def export_table_xlsx(self, table: str, dest: Path) -> int:
        import openpyxl

        cols, rows = self.execute_sql(f"SELECT * FROM {safe_ident(table)}")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = _sheet_name(table)
        ws.append([_cell(c) for c in cols])
        for r in rows:
            ws.append([_cell(v) for v in r])
        dest.parent.mkdir(parents=True, exist_ok=True)
        with atomic_path(dest) as tmp:
            wb.save(tmp)
        wb.close()
        return len(rows)

    def table_column_totals(
        self, table: str, filter_text: str = "", *, shown: tuple[list[str], list[list[Any]]] | None = None
    ) -> list[str]:
        """Totals of the rows that pass the filter, or of the rows in ``shown``."""
        if shown is None:
            cols, _rowids, rows = self.select_table_with_rowid(table, filter_text)
        else:
            cols, rows = shown
        if not cols:
            return []
        col_meta = {str(c["name"]): c for c in self.table_columns(table)}
        fk_cols = {str(r["from"]) for r in self.conn.execute(f"PRAGMA foreign_key_list({safe_ident(table)})").fetchall()}
        totals: list[str] = []
        for ci, cname in enumerate(cols):
            meta = col_meta.get(cname) or {}
            ctype = str(meta.get("type") or "").upper()
            is_key = bool(meta.get("pk")) or (cname in fk_cols)
            if ci == 0:
                totals.append(f"Σ ({len(rows)})")
                continue
            if not is_key and any(k in ctype for k in ("INT", "REAL", "NUM", "FLOAT", "DOUBLE")):
                acc = 0.0
                has_num = False
                for r in rows:
                    v = r[ci] if ci < len(r) else None
                    if isinstance(v, (int, float)):
                        acc += float(v)
                        has_num = True
                if has_num:
                    totals.append(f"{int(acc):,}" if acc.is_integer() else f"{acc:,.2f}")
                    continue
            totals.append("")
        return totals

    def read_sql(self, sql_text: str) -> tuple[list[str], list[list[Any]]]:
        """Run the SQL stored in a report, which must not change anything."""
        self.conn.commit()
        self.conn.execute("PRAGMA query_only = ON")
        try:
            return self.execute_sql(sql_text)
        finally:
            self.conn.execute("PRAGMA query_only = OFF")

    def execute_sql(self, sql_text: str) -> tuple[list[str], list[list[Any]]]:
        cur = self.conn.execute(sql_text)
        if cur.description is not None:
            cols = [d[0] for d in cur.description]
            rows = [list(r) for r in cur.fetchall()]
            self.conn.commit()  # INSERT ... RETURNING also gives rows
            return cols, rows
        self.conn.commit()
        return ["rowcount"], [[cur.rowcount]]

    @staticmethod
    def extract_sql_parameters(sql_text: str) -> list[str]:
        """Extract Access-style ``[ParamName]`` placeholders outside string quotes, in order."""
        params: list[str] = []
        seen: set[str] = set()
        in_sq = False
        in_dq = False
        i = 0
        n = len(sql_text)
        while i < n:
            ch = sql_text[i]
            if ch == "'" and not in_dq:
                in_sq = not in_sq
            elif ch == '"' and not in_sq:
                in_dq = not in_dq
            elif ch == "[" and not in_sq and not in_dq:
                end = sql_text.find("]", i + 1)
                if end > i + 1:
                    name = sql_text[i + 1 : end].strip()
                    if name and "\n" not in name and "[" not in name and name not in seen:
                        seen.add(name)
                        params.append(name)
                    i = end
            i += 1
        return params

    @staticmethod
    def _coerce_param_value(raw: Any) -> Any:
        if not isinstance(raw, str):
            return raw
        s = raw.strip()
        if not s:
            return ""
        if len(s) > 1 and s[0] == "0" and s[1].isdigit():
            return s
        try:
            return int(s)
        except ValueError:
            try:
                return float(s)
            except ValueError:
                return s

    def execute_parameterized_sql(self, sql_text: str, params: dict[str, Any]) -> tuple[list[str], list[list[Any]]]:
        """Bind Access-style ``[ParamName]`` placeholders safely as SQLite ``?`` parameters."""
        bound: list[Any] = []
        out: list[str] = []
        in_sq = False
        in_dq = False
        i = 0
        n = len(sql_text)
        while i < n:
            ch = sql_text[i]
            if ch == "'" and not in_dq:
                in_sq = not in_sq
                out.append(ch)
            elif ch == '"' and not in_sq:
                in_dq = not in_dq
                out.append(ch)
            elif ch == "[" and not in_sq and not in_dq:
                end = sql_text.find("]", i + 1)
                if end > i + 1:
                    name = sql_text[i + 1 : end].strip()
                    if name in params:
                        out.append("?")
                        bound.append(self._coerce_param_value(params[name]))
                        i = end + 1
                        continue
                out.append(ch)
            else:
                out.append(ch)
            i += 1
        cur = self.conn.execute("".join(out), bound)
        if cur.description is not None:
            cols = [d[0] for d in cur.description]
            rows = [list(r) for r in cur.fetchall()]
            return cols, rows
        self.conn.commit()
        return ["rowcount"], [[cur.rowcount]]

    def list_saved(self, kind: str) -> list[dict[str, Any]]:
        tbl = {"queries": "_hms_queries", "forms": "_hms_forms", "reports": "_hms_reports"}[kind]
        return [dict(r) for r in self.conn.execute(f"SELECT * FROM {tbl} ORDER BY name").fetchall()]

    def save_query(self, name: str, sql_text: str) -> None:
        self.conn.execute("INSERT OR REPLACE INTO _hms_queries(name, sql_text) VALUES (?,?)", (name, sql_text))
        self.conn.commit()

    def rename_saved_query(self, old_name: str, new_name: str) -> bool:
        """Rename a saved SQL query inside _hms_queries."""
        on, nn = old_name.strip(), new_name.strip()
        if not on or not nn or on == nn:
            return False
        cur = self.conn.execute("UPDATE _hms_queries SET name = ? WHERE name = ?", (nn, on))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def delete_saved_query(self, name: str) -> bool:
        cur = self.conn.execute("DELETE FROM _hms_queries WHERE name = ?", (name,))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def save_report(self, name: str, source_sql: str, title: str = "") -> None:
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_reports(name, source_sql, title) VALUES (?,?,?)",
            (name.strip(), source_sql.strip(), title.strip() or name.strip()),
        )
        self.conn.commit()

    def rename_saved_report(self, old_name: str, new_name: str) -> bool:
        """Rename a saved report inside _hms_reports."""
        on, nn = old_name.strip(), new_name.strip()
        if not on or not nn or on == nn:
            return False
        cur = self.conn.execute("UPDATE _hms_reports SET name = ? WHERE name = ?", (nn, on))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def column_quick_stats(self, table: str, col_name: str, filter_text: str = "") -> dict[str, Any]:
        """Compute live Access-style column quick summary (count, distinct, sum, avg, min, max)."""
        cols, _rids, rows = self.select_table_with_rowid(table, filter_text)
        if col_name not in cols:
            return {"column": col_name, "count": 0, "non_null": 0, "distinct": 0}
        ci = cols.index(col_name)
        vals = [r[ci] for r in rows if ci < len(r)]
        non_empty = [v for v in vals if v is not None and str(v).strip() != ""]
        distinct = len({str(v) for v in non_empty})
        nums: list[float] = []
        for v in non_empty:
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                nums.append(float(v))
            else:
                try:
                    nums.append(float(str(v).replace(",", "")))
                except ValueError:
                    pass
        out: dict[str, Any] = {
            "column": col_name,
            "count": len(vals),
            "non_null": len(non_empty),
            "distinct": distinct,
        }
        if nums and len(nums) == len(non_empty):
            out["sum"] = sum(nums)
            out["avg"] = sum(nums) / len(nums)
            out["min"] = min(nums)
            out["max"] = max(nums)
        return out

    def delete_saved_report(self, name: str) -> bool:
        cur = self.conn.execute("DELETE FROM _hms_reports WHERE name = ?", (name,))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def save_form(self, name: str, source_table: str, layout: dict[str, Any] | None = None) -> None:
        """Persist a named Access-style data-entry form definition into _hms_forms."""
        nm = name.strip()
        src = source_table.strip()
        if not nm or not src:
            raise ValueError("Form name and source table are required")
        payload = json.dumps(layout or {}, ensure_ascii=False)
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_forms(name, source_table, layout_json) VALUES (?,?,?)",
            (nm, src, payload),
        )
        self.conn.commit()

    def get_form(self, name: str) -> dict[str, Any] | None:
        row = self.conn.execute(
            "SELECT name, source_table, layout_json FROM _hms_forms WHERE name = ?",
            (name.strip(),),
        ).fetchone()
        if row is None:
            return None
        try:
            layout = json.loads(str(row["layout_json"] or "{}"))
        except Exception:
            layout = {}
        return {"name": str(row["name"]), "source_table": str(row["source_table"]), "layout": layout}

    def rename_saved_form(self, old_name: str, new_name: str) -> bool:
        """Rename a saved form inside _hms_forms."""
        on, nn = old_name.strip(), new_name.strip()
        if not on or not nn or on == nn:
            return False
        cur = self.conn.execute("UPDATE _hms_forms SET name = ? WHERE name = ?", (nn, on))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def delete_saved_form(self, name: str) -> bool:
        cur = self.conn.execute("DELETE FROM _hms_forms WHERE name = ?", (name.strip(),))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    def list_views(self) -> list[str]:
        """List user-defined SQLite VIEW objects."""
        rows = self.conn.execute(
            "SELECT name FROM sqlite_master WHERE type='view' AND name NOT LIKE 'sqlite_%' ORDER BY name"
        ).fetchall()
        return [str(r[0]) for r in rows]

    def get_view_sql(self, name: str) -> str:
        row = self.conn.execute(
            "SELECT sql FROM sqlite_master WHERE type='view' AND name = ?",
            (name.strip(),),
        ).fetchone()
        return str(row[0] or "") if row is not None else ""

    def create_view(self, name: str, select_sql: str) -> str:
        """Create or replace a real SQLite VIEW backed by ``select_sql``."""
        qv = safe_ident(name)
        body = select_sql.strip().rstrip(";")
        if not body:
            raise ValueError("SELECT statement is required for CREATE VIEW")
        # Strip optional CREATE VIEW prefix if caller pasted full DDL
        m = re.match(r"^\s*CREATE\s+VIEW\s+(?:IF\s+NOT\s+EXISTS\s+)?\S+\s+AS\s+(.+)$", body, flags=re.I | re.S)
        if m:
            body = m.group(1).strip()
        with self._transaction():  # wrong SQL must not cost the view that was there
            self.conn.execute(f"DROP VIEW IF EXISTS {qv}")
            self.conn.execute(f"CREATE VIEW {qv} AS {body}")
        return name.strip()

    def drop_view(self, name: str) -> bool:
        if name.strip() not in self.list_views():
            return False
        self.conn.execute(f"DROP VIEW IF EXISTS {safe_ident(name)}")
        self.conn.commit()
        return True

    def update_view(self, name: str, select_sql: str) -> str:
        """Atomically update an existing SQLite VIEW definition, preserving old view on SQL error."""
        clean_name = name.strip()
        old_ddl = self.get_view_sql(clean_name)
        body = select_sql.strip().rstrip(";")
        if not body:
            raise ValueError("SELECT statement is required for UPDATE VIEW")
        m = re.match(r"^\s*CREATE\s+VIEW\s+(?:IF\s+NOT\s+EXISTS\s+)?\S+\s+AS\s+(.+)$", body, flags=re.I | re.S)
        if m:
            body = m.group(1).strip()
        qv = safe_ident(clean_name)
        try:
            self.conn.execute(f"DROP VIEW IF EXISTS {qv}")
            self.conn.execute(f"CREATE VIEW {qv} AS {body}")
            self.conn.commit()
            return clean_name
        except Exception:
            if old_ddl:
                try:
                    self.conn.execute(old_ddl)
                    self.conn.commit()
                except Exception:
                    pass
            raise

    def list_triggers(self) -> list[dict[str, str]]:
        """List all user-defined SQLite triggers in the database."""
        rows = self.conn.execute(
            "SELECT name, tbl_name, sql FROM sqlite_master WHERE type='trigger' AND name NOT LIKE 'sqlite_%' ORDER BY name"
        ).fetchall()
        return [{"name": str(r[0]), "table": str(r[1] or ""), "sql": str(r[2] or "")} for r in rows]

    def create_trigger(
        self,
        name: str,
        table: str,
        timing: str,
        event: str,
        body_sql: str,
    ) -> str:
        """Create a SQLite trigger (timing: BEFORE|AFTER, event: INSERT|UPDATE|DELETE)."""
        t_clean = timing.strip().upper()
        if t_clean not in ("BEFORE", "AFTER"):
            raise ValueError(f"Unsupported trigger timing: {timing}")
        e_clean = event.strip().upper()
        if e_clean not in ("INSERT", "UPDATE", "DELETE"):
            raise ValueError(f"Unsupported trigger event: {event}")
        body = body_sql.strip().rstrip(";")
        if not body:
            raise ValueError("Trigger SQL body is required")
        q_trig = safe_ident(name)
        q_tbl = safe_ident(table)
        self.conn.execute(f"DROP TRIGGER IF EXISTS {q_trig}")
        self.conn.execute(f"CREATE TRIGGER {q_trig} {t_clean} {e_clean} ON {q_tbl} BEGIN {body}; END")
        self.conn.commit()
        return name.strip()

    def drop_trigger(self, name: str) -> bool:
        existing = {t["name"] for t in self.list_triggers()}
        if name.strip() not in existing:
            return False
        self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(name)}")
        self.conn.commit()
        return True

    def query_child_records(self, parent_table: str, parent_pk_val: Any) -> list[dict[str, Any]]:
        """Access 16 Subdatasheet helper: fetch related child rows across all FK relationships referencing parent_table."""
        rels = self.list_relationships()
        results: list[dict[str, Any]] = []
        for rel in rels:
            if str(rel.get("to_table") or "").lower() != parent_table.strip().lower():
                continue
            child_tbl = str(rel.get("from_table") or "")
            fk_col = str(rel.get("from_col") or "")
            if not child_tbl or not fk_col:
                continue
            q_child = safe_ident(child_tbl)
            q_fk = safe_ident(fk_col)
            cur = self.conn.execute(f"SELECT * FROM {q_child} WHERE {q_fk} = ? LIMIT 100", (parent_pk_val,))
            cols = [d[0] for d in (cur.description or [])]
            rows = [list(r) for r in cur.fetchall()]
            results.append({"child_table": child_tbl, "fk_col": fk_col, "cols": cols, "rows": rows})
        return results

    def export_rows_to_csv(self, cols: list[str], rows: list[list[Any]], dest: Path) -> int:
        dest.parent.mkdir(parents=True, exist_ok=True)
        with atomic_path(dest) as tmp, tmp.open("w", encoding="utf-8-sig", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(cols)
            for r in rows:
                w.writerow(["" if v is None else _cell(v) for v in r])
        return len(rows)

    def export_rows_to_xlsx(self, cols: list[str], rows: list[list[Any]], dest: Path, sheet_name: str = "QueryResult") -> int:
        import openpyxl

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = _sheet_name(sheet_name)
        ws.append([_cell(c) for c in cols])
        for r in rows:
            ws.append([_cell(v) for v in r])
        dest.parent.mkdir(parents=True, exist_ok=True)
        with atomic_path(dest) as tmp:
            wb.save(tmp)
        wb.close()
        return len(rows)

    @staticmethod
    def _infer_column_types(num_cols: int, rows: list[list[Any]]) -> list[tuple[str, str | None]]:
        """SQLite type (INTEGER / REAL / TEXT) and decimal mark of every column. What may be a code stays TEXT."""

        def kind(value: Any, mark: str | None) -> str:
            if isinstance(value, str):
                s = value.strip()
                # Phone numbers and codes: '0909111222', '84 909 111 222'
                number = None if re.match(r"0\d|.*\s", s) else parse_number(s, mark)
                if isinstance(number, int):
                    return "INTEGER" if abs(number) < 2**63 else "TEXT"
                return "TEXT" if number is None else "REAL"
            if isinstance(value, bool) or not isinstance(value, (int, float)) or abs(value) == float("inf") or value != value:
                return "TEXT"
            return "INTEGER" if value == int(value) and abs(value) < 2**63 else "REAL"

        out: list[tuple[str, str | None]] = []
        for ci in range(num_cols):
            values = [r[ci] for r in rows if ci < len(r) and r[ci] is not None and str(r[ci]).strip()]
            mark = common_decimal_mark(values)
            kinds = {kind(v, mark) for v in values}
            out.append(("TEXT" if not kinds or "TEXT" in kinds else "REAL" if "REAL" in kinds else "INTEGER", mark))
        return out

    @staticmethod
    def _import_names(heads: list[Any]) -> list[str]:
        """The headings as column names: unchanged, but each one only once."""
        seen = {"_rowid_id"}
        names: list[str] = []
        for i, head in enumerate(heads):
            base = " ".join(str("" if head is None else head).replace("\0", "").split()) or f"Col{i + 1}"
            name = base
            k = 1
            while name.casefold() in seen:
                name = f"{base}_{k}"
                k += 1
            seen.add(name.casefold())
            names.append(name)
        return names

    def import_xlsx_or_csv(self, path: Path, table_name: str, *, append: bool = False) -> int:
        """Import into a new table, in place of an existing one, or (``append``) to the end of it."""
        if path.suffix.lower() == ".csv":
            all_r: list[list[Any]] = list(read_csv_rows(path))
        else:
            import openpyxl

            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            all_r = [list(x) for x in wb.active.iter_rows(values_only=True)]
            wb.close()
        if not all_r:
            return 0
        width = max(len(r) for r in all_r)
        heads = [*all_r[0], *[None] * (width - len(all_r[0]))]
        while heads and heads[-1] is None and all(len(r) < len(heads) or r[len(heads) - 1] in (None, "") for r in all_r):
            heads.pop()
        return self._import_rows(table_name, heads, all_r[1:], append=append)

    def _import_rows(self, table: str, heads: list[Any], rows: list[list[Any]], *, append: bool) -> int:
        """Write all rows or, after any error, none."""
        if not heads:
            return 0
        kinds = self._infer_column_types(len(heads), rows)
        qt = safe_ident(table)
        existing = next((t for t in self.list_tables() if t.casefold() == table.casefold()), None)
        if append and existing:
            columns = {str(c["name"]).casefold(): c for c in self.table_columns(existing)}
            wanted = [" ".join(str(h or "").split()) for h in heads]
            unknown = [h or "?" for h in wanted if h.casefold() not in columns]
            if unknown:
                raise UserFileError(
                    tr(
                        f"Bảng '{existing}' không có cột: {', '.join(unknown)}. Tiêu đề trong tệp phải trùng tên cột.",
                        f"Table '{existing}' has no column: {', '.join(unknown)}. The headings in the file must be the column names.",
                        f"'{existing}' 테이블에 없는 열: {', '.join(unknown)}. 파일의 머리글은 열 이름과 같아야 합니다.",
                    )
                )
            targets = [columns[h.casefold()] for h in wanted]
            names = [str(c["name"]) for c in targets]
        else:
            names = self._import_names(heads)

        def convert(i: int, raw: Any) -> Any:
            ctype, mark = kinds[i]
            if append and existing:
                if raw is None or isinstance(raw, (int, float)):
                    return raw
                return typed_value(str(raw), str(targets[i]["type"]), names[i], mark)
            if raw is None or not str(raw).strip():
                return "" if ctype == "TEXT" else None
            if ctype == "TEXT":
                return str(raw)
            number = parse_number(raw, mark) if isinstance(raw, str) else raw
            return int(number) if ctype == "INTEGER" else float(number)

        values = [[convert(i, r[i] if i < len(r) else None) for i in range(len(names))] for r in rows]
        if existing and not append and (children := self.tables_referring_to(existing)):
            raise UserFileError(
                tr(
                    f"Không thay được bảng '{existing}' vì bảng {', '.join(children)} đang liên kết tới nó.",
                    f"Table '{existing}' cannot be replaced because {', '.join(children)} is linked to it.",
                    f"{', '.join(children)} 테이블이 연결되어 있어 '{existing}' 테이블을 바꿀 수 없습니다.",
                )
            )
        cols_sql = ", ".join(safe_ident(c) for c in names)
        with self._transaction():
            if not (append and existing):
                col_defs = ", ".join(f"{safe_ident(c)} {t}" for c, (t, _) in zip(names, kinds))
                self.conn.execute(f"DROP TABLE IF EXISTS {qt}")
                self.conn.execute(f"CREATE TABLE {qt} (_rowid_id INTEGER PRIMARY KEY AUTOINCREMENT, {col_defs})")
            self.conn.executemany(f"INSERT INTO {qt} ({cols_sql}) VALUES ({', '.join('?' for _ in names)})", values)
        return len(rows)

    def export_table_json(self, table: str, dest: Path) -> int:
        """Export all rows of ``table`` as a UTF-8 JSON array of objects."""
        cols, rows = self.execute_sql(f"SELECT * FROM {safe_ident(table)}")
        records = [{cols[ci]: (r[ci] if ci < len(r) else None) for ci in range(len(cols))} for r in rows]
        dest.parent.mkdir(parents=True, exist_ok=True)
        write_text_file(dest, json.dumps(records, ensure_ascii=False, indent=2, default=_cell) + "\n")
        return len(records)

    def import_json_table(self, path: Path, table_name: str, *, append: bool = False) -> int:
        """Import a JSON array of objects into a typed SQLite table."""
        raw_obj = json.loads(path.read_text(encoding="utf-8-sig"))
        if isinstance(raw_obj, dict):
            records = next((v for v in raw_obj.values() if isinstance(v, list)), [])
        elif isinstance(raw_obj, list):
            records = raw_obj
        else:
            records = []
        dict_rows = [r for r in records if isinstance(r, dict)]
        if not dict_rows:
            return 0
        raw_keys: list[str] = []
        key_seen: set[str] = set()
        for rec in dict_rows:
            for k in rec.keys():
                ks = str(k)
                if ks not in key_seen:
                    key_seen.add(ks)
                    raw_keys.append(ks)
        rows: list[list[Any]] = []
        for rec in dict_rows:
            row_vals: list[Any] = []
            for k in raw_keys:
                v = rec.get(k)
                if isinstance(v, (dict, list)):
                    row_vals.append(json.dumps(v, ensure_ascii=False))
                else:
                    row_vals.append(v)
            rows.append(row_vals)
        return self._import_rows(table_name, raw_keys, rows, append=append)

    def check_integrity(self) -> dict[str, Any]:
        """Run Access 16 / SQLite PRAGMA integrity_check and PRAGMA foreign_key_check."""
        integ = [str(r[0]) for r in self.conn.execute("PRAGMA integrity_check").fetchall()]
        fkv = [dict(r) for r in self.conn.execute("PRAGMA foreign_key_check").fetchall()]
        ok = (integ == ["ok"]) and (len(fkv) == 0)
        return {"ok": ok, "integrity": integ, "fk_violations": fkv}

    def filter_by_selection(
        self,
        table: str,
        column: str,
        value: Any,
        *,
        exclude: bool = False,
        sort_col: str = "",
        sort_desc: bool = False,
    ) -> tuple[list[str], list[int | None], list[list[Any]]]:
        """Access 16 Filter by Selection (=) / Filter Excluding Selection (!=) on a table column."""
        qt = safe_ident(table)
        qc = safe_ident(column)
        cols = [str(c["name"]) for c in self.table_columns(table)]
        if column not in cols:
            raise ValueError(f"Cột {column!r} không tồn tại trong bảng {table!r}")
        order_clause = ""
        if sort_col and sort_col in cols:
            order_clause = f" ORDER BY {safe_ident(sort_col)} {'DESC' if sort_desc else 'ASC'}"
        key = self._row_key(table) or "NULL"
        if value is None or str(value) == "":
            where = f"{qc} IS NOT NULL AND CAST({qc} AS TEXT) != ''" if exclude else f"({qc} IS NULL OR CAST({qc} AS TEXT) = '')"
            cur = self.conn.execute(f"SELECT {key} AS _hms_rowid, * FROM {qt} WHERE {where}{order_clause}")
        else:
            op = "!=" if exclude else "="
            is_number = isinstance(value, (int, float))
            left = qc if is_number else f"CAST({qc} AS TEXT)"
            cur = self.conn.execute(
                f"SELECT {key} AS _hms_rowid, * FROM {qt} WHERE {left} {op} ?{order_clause}",
                (value if is_number else str(value),),
            )
        fetched = cur.fetchall()
        rowids = [r[0] for r in fetched]
        rows = [list(r)[1:] for r in fetched]
        return cols, rowids, rows

    def crosstab_summary(
        self,
        table: str,
        row_col: str,
        col_col: str,
        val_col: str,
        agg: str = "SUM",
    ) -> tuple[list[str], list[list[Any]]]:
        """Access 16 Crosstab Pivot Query grouping by ``row_col`` x distinct ``col_col``."""
        qt = safe_ident(table)
        q_row = safe_ident(row_col)
        q_col = safe_ident(col_col)
        q_val = safe_ident(val_col)
        fn = agg.strip().upper()
        if fn not in ("SUM", "COUNT", "AVG", "MIN", "MAX"):
            fn = "SUM"
        distinct_cols = [
            str(r[0])
            for r in self.conn.execute(f"SELECT DISTINCT CAST({q_col} AS TEXT) FROM {qt} ORDER BY 1").fetchall()
        ]
        if not distinct_cols:
            return [row_col, "Total"], []
        exprs = []
        params: list[Any] = []
        for cv in distinct_cols:
            if fn == "COUNT":
                exprs.append(f"SUM(CASE WHEN CAST({q_col} AS TEXT) = ? THEN 1 ELSE 0 END)")
            else:
                exprs.append(f"{fn}(CASE WHEN CAST({q_col} AS TEXT) = ? THEN CAST({q_val} AS REAL) ELSE NULL END)")
            params.append(cv)
        total_expr = f"COUNT({q_val})" if fn == "COUNT" else f"{fn}(CAST({q_val} AS REAL))"
        sql = f"SELECT {q_row}, {', '.join(exprs)}, {total_expr} FROM {qt} GROUP BY {q_row} ORDER BY {q_row}"
        raw_rows = self.conn.execute(sql, params).fetchall()
        headers = [row_col, *distinct_cols, f"Tổng ({fn})"]
        out_rows: list[list[Any]] = []
        for r in raw_rows:
            row_list = [r[0]]
            for v in list(r)[1:]:
                if v is None:
                    row_list.append(0)
                elif isinstance(v, float) and v.is_integer():
                    row_list.append(int(v))
                elif isinstance(v, float):
                    row_list.append(round(v, 2))
                else:
                    row_list.append(v)
            out_rows.append(row_list)
        return headers, out_rows

    def generate_schema_documenter(self) -> str:
        """Access 16 Database Documenter — structured Markdown schema specification."""
        lines: list[str] = ["# TÀI LIỆU CẤU TRÚC CƠ SỞ DỮ LIỆU (HMS-EDATA)", ""]
        tables = self.list_tables()
        rels = self.list_relationships()
        views = self.list_views()
        integ = self.check_integrity()
        lines.append(
            f"- **Số bảng:** {len(tables)} | **Khóa ngoại:** {len(rels)} | **Views:** {len(views)} | **Toàn vẹn:** {'OK' if integ['ok'] else 'LỖI'}"
        )
        lines.append("")
        for t in tables:
            qt = safe_ident(t)
            cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
            cols = self.table_columns(t)
            idxs = self.list_indexes(t)
            lines.append(f"## Bảng `{t}` ({cnt} bản ghi)")
            lines.append("| Cột | Kiểu | PK | NOT NULL | Mặc định |")
            lines.append("| --- | --- | --- | --- | --- |")
            for c in cols:
                lines.append(
                    f"| `{c['name']}` | {c['type'] or 'TEXT'} | {'✓' if c['pk'] else ''} | {'✓' if c['notnull'] else ''} | {c['dflt_value'] if c['dflt_value'] is not None else ''} |"
                )
            if idxs:
                lines.append(f"- Chỉ mục (Indexes): {', '.join(str(i) for i in idxs)}")
            lines.append("")
        if rels:
            lines.append("## Quan hệ Khóa ngoại (Relationships)")
            for r in rels:
                lines.append(f"- `{r['from_table']}.{r['from_col']}` → `{r['to_table']}.{r['to_col']}`")
            lines.append("")
        if views:
            lines.append("## SQL Views")
            for v in views:
                lines.append(f"- **{v}**: `{self.get_view_sql(v)}`")
            lines.append("")
        return "\n".join(lines)

    def save_to_path(self, dest: Path) -> None:
        """Write the whole database to ``dest``, which keeps its old content until everything was written."""
        dest.parent.mkdir(parents=True, exist_ok=True)
        self.conn.commit()
        if self.db_path is not None and dest.exists() and dest.samefile(self.db_path):
            return
        with atomic_path(dest) as tmp:
            try:
                with closing(sqlite3.connect(str(tmp))) as out:
                    self.conn.backup(out)
                    for name in _META_TABLES:  # nothing of ours in a file that does not use it
                        found = out.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?", (name,)).fetchone()
                        if found and out.execute(f"SELECT 1 FROM {name} LIMIT 1").fetchone() is None:
                            out.execute(f"DROP TABLE {name}")
                    out.commit()
            finally:
                _beside(tmp, "-journal").unlink(missing_ok=True)
            _finish_log(dest)

    # ── Round 18 Access 16 Wizards: Explain Plan, Find Duplicates & Find Unmatched ──

    def explain_query_plan(self, sql_text: str) -> dict[str, Any]:
        """Run SQLite EXPLAIN QUERY PLAN and report full table scans + index hints."""
        clean = sql_text.strip().rstrip(";")
        if not clean:
            return {"steps": [], "full_table_scans": [], "index_hints": []}
        rows = self.conn.execute(f"EXPLAIN QUERY PLAN {clean}").fetchall()
        steps: list[dict[str, Any]] = []
        scans: list[str] = []
        hints: list[str] = []
        for r in rows:
            detail = str(r[3] if len(r) >= 4 else r[-1])
            steps.append(
                {
                    "id": int(r[0]) if len(r) >= 4 else 0,
                    "parent": int(r[1]) if len(r) >= 4 else 0,
                    "detail": detail,
                }
            )
            m = re.match(r"^SCAN\s+(?:TABLE\s+)?([A-Za-z_][A-Za-z0-9_]*)", detail, flags=re.I)
            if m:
                tbl = m.group(1)
                if tbl not in scans:
                    scans.append(tbl)
                    hints.append(f"Cân nhắc tạo chỉ mục (CREATE INDEX) trên bảng '{tbl}' cho cột lọc/JOIN.")
        return {"steps": steps, "full_table_scans": scans, "index_hints": hints}

    def find_duplicates(self, table: str, cols: list[str]) -> tuple[list[str], list[list[Any]]]:
        """Access 16 Find Duplicates Query Wizard returning duplicate key groups (COUNT > 1)."""
        qt = safe_ident(table)
        valid = {str(c["name"]) for c in self.table_columns(table)}
        chosen = [c.strip() for c in cols if c.strip() in valid]
        if not chosen:
            raise ValueError("Cần chọn ít nhất một cột hợp lệ để tìm trùng lặp.")
        qcols = ", ".join(safe_ident(c) for c in chosen)
        sql = f"SELECT {qcols}, COUNT(*) AS SoLanTrung FROM {qt} GROUP BY {qcols} HAVING COUNT(*) > 1 ORDER BY SoLanTrung DESC"
        return self.execute_sql(sql)

    def find_unmatched(
        self,
        left_table: str,
        left_col: str,
        right_table: str,
        right_col: str,
    ) -> tuple[list[str], list[list[Any]]]:
        """Access 16 Find Unmatched Query Wizard returning rows in left_table with no match in right_table."""
        ql = safe_ident(left_table)
        qr = safe_ident(right_table)
        qlc = safe_ident(left_col)
        qrc = safe_ident(right_col)
        if left_col.strip() not in {str(c["name"]) for c in self.table_columns(left_table)}:
            raise ValueError(f"Cột {left_col!r} không thuộc bảng {left_table!r}")
        if right_col.strip() not in {str(c["name"]) for c in self.table_columns(right_table)}:
            raise ValueError(f"Cột {right_col!r} không thuộc bảng {right_table!r}")
        sql = f"SELECT l.* FROM {ql} l LEFT JOIN {qr} r ON l.{qlc} = r.{qrc} WHERE r.{qrc} IS NULL"
        return self.execute_sql(sql)

    # ── Round 19 Access 16 Parity: Schema Diff, Action Query Preview & HTML Report Export ──

    def compare_tables(self, table_a: str, table_b: str) -> dict[str, Any]:
        """Compare schema columns and record counts between two tables."""
        qa = safe_ident(table_a)
        qb = safe_ident(table_b)
        cols_a = {str(c["name"]): str(c["type"] or "TEXT").upper() for c in self.table_columns(table_a)}
        cols_b = {str(c["name"]): str(c["type"] or "TEXT").upper() for c in self.table_columns(table_b)}
        added = [c for c in cols_b if c not in cols_a]
        removed = [c for c in cols_a if c not in cols_b]
        common = [c for c in cols_a if c in cols_b]
        type_changes = [
            {"column": c, "type_a": cols_a[c], "type_b": cols_b[c]}
            for c in common
            if cols_a[c] != cols_b[c]
        ]
        cnt_a = int(self.conn.execute(f"SELECT COUNT(*) FROM {qa}").fetchone()[0])
        cnt_b = int(self.conn.execute(f"SELECT COUNT(*) FROM {qb}").fetchone()[0])
        return {
            "table_a": table_a,
            "table_b": table_b,
            "added_columns": added,
            "removed_columns": removed,
            "common_columns": common,
            "type_changes": type_changes,
            "count_a": cnt_a,
            "count_b": cnt_b,
            "row_delta": cnt_b - cnt_a,
        }

    def preview_action_query(
        self,
        table: str,
        where_clause: str,
        *,
        params: tuple[Any, ...] = (),
        sample_limit: int = 10,
    ) -> dict[str, Any]:
        """Dry-run preview counting and sampling rows matched by a WHERE filter before UPDATE/DELETE."""
        qt = safe_ident(table)
        clean_where = where_clause.strip()
        if ";" in clean_where or "--" in clean_where or "/*" in clean_where:
            raise ValueError("Biểu thức WHERE không được chứa dấu chấm phẩy hoặc chú thích SQL.")
        where_sql = f" WHERE {clean_where}" if clean_where else ""
        matched = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}{where_sql}", params).fetchone()[0])
        cur = self.conn.execute(
            f"SELECT * FROM {qt}{where_sql} LIMIT ?",
            (*params, max(1, min(100, int(sample_limit)))),
        )
        cols = [d[0] for d in (cur.description or [])]
        sample = [list(r) for r in cur.fetchall()]
        return {"table": table, "matched_rows": matched, "columns": cols, "sample_rows": sample}

    def export_query_html(self, sql_text: str, dest: Path, *, title: str = "") -> Path:
        """Execute a SQL SELECT query and export a clean styled UTF-8 HTML report."""
        import html as _html

        headers, rows = self.execute_sql(sql_text)
        rep_title = title.strip() or "Báo cáo Truy vấn HMS-EDATA"
        th_html = "".join(f"<th>{_html.escape(str(h))}</th>" for h in headers)
        tr_chunks: list[str] = []
        for row in rows:
            tds = "".join(f"<td>{_html.escape('' if v is None else str(v))}</td>" for v in row)
            tr_chunks.append(f"<tr>{tds}</tr>")
        body_rows = "\n".join(tr_chunks)
        doc_html = (
            "<!DOCTYPE html>\n<html lang=\"vi\">\n<head>\n<meta charset=\"utf-8\">\n"
            f"<title>{_html.escape(rep_title)}</title>\n"
            "<style>body{font-family:'Segoe UI',sans-serif;margin:24px;color:#0F172A;background:#F8FAFC;}"
            "h1{color:#8B1A87;font-size:20px;margin-bottom:6px;}"
            "p.meta{color:#475569;font-size:13px;margin-top:0;}"
            "table{border-collapse:collapse;width:100%;background:#FFF;box-shadow:0 1px 3px rgba(0,0,0,.08);}"
            "th{background:#8B1A87;color:#FFF;text-align:left;padding:8px 10px;font-size:13px;}"
            "td{border-bottom:1px solid #E2E8F0;padding:7px 10px;font-size:13px;}"
            "tr:nth-child(even) td{background:#F8FAFC;}</style>\n</head>\n<body>\n"
            f"<h1>{_html.escape(rep_title)}</h1>\n"
            f"<p class=\"meta\">Tổng số dòng: {len(rows)} | Cột: {len(headers)}</p>\n"
            f"<table><thead><tr>{th_html}</tr></thead><tbody>\n{body_rows}\n</tbody></table>\n"
            "</body>\n</html>\n"
        )
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(doc_html, encoding="utf-8")
        return out_p

    # ── Round 20 Access 16 Parity: Audit Trail Triggers, Make-Table Action Query & Full-DB XLSX ──

    def _ensure_audit_table(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                action TEXT NOT NULL,
                row_id INTEGER NOT NULL DEFAULT 0,
                changed_at TEXT NOT NULL DEFAULT (datetime('now')),
                details TEXT NOT NULL DEFAULT ''
            )
            """
        )

    def enable_audit_trail(self, table: str) -> list[str]:
        """Install SQLite AFTER INSERT / UPDATE / DELETE audit-log triggers on ``table``."""
        tname = table.strip()
        if tname not in self.list_tables():
            raise ValueError(f"Bảng không tồn tại: {table!r}")
        self._ensure_audit_table()
        qt = safe_ident(tname)
        cols = [str(c["name"]) for c in self.table_columns(tname)]
        summary_col = cols[1] if len(cols) > 1 else cols[0]
        qsc = safe_ident(summary_col)
        t_esc = tname.replace("'", "''")
        created: list[str] = []
        specs = (
            ("ins", "INSERT", f"NEW.rowid, COALESCE(CAST(NEW.{qsc} AS TEXT), '')"),
            ("upd", "UPDATE", f"NEW.rowid, COALESCE(CAST(OLD.{qsc} AS TEXT), '') || ' -> ' || COALESCE(CAST(NEW.{qsc} AS TEXT), '')"),
            ("del", "DELETE", f"OLD.rowid, COALESCE(CAST(OLD.{qsc} AS TEXT), '')"),
        )
        for suf, act, vals_expr in specs:
            trg_name = f"_hms_audit_{tname}_{suf}"
            qtrg = safe_ident(trg_name)
            self.conn.execute(f"DROP TRIGGER IF EXISTS {qtrg}")
            self.conn.execute(
                f"CREATE TRIGGER {qtrg} AFTER {act} ON {qt} BEGIN "
                f"INSERT INTO _hms_audit_log(table_name, action, row_id, details) VALUES ('{t_esc}', '{act}', {vals_expr}); "
                f"END"
            )
            created.append(trg_name)
        self.conn.commit()
        return created

    def list_audit_log(self, table: str | None = None, *, limit: int = 100) -> list[dict[str, Any]]:
        """Query recorded row-change audit entries from ``_hms_audit_log``."""
        self._ensure_audit_table()
        lim = max(1, min(1000, int(limit)))
        if table and table.strip():
            rows = self.conn.execute(
                "SELECT id, table_name, action, row_id, changed_at, details FROM _hms_audit_log WHERE table_name = ? ORDER BY id DESC LIMIT ?",
                (table.strip(), lim),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT id, table_name, action, row_id, changed_at, details FROM _hms_audit_log ORDER BY id DESC LIMIT ?",
                (lim,),
            ).fetchall()
        return [
            {
                "id": int(r[0]),
                "table_name": str(r[1]),
                "action": str(r[2]),
                "row_id": int(r[3]),
                "changed_at": str(r[4]),
                "details": str(r[5]),
            }
            for r in rows
        ]

    def make_table_from_query(self, sql_text: str, target_table: str) -> int:
        """Access 16 Make-Table Action Query: materialize a SELECT query into a new persistent table."""
        clean = sql_text.strip().rstrip(";")
        if not re.match(r"^(?:SELECT|WITH)\b", clean, flags=re.I):
            raise ValueError("Make-Table Query chỉ chấp nhận câu lệnh SELECT hoặc WITH.")
        qt = safe_ident(target_table)
        self.conn.execute(f"DROP TABLE IF EXISTS {qt}")
        self.conn.execute(f"CREATE TABLE {qt} AS {clean}")
        self.conn.commit()
        return int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])

    def export_all_tables_xlsx(self, dest: Path) -> dict[str, int]:
        """Export every user table in the database into a styled multi-sheet Excel (.xlsx) workbook."""
        import openpyxl
        from openpyxl.styles import Font, PatternFill

        tables = self.list_tables()
        wb = openpyxl.Workbook()
        hdr_fill = PatternFill(start_color="A4373A", end_color="A4373A", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        counts: dict[str, int] = {}
        for idx, tname in enumerate(tables):
            ws = wb.active if idx == 0 else wb.create_sheet()
            safe_title = re.sub(r'[\[\]:*?/\\]+', "_", tname)[:31] or f"Table_{idx + 1}"
            ws.title = safe_title
            cols, rows = self.execute_sql(f"SELECT * FROM {safe_ident(tname)}")
            ws.append(cols)
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
            for r in rows:
                ws.append(list(r))
            counts[tname] = len(rows)
        if not tables:
            wb.active.title = "Empty"
        out_p = Path(dest)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out_p)
        wb.close()
        return counts

    # ── Round 21 Access 16 Parity: FTS5 Full-Text Search, SQL Macros & Verified SHA-256 Backup Snapshots ──

    def enable_fts_search(self, table: str, cols: list[str] | None = None) -> str:
        """Create a synchronized SQLite FTS5 full-text search index + triggers for ``table``."""
        tname = table.strip()
        if tname not in self.list_tables():
            raise ValueError(f"Bảng không tồn tại: {table!r}")
        all_cols = [str(c["name"]) for c in self.table_columns(tname)]
        use_cols = [c.strip() for c in (cols or all_cols) if c.strip() in all_cols]
        if not use_cols:
            raise ValueError("Cần ít nhất một cột hợp lệ để lập chỉ mục FTS5.")
        fts_name = f"_hms_fts_{tname}"
        q_fts = safe_ident(fts_name)
        q_tbl = safe_ident(tname)
        q_cols = ", ".join(safe_ident(c) for c in use_cols)
        new_exprs = ", ".join(f"COALESCE(CAST(NEW.{safe_ident(c)} AS TEXT), '')" for c in use_cols)
        sel_exprs = ", ".join(f"COALESCE(CAST({safe_ident(c)} AS TEXT), '')" for c in use_cols)

        self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(f'{fts_name}_ai')}")
        self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(f'{fts_name}_ad')}")
        self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(f'{fts_name}_au')}")
        self.conn.execute(f"DROP TABLE IF EXISTS {q_fts}")
        self.conn.execute(f"CREATE VIRTUAL TABLE {q_fts} USING fts5({q_cols})")
        self.conn.execute(f"INSERT INTO {q_fts}(rowid, {q_cols}) SELECT rowid, {sel_exprs} FROM {q_tbl}")
        self.conn.execute(
            f"CREATE TRIGGER {safe_ident(f'{fts_name}_ai')} AFTER INSERT ON {q_tbl} BEGIN "
            f"INSERT INTO {q_fts}(rowid, {q_cols}) VALUES (NEW.rowid, {new_exprs}); END"
        )
        self.conn.execute(
            f"CREATE TRIGGER {safe_ident(f'{fts_name}_ad')} AFTER DELETE ON {q_tbl} BEGIN "
            f"DELETE FROM {q_fts} WHERE rowid = OLD.rowid; END"
        )
        self.conn.execute(
            f"CREATE TRIGGER {safe_ident(f'{fts_name}_au')} AFTER UPDATE ON {q_tbl} BEGIN "
            f"DELETE FROM {q_fts} WHERE rowid = OLD.rowid; "
            f"INSERT INTO {q_fts}(rowid, {q_cols}) VALUES (NEW.rowid, {new_exprs}); END"
        )
        self.conn.commit()
        return fts_name

    def search_fts(self, table: str, query: str, *, limit: int = 100) -> tuple[list[str], list[list[Any]]]:
        """Run a ranked FTS5 MATCH query against ``table``'s full-text index."""
        tname = table.strip()
        fts_name = f"_hms_fts_{tname}"
        q_fts = safe_ident(fts_name)
        q_tbl = safe_ident(tname)
        lim = max(1, min(1000, int(limit)))
        cur = self.conn.execute(
            f"SELECT t.* FROM {q_tbl} t JOIN {q_fts} f ON t.rowid = f.rowid "
            f"WHERE {q_fts} MATCH ? ORDER BY f.rank LIMIT ?",
            (str(query or "").strip(), lim),
        )
        headers = [d[0] for d in (cur.description or [])]
        rows = [list(r) for r in cur.fetchall()]
        return headers, rows

    def _ensure_macros_table(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_macros (
                name TEXT PRIMARY KEY,
                steps_json TEXT NOT NULL,
                updated_at TEXT NOT NULL DEFAULT (datetime('now'))
            )
            """
        )

    def save_macro(self, name: str, steps: list[str]) -> str:
        """Persist a named Access 16 multi-step SQL automation macro inside ``_hms_macros``."""
        clean = name.strip()
        if not clean:
            raise ValueError("Tên Macro không được để trống.")
        clean_steps = [str(s or "").strip().rstrip(";") for s in (steps or []) if str(s or "").strip()]
        if not clean_steps:
            raise ValueError("Macro phải có ít nhất một bước lệnh SQL.")
        self._ensure_macros_table()
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_macros(name, steps_json, updated_at) VALUES (?, ?, datetime('now'))",
            (clean, json.dumps(clean_steps, ensure_ascii=False)),
        )
        self.conn.commit()
        return clean

    def list_macros(self) -> list[dict[str, Any]]:
        self._ensure_macros_table()
        rows = self.conn.execute("SELECT name, steps_json, updated_at FROM _hms_macros ORDER BY name ASC").fetchall()
        out: list[dict[str, Any]] = []
        for r in rows:
            try:
                steps = json.loads(str(r[1]))
            except Exception:
                steps = []
            out.append({"name": str(r[0]), "steps": steps, "updated_at": str(r[2] or "")})
        return out

    def run_macro(self, name: str) -> dict[str, Any]:
        """Execute all SQL statements of a saved macro atomically inside a transaction."""
        self._ensure_macros_table()
        row = self.conn.execute("SELECT steps_json FROM _hms_macros WHERE name = ?", (name.strip(),)).fetchone()
        if row is None:
            raise ValueError(f"Macro không tồn tại: {name!r}")
        steps = list(json.loads(str(row[0])))
        total_affected = 0
        self.conn.commit()
        try:
            self.conn.execute("BEGIN")
            for stmt in steps:
                cur = self.conn.execute(stmt)
                if cur.rowcount and cur.rowcount > 0:
                    total_affected += int(cur.rowcount)
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        return {"macro": name.strip(), "steps_executed": len(steps), "rows_affected": total_affected}

    def create_backup_snapshot(self, dest_dir: Path, *, label: str = "backup") -> dict[str, Any]:
        """Create a consistent SQLite backup snapshot (.hdb) alongside a verified SHA-256 manifest (.sha256.json)."""
        import datetime as _dt
        import hashlib as _hl

        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        stamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_lbl = re.sub(r"[^A-Za-z0-9_-]+", "_", str(label or "backup")).strip("_") or "backup"
        snap_path = out_dir / f"{safe_lbl}_{stamp}.hdb"
        self.conn.commit()
        dst_conn = sqlite3.connect(str(snap_path))
        try:
            self.conn.backup(dst_conn)
        finally:
            dst_conn.close()
        raw = snap_path.read_bytes()
        sha = _hl.sha256(raw).hexdigest().upper()
        manifest = {
            "snapshot": snap_path.name,
            "sha256": sha,
            "size_bytes": len(raw),
            "tables": self.list_tables(),
            "created_at": _dt.datetime.now().isoformat(timespec="seconds"),
        }
        mf_path = snap_path.with_suffix(".sha256.json")
        mf_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        return {"path": str(snap_path), "manifest_path": str(mf_path), "sha256": sha, "size_bytes": len(raw)}

    def restore_backup_snapshot(self, snap_path: Path) -> dict[str, Any]:
        """Verify SHA-256 manifest before restoring a SQLite backup snapshot into the active database."""
        import hashlib as _hl

        sp = Path(snap_path)
        if not sp.exists():
            raise FileNotFoundError(f"Không tìm thấy bản sao lưu: {sp}")
        mf_path = sp.with_suffix(".sha256.json")
        if mf_path.exists():
            mf = json.loads(mf_path.read_text(encoding="utf-8"))
            expected = str(mf.get("sha256") or "").strip().upper()
            actual = _hl.sha256(sp.read_bytes()).hexdigest().upper()
            if expected and actual != expected:
                raise ValueError(f"Bản sao lưu bị hỏng hoặc sai lệch SHA-256 ({actual[:12]} != {expected[:12]}).")
        src_conn = sqlite3.connect(str(sp))
        try:
            self.conn.commit()
            src_conn.backup(self.conn)
            self.conn.commit()
        finally:
            src_conn.close()
        return {"restored_from": str(sp), "tables": self.list_tables()}

    # ── Round 22 Access 16 Parity: Validation Rules (Trigger-Enforced), Object Dependencies & Schema Diff ──

    def _ensure_validation_table(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_validation_rules (
                table_name TEXT NOT NULL,
                column_name TEXT NOT NULL,
                rule_expr TEXT NOT NULL,
                error_message TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (table_name, column_name)
            )
            """
        )

    def set_validation_rule(
        self,
        table: str,
        column: str,
        rule_expr: str,
        error_message: str = "",
    ) -> dict[str, str]:
        """Install an Access 16 column Validation Rule enforced via SQLite BEFORE INSERT/UPDATE triggers."""
        t = safe_ident(table)
        c = safe_ident(column)
        cols = [ci["name"] for ci in self.table_columns(table)]
        if column not in cols:
            raise ValueError(f"Cột {column!r} không tồn tại trong bảng {table!r}.")
        expr = str(rule_expr or "").strip()
        if not expr:
            raise ValueError("Biểu thức quy tắc kiểm tra không được rỗng.")
        if ";" in expr or "--" in expr:
            raise ValueError("Biểu thức quy tắc chứa ký tự SQL không hợp lệ.")
        msg = str(error_message or f"Giá trị cột {column} không thỏa điều kiện: {expr}").strip()
        safe_msg = msg.replace("'", "''")
        # Build predicate against NEW.<col>: allow shorthand like ">= 0", "IN ('A','B')", "LIKE '%@%'"
        low = expr.lower()
        if low.startswith((">=", "<=", "!=", "<>", "=", ">", "<", "in ", "not in ", "like ", "between ", "is ")):
            cond = f"NEW.{c} {expr}"
        else:
            cond = expr.replace("VALUE", f"NEW.{c}").replace(f"[{column}]", f"NEW.{c}")
        self._ensure_validation_table()
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_validation_rules(table_name, column_name, rule_expr, error_message) VALUES (?, ?, ?, ?)",
            (table, column, expr, msg),
        )
        safe_t = re.sub(r"[^A-Za-z0-9_]", "_", table)
        safe_c = re.sub(r"[^A-Za-z0-9_]", "_", column)
        trg_ins = f"_hms_val_{safe_t}_{safe_c}_bi"
        trg_upd = f"_hms_val_{safe_t}_{safe_c}_bu"
        self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(trg_ins)}")
        self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(trg_upd)}")
        self.conn.execute(
            f"CREATE TRIGGER {safe_ident(trg_ins)} BEFORE INSERT ON {t} "
            f"WHEN NEW.{c} IS NOT NULL AND NOT ({cond}) "
            f"BEGIN SELECT RAISE(ABORT, '{safe_msg}'); END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {safe_ident(trg_upd)} BEFORE UPDATE ON {t} "
            f"WHEN NEW.{c} IS NOT NULL AND NOT ({cond}) "
            f"BEGIN SELECT RAISE(ABORT, '{safe_msg}'); END;"
        )
        self.conn.commit()
        return {"table": table, "column": column, "rule_expr": expr, "error_message": msg}

    def remove_validation_rule(self, table: str, column: str) -> bool:
        """Take the rule of a column away; the values stay."""
        self._ensure_validation_table()
        name = "_hms_val_{}_{}_".format(*(re.sub(r"[^A-Za-z0-9_]", "_", part) for part in (table, column)))
        for end in ("bi", "bu"):
            self.conn.execute(f"DROP TRIGGER IF EXISTS {safe_ident(name + end)}")
        cur = self.conn.execute("DELETE FROM _hms_validation_rules WHERE table_name = ? AND column_name = ?", (table, column))
        self.conn.commit()
        return cur.rowcount > 0

    def list_validation_rules(self, table: str | None = None) -> list[dict[str, str]]:
        """List installed Access 16 column validation rules."""
        self._ensure_validation_table()
        if table:
            rows = self.conn.execute(
                "SELECT table_name, column_name, rule_expr, error_message FROM _hms_validation_rules WHERE table_name = ? ORDER BY column_name",
                (table,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT table_name, column_name, rule_expr, error_message FROM _hms_validation_rules ORDER BY table_name, column_name"
            ).fetchall()
        return [
            {
                "table": str(r[0]),
                "column": str(r[1]),
                "rule_expr": str(r[2]),
                "error_message": str(r[3]),
            }
            for r in rows
        ]

    def validate_table_rows(self, table: str) -> list[dict[str, Any]]:
        """Audit existing rows in ``table`` against all registered validation rules without modifying data."""
        rules = self.list_validation_rules(table)
        violations: list[dict[str, Any]] = []
        t = safe_ident(table)
        for rule in rules:
            col = rule["column"]
            c = safe_ident(col)
            expr = rule["rule_expr"]
            low = expr.lower()
            if low.startswith((">=", "<=", "!=", "<>", "=", ">", "<", "in ", "not in ", "like ", "between ", "is ")):
                cond = f"{c} {expr}"
            else:
                cond = expr.replace("VALUE", c).replace(f"[{col}]", c)
            bad = self.conn.execute(
                f"SELECT rowid, {c} FROM {t} WHERE {c} IS NOT NULL AND NOT ({cond})"
            ).fetchall()
            for r in bad:
                violations.append(
                    {
                        "rowid": int(r[0]),
                        "column": col,
                        "value": r[1],
                        "rule_expr": expr,
                        "error_message": rule["error_message"],
                    }
                )
        return violations

    def get_object_dependencies(self, object_name: str) -> dict[str, Any]:
        """Access 16 Database Tools -> Object Dependencies: map FKs, Views, Triggers, Queries, Forms, Reports & Macros."""
        target = str(object_name or "").strip()
        pat = re.compile(rf"(?i)\b{re.escape(target)}\b")
        fk_outgoing: list[dict[str, str]] = []
        fk_incoming: list[dict[str, str]] = []
        for tbl in self.list_tables():
            for fc, (tt, tc) in self.table_foreign_keys(tbl).items():
                if tbl.lower() == target.lower():
                    fk_outgoing.append({"from_column": fc, "to_table": tt, "to_column": tc})
                if str(tt or "").lower() == target.lower():
                    fk_incoming.append({"from_table": tbl, "from_column": fc, "to_column": tc})
        views = [v for v in self.list_views() if pat.search(self.get_view_sql(v) or "")]
        triggers = [
            tr["name"]
            for tr in self.list_triggers()
            if str(tr.get("table") or "").lower() == target.lower() or pat.search(str(tr.get("sql") or ""))
        ]
        saved_queries = [q["name"] for q in self.list_saved("queries") if pat.search(str(q.get("sql_text") or ""))]
        saved_forms = [f["name"] for f in self.list_saved("forms") if pat.search(f"{f.get('source_table', '')} {f.get('layout_json', '')}")]
        saved_reports = [r["name"] for r in self.list_saved("reports") if pat.search(str(r.get("source_sql") or ""))]
        macros = [
            m["name"]
            for m in self.list_macros()
            if any(pat.search(s) for s in (m.get("steps") or []))
        ]
        return {
            "object": target,
            "fk_outgoing": fk_outgoing,
            "fk_incoming": fk_incoming,
            "views": views,
            "triggers": triggers,
            "queries": saved_queries,
            "forms": saved_forms,
            "reports": saved_reports,
            "macros": macros,
            "total_dependents": len(fk_incoming) + len(views) + len(triggers) + len(saved_queries) + len(saved_forms) + len(saved_reports) + len(macros),
        }

    def compare_database_schemas(self, other_db_path: Path) -> dict[str, Any]:
        """Compare active SQLite/.hdb schema against ``other_db_path`` (added/removed tables, columns, views & indexes)."""
        other = AxessDatabase(load_from=Path(other_db_path))
        try:
            t_cur = set(self.list_tables())
            t_oth = set(other.list_tables())
            col_diffs: dict[str, dict[str, Any]] = {}
            for tbl in sorted(t_cur & t_oth):
                c1 = {c["name"]: c["type"].upper() for c in self.table_columns(tbl)}
                c2 = {c["name"]: c["type"].upper() for c in other.table_columns(tbl)}
                added_c = sorted(set(c2) - set(c1))
                removed_c = sorted(set(c1) - set(c2))
                changed_c = {k: {"from": c1[k], "to": c2[k]} for k in sorted(set(c1) & set(c2)) if c1[k] != c2[k]}
                if added_c or removed_c or changed_c:
                    col_diffs[tbl] = {"added": added_c, "removed": removed_c, "type_changed": changed_c}
            v1 = set(self.list_views())
            v2 = set(other.list_views())
            return {
                "added_tables": sorted(t_oth - t_cur),
                "removed_tables": sorted(t_cur - t_oth),
                "column_diffs": col_diffs,
                "added_views": sorted(v2 - v1),
                "removed_views": sorted(v1 - v2),
            }
        finally:
            other.close()

    # ── Round 23 Access 16 Parity: Crosstab Pivot Query, Referential Integrity Audit & Database Documenter ──

    def run_crosstab_query(
        self,
        table: str,
        row_col: str,
        pivot_col: str,
        value_col: str,
        *,
        agg: str = "SUM",
    ) -> dict[str, Any]:
        """Access 16 Crosstab Query Wizard: pivot ``table`` by ``row_col`` x distinct ``pivot_col`` values with Total column."""
        tname = table.strip()
        valid_cols = {str(c["name"]) for c in self.table_columns(tname)}
        for cname in (row_col, pivot_col, value_col):
            if cname.strip() not in valid_cols:
                raise ValueError(f"Cột {cname!r} không thuộc bảng {tname!r}")
        agg_u = str(agg or "SUM").strip().upper()
        if agg_u not in ("SUM", "COUNT", "AVG", "MIN", "MAX"):
            agg_u = "SUM"
        qt = safe_ident(tname)
        qr = safe_ident(row_col.strip())
        qp = safe_ident(pivot_col.strip())
        qv = safe_ident(value_col.strip())
        piv_rows = self.conn.execute(
            f"SELECT DISTINCT {qp} FROM {qt} WHERE {qp} IS NOT NULL ORDER BY {qp} ASC LIMIT 32"
        ).fetchall()
        pivot_vals = [r[0] for r in piv_rows]
        exprs: list[str] = [f"{qr} AS {qr}"]
        params: list[Any] = []
        headers: list[str] = [row_col.strip()]
        for pv in pivot_vals:
            alias = str(pv)
            headers.append(alias)
            if agg_u == "COUNT":
                exprs.append(f"SUM(CASE WHEN {qp} = ? THEN 1 ELSE 0 END)")
            else:
                exprs.append(f"COALESCE({agg_u}(CASE WHEN {qp} = ? THEN {qv} END), 0)")
            params.append(pv)
        total_expr = f"COUNT({qv})" if agg_u == "COUNT" else f"COALESCE({agg_u}({qv}), 0)"
        exprs.append(total_expr)
        headers.append("Total")
        sql = f"SELECT {', '.join(exprs)} FROM {qt} GROUP BY {qr} ORDER BY {qr} ASC"
        cur = self.conn.execute(sql, tuple(params))
        rows = [list(r) for r in cur.fetchall()]
        return {
            "table": tname,
            "agg": agg_u,
            "headers": headers,
            "pivot_values": [str(v) for v in pivot_vals],
            "rows": rows,
        }

    def audit_referential_integrity(self) -> dict[str, Any]:
        """Audit all declared foreign keys (PRAGMA foreign_key_check + explicit orphan scan) across the database."""
        violations: list[dict[str, Any]] = []
        for r in self.conn.execute("PRAGMA foreign_key_check").fetchall():
            violations.append(
                {
                    "table": str(r[0]),
                    "rowid": int(r[1]) if r[1] is not None else 0,
                    "parent_table": str(r[2]),
                    "fk_id": int(r[3]) if r[3] is not None else 0,
                }
            )
        checked_fks = 0
        for tbl in self.list_tables():
            fks = self.table_foreign_keys(tbl)
            for fc, (tt, tc) in fks.items():
                checked_fks += 1
                if tt not in self.list_tables():
                    continue
                qt = safe_ident(tbl)
                qtt = safe_ident(tt)
                qfc = safe_ident(fc)
                qtc = safe_ident(tc)
                orphans = self.conn.execute(
                    f"SELECT c.rowid, c.{qfc} FROM {qt} c LEFT JOIN {qtt} p ON c.{qfc} = p.{qtc} "
                    f"WHERE c.{qfc} IS NOT NULL AND p.{qtc} IS NULL"
                ).fetchall()
                for orow in orphans:
                    entry = {
                        "table": tbl,
                        "rowid": int(orow[0]),
                        "column": fc,
                        "orphan_value": orow[1],
                        "parent_table": tt,
                        "parent_column": tc,
                    }
                    if not any(v.get("table") == tbl and v.get("rowid") == int(orow[0]) and v.get("parent_table") == tt for v in violations):
                        violations.append(entry)
        return {
            "healthy": len(violations) == 0,
            "checked_foreign_keys": checked_fks,
            "violation_count": len(violations),
            "violations": violations,
        }

    def generate_data_dictionary(self, fmt: str = "markdown") -> str:
        """Access 16 Database Documenter: export schema documentation (tables, columns, FKs, indexes, rules & views) as Markdown or HTML."""
        import html as _html

        tables = self.list_tables()
        views = self.list_views()
        rules = self.list_validation_rules()
        is_html = str(fmt or "markdown").strip().lower() == "html"
        if is_html:
            parts = [
                "<!DOCTYPE html><html lang='vi'><head><meta charset='utf-8'><title>Data Dictionary — HMS-EDATA</title>"
                "<style>body{font-family:'Segoe UI',sans-serif;margin:24px;color:#0F172A;}h1,h2{color:#8B1A87;}table{border-collapse:collapse;width:100%;margin-bottom:18px;}th,td{border:1px solid #CBD5E1;padding:6px 8px;text-align:left;font-size:13px;}th{background:#F8FAFC;}</style></head><body>",
                f"<h1>Database Data Dictionary ({len(tables)} tables, {len(views)} views)</h1>",
            ]
            for tbl in tables:
                cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {safe_ident(tbl)}").fetchone()[0])
                fks = self.table_foreign_keys(tbl)
                parts.append(f"<h2>{_html.escape(tbl)} ({cnt} rows)</h2><table><tr><th>Column</th><th>Type</th><th>PK</th><th>NotNull</th><th>FK Reference</th></tr>")
                for c in self.table_columns(tbl):
                    fk_ref = f"{fks[c['name']][0]}.{fks[c['name']][1]}" if c["name"] in fks else ""
                    parts.append(
                        f"<tr><td>{_html.escape(str(c['name']))}</td><td>{_html.escape(str(c['type']))}</td>"
                        f"<td>{'YES' if c.get('pk') else ''}</td><td>{'YES' if c.get('notnull') else ''}</td>"
                        f"<td>{_html.escape(fk_ref)}</td></tr>"
                    )
                parts.append("</table>")
            if rules:
                parts.append("<h2>Validation Rules</h2><ul>")
                for r in rules:
                    parts.append(f"<li><b>{_html.escape(r['table_name'])}.{_html.escape(r['column_name'])}</b>: <code>{_html.escape(r['rule_expr'])}</code></li>")
                parts.append("</ul>")
            parts.append("</body></html>")
            return "\n".join(parts)

        lines = [f"# Database Data Dictionary ({len(tables)} tables, {len(views)} views)", ""]
        for tbl in tables:
            cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {safe_ident(tbl)}").fetchone()[0])
            fks = self.table_foreign_keys(tbl)
            idxs = [ix["name"] for ix in self.list_indexes(tbl)]
            lines.append(f"## Table `{tbl}` ({cnt} rows)")
            if idxs:
                lines.append(f"- Indexes: {', '.join(f'`{x}`' for x in idxs)}")
            lines.append("| Column | Type | PK | NotNull | FK |")
            lines.append("|---|---|---|---|---|")
            for c in self.table_columns(tbl):
                fk_ref = f"`{fks[c['name']][0]}.{fks[c['name']][1]}`" if c["name"] in fks else ""
                lines.append(f"| `{c['name']}` | {c['type']} | {'PK' if c.get('pk') else ''} | {'NN' if c.get('notnull') else ''} | {fk_ref} |")
            lines.append("")
        if rules:
            lines.append("## Validation Rules")
            for r in rules:
                lines.append(f"- `{r['table_name']}.{r['column_name']}`: `{r['rule_expr']}` ({r['error_message']})")
            lines.append("")
        if views:
            lines.append("## Views")
            for v in views:
                lines.append(f"- `{v}`")
        return "\n".join(lines)

    # ── Round 24 Access 16 Parity: Parameterized Queries, Table Normalizer & Frontend/Backend Database Splitter ──

    @staticmethod
    def extract_query_parameters(sql_text: str) -> list[str]:
        """Extract Access 16 bracketed parameter prompts (e.g. [Region], [MinAmount]) in unique appearance order."""
        s = str(sql_text or "")
        seen: set[str] = set()
        params: list[str] = []
        # Skip [Table].[Col] qualified identifiers; capture standalone [Param Name] prompts
        for m in re.finditer(r"(?<!\.)\[([A-Za-z_][A-Za-z0-9_\s-]*)\](?!\.)", s):
            name = m.group(1).strip()
            if name and name not in seen:
                seen.add(name)
                params.append(name)
        return params

    def execute_parameterized_query(
        self,
        sql_text: str,
        param_values: dict[str, Any] | None = None,
    ) -> tuple[list[str], list[list[Any]]]:
        """Execute an Access 16 [Param] SQL query safely by substituting ? placeholders and binding values."""
        s = str(sql_text or "").strip().rstrip(";")
        vals_map = dict(param_values or {})
        bound: list[Any] = []

        def _repl(match: re.Match[str]) -> str:
            pname = match.group(1).strip()
            if pname not in vals_map:
                raise ValueError(f"Thiếu giá trị cho tham số truy vấn [{pname}].")
            bound.append(vals_map[pname])
            return "?"

        compiled = re.sub(r"(?<!\.)\[([A-Za-z_][A-Za-z0-9_\s-]*)\](?!\.)", _repl, s)
        cur = self.conn.execute(compiled, tuple(bound))
        headers = [d[0] for d in (cur.description or [])]
        rows = [list(r) for r in cur.fetchall()]
        return headers, rows

    def analyze_table_normalization(self, table: str) -> dict[str, Any]:
        """Access 16 Table Analyzer Wizard: detect repeating non-PK attribute columns suitable for 2NF/3NF lookup split."""
        tname = table.strip()
        qt = safe_ident(tname)
        cols = self.table_columns(tname)
        row_count = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
        recs: list[dict[str, Any]] = []
        if row_count >= 3:
            for c in cols:
                if c.get("pk"):
                    continue
                cname = str(c["name"])
                qc = safe_ident(cname)
                dist_cnt = int(
                    self.conn.execute(f"SELECT COUNT(DISTINCT {qc}) FROM {qt} WHERE {qc} IS NOT NULL AND CAST({qc} AS TEXT) != ''").fetchone()[0]
                )
                if 1 <= dist_cnt < row_count and (dist_cnt / float(row_count)) <= 0.65:
                    slug = re.sub(r"[^A-Za-z0-9]+", "_", cname).strip("_") or "Lookup"
                    recs.append(
                        {
                            "columns": [cname],
                            "distinct_values": dist_cnt,
                            "row_count": row_count,
                            "repetition_ratio": round(1.0 - (dist_cnt / float(row_count)), 3),
                            "suggested_lookup_table": f"{tname}_{slug}_Lookup",
                            "suggested_fk_col": f"{slug}_id",
                        }
                    )
        return {
            "table": tname,
            "row_count": row_count,
            "already_normalized": len(recs) == 0,
            "recommended_extractions": recs,
        }

    def normalize_extract_lookup_table(
        self,
        table: str,
        cols: list[str],
        lookup_table: str,
        fk_col: str,
    ) -> dict[str, Any]:
        """Extract repeated attribute column(s) into a normalized lookup table and link via FK column."""
        tname = table.strip()
        valid_cols = {str(c["name"]): str(c["type"] or "TEXT") for c in self.table_columns(tname)}
        chosen = [str(c).strip() for c in (cols or []) if str(c).strip() in valid_cols]
        if not chosen:
            raise ValueError("Cần chọn ít nhất một cột hợp lệ để tách bảng tra cứu.")
        lt_name = lookup_table.strip()
        fk_name = fk_col.strip()
        if not lt_name or not fk_name:
            raise ValueError("Tên bảng tra cứu và cột khóa ngoại không được để trống.")
        qt = safe_ident(tname)
        qlt = safe_ident(lt_name)
        qfk = safe_ident(fk_name)
        col_defs = ", ".join(f"{safe_ident(c)} {valid_cols[c]}" for c in chosen)
        q_chosen = ", ".join(safe_ident(c) for c in chosen)
        self.conn.execute(f"CREATE TABLE IF NOT EXISTS {qlt} (id INTEGER PRIMARY KEY AUTOINCREMENT, {col_defs})")
        self.conn.execute(
            f"INSERT INTO {qlt} ({q_chosen}) SELECT DISTINCT {q_chosen} FROM {qt} "
            f"WHERE {' AND '.join(f'{safe_ident(c)} IS NOT NULL' for c in chosen)}"
        )
        if fk_name not in valid_cols:
            self.conn.execute(f"ALTER TABLE {qt} ADD COLUMN {qfk} INTEGER REFERENCES {qlt}(id)")
        match_expr = " AND ".join(f"l.{safe_ident(c)} = {qt}.{safe_ident(c)}" for c in chosen)
        cur = self.conn.execute(
            f"UPDATE {qt} SET {qfk} = (SELECT l.id FROM {qlt} l WHERE {match_expr} LIMIT 1)"
        )
        self.conn.commit()
        l_cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {qlt}").fetchone()[0])
        return {
            "table": tname,
            "lookup_table": lt_name,
            "fk_col": fk_name,
            "lookup_rows": l_cnt,
            "updated_rows": int(cur.rowcount or 0),
        }

    def _ensure_linked_backends_table(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_linked_backends (
                alias TEXT PRIMARY KEY,
                backend_path TEXT NOT NULL,
                attached_at TEXT NOT NULL DEFAULT (datetime('now'))
            )
            """
        )

    def attach_linked_backend(self, backend_path: str | Path, alias: str = "backend") -> list[dict[str, Any]]:
        """Attach an external SQLite/.hdb backend database via SQLite ATTACH DATABASE."""
        bp = Path(backend_path).resolve()
        if not bp.is_file():
            raise FileNotFoundError(f"Không tìm thấy tệp CSDL backend: {bp}")
        clean_alias = re.sub(r"[^A-Za-z0-9_]+", "_", str(alias or "backend").strip()) or "backend"
        if clean_alias.lower() in ("main", "temp"):
            clean_alias = "backend"
        attached = {str(r[1]).lower() for r in self.conn.execute("PRAGMA database_list").fetchall()}
        if clean_alias.lower() in attached:
            self.conn.execute(f"DETACH DATABASE {safe_ident(clean_alias)}")
        self._may_attach = True
        try:
            self.conn.execute(f"ATTACH DATABASE ? AS {safe_ident(clean_alias)}", (str(bp),))
        finally:
            self._may_attach = False
        self._ensure_linked_backends_table()
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_linked_backends(alias, backend_path, attached_at) VALUES (?, ?, datetime('now'))",
            (clean_alias, str(bp)),
        )
        self.conn.commit()
        return [t for t in self.list_linked_tables() if t["alias"] == clean_alias]

    def list_linked_tables(self) -> list[dict[str, Any]]:
        """List all user tables accessible across currently attached linked backend databases."""
        out: list[dict[str, Any]] = []
        for db_row in self.conn.execute("PRAGMA database_list").fetchall():
            alias = str(db_row[1] or "")
            fpath = str(db_row[2] or "")
            if alias.lower() in ("main", "temp"):
                continue
            q_al = safe_ident(alias)
            tbl_rows = self.conn.execute(
                f"SELECT name FROM {q_al}.sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name"
            ).fetchall()
            for tr in tbl_rows:
                tname = str(tr[0])
                cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {q_al}.{safe_ident(tname)}").fetchone()[0])
                out.append({"alias": alias, "backend_path": fpath, "table_name": tname, "row_count": cnt})
        return out

    def split_database_frontend_backend(self, backend_path: str | Path, *, alias: str = "be_data") -> dict[str, Any]:
        """Access 16 Database Splitter: export data tables into a standalone backend .hdb and attach it as linked tables."""
        bp = Path(backend_path)
        bp.parent.mkdir(parents=True, exist_ok=True)
        user_tables = [t for t in self.list_tables() if not t.startswith("_hms_")]
        be_conn = sqlite3.connect(str(bp))
        total_rows = 0
        exported: list[str] = []
        try:
            for tname in user_tables:
                ddl_row = self.conn.execute(
                    "SELECT sql FROM sqlite_master WHERE type='table' AND name=?",
                    (tname,),
                ).fetchone()
                if not ddl_row or not ddl_row[0]:
                    continue
                be_conn.execute(f"DROP TABLE IF EXISTS {safe_ident(tname)}")
                be_conn.execute(str(ddl_row[0]))
                cols, rows = self.execute_sql(f"SELECT * FROM {safe_ident(tname)}")
                if cols and rows:
                    ph = ", ".join("?" for _ in cols)
                    qcols = ", ".join(safe_ident(c) for c in cols)
                    be_conn.executemany(f"INSERT INTO {safe_ident(tname)} ({qcols}) VALUES ({ph})", rows)
                    total_rows += len(rows)
                exported.append(tname)
            be_conn.commit()
        finally:
            be_conn.close()
        linked = self.attach_linked_backend(bp, alias=alias)
        return {
            "backend_path": str(bp.resolve()),
            "alias": alias,
            "exported_tables": exported,
            "total_rows": total_rows,
            "linked_tables": linked,
        }

    # ── Round 25 Access 16 Parity: Calculated Columns, Input Masks, Lookup Fields & Grouped Reports ──

    def _ensure_r25_meta_tables(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS _hms_input_masks (
                table_name TEXT NOT NULL,
                column_name TEXT NOT NULL,
                mask_pattern TEXT NOT NULL,
                placeholder TEXT NOT NULL DEFAULT '_',
                PRIMARY KEY (table_name, column_name)
            );
            CREATE TABLE IF NOT EXISTS _hms_lookup_fields (
                table_name TEXT NOT NULL,
                column_name TEXT NOT NULL,
                source_type TEXT NOT NULL,
                source_ref TEXT NOT NULL,
                bound_col TEXT NOT NULL DEFAULT '',
                display_col TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (table_name, column_name)
            );
            CREATE TABLE IF NOT EXISTS _hms_calculated_columns (
                table_name TEXT NOT NULL,
                column_name TEXT NOT NULL,
                expression TEXT NOT NULL,
                col_type TEXT NOT NULL DEFAULT 'REAL',
                PRIMARY KEY (table_name, column_name)
            );
            """
        )

    def add_calculated_column(
        self,
        table: str,
        col_name: str,
        expression: str,
        col_type: str = "REAL",
    ) -> dict[str, str]:
        """Add an Access 16 Calculated Column backed by SQLite GENERATED ALWAYS AS (...) VIRTUAL."""
        t = safe_ident(table)
        c = safe_ident(col_name)
        expr = str(expression or "").strip()
        if not expr or ";" in expr or "--" in expr:
            raise ValueError("Biểu thức cột tính toán không hợp lệ.")
        ct = str(col_type or "REAL").strip().upper()
        if ct not in ("REAL", "INTEGER", "TEXT", "NUMERIC"):
            ct = "REAL"
        self.conn.execute(f"ALTER TABLE {t} ADD COLUMN {c} {ct} GENERATED ALWAYS AS ({expr}) VIRTUAL")
        self._ensure_r25_meta_tables()
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_calculated_columns(table_name, column_name, expression, col_type) VALUES (?, ?, ?, ?)",
            (table, col_name, expr, ct),
        )
        self.conn.commit()
        return {"table": table, "column": col_name, "expression": expr, "col_type": ct}

    def set_field_input_mask(
        self,
        table: str,
        column: str,
        mask_pattern: str,
        placeholder: str = "_",
    ) -> dict[str, str]:
        """Register an Access 16 Input Mask (0/9 digit, L/? letter, A/a alnum, >/< case) for a column."""
        self._ensure_r25_meta_tables()
        mp = str(mask_pattern or "").strip()
        ph = (str(placeholder or "_")[:1]) or "_"
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_input_masks(table_name, column_name, mask_pattern, placeholder) VALUES (?, ?, ?, ?)",
            (table, column, mp, ph),
        )
        self.conn.commit()
        return {"table": table, "column": column, "mask_pattern": mp, "placeholder": ph}

    def list_input_masks(self, table: str | None = None) -> list[dict[str, str]]:
        self._ensure_r25_meta_tables()
        if table:
            rows = self.conn.execute(
                "SELECT table_name, column_name, mask_pattern, placeholder FROM _hms_input_masks WHERE table_name = ? ORDER BY column_name",
                (table,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT table_name, column_name, mask_pattern, placeholder FROM _hms_input_masks ORDER BY table_name, column_name"
            ).fetchall()
        return [
            {
                "table": str(r[0]),
                "column": str(r[1]),
                "mask_pattern": str(r[2]),
                "placeholder": str(r[3]),
            }
            for r in rows
        ]

    @staticmethod
    def apply_input_mask(mask_pattern: str, raw_value: str) -> str:
        """Format ``raw_value`` according to Access Input Mask tokens (0, 9, L, ?, A, a, >, <, \\escape)."""
        raw = str(raw_value or "")
        ri = 0
        out: list[str] = []
        case_mode = 0  # 0=none, 1=upper, -1=lower
        i = 0
        m = str(mask_pattern or "")
        while i < len(m):
            ch = m[i]
            if ch == "\\" and i + 1 < len(m):
                out.append(m[i + 1])
                i += 2
                continue
            if ch == ">":
                case_mode = 1
                i += 1
                continue
            if ch == "<":
                case_mode = -1
                i += 1
                continue
            if ch in ("0", "9", "L", "?", "A", "a"):
                matched = ""
                while ri < len(raw):
                    rc = raw[ri]
                    ri += 1
                    ok = (
                        (ch in ("0", "9") and rc.isdigit())
                        or (ch in ("L", "?") and rc.isalpha())
                        or (ch in ("A", "a") and rc.isalnum())
                    )
                    if ok:
                        matched = rc.upper() if case_mode == 1 else (rc.lower() if case_mode == -1 else rc)
                        break
                if matched:
                    out.append(matched)
            else:
                out.append(ch)
                if ri < len(raw) and raw[ri] == ch:
                    ri += 1
            i += 1
        return "".join(out)

    @staticmethod
    def validate_input_mask(mask_pattern: str, value: str) -> bool:
        """Validate whether ``value`` satisfies an Access Input Mask pattern."""
        val = str(value or "")
        m = str(mask_pattern or "")
        vi = 0
        i = 0
        while i < len(m):
            ch = m[i]
            if ch == "\\" and i + 1 < len(m):
                if vi >= len(val) or val[vi] != m[i + 1]:
                    return False
                vi += 1
                i += 2
                continue
            if ch in (">", "<"):
                i += 1
                continue
            if ch in ("0", "L", "A"):
                if vi >= len(val):
                    return False
                rc = val[vi]
                ok = (ch == "0" and rc.isdigit()) or (ch == "L" and rc.isalpha()) or (ch == "A" and rc.isalnum())
                if not ok:
                    return False
                vi += 1
            elif ch in ("9", "?", "a"):
                if vi < len(val):
                    rc = val[vi]
                    ok = (ch == "9" and rc.isdigit()) or (ch == "?" and rc.isalpha()) or (ch == "a" and rc.isalnum())
                    if ok:
                        vi += 1
            else:
                if vi >= len(val) or val[vi] != ch:
                    return False
                vi += 1
            i += 1
        return vi == len(val)

    def set_lookup_field(
        self,
        table: str,
        column: str,
        source_type: str,
        source_ref: str,
        *,
        bound_col: str = "id",
        display_col: str = "name",
    ) -> dict[str, str]:
        """Configure an Access 16 Lookup Field (either 'value_list' or foreign 'table')."""
        self._ensure_r25_meta_tables()
        st = "table" if str(source_type or "").strip().lower() == "table" else "value_list"
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_lookup_fields(table_name, column_name, source_type, source_ref, bound_col, display_col) VALUES (?, ?, ?, ?, ?, ?)",
            (table, column, st, str(source_ref or "").strip(), str(bound_col or "").strip(), str(display_col or "").strip()),
        )
        self.conn.commit()
        return {
            "table": table,
            "column": column,
            "source_type": st,
            "source_ref": str(source_ref or "").strip(),
            "bound_col": str(bound_col or "").strip(),
            "display_col": str(display_col or "").strip(),
        }

    def list_lookup_fields(self, table: str | None = None) -> list[dict[str, str]]:
        self._ensure_r25_meta_tables()
        if table:
            rows = self.conn.execute(
                "SELECT table_name, column_name, source_type, source_ref, bound_col, display_col FROM _hms_lookup_fields WHERE table_name = ? ORDER BY column_name",
                (table,),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT table_name, column_name, source_type, source_ref, bound_col, display_col FROM _hms_lookup_fields ORDER BY table_name, column_name"
            ).fetchall()
        return [
            {
                "table": str(r[0]),
                "column": str(r[1]),
                "source_type": str(r[2]),
                "source_ref": str(r[3]),
                "bound_col": str(r[4]),
                "display_col": str(r[5]),
            }
            for r in rows
        ]

    def resolve_lookup_display(self, table: str, column: str, raw_val: Any) -> str:
        """Resolve a foreign-key or coded value to its human-readable Lookup display label."""
        self._ensure_r25_meta_tables()
        row = self.conn.execute(
            "SELECT source_type, source_ref, bound_col, display_col FROM _hms_lookup_fields WHERE table_name = ? AND column_name = ?",
            (table, column),
        ).fetchone()
        if row is None:
            return "" if raw_val is None else str(raw_val)
        st, ref, bcol, dcol = str(row[0]), str(row[1]), str(row[2]), str(row[3])
        if st == "value_list":
            for item in ref.split(";"):
                if ":" in item:
                    k, v = item.split(":", 1)
                    if k.strip() == str(raw_val):
                        return v.strip()
            return str(raw_val)
        qt = safe_ident(ref)
        qb = safe_ident(bcol or "id")
        qd = safe_ident(dcol or "name")
        hit = self.conn.execute(f"SELECT {qd} FROM {qt} WHERE {qb} = ? LIMIT 1", (raw_val,)).fetchone()
        return str(hit[0]) if hit is not None and hit[0] is not None else str(raw_val)

    def generate_grouped_report(
        self,
        table: str,
        group_by: str,
        agg_column: str,
        *,
        title: str = "",
    ) -> dict[str, Any]:
        """Build an Access 16 Grouped Summary Report with per-group subtotals, running sums, grand total & HTML."""
        import html as _html

        t = safe_ident(table)
        g = safe_ident(group_by)
        a = safe_ident(agg_column)
        rows = self.conn.execute(
            f"SELECT COALESCE(CAST({g} AS TEXT), '(Blank)') AS grp, COUNT(*) AS cnt, "
            f"COALESCE(SUM(CAST({a} AS REAL)), 0.0) AS total, "
            f"COALESCE(AVG(CAST({a} AS REAL)), 0.0) AS avg_v, "
            f"COALESCE(MIN(CAST({a} AS REAL)), 0.0) AS min_v, "
            f"COALESCE(MAX(CAST({a} AS REAL)), 0.0) AS max_v "
            f"FROM {t} GROUP BY {g} ORDER BY grp ASC"
        ).fetchall()
        groups: list[dict[str, Any]] = []
        running = 0.0
        grand_cnt = 0
        for r in rows:
            tot = round(float(r[2] or 0.0), 4)
            running = round(running + tot, 4)
            cnt = int(r[1] or 0)
            grand_cnt += cnt
            groups.append(
                {
                    "group": str(r[0]),
                    "count": cnt,
                    "sum": tot,
                    "avg": round(float(r[3] or 0.0), 4),
                    "min": round(float(r[4] or 0.0), 4),
                    "max": round(float(r[5] or 0.0), 4),
                    "running_sum": running,
                }
            )
        rep_title = str(title or f"Grouped Report: {table} by {group_by}").strip()
        tr_html = "".join(
            f"<tr><td>{_html.escape(gr['group'])}</td><td>{gr['count']}</td>"
            f"<td>{gr['sum']:.2f}</td><td>{gr['avg']:.2f}</td><td>{gr['running_sum']:.2f}</td></tr>"
            for gr in groups
        )
        html_doc = (
            f"<html><body><h2>{_html.escape(rep_title)}</h2>"
            f"<table border='1' cellspacing='0' cellpadding='4'>"
            f"<tr><th>{_html.escape(group_by)}</th><th>Count</th><th>Sum({agg_column})</th><th>Avg</th><th>Running Sum</th></tr>"
            f"{tr_html}"
            f"<tr><td><b>Grand Total</b></td><td><b>{grand_cnt}</b></td><td><b>{running:.2f}</b></td><td></td><td><b>{running:.2f}</b></td></tr>"
            f"</table></body></html>"
        )
        return {
            "title": rep_title,
            "table": table,
            "group_by": group_by,
            "agg_column": agg_column,
            "groups": groups,
            "grand_count": grand_cnt,
            "grand_total": running,
            "html": html_doc,
        }

    # ── Round 26 Access 16 Parity: Transfer Specs, Query Profiler/Index Advisor, Temporal Snapshots & Switchboard ──

    def _ensure_r26_tables(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS _hms_transfer_specs (
                name TEXT PRIMARY KEY,
                table_name TEXT NOT NULL,
                direction TEXT NOT NULL DEFAULT 'export',
                delimiter TEXT NOT NULL DEFAULT ',',
                has_header INTEGER NOT NULL DEFAULT 1,
                column_map_json TEXT NOT NULL DEFAULT '{}'
            );
            CREATE TABLE IF NOT EXISTS _hms_table_snapshots (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                label TEXT NOT NULL,
                key_column TEXT NOT NULL DEFAULT 'id',
                captured_at TEXT NOT NULL,
                rows_json TEXT NOT NULL,
                UNIQUE(table_name, label)
            );
            CREATE TABLE IF NOT EXISTS _hms_switchboard_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                label TEXT UNIQUE NOT NULL,
                target_type TEXT NOT NULL,
                target_name TEXT NOT NULL,
                sort_order INTEGER NOT NULL DEFAULT 0
            );
            """
        )
        self.conn.commit()

    def save_transfer_spec(
        self,
        name: str,
        table: str,
        *,
        direction: str = "export",
        delimiter: str = ",",
        has_header: bool = True,
        column_map: dict[str, str] | None = None,
    ) -> dict[str, Any]:
        """Save an Access 16 Import/Export Transfer Specification profile in _hms_transfer_specs."""
        self._ensure_r26_tables()
        spec_name = str(name or "").strip()
        if not spec_name:
            raise ValueError("Transfer spec name cannot be empty")
        d_clean = "import" if str(direction or "").strip().lower() == "import" else "export"
        delim = str(delimiter or ",")[:2] or ","
        cmap = {str(k): str(v) for k, v in (column_map or {}).items()}
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_transfer_specs(name, table_name, direction, delimiter, has_header, column_map_json) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (spec_name, str(table).strip(), d_clean, delim, 1 if has_header else 0, json.dumps(cmap, ensure_ascii=False)),
        )
        self.conn.commit()
        return {
            "name": spec_name,
            "table": str(table).strip(),
            "direction": d_clean,
            "delimiter": delim,
            "has_header": bool(has_header),
            "column_map": cmap,
        }

    def list_transfer_specs(self) -> list[dict[str, Any]]:
        self._ensure_r26_tables()
        rows = self.conn.execute(
            "SELECT name, table_name, direction, delimiter, has_header, column_map_json FROM _hms_transfer_specs ORDER BY name"
        ).fetchall()
        return [
            {
                "name": str(r[0]),
                "table": str(r[1]),
                "direction": str(r[2]),
                "delimiter": str(r[3]),
                "has_header": bool(r[4]),
                "column_map": json.loads(str(r[5] or "{}")),
            }
            for r in rows
        ]

    def run_transfer_spec(self, name: str, file_path: str | Path) -> dict[str, Any]:
        """Execute a saved Transfer Specification (delimited CSV/TSV export or import with column remapping)."""
        import csv as _csv

        self._ensure_r26_tables()
        row = self.conn.execute(
            "SELECT name, table_name, direction, delimiter, has_header, column_map_json FROM _hms_transfer_specs WHERE name = ?",
            (str(name).strip(),),
        ).fetchone()
        if row is None:
            raise ValueError(f"Transfer spec {name!r} not found")
        tname = str(row[1])
        direction = str(row[2])
        delim = str(row[3])
        has_hdr = bool(row[4])
        cmap: dict[str, str] = json.loads(str(row[5] or "{}"))
        fp = Path(file_path)
        if direction == "export":
            fp.parent.mkdir(parents=True, exist_ok=True)
            cols, data_rows = self.execute_sql(f"SELECT * FROM {safe_ident(tname)}")
            out_cols = [cmap.get(c, c) for c in cols]
            with open(fp, "w", encoding="utf-8", newline="") as fh:
                w = _csv.writer(fh, delimiter=delim)
                if has_hdr:
                    w.writerow(out_cols)
                w.writerows(data_rows)
            return {"spec": str(row[0]), "direction": "export", "table": tname, "row_count": len(data_rows), "path": str(fp)}
        with open(fp, "r", encoding="utf-8", newline="") as fh:
            reader = list(_csv.reader(fh, delimiter=delim))
        if not reader:
            return {"spec": str(row[0]), "direction": "import", "table": tname, "row_count": 0, "path": str(fp)}
        table_cols = [str(c["name"]) for c in self.table_columns(tname)]
        if has_hdr:
            src_hdr = reader[0]
            body = reader[1:]
        else:
            src_hdr = table_cols[: len(reader[0])]
            body = reader
        mapped_cols = [cmap.get(h, h) for h in src_hdr]
        valid_idx = [(i, mc) for i, mc in enumerate(mapped_cols) if mc in table_cols]
        if not valid_idx:
            raise ValueError("No columns matched target table schema")
        col_sql = ", ".join(safe_ident(mc) for _, mc in valid_idx)
        ph_sql = ", ".join("?" for _ in valid_idx)
        inserted = 0
        for rec in body:
            vals = [rec[i] if i < len(rec) else None for i, _ in valid_idx]
            self.conn.execute(f"INSERT INTO {safe_ident(tname)} ({col_sql}) VALUES ({ph_sql})", vals)
            inserted += 1
        self.conn.commit()
        return {"spec": str(row[0]), "direction": "import", "table": tname, "row_count": inserted, "path": str(fp)}

    def profile_query_performance(self, sql: str) -> dict[str, Any]:
        """Profile a SELECT query (elapsed ms + EXPLAIN QUERY PLAN) and recommend missing CREATE INDEX statements."""
        import time as _time

        q = str(sql or "").strip()
        if not q:
            raise ValueError("SQL cannot be empty")
        plan_rows = self.conn.execute(f"EXPLAIN QUERY PLAN {q}").fetchall()
        plan_lines = [str(r[3]) if len(r) >= 4 else " ".join(str(x) for x in r) for r in plan_rows]
        t0 = _time.perf_counter()
        cols, rows = self.execute_sql(q)
        elapsed_ms = round((_time.perf_counter() - t0) * 1000.0, 3)
        full_scans: list[str] = []
        recommendations: list[str] = []
        where_cols = re.findall(r"(?i)\b(?:WHERE|AND|OR|ORDER\s+BY)\s+(?:[\w`\"\[\]]+\.)?([A-Za-z_]\w*)\s*(?:=|>=|<=|>|<|IN|LIKE|ASC|DESC)?", q)
        for line in plan_lines:
            m_scan = re.search(r"SCAN\s+(?:TABLE\s+)?([A-Za-z_]\w*)", line, flags=re.I)
            if m_scan and "USING INDEX" not in line.upper() and "USING COVERING INDEX" not in line.upper():
                tbl = m_scan.group(1)
                if tbl not in full_scans:
                    full_scans.append(tbl)
                try:
                    tcols = {str(c["name"]).lower(): str(c["name"]) for c in self.table_columns(tbl)}
                except Exception:
                    tcols = {}
                for wc in where_cols:
                    real_c = tcols.get(wc.lower())
                    if real_c:
                        rec = f"CREATE INDEX idx_{tbl}_{real_c} ON {safe_ident(tbl)}({safe_ident(real_c)});"
                        if rec not in recommendations:
                            recommendations.append(rec)
        return {
            "sql": q,
            "elapsed_ms": elapsed_ms,
            "row_count": len(rows),
            "columns": cols,
            "plan": plan_lines,
            "full_table_scans": full_scans,
            "index_recommendations": recommendations,
        }

    def capture_table_snapshot(self, table: str, label: str, *, key_column: str = "id") -> dict[str, Any]:
        """Capture a named point-in-time JSON snapshot of all rows in ``table`` for row-level diffing."""
        self._ensure_r26_tables()
        tname = str(table).strip()
        lbl = str(label or "").strip()
        if not lbl:
            raise ValueError("Snapshot label cannot be empty")
        cols, rows = self.execute_sql(f"SELECT * FROM {safe_ident(tname)}")
        records = [dict(zip(cols, r)) for r in rows]
        from datetime import datetime as _dt

        now_s = _dt.now().strftime("%Y-%m-%dT%H:%M:%S")
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_table_snapshots(table_name, label, key_column, captured_at, rows_json) "
            "VALUES (?, ?, ?, ?, ?)",
            (tname, lbl, str(key_column or "id").strip(), now_s, json.dumps(records, ensure_ascii=False, default=str)),
        )
        self.conn.commit()
        return {"table": tname, "label": lbl, "key_column": str(key_column or "id").strip(), "row_count": len(records), "captured_at": now_s}

    def list_table_snapshots(self, table: str | None = None) -> list[dict[str, Any]]:
        self._ensure_r26_tables()
        if table:
            rows = self.conn.execute(
                "SELECT table_name, label, key_column, captured_at, rows_json FROM _hms_table_snapshots WHERE table_name = ? ORDER BY id ASC",
                (str(table).strip(),),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT table_name, label, key_column, captured_at, rows_json FROM _hms_table_snapshots ORDER BY id ASC"
            ).fetchall()
        return [
            {
                "table": str(r[0]),
                "label": str(r[1]),
                "key_column": str(r[2]),
                "captured_at": str(r[3]),
                "row_count": len(json.loads(str(r[4] or "[]"))),
            }
            for r in rows
        ]

    def diff_table_snapshots(self, table: str, label_before: str, label_after: str) -> dict[str, Any]:
        """Compare two named table snapshots by key_column, returning added, removed, and modified rows."""
        self._ensure_r26_tables()
        tname = str(table).strip()
        r1 = self.conn.execute(
            "SELECT key_column, rows_json FROM _hms_table_snapshots WHERE table_name = ? AND label = ?",
            (tname, str(label_before).strip()),
        ).fetchone()
        r2 = self.conn.execute(
            "SELECT key_column, rows_json FROM _hms_table_snapshots WHERE table_name = ? AND label = ?",
            (tname, str(label_after).strip()),
        ).fetchone()
        if r1 is None or r2 is None:
            raise ValueError("One or both snapshots not found")
        kcol = str(r1[0] or "id")
        d1 = {str(rec.get(kcol, i)): rec for i, rec in enumerate(json.loads(str(r1[1] or "[]")))}
        d2 = {str(rec.get(kcol, i)): rec for i, rec in enumerate(json.loads(str(r2[1] or "[]")))}
        added = [d2[k] for k in d2 if k not in d1]
        removed = [d1[k] for k in d1 if k not in d2]
        modified: list[dict[str, Any]] = []
        for k in d1:
            if k in d2 and d1[k] != d2[k]:
                changes = {col: {"before": d1[k].get(col), "after": d2[k].get(col)} for col in set(d1[k]) | set(d2[k]) if d1[k].get(col) != d2[k].get(col)}
                modified.append({"key": k, "changes": changes})
        return {
            "table": tname,
            "before": str(label_before),
            "after": str(label_after),
            "key_column": kcol,
            "added": added,
            "removed": removed,
            "modified": modified,
        }

    def save_switchboard_item(self, label: str, target_type: str, target_name: str, *, sort_order: int = 0) -> dict[str, Any]:
        """Create or update an Access 16 Switchboard navigation menu entry linking Tables/Queries/Forms/Reports/Macros."""
        self._ensure_r26_tables()
        tt = str(target_type or "form").strip().lower()
        if tt not in ("table", "query", "form", "report", "macro"):
            tt = "form"
        lbl = str(label or "").strip()
        if not lbl:
            raise ValueError("Switchboard label cannot be empty")
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_switchboard_items(label, target_type, target_name, sort_order) VALUES (?, ?, ?, ?)",
            (lbl, tt, str(target_name or "").strip(), int(sort_order)),
        )
        self.conn.commit()
        return {"label": lbl, "target_type": tt, "target_name": str(target_name or "").strip(), "sort_order": int(sort_order)}

    def list_switchboard_items(self) -> list[dict[str, Any]]:
        self._ensure_r26_tables()
        rows = self.conn.execute(
            "SELECT label, target_type, target_name, sort_order FROM _hms_switchboard_items ORDER BY sort_order ASC, id ASC"
        ).fetchall()
        return [{"label": str(r[0]), "target_type": str(r[1]), "target_name": str(r[2]), "sort_order": int(r[3])} for r in rows]

    def delete_switchboard_item(self, label: str) -> bool:
        self._ensure_r26_tables()
        cur = self.conn.execute("DELETE FROM _hms_switchboard_items WHERE label = ?", (str(label).strip(),))
        self.conn.commit()
        return int(cur.rowcount or 0) > 0

    # ── Round 27 Access 16 Parity: Database Documenter, Find Duplicates/Unmatched Wizards & Parameterized Queries ──

    def _ensure_r27_tables(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_param_queries (
                name TEXT PRIMARY KEY,
                sql_template TEXT NOT NULL,
                params_json TEXT NOT NULL DEFAULT '[]',
                description TEXT NOT NULL DEFAULT ''
            )
            """
        )
        self.conn.commit()

    def generate_database_documentation(
        self,
        *,
        fmt: str = "markdown",
        dest: str | Path | None = None,
    ) -> dict[str, Any]:
        """Access 16 Database Documenter: inspect tables, columns, FKs, indexes, views, triggers & export Markdown/HTML."""
        import html as _html

        tables_raw = [
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name"
            ).fetchall()
        ]
        views_raw = [
            {"name": str(r[0]), "sql": str(r[1] or "")}
            for r in self.conn.execute(
                "SELECT name, sql FROM sqlite_master WHERE type='view' ORDER BY name"
            ).fetchall()
        ]
        triggers_raw = [
            {"name": str(r[0]), "table": str(r[1] or ""), "sql": str(r[2] or "")}
            for r in self.conn.execute(
                "SELECT name, tbl_name, sql FROM sqlite_master WHERE type='trigger' ORDER BY name"
            ).fetchall()
        ]
        table_docs: list[dict[str, Any]] = []
        for tname in tables_raw:
            qt = safe_ident(tname)
            cols = [
                {
                    "name": str(c[1]),
                    "type": str(c[2] or ""),
                    "notnull": bool(c[3]),
                    "default": c[4],
                    "pk": bool(c[5]),
                }
                for c in self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
            ]
            fks = [
                {
                    "from": str(f[3]),
                    "to_table": str(f[2]),
                    "to_col": str(f[4]),
                    "on_update": str(f[5]),
                    "on_delete": str(f[6]),
                }
                for f in self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()
            ]
            idxs = [
                {"name": str(ix[1]), "unique": bool(ix[2]), "origin": str(ix[3])}
                for ix in self.conn.execute(f"PRAGMA index_list({qt})").fetchall()
            ]
            rc = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
            table_docs.append(
                {
                    "name": tname,
                    "row_count": rc,
                    "columns": cols,
                    "foreign_keys": fks,
                    "indexes": idxs,
                }
            )
        fmt_l = str(fmt or "markdown").strip().lower()
        if fmt_l == "html":
            parts = ["<html><body><h1>HMS-EDATA Database Documentation</h1>"]
            for td in table_docs:
                parts.append(f"<h2>Table: {_html.escape(td['name'])} ({td['row_count']} rows)</h2><table border='1' cellpadding='4'><tr><th>Column</th><th>Type</th><th>PK</th><th>Not Null</th></tr>")
                for c in td["columns"]:
                    parts.append(f"<tr><td>{_html.escape(c['name'])}</td><td>{_html.escape(c['type'])}</td><td>{'YES' if c['pk'] else ''}</td><td>{'YES' if c['notnull'] else ''}</td></tr>")
                parts.append("</table>")
                if td["foreign_keys"]:
                    parts.append("<ul>" + "".join(f"<li>FK: {_html.escape(f['from'])} -&gt; {_html.escape(f['to_table'])}.{_html.escape(f['to_col'])}</li>" for f in td["foreign_keys"]) + "</ul>")
            if views_raw:
                parts.append("<h2>Views</h2><ul>" + "".join(f"<li><b>{_html.escape(v['name'])}</b></li>" for v in views_raw) + "</ul>")
            if triggers_raw:
                parts.append("<h2>Triggers</h2><ul>" + "".join(f"<li><b>{_html.escape(tr['name'])}</b> on {_html.escape(tr['table'])}</li>" for tr in triggers_raw) + "</ul>")
            parts.append("</body></html>")
            rendered = "\n".join(parts)
        else:
            lines = ["# HMS-EDATA Database Documentation", ""]
            for td in table_docs:
                lines.append(f"## Table `{td['name']}` ({td['row_count']} rows)")
                lines.append("| Column | Type | PK | Not Null |")
                lines.append("| --- | --- | --- | --- |")
                for c in td["columns"]:
                    lines.append(f"| `{c['name']}` | `{c['type']}` | {'YES' if c['pk'] else ''} | {'YES' if c['notnull'] else ''} |")
                if td["foreign_keys"]:
                    lines.append("")
                    for fk in td["foreign_keys"]:
                        lines.append(f"- FK `{fk['from']}` -> `{fk['to_table']}.{fk['to_col']}`")
                if td["indexes"]:
                    for ix in td["indexes"]:
                        lines.append(f"- Index `{ix['name']}` (unique={ix['unique']})")
                lines.append("")
            if views_raw:
                lines.append("## Views")
                for v in views_raw:
                    lines.append(f"- `{v['name']}`")
                lines.append("")
            if triggers_raw:
                lines.append("## Triggers")
                for tr in triggers_raw:
                    lines.append(f"- `{tr['name']}` on `{tr['table']}`")
                lines.append("")
            rendered = "\n".join(lines)
        out_path = ""
        if dest is not None:
            p = Path(dest)
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(rendered, encoding="utf-8")
            out_path = str(p)
        return {
            "table_count": len(table_docs),
            "view_count": len(views_raw),
            "trigger_count": len(triggers_raw),
            "tables": table_docs,
            "views": views_raw,
            "triggers": triggers_raw,
            "format": fmt_l,
            "content": rendered,
            "path": out_path,
        }

    def find_duplicate_records(self, table: str, columns: list[str]) -> dict[str, Any]:
        """Access 16 Find Duplicates Query Wizard: generate & execute GROUP BY ... HAVING COUNT(*) > 1."""
        qt = safe_ident(table)
        clean_cols = [str(c).strip() for c in columns if str(c).strip()]
        if not clean_cols:
            raise ValueError("At least one column is required")
        qcols = [safe_ident(c) for c in clean_cols]
        col_list = ", ".join(qcols)
        sql = f"SELECT {col_list}, COUNT(*) AS dup_count FROM {qt} GROUP BY {col_list} HAVING COUNT(*) > 1 ORDER BY dup_count DESC"
        grp_rows = self.conn.execute(sql).fetchall()
        groups: list[dict[str, Any]] = []
        matching_rows: list[dict[str, Any]] = []
        for gr in grp_rows:
            key_vals = {clean_cols[i]: gr[i] for i in range(len(clean_cols))}
            groups.append({"keys": key_vals, "count": int(gr[len(clean_cols)])})
            where_parts = []
            bind_vals: list[Any] = []
            for cname, qcol in zip(clean_cols, qcols):
                v = key_vals[cname]
                if v is None:
                    where_parts.append(f"{qcol} IS NULL")
                else:
                    where_parts.append(f"{qcol} = ?")
                    bind_vals.append(v)
            cur = self.conn.execute(f"SELECT * FROM {qt} WHERE {' AND '.join(where_parts)}", tuple(bind_vals))
            hdrs = [d[0] for d in (cur.description or [])]
            for mr in cur.fetchall():
                matching_rows.append(dict(zip(hdrs, mr)))
        return {
            "table": table,
            "columns": clean_cols,
            "sql": sql,
            "duplicate_group_count": len(groups),
            "groups": groups,
            "matching_rows": matching_rows,
        }

    def find_unmatched_records(
        self,
        left_table: str,
        right_table: str,
        left_col: str,
        right_col: str,
    ) -> dict[str, Any]:
        """Access 16 Find Unmatched Query Wizard: generate & execute LEFT JOIN ... WHERE right.col IS NULL."""
        ql = safe_ident(left_table)
        qr = safe_ident(right_table)
        qlc = safe_ident(left_col)
        qrc = safe_ident(right_col)
        sql = f"SELECT l.* FROM {ql} AS l LEFT JOIN {qr} AS r ON l.{qlc} = r.{qrc} WHERE r.{qrc} IS NULL"
        cur = self.conn.execute(sql)
        hdrs = [d[0] for d in (cur.description or [])]
        rows = [dict(zip(hdrs, r)) for r in cur.fetchall()]
        return {
            "left_table": left_table,
            "right_table": right_table,
            "left_col": left_col,
            "right_col": right_col,
            "sql": sql,
            "unmatched_count": len(rows),
            "rows": rows,
        }

    def save_parameter_query(
        self,
        name: str,
        sql_template: str,
        param_defs: list[dict[str, Any]] | None = None,
        *,
        description: str = "",
    ) -> dict[str, Any]:
        """Persist an Access-style named parameterized SQL query (:param) in _hms_param_queries."""
        self._ensure_r27_tables()
        nm = str(name or "").strip()
        sql_t = str(sql_template or "").strip()
        if not nm or not sql_t:
            raise ValueError("Parameter query name and SQL template are required")
        pdefs = list(param_defs or [])
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_param_queries(name, sql_template, params_json, description) VALUES (?, ?, ?, ?)",
            (nm, sql_t, json.dumps(pdefs, ensure_ascii=False), str(description or "").strip()),
        )
        self.conn.commit()
        return {"name": nm, "sql_template": sql_t, "param_defs": pdefs, "description": str(description or "").strip()}

    def list_parameter_queries(self) -> list[dict[str, Any]]:
        self._ensure_r27_tables()
        rows = self.conn.execute(
            "SELECT name, sql_template, params_json, description FROM _hms_param_queries ORDER BY name ASC"
        ).fetchall()
        return [
            {
                "name": str(r[0]),
                "sql_template": str(r[1]),
                "param_defs": json.loads(str(r[2] or "[]")),
                "description": str(r[3] or ""),
            }
            for r in rows
        ]

    def run_parameter_query(self, name: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        """Execute a saved parameterized query with type-coerced defaults and bound named parameters."""
        self._ensure_r27_tables()
        row = self.conn.execute(
            "SELECT sql_template, params_json FROM _hms_param_queries WHERE name = ?",
            (str(name).strip(),),
        ).fetchone()
        if row is None:
            raise ValueError(f"Unknown parameter query: {name}")
        sql_t = str(row[0])
        pdefs = json.loads(str(row[1] or "[]"))
        supplied = dict(params or {})
        bound: dict[str, Any] = {}
        for pd in pdefs:
            pname = str(pd.get("name") or "").strip()
            if not pname:
                continue
            raw_v = supplied.get(pname, pd.get("default"))
            ptype = str(pd.get("type") or "str").strip().lower()
            if raw_v is None:
                bound[pname] = None
            elif ptype in ("int", "integer"):
                bound[pname] = int(raw_v)
            elif ptype in ("float", "real", "number"):
                bound[pname] = float(raw_v)
            else:
                bound[pname] = str(raw_v)
        for k, v in supplied.items():
            if k not in bound:
                bound[k] = v
        cur = self.conn.execute(sql_t, bound)
        hdrs = [d[0] for d in (cur.description or [])]
        rows = [dict(zip(hdrs, r)) for r in cur.fetchall()]
        return {"name": str(name).strip(), "params": bound, "columns": hdrs, "row_count": len(rows), "rows": rows}

    # ── Round 28 Access Pro Parity: Cross-Column Check Rules, Pivot Cube, Column Lineage & Synthetic Seeder ──

    @staticmethod
    def _qident(name: str) -> str:
        return '"' + str(name).replace('"', '""') + '"'

    def _ensure_r28_tables(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_table_check_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                rule_name TEXT NOT NULL,
                sql_predicate TEXT NOT NULL,
                message TEXT NOT NULL DEFAULT '',
                UNIQUE(table_name, rule_name)
            )
            """
        )
        self.conn.commit()

    def add_table_check_rule(
        self,
        table: str,
        rule_name: str,
        sql_predicate: str,
        message: str = "",
    ) -> dict[str, Any]:
        """Register an Access Table-Level Cross-Column Validation Rule (evaluated safely per row)."""
        self._ensure_r28_tables()
        t = str(table).strip()
        rn = str(rule_name).strip()
        pred = str(sql_predicate).strip()
        if not t or not rn or not pred:
            raise ValueError("table, rule_name, and sql_predicate are required")
        # Basic safety check: predicate must be a single boolean expression, no DDL/DML semicolons
        low = pred.lower()
        if ";" in pred or any(tok in low for tok in ("drop ", "delete ", "update ", "insert ", "alter ", "pragma ")):
            raise ValueError("Unsafe SQL predicate rejected")
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_table_check_rules(table_name, rule_name, sql_predicate, message) VALUES (?,?,?,?)",
            (t, rn, pred, str(message or f"Rule '{rn}' violated").strip()),
        )
        self.conn.commit()
        return {"table": t, "rule_name": rn, "sql_predicate": pred, "message": str(message or f"Rule '{rn}' violated").strip()}

    def list_table_check_rules(self, table: str | None = None) -> list[dict[str, Any]]:
        self._ensure_r28_tables()
        if table:
            rows = self.conn.execute(
                "SELECT table_name, rule_name, sql_predicate, message FROM _hms_table_check_rules WHERE table_name = ? ORDER BY rule_name",
                (str(table).strip(),),
            ).fetchall()
        else:
            rows = self.conn.execute(
                "SELECT table_name, rule_name, sql_predicate, message FROM _hms_table_check_rules ORDER BY table_name, rule_name"
            ).fetchall()
        return [
            {"table": r[0], "rule_name": r[1], "sql_predicate": r[2], "message": r[3]}
            for r in rows
        ]

    def evaluate_table_check_rules(self, table: str) -> dict[str, Any]:
        """Evaluate all cross-column table validation rules and report offending rowids."""
        self._ensure_r28_tables()
        t = str(table).strip()
        q_t = self._qident(t)
        rules = self.list_table_check_rules(t)
        violations: list[dict[str, Any]] = []
        for rl in rules:
            pred = rl["sql_predicate"]
            cur = self.conn.execute(f"SELECT rowid, * FROM {q_t} WHERE NOT ({pred})")
            cols = [d[0] for d in (cur.description or [])]
            for row in cur.fetchall():
                rec = dict(zip(cols, row))
                violations.append(
                    {
                        "rule_name": rl["rule_name"],
                        "rowid": rec.get("rowid"),
                        "message": rl["message"],
                        "row": {k: v for k, v in rec.items() if k != "rowid"},
                    }
                )
        return {
            "table": t,
            "rules_checked": len(rules),
            "violation_count": len(violations),
            "passed": len(violations) == 0,
            "violations": violations,
        }

    def build_pivot_cube(
        self,
        table: str,
        row_field: str,
        col_field: str,
        value_field: str,
        agg: str = "SUM",
    ) -> dict[str, Any]:
        """Build a multi-dimensional Pivot Cube with Row/Col/Grand Totals and % of Row & % of Grand Total."""
        q_t = self._qident(table)
        q_r = self._qident(row_field)
        q_c = self._qident(col_field)
        q_v = self._qident(value_field)
        agg_u = str(agg or "SUM").strip().upper()
        if agg_u not in ("SUM", "COUNT", "AVG", "MIN", "MAX"):
            agg_u = "SUM"
        rows_raw = self.conn.execute(
            f"SELECT COALESCE(CAST({q_r} AS TEXT), '(Blank)'), COALESCE(CAST({q_c} AS TEXT), '(Blank)'), {agg_u}({q_v}) "
            f"FROM {q_t} GROUP BY 1, 2 ORDER BY 1, 2"
        ).fetchall()
        row_keys = sorted({str(r[0]) for r in rows_raw})
        col_keys = sorted({str(r[1]) for r in rows_raw})
        matrix: dict[str, dict[str, float]] = {rk: {ck: 0.0 for ck in col_keys} for rk in row_keys}
        for rk, ck, val in rows_raw:
            matrix[str(rk)][str(ck)] = float(val or 0.0)
        row_totals = {rk: round(sum(matrix[rk].values()), 4) for rk in row_keys}
        col_totals = {ck: round(sum(matrix[rk][ck] for rk in row_keys), 4) for ck in col_keys}
        grand_total = round(sum(row_totals.values()), 4)
        pct_of_grand: dict[str, dict[str, float]] = {}
        pct_of_row: dict[str, dict[str, float]] = {}
        for rk in row_keys:
            rt = row_totals[rk]
            pct_of_row[rk] = {ck: round((matrix[rk][ck] / rt * 100.0) if rt else 0.0, 2) for ck in col_keys}
            pct_of_grand[rk] = {ck: round((matrix[rk][ck] / grand_total * 100.0) if grand_total else 0.0, 2) for ck in col_keys}
        return {
            "table": table,
            "agg": agg_u,
            "row_field": row_field,
            "col_field": col_field,
            "value_field": value_field,
            "row_keys": row_keys,
            "col_keys": col_keys,
            "matrix": matrix,
            "row_totals": row_totals,
            "col_totals": col_totals,
            "grand_total": grand_total,
            "pct_of_row": pct_of_row,
            "pct_of_grand": pct_of_grand,
        }

    def trace_column_impact(self, table: str, column: str) -> dict[str, Any]:
        """Trace every downstream view, trigger, FK, saved query, param query, form, and report referencing a column."""
        import re as _re

        t = str(table).strip()
        col = str(column).strip()
        rx_col = _re.compile(rf"(?i)\b{_re.escape(col)}\b")
        rx_tbl = _re.compile(rf"(?i)\b{_re.escape(t)}\b")
        impacts: dict[str, list[str]] = {
            "views": [],
            "triggers": [],
            "foreign_keys": [],
            "saved_queries": [],
            "param_queries": [],
            "forms": [],
            "reports": [],
        }
        for name, sql_t in self.conn.execute("SELECT name, COALESCE(sql,'') FROM sqlite_master WHERE type='view'").fetchall():
            if rx_tbl.search(sql_t) and rx_col.search(sql_t):
                impacts["views"].append(str(name))
        for name, tbl_n, sql_t in self.conn.execute("SELECT name, tbl_name, COALESCE(sql,'') FROM sqlite_master WHERE type='trigger'").fetchall():
            if (str(tbl_n).lower() == t.lower() or rx_tbl.search(sql_t)) and rx_col.search(sql_t):
                impacts["triggers"].append(str(name))
        for other_t in self.list_tables():
            for fk_row in self.conn.execute(f"PRAGMA foreign_key_list({self._qident(other_t)})").fetchall():
                fk_tbl, fk_from, fk_to = str(fk_row[2]), str(fk_row[3]), str(fk_row[4])
                if (
                    (other_t.lower() == t.lower() and fk_from.lower() == col.lower())
                    or (fk_tbl.lower() == t.lower() and fk_to.lower() == col.lower())
                ):
                    impacts["foreign_keys"].append(f"{other_t}.{fk_from} -> {fk_tbl}.{fk_to}")
        for tbl_meta, key_col, text_col, bucket in [
            ("_hms_queries", "name", "sql_text", "saved_queries"),
            ("_hms_param_queries", "name", "sql_template", "param_queries"),
            ("_hms_reports", "name", "source_sql", "reports"),
        ]:
            try:
                for nm, body in self.conn.execute(f"SELECT {key_col}, COALESCE({text_col},'') FROM {tbl_meta}").fetchall():
                    if rx_tbl.search(body) and rx_col.search(body):
                        impacts[bucket].append(str(nm))
            except Exception:
                pass
        try:
            for nm, src_t, layout in self.conn.execute("SELECT name, source_table, COALESCE(layout_json,'') FROM _hms_forms").fetchall():
                if str(src_t).lower() == t.lower() and (not layout or layout == "{}" or rx_col.search(layout)):
                    impacts["forms"].append(str(nm))
        except Exception:
            pass
        total_refs = sum(len(v) for v in impacts.values())
        return {"table": t, "column": col, "total_impacts": total_refs, "safe_to_drop": total_refs == 0, "impacts": impacts}

    def generate_synthetic_rows(self, table: str, count: int = 10, seed: int = 42) -> dict[str, Any]:
        """Inspect table columns & FK parent keys and insert N realistic synthetic rows for load/report testing."""
        import random as _rand

        rng = _rand.Random(int(seed))
        t = str(table).strip()
        q_t = self._qident(t)
        cols_info = self.table_columns(t)
        fks = {
            str(r[3]): (str(r[2]), str(r[4]))
            for r in self.conn.execute(f"PRAGMA foreign_key_list({q_t})").fetchall()
        }
        fk_pools: dict[str, list[Any]] = {}
        for col_n, (ptbl, pcol) in fks.items():
            try:
                vals = [r[0] for r in self.conn.execute(f"SELECT {self._qident(pcol)} FROM {self._qident(ptbl)} LIMIT 200").fetchall()]
                if vals:
                    fk_pools[col_n] = vals
            except Exception:
                pass
        insert_cols = [c for c in cols_info if not (c.get("pk") and "INT" in str(c.get("type") or "").upper())]
        if not insert_cols:
            return {"table": t, "inserted": 0, "columns": []}
        col_names = [str(c["name"]) for c in insert_cols]
        q_cols = ", ".join(self._qident(cn) for cn in col_names)
        placeholders = ", ".join("?" for _ in col_names)
        sql = f"INSERT INTO {q_t} ({q_cols}) VALUES ({placeholders})"
        inserted = 0
        for idx in range(max(1, min(500, int(count)))):
            vals: list[Any] = []
            for ci in insert_cols:
                cn = str(ci["name"])
                ct = str(ci.get("type") or "TEXT").upper()
                low = cn.lower()
                if cn in fk_pools:
                    vals.append(rng.choice(fk_pools[cn]))
                elif "INT" in ct:
                    vals.append(rng.randint(1, 500))
                elif any(k in ct for k in ("REAL", "FLOAT", "NUM", "DEC", "DOUBLE")):
                    vals.append(round(rng.uniform(10.0, 9999.0), 2))
                elif "email" in low:
                    vals.append(f"user{seed}_{idx + 1}@hms.vn")
                elif any(k in low for k in ("phone", "tel", "dienthoai")):
                    vals.append(f"09{rng.randint(10000000, 99999999)}")
                elif any(k in low for k in ("date", "ngay")):
                    vals.append(f"2026-{rng.randint(1,12):02d}-{rng.randint(1,28):02d}")
                else:
                    vals.append(f"{cn}_{seed}_{idx + 1}")
            self.conn.execute(sql, vals)
            inserted += 1
        self.conn.commit()
        return {"table": t, "inserted": inserted, "columns": col_names}

    # ── Round 29 Access Pro Parity: Row Versioning & Rollback, Typed CSV Import, Data Quality Profiler & ERD Export ──

    def _ensure_r29_tables(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_row_versions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                pk_value TEXT NOT NULL,
                action TEXT NOT NULL,
                snapshot_json TEXT NOT NULL,
                recorded_at TEXT NOT NULL DEFAULT (datetime('now'))
            )
            """
        )

    def enable_row_versioning(
        self,
        table: str,
        *,
        pk_column: str = "id",
        snapshot_existing: bool = True,
    ) -> dict[str, Any]:
        """Install SQLite AFTER INSERT/UPDATE/DELETE triggers capturing full JSON row snapshots into _hms_row_versions."""
        t = str(table).strip()
        if t not in self.list_tables():
            raise ValueError(f"Table not found: {table!r}")
        self._ensure_r29_tables()
        cols = [str(c["name"]) for c in self.table_columns(t)]
        pk = str(pk_column or "id").strip()
        if pk not in cols:
            pk_cols = [str(c["name"]) for c in self.table_columns(t) if c.get("pk")]
            pk = pk_cols[0] if pk_cols else cols[0]
        q_t = self._qident(t)
        q_pk = self._qident(pk)
        t_esc = t.replace("'", "''")
        new_obj = ", ".join(f"'{c.replace(chr(39), chr(39)*2)}', NEW.{self._qident(c)}" for c in cols)
        old_obj = ", ".join(f"'{c.replace(chr(39), chr(39)*2)}', OLD.{self._qident(c)}" for c in cols)
        created: list[str] = []
        specs = (
            ("ins", "INSERT", f"CAST(NEW.{q_pk} AS TEXT)", f"json_object({new_obj})"),
            ("upd", "UPDATE", f"CAST(NEW.{q_pk} AS TEXT)", f"json_object({new_obj})"),
            ("del", "DELETE", f"CAST(OLD.{q_pk} AS TEXT)", f"json_object({old_obj})"),
        )
        for suf, act, pk_expr, json_expr in specs:
            trg = f"_hms_ver_{t}_{suf}"
            q_trg = self._qident(trg)
            self.conn.execute(f"DROP TRIGGER IF EXISTS {q_trg}")
            self.conn.execute(
                f"CREATE TRIGGER {q_trg} AFTER {act} ON {q_t} BEGIN "
                f"INSERT INTO _hms_row_versions(table_name, pk_value, action, snapshot_json) "
                f"VALUES ('{t_esc}', COALESCE({pk_expr}, ''), '{act}', {json_expr}); END"
            )
            created.append(trg)
        initial = 0
        if snapshot_existing:
            q_cols = ", ".join(self._qident(c) for c in cols)
            for row in self.conn.execute(f"SELECT {q_cols} FROM {q_t}").fetchall():
                rec = dict(zip(cols, row))
                self.conn.execute(
                    "INSERT INTO _hms_row_versions(table_name, pk_value, action, snapshot_json) VALUES (?, ?, 'BASELINE', ?)",
                    (t, str(rec.get(pk, "")), json.dumps(rec, ensure_ascii=False)),
                )
                initial += 1
        self.conn.commit()
        return {"table": t, "pk_column": pk, "triggers": created, "initial_snapshots": initial}

    def get_row_change_history(self, table: str, pk_value: Any) -> list[dict[str, Any]]:
        """Return chronological row snapshots recorded in _hms_row_versions for a given table & primary key."""
        self._ensure_r29_tables()
        rows = self.conn.execute(
            "SELECT id, action, snapshot_json, recorded_at FROM _hms_row_versions "
            "WHERE table_name = ? AND pk_value = ? ORDER BY id ASC",
            (str(table).strip(), str(pk_value)),
        ).fetchall()
        out: list[dict[str, Any]] = []
        for r in rows:
            try:
                snap = json.loads(str(r[2]))
            except Exception:
                snap = {}
            out.append({"version_id": int(r[0]), "action": str(r[1]), "recorded_at": str(r[3]), "row": snap})
        return out

    def rollback_row_to_version(self, table: str, version_id: int) -> dict[str, Any]:
        """Restore a row (updated or deleted) back to a historical JSON snapshot from _hms_row_versions."""
        self._ensure_r29_tables()
        t = str(table).strip()
        row = self.conn.execute(
            "SELECT snapshot_json FROM _hms_row_versions WHERE id = ? AND table_name = ?",
            (int(version_id), t),
        ).fetchone()
        if not row:
            raise ValueError(f"Version #{version_id} not found for table {t!r}")
        snap = json.loads(str(row[0]))
        if not isinstance(snap, dict) or not snap:
            raise ValueError("Invalid snapshot payload")
        valid_cols = {str(c["name"]) for c in self.table_columns(t)}
        cols = [k for k in snap.keys() if k in valid_cols]
        q_cols = ", ".join(self._qident(c) for c in cols)
        ph = ", ".join("?" for _ in cols)
        vals = [snap[c] for c in cols]
        self.conn.execute(f"INSERT OR REPLACE INTO {self._qident(t)} ({q_cols}) VALUES ({ph})", vals)
        self.conn.commit()
        return {"table": t, "version_id": int(version_id), "restored_row": {c: snap[c] for c in cols}}

    def infer_and_import_typed_csv(
        self,
        csv_path: str | Path,
        table_name: str,
        *,
        delimiter: str = ",",
    ) -> dict[str, Any]:
        """Infer SQLite column types (INTEGER/REAL/DATE/TEXT) from CSV values, create table, and import typed rows."""
        import csv as _csv

        p = Path(csv_path)
        t = str(table_name).strip()
        with p.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = _csv.reader(fh, delimiter=delimiter)
            raw_rows = list(reader)
        if not raw_rows:
            raise ValueError("CSV file is empty")
        headers = [re.sub(r"[^\w]+", "_", h.strip()).strip("_") or f"col_{i + 1}" for i, h in enumerate(raw_rows[0])]
        data_rows = [r for r in raw_rows[1:] if any(c.strip() for c in r)]
        int_re = re.compile(r"^[+-]?\d+$")
        real_re = re.compile(r"^[+-]?(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?$")
        date_re = re.compile(r"^\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2})?)?$")
        col_specs: list[dict[str, str]] = []
        for ci, h in enumerate(headers):
            vals = [r[ci].strip() for r in data_rows if ci < len(r) and r[ci].strip() != ""]
            if not vals:
                ctype = "TEXT"
            elif all(int_re.match(v) for v in vals):
                ctype = "INTEGER"
            elif all(int_re.match(v) or real_re.match(v) for v in vals):
                ctype = "REAL"
            elif all(date_re.match(v) for v in vals):
                ctype = "DATE"
            else:
                ctype = "TEXT"
            col_specs.append({"name": h, "inferred_type": ctype})
        q_t = self._qident(t)
        self.conn.execute(f"DROP TABLE IF EXISTS {q_t}")
        defs = ", ".join(f"{self._qident(cs['name'])} {cs['inferred_type']}" for cs in col_specs)
        self.conn.execute(f"CREATE TABLE {q_t} ({defs})")
        q_cols = ", ".join(self._qident(cs["name"]) for cs in col_specs)
        ph = ", ".join("?" for _ in col_specs)
        inserted = 0
        for r in data_rows:
            coerced: list[Any] = []
            for ci, cs in enumerate(col_specs):
                raw_v = r[ci].strip() if ci < len(r) else ""
                if raw_v == "":
                    coerced.append(None)
                elif cs["inferred_type"] == "INTEGER":
                    coerced.append(int(raw_v))
                elif cs["inferred_type"] == "REAL":
                    coerced.append(float(raw_v))
                else:
                    coerced.append(raw_v)
            self.conn.execute(f"INSERT INTO {q_t} ({q_cols}) VALUES ({ph})", coerced)
            inserted += 1
        self.conn.commit()
        return {"table": t, "columns": col_specs, "row_count": inserted}

    def profile_table_data_quality(self, table: str) -> dict[str, Any]:
        """Compute per-column completeness, distinct cardinality, numeric min/max/mean, and top values."""
        t = str(table).strip()
        q_t = self._qident(t)
        cols = self.table_columns(t)
        total_rows = int(self.conn.execute(f"SELECT COUNT(*) FROM {q_t}").fetchone()[0])
        profiles: list[dict[str, Any]] = []
        for ci in cols:
            cn = str(ci["name"])
            q_c = self._qident(cn)
            null_cnt = int(
                self.conn.execute(f"SELECT COUNT(*) FROM {q_t} WHERE {q_c} IS NULL OR CAST({q_c} AS TEXT) = ''").fetchone()[0]
            )
            dist_cnt = int(
                self.conn.execute(f"SELECT COUNT(DISTINCT {q_c}) FROM {q_t} WHERE {q_c} IS NOT NULL AND CAST({q_c} AS TEXT) != ''").fetchone()[0]
            )
            vals = [r[0] for r in self.conn.execute(f"SELECT {q_c} FROM {q_t} WHERE {q_c} IS NOT NULL AND CAST({q_c} AS TEXT) != ''").fetchall()]
            nums: list[float] = []
            for v in vals:
                if isinstance(v, (int, float)):
                    nums.append(float(v))
                else:
                    try:
                        nums.append(float(str(v)))
                    except ValueError:
                        pass
            is_num = bool(vals) and len(nums) == len(vals)
            top_rows = self.conn.execute(
                f"SELECT {q_c}, COUNT(*) AS cnt FROM {q_t} WHERE {q_c} IS NOT NULL AND CAST({q_c} AS TEXT) != '' "
                f"GROUP BY {q_c} ORDER BY cnt DESC, {q_c} ASC LIMIT 3"
            ).fetchall()
            profiles.append(
                {
                    "name": cn,
                    "type": str(ci.get("type") or "TEXT"),
                    "null_count": null_cnt,
                    "null_pct": round((null_cnt / total_rows * 100.0), 2) if total_rows else 0.0,
                    "distinct_count": dist_cnt,
                    "min": min(nums) if is_num else (min(str(v) for v in vals) if vals else None),
                    "max": max(nums) if is_num else (max(str(v) for v in vals) if vals else None),
                    "mean": round(sum(nums) / len(nums), 4) if is_num else None,
                    "top_values": [{"value": r[0], "count": int(r[1])} for r in top_rows],
                }
            )
        return {"table": t, "row_count": total_rows, "columns": profiles}

    def export_erd_diagram(
        self,
        *,
        dest_svg: str | Path | None = None,
        dest_html: str | Path | None = None,
    ) -> dict[str, Any]:
        """Generate a Mermaid erDiagram and standalone SVG/HTML Entity-Relationship Diagram of the database schema."""
        import html as _html

        tables = self.list_tables()
        fks = self.list_relationships()
        mmd_lines = ["erDiagram"]
        tbl_cols: dict[str, list[dict[str, Any]]] = {}
        for t in tables:
            cols = self.table_columns(t)
            tbl_cols[t] = cols
            safe_t = re.sub(r"[^\w]+", "_", t)
            mmd_lines.append(f"    {safe_t} {{")
            for c in cols:
                ct = re.sub(r"[^\w]+", "_", str(c.get("type") or "TEXT")) or "TEXT"
                cn = re.sub(r"[^\w]+", "_", str(c["name"]))
                pk_tag = " PK" if c.get("pk") else ""
                mmd_lines.append(f"        {ct} {cn}{pk_tag}")
            mmd_lines.append("    }")
        for fk in fks:
            ft = re.sub(r"[^\w]+", "_", str(fk["from_table"]))
            tt = re.sub(r"[^\w]+", "_", str(fk["to_table"]))
            mmd_lines.append(f'    {tt} ||--o{{ {ft} : "{fk["from_col"]}->{fk["to_col"]}"')
        mermaid_txt = "\n".join(mmd_lines)

        # Layout SVG entity cards in a clean grid
        cols_grid = max(1, min(3, len(tables) or 1))
        card_w = 230
        gap_x, gap_y = 64, 52
        pad = 28
        positions: dict[str, tuple[int, int, int, int]] = {}
        cur_y_row = [pad] * ((len(tables) + cols_grid - 1) // cols_grid + 1)
        row_heights: dict[int, int] = {}
        for idx, t in enumerate(tables):
            r_i = idx // cols_grid
            h = 34 + max(1, len(tbl_cols[t])) * 20 + 10
            row_heights[r_i] = max(row_heights.get(r_i, 0), h)
        y_acc = pad
        for r_i in range(len(row_heights)):
            cur_y_row[r_i] = y_acc
            y_acc += row_heights[r_i] + gap_y
        svg_w = max(520, pad * 2 + cols_grid * card_w + max(0, cols_grid - 1) * gap_x)
        svg_h = max(260, y_acc + pad)
        svg_parts = [
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{svg_w}" height="{svg_h}" viewBox="0 0 {svg_w} {svg_h}">',
            '<defs><marker id="arr" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse"><path d="M 0 1 L 10 5 L 0 9 z" fill="#8B1A87"/></marker></defs>',
            f'<rect width="{svg_w}" height="{svg_h}" fill="#F8FAFC"/>',
        ]
        for idx, t in enumerate(tables):
            r_i, c_i = idx // cols_grid, idx % cols_grid
            x = pad + c_i * (card_w + gap_x)
            y = cur_y_row[r_i]
            h = 34 + max(1, len(tbl_cols[t])) * 20 + 10
            positions[t] = (x, y, card_w, h)
            svg_parts.append(f'<rect x="{x}" y="{y}" width="{card_w}" height="{h}" rx="6" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1.5"/>')
            svg_parts.append(f'<rect x="{x}" y="{y}" width="{card_w}" height="28" rx="6" fill="#8B1A87"/>')
            svg_parts.append(f'<text x="{x + 10}" y="{y + 19}" fill="#FFFFFF" font-family="Segoe UI,sans-serif" font-size="13" font-weight="bold">{_html.escape(t)}</text>')
            for ci, col in enumerate(tbl_cols[t]):
                cy = y + 46 + ci * 20
                pk_pfx = "PK " if col.get("pk") else "   "
                lbl = f"{pk_pfx}{col['name']} : {col.get('type') or 'TEXT'}"
                svg_parts.append(f'<text x="{x + 10}" y="{cy}" fill="#1E293B" font-family="Consolas,monospace" font-size="11">{_html.escape(lbl)}</text>')
        for fk in fks:
            p1 = positions.get(str(fk["from_table"]))
            p2 = positions.get(str(fk["to_table"]))
            if p1 and p2:
                x1, y1 = p1[0] + p1[2] // 2, p1[1] + p1[3] // 2
                x2, y2 = p2[0] + p2[2] // 2, p2[1] + p2[3] // 2
                svg_parts.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="#8B1A87" stroke-width="1.8" marker-end="url(#arr)"/>')
        svg_parts.append("</svg>")
        svg_txt = "\n".join(svg_parts)
        svg_path = ""
        html_path = ""
        if dest_svg is not None:
            sp = Path(dest_svg)
            sp.parent.mkdir(parents=True, exist_ok=True)
            sp.write_text(svg_txt, encoding="utf-8")
            svg_path = str(sp)
        if dest_html is not None:
            hp = Path(dest_html)
            hp.parent.mkdir(parents=True, exist_ok=True)
            hp.write_text(
                "<!doctype html><html><head><meta charset='utf-8'><title>HMS-EDATA ERD</title>"
                "<style>body{font-family:'Segoe UI',sans-serif;margin:20px;background:#f1f5f9}"
                "pre{background:#0f172a;color:#e2e8f0;padding:12px;border-radius:6px;overflow:auto}</style></head><body>"
                f"<h1>HMS-EDATA Entity-Relationship Diagram</h1>{svg_txt}<h2>Mermaid Source</h2><pre>{_html.escape(mermaid_txt)}</pre></body></html>",
                encoding="utf-8",
            )
            html_path = str(hp)
        return {
            "table_count": len(tables),
            "relationship_count": len(fks),
            "mermaid": mermaid_txt,
            "svg": svg_txt,
            "svg_path": svg_path,
            "html_path": html_path,
        }

    # ── Round 30 Access Pro Parity: Schema Migration Diff, Upsert Staging Merge, JSON Schema Bundle & Numeric Anomalies ──

    def generate_schema_migration_diff(self, target_db_path: str | Path) -> dict[str, Any]:
        """Compare current DB (source) against ``target_db_path`` and emit executable forward SQL DDL statements."""
        tgt_conn = sqlite3.connect(str(target_db_path))
        tgt_conn.row_factory = sqlite3.Row
        try:
            src_tables = {
                str(r["name"]): str(r["sql"] or "")
                for r in self.conn.execute(
                    "SELECT name, sql FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%'"
                ).fetchall()
            }
            tgt_tables = {
                str(r["name"]): str(r["sql"] or "")
                for r in tgt_conn.execute(
                    "SELECT name, sql FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%'"
                ).fetchall()
            }
            src_views = {
                str(r["name"]): str(r["sql"] or "")
                for r in self.conn.execute("SELECT name, sql FROM sqlite_master WHERE type='view' AND name NOT LIKE 'sqlite_%'").fetchall()
            }
            tgt_views = {
                str(r["name"]): str(r["sql"] or "")
                for r in tgt_conn.execute("SELECT name, sql FROM sqlite_master WHERE type='view' AND name NOT LIKE 'sqlite_%'").fetchall()
            }
            src_idxs = {
                str(r["name"]): str(r["sql"] or "")
                for r in self.conn.execute(
                    "SELECT name, sql FROM sqlite_master WHERE type='index' AND sql IS NOT NULL AND name NOT LIKE 'sqlite_%'"
                ).fetchall()
            }
            tgt_idxs = {
                str(r["name"]): str(r["sql"] or "")
                for r in tgt_conn.execute(
                    "SELECT name, sql FROM sqlite_master WHERE type='index' AND sql IS NOT NULL AND name NOT LIKE 'sqlite_%'"
                ).fetchall()
            }

            added_tables: list[str] = []
            removed_tables: list[str] = []
            added_columns: list[dict[str, str]] = []
            ddl: list[str] = []

            for tname in sorted(src_tables):
                if tname not in tgt_tables:
                    added_tables.append(tname)
                    if src_tables[tname].strip():
                        ddl.append(src_tables[tname].strip().rstrip(";") + ";")
                else:
                    scols = {str(r["name"]): dict(r) for r in self.conn.execute(f"PRAGMA table_info({self._qident(tname)})").fetchall()}
                    tcols = {str(r["name"]): dict(r) for r in tgt_conn.execute(f"PRAGMA table_info({self._qident(tname)})").fetchall()}
                    for cname, cinfo in scols.items():
                        if cname not in tcols:
                            ctype = str(cinfo.get("type") or "TEXT").strip() or "TEXT"
                            dflt = cinfo.get("dflt_value")
                            dflt_sql = f" DEFAULT {dflt}" if dflt is not None else ""
                            stmt = f"ALTER TABLE {self._qident(tname)} ADD COLUMN {self._qident(cname)} {ctype}{dflt_sql};"
                            added_columns.append({"table": tname, "column": cname, "type": ctype})
                            ddl.append(stmt)
            for tname in sorted(tgt_tables):
                if tname not in src_tables:
                    removed_tables.append(tname)
            added_indexes: list[str] = []
            for iname in sorted(src_idxs):
                if iname not in tgt_idxs and src_idxs[iname].strip():
                    added_indexes.append(iname)
                    ddl.append(src_idxs[iname].strip().rstrip(";") + ";")
            added_views: list[str] = []
            for vname in sorted(src_views):
                if vname not in tgt_views and src_views[vname].strip():
                    added_views.append(vname)
                    ddl.append(src_views[vname].strip().rstrip(";") + ";")
            return {
                "identical": not (added_tables or removed_tables or added_columns or added_indexes or added_views),
                "added_tables": added_tables,
                "removed_tables": removed_tables,
                "added_columns": added_columns,
                "added_indexes": added_indexes,
                "added_views": added_views,
                "migration_sql": "\n".join(ddl),
                "statements": ddl,
            }
        finally:
            tgt_conn.close()

    def create_upsert_staging_merge(
        self,
        target_table: str,
        rows: list[dict[str, Any]],
        key_columns: list[str],
    ) -> dict[str, int]:
        """Transactionally upsert incoming dict rows into ``target_table`` matching on ``key_columns``."""
        t = str(target_table).strip()
        q_t = self._qident(t)
        valid_cols = [str(c["name"]) for c in self.table_columns(t)]
        if not valid_cols:
            raise ValueError(f"Table not found: {t}")
        keys = [str(k).strip() for k in (key_columns or []) if str(k).strip() in valid_cols]
        if not keys:
            raise ValueError("At least one valid key_column is required for upsert merge")
        inserted = 0
        updated = 0
        unchanged = 0
        self.conn.commit()
        try:
            self.conn.execute("BEGIN")
            for raw in rows or []:
                rec = {k: v for k, v in raw.items() if k in valid_cols}
                if any(k not in rec for k in keys):
                    continue
                where_sql = " AND ".join(f"{self._qident(k)} = ?" for k in keys)
                key_vals = [rec[k] for k in keys]
                existing = self.conn.execute(f"SELECT * FROM {q_t} WHERE {where_sql} LIMIT 1", key_vals).fetchone()
                if existing is None:
                    cols_ins = list(rec.keys())
                    q_cols = ", ".join(self._qident(c) for c in cols_ins)
                    ph = ", ".join("?" for _ in cols_ins)
                    self.conn.execute(f"INSERT INTO {q_t} ({q_cols}) VALUES ({ph})", [rec[c] for c in cols_ins])
                    inserted += 1
                else:
                    ex_d = dict(existing)
                    upd_cols = [c for c in rec if c not in keys and ex_d.get(c) != rec[c]]
                    if upd_cols:
                        set_sql = ", ".join(f"{self._qident(c)} = ?" for c in upd_cols)
                        vals = [rec[c] for c in upd_cols] + key_vals
                        self.conn.execute(f"UPDATE {q_t} SET {set_sql} WHERE {where_sql}", vals)
                        updated += 1
                    else:
                        unchanged += 1
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        return {
            "inserted": inserted,
            "updated": updated,
            "unchanged": unchanged,
            "total_processed": inserted + updated + unchanged,
        }

    def export_json_schema_bundle(self, dest_json: str | Path) -> dict[str, Any]:
        """Export all user tables, DDL schemas, and typed records into a SHA-256 verified JSON archive bundle."""
        import hashlib as _hl

        tables_payload: list[dict[str, Any]] = []
        total_rows = 0
        for t in self.list_tables():
            ddl_row = self.conn.execute(
                "SELECT sql FROM sqlite_master WHERE type='table' AND name=?", (t,)
            ).fetchone()
            cols = self.table_columns(t)
            q_t = self._qident(t)
            data = [dict(r) for r in self.conn.execute(f"SELECT * FROM {q_t}").fetchall()]
            total_rows += len(data)
            tables_payload.append(
                {
                    "name": t,
                    "sql": str(ddl_row["sql"] if ddl_row else ""),
                    "columns": cols,
                    "rows": data,
                }
            )
        core_bytes = json.dumps(tables_payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
        sha = _hl.sha256(core_bytes).hexdigest().upper()
        bundle = {
            "format": "HMS-EDATA-JSON-BUNDLE-V1",
            "sha256": sha,
            "table_count": len(tables_payload),
            "total_rows": total_rows,
            "tables": tables_payload,
        }
        out_p = Path(dest_json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(bundle, ensure_ascii=False, indent=2), encoding="utf-8")
        return {
            "path": str(out_p),
            "table_count": len(tables_payload),
            "total_rows": total_rows,
            "sha256": sha,
        }

    def import_json_schema_bundle(self, src_json: str | Path, *, replace_existing: bool = False) -> dict[str, Any]:
        """Verify SHA-256 checksum and restore tables + typed rows from an HMS-EDATA JSON schema bundle."""
        import hashlib as _hl

        bundle = json.loads(Path(src_json).read_text(encoding="utf-8"))
        if bundle.get("format") != "HMS-EDATA-JSON-BUNDLE-V1":
            raise ValueError("Unsupported JSON schema bundle format")
        tables_payload = bundle.get("tables") or []
        core_bytes = json.dumps(tables_payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
        actual_sha = _hl.sha256(core_bytes).hexdigest().upper()
        expected_sha = str(bundle.get("sha256") or "").strip().upper()
        if expected_sha and actual_sha != expected_sha:
            raise ValueError(f"JSON schema bundle checksum mismatch ({actual_sha[:12]} != {expected_sha[:12]})")
        restored_tables = 0
        restored_rows = 0
        self.conn.commit()
        try:
            self.conn.execute("BEGIN")
            for tbl in tables_payload:
                tname = str(tbl["name"])
                q_t = self._qident(tname)
                if replace_existing:
                    self.conn.execute(f"DROP TABLE IF EXISTS {q_t}")
                ddl = str(tbl.get("sql") or "").strip()
                if ddl:
                    ddl_safe = re.sub(r"^CREATE\s+TABLE\s+(?!IF\s+NOT\s+EXISTS)", "CREATE TABLE IF NOT EXISTS ", ddl, flags=re.I)
                    self.conn.execute(ddl_safe)
                rows = tbl.get("rows") or []
                for rec in rows:
                    cols = list(rec.keys())
                    q_cols = ", ".join(self._qident(c) for c in cols)
                    ph = ", ".join("?" for _ in cols)
                    self.conn.execute(f"INSERT OR REPLACE INTO {q_t} ({q_cols}) VALUES ({ph})", [rec[c] for c in cols])
                    restored_rows += 1
                restored_tables += 1
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        return {
            "tables_restored": restored_tables,
            "rows_restored": restored_rows,
            "verified_sha256": actual_sha,
        }

    def detect_numeric_anomalies(
        self,
        table: str,
        column: str,
        *,
        z_threshold: float = 2.5,
    ) -> dict[str, Any]:
        """Detect statistical numeric outliers via both Z-score (|z| >= z_threshold) and Tukey 1.5*IQR fences."""
        import math as _m

        t = str(table).strip()
        c = str(column).strip()
        q_t = self._qident(t)
        q_c = self._qident(c)
        raw_rows = self.conn.execute(f"SELECT rowid, {q_c} FROM {q_t} WHERE {q_c} IS NOT NULL").fetchall()
        pairs: list[tuple[int, float]] = []
        for r in raw_rows:
            try:
                pairs.append((int(r[0]), float(r[1])))
            except (TypeError, ValueError):
                continue
        n = len(pairs)
        if n == 0:
            return {"table": t, "column": c, "count": 0, "anomaly_count": 0, "anomalies": []}
        vals = sorted(v for _, v in pairs)
        mean = sum(vals) / n
        var = sum((v - mean) ** 2 for v in vals) / n
        std = _m.sqrt(var)

        def _pct(sorted_v: list[float], p: float) -> float:
            pos = (len(sorted_v) - 1) * p
            lo = int(_m.floor(pos))
            hi = int(_m.ceil(pos))
            return sorted_v[lo] + (sorted_v[hi] - sorted_v[lo]) * (pos - lo)

        q1 = _pct(vals, 0.25)
        med = _pct(vals, 0.50)
        q3 = _pct(vals, 0.75)
        iqr = q3 - q1
        low_fence = q1 - 1.5 * iqr
        high_fence = q3 + 1.5 * iqr
        z_thr = max(0.5, float(z_threshold))
        anomalies: list[dict[str, Any]] = []
        for rid, v in pairs:
            z = ((v - mean) / std) if std > 1e-12 else 0.0
            by_z = abs(z) >= z_thr
            by_iqr = (iqr > 1e-12) and (v < low_fence or v > high_fence)
            if by_z or by_iqr:
                anomalies.append(
                    {
                        "rowid": rid,
                        "value": v,
                        "z_score": round(z, 3),
                        "flagged_by": [m for m, cond in (("z_score", by_z), ("iqr", by_iqr)) if cond],
                    }
                )
        return {
            "table": t,
            "column": c,
            "count": n,
            "mean": round(mean, 4),
            "stddev": round(std, 4),
            "q1": round(q1, 4),
            "median": round(med, 4),
            "q3": round(q3, 4),
            "iqr": round(iqr, 4),
            "low_fence": round(low_fence, 4),
            "high_fence": round(high_fence, 4),
            "anomaly_count": len(anomalies),
            "anomalies": anomalies,
        }

    # ── Round 31 Access Pro Parity: SQL CRUD Templates, Functional Dependencies, Materialized Summary & Markdown Dict ──

    def generate_sql_crud_templates(self, table: str) -> dict[str, Any]:
        """Generate parameterized SQL CRUD & UPSERT templates from PRAGMA table_info."""
        t = str(table).strip()
        qt = self._qident(t)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table '{t}' not found")
        cols = [str(r[1]) for r in info]
        pk_cols = [str(r[1]) for r in sorted(info, key=lambda x: int(x[5] or 0)) if int(r[5] or 0) > 0]
        if not pk_cols:
            pk_cols = [cols[0]]
        non_pk = [c for c in cols if c not in pk_cols]
        qcols = ", ".join(self._qident(c) for c in cols)
        placeholders = ", ".join(f":{c}" for c in cols)
        where_pk = " AND ".join(f"{self._qident(c)} = :{c}" for c in pk_cols)
        set_clause = ", ".join(f"{self._qident(c)} = :{c}" for c in (non_pk or cols))
        conflict_cols = ", ".join(self._qident(c) for c in pk_cols)
        upsert_set = ", ".join(f"{self._qident(c)} = excluded.{self._qident(c)}" for c in non_pk) if non_pk else f"{self._qident(pk_cols[0])} = excluded.{self._qident(pk_cols[0])}"
        return {
            "table": t,
            "columns": cols,
            "pk_columns": pk_cols,
            "select_all": f"SELECT {qcols} FROM {qt};",
            "select_by_pk": f"SELECT {qcols} FROM {qt} WHERE {where_pk};",
            "insert": f"INSERT INTO {qt} ({qcols}) VALUES ({placeholders});",
            "update_by_pk": f"UPDATE {qt} SET {set_clause} WHERE {where_pk};",
            "delete_by_pk": f"DELETE FROM {qt} WHERE {where_pk};",
            "upsert": f"INSERT INTO {qt} ({qcols}) VALUES ({placeholders}) ON CONFLICT({conflict_cols}) DO UPDATE SET {upsert_set};",
        }

    def detect_functional_dependencies(
        self,
        table: str,
        *,
        max_determinants: int = 1,
    ) -> dict[str, Any]:
        """Discover exact functional dependencies (A -> B) across rows for 2NF/3NF normalization auditing."""
        from itertools import combinations as _combos

        t = str(table).strip()
        qt = self._qident(t)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table '{t}' not found")
        cols = [str(r[1]) for r in info]
        pk_set = {str(r[1]) for r in info if int(r[5] or 0) > 0}
        rows = self.conn.execute(f"SELECT {', '.join(self._qident(c) for c in cols)} FROM {qt} LIMIT 5000").fetchall()
        n_rows = len(rows)
        if n_rows < 2:
            return {"table": t, "row_count": n_rows, "dependencies": [], "normalization_hints": []}

        col_idx = {c: i for i, c in enumerate(cols)}
        deps: list[dict[str, Any]] = []
        hints: list[str] = []
        max_k = max(1, min(2, int(max_determinants)))
        for k in range(1, max_k + 1):
            for det in _combos(cols, k):
                det_idxs = [col_idx[c] for c in det]
                keys = [tuple(r[i] for i in det_idxs) for r in rows]
                distinct_keys = len(set(keys))
                if distinct_keys < 2:
                    continue
                is_cand_key = distinct_keys == n_rows
                for dep_col in cols:
                    if dep_col in det:
                        continue
                    di = col_idx[dep_col]
                    mapping: dict[tuple[Any, ...], Any] = {}
                    holds = True
                    dep_vals: set[Any] = set()
                    for r_i, key_t in enumerate(keys):
                        val = rows[r_i][di]
                        dep_vals.add(val)
                        if key_t in mapping and mapping[key_t] != val:
                            holds = False
                            break
                        mapping[key_t] = val
                    if holds and len(dep_vals) >= 2:
                        deps.append({
                            "determinant": list(det),
                            "dependent": dep_col,
                            "distinct_keys": distinct_keys,
                            "is_candidate_key": is_cand_key,
                        })
                        if not is_cand_key and not set(det).issubset(pk_set) and dep_col not in pk_set:
                            hints.append(
                                f"3NF candidate: {', '.join(det)} -> {dep_col} (non-key determinant; consider extracting lookup table)"
                            )
        return {
            "table": t,
            "row_count": n_rows,
            "dependency_count": len(deps),
            "dependencies": deps,
            "normalization_hints": hints,
        }

    def _ensure_r31_mat_views_table(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_mat_views (
                dest_table TEXT PRIMARY KEY,
                source_table TEXT NOT NULL,
                group_by_json TEXT NOT NULL,
                agg_specs_json TEXT NOT NULL,
                last_refreshed TEXT NOT NULL,
                row_count INTEGER NOT NULL DEFAULT 0
            )
            """
        )

    def create_materialized_summary_table(
        self,
        source_table: str,
        group_by_cols: list[str],
        agg_specs: list[dict[str, str]],
        dest_table: str,
    ) -> dict[str, Any]:
        """Create and populate a persistent materialized GROUP BY summary table registered in _hms_mat_views."""
        import datetime as _dt
        import json as _json

        src = str(source_table).strip()
        dst = str(dest_table).strip()
        if not src or not dst or src.lower() == dst.lower():
            raise ValueError("Source and destination table names must be non-empty and distinct")
        gb_cols = [str(c).strip() for c in (group_by_cols or []) if str(c).strip()]
        if not gb_cols:
            raise ValueError("At least one group_by column is required")
        allowed_funcs = {"SUM", "AVG", "COUNT", "MIN", "MAX", "COUNT_DISTINCT"}
        sel_parts = [self._qident(c) for c in gb_cols]
        clean_specs: list[dict[str, str]] = []
        for sp in agg_specs or []:
            col = str(sp.get("column") or "*").strip()
            fn = str(sp.get("func") or "COUNT").strip().upper()
            if fn not in allowed_funcs:
                raise ValueError(f"Unsupported aggregate function: {fn}")
            alias = str(sp.get("alias") or f"{fn.lower()}_{col.replace('*', 'all')}").strip()
            q_alias = self._qident(alias)
            if fn == "COUNT_DISTINCT":
                expr = f"COUNT(DISTINCT {self._qident(col)}) AS {q_alias}"
            elif col == "*" and fn == "COUNT":
                expr = f"COUNT(*) AS {q_alias}"
            else:
                expr = f"{fn}({self._qident(col)}) AS {q_alias}"
            sel_parts.append(expr)
            clean_specs.append({"column": col, "func": fn, "alias": alias})

        gb_sql = ", ".join(self._qident(c) for c in gb_cols)
        create_sql = f"CREATE TABLE {self._qident(dst)} AS SELECT {', '.join(sel_parts)} FROM {self._qident(src)} GROUP BY {gb_sql}"
        self._ensure_r31_mat_views_table()
        self.conn.execute(f"DROP TABLE IF EXISTS {self._qident(dst)}")
        self.conn.execute(create_sql)
        cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {self._qident(dst)}").fetchone()[0])
        now_iso = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.conn.execute(
            """
            INSERT INTO _hms_mat_views(dest_table, source_table, group_by_json, agg_specs_json, last_refreshed, row_count)
            VALUES (?,?,?,?,?,?)
            ON CONFLICT(dest_table) DO UPDATE SET
                source_table=excluded.source_table,
                group_by_json=excluded.group_by_json,
                agg_specs_json=excluded.agg_specs_json,
                last_refreshed=excluded.last_refreshed,
                row_count=excluded.row_count
            """,
            (dst, src, _json.dumps(gb_cols), _json.dumps(clean_specs), now_iso, cnt),
        )
        self.conn.commit()
        return {
            "dest_table": dst,
            "source_table": src,
            "row_count": cnt,
            "last_refreshed": now_iso,
            "sql": create_sql,
        }

    def refresh_materialized_summary(self, dest_table: str) -> dict[str, Any]:
        """Refresh a previously registered materialized summary table from its source table."""
        import json as _json

        dst = str(dest_table).strip()
        self._ensure_r31_mat_views_table()
        row = self.conn.execute(
            "SELECT source_table, group_by_json, agg_specs_json FROM _hms_mat_views WHERE dest_table=?",
            (dst,),
        ).fetchone()
        if row is None:
            raise ValueError(f"Materialized summary '{dst}' is not registered")
        return self.create_materialized_summary_table(
            str(row[0]),
            _json.loads(str(row[1])),
            _json.loads(str(row[2])),
            dst,
        )

    def export_database_markdown_dictionary(self, dest_md: str | Path) -> dict[str, Any]:
        """Export a complete GitHub-Flavored Markdown Data Dictionary covering tables, columns, FKs, indexes & views."""
        tables = [
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name"
            ).fetchall()
        ]
        views = [
            (str(r[0]), str(r[1] or ""))
            for r in self.conn.execute(
                "SELECT name, sql FROM sqlite_master WHERE type='view' ORDER BY name"
            ).fetchall()
        ]
        lines: list[str] = ["# HMS-EDATA Database Dictionary", ""]
        total_cols = 0
        total_fks = 0
        for t in tables:
            qt = self._qident(t)
            rc = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
            info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
            fks = self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()
            idxs = self.conn.execute(f"PRAGMA index_list({qt})").fetchall()
            total_cols += len(info)
            total_fks += len(fks)
            lines.append(f"## Table `{t}` ({rc} rows)")
            lines.append("")
            lines.append("| Column | Type | PK | Not Null | Default |")
            lines.append("| --- | --- | --- | --- | --- |")
            for col in info:
                lines.append(
                    f"| `{col[1]}` | `{col[2] or 'ANY'}` | {'YES' if col[5] else ''} | {'YES' if col[3] else ''} | `{col[4] if col[4] is not None else ''}` |"
                )
            lines.append("")
            if fks:
                lines.append("**Foreign Keys:**")
                for fk in fks:
                    lines.append(f"- `{fk[3]}` -> `{fk[2]}.{fk[4]}` (ON UPDATE {fk[5]}, ON DELETE {fk[6]})")
                lines.append("")
            if idxs:
                lines.append("**Indexes:** " + ", ".join(f"`{ix[1]}`" for ix in idxs))
                lines.append("")
        if views:
            lines.append("## Views")
            lines.append("")
            for vname, vsql in views:
                lines.append(f"### `{vname}`")
                lines.append(f"```sql\n{vsql}\n```")
                lines.append("")

        md_text = "\n".join(lines).strip() + "\n"
        out_p = Path(dest_md)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(md_text, encoding="utf-8")
        return {
            "path": str(out_p),
            "table_count": len(tables),
            "view_count": len(views),
            "total_columns": total_cols,
            "total_foreign_keys": total_fks,
            "chars": len(md_text),
        }

    # ── Round 32 Access Pro Parity: Index Advisor / EXPLAIN Plan, Query Benchmarker, JSONL Export/Import & SQL Linter ──

    def run_index_advisor_and_query_plan(self, sql: str) -> dict[str, Any]:
        """Run EXPLAIN QUERY PLAN and emit concrete CREATE INDEX recommendations for full table scans."""
        clean_sql = str(sql or "").strip().rstrip(";")
        if not clean_sql:
            raise ValueError("SQL query is empty")
        plan_rows = self.conn.execute(f"EXPLAIN QUERY PLAN {clean_sql}").fetchall()
        plan_steps = [
            {"id": int(r[0]), "parent": int(r[1]), "detail": str(r[3])}
            for r in plan_rows
        ]
        full_scans: list[str] = []
        for st in plan_steps:
            m = re.match(r"SCAN\s+([A-Za-z_][A-Za-z0-9_]*)", st["detail"], flags=re.IGNORECASE)
            if m and "USING INDEX" not in st["detail"].upper() and "USING COVERING INDEX" not in st["detail"].upper():
                tbl = m.group(1)
                if tbl not in full_scans:
                    full_scans.append(tbl)

        recommendations: list[dict[str, str]] = []
        for tbl in full_scans:
            try:
                cols = [str(r[1]) for r in self.conn.execute(f"PRAGMA table_info({self._qident(tbl)})").fetchall()]
                pk_cols = {str(r[1]).lower() for r in self.conn.execute(f"PRAGMA table_info({self._qident(tbl)})").fetchall() if r[5]}
                existing_first_cols: set[str] = set(pk_cols)
                for ix in self.conn.execute(f"PRAGMA index_list({self._qident(tbl)})").fetchall():
                    ix_cols = self.conn.execute(f"PRAGMA index_info({self._qident(str(ix[1]))})").fetchall()
                    if ix_cols:
                        existing_first_cols.add(str(ix_cols[0][2]).lower())
            except Exception:
                continue
            cand_cols: list[str] = []
            for col in cols:
                if col.lower() in existing_first_cols:
                    continue
                pat = rf"(?:\bWHERE\b|\bAND\b|\bOR\b|\bON\b|\bORDER\s+BY\b|\bGROUP\s+BY\b)[^;]*\b{re.escape(col)}\b"
                if re.search(pat, clean_sql, flags=re.IGNORECASE):
                    cand_cols.append(col)
            for col in cand_cols[:3]:
                idx_name = f"idx_{tbl}_{col}".lower()
                ddl = f"CREATE INDEX IF NOT EXISTS {self._qident(idx_name)} ON {self._qident(tbl)}({self._qident(col)});"
                recommendations.append({
                    "table": tbl,
                    "column": col,
                    "index_name": idx_name,
                    "ddl": ddl,
                    "reason": f"Full table SCAN on '{tbl}' filtering/ordering by unindexed column '{col}'.",
                })
        return {
            "sql": clean_sql,
            "plan_steps": plan_steps,
            "full_scan_tables": full_scans,
            "recommendations": recommendations,
            "uses_index": any("USING INDEX" in s["detail"].upper() or "SEARCH" in s["detail"].upper() for s in plan_steps),
        }

    def benchmark_sql_query(self, sql: str, *, iterations: int = 10) -> dict[str, Any]:
        """Benchmark a read-only SQL query across N iterations and report latency percentiles in milliseconds."""
        import statistics as _stats
        import time as _time

        clean_sql = str(sql or "").strip().rstrip(";")
        if not clean_sql or not re.match(r"^(SELECT|WITH|EXPLAIN|PRAGMA)\b", clean_sql, flags=re.IGNORECASE):
            raise ValueError("benchmark_sql_query only accepts read-only SELECT/WITH/PRAGMA queries")
        iters = max(1, min(200, int(iterations)))
        timings_ms: list[float] = []
        row_count = 0
        for _ in range(iters):
            t0 = _time.perf_counter()
            rows = self.conn.execute(clean_sql).fetchall()
            dt = (_time.perf_counter() - t0) * 1000.0
            timings_ms.append(dt)
            row_count = len(rows)
        timings_sorted = sorted(timings_ms)
        p95_idx = min(len(timings_sorted) - 1, max(0, int(round(0.95 * (len(timings_sorted) - 1)))))
        plan = [str(r[3]) for r in self.conn.execute(f"EXPLAIN QUERY PLAN {clean_sql}").fetchall()]
        return {
            "iterations": iters,
            "row_count": row_count,
            "min_ms": round(timings_sorted[0], 4),
            "median_ms": round(float(_stats.median(timings_sorted)), 4),
            "mean_ms": round(sum(timings_sorted) / len(timings_sorted), 4),
            "p95_ms": round(timings_sorted[p95_idx], 4),
            "max_ms": round(timings_sorted[-1], 4),
            "plan_summary": plan,
        }

    def export_table_jsonl(self, table: str, dest_jsonl: str | Path) -> dict[str, Any]:
        """Export a table as UTF-8 Newline-Delimited JSON (JSONL / NDJSON)."""
        qt = self._qident(table)
        cur = self.conn.execute(f"SELECT * FROM {qt}")
        cols = [d[0] for d in cur.description or []]
        out_p = Path(dest_jsonl)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        count = 0
        with out_p.open("w", encoding="utf-8", newline="\n") as fh:
            for row in cur.fetchall():
                obj = {cols[i]: row[i] for i in range(len(cols))}
                fh.write(json.dumps(obj, ensure_ascii=False) + "\n")
                count += 1
        return {"path": str(out_p), "table": table, "columns": cols, "rows": count, "bytes": out_p.stat().st_size}

    def import_table_jsonl(
        self,
        src_jsonl: str | Path,
        table_name: str,
        *,
        replace: bool = False,
    ) -> dict[str, Any]:
        """Import a UTF-8 JSONL / NDJSON file into a SQLite table with inferred column types."""
        in_p = Path(src_jsonl)
        records: list[dict[str, Any]] = []
        col_order: list[str] = []
        for raw_line in in_p.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line:
                continue
            obj = json.loads(line)
            if not isinstance(obj, dict):
                continue
            records.append(obj)
            for k in obj.keys():
                ks = str(k)
                if ks not in col_order:
                    col_order.append(ks)
        if not col_order:
            raise ValueError("JSONL file contains no valid JSON object rows")

        def _infer_type(col: str) -> str:
            vals = [r.get(col) for r in records if r.get(col) is not None]
            if not vals:
                return "TEXT"
            if all(isinstance(v, bool) or isinstance(v, int) for v in vals):
                return "INTEGER"
            if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals):
                return "REAL"
            return "TEXT"

        qt = self._qident(table_name)
        if replace:
            self.conn.execute(f"DROP TABLE IF EXISTS {qt}")
        col_defs = ", ".join(f"{self._qident(c)} {_infer_type(c)}" for c in col_order)
        self.conn.execute(f"CREATE TABLE IF NOT EXISTS {qt} ({col_defs})")
        qcols = ", ".join(self._qident(c) for c in col_order)
        qmarks = ", ".join("?" for _ in col_order)
        for rec in records:
            vals = [
                json.dumps(rec.get(c), ensure_ascii=False)
                if isinstance(rec.get(c), (dict, list))
                else rec.get(c)
                for c in col_order
            ]
            self.conn.execute(f"INSERT INTO {qt} ({qcols}) VALUES ({qmarks})", vals)
        self.conn.commit()
        return {"table": table_name, "columns": col_order, "rows_imported": len(records)}

    def lint_sql_query(self, sql: str) -> dict[str, Any]:
        """Static SQL quality & safety linter (SELECT *, missing WHERE on UPDATE/DELETE, NOT IN, leading wildcard LIKE, implicit CROSS JOIN)."""
        src = str(sql or "").strip()
        warnings: list[dict[str, str]] = []
        if re.search(r"\bSELECT\s+\*", src, flags=re.IGNORECASE):
            warnings.append({
                "code": "SELECT_STAR",
                "severity": "medium",
                "message": "Avoid SELECT * in production queries; enumerate columns explicitly.",
                "suggestion": "Replace '*' with explicit column names.",
            })
        if re.search(r"^\s*(UPDATE|DELETE)\b", src, flags=re.IGNORECASE) and not re.search(r"\bWHERE\b", src, flags=re.IGNORECASE):
            warnings.append({
                "code": "MUTATION_NO_WHERE",
                "severity": "high",
                "message": "UPDATE or DELETE statement has no WHERE clause and will mutate every row.",
                "suggestion": "Add an explicit WHERE predicate before executing.",
            })
        if re.search(r"\bNOT\s+IN\s*\(", src, flags=re.IGNORECASE):
            warnings.append({
                "code": "NOT_IN_NULL_RISK",
                "severity": "medium",
                "message": "NOT IN (...) yields empty results when the subquery produces any NULL.",
                "suggestion": "Prefer NOT EXISTS (...) or filter IS NOT NULL.",
            })
        if re.search(r"\bLIKE\s+'%[^']*'", src, flags=re.IGNORECASE):
            warnings.append({
                "code": "LEADING_WILDCARD_LIKE",
                "severity": "low",
                "message": "Leading wildcard LIKE '%...' prevents B-tree index usage.",
                "suggestion": "Use prefix matching LIKE 'term%' or FTS5 full-text search.",
            })
        if re.search(r"\bFROM\s+[A-Za-z0-9_\"`]+\s*,\s*[A-Za-z0-9_\"`]+", src, flags=re.IGNORECASE):
            warnings.append({
                "code": "IMPLICIT_CROSS_JOIN",
                "severity": "medium",
                "message": "Comma-separated FROM tables create an implicit CROSS JOIN.",
                "suggestion": "Use explicit INNER JOIN / LEFT JOIN ... ON ...",
            })
        penalty = sum({"high": 35, "medium": 18, "low": 10}.get(w["severity"], 10) for w in warnings)
        return {
            "warning_count": len(warnings),
            "high_severity_count": sum(1 for w in warnings if w["severity"] == "high"),
            "score": max(0, 100 - penalty),
            "warnings": warnings,
        }

    # ── Round 33 Access Pro Parity: Schema Diff, Table Statistics Profiler, Portable SQL Dump & Audit Trail Triggers ──

    def diff_database_schema(self, other_db_path: str | Path) -> dict[str, Any]:
        """Compare tables, columns, indexes, and views against another SQLite database and emit migration DDL."""
        other_conn = sqlite3.connect(str(other_db_path))
        other_conn.row_factory = sqlite3.Row
        try:
            def _introspect(conn: sqlite3.Connection) -> dict[str, Any]:
                tbls: dict[str, dict[str, Any]] = {}
                for r in conn.execute(
                    "SELECT name, sql FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
                ).fetchall():
                    tn = str(r["name"])
                    cols = {
                        str(c["name"]): {
                            "type": str(c["type"] or ""),
                            "notnull": int(c["notnull"] or 0),
                            "dflt_value": c["dflt_value"],
                            "pk": int(c["pk"] or 0),
                        }
                        for c in conn.execute(f"PRAGMA table_info({self._qident(tn)})").fetchall()
                    }
                    tbls[tn] = {"sql": str(r["sql"] or ""), "columns": cols}
                idxs = {
                    str(r["name"]): str(r["sql"] or "")
                    for r in conn.execute(
                        "SELECT name, sql FROM sqlite_master WHERE type='index' AND sql IS NOT NULL ORDER BY name"
                    ).fetchall()
                }
                views = {
                    str(r["name"]): str(r["sql"] or "")
                    for r in conn.execute(
                        "SELECT name, sql FROM sqlite_master WHERE type='view' ORDER BY name"
                    ).fetchall()
                }
                return {"tables": tbls, "indexes": idxs, "views": views}

            left = _introspect(self.conn)
            right = _introspect(other_conn)
            l_tbls, r_tbls = left["tables"], right["tables"]
            tables_only_in_current = sorted(set(l_tbls) - set(r_tbls))
            tables_only_in_other = sorted(set(r_tbls) - set(l_tbls))
            column_diffs: dict[str, dict[str, Any]] = {}
            migration_ddl: list[str] = []

            for tn in tables_only_in_other:
                if r_tbls[tn]["sql"]:
                    migration_ddl.append(r_tbls[tn]["sql"].rstrip(";") + ";")
            for tn in sorted(set(l_tbls) & set(r_tbls)):
                lc = l_tbls[tn]["columns"]
                rc = r_tbls[tn]["columns"]
                added_c = sorted(set(rc) - set(lc))
                removed_c = sorted(set(lc) - set(rc))
                changed_c = [
                    c for c in sorted(set(lc) & set(rc))
                    if lc[c]["type"].upper() != rc[c]["type"].upper() or lc[c]["notnull"] != rc[c]["notnull"]
                ]
                if added_c or removed_c or changed_c:
                    column_diffs[tn] = {
                        "added_in_other": added_c,
                        "removed_in_other": removed_c,
                        "type_or_null_changed": changed_c,
                    }
                    for ac in added_c:
                        ct = rc[ac]["type"] or "TEXT"
                        migration_ddl.append(f"ALTER TABLE {self._qident(tn)} ADD COLUMN {self._qident(ac)} {ct};")

            indexes_only_in_other = sorted(set(right["indexes"]) - set(left["indexes"]))
            views_only_in_other = sorted(set(right["views"]) - set(left["views"]))
            for idx_n in indexes_only_in_other:
                if right["indexes"][idx_n]:
                    migration_ddl.append(right["indexes"][idx_n].rstrip(";") + ";")
            for vw_n in views_only_in_other:
                if right["views"][vw_n]:
                    migration_ddl.append(right["views"][vw_n].rstrip(";") + ";")

            return {
                "tables_only_in_current": tables_only_in_current,
                "tables_only_in_other": tables_only_in_other,
                "column_diffs": column_diffs,
                "indexes_only_in_other": indexes_only_in_other,
                "views_only_in_other": views_only_in_other,
                "migration_ddl": migration_ddl,
                "identical": not (
                    tables_only_in_current
                    or tables_only_in_other
                    or column_diffs
                    or indexes_only_in_other
                    or views_only_in_other
                ),
            }
        finally:
            other_conn.close()

    def profile_table_statistics(self, table: str) -> dict[str, Any]:
        """Compute row count, per-column null %, distinct count, numeric min/max/mean/stddev & top-5 value frequencies."""
        import math as _math
        from collections import Counter as _Counter

        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table}")
        cols = [str(r["name"]) for r in info]
        rows = self.conn.execute(f"SELECT * FROM {qt}").fetchall()
        n_rows = len(rows)
        col_profiles: list[dict[str, Any]] = []
        for ci, cname in enumerate(cols):
            vals = [r[ci] for r in rows]
            nulls = sum(1 for v in vals if v is None or (isinstance(v, str) and v == ""))
            non_null = [v for v in vals if v is not None and not (isinstance(v, str) and v == "")]
            distinct_cnt = len(set(non_null))
            nums: list[float] = []
            for v in non_null:
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append(float(v))
            freq = _Counter(str(v) for v in non_null).most_common(5)
            prof: dict[str, Any] = {
                "column": cname,
                "declared_type": str(info[ci]["type"] or ""),
                "null_count": nulls,
                "null_pct": round(100.0 * nulls / max(1, n_rows), 2) if n_rows else 0.0,
                "distinct_count": distinct_cnt,
                "top_values": [{"value": k, "count": int(cnt)} for k, cnt in freq],
            }
            if nums:
                mean_v = sum(nums) / len(nums)
                var_v = sum((x - mean_v) ** 2 for x in nums) / len(nums)
                prof["numeric_stats"] = {
                    "count": len(nums),
                    "min": min(nums),
                    "max": max(nums),
                    "mean": round(mean_v, 4),
                    "stddev": round(_math.sqrt(var_v), 4),
                }
            col_profiles.append(prof)
        return {
            "table": table,
            "row_count": n_rows,
            "column_count": len(cols),
            "columns": col_profiles,
        }

    def export_table_sql_dump(
        self,
        table: str,
        dest_sql: str | Path,
        *,
        include_schema: bool = True,
        batch_size: int = 1,
    ) -> dict[str, Any]:
        """Export a portable SQL dump (CREATE TABLE + batched INSERT statements) for ``table``."""
        qt = self._qident(table)
        row_schema = self.conn.execute(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name=?",
            (table,),
        ).fetchone()
        if not row_schema:
            raise ValueError(f"Table not found: {table}")
        cur = self.conn.execute(f"SELECT * FROM {qt}")
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
        bsz = max(1, min(500, int(batch_size)))

        def _sql_lit(v: Any) -> str:
            if v is None:
                return "NULL"
            if isinstance(v, bool):
                return "1" if v else "0"
            if isinstance(v, (int, float)):
                return str(v)
            if isinstance(v, (bytes, bytearray)):
                return "X'" + bytes(v).hex().upper() + "'"
            return "'" + str(v).replace("'", "''") + "'"

        lines: list[str] = [f"-- HMS-EDATA SQL Dump for table {table}", "BEGIN TRANSACTION;"]
        if include_schema and row_schema["sql"]:
            lines.append(str(row_schema["sql"]).rstrip(";") + ";")
        qcols = ", ".join(self._qident(c) for c in cols)
        stmt_count = 0
        for i in range(0, len(rows), bsz):
            batch = rows[i : i + bsz]
            tuples = ", ".join("(" + ", ".join(_sql_lit(v) for v in r) + ")" for r in batch)
            lines.append(f"INSERT INTO {qt} ({qcols}) VALUES {tuples};")
            stmt_count += 1
        lines.append("COMMIT;")
        out_p = Path(dest_sql)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text("\n".join(lines) + "\n", encoding="utf-8")
        return {
            "path": str(out_p),
            "table": table,
            "row_count": len(rows),
            "insert_statements": stmt_count,
            "bytes": out_p.stat().st_size,
        }

    def create_audit_trail_triggers(self, table: str) -> dict[str, Any]:
        """Create ``_hms_audit_log`` and AFTER INSERT/UPDATE/DELETE triggers capturing row-level JSON snapshots."""
        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table}")
        cols = [str(r["name"]) for r in info]
        safe_tbl = re.sub(r"[^A-Za-z0-9_]", "_", table)
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                action TEXT NOT NULL,
                changed_at TEXT NOT NULL DEFAULT (datetime('now')),
                old_row_json TEXT,
                new_row_json TEXT
            )
            """
        )
        def _json_obj_expr(prefix: str) -> str:
            pairs = ", ".join(
                f"'{c.replace(chr(39), chr(39) * 2)}', {prefix}.{self._qident(c)}"
                for c in cols
            )
            return f"json_object({pairs})"

        old_expr = _json_obj_expr("OLD")
        new_expr = _json_obj_expr("NEW")
        esc_tbl = table.replace("'", "''")
        trig_names = [
            f"trg_hms_audit_{safe_tbl}_ins",
            f"trg_hms_audit_{safe_tbl}_upd",
            f"trg_hms_audit_{safe_tbl}_del",
        ]
        for tn in trig_names:
            self.conn.execute(f"DROP TRIGGER IF EXISTS {self._qident(tn)}")
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trig_names[0])} AFTER INSERT ON {qt} BEGIN "
            f"INSERT INTO _hms_audit_log(table_name, action, old_row_json, new_row_json) "
            f"VALUES ('{esc_tbl}', 'INSERT', NULL, {new_expr}); END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trig_names[1])} AFTER UPDATE ON {qt} BEGIN "
            f"INSERT INTO _hms_audit_log(table_name, action, old_row_json, new_row_json) "
            f"VALUES ('{esc_tbl}', 'UPDATE', {old_expr}, {new_expr}); END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trig_names[2])} AFTER DELETE ON {qt} BEGIN "
            f"INSERT INTO _hms_audit_log(table_name, action, old_row_json, new_row_json) "
            f"VALUES ('{esc_tbl}', 'DELETE', {old_expr}, NULL); END;"
        )
        self.conn.commit()
        return {
            "table": table,
            "audit_table": "_hms_audit_log",
            "triggers": trig_names,
            "columns_tracked": cols,
        }

    # ── Round 34 Access Pro Parity: FTS5 Full-Text Search, Deduplication, Health Report & PII Masking ──

    def create_fulltext_fts5_search_index(
        self,
        table: str,
        columns: list[str],
    ) -> dict[str, Any]:
        """Create a synchronized SQLite FTS5 full-text index with AFTER INSERT/UPDATE/DELETE triggers."""
        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table}")
        valid = {str(r["name"]) for r in info}
        chosen = [str(c).strip() for c in (columns or []) if str(c).strip() in valid]
        if not chosen:
            raise ValueError("At least one valid column is required for FTS5 indexing")
        safe_tbl = re.sub(r"[^A-Za-z0-9_]", "_", table)
        fts_name = f"_hms_fts_{safe_tbl}"
        qfts = self._qident(fts_name)
        trig_ins = f"trg_hms_fts_{safe_tbl}_ins"
        trig_upd = f"trg_hms_fts_{safe_tbl}_upd"
        trig_del = f"trg_hms_fts_{safe_tbl}_del"
        for tn in (trig_ins, trig_upd, trig_del):
            self.conn.execute(f"DROP TRIGGER IF EXISTS {self._qident(tn)}")
        self.conn.execute(f"DROP TABLE IF EXISTS {qfts}")
        fts_cols_ddl = ", ".join(["orig_rowid UNINDEXED"] + [self._qident(c) for c in chosen])
        self.conn.execute(f"CREATE VIRTUAL TABLE {qfts} USING fts5({fts_cols_ddl})")
        qcols_list = ", ".join(self._qident(c) for c in chosen)
        sel_cols = ", ".join(f"COALESCE(CAST({self._qident(c)} AS TEXT), '')" for c in chosen)
        self.conn.execute(f"INSERT INTO {qfts} (orig_rowid, {qcols_list}) SELECT rowid, {sel_cols} FROM {qt}")
        new_vals = ", ".join(f"COALESCE(CAST(NEW.{self._qident(c)} AS TEXT), '')" for c in chosen)
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trig_ins)} AFTER INSERT ON {qt} BEGIN "
            f"INSERT INTO {qfts}(orig_rowid, {qcols_list}) VALUES (NEW.rowid, {new_vals}); END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trig_del)} AFTER DELETE ON {qt} BEGIN "
            f"DELETE FROM {qfts} WHERE orig_rowid = OLD.rowid; END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trig_upd)} AFTER UPDATE ON {qt} BEGIN "
            f"DELETE FROM {qfts} WHERE orig_rowid = OLD.rowid; "
            f"INSERT INTO {qfts}(orig_rowid, {qcols_list}) VALUES (NEW.rowid, {new_vals}); END;"
        )
        self.conn.commit()
        indexed_rows = int(self.conn.execute(f"SELECT COUNT(*) FROM {qfts}").fetchone()[0])
        return {
            "table": table,
            "fts_table": fts_name,
            "columns": chosen,
            "indexed_rows": indexed_rows,
            "triggers": [trig_ins, trig_upd, trig_del],
        }

    def query_fulltext_fts5(
        self,
        table: str,
        query: str,
        *,
        limit: int = 50,
    ) -> dict[str, Any]:
        """Run a BM25-ranked SQLite FTS5 full-text query against an indexed table."""
        q_txt = str(query or "").strip()
        if not q_txt:
            return {"table": table, "query": "", "match_count": 0, "hits": []}
        safe_tbl = re.sub(r"[^A-Za-z0-9_]", "_", table)
        fts_name = f"_hms_fts_{safe_tbl}"
        exists = self.conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
            (fts_name,),
        ).fetchone()
        if not exists:
            raise ValueError(f"FTS5 index not created for table: {table}")
        qfts = self._qident(fts_name)
        qt = self._qident(table)
        lim = max(1, min(500, int(limit)))
        rows = self.conn.execute(
            f"SELECT f.orig_rowid AS _rowid, bm25({qfts}) AS _score, t.* "
            f"FROM {qfts} f JOIN {qt} t ON t.rowid = f.orig_rowid "
            f"WHERE {qfts} MATCH ? ORDER BY _score ASC LIMIT ?",
            (q_txt, lim),
        ).fetchall()
        hits: list[dict[str, Any]] = []
        for r in rows:
            d = dict(r)
            score = round(float(d.pop("_score", 0.0) or 0.0), 4)
            rid = int(d.pop("_rowid", 0) or 0)
            hits.append({"rowid": rid, "bm25_score": score, "row": d})
        return {
            "table": table,
            "fts_table": fts_name,
            "query": q_txt,
            "match_count": len(hits),
            "hits": hits,
        }

    def detect_duplicate_rows_and_deduplicate(
        self,
        table: str,
        key_columns: list[str],
        *,
        dry_run: bool = True,
    ) -> dict[str, Any]:
        """Find duplicate rows grouped by ``key_columns`` and optionally remove duplicates keeping MIN(rowid)."""
        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table}")
        valid = {str(r["name"]) for r in info}
        keys = [str(c).strip() for c in (key_columns or []) if str(c).strip() in valid]
        if not keys:
            raise ValueError("At least one valid key column is required")
        qkeys = ", ".join(self._qident(c) for c in keys)
        grp_rows = self.conn.execute(
            f"SELECT {qkeys}, COUNT(*) AS _cnt, MIN(rowid) AS _keep_rowid "
            f"FROM {qt} GROUP BY {qkeys} HAVING COUNT(*) > 1 ORDER BY _cnt DESC"
        ).fetchall()
        groups: list[dict[str, Any]] = []
        excess_total = 0
        for r in grp_rows:
            d = dict(r)
            cnt = int(d.pop("_cnt", 0) or 0)
            keep_rid = int(d.pop("_keep_rowid", 0) or 0)
            excess = max(0, cnt - 1)
            excess_total += excess
            groups.append({"key": d, "count": cnt, "keep_rowid": keep_rid, "excess": excess})
        deleted = 0
        if not dry_run and excess_total > 0:
            cur = self.conn.execute(
                f"DELETE FROM {qt} WHERE rowid NOT IN (SELECT MIN(rowid) FROM {qt} GROUP BY {qkeys})"
            )
            self.conn.commit()
            deleted = int(cur.rowcount or 0)
        return {
            "table": table,
            "key_columns": keys,
            "dry_run": bool(dry_run),
            "duplicate_groups": len(groups),
            "excess_rows": excess_total,
            "deleted_rows": deleted,
            "groups": groups,
        }

    def generate_database_health_and_fragmentation_report(self) -> dict[str, Any]:
        """Run SQLite PRAGMA integrity_check, storage & freelist fragmentation analysis, and object inventory."""
        ic_rows = [str(r[0]) for r in self.conn.execute("PRAGMA integrity_check").fetchall()]
        integrity_ok = len(ic_rows) == 1 and ic_rows[0].strip().lower() == "ok"
        page_count = int(self.conn.execute("PRAGMA page_count").fetchone()[0] or 0)
        freelist_count = int(self.conn.execute("PRAGMA freelist_count").fetchone()[0] or 0)
        page_size = int(self.conn.execute("PRAGMA page_size").fetchone()[0] or 4096)
        jmode = str(self.conn.execute("PRAGMA journal_mode").fetchone()[0] or "")
        size_bytes = page_count * page_size
        frag_pct = round(100.0 * freelist_count / max(1, page_count), 2)
        obj_counts: dict[str, int] = {"table": 0, "index": 0, "trigger": 0, "view": 0}
        for r in self.conn.execute(
            "SELECT type, COUNT(*) FROM sqlite_master WHERE name NOT LIKE 'sqlite_%' GROUP BY type"
        ).fetchall():
            t = str(r[0] or "")
            if t in obj_counts:
                obj_counts[t] = int(r[1] or 0)
        return {
            "integrity_ok": integrity_ok,
            "integrity_messages": ic_rows,
            "page_size_bytes": page_size,
            "page_count": page_count,
            "freelist_count": freelist_count,
            "size_bytes": size_bytes,
            "fragmentation_pct": frag_pct,
            "needs_vacuum": frag_pct >= 10.0,
            "journal_mode": jmode,
            "object_counts": obj_counts,
        }

    def mask_sensitive_pii_columns(
        self,
        table: str,
        column_modes: dict[str, str],
        *,
        dry_run: bool = True,
    ) -> dict[str, Any]:
        """Anonymize/mask PII columns ('email', 'phone', 'hash', 'redact') in-place or preview via dry_run."""
        import hashlib as _hashlib

        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table}")
        valid = {str(r["name"]) for r in info}
        active = {
            str(c).strip(): str(m or "redact").strip().lower()
            for c, m in (column_modes or {}).items()
            if str(c).strip() in valid
        }
        if not active:
            raise ValueError("No valid columns specified for PII masking")

        def _mask_val(val: Any, mode: str) -> str:
            if val is None:
                return ""
            s = str(val).strip()
            if not s:
                return ""
            if mode == "email" and "@" in s:
                local, dom = s.split("@", 1)
                prefix = local[:1] if local else "*"
                return f"{prefix}***@{dom}"
            if mode == "phone":
                digits = re.sub(r"\D+", "", s)
                tail = digits[-4:] if len(digits) >= 4 else digits
                return f"***-***-{tail}"
            if mode == "hash":
                return "sha256:" + _hashlib.sha256(s.encode("utf-8")).hexdigest()[:12]
            return "[REDACTED]"

        qcols = ", ".join(self._qident(c) for c in active)
        rows = self.conn.execute(f"SELECT rowid AS _rid, {qcols} FROM {qt} ORDER BY rowid ASC").fetchall()
        previews: list[dict[str, Any]] = []
        updated = 0
        cols_list = list(active.keys())
        set_clause = ", ".join(f"{self._qident(c)} = ?" for c in cols_list)
        for r in rows:
            rid = int(r["_rid"])
            masked_vals = [_mask_val(r[c], active[c]) for c in cols_list]
            if len(previews) < 10:
                previews.append({"rowid": rid, "masked": dict(zip(cols_list, masked_vals))})
            if not dry_run:
                self.conn.execute(f"UPDATE {qt} SET {set_clause} WHERE rowid = ?", [*masked_vals, rid])
                updated += 1
        if not dry_run and updated > 0:
            self.conn.commit()
        return {
            "table": table,
            "dry_run": bool(dry_run),
            "columns_masked": active,
            "rows_scanned": len(rows),
            "rows_updated": updated,
            "sample_previews": previews,
        }

    # ── Round 35 Access/DB Parity: Check Constraints, Pivot Crosstab, CSV Type Inference & ER Mermaid ──

    def create_table_check_constraint_validator(
        self,
        table: str,
        rules: list[dict[str, str]],
    ) -> dict[str, Any]:
        """Install SQLite BEFORE INSERT/UPDATE CHECK validation triggers and persist metadata."""
        qt = self._qident(table)
        cols = [str(r["name"]) for r in self.conn.execute(f"PRAGMA table_info({qt})").fetchall()]
        if not cols:
            raise ValueError(f"Table '{table}' does not exist")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_check_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                rule_name TEXT NOT NULL,
                expression TEXT NOT NULL,
                message TEXT NOT NULL,
                UNIQUE(table_name, rule_name)
            )
            """
        )
        installed: list[dict[str, str]] = []
        col_rx = re.compile(
            r"(?<!\.)\b(" + "|".join(re.escape(c) for c in sorted(cols, key=len, reverse=True)) + r")\b"
        )
        safe_tbl = re.sub(r"[^A-Za-z0-9_]", "_", table)
        for idx, rule in enumerate(rules or []):
            rname = str(rule.get("name") or f"chk_{idx + 1}").strip()
            safe_rname = re.sub(r"[^A-Za-z0-9_]", "_", rname) or f"chk_{idx + 1}"
            expr_raw = str(rule.get("expression") or "").strip()
            if not expr_raw:
                continue
            expr_sql = expr_raw if re.search(r"\bNEW\.", expr_raw, flags=re.IGNORECASE) else col_rx.sub(r"NEW.\1", expr_raw)
            msg = str(rule.get("message") or f"Check constraint '{rname}' failed").replace("'", "''")
            for op in ("INSERT", "UPDATE"):
                trg = f"_hms_chk_{safe_tbl}_{safe_rname}_{op.lower()}"
                self.conn.execute(f'DROP TRIGGER IF EXISTS "{trg}"')
                self.conn.execute(
                    f'CREATE TRIGGER "{trg}" BEFORE {op} ON {qt} '
                    f"BEGIN SELECT CASE WHEN NOT ({expr_sql}) THEN RAISE(ABORT, '{msg}') END; END;"
                )
            self.conn.execute(
                "INSERT OR REPLACE INTO _hms_check_rules(table_name, rule_name, expression, message) VALUES (?,?,?,?)",
                (table, rname, expr_sql, msg.replace("''", "'")),
            )
            installed.append({"name": rname, "expression": expr_sql, "message": msg.replace("''", "'")})
        self.conn.commit()
        return {
            "table": table,
            "rules_installed": len(installed),
            "rules": installed,
        }

    def generate_pivot_crosstab_table(
        self,
        source_table: str,
        row_col: str,
        pivot_col: str,
        val_col: str,
        *,
        agg: str = "SUM",
        dest_table: str = "",
    ) -> dict[str, Any]:
        """Compute an Access-style Crosstab Pivot query and optionally materialize it to a table."""
        agg_u = str(agg or "SUM").strip().upper()
        if agg_u not in ("SUM", "AVG", "COUNT", "MIN", "MAX"):
            raise ValueError(f"Unsupported aggregation: {agg}")
        qt = self._qident(source_table)
        qrow = self._qident(row_col)
        qpiv = self._qident(pivot_col)
        qval = self._qident(val_col)
        piv_rows = self.conn.execute(
            f"SELECT DISTINCT {qpiv} AS pv FROM {qt} WHERE {qpiv} IS NOT NULL ORDER BY {qpiv} ASC"
        ).fetchall()
        pivot_vals = [str(r["pv"]) for r in piv_rows]
        raw_rows = self.conn.execute(
            f"SELECT {qrow} AS rk, {qpiv} AS pk, {agg_u}({qval}) AS v "
            f"FROM {qt} GROUP BY {qrow}, {qpiv} ORDER BY {qrow} ASC"
        ).fetchall()
        grid_map: dict[Any, dict[str, Any]] = {}
        for r in raw_rows:
            rk = r["rk"]
            entry = grid_map.setdefault(rk, {row_col: rk, **{pv: 0.0 for pv in pivot_vals}})
            pk_s = str(r["pk"])
            if pk_s in entry:
                val = r["v"]
                entry[pk_s] = round(float(val), 4) if isinstance(val, float) else (val if val is not None else 0)
        out_rows = list(grid_map.values())
        dest = str(dest_table or "").strip()
        if dest:
            qd = self._qident(dest)
            self.conn.execute(f"DROP TABLE IF EXISTS {qd}")
            col_defs = [f"{self._qident(row_col)} TEXT"] + [f"{self._qident(pv)} REAL" for pv in pivot_vals]
            self.conn.execute(f"CREATE TABLE {qd} ({', '.join(col_defs)})")
            all_cols = [row_col] + pivot_vals
            qcols = ", ".join(self._qident(c) for c in all_cols)
            qmarks = ", ".join("?" for _ in all_cols)
            for row in out_rows:
                self.conn.execute(
                    f"INSERT INTO {qd} ({qcols}) VALUES ({qmarks})",
                    [row.get(c) for c in all_cols],
                )
            self.conn.commit()
        return {
            "source_table": source_table,
            "dest_table": dest,
            "agg": agg_u,
            "row_col": row_col,
            "pivot_col": pivot_col,
            "val_col": val_col,
            "pivot_columns": pivot_vals,
            "row_count": len(out_rows),
            "rows": out_rows,
        }

    def import_csv_with_type_inference(
        self,
        src_csv: str | Path,
        table_name: str,
        *,
        replace: bool = False,
    ) -> dict[str, Any]:
        """Import a CSV file into SQLite with automatic INTEGER / REAL / TEXT column type inference."""
        import csv as _csv

        p = Path(src_csv)
        with p.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = _csv.DictReader(fh)
            headers = [str(h).strip() for h in (reader.fieldnames or []) if str(h or "").strip()]
            raw_rows = list(reader)
        if not headers:
            raise ValueError("CSV file has no header columns")

        def _infer_col(vals: list[str]) -> str:
            non_empty = [v.strip() for v in vals if v is not None and v.strip() != ""]
            if not non_empty:
                return "TEXT"
            if all(re.fullmatch(r"[+-]?\d+", v) for v in non_empty):
                return "INTEGER"
            try:
                for v in non_empty:
                    float(v)
                return "REAL"
            except ValueError:
                return "TEXT"

        inferred: dict[str, str] = {h: _infer_col([str(r.get(h) or "") for r in raw_rows]) for h in headers}
        qt = self._qident(table_name)
        if replace:
            self.conn.execute(f"DROP TABLE IF EXISTS {qt}")
        col_defs = ", ".join(f"{self._qident(h)} {inferred[h]}" for h in headers)
        self.conn.execute(f"CREATE TABLE IF NOT EXISTS {qt} ({col_defs})")
        qcols = ", ".join(self._qident(h) for h in headers)
        qmarks = ", ".join("?" for _ in headers)
        imported = 0
        for r in raw_rows:
            vals: list[Any] = []
            for h in headers:
                raw_v = str(r.get(h) or "").strip()
                if raw_v == "":
                    vals.append(None)
                elif inferred[h] == "INTEGER":
                    vals.append(int(raw_v))
                elif inferred[h] == "REAL":
                    vals.append(float(raw_v))
                else:
                    vals.append(raw_v)
            self.conn.execute(f"INSERT INTO {qt} ({qcols}) VALUES ({qmarks})", vals)
            imported += 1
        self.conn.commit()
        return {
            "table_name": table_name,
            "columns": headers,
            "inferred_types": inferred,
            "rows_imported": imported,
        }

    def export_database_er_diagram_mermaid(self, dest_mmd: str | Path | None = None) -> dict[str, Any]:
        """Generate a Mermaid erDiagram reflecting all user tables, columns, PKs, and foreign keys."""
        tbls = [
            str(r["name"])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' "
                "AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name ASC"
            ).fetchall()
        ]
        lines = ["erDiagram"]
        rels: list[tuple[str, str, str]] = []
        for t in tbls:
            qt = self._qident(t)
            safe_t = re.sub(r"[^A-Za-z0-9_]", "_", t)
            fks = self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()
            fk_cols = {str(fk["from"]) for fk in fks}
            for fk in fks:
                parent = re.sub(r"[^A-Za-z0-9_]", "_", str(fk["table"]))
                rels.append((parent, safe_t, f"{fk['from']} -> {fk['to']}"))
            lines.append(f"    {safe_t} {{")
            for col in self.conn.execute(f"PRAGMA table_info({qt})").fetchall():
                cname = re.sub(r"[^A-Za-z0-9_]", "_", str(col["name"]))
                ctype = re.sub(r"[^A-Za-z0-9_]", "_", str(col["type"] or "TEXT").upper()) or "TEXT"
                tags: list[str] = []
                if int(col["pk"] or 0):
                    tags.append("PK")
                if str(col["name"]) in fk_cols:
                    tags.append("FK")
                tag_str = f" {','.join(tags)}" if tags else ""
                lines.append(f"        {ctype} {cname}{tag_str}")
            lines.append("    }")
        for parent, child, lbl in rels:
            lines.append(f'    {parent} ||--o{{ {child} : "{lbl}"')
        mmd = "\n".join(lines) + "\n"
        out_s = ""
        if dest_mmd is not None:
            p = Path(dest_mmd)
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(mmd, encoding="utf-8")
            out_s = str(p)
        return {
            "table_count": len(tbls),
            "relationship_count": len(rels),
            "mermaid": mmd,
            "path": out_s,
        }

    # ── Round 36 Access/DB Parity: Synthetic Seed Generator, Materialized Summary Views, HTML Report & Table Row Diff ──

    def generate_synthetic_seed_rows(
        self,
        table_name: str,
        *,
        row_count: int = 25,
        seed: int = 42,
    ) -> dict[str, Any]:
        """Deterministically populate a SQLite table with typed synthetic test rows respecting schema & PKs."""
        import random as _rnd

        qt = self._qident(table_name)
        cols_info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not cols_info:
            raise ValueError(f"Table '{table_name}' does not exist")
        rng = _rnd.Random(int(seed))
        insert_cols = [c for c in cols_info if not (int(c["pk"] or 0) == 1 and "INT" in str(c["type"] or "").upper())]
        if not insert_cols:
            insert_cols = list(cols_info)
        col_names = [str(c["name"]) for c in insert_cols]
        qcols = ", ".join(self._qident(n) for n in col_names)
        qmarks = ", ".join("?" for _ in col_names)
        n_rows = max(1, min(5000, int(row_count)))
        depts = ("Engineering", "Finance", "Operations", "Sales", "Quality")
        statuses = ("active", "pending", "approved", "archived")
        inserted = 0
        for i in range(1, n_rows + 1):
            vals: list[Any] = []
            for c in insert_cols:
                cname = str(c["name"]).lower()
                ctype = str(c["type"] or "TEXT").upper()
                if "INT" in ctype:
                    vals.append(i if int(c["pk"] or 0) else rng.randint(1, 500))
                elif any(k in ctype for k in ("REAL", "FLOA", "DOUB", "NUM", "DEC")):
                    vals.append(round(rng.uniform(10.0, 9999.0), 2))
                elif "email" in cname:
                    vals.append(f"user{i:03d}@hms.pro.vn")
                elif "date" in cname or cname.endswith("_at"):
                    vals.append(f"2026-{(i % 12) + 1:02d}-{(i % 27) + 1:02d}")
                elif "dept" in cname or "region" in cname or "category" in cname:
                    vals.append(depts[i % len(depts)])
                elif "status" in cname:
                    vals.append(statuses[i % len(statuses)])
                else:
                    vals.append(f"{cname}_{i:04d}")
            self.conn.execute(f"INSERT INTO {qt} ({qcols}) VALUES ({qmarks})", vals)
            inserted += 1
        self.conn.commit()
        return {
            "table_name": table_name,
            "columns": col_names,
            "rows_inserted": inserted,
            "seed": int(seed),
        }

    def create_materialized_summary_view(
        self,
        view_name: str,
        source_table: str,
        group_by_col: str,
        metrics: list[tuple[str, str, str]],
    ) -> dict[str, Any]:
        """Create and populate a persisted SQLite materialized summary table with metadata for one-click refresh."""
        import json as _json

        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_materialized_views (
                view_name TEXT PRIMARY KEY,
                source_table TEXT NOT NULL,
                group_by_col TEXT NOT NULL,
                metrics_json TEXT NOT NULL,
                refreshed_at TEXT NOT NULL
            )
            """
        )
        valid_aggs = {"COUNT", "SUM", "AVG", "MIN", "MAX"}
        norm_metrics: list[list[str]] = []
        for agg, col, alias in metrics:
            au = str(agg or "COUNT").strip().upper()
            if au not in valid_aggs:
                raise ValueError(f"Unsupported aggregate: {agg}")
            norm_metrics.append([au, str(col or "*").strip(), str(alias or f"{au.lower()}_{col}").strip()])
        self.conn.execute(
            "INSERT OR REPLACE INTO _hms_materialized_views(view_name, source_table, group_by_col, metrics_json, refreshed_at) "
            "VALUES (?, ?, ?, ?, datetime('now'))",
            (view_name, source_table, group_by_col, _json.dumps(norm_metrics)),
        )
        self.conn.commit()
        return self.refresh_materialized_summary_view(view_name)

    def refresh_materialized_summary_view(self, view_name: str) -> dict[str, Any]:
        """Recompute a registered materialized summary table from its source table."""
        import json as _json

        meta = self.conn.execute(
            "SELECT source_table, group_by_col, metrics_json FROM _hms_materialized_views WHERE view_name = ?",
            (view_name,),
        ).fetchone()
        if meta is None:
            raise ValueError(f"Materialized view '{view_name}' is not registered")
        src_t = str(meta["source_table"])
        grp_c = str(meta["group_by_col"])
        norm_metrics = _json.loads(str(meta["metrics_json"]))
        select_parts = [f"{self._qident(grp_c)} AS {self._qident(grp_c)}"]
        for au, col, alias in norm_metrics:
            expr = f"{au}(*)" if col == "*" else f"{au}({self._qident(col)})"
            select_parts.append(f"{expr} AS {self._qident(alias)}")
        qv = self._qident(view_name)
        qs = self._qident(src_t)
        self.conn.execute(f"DROP TABLE IF EXISTS {qv}")
        self.conn.execute(
            f"CREATE TABLE {qv} AS SELECT {', '.join(select_parts)} FROM {qs} GROUP BY {self._qident(grp_c)} ORDER BY {self._qident(grp_c)}"
        )
        self.conn.execute(
            "UPDATE _hms_materialized_views SET refreshed_at = datetime('now') WHERE view_name = ?",
            (view_name,),
        )
        self.conn.commit()
        rows = [dict(r) for r in self.conn.execute(f"SELECT * FROM {qv}").fetchall()]
        return {
            "view_name": view_name,
            "source_table": src_t,
            "group_by_col": grp_c,
            "row_count": len(rows),
            "rows": rows,
        }

    def export_query_result_to_html_report(
        self,
        sql: str,
        dest_html: str | Path,
        *,
        title: str = "HMS-EDATA Query Report",
    ) -> dict[str, Any]:
        """Execute a read-only SELECT query and export a clean styled HTML5 tabular report."""
        import html as _html

        sql_clean = str(sql or "").strip()
        if not sql_clean.upper().startswith(("SELECT ", "WITH ", "PRAGMA ")):
            raise ValueError("Only read-only SELECT/WITH/PRAGMA queries are allowed for HTML reports")
        cur = self.conn.execute(sql_clean)
        cols = [d[0] for d in (cur.description or [])]
        rows = cur.fetchall()
        ths = "".join(f"<th>{_html.escape(str(c))}</th>" for c in cols)
        trs: list[str] = []
        for r in rows:
            tds = "".join(f"<td>{_html.escape('' if r[i] is None else str(r[i]))}</td>" for i in range(len(cols)))
            trs.append(f"<tr>{tds}</tr>")
        doc = (
            "<!DOCTYPE html><html lang=\"en\"><head><meta charset=\"utf-8\"/>"
            f"<title>{_html.escape(title)}</title>"
            "<style>body{font-family:'Segoe UI',sans-serif;max-width:980px;margin:24px auto;color:#0f172a;}"
            "h1{color:#0f2b5b;border-bottom:2px solid #d97706;padding-bottom:6px;}"
            "table{width:100%;border-collapse:collapse;margin-top:14px;font-size:13px;}"
            "th{background:#0f2b5b;color:#fff;text-align:left;padding:8px 10px;}"
            "td{border-bottom:1px solid #e2e8f0;padding:7px 10px;}"
            "tr:nth-child(even) td{background:#f8fafc;}"
            ".meta{color:#475569;font-size:12px;}</style></head>"
            f"<body><h1>{_html.escape(title)}</h1>"
            f"<p class=\"meta\">Columns: {len(cols)} &bull; Rows: {len(rows)}</p>"
            f"<table><thead><tr>{ths}</tr></thead><tbody>{''.join(trs)}</tbody></table></body></html>\n"
        )
        out_p = Path(dest_html)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(doc, encoding="utf-8")
        return {
            "path": str(out_p),
            "title": title,
            "columns": cols,
            "row_count": len(rows),
            "html_bytes": len(doc.encode("utf-8")),
        }

    def compare_two_tables_row_diff(
        self,
        table_a: str,
        table_b: str,
        key_col: str,
    ) -> dict[str, Any]:
        """Compute primary-key row-level diff between table_a (baseline) and table_b (target)."""
        qa = self._qident(table_a)
        qb = self._qident(table_b)
        rows_a = {r[key_col]: dict(r) for r in self.conn.execute(f"SELECT * FROM {qa}").fetchall()}
        rows_b = {r[key_col]: dict(r) for r in self.conn.execute(f"SELECT * FROM {qb}").fetchall()}
        keys_a = set(rows_a.keys())
        keys_b = set(rows_b.keys())
        added = sorted(keys_b - keys_a, key=str)
        removed = sorted(keys_a - keys_b, key=str)
        modified: list[dict[str, Any]] = []
        unchanged = 0
        for k in sorted(keys_a & keys_b, key=str):
            ra, rb = rows_a[k], rows_b[k]
            all_cols = sorted(set(ra.keys()) | set(rb.keys()))
            changes = {c: {"before": ra.get(c), "after": rb.get(c)} for c in all_cols if ra.get(c) != rb.get(c)}
            if changes:
                modified.append({"key": k, "changes": changes})
            else:
                unchanged += 1
        return {
            "table_a": table_a,
            "table_b": table_b,
            "key_col": key_col,
            "added_keys": added,
            "removed_keys": removed,
            "modified_rows": modified,
            "unchanged_count": unchanged,
            "total_changes": len(added) + len(removed) + len(modified),
        }

    # ── Round 37 Access/DB Parity: JSON Path Query/Index, Window Analytics, SCD Type-2 & Pearson Correlation Matrix ──

    def create_json_document_column_query(
        self,
        table: str,
        json_col: str,
        json_path: str,
        *,
        alias: str = "extracted_val",
        create_index: bool = True,
        where_equals: Any | None = None,
    ) -> dict[str, Any]:
        """Extract nested values from a JSON column via SQLite json_extract() and optionally create an expression index."""
        qt = self._qident(table)
        qc = self._qident(json_col)
        qa = self._qident(alias or "extracted_val")
        jpath = str(json_path or "$").strip()
        if not jpath.startswith("$"):
            jpath = f"$.{jpath.lstrip('.')}"
        jpath_sql = jpath.replace("'", "''")
        idx_name = ""
        if create_index:
            safe_t = re.sub(r"[^A-Za-z0-9_]", "_", table)
            safe_c = re.sub(r"[^A-Za-z0-9_]", "_", json_col)
            safe_p = re.sub(r"[^A-Za-z0-9_]", "_", jpath.lstrip("$.")) or "root"
            idx_name = f"idx_{safe_t}_{safe_c}_{safe_p}"[:60]
            self.conn.execute(
                f"CREATE INDEX IF NOT EXISTS {self._qident(idx_name)} ON {qt} (json_extract({qc}, '{jpath_sql}'))"
            )
            self.conn.commit()
        sql = f"SELECT rowid AS _rowid, json_extract({qc}, ?) AS {qa}, * FROM {qt}"
        params: list[Any] = [jpath]
        if where_equals is not None:
            sql += f" WHERE json_extract({qc}, ?) = ?"
            params.extend([jpath, where_equals])
        sql += " ORDER BY rowid ASC"
        rows = [dict(r) for r in self.conn.execute(sql, params).fetchall()]
        return {
            "table": table,
            "json_col": json_col,
            "json_path": jpath,
            "alias": alias or "extracted_val",
            "index_name": idx_name,
            "row_count": len(rows),
            "rows": rows,
        }

    def create_rolling_window_analytics_table(
        self,
        source_table: str,
        *,
        order_col: str,
        val_col: str,
        partition_col: str = "",
        window_size: int = 3,
        dest_table: str = "",
    ) -> dict[str, Any]:
        """Execute SQLite window functions (running total, rolling average, partition rank) and optionally materialize results."""
        qs = self._qident(source_table)
        qo = self._qident(order_col)
        qv = self._qident(val_col)
        win_n = max(1, min(100, int(window_size)))
        part_s = str(partition_col or "").strip()
        part_clause = f"PARTITION BY {self._qident(part_s)} " if part_s else ""
        select_cols = (
            f"{self._qident(part_s)}, {qo}, {qv}, "
            if part_s
            else f"{qo}, {qv}, "
        )
        sql = (
            f"SELECT {select_cols}"
            f"ROUND(SUM({qv}) OVER ({part_clause}ORDER BY {qo} ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW), 4) AS running_total, "
            f"ROUND(AVG({qv}) OVER ({part_clause}ORDER BY {qo} ROWS BETWEEN {win_n - 1} PRECEDING AND CURRENT ROW), 4) AS rolling_avg, "
            f"RANK() OVER ({part_clause}ORDER BY {qv} DESC) AS value_rank "
            f"FROM {qs} ORDER BY " + (f"{self._qident(part_s)}, {qo}" if part_s else qo)
        )
        rows = [dict(r) for r in self.conn.execute(sql).fetchall()]
        dest = str(dest_table or "").strip()
        if dest:
            qd = self._qident(dest)
            self.conn.execute(f"DROP TABLE IF EXISTS {qd}")
            self.conn.execute(f"CREATE TABLE {qd} AS {sql}")
            self.conn.commit()
        return {
            "source_table": source_table,
            "dest_table": dest,
            "partition_col": part_s,
            "order_col": order_col,
            "val_col": val_col,
            "window_size": win_n,
            "row_count": len(rows),
            "rows": rows,
        }

    def create_slowly_changing_dimension_scd2(
        self,
        dim_table: str,
        business_key: str,
        tracked_cols: list[str],
        records: list[dict[str, Any]],
        *,
        effective_date: str = "2026-12-05",
    ) -> dict[str, Any]:
        """Perform Data-Warehouse Slowly Changing Dimension Type-2 upsert with valid_from, valid_to, and is_current history tracking."""
        qd = self._qident(dim_table)
        bk = str(business_key or "").strip()
        tcols = [str(c).strip() for c in (tracked_cols or []) if str(c).strip() and str(c).strip() != bk]
        if not bk or not tcols:
            raise ValueError("business_key and at least one tracked column are required")
        col_defs = (
            [f"surrogate_id INTEGER PRIMARY KEY AUTOINCREMENT", f"{self._qident(bk)} TEXT NOT NULL"]
            + [f"{self._qident(c)} TEXT" for c in tcols]
            + ["valid_from TEXT NOT NULL", "valid_to TEXT", "is_current INTEGER NOT NULL DEFAULT 1"]
        )
        self.conn.execute(f"CREATE TABLE IF NOT EXISTS {qd} ({', '.join(col_defs)})")
        eff = str(effective_date or "2026-12-05").strip()
        inserted_new = 0
        versioned = 0
        unchanged = 0
        all_insert_cols = [bk, *tcols, "valid_from", "valid_to", "is_current"]
        qins_cols = ", ".join(self._qident(c) for c in all_insert_cols)
        qmarks = ", ".join("?" for _ in all_insert_cols)

        for rec in records or []:
            key_val = str(rec.get(bk) or "").strip()
            if not key_val:
                continue
            new_vals = [None if rec.get(c) is None else str(rec.get(c)) for c in tcols]
            cur_row = self.conn.execute(
                f"SELECT surrogate_id, {', '.join(self._qident(c) for c in tcols)} "
                f"FROM {qd} WHERE {self._qident(bk)} = ? AND is_current = 1 ORDER BY surrogate_id DESC LIMIT 1",
                (key_val,),
            ).fetchone()
            if cur_row is None:
                self.conn.execute(
                    f"INSERT INTO {qd} ({qins_cols}) VALUES ({qmarks})",
                    [key_val, *new_vals, eff, None, 1],
                )
                inserted_new += 1
            else:
                old_vals = [None if cur_row[c] is None else str(cur_row[c]) for c in tcols]
                if old_vals == new_vals:
                    unchanged += 1
                else:
                    self.conn.execute(
                        f"UPDATE {qd} SET valid_to = ?, is_current = 0 WHERE surrogate_id = ?",
                        (eff, int(cur_row["surrogate_id"])),
                    )
                    self.conn.execute(
                        f"INSERT INTO {qd} ({qins_cols}) VALUES ({qmarks})",
                        [key_val, *new_vals, eff, None, 1],
                    )
                    versioned += 1
        self.conn.commit()
        tot_rows = int(self.conn.execute(f"SELECT COUNT(*) FROM {qd}").fetchone()[0] or 0)
        act_rows = int(self.conn.execute(f"SELECT COUNT(*) FROM {qd} WHERE is_current = 1").fetchone()[0] or 0)
        return {
            "dim_table": dim_table,
            "business_key": bk,
            "tracked_cols": tcols,
            "effective_date": eff,
            "inserted_new": inserted_new,
            "versioned_updates": versioned,
            "unchanged": unchanged,
            "total_rows": tot_rows,
            "active_rows": act_rows,
        }

    def compute_column_correlation_matrix(
        self,
        table: str,
        numeric_cols: list[str] | None = None,
    ) -> dict[str, Any]:
        """Compute exact Pearson correlation coefficient matrix across numeric columns of a SQLite table."""
        import math as _math

        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table '{table}' does not exist")
        if numeric_cols:
            cols = [str(c).strip() for c in numeric_cols if str(c).strip()]
        else:
            cols = [
                str(r["name"])
                for r in info
                if any(k in str(r["type"] or "").upper() for k in ("INT", "REAL", "FLOA", "DOUB", "NUM", "DEC"))
                and not int(r["pk"] or 0)
            ]
        if len(cols) < 2:
            raise ValueError("At least two numeric columns are required for correlation matrix")
        qcols = ", ".join(self._qident(c) for c in cols)
        raw = self.conn.execute(f"SELECT {qcols} FROM {qt}").fetchall()
        series: dict[str, list[float | None]] = {c: [] for c in cols}
        for r in raw:
            for c in cols:
                v = r[c]
                try:
                    series[c].append(float(v) if v is not None else None)
                except (TypeError, ValueError):
                    series[c].append(None)

        matrix: dict[str, dict[str, float]] = {c: {} for c in cols}
        strongest: dict[str, Any] = {"col_a": "", "col_b": "", "r": 0.0}
        best_abs = -1.0
        for i, ca in enumerate(cols):
            for j, cb in enumerate(cols):
                if i == j:
                    matrix[ca][cb] = 1.0
                    continue
                pairs = [(a, b) for a, b in zip(series[ca], series[cb]) if a is not None and b is not None]
                n = len(pairs)
                if n < 2:
                    r_val = 0.0
                else:
                    mx = sum(a for a, _ in pairs) / n
                    my = sum(b for _, b in pairs) / n
                    num = sum((a - mx) * (b - my) for a, b in pairs)
                    dx = _math.sqrt(sum((a - mx) ** 2 for a, _ in pairs))
                    dy = _math.sqrt(sum((b - my) ** 2 for _, b in pairs))
                    r_val = round(num / (dx * dy), 4) if (dx > 1e-12 and dy > 1e-12) else 0.0
                matrix[ca][cb] = r_val
                if j > i and abs(r_val) > best_abs:
                    best_abs = abs(r_val)
                    strongest = {"col_a": ca, "col_b": cb, "r": r_val}
        return {
            "table": table,
            "columns": cols,
            "sample_count": len(raw),
            "matrix": matrix,
            "strongest_pair": strongest,
        }

    # ── Round 38 Access/SQL Parity: Temporal Audit Triggers, RFM Segmentation, Recursive CTE Tree & Full SQL Dump ──

    def create_temporal_audit_trail_triggers(
        self,
        table: str,
        *,
        key_col: str = "id",
        tracked_cols: list[str] | None = None,
        audit_table: str | None = None,
    ) -> dict[str, Any]:
        """Install real SQLite AFTER INSERT/UPDATE/DELETE triggers writing JSON old/new snapshots to a temporal audit table."""
        qt = self._qident(table)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table '{table}' does not exist")
        all_cols = [str(r["name"]) for r in info]
        kcol = str(key_col or all_cols[0]).strip()
        if kcol not in all_cols:
            kcol = all_cols[0]
        tcols = [c for c in (tracked_cols or all_cols) if c in all_cols] or all_cols
        atbl = str(audit_table or f"{table}_audit_log").strip()
        qa = self._qident(atbl)
        self.conn.execute(
            f"CREATE TABLE IF NOT EXISTS {qa} ("
            "audit_id INTEGER PRIMARY KEY AUTOINCREMENT, "
            "table_name TEXT NOT NULL, "
            "op TEXT NOT NULL, "
            "row_key TEXT, "
            "old_json TEXT, "
            "new_json TEXT, "
            "changed_at TEXT NOT NULL DEFAULT (datetime('now'))"
            ")"
        )
        new_obj = "json_object(" + ", ".join(f"'{c.replace(chr(39), chr(39)*2)}', NEW.{self._qident(c)}" for c in tcols) + ")"
        old_obj = "json_object(" + ", ".join(f"'{c.replace(chr(39), chr(39)*2)}', OLD.{self._qident(c)}" for c in tcols) + ")"
        qk = self._qident(kcol)
        safe_tbl_lit = table.replace("'", "''")
        tr_ins = f"trg_{table}_audit_ins"
        tr_upd = f"trg_{table}_audit_upd"
        tr_del = f"trg_{table}_audit_del"
        for tr_name in (tr_ins, tr_upd, tr_del):
            self.conn.execute(f"DROP TRIGGER IF EXISTS {self._qident(tr_name)}")
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(tr_ins)} AFTER INSERT ON {qt} BEGIN "
            f"INSERT INTO {qa}(table_name, op, row_key, old_json, new_json) "
            f"VALUES ('{safe_tbl_lit}', 'INSERT', CAST(NEW.{qk} AS TEXT), NULL, {new_obj}); END"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(tr_upd)} AFTER UPDATE ON {qt} BEGIN "
            f"INSERT INTO {qa}(table_name, op, row_key, old_json, new_json) "
            f"VALUES ('{safe_tbl_lit}', 'UPDATE', CAST(NEW.{qk} AS TEXT), {old_obj}, {new_obj}); END"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(tr_del)} AFTER DELETE ON {qt} BEGIN "
            f"INSERT INTO {qa}(table_name, op, row_key, old_json, new_json) "
            f"VALUES ('{safe_tbl_lit}', 'DELETE', CAST(OLD.{qk} AS TEXT), {old_obj}, NULL); END"
        )
        self.conn.commit()
        return {
            "table": table,
            "audit_table": atbl,
            "key_col": kcol,
            "tracked_cols": tcols,
            "triggers": [tr_ins, tr_upd, tr_del],
        }

    def compute_rfm_customer_segmentation(
        self,
        table: str,
        *,
        customer_col: str = "customer_id",
        date_col: str = "order_date",
        amount_col: str = "amount",
        reference_date_iso: str = "2026-12-05",
    ) -> dict[str, Any]:
        """Compute Recency/Frequency/Monetary (1-5 quintile) customer scores and marketing segments from an orders table."""
        import datetime as _dt

        qt = self._qident(table)
        qc = self._qident(customer_col)
        qd = self._qident(date_col)
        qa = self._qident(amount_col)
        ref_dt = _dt.datetime.strptime(str(reference_date_iso or "2026-12-05").strip()[:10], "%Y-%m-%d")
        rows = self.conn.execute(
            f"SELECT {qc} AS cid, MAX({qd}) AS last_dt, COUNT(*) AS freq, SUM(CAST({qa} AS REAL)) AS monetary "
            f"FROM {qt} GROUP BY {qc} ORDER BY monetary DESC"
        ).fetchall()
        records: list[dict[str, Any]] = []
        for r in rows:
            raw_d = str(r["last_dt"] or "")[:10]
            try:
                dt = _dt.datetime.strptime(raw_d, "%Y-%m-%d")
                rec_days = max(0, (ref_dt - dt).days)
            except ValueError:
                rec_days = 999
            records.append({
                "customer": str(r["cid"]),
                "recency_days": rec_days,
                "frequency": int(r["freq"] or 0),
                "monetary": round(float(r["monetary"] or 0.0), 2),
            })

        def _score_list(vals: list[float], higher_is_better: bool) -> list[int]:
            n = len(vals)
            if n == 0:
                return []
            order = sorted(range(n), key=lambda i: vals[i], reverse=not higher_is_better)
            out = [3] * n
            for rank, idx in enumerate(order):
                if n == 1:
                    out[idx] = 5
                else:
                    out[idx] = max(1, min(5, 1 + int(rank * 5 // n)))
            return out

        r_scores = _score_list([float(x["recency_days"]) for x in records], higher_is_better=False)
        f_scores = _score_list([float(x["frequency"]) for x in records], higher_is_better=True)
        m_scores = _score_list([float(x["monetary"]) for x in records], higher_is_better=True)
        seg_counts: dict[str, int] = {}
        for idx, rec in enumerate(records):
            rs, fs, ms = r_scores[idx], f_scores[idx], m_scores[idx]
            rec["r_score"] = rs
            rec["f_score"] = fs
            rec["m_score"] = ms
            rec["rfm_code"] = f"{rs}{fs}{ms}"
            if rs >= 4 and fs >= 4 and ms >= 4:
                seg = "Champions"
            elif rs >= 3 and fs >= 3:
                seg = "Loyal"
            elif rs >= 4 and fs <= 2:
                seg = "Potential Loyalist"
            elif rs <= 2 and (fs >= 3 or ms >= 3):
                seg = "At Risk"
            else:
                seg = "Hibernating"
            rec["segment"] = seg
            seg_counts[seg] = seg_counts.get(seg, 0) + 1
        return {
            "table": table,
            "reference_date": ref_dt.strftime("%Y-%m-%d"),
            "customer_count": len(records),
            "segment_counts": seg_counts,
            "customers": records,
        }

    def create_hierarchical_cte_tree_query(
        self,
        table: str,
        *,
        id_col: str = "id",
        parent_col: str = "parent_id",
        label_col: str = "name",
        view_name: str = "",
        max_depth: int = 16,
    ) -> dict[str, Any]:
        """Run a SQLite WITH RECURSIVE CTE hierarchy query computing depth, root_id, and slash-delimited breadcrumb paths."""
        qt = self._qident(table)
        qi = self._qident(id_col)
        qp = self._qident(parent_col)
        ql = self._qident(label_col)
        lim = max(1, min(64, int(max_depth)))
        cte_sql = (
            f"WITH RECURSIVE tree(node_id, parent_id, label, depth, root_id, path) AS ("
            f"SELECT {qi}, {qp}, CAST({ql} AS TEXT), 0, {qi}, CAST({ql} AS TEXT) "
            f"FROM {qt} WHERE {qp} IS NULL "
            f"UNION ALL "
            f"SELECT c.{qi}, c.{qp}, CAST(c.{ql} AS TEXT), t.depth + 1, t.root_id, t.path || ' / ' || CAST(c.{ql} AS TEXT) "
            f"FROM {qt} c JOIN tree t ON c.{qp} = t.node_id WHERE t.depth < {lim}"
            f") SELECT node_id, parent_id, label, depth, root_id, path FROM tree ORDER BY path"
        )
        vname = str(view_name or "").strip()
        if vname:
            qv = self._qident(vname)
            self.conn.execute(f"DROP VIEW IF EXISTS {qv}")
            self.conn.execute(f"CREATE VIEW {qv} AS {cte_sql}")
            self.conn.commit()
        rows = [dict(r) for r in self.conn.execute(cte_sql).fetchall()]
        return {
            "table": table,
            "view_name": vname,
            "node_count": len(rows),
            "max_depth_reached": max((int(r["depth"]) for r in rows), default=0),
            "rows": rows,
        }

    def export_sqlite_schema_and_data_sql_dump(
        self,
        dest_sql: str | Path,
        *,
        tables: list[str] | None = None,
        include_data: bool = True,
    ) -> dict[str, Any]:
        """Export a deterministic, re-executable SQLite SQL schema + data dump file."""
        out_p = Path(dest_sql)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        stmts: list[str] = ["BEGIN TRANSACTION;"]
        dumped_tables: list[str] = []
        if tables:
            for t in tables:
                tname = str(t).strip()
                row = self.conn.execute(
                    "SELECT sql FROM sqlite_master WHERE type='table' AND name = ?",
                    (tname,),
                ).fetchone()
                if not row or not row[0]:
                    continue
                dumped_tables.append(tname)
                stmts.append(f"{row[0]};")
                if include_data:
                    qt = self._qident(tname)
                    cur = self.conn.execute(f"SELECT * FROM {qt}")
                    cols = [d[0] for d in cur.description]
                    qcols = ", ".join(self._qident(c) for c in cols)
                    for dr in cur.fetchall():
                        vals = []
                        for v in dr:
                            if v is None:
                                vals.append("NULL")
                            elif isinstance(v, (int, float)):
                                vals.append(str(v))
                            else:
                                vals.append("'" + str(v).replace("'", "''") + "'")
                        stmts.append(f"INSERT INTO {qt} ({qcols}) VALUES ({', '.join(vals)});")
            stmts.append("COMMIT;")
        else:
            all_lines = list(self.conn.iterdump())
            if not include_data:
                all_lines = [ln for ln in all_lines if not ln.lstrip().upper().startswith("INSERT INTO ")]
            stmts = all_lines
            dumped_tables = [
                str(r[0])
                for r in self.conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
                ).fetchall()
            ]
        payload = "\n".join(stmts) + "\n"
        out_p.write_text(payload, encoding="utf-8")
        return {
            "path": str(out_p),
            "tables_dumped": dumped_tables,
            "statement_count": len(stmts),
            "sql_bytes": out_p.stat().st_size if out_p.exists() else 0,
        }

    # ── Round 39 Access/SQL Parity: Crosstab Pivot w/ Totals, FK Integrity & Cascade, Parameterized Saved Queries & ERD Documenter ──

    def execute_crosstab_pivot_query(
        self,
        table: str,
        row_col: str,
        pivot_col: str,
        value_col: str,
        *,
        agg: str = "SUM",
        include_row_total: bool = True,
        include_grand_total: bool = True,
    ) -> dict[str, Any]:
        """Run an Access TRANSFORM/PIVOT crosstab aggregation with optional row totals and grand totals."""
        agg_u = str(agg or "SUM").strip().upper()
        if agg_u not in ("SUM", "AVG", "COUNT", "MIN", "MAX"):
            raise ValueError(f"Unsupported aggregation: {agg}")
        qt = self._qident(table)
        qr = self._qident(row_col)
        qp = self._qident(pivot_col)
        qv = self._qident(value_col)
        pivs = [
            str(r[0])
            for r in self.conn.execute(
                f"SELECT DISTINCT {qp} FROM {qt} WHERE {qp} IS NOT NULL ORDER BY {qp} ASC"
            ).fetchall()
        ]
        raw = self.conn.execute(
            f"SELECT {qr} AS rk, {qp} AS pk, {agg_u}({qv}) AS val FROM {qt} GROUP BY {qr}, {qp} ORDER BY {qr} ASC"
        ).fetchall()
        grid: dict[Any, dict[str, Any]] = {}
        for r in raw:
            rk = r["rk"]
            entry = grid.setdefault(rk, {row_col: rk, **{p: 0.0 for p in pivs}})
            pk = str(r["pk"])
            if pk in entry:
                v = r["val"]
                entry[pk] = round(float(v), 4) if v is not None else 0.0
        rows_out = list(grid.values())
        if include_row_total:
            for row in rows_out:
                vals = [float(row.get(p) or 0.0) for p in pivs]
                row["Total"] = round(sum(vals) / max(1, len(vals)), 4) if agg_u == "AVG" else round(sum(vals), 4)
        grand: dict[str, Any] = {}
        if include_grand_total and rows_out:
            grand = {row_col: "Grand Total"}
            for p in pivs:
                col_v = [float(r.get(p) or 0.0) for r in rows_out]
                grand[p] = round(sum(col_v) / max(1, len(col_v)), 4) if agg_u == "AVG" else round(sum(col_v), 4)
            if include_row_total:
                t_vals = [float(r.get("Total") or 0.0) for r in rows_out]
                grand["Total"] = round(sum(t_vals) / max(1, len(t_vals)), 4) if agg_u == "AVG" else round(sum(t_vals), 4)
        return {
            "table": table,
            "agg": agg_u,
            "row_col": row_col,
            "pivot_col": pivot_col,
            "value_col": value_col,
            "pivot_columns": pivs,
            "rows": rows_out,
            "grand_total": grand,
            "row_count": len(rows_out),
        }

    def validate_referential_integrity_and_cascade(
        self,
        *,
        child_table: str = "",
        orphan_action: str = "report",
    ) -> dict[str, Any]:
        """Inspect SQLite foreign key constraints, detect orphaned child rows, and optionally cascade delete or set NULL."""
        action = str(orphan_action or "report").strip().lower()
        if action not in ("report", "delete", "set_null"):
            raise ValueError(f"Invalid orphan_action: {orphan_action}")
        tables = (
            [str(child_table).strip()]
            if str(child_table or "").strip()
            else [
                str(r[0])
                for r in self.conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name"
                ).fetchall()
            ]
        )
        violations: list[dict[str, Any]] = []
        fixed_rows = 0
        for t in tables:
            qt = self._qident(t)
            fks = self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()
            for fk in fks:
                parent_t = str(fk["table"])
                from_c = str(fk["from"])
                to_c = str(fk["to"])
                qp = self._qident(parent_t)
                qf = self._qident(from_c)
                qto = self._qident(to_c)
                orphans = self.conn.execute(
                    f"SELECT c.rowid AS _rid, c.{qf} AS _fkval FROM {qt} c "
                    f"WHERE c.{qf} IS NOT NULL AND NOT EXISTS (SELECT 1 FROM {qp} p WHERE p.{qto} = c.{qf})"
                ).fetchall()
                if orphans:
                    rids = [int(o["_rid"]) for o in orphans]
                    violations.append(
                        {
                            "child_table": t,
                            "from_col": from_c,
                            "parent_table": parent_t,
                            "to_col": to_c,
                            "orphan_count": len(rids),
                            "orphan_rowids": rids,
                        }
                    )
                    if action == "delete":
                        ph = ",".join("?" for _ in rids)
                        cur = self.conn.execute(f"DELETE FROM {qt} WHERE rowid IN ({ph})", rids)
                        fixed_rows += int(cur.rowcount or 0)
                    elif action == "set_null":
                        ph = ",".join("?" for _ in rids)
                        cur = self.conn.execute(f"UPDATE {qt} SET {qf} = NULL WHERE rowid IN ({ph})", rids)
                        fixed_rows += int(cur.rowcount or 0)
        if fixed_rows > 0:
            self.conn.commit()
        return {
            "action": action,
            "tables_checked": len(tables),
            "violation_groups": len(violations),
            "total_orphans": sum(v["orphan_count"] for v in violations),
            "fixed_rows": fixed_rows,
            "integrity_clean": len(violations) == 0 or (action in ("delete", "set_null") and fixed_rows > 0),
            "violations": violations,
        }

    def execute_parameterized_saved_query(
        self,
        query_name: str,
        *,
        sql_template: str | None = None,
        params: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        """Save (if sql_template supplied) and safely execute an Access-style [Param] or :Param SQL query."""
        qname = str(query_name or "").strip()
        if not qname:
            raise ValueError("query_name is required")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_param_queries (
                name TEXT PRIMARY KEY,
                sql_template TEXT NOT NULL,
                param_names_json TEXT NOT NULL DEFAULT '[]'
            )
            """
        )
        bracket_rx = re.compile(r"\[([A-Za-z_][A-Za-z0-9_]*)\]")
        colon_rx = re.compile(r"(?<!:):([A-Za-z_][A-Za-z0-9_]*)")
        if sql_template is not None:
            tpl = str(sql_template).strip()
            pnames = sorted(set(bracket_rx.findall(tpl)) | set(colon_rx.findall(tpl)))
            self.conn.execute(
                "INSERT OR REPLACE INTO _hms_param_queries(name, sql_template, param_names_json) VALUES (?, ?, ?)",
                (qname, tpl, json.dumps(pnames)),
            )
            self.conn.commit()
        else:
            row = self.conn.execute(
                "SELECT sql_template, param_names_json FROM _hms_param_queries WHERE name = ?",
                (qname,),
            ).fetchone()
            if not row:
                raise ValueError(f"Saved parameterized query not found: {qname}")
            tpl = str(row["sql_template"])
            pnames = list(json.loads(str(row["param_names_json"] or "[]")))

        # Rewrite Access [Param] tokens to safe SQLite :Param named binds
        bound_sql = bracket_rx.sub(r":\1", tpl)
        pdict = dict(params or {})
        missing = [p for p in pnames if p not in pdict]
        if missing:
            raise ValueError(f"Missing required query parameter(s): {', '.join(missing)}")
        cur = self.conn.execute(bound_sql, pdict)
        cols = [d[0] for d in (cur.description or [])]
        rows = [dict(zip(cols, r)) for r in cur.fetchall()] if cols else []
        return {
            "query_name": qname,
            "param_names": pnames,
            "columns": cols,
            "row_count": len(rows),
            "rows": rows,
        }

    def generate_database_erd_documenter_report(
        self,
        dest_md: str | Path | None = None,
    ) -> dict[str, Any]:
        """Generate an Access Database Documenter Markdown + structured inventory of tables, columns, keys, indexes, and triggers."""
        tbls = [
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name ASC"
            ).fetchall()
        ]
        entries: list[dict[str, Any]] = []
        lines: list[str] = ["# HMS-EDATA Database Documenter Report", ""]
        total_fks = 0
        total_indexes = 0
        for t in tbls:
            qt = self._qident(t)
            cols = [dict(r) for r in self.conn.execute(f"PRAGMA table_info({qt})").fetchall()]
            fks = [dict(r) for r in self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()]
            idxs = [dict(r) for r in self.conn.execute(f"PRAGMA index_list({qt})").fetchall()]
            trgs = [
                str(r[0])
                for r in self.conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='trigger' AND tbl_name = ? ORDER BY name",
                    (t,),
                ).fetchall()
            ]
            rc = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0] or 0)
            total_fks += len(fks)
            total_indexes += len(idxs)
            entries.append(
                {
                    "table": t,
                    "row_count": rc,
                    "columns": [
                        {
                            "name": str(c["name"]),
                            "type": str(c["type"] or "TEXT"),
                            "notnull": bool(c["notnull"]),
                            "pk": bool(c["pk"]),
                        }
                        for c in cols
                    ],
                    "foreign_keys": [
                        {"from": str(f["from"]), "to_table": str(f["table"]), "to_col": str(f["to"])}
                        for f in fks
                    ],
                    "indexes": [str(ix["name"]) for ix in idxs],
                    "triggers": trgs,
                }
            )
            lines.append(f"## Table `{t}` ({rc} rows)")
            lines.append("| Column | Type | PK | NotNull |")
            lines.append("|---|---|---:|---:|")
            for c in cols:
                lines.append(f"| {c['name']} | {c['type'] or 'TEXT'} | {'YES' if c['pk'] else ''} | {'YES' if c['notnull'] else ''} |")
            if fks:
                lines.append("")
                lines.append("**Foreign Keys:** " + ", ".join(f"`{f['from']}` -> `{f['table']}.{f['to']}`" for f in fks))
            lines.append("")
        md_text = "\n".join(lines)
        out_path = ""
        if dest_md is not None:
            op = Path(dest_md)
            op.parent.mkdir(parents=True, exist_ok=True)
            op.write_text(md_text, encoding="utf-8")
            out_path = str(op)
        return {
            "table_count": len(entries),
            "foreign_key_count": total_fks,
            "index_count": total_indexes,
            "tables": entries,
            "markdown": md_text,
            "path": out_path,
        }

    # ── Round 40 Access/SQL Parity: Window Ranking Views, Staging UPSERT Merge, Native hms_excel Export & Index Advisor ──

    def create_window_function_ranking_view(
        self,
        view_name: str,
        source_table: str,
        *,
        partition_col: str,
        order_col: str,
        value_col: str = "",
        order_desc: bool = True,
    ) -> dict[str, Any]:
        """Create a SQLite VIEW with ROW_NUMBER(), RANK(), DENSE_RANK(), and running SUM window analytics."""
        qv = self._qident(view_name)
        qt = self._qident(source_table)
        qp = self._qident(partition_col)
        qo = self._qident(order_col)
        direction = "DESC" if order_desc else "ASC"
        val_use = value_col.strip() or order_col.strip()
        qval = self._qident(val_use)
        select_sql = (
            f"SELECT *, "
            f"ROW_NUMBER() OVER (PARTITION BY {qp} ORDER BY {qo} {direction}) AS row_num, "
            f"RANK() OVER (PARTITION BY {qp} ORDER BY {qo} {direction}) AS rank_num, "
            f"DENSE_RANK() OVER (PARTITION BY {qp} ORDER BY {qo} {direction}) AS dense_rank_num, "
            f"SUM(CAST({qval} AS REAL)) OVER (PARTITION BY {qp} ORDER BY {qo} {direction} ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) AS running_total "
            f"FROM {qt}"
        )
        self.conn.execute(f"DROP VIEW IF EXISTS {qv}")
        self.conn.execute(f"CREATE VIEW {qv} AS {select_sql}")
        self.conn.commit()
        cur = self.conn.execute(f"SELECT * FROM {qv}")
        cols = [d[0] for d in (cur.description or [])]
        rows = [list(r) for r in cur.fetchall()]
        return {
            "view_name": view_name.strip(),
            "source_table": source_table.strip(),
            "columns": cols,
            "row_count": len(rows),
            "rows": rows,
        }

    def execute_upsert_merge_from_staging(
        self,
        target_table: str,
        staging_table: str,
        key_col: str,
        *,
        update_cols: list[str] | None = None,
    ) -> dict[str, Any]:
        """Atomically MERGE/UPSERT rows from ``staging_table`` into ``target_table`` keyed by ``key_col``."""
        qt = self._qident(target_table)
        qs = self._qident(staging_table)
        qk = self._qident(key_col)
        t_cols = [str(r["name"]) for r in self.conn.execute(f"PRAGMA table_info({qt})").fetchall()]
        s_cols = [str(r["name"]) for r in self.conn.execute(f"PRAGMA table_info({qs})").fetchall()]
        common_cols = [c for c in s_cols if c in t_cols]
        if key_col not in common_cols:
            raise ValueError(f"Key column {key_col!r} must exist in both {target_table!r} and {staging_table!r}")
        upd = [c for c in (update_cols or [c for c in common_cols if c != key_col]) if c in common_cols and c != key_col]

        stg_rows = self.conn.execute(f"SELECT {', '.join(self._qident(c) for c in common_cols)} FROM {qs}").fetchall()
        inserted = 0
        updated = 0
        key_idx = common_cols.index(key_col)
        with self.conn:
            for r in stg_rows:
                vals = list(r)
                kval = vals[key_idx]
                exists = self.conn.execute(f"SELECT 1 FROM {qt} WHERE {qk} = ?", (kval,)).fetchone()
                if exists is not None:
                    if upd:
                        set_clause = ", ".join(f"{self._qident(c)} = ?" for c in upd)
                        upd_vals = [vals[common_cols.index(c)] for c in upd]
                        self.conn.execute(f"UPDATE {qt} SET {set_clause} WHERE {qk} = ?", (*upd_vals, kval))
                    updated += 1
                else:
                    cols_sql = ", ".join(self._qident(c) for c in common_cols)
                    ph = ", ".join("?" for _ in common_cols)
                    self.conn.execute(f"INSERT INTO {qt} ({cols_sql}) VALUES ({ph})", vals)
                    inserted += 1
        return {
            "target_table": target_table.strip(),
            "staging_table": staging_table.strip(),
            "key_col": key_col.strip(),
            "inserted_count": inserted,
            "updated_count": updated,
            "total_merged": inserted + updated,
        }

    def export_query_result_to_excel_xlsx(
        self,
        sql: str,
        dest_xlsx: str | Path,
        *,
        sheet_name: str = "QueryResult",
    ) -> dict[str, Any]:
        """Execute a SQL query and write results directly to a native Excel 16 .xlsx file via hms_excel."""
        cols, rows = self.execute_sql(sql)
        out_p = Path(dest_xlsx)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        sh = (str(sheet_name or "QueryResult").strip() or "QueryResult")[:31]
        engine = "hms_excel_core"
        try:
            import hms_excel_core as _hec

            wb = _hec.PyWorkbook()
            if sh != "Sheet1":
                wb.rename_sheet("Sheet1", sh)
            for ci, cname in enumerate(cols):
                wb.set_cell_input(sh, 0, ci, str(cname))
            for ri, r in enumerate(rows, start=1):
                for ci, val in enumerate(r):
                    if val is None:
                        continue
                    wb.set_cell_input(sh, ri, ci, str(val))
            wb.save_xlsx(str(out_p))
        except Exception:
            engine = "openpyxl"
            self.export_rows_to_xlsx(cols, rows, out_p, sheet_name=sh)
        return {
            "path": str(out_p),
            "sheet_name": sh,
            "col_count": len(cols),
            "row_count": len(rows),
            "xlsx_bytes": out_p.stat().st_size if out_p.exists() else 0,
            "engine": engine,
        }

    def analyze_query_plan_and_recommend_indexes(self, sql: str) -> dict[str, Any]:
        """Run EXPLAIN QUERY PLAN, detect full-table SCANs, and generate concrete CREATE INDEX recommendations."""
        clean_sql = str(sql or "").strip().rstrip(";")
        if not clean_sql:
            raise ValueError("SQL query is required for query plan analysis")
        plan_rows = self.conn.execute(f"EXPLAIN QUERY PLAN {clean_sql}").fetchall()
        steps = [str(r[3] if len(r) >= 4 else r[-1]) for r in plan_rows]
        full_scans: list[str] = []
        used_indexes: list[str] = []
        for st in steps:
            m_scan = re.search(r"\bSCAN\s+(?:TABLE\s+)?([A-Za-z0-9_]+)", st, flags=re.IGNORECASE)
            if m_scan and "USING INDEX" not in st.upper() and "USING COVERING INDEX" not in st.upper():
                tbl = m_scan.group(1)
                if tbl not in full_scans:
                    full_scans.append(tbl)
            m_idx = re.search(r"USING\s+(?:COVERING\s+)?INDEX\s+([A-Za-z0-9_]+)", st, flags=re.IGNORECASE)
            if m_idx:
                used_indexes.append(m_idx.group(1))

        # Extract candidate filter/sort columns from WHERE / ORDER BY clauses
        cand_cols: list[str] = []
        for clause_rx in (
            r"\bWHERE\b(.+?)(?:\bGROUP\s+BY\b|\bORDER\s+BY\b|\bLIMIT\b|$)",
            r"\bORDER\s+BY\b(.+?)(?:\bLIMIT\b|$)",
        ):
            m_cl = re.search(clause_rx, clean_sql, flags=re.IGNORECASE | re.DOTALL)
            if m_cl:
                for tok in re.findall(r"(?:[A-Za-z_][A-Za-z0-9_]*\.)?([A-Za-z_][A-Za-z0-9_]*)\s*(?:=|!=|<>|<|>|<=|>=|\bIN\b|\bLIKE\b|\bASC\b|\bDESC\b|,|$)", m_cl.group(1), flags=re.IGNORECASE):
                    if tok.upper() not in ("AND", "OR", "NOT", "NULL", "IS", "TRUE", "FALSE", "ASC", "DESC", "BETWEEN"):
                        if tok not in cand_cols:
                            cand_cols.append(tok)

        recommendations: list[dict[str, str]] = []
        for tbl in full_scans:
            try:
                tcols = {str(c["name"]).lower(): str(c["name"]) for c in self.conn.execute(f"PRAGMA table_info({self._qident(tbl)})").fetchall()}
            except Exception:
                continue
            matched_c = [tcols[c.lower()] for c in cand_cols if c.lower() in tcols]
            for col in matched_c[:3]:
                idx_name = f"idx_{tbl}_{col}"
                recommendations.append({
                    "table": tbl,
                    "column": col,
                    "index_name": idx_name,
                    "ddl": f"CREATE INDEX IF NOT EXISTS {self._qident(idx_name)} ON {self._qident(tbl)} ({self._qident(col)})",
                })
        return {
            "plan_steps": steps,
            "full_table_scans": full_scans,
            "used_indexes": used_indexes,
            "recommendation_count": len(recommendations),
            "recommendations": recommendations,
            "indexed": len(full_scans) == 0,
        }

    # ── Round 41 Access/SQL Parity: FTS5 Full-Text Index, Pivot Crosstab Table, Integrity+VACUUM Diagnostics & Mermaid ERD ──

    def create_fts5_fulltext_search_index_and_query(
        self,
        source_table: str,
        columns: list[str],
        query: str,
        *,
        index_table: str = "",
    ) -> dict[str, Any]:
        """Build a SQLite FTS5 full-text search index over ``source_table`` columns and execute a BM25-ranked MATCH query."""
        src = str(source_table or "").strip()
        cols = [str(c).strip() for c in (columns or []) if str(c).strip()]
        q_str = str(query or "").strip()
        if not src or not cols:
            raise ValueError("source_table and at least one column are required for FTS5 indexing")
        fts_name = str(index_table or f"{src}_fts5").strip()
        q_src = self._qident(src)
        q_fts = self._qident(fts_name)
        q_cols = ", ".join(self._qident(c) for c in cols)
        self.conn.execute(f"DROP TABLE IF EXISTS {q_fts}")
        self.conn.execute(f"CREATE VIRTUAL TABLE {q_fts} USING fts5({q_cols})")
        self.conn.execute(f"INSERT INTO {q_fts}({q_cols}) SELECT {q_cols} FROM {q_src}")
        indexed_rows = int(self.conn.execute(f"SELECT COUNT(*) FROM {q_fts}").fetchone()[0] or 0)
        self.conn.commit()

        hits: list[dict[str, Any]] = []
        if q_str:
            sql_q = (
                f"SELECT rowid, {q_cols}, bm25({q_fts}) AS rank_score, "
                f"snippet({q_fts}, -1, '[', ']', '...', 12) AS highlight "
                f"FROM {q_fts} WHERE {q_fts} MATCH ? ORDER BY rank_score ASC LIMIT 50"
            )
            for row in self.conn.execute(sql_q, (q_str,)).fetchall():
                rec: dict[str, Any] = {"rowid": int(row[0])}
                for ci, cname in enumerate(cols):
                    rec[cname] = row[ci + 1]
                rec["rank_score"] = round(float(row[len(cols) + 1] or 0.0), 4)
                rec["highlight"] = str(row[len(cols) + 2] or "")
                hits.append(rec)
        return {
            "source_table": src,
            "index_table": fts_name,
            "columns": cols,
            "indexed_rows": indexed_rows,
            "query": q_str,
            "hit_count": len(hits),
            "hits": hits,
        }

    def compute_pivot_crosstab_summary_table(
        self,
        source_table: str,
        row_col: str,
        pivot_col: str,
        value_col: str,
        *,
        agg: str = "SUM",
        dest_table: str = "",
    ) -> dict[str, Any]:
        """Compute a dynamic SQLite pivot crosstab matrix with row/grand totals and optional materialized table."""
        src = str(source_table or "").strip()
        rcol = str(row_col or "").strip()
        pcol = str(pivot_col or "").strip()
        vcol = str(value_col or "").strip()
        fn = str(agg or "SUM").strip().upper()
        if fn not in ("SUM", "AVG", "COUNT", "MIN", "MAX"):
            fn = "SUM"
        q_src = self._qident(src)
        q_r = self._qident(rcol)
        q_p = self._qident(pcol)
        q_v = self._qident(vcol)
        pvals = [
            str(r[0])
            for r in self.conn.execute(
                f"SELECT DISTINCT {q_p} FROM {q_src} WHERE {q_p} IS NOT NULL ORDER BY {q_p} ASC"
            ).fetchall()
        ]
        sel_parts = [f"{q_r} AS {self._qident(rcol)}"]
        params: list[Any] = []
        for pv in pvals:
            if fn == "COUNT":
                sel_parts.append(f"COALESCE(COUNT(CASE WHEN {q_p} = ? THEN 1 END), 0) AS {self._qident(pv)}")
            else:
                sel_parts.append(f"COALESCE({fn}(CASE WHEN {q_p} = ? THEN {q_v} END), 0) AS {self._qident(pv)}")
            params.append(pv)
        if fn == "COUNT":
            sel_parts.append('COUNT(*) AS "RowTotal"')
        else:
            sel_parts.append(f'COALESCE({fn}({q_v}), 0) AS "RowTotal"')
        sql = f"SELECT {', '.join(sel_parts)} FROM {q_src} GROUP BY {q_r} ORDER BY {q_r} ASC"
        raw_rows = self.conn.execute(sql, params).fetchall()
        col_headers = [rcol, *pvals, "RowTotal"]
        matrix: list[dict[str, Any]] = []
        col_totals: dict[str, float] = {pv: 0.0 for pv in pvals}
        grand_total = 0.0
        for rr in raw_rows:
            entry: dict[str, Any] = {rcol: rr[0]}
            for idx_p, pv in enumerate(pvals):
                val_f = round(float(rr[idx_p + 1] or 0.0), 4)
                entry[pv] = val_f
                col_totals[pv] = round(col_totals[pv] + val_f, 4)
            rt = round(float(rr[len(pvals) + 1] or 0.0), 4)
            entry["RowTotal"] = rt
            grand_total = round(grand_total + rt, 4)
            matrix.append(entry)

        mat_name = str(dest_table or "").strip()
        if mat_name:
            q_dst = self._qident(mat_name)
            self.conn.execute(f"DROP TABLE IF EXISTS {q_dst}")
            col_defs = [f"{self._qident(rcol)} TEXT"] + [f"{self._qident(pv)} REAL" for pv in pvals] + ['"RowTotal" REAL']
            self.conn.execute(f"CREATE TABLE {q_dst} ({', '.join(col_defs)})")
            q_ins_cols = ", ".join(self._qident(c) for c in col_headers)
            q_ph = ", ".join("?" for _ in col_headers)
            for row_d in matrix:
                self.conn.execute(f"INSERT INTO {q_dst} ({q_ins_cols}) VALUES ({q_ph})", [row_d[c] for c in col_headers])
            self.conn.commit()
        return {
            "source_table": src,
            "dest_table": mat_name,
            "agg": fn,
            "columns": col_headers,
            "pivot_values": pvals,
            "row_count": len(matrix),
            "rows": matrix,
            "column_totals": col_totals,
            "grand_total": grand_total,
        }

    def run_database_integrity_and_vacuum_diagnostics(self, *, run_vacuum: bool = False) -> dict[str, Any]:
        """Run PRAGMA integrity_check, foreign_key_check, page/freelist metrics, and optional VACUUM compaction."""
        ic_rows = [str(r[0]) for r in self.conn.execute("PRAGMA integrity_check").fetchall()]
        integrity_ok = len(ic_rows) == 1 and ic_rows[0].lower() == "ok"
        fk_rows = self.conn.execute("PRAGMA foreign_key_check").fetchall()
        fk_violations = [
            {"table": str(r[0]), "rowid": r[1], "parent": str(r[2]), "fkid": int(r[3])}
            for r in fk_rows
        ]
        page_size = int(self.conn.execute("PRAGMA page_size").fetchone()[0] or 4096)
        pages_before = int(self.conn.execute("PRAGMA page_count").fetchone()[0] or 0)
        free_before = int(self.conn.execute("PRAGMA freelist_count").fetchone()[0] or 0)
        bytes_before = pages_before * page_size
        vacuum_ran = False
        if run_vacuum:
            self.conn.commit()
            self.conn.execute("VACUUM")
            vacuum_ran = True
        pages_after = int(self.conn.execute("PRAGMA page_count").fetchone()[0] or 0)
        free_after = int(self.conn.execute("PRAGMA freelist_count").fetchone()[0] or 0)
        bytes_after = pages_after * page_size
        return {
            "integrity_ok": integrity_ok,
            "integrity_messages": ic_rows,
            "foreign_key_violation_count": len(fk_violations),
            "foreign_key_violations": fk_violations,
            "page_size": page_size,
            "pages_before": pages_before,
            "freelist_before": free_before,
            "bytes_before": bytes_before,
            "vacuum_ran": vacuum_ran,
            "pages_after": pages_after,
            "freelist_after": free_after,
            "bytes_after": bytes_after,
            "reclaimed_bytes": max(0, bytes_before - bytes_after),
            "healthy": integrity_ok and len(fk_violations) == 0,
        }

    def export_schema_erd_mermaid_diagram(self, dest_mmd: str | Path | None = None) -> dict[str, Any]:
        """Generate a valid Mermaid erDiagram representing every user table, column type, PK/FK badge, and relationship."""
        tables = [
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' "
                "AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name ASC"
            ).fetchall()
        ]
        # Filter out FTS5 shadow tables
        user_tables: list[str] = []
        shadow_suffixes = ("_data", "_idx", "_content", "_docsize", "_config")
        fts_roots = {
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND sql LIKE '%USING fts5%'"
            ).fetchall()
        }
        for t in tables:
            if t in fts_roots or any(t.startswith(f"{fr}") and t.endswith(suf) for fr in fts_roots for suf in shadow_suffixes):
                continue
            user_tables.append(t)

        lines = ["erDiagram"]
        rels: list[dict[str, str]] = []
        total_cols = 0
        for t in user_tables:
            qt = self._qident(t)
            fks = self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()
            fk_cols = {str(fk[3]) for fk in fks}
            info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
            safe_t = re.sub(r"[^A-Za-z0-9_]", "_", t)
            lines.append(f"    {safe_t} {{")
            for col in info:
                total_cols += 1
                cname = re.sub(r"[^A-Za-z0-9_]", "_", str(col[1]))
                ctype = re.sub(r"[^A-Za-z0-9_]", "_", str(col[2] or "TEXT").upper()) or "TEXT"
                badges = []
                if int(col[5] or 0) > 0:
                    badges.append("PK")
                if str(col[1]) in fk_cols:
                    badges.append("FK")
                b_str = f" {','.join(badges)}" if badges else ""
                lines.append(f"        {ctype} {cname}{b_str}")
            lines.append("    }")
            for fk in fks:
                parent = re.sub(r"[^A-Za-z0-9_]", "_", str(fk[2]))
                from_c = str(fk[3])
                to_c = str(fk[4])
                rels.append({"child": safe_t, "parent": parent, "from_col": from_c, "to_col": to_c})
        for rel in rels:
            lines.append(f'    {rel["parent"]} ||--o{{ {rel["child"]} : "{rel["from_col"]}_to_{rel["to_col"]}"')

        mermaid_text = "\n".join(lines) + "\n"
        out_path = ""
        if dest_mmd is not None:
            p_out = Path(dest_mmd)
            p_out.parent.mkdir(parents=True, exist_ok=True)
            p_out.write_text(mermaid_text, encoding="utf-8")
            out_path = str(p_out)
        return {
            "table_count": len(user_tables),
            "column_count": total_cols,
            "relationship_count": len(rels),
            "mermaid": mermaid_text,
            "path": out_path,
        }

    # ── Round 42 Database Parity: JSON Schema CHECK Constraints, Cohort Retention Matrix, PII Anonymizer & Backup Checksum Bundle ──

    def create_json_schema_validator_check_constraints(
        self,
        table_name: str,
        *,
        json_column: str = "payload",
        required_keys: list[str] | None = None,
        numeric_keys: list[str] | None = None,
    ) -> dict[str, Any]:
        """Create a table with native SQLite JSON1 CHECK constraints validating json_valid() and required/numeric JSON keys."""
        tname = re.sub(r"[^A-Za-z0-9_]", "_", str(table_name or "json_docs").strip()) or "json_docs"
        jcol = re.sub(r"[^A-Za-z0-9_]", "_", str(json_column or "payload").strip()) or "payload"
        req = [re.sub(r"[^A-Za-z0-9_]", "_", str(k).strip()) for k in (required_keys or ["id", "status"]) if str(k).strip()]
        nums = [re.sub(r"[^A-Za-z0-9_]", "_", str(k).strip()) for k in (numeric_keys or []) if str(k).strip()]
        checks = [f"json_valid({jcol}) = 1"]
        for k in req:
            checks.append(f"json_extract({jcol}, '$.{k}') IS NOT NULL")
        for k in nums:
            checks.append(f"json_type({jcol}, '$.{k}') IN ('integer', 'real')")
        check_sql = " AND ".join(checks)
        ddl = (
            f'CREATE TABLE IF NOT EXISTS "{tname}" ('
            f'id INTEGER PRIMARY KEY AUTOINCREMENT, '
            f'"{jcol}" TEXT NOT NULL CHECK ({check_sql}), '
            f'created_at TEXT NOT NULL DEFAULT (datetime(\'now\')))'
        )
        self.conn.execute(ddl)
        self.conn.commit()
        return {
            "table_name": tname,
            "json_column": jcol,
            "required_keys": req,
            "numeric_keys": nums,
            "constraint_count": len(checks),
            "ddl": ddl,
        }

    def compute_cohort_retention_matrix_query(
        self,
        table_name: str,
        *,
        user_col: str = "user_id",
        date_col: str = "event_date",
    ) -> dict[str, Any]:
        """Compute monthly acquisition cohort retention counts and percentages from an event/order table."""
        tname = re.sub(r"[^A-Za-z0-9_]", "_", str(table_name).strip())
        ucol = re.sub(r"[^A-Za-z0-9_]", "_", str(user_col).strip())
        dcol = re.sub(r"[^A-Za-z0-9_]", "_", str(date_col).strip())
        rows = self.conn.execute(
            f'SELECT "{ucol}", substr(CAST("{dcol}" AS TEXT), 1, 7) AS ym FROM "{tname}" '
            f'WHERE "{ucol}" IS NOT NULL AND "{dcol}" IS NOT NULL'
        ).fetchall()
        user_months: dict[str, set[str]] = {}
        for r in rows:
            uid = str(r[0])
            ym = str(r[1] or "")
            if len(ym) == 7 and ym[4] == "-":
                user_months.setdefault(uid, set()).add(ym)

        def _ym_to_idx(ym: str) -> int:
            y, m = int(ym[:4]), int(ym[5:7])
            return y * 12 + (m - 1)

        cohorts: dict[str, set[str]] = {}
        for uid, months in user_months.items():
            first_m = min(months)
            cohorts.setdefault(first_m, set()).add(uid)

        matrix: list[dict[str, Any]] = []
        max_offset = 0
        for cm in sorted(cohorts.keys()):
            base_users = cohorts[cm]
            base_n = len(base_users)
            cm_idx = _ym_to_idx(cm)
            offset_counts: dict[int, int] = {}
            for uid in base_users:
                for m in user_months[uid]:
                    off = _ym_to_idx(m) - cm_idx
                    if off >= 0:
                        offset_counts[off] = offset_counts.get(off, 0) + 1
                        if off > max_offset:
                            max_offset = off
            pct_by_off = {f"M+{k}": round(100.0 * v / max(1, base_n), 1) for k, v in sorted(offset_counts.items())}
            matrix.append({
                "cohort": cm,
                "cohort_size": base_n,
                "counts": {f"M+{k}": v for k, v in sorted(offset_counts.items())},
                "retention_pct": pct_by_off,
            })
        return {
            "table_name": tname,
            "cohort_count": len(matrix),
            "unique_users": len(user_months),
            "max_month_offset": max_offset,
            "cohorts": matrix,
        }

    def run_sql_query_masking_pii_anonymizer(
        self,
        sql: str,
        *,
        pii_columns: list[str] | None = None,
    ) -> dict[str, Any]:
        """Execute a read-only SELECT query and mask email, phone, and explicit PII columns in the result set."""
        q = str(sql or "").strip()
        if not q.lower().startswith(("select", "with")):
            raise ValueError("PII anonymizer only permits read-only SELECT/WITH queries.")
        cur = self.conn.execute(q)
        cols = [d[0] for d in (cur.description or [])]
        raw_rows = cur.fetchall()
        explicit = {c.strip().lower() for c in (pii_columns or []) if str(c).strip()}
        auto_pii = {"email", "phone", "mobile", "ssn", "tax_id", "cccd", "id_number", "credit_card", "address"}
        email_re = re.compile(r"\b([A-Za-z0-9._%+-])[A-Za-z0-9._%+-]*@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b")
        phone_re = re.compile(r"\b(\+?\d[\d\-\s]{5,})(\d{3})\b")
        masked_cells = 0
        out_rows: list[dict[str, Any]] = []
        for row in raw_rows:
            rec: dict[str, Any] = {}
            for ci, cname in enumerate(cols):
                val = row[ci]
                if val is None:
                    rec[cname] = None
                    continue
                sval = str(val)
                clow = cname.lower()
                if clow in explicit or any(k in clow for k in auto_pii):
                    if "@" in sval:
                        new_v = email_re.sub(r"\1***@\2", sval)
                    elif len(sval) >= 4:
                        new_v = "*" * (len(sval) - 3) + sval[-3:]
                    else:
                        new_v = "***"
                    masked_cells += 1
                    rec[cname] = new_v
                else:
                    new_v = email_re.sub(r"\1***@\2", sval)
                    new_v = phone_re.sub(r"***\2", new_v)
                    if new_v != sval:
                        masked_cells += 1
                        rec[cname] = new_v
                    else:
                        rec[cname] = val
            out_rows.append(rec)
        return {
            "columns": cols,
            "row_count": len(out_rows),
            "masked_cells": masked_cells,
            "rows": out_rows,
        }

    def export_database_sqlite_backup_and_checksum_bundle(
        self,
        dest_dir: str | Path,
        *,
        bundle_name: str = "hms_db_backup",
    ) -> dict[str, Any]:
        """Create a consistent SQLite backup copy using sqlite3.Connection.backup() and write a SHA-256 checksum manifest."""
        import hashlib as _hl
        import json as _json

        out_dir = Path(dest_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        safe = re.sub(r"[^A-Za-z0-9_-]", "_", str(bundle_name or "hms_db_backup").strip()) or "hms_db_backup"
        db_path = out_dir / f"{safe}.sqlite"
        if db_path.exists():
            db_path.unlink()
        dst_conn = sqlite3.connect(str(db_path))
        try:
            self.conn.backup(dst_conn)
            dst_conn.commit()
            tables = [
                str(r[0])
                for r in dst_conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
                ).fetchall()
            ]
        finally:
            dst_conn.close()
        raw_bytes = db_path.read_bytes()
        sha256 = _hl.sha256(raw_bytes).hexdigest()
        manifest_path = out_dir / f"{safe}.sha256.json"
        manifest = {
            "backup_file": db_path.name,
            "bytes": len(raw_bytes),
            "sha256": sha256,
            "table_count": len(tables),
            "tables": tables,
        }
        manifest_path.write_text(_json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
        return {
            "backup_path": str(db_path),
            "manifest_path": str(manifest_path),
            "sha256": sha256,
            "bytes": len(raw_bytes),
            "table_count": len(tables),
            "tables": tables,
        }

    # ── Round 43 Access/SQL Parity: Audit Trail Trigger System, Referential Integrity Orphan Scanner, Synthetic Seed Dataset & Markdown/HTML Report ──

    def create_audit_trail_trigger_system_for_table(
        self,
        table_name: str,
        *,
        audit_table: str = "hms_audit_trail",
        capture_columns: list[str] | None = None,
    ) -> dict[str, Any]:
        """Install an isolated audit trail table and AFTER INSERT/UPDATE/DELETE JSON diff triggers for ``table_name``."""
        qt = self._qident(table_name)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table_name}")
        all_cols = [str(r["name"]) for r in info]
        pk_col = next((str(r["name"]) for r in info if int(r["pk"] or 0) == 1), all_cols[0])
        if capture_columns:
            tracked = [str(c) for c in capture_columns if str(c) in all_cols] or all_cols
        else:
            tracked = all_cols
        safe_tbl = re.sub(r"[^A-Za-z0-9_]", "_", table_name)
        aud_tbl = re.sub(r"[^A-Za-z0-9_]", "_", str(audit_table or "hms_audit_trail").strip()) or "hms_audit_trail"
        qa = self._qident(aud_tbl)
        self.conn.execute(
            f"""
            CREATE TABLE IF NOT EXISTS {qa} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                table_name TEXT NOT NULL,
                operation TEXT NOT NULL,
                pk_val TEXT,
                old_json TEXT,
                new_json TEXT,
                changed_at TEXT NOT NULL DEFAULT (datetime('now'))
            )
            """
        )

        def _json_obj(prefix: str) -> str:
            pairs = ", ".join(
                f"'{c.replace(chr(39), chr(39) * 2)}', {prefix}.{self._qident(c)}"
                for c in tracked
            )
            return f"json_object({pairs})"

        esc_tbl = table_name.replace("'", "''")
        qpk = self._qident(pk_col)
        trigs = [
            f"trg_r43_{safe_tbl}_after_ins",
            f"trg_r43_{safe_tbl}_after_upd",
            f"trg_r43_{safe_tbl}_after_del",
        ]
        for tn in trigs:
            self.conn.execute(f"DROP TRIGGER IF EXISTS {self._qident(tn)}")
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trigs[0])} AFTER INSERT ON {qt} BEGIN "
            f"INSERT INTO {qa}(table_name, operation, pk_val, old_json, new_json) "
            f"VALUES ('{esc_tbl}', 'INSERT', CAST(NEW.{qpk} AS TEXT), NULL, {_json_obj('NEW')}); END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trigs[1])} AFTER UPDATE ON {qt} BEGIN "
            f"INSERT INTO {qa}(table_name, operation, pk_val, old_json, new_json) "
            f"VALUES ('{esc_tbl}', 'UPDATE', CAST(NEW.{qpk} AS TEXT), {_json_obj('OLD')}, {_json_obj('NEW')}); END;"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trigs[2])} AFTER DELETE ON {qt} BEGIN "
            f"INSERT INTO {qa}(table_name, operation, pk_val, old_json, new_json) "
            f"VALUES ('{esc_tbl}', 'DELETE', CAST(OLD.{qpk} AS TEXT), {_json_obj('OLD')}, NULL); END;"
        )
        self.conn.commit()
        existing = int(self.conn.execute(f"SELECT COUNT(*) FROM {qa} WHERE table_name = ?", (table_name,)).fetchone()[0])
        return {
            "table_name": table_name,
            "audit_table": aud_tbl,
            "pk_column": pk_col,
            "triggers": trigs,
            "tracked_columns": tracked,
            "existing_log_rows": existing,
        }

    def run_referential_integrity_and_orphan_key_scanner(self) -> dict[str, Any]:
        """Scan all user tables for declared foreign keys and orphan child rows via PRAGMA foreign_key_check."""
        tables = [
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
            ).fetchall()
        ]
        relationships: list[dict[str, Any]] = []
        for tbl in tables:
            qt = self._qident(tbl)
            for fk in self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall():
                relationships.append({
                    "table": tbl,
                    "fk_id": int(fk["id"]),
                    "from_column": str(fk["from"]),
                    "parent_table": str(fk["table"]),
                    "to_column": str(fk["to"] or ""),
                    "on_delete": str(fk["on_delete"] or ""),
                })
        violations: list[dict[str, Any]] = []
        for row in self.conn.execute("PRAGMA foreign_key_check").fetchall():
            violations.append({
                "table": str(row[0]),
                "rowid": int(row[1]) if row[1] is not None else None,
                "parent_table": str(row[2]),
                "fk_id": int(row[3]) if row[3] is not None else 0,
            })
        return {
            "tables_scanned": len(tables),
            "foreign_key_count": len(relationships),
            "orphan_violation_count": len(violations),
            "integrity_clean": len(violations) == 0,
            "relationships": relationships,
            "violations": violations,
        }

    def generate_synthetic_seed_dataset_for_table(
        self,
        table_name: str,
        *,
        row_count: int = 20,
        seed: int = 43,
    ) -> dict[str, Any]:
        """Deterministically seed ``table_name`` with type- and column-name-aware synthetic rows."""
        import random as _rnd

        qt = self._qident(table_name)
        info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
        if not info:
            raise ValueError(f"Table not found: {table_name}")
        n_rows = max(1, min(2000, int(row_count or 20)))
        rng = _rnd.Random(int(seed))
        insert_cols: list[tuple[str, str]] = []
        for col in info:
            cname = str(col["name"])
            ctype = str(col["type"] or "TEXT").upper()
            is_int_pk = int(col["pk"] or 0) == 1 and "INT" in ctype
            if is_int_pk:
                continue
            insert_cols.append((cname, ctype))
        if not insert_cols:
            raise ValueError(f"No insertable non-auto-PK columns in table: {table_name}")

        first_names = ("An", "Binh", "Chi", "Dung", "Huy", "Lan", "Minh", "Ngoc", "Phuc", "Trang")
        last_names = ("Nguyen", "Tran", "Le", "Pham", "Hoang", "Vu", "Vo", "Dang")
        statuses = ("active", "pending", "approved", "archived")
        depts = ("Engineering", "Finance", "Operations", "Sales", "Legal")

        qcols = ", ".join(self._qident(c) for c, _ in insert_cols)
        placeholders = ", ".join("?" for _ in insert_cols)
        samples: list[dict[str, Any]] = []
        for i in range(n_rows):
            vals: list[Any] = []
            rec: dict[str, Any] = {}
            for cname, ctype in insert_cols:
                cl = cname.lower()
                if "email" in cl or "mail" in cl:
                    v: Any = f"{rng.choice(first_names).lower()}.{i + 1}@hms.pro.vn"
                elif "phone" in cl or "tel" in cl:
                    v = f"+84-9{rng.randint(10000000, 99999999)}"
                elif "date" in cl or "time" in cl or "_at" in cl:
                    v = f"2026-{rng.randint(1, 12):02d}-{rng.randint(1, 28):02d}"
                elif "status" in cl or "state" in cl:
                    v = rng.choice(statuses)
                elif "dept" in cl or "category" in cl or "team" in cl:
                    v = rng.choice(depts)
                elif "name" in cl:
                    v = f"{rng.choice(last_names)} {rng.choice(first_names)} #{i + 1}"
                elif "INT" in ctype or "BOOL" in ctype:
                    v = rng.randint(1, 500)
                elif any(tok in ctype for tok in ("REAL", "FLOAT", "DOUB", "NUM", "DEC")) or any(
                    tok in cl for tok in ("price", "amount", "cost", "total", "salary", "score", "rate")
                ):
                    v = round(rng.uniform(10.0, 5000.0), 2)
                else:
                    v = f"{cname}_{i + 1:03d}"
                vals.append(v)
                rec[cname] = v
            self.conn.execute(f"INSERT INTO {qt} ({qcols}) VALUES ({placeholders})", vals)
            if len(samples) < 5:
                samples.append(rec)
        self.conn.commit()
        total = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
        return {
            "table_name": table_name,
            "inserted_rows": n_rows,
            "total_rows": total,
            "seed": int(seed),
            "sample_rows": samples,
        }

    def export_query_result_to_markdown_and_html_report(
        self,
        sql: str,
        dest_md: str | Path,
        dest_html: str | Path,
        *,
        title: str = "HMS-EDATA Query Report",
    ) -> dict[str, Any]:
        """Execute ``sql`` and export formatted GitHub-Flavored Markdown and standalone corporate HTML5 reports."""
        import html as _html

        cur = self.conn.execute(str(sql))
        cols = [str(d[0]) for d in (cur.description or [])]
        rows = [list(r) for r in cur.fetchall()]
        md_p = Path(dest_md)
        html_p = Path(dest_html)
        md_p.parent.mkdir(parents=True, exist_ok=True)
        html_p.parent.mkdir(parents=True, exist_ok=True)

        md_lines = [f"# {title}", "", f"_Rows: {len(rows)} | Columns: {len(cols)}_", ""]
        if cols:
            md_lines.append("| " + " | ".join(c.replace("|", "\\|") for c in cols) + " |")
            md_lines.append("| " + " | ".join("---" for _ in cols) + " |")
            for row in rows:
                md_lines.append("| " + " | ".join(str("" if v is None else v).replace("|", "\\|").replace("\n", " ") for v in row) + " |")
        md_p.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

        th_cells = "".join(f"<th>{_html.escape(c)}</th>" for c in cols)
        tr_rows: list[str] = []
        for row in rows:
            tds: list[str] = []
            for v in row:
                cls = ' class="num"' if isinstance(v, (int, float)) and not isinstance(v, bool) else ""
                tds.append(f"<td{cls}>{_html.escape('' if v is None else str(v))}</td>")
            tr_rows.append("<tr>" + "".join(tds) + "</tr>")
        html_doc = (
            "<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'/>"
            f"<title>{_html.escape(str(title))}</title>"
            "<style>body{font-family:'Segoe UI',system-ui,sans-serif;margin:28px;color:#0F172A;background:#F8FAFC;}"
            "h1{color:#0F2B5B;margin-bottom:4px;}.meta{color:#475569;font-size:13px;margin-bottom:18px;}"
            "table{border-collapse:collapse;width:100%;background:#FFFFFF;box-shadow:0 2px 10px rgba(15,23,42,.07);}"
            "th{background:#0F2B5B;color:#FFFFFF;text-align:left;padding:9px 12px;font-size:13px;}"
            "td{border-bottom:1px solid #E2E8F0;padding:8px 12px;font-size:13px;}tr:nth-child(even){background:#F8FAFC;}"
            "td.num{text-align:right;font-variant-numeric:tabular-nums;}</style></head><body>"
            f"<h1>{_html.escape(str(title))}</h1>"
            f"<div class='meta'>Rows: {len(rows)} &bull; Columns: {len(cols)}</div>"
            f"<table><thead><tr>{th_cells}</tr></thead><tbody>{''.join(tr_rows)}</tbody></table>"
            "</body></html>"
        )
        html_p.write_text(html_doc, encoding="utf-8")
        return {
            "md_path": str(md_p),
            "html_path": str(html_p),
            "columns": cols,
            "row_count": len(rows),
            "md_bytes": md_p.stat().st_size,
            "html_bytes": html_p.stat().st_size,
        }

    # ── Round 44 Access/SQL Enterprise Parity (Temporal History, Normalization Smells, Parameterized Reports, Full DDL+Seed) ──

    def create_temporal_history_versioned_table_and_query_as_of(
        self,
        table_name: str,
        *,
        columns: list[tuple[str, str]] | None = None,
        seed_rows: list[dict[str, Any]] | None = None,
        as_of_iso: str | None = None,
    ) -> dict[str, Any]:
        """Create a system-versioned temporal table + history table + UPDATE/DELETE triggers, and query state as-of a timestamp."""
        import json as _json
        import datetime as _dt

        tname = str(table_name or "contracts").strip()
        hname = f"{tname}_history"
        qt = self._qident(tname)
        qh = self._qident(hname)
        col_defs = list(columns) if columns else [("name", "TEXT"), ("status", "TEXT"), ("amount", "REAL")]
        col_names = [c for c, _ in col_defs]

        cols_sql = ", ".join(f"{self._qident(c)} {t}" for c, t in col_defs)
        self.conn.execute(
            f"CREATE TABLE IF NOT EXISTS {qt} ("
            f"id INTEGER PRIMARY KEY AUTOINCREMENT, {cols_sql}, "
            f"valid_from TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%SZ','now')))"
        )
        self.conn.execute(
            f"CREATE TABLE IF NOT EXISTS {qh} ("
            f"hist_id INTEGER PRIMARY KEY AUTOINCREMENT, orig_id INTEGER NOT NULL, "
            f"op TEXT NOT NULL, valid_from TEXT NOT NULL, valid_to TEXT NOT NULL, payload_json TEXT NOT NULL)"
        )

        # Build json_object(...) expression over all domain columns + id
        j_args = ["'id'", "OLD.id"]
        for cname in col_names:
            j_args.append(f"'{cname}'")
            j_args.append(f"OLD.{self._qident(cname)}")
        json_expr = f"json_object({', '.join(j_args)})"

        trg_upd = f"trg_{tname}_temporal_upd"
        trg_del = f"trg_{tname}_temporal_del"
        self.conn.execute(f"DROP TRIGGER IF EXISTS {self._qident(trg_upd)}")
        self.conn.execute(f"DROP TRIGGER IF EXISTS {self._qident(trg_del)}")
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trg_upd)} AFTER UPDATE ON {qt} BEGIN "
            f"INSERT INTO {qh}(orig_id, op, valid_from, valid_to, payload_json) "
            f"VALUES (OLD.id, 'UPDATE', OLD.valid_from, NEW.valid_from, {json_expr}); END"
        )
        self.conn.execute(
            f"CREATE TRIGGER {self._qident(trg_del)} AFTER DELETE ON {qt} BEGIN "
            f"INSERT INTO {qh}(orig_id, op, valid_from, valid_to, payload_json) "
            f"VALUES (OLD.id, 'DELETE', OLD.valid_from, strftime('%Y-%m-%dT%H:%M:%SZ','now'), {json_expr}); END"
        )

        inserted = 0
        if seed_rows:
            for rec in seed_rows:
                keys = [c for c in col_names if c in rec]
                vals = [rec[c] for c in keys]
                if "valid_from" in rec:
                    keys.append("valid_from")
                    vals.append(str(rec["valid_from"]))
                if keys:
                    qcols = ", ".join(self._qident(k) for k in keys)
                    phs = ", ".join("?" for _ in keys)
                    self.conn.execute(f"INSERT INTO {qt} ({qcols}) VALUES ({phs})", vals)
                    inserted += 1
        self.conn.commit()

        as_of = str(as_of_iso or _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
        as_of_rows: list[dict[str, Any]] = []
        # Current rows valid at as_of
        cur_cols = ["id"] + col_names + ["valid_from"]
        cur_sel = ", ".join(self._qident(c) for c in cur_cols)
        for row in self.conn.execute(
            f"SELECT {cur_sel} FROM {qt} WHERE valid_from <= ?", (as_of,)
        ).fetchall():
            item = {cur_cols[i]: row[i] for i in range(len(cur_cols))}
            item["_source"] = "current"
            as_of_rows.append(item)
        # Historical rows spanning as_of
        for hrow in self.conn.execute(
            f"SELECT orig_id, valid_from, valid_to, payload_json FROM {qh} WHERE valid_from <= ? AND valid_to > ?",
            (as_of, as_of),
        ).fetchall():
            payload = _json.loads(hrow[3])
            payload["valid_from"] = hrow[1]
            payload["valid_to"] = hrow[2]
            payload["_source"] = "history"
            as_of_rows.append(payload)

        cur_cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
        hist_cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {qh}").fetchone()[0])
        return {
            "table_name": tname,
            "history_table": hname,
            "triggers": [trg_upd, trg_del],
            "inserted_seed_rows": inserted,
            "current_row_count": cur_cnt,
            "history_row_count": hist_cnt,
            "as_of_iso": as_of,
            "as_of_row_count": len(as_of_rows),
            "as_of_rows": as_of_rows,
        }

    def detect_schema_normalization_and_wide_table_smells(
        self,
        *,
        wide_col_threshold: int = 12,
    ) -> dict[str, Any]:
        """Audit user SQLite tables for 1NF/2NF/3NF normalization smells: wide tables, repeating column groups, missing PKs, and low-cardinality text columns."""
        import re as _re

        thr = max(4, int(wide_col_threshold or 12))
        tables = [
            str(r[0])
            for r in self.conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' "
                "AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '_hms_%' ORDER BY name"
            ).fetchall()
        ]
        smells: list[dict[str, Any]] = []
        num_rx = _re.compile(r"^([A-Za-z_]+?)_?(\d+)$")

        for tbl in tables:
            qt = self._qident(tbl)
            info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
            col_names = [str(r[1]) for r in info]
            col_types = {str(r[1]): str(r[2] or "").upper() for r in info}
            has_pk = any(int(r[5] or 0) > 0 for r in info)

            if len(col_names) >= thr:
                smells.append({
                    "table": tbl,
                    "smell": "WIDE_TABLE",
                    "severity": "medium",
                    "detail": f"Table has {len(col_names)} columns (threshold={thr}); consider vertical decomposition.",
                })
            if not has_pk:
                smells.append({
                    "table": tbl,
                    "smell": "MISSING_PRIMARY_KEY",
                    "severity": "high",
                    "detail": "Table lacks an explicit PRIMARY KEY constraint.",
                })
            # Repeating numbered column groups (1NF smell)
            groups: dict[str, list[str]] = {}
            for cn in col_names:
                m = num_rx.match(cn)
                if m:
                    groups.setdefault(m.group(1).lower(), []).append(cn)
            for prefix, members in sorted(groups.items()):
                if len(members) >= 2:
                    smells.append({
                        "table": tbl,
                        "smell": "REPEATING_COLUMN_GROUP",
                        "severity": "high",
                        "columns": members,
                        "detail": f"Repeating group '{prefix}*' ({', '.join(members)}) violates 1NF; extract child table.",
                    })
            # Low-cardinality repeated text column (3NF lookup table smell)
            row_cnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])
            if row_cnt >= 6:
                for cn in col_names:
                    if "TEXT" in col_types.get(cn, "") or col_types.get(cn, "") == "":
                        qc = self._qident(cn)
                        stats = self.conn.execute(
                            f"SELECT COUNT({qc}), COUNT(DISTINCT {qc}) FROM {qt} WHERE {qc} IS NOT NULL AND {qc} != ''"
                        ).fetchone()
                        non_null = int(stats[0] or 0)
                        distinct = int(stats[1] or 0)
                        if non_null >= 6 and 1 <= distinct <= max(2, int(non_null * 0.30)):
                            smells.append({
                                "table": tbl,
                                "smell": "DENORMALIZED_REPEATED_TEXT",
                                "severity": "low",
                                "column": cn,
                                "detail": f"Column '{cn}' has {distinct} distinct values across {non_null} rows; candidate for lookup table.",
                            })

        penalty = sum(20 if s["severity"] == "high" else (12 if s["severity"] == "medium" else 5) for s in smells)
        score = max(0, min(100, 100 - penalty))
        return {
            "tables_scanned": len(tables),
            "table_names": tables,
            "smell_count": len(smells),
            "smells": smells,
            "normalization_score": score,
        }

    def create_saved_parameterized_report_view_and_run(
        self,
        report_name: str,
        sql_template: str,
        *,
        params: dict[str, Any] | list[Any] | None = None,
        description: str = "",
    ) -> dict[str, Any]:
        """Persist a named parameterized read-only SQL report template, execute it safely, and return rows + numeric aggregates."""
        import datetime as _dt

        rname = str(report_name or "").strip()
        sql_clean = str(sql_template or "").strip()
        if not rname or not sql_clean:
            raise ValueError("report_name and sql_template are required.")
        first_tok = sql_clean.lstrip("(").split(None, 1)[0].upper()
        if first_tok not in ("SELECT", "WITH", "VALUES"):
            raise ValueError("Saved parameterized reports only allow read-only SELECT/WITH queries.")

        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS _hms_saved_reports ("
            "name TEXT PRIMARY KEY, sql_template TEXT NOT NULL, description TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL)"
        )
        now_iso = _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.conn.execute(
            "INSERT INTO _hms_saved_reports(name, sql_template, description, updated_at) VALUES (?,?,?,?) "
            "ON CONFLICT(name) DO UPDATE SET sql_template=excluded.sql_template, description=excluded.description, updated_at=excluded.updated_at",
            (rname, sql_clean, str(description or ""), now_iso),
        )
        self.conn.commit()

        cur = self.conn.execute(sql_clean, params if params is not None else ())
        cols = [str(d[0]) for d in (cur.description or [])]
        raw_rows = [list(r) for r in cur.fetchall()]
        dict_rows = [{cols[i]: r[i] for i in range(len(cols))} for r in raw_rows]

        aggregates: dict[str, dict[str, float]] = {}
        for ci, cname in enumerate(cols):
            nums = [float(r[ci]) for r in raw_rows if isinstance(r[ci], (int, float)) and not isinstance(r[ci], bool)]
            if nums:
                aggregates[cname] = {
                    "count": float(len(nums)),
                    "sum": round(sum(nums), 4),
                    "avg": round(sum(nums) / len(nums), 4),
                    "min": round(min(nums), 4),
                    "max": round(max(nums), 4),
                }
        saved_cnt = int(self.conn.execute("SELECT COUNT(*) FROM _hms_saved_reports").fetchone()[0])
        return {
            "report_name": rname,
            "description": str(description or ""),
            "columns": cols,
            "row_count": len(dict_rows),
            "rows": dict_rows,
            "numeric_aggregates": aggregates,
            "saved_report_count": saved_cnt,
        }

    def export_database_full_ddl_and_seed_sql_script(
        self,
        dest_sql: str | Path,
        *,
        verify_replay: bool = True,
    ) -> dict[str, Any]:
        """Export complete ordered SQLite DDL (tables/indexes/views/triggers) + quoted INSERT seed script and optionally verify in-memory replay."""
        import sqlite3 as _sq

        def _sql_lit(v: Any) -> str:
            if v is None:
                return "NULL"
            if isinstance(v, bool):
                return "1" if v else "0"
            if isinstance(v, (int, float)):
                return str(v)
            if isinstance(v, (bytes, bytearray)):
                return f"X'{bytes(v).hex().upper()}'"
            return "'" + str(v).replace("'", "''") + "'"

        out_p = Path(dest_sql)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        lines: list[str] = [
            "-- HMS-EDATA Full DDL & Seed SQL Export",
            "PRAGMA foreign_keys=OFF;",
            "BEGIN TRANSACTION;",
            "",
        ]
        tables = self.conn.execute(
            "SELECT name, sql FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND sql IS NOT NULL ORDER BY name"
        ).fetchall()
        indexes = self.conn.execute(
            "SELECT name, sql FROM sqlite_master WHERE type='index' AND name NOT LIKE 'sqlite_%' AND sql IS NOT NULL ORDER BY name"
        ).fetchall()
        views = self.conn.execute(
            "SELECT name, sql FROM sqlite_master WHERE type='view' AND sql IS NOT NULL ORDER BY name"
        ).fetchall()
        triggers = self.conn.execute(
            "SELECT name, sql FROM sqlite_master WHERE type='trigger' AND sql IS NOT NULL ORDER BY name"
        ).fetchall()

        seed_rows = 0
        for tname, tsql in tables:
            lines.append(f"{tsql.rstrip(';')};")
            qt = self._qident(str(tname))
            info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
            cnames = [str(r[1]) for r in info]
            if cnames:
                qcols = ", ".join(self._qident(c) for c in cnames)
                for row in self.conn.execute(f"SELECT {qcols} FROM {qt}").fetchall():
                    vals = ", ".join(_sql_lit(v) for v in row)
                    lines.append(f"INSERT INTO {qt} ({qcols}) VALUES ({vals});")
                    seed_rows += 1
            lines.append("")

        for _, isql in indexes:
            lines.append(f"{isql.rstrip(';')};")
        for _, vsql in views:
            lines.append(f"{vsql.rstrip(';')};")
        for _, trsql in triggers:
            lines.append(f"{trsql.rstrip(';')};")
        lines.extend(["", "COMMIT;", "PRAGMA foreign_keys=ON;", ""])

        script_text = "\n".join(lines)
        out_p.write_text(script_text, encoding="utf-8")

        replay_ok = False
        replayed_tables = 0
        if verify_replay:
            mem = _sq.connect(":memory:")
            try:
                mem.executescript(script_text)
                replayed_tables = int(
                    mem.execute(
                        "SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
                    ).fetchone()[0]
                )
                replay_ok = replayed_tables == len(tables)
            finally:
                mem.close()

        return {
            "path": str(out_p),
            "bytes": out_p.stat().st_size if out_p.exists() else 0,
            "table_count": len(tables),
            "index_count": len(indexes),
            "view_count": len(views),
            "trigger_count": len(triggers),
            "seed_row_count": seed_rows,
            "replay_verified": replay_ok,
            "replayed_tables": replayed_tables,
        }

    # ── Round 45 Access/SQL Enterprise Parity Methods ──

    def create_materialized_summary_snapshot_table_and_refresh(
        self,
        snapshot_name: str,
        source_sql: str,
        *,
        description: str = "",
    ) -> dict[str, Any]:
        """Materialize an arbitrary SELECT aggregation query into a physical SQLite snapshot table and record refresh metadata."""
        import datetime as _dt

        sname = re.sub(r"[^A-Za-z0-9_]", "_", str(snapshot_name or "").strip())
        if not sname or sname[0].isdigit():
            raise ValueError("Invalid snapshot table name.")
        sql_clean = str(source_sql or "").strip().rstrip(";")
        if not sql_clean.lower().startswith(("select", "with")):
            raise ValueError("Materialized snapshot source_sql must be a SELECT or WITH query.")

        now_iso = _dt.datetime.now(_dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        qsnap = self._qident(sname)
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS _hms_materialized_snapshots (
                snapshot_name TEXT PRIMARY KEY,
                source_sql TEXT NOT NULL,
                description TEXT NOT NULL DEFAULT '',
                refreshed_at TEXT NOT NULL,
                row_count INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        self.conn.execute(f"DROP TABLE IF EXISTS {qsnap}")
        self.conn.execute(f"CREATE TABLE {qsnap} AS {sql_clean}")
        info = self.conn.execute(f"PRAGMA table_info({qsnap})").fetchall()
        cols = [str(r[1]) for r in info]
        row_count = int(self.conn.execute(f"SELECT COUNT(*) FROM {qsnap}").fetchone()[0])
        preview = [dict(zip(cols, r)) for r in self.conn.execute(f"SELECT * FROM {qsnap} LIMIT 10").fetchall()]
        self.conn.execute(
            """
            INSERT INTO _hms_materialized_snapshots(snapshot_name, source_sql, description, refreshed_at, row_count)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(snapshot_name) DO UPDATE SET
                source_sql=excluded.source_sql,
                description=excluded.description,
                refreshed_at=excluded.refreshed_at,
                row_count=excluded.row_count
            """,
            (sname, sql_clean, str(description or ""), now_iso, row_count),
        )
        self.conn.commit()
        return {
            "snapshot_name": sname,
            "row_count": row_count,
            "columns": cols,
            "refreshed_at": now_iso,
            "preview_rows": preview,
        }

    def run_sql_index_advisor_and_query_plan_analyzer(
        self,
        queries: list[str],
    ) -> dict[str, Any]:
        """Run EXPLAIN QUERY PLAN across SQL queries, flag full table scans, and emit CREATE INDEX recommendations."""
        q_list = [str(q).strip().rstrip(";") for q in (queries or []) if str(q).strip()]
        plans: list[dict[str, Any]] = []
        recommendations: list[dict[str, Any]] = []
        seen_recs: set[tuple[str, str]] = set()
        scan_rx = re.compile(r"\bSCAN\s+([A-Za-z0-9_]+)\b", re.IGNORECASE)
        pred_rx = re.compile(r"\b([A-Za-z_][A-Za-z0-9_]*)\s*(?:=|>=|<=|>|<|IN\b|BETWEEN\b)", re.IGNORECASE)
        full_scan_count = 0

        for idx, sql in enumerate(q_list):
            plan_rows = [str(r[-1]) for r in self.conn.execute(f"EXPLAIN QUERY PLAN {sql}").fetchall()]
            scanned_tables: list[str] = []
            for prow in plan_rows:
                if "USING INDEX" in prow.upper() or "USING COVERING INDEX" in prow.upper():
                    continue
                m = scan_rx.search(prow)
                if m:
                    tname = m.group(1)
                    if tname.upper() not in ("SUBQUERY", "CONSTANT") and tname not in scanned_tables:
                        scanned_tables.append(tname)
            if scanned_tables:
                full_scan_count += 1
            where_part = sql.split("WHERE", 1)[1] if "WHERE" in sql.upper() else ""
            if not where_part:
                m_w = re.search(r"\bWHERE\b(.+)$", sql, re.IGNORECASE | re.DOTALL)
                where_part = m_w.group(1) if m_w else ""
            pred_cols = [m.group(1) for m in pred_rx.finditer(where_part)]
            for tname in scanned_tables:
                try:
                    qt = self._qident(tname)
                    tcols = {str(r[1]).lower(): str(r[1]) for r in self.conn.execute(f"PRAGMA table_info({qt})").fetchall()}
                    existing_idx_cols: set[str] = set()
                    for ir in self.conn.execute(f"PRAGMA index_list({qt})").fetchall():
                        iname = str(ir[1])
                        qi = self._qident(iname)
                        for ic in self.conn.execute(f"PRAGMA index_info({qi})").fetchall():
                            if ic[2]:
                                existing_idx_cols.add(str(ic[2]).lower())
                except Exception:
                    continue
                for pc in pred_cols:
                    pcl = pc.lower()
                    if pcl in tcols and pcl not in existing_idx_cols:
                        real_col = tcols[pcl]
                        key = (tname.lower(), pcl)
                        if key not in seen_recs:
                            seen_recs.add(key)
                            idx_name = re.sub(r"[^A-Za-z0-9_]", "_", f"idx_{tname}_{real_col}")
                            recommendations.append({
                                "table": tname,
                                "column": real_col,
                                "index_name": idx_name,
                                "ddl": f'CREATE INDEX IF NOT EXISTS {self._qident(idx_name)} ON {self._qident(tname)} ({self._qident(real_col)});',
                                "reason": f"Full table SCAN on {tname} filtered by {real_col}",
                            })
            plans.append({
                "query_index": idx,
                "sql": sql,
                "plan_steps": plan_rows,
                "full_scan_tables": scanned_tables,
            })

        return {
            "queries_analyzed": len(plans),
            "full_scan_query_count": full_scan_count,
            "recommendation_count": len(recommendations),
            "recommendations": recommendations,
            "plans": plans,
        }

    def import_json_array_into_typed_table_with_schema_inference(
        self,
        table_name: str,
        records_or_path: list[dict[str, Any]] | str | Path,
        *,
        replace: bool = True,
    ) -> dict[str, Any]:
        """Infer SQLite column types (INTEGER/REAL/TEXT) from a JSON array or file and bulk-import into a typed table."""
        import json as _json

        tname = re.sub(r"[^A-Za-z0-9_]", "_", str(table_name or "").strip())
        if not tname or tname[0].isdigit():
            raise ValueError("Invalid target table name.")
        if isinstance(records_or_path, (str, Path)):
            raw = _json.loads(Path(records_or_path).read_text(encoding="utf-8"))
        else:
            raw = records_or_path
        if not isinstance(raw, list) or not raw:
            raise ValueError("JSON payload must be a non-empty array of objects.")
        rows = [r for r in raw if isinstance(r, dict)]
        if not rows:
            raise ValueError("JSON array contains no object records.")

        col_order: list[str] = []
        col_types: dict[str, set[str]] = {}
        for row in rows:
            for k, v in row.items():
                ck = re.sub(r"[^A-Za-z0-9_]", "_", str(k).strip()) or "col"
                if ck not in col_types:
                    col_order.append(ck)
                    col_types[ck] = set()
                if v is None:
                    continue
                if isinstance(v, bool) or isinstance(v, int):
                    col_types[ck].add("INTEGER")
                elif isinstance(v, float):
                    col_types[ck].add("REAL")
                else:
                    col_types[ck].add("TEXT")

        inferred_schema: list[dict[str, str]] = []
        col_defs: list[str] = []
        for ck in col_order:
            ts = col_types[ck]
            if not ts or "TEXT" in ts:
                sql_t = "TEXT"
            elif "REAL" in ts:
                sql_t = "REAL"
            else:
                sql_t = "INTEGER"
            inferred_schema.append({"column": ck, "type": sql_t})
            col_defs.append(f"{self._qident(ck)} {sql_t}")

        qt = self._qident(tname)
        if replace:
            self.conn.execute(f"DROP TABLE IF EXISTS {qt}")
        self.conn.execute(f"CREATE TABLE IF NOT EXISTS {qt} ({', '.join(col_defs)})")
        qcols = ", ".join(self._qident(c) for c in col_order)
        placeholders = ", ".join("?" for _ in col_order)
        ins_sql = f"INSERT INTO {qt} ({qcols}) VALUES ({placeholders})"

        inserted = 0
        for row in rows:
            norm_map = {re.sub(r"[^A-Za-z0-9_]", "_", str(k).strip()) or "col": v for k, v in row.items()}
            vals: list[Any] = []
            for item in inferred_schema:
                val = norm_map.get(item["column"])
                if isinstance(val, (dict, list)):
                    val = _json.dumps(val, ensure_ascii=False)
                elif isinstance(val, bool):
                    val = int(val)
                vals.append(val)
            self.conn.execute(ins_sql, vals)
            inserted += 1
        self.conn.commit()
        return {
            "table_name": tname,
            "inferred_schema": inferred_schema,
            "column_count": len(inferred_schema),
            "rows_inserted": inserted,
        }

    def export_table_data_dictionary_er_mermaid_and_json(
        self,
        dest_mermaid: str | Path,
        dest_json: str | Path,
    ) -> dict[str, Any]:
        """Export a complete database data dictionary JSON and Mermaid erDiagram (.mmd) with PK/FK edges."""
        import json as _json

        mmd_p = Path(dest_mermaid)
        json_p = Path(dest_json)
        mmd_p.parent.mkdir(parents=True, exist_ok=True)
        json_p.parent.mkdir(parents=True, exist_ok=True)

        tbl_rows = self.conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
        ).fetchall()
        entities: list[dict[str, Any]] = []
        relationships: list[dict[str, str]] = []
        mmd_lines: list[str] = ["erDiagram"]

        for (tname,) in tbl_rows:
            tname_s = str(tname)
            qt = self._qident(tname_s)
            cols_info = self.conn.execute(f"PRAGMA table_info({qt})").fetchall()
            fks_info = self.conn.execute(f"PRAGMA foreign_key_list({qt})").fetchall()
            idxs_info = self.conn.execute(f"PRAGMA index_list({qt})").fetchall()
            rcnt = int(self.conn.execute(f"SELECT COUNT(*) FROM {qt}").fetchone()[0])

            fk_cols = {str(fk[3]): (str(fk[2]), str(fk[4])) for fk in fks_info}
            cols_dict: list[dict[str, Any]] = []
            safe_ent = re.sub(r"[^A-Za-z0-9_]", "_", tname_s)
            mmd_lines.append(f"    {safe_ent} {{")
            for ci in cols_info:
                cname = str(ci[1])
                ctype = str(ci[2] or "TEXT").split("(")[0].strip().upper() or "TEXT"
                notnull = bool(ci[3])
                is_pk = bool(ci[5])
                is_fk = cname in fk_cols
                markers = [m for m, flag in (("PK", is_pk), ("FK", is_fk)) if flag]
                m_str = f" {','.join(markers)}" if markers else ""
                mmd_lines.append(f"        {ctype} {re.sub(r'[^A-Za-z0-9_]', '_', cname)}{m_str}")
                cols_dict.append({
                    "name": cname,
                    "type": str(ci[2] or "TEXT"),
                    "not_null": notnull,
                    "primary_key": is_pk,
                    "foreign_key_target": f"{fk_cols[cname][0]}.{fk_cols[cname][1]}" if is_fk else "",
                })
            mmd_lines.append("    }")
            for fk in fks_info:
                parent_tbl = str(fk[2])
                from_col = str(fk[3])
                to_col = str(fk[4])
                relationships.append({
                    "parent_table": parent_tbl,
                    "child_table": tname_s,
                    "from_column": from_col,
                    "to_column": to_col,
                })
                p_safe = re.sub(r"[^A-Za-z0-9_]", "_", parent_tbl)
                mmd_lines.append(f'    {p_safe} ||--o{{ {safe_ent} : "{from_col}"')

            entities.append({
                "table": tname_s,
                "row_count": rcnt,
                "column_count": len(cols_dict),
                "index_count": len(idxs_info),
                "columns": cols_dict,
            })

        mmd_text = "\n".join(mmd_lines) + "\n"
        mmd_p.write_text(mmd_text, encoding="utf-8")
        payload = {
            "table_count": len(entities),
            "relationship_count": len(relationships),
            "entities": entities,
            "relationships": relationships,
            "mermaid_path": str(mmd_p),
            "json_path": str(json_p),
        }
        json_p.write_text(_json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        return payload

    def close(self) -> None:
        self.conn.close()
