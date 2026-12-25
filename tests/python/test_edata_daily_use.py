"""HMS-EDATA in an office day: open, change, save, import, print, and never lose or silently change anything."""

from __future__ import annotations

from contextlib import closing
import os
from pathlib import Path
import sqlite3
import subprocess
import sys

import openpyxl
import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QTextDocument
from PySide6.QtWidgets import QDialog, QFileDialog, QInputDialog, QLineEdit, QMessageBox, QTableWidget

from hms_office.axess import app as edata_app
from hms_office.axess.app import AxessMainWindow
from hms_office.axess.db_engine import AxessDatabase
from hms_office.axess.values import parse_number
from hms_office.common import i18n


@pytest.fixture
def user(monkeypatch):
    """What the pretended user is told and asked, and what he answers."""

    class User:
        told: list[str] = []
        yes = True
        item = 0
        save_as = ""
        open_as = ""

    User.told = []
    sb = QMessageBox.StandardButton
    monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: User.told.append(a[2]))
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: User.told.append(a[2]))
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: (User.told.append(a[2]), sb.Yes if User.yes else sb.No)[1])
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(User.save_as), ""))
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(User.open_as), ""))
    monkeypatch.setattr(QInputDialog, "getItem", lambda *a, **k: (a[3][User.item], True))
    return User


@pytest.fixture
def win(qtbot, monkeypatch, user):
    monkeypatch.setattr(i18n, "_ACTIVE_LANGUAGE", "vi")
    w = AxessMainWindow()
    w.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    w.show()
    monkeypatch.setattr(w, "_is_interactive", lambda: True)
    monkeypatch.setattr(w, "confirm_close_if_dirty", lambda **k: True)
    qtbot.addWidget(w)
    return w


def make(path: Path, sql: str) -> Path:
    with closing(sqlite3.connect(path)) as con:
        con.executescript(sql)
        con.commit()
    return path


def query(path: Path, sql: str) -> list[tuple]:
    with closing(sqlite3.connect(path)) as con:
        return con.execute(sql).fetchall()


def pick(w: AxessMainWindow, table: str) -> None:
    w.obj_tables.setCurrentItem(w.obj_tables.findItems(table, Qt.MatchFlag.MatchExactly)[0])


def grid(table: QTableWidget) -> list[list[str]]:
    return [[table.item(r, c).text() for c in range(table.columnCount())] for r in range(table.rowCount())]


KH = "create table KH(ID integer primary key, Ten text); insert into KH values(1,'Một'),(2,'Hai')"


# ── When is work written? ──


def test_the_file_changes_on_save_and_not_before(win, tmp_path):
    path = make(tmp_path / "cty.sqlite", KH)
    before = path.read_bytes()
    win.open_document_path(path)
    assert win.ds_table.item(0, 1).text() == "Một"
    assert not win._dirty
    win.ds_table.item(0, 1).setText("ĐÃ SỬA")
    win.ds_table.setCurrentCell(1, 0)
    win._delete_selected_ds_row()
    assert win._dirty and path.read_bytes() == before
    win.save_document()
    assert query(path, "select * from KH") == [(1, "ĐÃ SỬA")]
    assert not win._dirty
    assert query(path, "select name from sqlite_master") == [("KH",)], "nothing of ours in a file of another program"
    assert [p.name for p in tmp_path.iterdir()] == ["cty.sqlite"]


def test_saving_the_opened_file_ends(tmp_path):
    """It used to wait for itself for ever, so this runs in a process that can be stopped."""
    path = make(tmp_path / "a.hdb", KH)
    code = (
        "import sys; from pathlib import Path; from PySide6.QtWidgets import QApplication; q = QApplication([])\n"
        "from hms_office.axess.app import AxessMainWindow\n"
        "w = AxessMainWindow(); p = Path(sys.argv[1]); w.open_document_path(p)\n"
        "w.ds_table.item(0, 1).setText('Mới'); assert w.save_document(); assert w.save_document(); w.close()"
    )
    env = {**os.environ, "QT_QPA_PLATFORM": "offscreen", "PYTHONPATH": os.pathsep.join(p for p in sys.path if p)}
    subprocess.run([sys.executable, "-c", code, str(path)], check=True, timeout=60, env=env)
    assert query(path, "select Ten from KH where ID = 1") == [("Mới",)]


def test_after_save_as_the_original_is_left_alone(win, user, tmp_path):
    path = make(tmp_path / "cty.sqlite", KH)
    win.open_document_path(path)
    user.save_as = tmp_path / "ban_sao.sqlite"
    assert win.save_document_as()
    win.ds_table.item(1, 1).setText("SAU KHI LƯU THÀNH")
    win.save_document()
    assert query(path, "select Ten from KH") == [("Một",), ("Hai",)]
    assert query(user.save_as, "select Ten from KH") == [("Một",), ("SAU KHI LƯU THÀNH",)]


@pytest.mark.parametrize("answer", ["save", "cancel"])
def test_closing_a_new_database(qtbot, monkeypatch, user, tmp_path, answer):
    w = AxessMainWindow()
    qtbot.addWidget(w)
    monkeypatch.setattr(w, "_is_interactive", lambda: True)
    role = QMessageBox.ButtonRole.AcceptRole if answer == "save" else QMessageBox.ButtonRole.RejectRole
    monkeypatch.setattr(QMessageBox, "exec", lambda box: next(b for b in box.buttons() if box.buttonRole(b) == role).click())
    user.save_as = tmp_path / "luu.hdb"
    pick(w, "KhachHang")
    w.ds_table.item(0, 1).setText("Trần Văn Đạt")
    assert w.close() == (answer == "save")
    if answer == "save":
        assert query(user.save_as, "select TenKH from KhachHang where MaKH = 1") == [("Trần Văn Đạt",)]
    else:
        w.ds_table.item(0, 1).setText("Vẫn sửa được")
        assert w.db.execute_sql("select TenKH from KhachHang where MaKH = 1")[1] == [["Vẫn sửa được"]]
        w.set_dirty(False)


def test_a_file_that_cannot_be_shown_leaves_the_window_as_it_was(win, user, tmp_path, monkeypatch):
    good = make(tmp_path / "luong.sqlite", "create table Luong(id integer primary key, ten text); insert into Luong values(1,'An')")
    other = make(tmp_path / "kho.sqlite", KH)
    win.open_document_path(good)
    real = AxessDatabase.list_saved
    broken = lambda db, kind: real(db, kind) if "Luong" in db.list_tables() else 1 / 0  # noqa: E731
    monkeypatch.setattr(AxessDatabase, "list_saved", broken)
    win.open_document_path(other)
    assert len(user.told) == 1
    assert win._current_path == good and grid(win.ds_table) == [["1", "An"]]
    win.ds_table.item(0, 1).setText("Bình")
    win.save_document()
    assert query(good, "select ten from Luong") == [("Bình",)]


def test_every_change_asks_before_it_is_lost(win, user, tmp_path):
    path = tmp_path / "hang.csv"
    path.write_text("Ten,SL\nBút,3\n", encoding="utf-8")
    user.open_as = path
    win._on_command("ax.import_xlsx")
    assert win._dirty
    win.set_dirty(False)
    win.sql_edit.setPlainText("INSERT INTO KhachHang(TenKH) VALUES ('Mới')")
    win._exec_sql_box()
    assert win._dirty
    win.set_dirty(False)
    win.db.save_query("q", "select 1")  # whichever way: seen at the latest when the window closes
    win._notice_changes()
    assert win._dirty
    win.set_dirty(False)
    win.sql_edit.setPlainText("SELECT * FROM KhachHang")
    win._exec_sql_box()
    win._on_command("ax.form")
    assert not win._dirty, "looking is not changing"


def test_autorecover_copy_does_not_touch_the_file(win, tmp_path):
    path = make(tmp_path / "cty.sqlite", KH)
    before = path.read_bytes()
    win.open_document_path(path)
    win.db.execute_sql("update KH set Ten = 'chưa lưu' where ID = 2")
    copy = win.perform_autorecover_snapshot()
    assert query(copy, "select Ten from KH where ID = 2") == [("chưa lưu",)]
    assert path.read_bytes() == before and win._dirty and win._current_path == path
    win.on_load_file(copy)
    win._recovery.clear()
    assert not copy.exists(), "nothing keeps the copy open"
    assert grid(win.ds_table)[1] == ["2", "chưa lưu"]


def test_two_people_with_the_same_file(win, user, tmp_path):
    path = make(tmp_path / "chung.sqlite", KH)
    win.open_document_path(path)
    make(path, "insert into KH values(3,'người khác')")
    win.ds_table.item(0, 1).setText("của tôi")
    user.yes = False
    assert not win.save_document()
    assert "người" in user.told[0] and win._dirty
    assert query(path, "select count(*) from KH") == [(3,)]
    user.yes = True
    assert win.save_document()
    assert query(path, "select Ten from KH") == [("của tôi",), ("Hai",)]
    make(path, "insert into KH values(4,'mới hơn')")
    win._on_command("ax.refresh")
    assert grid(win.ds_table)[-1] == ["4", "mới hơn"] and not win._dirty


def test_files_other_programs_use_or_left_behind(win, user, tmp_path):
    path = tmp_path / "wal.db"
    con = sqlite3.connect(path)
    con.execute("pragma journal_mode = wal")
    con.executescript(KH)
    con.commit()
    win.open_document_path(path)  # the rows are still in the log next to the file
    assert len(grid(win.ds_table)) == 2
    win.ds_table.item(0, 1).setText("x")
    assert not win.save_document()
    assert "chương trình khác" in user.told[-1]
    con.close()
    before = sorted(p.name for p in tmp_path.iterdir())
    win.set_dirty(False)
    win.open_document_path(path)
    assert sorted(p.name for p in tmp_path.iterdir()) == before == ["wal.db"]
    locked = make(tmp_path / "khoa.db", KH)
    con = sqlite3.connect(locked)
    con.execute("begin exclusive")
    user.told.clear()
    win.open_document_path(locked)
    con.close()
    assert "chương trình khác" in user.told[0] and win._current_path == path


def test_a_file_after_a_crash_of_its_program_is_read_but_not_repaired(win, tmp_path):
    path = tmp_path / "wal.db"
    code = f"import sqlite3,os; c=sqlite3.connect(r'{path}'); c.execute('pragma journal_mode=wal'); c.executescript('''{KH}'''); c.commit(); os._exit(0)"
    subprocess.run([sys.executable, "-X", "utf8", "-c", code], check=True)
    (tmp_path / "wal.db-shm").unlink()
    before = {p.name: p.read_bytes() for p in tmp_path.iterdir()}
    assert "wal.db-wal" in before
    win.open_document_path(path)
    assert len(grid(win.ds_table)) == 2
    assert {p.name: p.read_bytes() for p in tmp_path.iterdir()} == before
    win.ds_table.item(0, 1).setText("lưu")
    win.save_document()
    assert query(path, "select Ten from KH") == [("lưu",), ("Hai",)]


@pytest.mark.parametrize("name,content,words", [
    ("Kho.accdb", b"\x00\x01\x00\x00Standard ACE DB\x00" + b"\x00" * 4000, "Microsoft Access"),
    ("hong.db", b"not a database at all, just text. " * 100, "hỏng"),
])  # fmt: skip
def test_files_that_cannot_be_read_say_so(win, user, tmp_path, name, content, words):
    path = tmp_path / name
    path.write_bytes(content)
    win.open_document_path(path)
    assert words in user.told[0]
    assert win._current_path is None and "KhachHang" in win.db.list_tables()
    assert path.read_bytes() == content


def test_an_empty_file_stays_empty(win, tmp_path):
    path = tmp_path / "trong.db"
    path.write_bytes(b"")
    win.open_document_path(path)
    assert win.db.list_tables() == [] and win.ds_table.rowCount() == 0
    assert path.read_bytes() == b""


def test_a_read_only_file_opens(win, user, tmp_path):
    path = make(tmp_path / "doc.sqlite", KH)
    path.chmod(0o444)
    try:
        win.open_document_path(path)
        assert len(grid(win.ds_table)) == 2
        win.ds_table.item(0, 1).setText("x")
        assert not win.save_document()
        assert len(user.told) == 1
    finally:
        path.chmod(0o666)


def test_large_tables_stay_usable(win, tmp_path, monkeypatch):
    monkeypatch.setattr(edata_app, "_GRID_ROWS", 50)
    path = make(tmp_path / "lon.db", "create table T(ID integer primary key, N integer)")
    with closing(sqlite3.connect(path)) as con:
        con.executemany("insert into T(N) values(?)", [(i,) for i in range(300)])
        con.commit()
    win.open_document_path(path)
    assert win.ds_table.rowCount() == 50 and "300" in win.ds_title.text() and win._more_rows_btn.isVisibleTo(win)
    win.ds_filter_in.setText("299")
    assert grid(win.ds_table)[-1] == ["300", "299"] and win._more_rows_btn.isHidden()
    win.ds_filter_in.clear()
    win._more_rows_btn.click()
    assert win.ds_table.rowCount() == 300


# ── Numbers and empty values ──


@pytest.mark.parametrize("text,lang,want", [
    ("12,5", "vi", 12.5), ("12.5", "vi", 12.5), ("1.250", "vi", 1250), ("1.250", "en", 1.25), ("12,500", "vi", 12500),
    ("1.234,56", "en", 1234.56), ("1,234.56", "vi", 1234.56), ("12.500.000", "en", 12500000), ("12,500,000", "vi", 12500000),
    ("0.125", "vi", 0.125), ("-3,75", "vi", -3.75), ("1 250 000", "vi", 1250000), ("1,2,3", "vi", None), ("abc", "vi", None),
    ("1.23.456", "vi", None), ("nan", "en", None), ("", "vi", None),
])  # fmt: skip
def test_numbers_as_people_write_them(text, lang, want):
    assert parse_number(text, lang=lang) == want


def test_the_grid_shows_what_was_stored(win, user, tmp_path):
    win.open_document_path(make(tmp_path / "g.db", "create table T(ID integer primary key, Gia real, SL integer); insert into T values(1,1,1),(2,1.125,1)"))
    cell = win.ds_table.item(0, 1)
    for typed, stored, shown in (("12,5", 12.5, "12.5"), ("1.234,56", 1234.56, "1234.56"), ("12.500.000", 12500000, "12,500,000")):
        cell.setText(typed)
        assert win.db.fetch_row("T", 1)["Gia"] == stored and cell.text() == shown
    win.ds_table.item(1, 1).setText("1.126")  # changed in the way the grid writes it
    assert win.db.fetch_row("T", 2)["Gia"] == 1.126
    assert not user.told
    win.ds_table.item(0, 2).setText("2,5")
    win.ds_table.item(0, 2).setText("nhiều")
    assert len(user.told) == 2 and win.db.fetch_row("T", 1)["SL"] == 1 and win.ds_table.item(0, 2).text() == "1"
    win.ds_table.item(0, 2).setText("")
    assert win.db.fetch_row("T", 1)["SL"] is None


@pytest.mark.parametrize("text,types,first", [
    ('Ten,Gia\nBút,"12,5"\nVở,"3,750"\n', ["TEXT", "REAL"], ["Bút", 12.5]),
    ("Ten;Gia;SL\nBút;1.250,5;3\nVở;12,5;4\n", ["TEXT", "REAL", "INTEGER"], ["Bút", 1250.5, 3]),
    ("Ten\tTK\nA\t97043612345678901234\n", ["TEXT", "TEXT"], ["A", "97043612345678901234"]),
    ("SĐT,Khác\n0909111222,84 909 111 222\n", ["TEXT", "TEXT"], ["0909111222", "84 909 111 222"]),
])  # fmt: skip
def test_csv_numbers(tmp_path, text, types, first):
    path = tmp_path / "a.csv"
    db = AxessDatabase()
    for encoding in ("utf-8-sig", "utf-16"):
        path.write_text(text, encoding=encoding)
        db.import_xlsx_or_csv(path, "T")
        assert [c["type"] for c in db.table_columns("T")[1:]] == types
        assert db.execute_sql("select * from T")[1][0][1:] == first
    db.close()


def test_a_form_only_writes_what_was_changed(win, user, tmp_path):
    path = make(
        tmp_path / "f.db",
        "create table Cha(ID integer primary key, Ten text);"
        "create table H(ID integer primary key, Ten text, SL integer, Anh blob, MaCha integer references Cha(ID));"
        "insert into H values(1,'Bút',NULL,x'89504E47',NULL),(2,'Vở',5,NULL,NULL)",
    )
    win.open_document_path(path)
    pick(win, "H")
    win._on_command("ax.form")
    win._save_form_btn.click()
    assert not win._dirty
    win._form_inputs["Ten"].setText("Bút chì")
    win._next_form_btn.click()  # as in Access, going to another record keeps what was typed
    win._form_inputs["SL"].setText("")
    win.save_document()
    assert query(path, "select * from H") == [(1, "Bút chì", None, b"\x89PNG", None), (2, "Vở", None, None, None)]
    win._form_inputs["SL"].setText("năm")
    win._prev_form_btn.click()
    assert win._form_idx == 1 and "SL" in user.told[0]
    win._form_inputs["SL"].setText("")


def test_the_form_follows_the_table_in_the_list(win, tmp_path):
    path = make(tmp_path / "f.db", "create table A(ID integer primary key, Ten text); create table B(ID integer primary key, Ten text); insert into A values(1,'a'); insert into B values(1,'b')")
    win.open_document_path(path)
    win._on_command("ax.form")
    win._form_inputs["Ten"].setText("a2")
    pick(win, "B")
    assert win._form_inputs["Ten"].text() == "b"
    win._form_inputs["Ten"].setText("b2")
    win.save_document()
    assert query(path, "select Ten from A union all select Ten from B") == [("a2",), ("b2",)]


def test_new_row_gets_defaults_and_keeps_the_dialog_after_a_mistake(win, user, tmp_path, monkeypatch):
    win.open_document_path(make(tmp_path / "n.db", "create table T(ID integer primary key, Ten text, SL integer not null default 7, Gia real)"))

    def fill(dlg):
        ten, _, gia = dlg.findChildren(QLineEdit)
        ten.setText("Mới")
        gia.setText("x")
        ok = next(b for b in dlg.findChildren(edata_app.QPushButton))
        ok.click()
        assert user.told and dlg.result() == 0
        gia.setText("1,5")
        ok.click()
        return dlg.result()

    monkeypatch.setattr(QDialog, "exec", fill)
    win._add_row_dialog()
    assert win.db.execute_sql("select * from T")[1] == [[1, "Mới", 7, 1.5]]


# ── Import and names ──


def test_import_never_wipes_a_table_unasked(win, user, tmp_path):
    path = tmp_path / "KH.csv"
    path.write_text("ID,Ten\n3,Ba\n", encoding="utf-8")
    win.open_document_path(make(tmp_path / "a.db", KH))
    user.open_as = path
    win._on_command("ax.import_xlsx")
    assert win._cur_table == "KH_2" and win.db.execute_sql("select count(*) from KH")[1] == [[2]]
    user.item = 1
    win._on_command("ax.import_xlsx")
    assert win.db.execute_sql("select Ten from KH")[1] == [["Một"], ["Hai"], ["Ba"]]
    win._on_command("ax.import_xlsx")  # the same numbers again
    assert "NHẬP" in user.told[-1] and win.db.execute_sql("select count(*) from KH")[1] == [[3]]
    path.write_text("Ten,Tuổi\nBốn,4\n", encoding="utf-8")
    win._on_command("ax.import_xlsx")
    assert "Tuổi" in user.told[-1]
    user.item = 2
    win._on_command("ax.import_xlsx")
    assert win.db.execute_sql("select * from KH")[1] == [[1, "Bốn", 4]]


def test_a_failed_import_changes_nothing(tmp_path):
    db = AxessDatabase()
    path = tmp_path / "KhachHang.csv"
    path.write_text("a\n1\n", encoding="utf-8")
    with pytest.raises(ValueError, match="DonHang"):
        db.import_xlsx_or_csv(path, "KhachHang")  # the orders would lose their customers
    assert db.execute_sql("select (select count(*) from KhachHang), (select count(*) from DonHang)")[1] == [[2, 2]]
    db.close()


def test_vietnamese_names(win, user, tmp_path):
    path = tmp_path / "Khách hàng.csv"
    path.write_text('Họ tên,Đơn giá,Họ tên,a"b\nAn,5,x,y\n', encoding="utf-8")
    user.open_as = path
    win._on_command("ax.import_xlsx")
    assert win._cur_table == "Khách hàng"
    assert [c["name"] for c in win.db.table_columns("Khách hàng")] == ["_rowid_id", "Họ tên", "Đơn giá", "Họ tên_1", 'a"b']
    win.ds_table.item(0, 1).setText("Bình")
    assert win.db.execute_sql('select "Họ tên" from "Khách hàng"')[1] == [["Bình"]]
    win.db.create_table("Nhân viên", [("Mã-số", "INTEGER PRIMARY KEY"), ("Họ tên", "TEXT")])
    win.db.rename_column("Nhân viên", "Họ tên", "Tên")
    win._refresh_objects()
    pick(win, "Nhân viên")
    for command in ("ax.design", "ax.form", "ax.relations", "ax.datasheet"):
        win._on_command(command)
    assert not user.told


def test_a_table_without_row_numbers_is_shown_but_not_edited(win, user, tmp_path):
    win.open_document_path(make(tmp_path / "w.db", "create table T(Ma text primary key, Ten text) without rowid; insert into T values('a','b')"))
    assert grid(win.ds_table) == [["a", "b"]]
    assert not win.ds_table.item(0, 1).flags() & Qt.ItemFlag.ItemIsEditable
    win._on_command("ax.form")
    assert win._form_inputs["Ten"].isReadOnly() and not user.told


# ── Relationships ──

CON = """CREATE TABLE Con(ID integer primary key, MaCha integer, Email text unique, -- ghi chú (một)
  Tuoi integer check(Tuoi>0), Luong real generated always as (Tuoi*2) virtual)"""


def test_a_relationship_only_adds_itself(tmp_path):
    path = make(tmp_path / "r.db", f"""create table Cha(ID integer primary key, Ma text, Ten text); insert into Cha values(1,'K','An');
        {CON}; create index ix on Con(Tuoi); create trigger tr after insert on Con begin update Cha set Ten='t'; end;
        create view v as select * from Con; insert into Con(MaCha,Email,Tuoi) values(1,'a@x',5)""")  # fmt: skip
    db = AxessDatabase(load_from=path)
    db.add_foreign_key("Con", "MaCha", "Cha", "ID")
    db.save_to_path(path)
    assert {n for (n,) in query(path, "select name from sqlite_master where sql is not null")} == {"Cha", "Con", "ix", "tr", "v"}
    for wrong in ("(1,'a@x',5)", "(1,'b@x',-5)", "(9,'c@x',5)"):
        with pytest.raises(sqlite3.IntegrityError):
            db.execute_sql(f"insert into Con(MaCha,Email,Tuoi) values{wrong}")
    assert db.execute_sql("select Luong from v")[1] == [[10.0]]
    with pytest.raises(ValueError, match="khóa chính"):
        db.add_foreign_key("Con", "Email", "Cha", "Ma")
    assert db.drop_foreign_key("Con", "MaCha", "Cha", "ID")
    db.execute_sql("insert into Con(MaCha,Email,Tuoi) values(9,'c@x',5)")
    with pytest.raises(sqlite3.IntegrityError):
        db.execute_sql("insert into Con(MaCha,Email,Tuoi) values(9,'c@x',5)")
    db.close()


@pytest.mark.parametrize("rule", [
    "a integer constraint fk references P on delete set null on update no action deferrable initially deferred not null, b",
    'a integer not null, b, constraint "x" foreign key(a) references P(id) on delete cascade',
    "a integer not null, b, foreign key(a) references P(id), check(b <> ')'), foreign key (b) references P(id)",
])  # fmt: skip
def test_a_relationship_written_elsewhere_can_be_dropped(rule):
    db = AxessDatabase(seed=False)
    db.conn.executescript(f"create table P(id integer primary key); create table C({rule})")
    others = [r for r in db.list_relationships() if r["from_col"] != "a"]
    assert db.drop_foreign_key("C", "a", "P", "id")
    assert db.list_relationships() == others
    with pytest.raises(sqlite3.IntegrityError, match="NOT NULL"):
        db.execute_sql("insert into C values(null, null)")
    db.close()


def test_deleting_a_customer_with_orders_asks(win, user):
    pick(win, "KhachHang")
    win.ds_table.setCurrentCell(0, 0)
    user.yes = False
    win._delete_selected_ds_row()
    assert "1 dòng liên kết" in user.told[0] and win.ds_table.rowCount() == 2
    user.yes = True
    win._delete_selected_ds_row()
    assert win.db.execute_sql("select count(*) from DonHang")[1] == [[1]]


# ── What is shown, printed and exported ──


def test_rows_keep_the_order_of_the_query(win):
    win.run_sql_with_params("with t(n) as (values(9000),(10000),(2000),(11000)) select n from t")
    assert [r[0] for r in grid(win.sql_result)] == ["9000", "10,000", "2000", "11,000"]
    win._sort_sql_result(0)
    assert [r[0] for r in grid(win.sql_result)] == ["2000", "9000", "10,000", "11,000"]
    win._sort_sql_result(0)
    assert [r[0] for r in grid(win.sql_result)] == ["11,000", "10,000", "9000", "2000"]
    win.run_sql_with_params("with t(n) as (values(9000),(10000),(2000)) select n from t order by n")
    assert [r[0] for r in grid(win.sql_result)] == ["2000", "9000", "10,000"]


def test_paper_shows_what_is_on_screen(win, user, monkeypatch, tmp_path):
    printed = []
    monkeypatch.setattr(QTextDocument, "print_", lambda doc, printer: printed.append(doc.toPlainText()))
    win.db.save_report("AAA", "SELECT * FROM KhachHang", "DANH SÁCH KHÁCH")
    win._refresh_objects()
    win._open_saved_report(win.obj_reports.findItems("BaoCaoDonHang", Qt.MatchFlag.MatchExactly)[0])
    win.on_export_pdf(tmp_path / "a.pdf")
    assert "BÁO CÁO ĐƠN HÀNG" in printed[-1] and "BÁO CÁO ĐƠN HÀNG" in win.report_view.toPlainText()
    win._on_command("ax.datasheet")
    pick(win, "KhachHang")
    win.on_export_pdf(tmp_path / "a.pdf")
    assert "KhachHang" in printed[-1] and "Công ty HMS" in printed[-1] and win.work_stack.currentIndex() == 0
    win._on_command("ax.sql")
    win.run_sql_with_params("select 'chỉ dòng này' as X")
    win.on_export_pdf(tmp_path / "a.pdf")
    assert "chỉ dòng này" in printed[-1]
    win.db.save_report("AAA", "SELECT * FROM KhongCo", "HỎNG")
    win._on_command("ax.report")
    assert "KhongCo" in user.told[0]


def test_filter_and_totals_agree_with_the_grid(win):
    pick(win, "DonHang")
    win._on_toggled("ax.totals", True)
    win.apply_selection_filter("TongTien", 12500000.0)
    assert [r[3] for r in grid(win.ds_table)] == ["12,500,000", "12,500,000"]
    pick(win, "KhachHang")
    assert win.ds_table.rowCount() == 3


def test_failed_exports_say_so_and_keep_the_old_file(win, user, tmp_path, monkeypatch):
    out = tmp_path / "a.xlsx"
    out.write_bytes(b"cu")
    out.chmod(0o444)
    user.save_as = out
    try:
        win._on_command("ax.export_xlsx")
    finally:
        out.chmod(0o666)
    assert "XUẤT" in user.told[0] and out.read_bytes() == b"cu"
    win.db.create_table("Anh/2024", [("ID", "INTEGER PRIMARY KEY"), ("Anh", "BLOB")])
    win.db.execute_sql("insert into \"Anh/2024\" values(1, x'00')")
    win._cur_table = "Anh/2024"
    win._on_command("ax.export_xlsx")
    assert openpyxl.load_workbook(out).active["B2"].value == "[1 byte]"


def test_the_sql_backup_can_be_restored(win, user, tmp_path):
    path = make(tmp_path / "n.hdb", KH + "; create table vattu(a); insert into vattu values('Xi măng'); create table KhachHang(x)")
    win.open_document_path(path)
    win.db.save_query("CủaTôi", "select 1")
    user.save_as = user.open_as = tmp_path / "dump.sql"
    win._on_command("ax.export_sql")
    win._handle_new_template("blank")
    win._on_command("ax.import_sql")
    assert not user.told and win._dirty
    assert win.db.list_tables() == ["KH", "KhachHang", "vattu"]
    assert [q["name"] for q in win.db.list_saved("queries")] == ["CủaTôi"]
    # Into a database that has one of the tables: nothing at all
    win._on_command("ax.import_sql")
    assert "KH" in user.told[0]
    assert win.db.execute_sql("select count(*) from vattu")[1] == [[1]] and not win.db.conn.in_transaction


def test_a_backup_with_linked_tables_can_be_restored(tmp_path):
    db = AxessDatabase()
    db.export_sql_dump(tmp_path / "d.sql")  # DonHang comes before the KhachHang it refers to
    new = AxessDatabase(seed=False)
    new.import_sql_script(tmp_path / "d.sql")
    assert new.list_tables() == ["DonHang", "KhachHang"] and len(new.list_saved("reports")) == 1
    db.close()
    new.close()


def test_a_database_cannot_write_other_files(win, user, tmp_path):
    out = tmp_path / "ngoai.bat"
    win.db.save_report("AAA", f"VACUUM INTO '{out}'", "x")
    win._on_command("ax.report")
    assert user.told
    for sql in (f"ATTACH DATABASE '{out}' AS x", f"VACUUM INTO '{out}'"):
        with pytest.raises(sqlite3.DatabaseError):
            win.db.execute_sql(sql)
    win.db.save_report("AAA", "DELETE FROM DonHang", "x")
    win._on_command("ax.report")
    assert win.db.execute_sql("select count(*) from DonHang")[1] == [[2]]
    assert not out.exists()
    assert win.db.compact_and_repair() == "ok"
