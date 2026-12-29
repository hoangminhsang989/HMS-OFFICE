"""Access's query wizards and rules for what may be typed into a table, each behind one button."""

from __future__ import annotations

from collections.abc import Callable
import sqlite3

from PySide6.QtWidgets import QMessageBox

from hms_office.axess.db_engine import safe_ident
from hms_office.common.forms import Field, ask_form
from hms_office.common.i18n import tr
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef

T3 = tuple[str, str, str]


def _group(lang: str, title: T3, *commands: tuple[str, T3, str, bool]) -> RibbonGroupDef:
    return RibbonGroupDef(
        tr(*title, lang=lang),
        tuple(RibbonCommandDef(f"ax.{key}", tr(*label, lang=lang), icon, large=large) for key, label, icon, large in commands),
    )


def wizard_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Tìm trùng & Đối chiếu", "Duplicates & Unmatched", "중복 및 불일치"),
        ("duplicates", ("Tìm dòng trùng", "Find Duplicates", "중복 찾기"), "find_duplicates", True),
        ("unmatched", ("Dòng thiếu đối chiếu", "Find Unmatched", "불일치 찾기"), "find_unmatched", True),
        ("dedupe", ("Xóa dòng trùng…", "Remove Duplicates…", "중복 제거…"), "delete", False),
    )


def rules_group(lang: str) -> RibbonGroupDef:
    return _group(
        lang,
        ("Quy tắc nhập", "Field Validation", "필드 유효성 검사"),
        ("rule", ("Quy tắc cho cột…", "Validation Rule…", "유효성 규칙…"), "design_check", True),
        ("unique", ("Cấm trùng…", "No Duplicates…", "중복 금지…"), "lock", False),
        ("check_rows", ("Soát dữ liệu cũ", "Check Old Rows", "기존 데이터 검사"), "verify", False),
    )


class AxessExtras:
    """Mixed into the window of HMS-EDATA."""

    def _extra_actions(self) -> dict[str, Callable[[], object]]:
        return {
            "ax.duplicates": self._duplicates_form,
            "ax.unmatched": self._unmatched_form,
            "ax.dedupe": self._dedupe_form,
            "ax.rule": self._rule_form,
            "ax.unique": self._unique_form,
            "ax.check_rows": self._check_rows,
        }

    def _t(self, vi: str, en: str, ko: str) -> str:
        return tr(vi, en, ko, lang=self._lang)

    def _say(self, vi: str, en: str, ko: str) -> None:
        QMessageBox.information(self, "HMS-EDATA", self._t(vi, en, ko))

    def _columns(self, table: str) -> list[str]:
        return [str(c["name"]) for c in self.db.table_columns(table)]

    def _table_form(self, title: T3, *fields: Field, note: T3 | None = None) -> dict[str, object] | None:
        if not self._cur_table:
            self._say("Hãy mở một bảng trước.", "Open a table first.", "먼저 테이블을 여세요.")
            return None
        return ask_form(self, self._t(*title), fields, lang=self._lang, note=self._t(*note) if note else "")

    def _key_fields(self) -> list[Field]:
        names = self._columns(self._cur_table) if self._cur_table else []
        shown = [(n, n) for n in names]
        none = [("", self._t("(không)", "(none)", "(없음)"))]
        first = names[1] if len(names) > 1 else (names or [""])[0]
        return [
            Field("a", self._t("Trùng ở cột:", "Same value in:", "같은 값 열:"), first, options=shown),
            Field("b", self._t("và cột:", "and in:", "그리고 열:"), "", options=none + shown),
            Field("c", self._t("và cột:", "and in:", "그리고 열:"), "", options=none + shown),
        ]

    @staticmethod
    def _keys(got: dict[str, object]) -> list[str]:
        return list(dict.fromkeys(str(got[k]) for k in "abc" if got[k]))

    def _duplicates_form(self) -> None:
        got = self._table_form(("Tìm dòng trùng", "Find Duplicates", "중복 찾기"), *self._key_fields())
        if not got:
            return
        _names, rows = self.run_find_duplicates(self._cur_table, self._keys(got))
        n = len(rows)
        self.status_left.setText(self._t(f"{n} giá trị bị trùng trong bảng {self._cur_table}", f"{n} value(s) occur more than once in {self._cur_table}", f"{self._cur_table}: 중복 값 {n}개"))
        if not n:
            self._say("Không có dòng nào trùng.", "There are no duplicates.", "중복된 행이 없습니다.")

    def _unmatched_form(self) -> None:
        columns = [((t, c), f"{t}  →  {c}") for t in self.db.list_tables() for c in self._columns(t)]
        if len(self.db.list_tables()) < 2:
            self._say("Cần ít nhất hai bảng để đối chiếu.", "Two tables are needed.", "테이블이 두 개 이상 필요합니다.")
            return
        links = self.db.list_relationships()  # which parents have no children is what people look for most
        link = next((k for k in links if k["to_table"] == self._cur_table), None) or next((k for k in links if k["from_table"] == self._cur_table), None)
        if link:
            left, right = (link["to_table"], link["to_col"]), (link["from_table"], link["from_col"])
        else:
            left = next((c for c, _s in columns if c[0] == self._cur_table), columns[0][0])
            right = next(c for c, _s in columns if c[0] != left[0])
        got = self._table_form(
            ("Tìm dòng thiếu đối chiếu", "Find Unmatched", "불일치 찾기"),
            Field("left", self._t("Liệt kê dòng của (bảng → cột):", "Show rows of (table → column):", "표시할 행 (테이블 → 열):"), left, options=columns),
            Field("right", self._t("không có trong (bảng → cột):", "that are missing in (table → column):", "없는 곳 (테이블 → 열):"), right, options=columns),
            note=("Ví dụ: khách hàng chưa có đơn hàng nào.", "For example: customers without any order.", "예: 주문이 없는 고객."),
        )
        if not got:
            return
        (lt, lc), (rt, rc) = got["left"], got["right"]
        _names, rows = self.run_find_unmatched(lt, lc, rt, rc)
        self.status_left.setText(self._t(f"{len(rows)} dòng của {lt} không có trong {rt}", f"{len(rows)} row(s) of {lt} are missing in {rt}", f"{rt}에 없는 {lt} 행 {len(rows)}개"))

    def _dedupe_form(self) -> None:
        got = self._table_form(
            ("Xóa dòng trùng", "Remove Duplicates", "중복 제거"),
            *self._key_fields(),
            note=("Giữ lại dòng đầu tiên của mỗi giá trị. Số dòng sẽ xóa được hỏi lại trước khi làm.", "The first row of each value stays. You will be asked before rows are deleted.", "각 값의 첫 행은 유지됩니다. 삭제 전에 다시 확인합니다."),
        )
        if not got:
            return
        table, keys = self._cur_table, self._keys(got)
        extra = self.db.detect_duplicate_rows_and_deduplicate(table, keys, dry_run=True)["excess_rows"]
        if not extra:
            self._say("Không có dòng nào trùng.", "There are no duplicates.", "중복된 행이 없습니다.")
            return
        question = self._t(
            f"Xóa hẳn {extra} dòng trùng khỏi bảng {table}? Không hoàn tác được.",
            f"Delete {extra} duplicate row(s) from {table} for good? This cannot be undone.",
            f"{table}에서 중복 행 {extra}개를 삭제할까요? 취소할 수 없습니다.",
        )
        if QMessageBox.question(self, "HMS-EDATA", question) != QMessageBox.StandardButton.Yes:
            return
        try:
            self.detect_duplicate_rows_and_deduplicate(table, keys, dry_run=False)
        except sqlite3.IntegrityError:
            self.db.conn.commit()  # the refused command changed nothing; what was typed before stays
            self._say(
                "Chưa xóa dòng nào: có dòng trùng đang được bảng khác dùng đến.",
                "Nothing was deleted: another table refers to one of the duplicate rows.",
                "삭제되지 않았습니다: 다른 테이블이 중복 행을 참조하고 있습니다.",
            )
            return
        except sqlite3.Error as exc:
            self.db.conn.commit()  # the refused command changed nothing; what was typed before stays
            self._say(f"Chưa xóa dòng nào: {exc}", f"Nothing was deleted: {exc}", f"삭제되지 않았습니다: {exc}")
            return
        self._load_table_datasheet(table)
        self.status_left.setText(self._t(f"Đã xóa {extra} dòng trùng", f"{extra} duplicate row(s) deleted", f"중복 행 {extra}개 삭제됨"))

    def _rule_form(self) -> None:
        names = self._columns(self._cur_table) if self._cur_table else []
        rules = {r["column"]: r for r in self.db.list_validation_rules(self._cur_table)} if self._cur_table else {}
        got = self._table_form(
            ("Quy tắc cho cột", "Validation Rule", "유효성 규칙"),
            Field("column", self._t("Cột:", "Column:", "열:"), names[1] if len(names) > 1 else (names or [""])[0], options=[(n, n + (f"   [{rules[n]['rule_expr']}]" if n in rules else "")) for n in names]),
            Field(
                "kind",
                self._t("Giá trị phải:", "The value must be:", "값 조건:"),
                ">=",
                options=(
                    (">=", self._t("Từ … trở lên", "At least …", "… 이상")),
                    ("<=", self._t("Không quá …", "At most …", "… 이하")),
                    ("between", self._t("Trong khoảng … ; …", "Between … ; …", "… ; … 사이")),
                    ("in", self._t("Là một trong … ; … ; …", "One of … ; … ; …", "… ; … ; … 중 하나")),
                    ("like", self._t("Có chứa …", "Contain …", "… 포함")),
                    ("", self._t("(bỏ quy tắc của cột này)", "(remove the rule)", "(규칙 제거)")),
                ),
            ),
            Field("value", self._t("Giá trị …:", "Value …:", "값 …:"), "0"),
            Field("message", self._t("Lời báo khi nhập sai:", "Message when it is wrong:", "오류 메시지:")),
        )
        if not got:
            return
        column = str(got["column"])
        if not got["kind"]:
            self.db.remove_validation_rule(self._cur_table, column)
            self.set_dirty(True)
            self.status_left.setText(self._t(f"Đã bỏ quy tắc của cột {column}", f"The rule of {column} was removed", f"{column} 규칙 제거됨"))
            return
        rule = rule_text(str(got["kind"]), str(got["value"]))
        if not rule:
            self._say("Hãy nhập giá trị cho quy tắc.", "Enter the value of the rule.", "규칙 값을 입력하세요.")
            return
        words = dict((k, t) for k, t in ((">=", "≥"), ("<=", "≤"), ("between", self._t("trong khoảng", "between", "사이")), ("in", self._t("một trong", "one of", "중 하나")), ("like", self._t("có chứa", "contain", "포함"))))
        message = str(got["message"]) or self._t(f"Cột {column} phải {words[str(got['kind'])]} {got['value']}", f"{column} must be {words[str(got['kind'])]} {got['value']}", f"{column}: {words[str(got['kind'])]} {got['value']}")
        try:
            self.set_validation_rule(self._cur_table, column, rule, message)
        except (ValueError, sqlite3.Error) as exc:
            self._say(f"Chưa đặt được quy tắc: {exc}", f"The rule was not set: {exc}", f"규칙을 설정하지 못했습니다: {exc}")
            return
        self.status_left.setText(message)
        self._check_rows(quiet=True)

    def _unique_form(self) -> None:
        names = self._columns(self._cur_table) if self._cur_table else []
        got = self._table_form(
            ("Cấm trùng", "No Duplicates", "중복 금지"),
            Field("column", self._t("Mỗi dòng phải có giá trị riêng ở cột:", "Every row needs its own value in:", "행마다 값이 달라야 하는 열:"), names[1] if len(names) > 1 else (names or [""])[0], options=[(n, n) for n in names]),
        )
        if not got:
            return
        table, column = self._cur_table, str(got["column"])
        try:
            self.db.create_index(table, column, unique=True)
            name = f"idx_{table}_{column}"
            plain = [r["name"] for r in self.db.conn.execute(f"PRAGMA index_list({safe_ident(table)})") if r["name"] == name and not r["unique"]]
            if plain:  # an index that only made searching faster was in its place
                self.db.conn.execute(f"CREATE UNIQUE INDEX {safe_ident(name + '_u')} ON {safe_ident(table)} ({safe_ident(column)})")
                self.db.conn.commit()
        except sqlite3.Error:
            self.db.conn.commit()  # the refused command changed nothing; what was typed before stays
            self._say(
                f"Cột {column} đang có giá trị trùng. Hãy dùng Tìm dòng trùng để sửa trước.",
                f"{column} already has duplicates. Use Find Duplicates to correct them first.",
                f"{column} 열에 이미 중복 값이 있습니다. 중복 찾기로 먼저 수정하세요.",
            )
            return
        self.set_dirty(True)
        self.status_left.setText(self._t(f"Từ nay cột {column} không nhận giá trị trùng", f"{column} no longer takes duplicates", f"{column} 열은 이제 중복 값을 허용하지 않습니다"))

    def _check_rows(self, *, quiet: bool = False) -> None:
        if not self._cur_table:
            self._say("Hãy mở một bảng trước.", "Open a table first.", "먼저 테이블을 여세요.")
            return
        if not quiet and not self.db.list_validation_rules(self._cur_table):
            self._say("Bảng này chưa có quy tắc nào.", "This table has no rules yet.", "이 테이블에는 규칙이 없습니다.")
            return
        wrong = self.db.validate_table_rows(self._cur_table)
        if wrong:
            lines = "\n".join(f"• {w['error_message']}: {w['value']} (rowid {w['rowid']})" for w in wrong[:12])
            more = f"\n… +{len(wrong) - 12}" if len(wrong) > 12 else ""
            self._say(f"{len(wrong)} dòng có sẵn chưa đúng quy tắc:\n\n{lines}{more}", f"{len(wrong)} row(s) already there break a rule:\n\n{lines}{more}", f"기존 행 {len(wrong)}개가 규칙에 맞지 않습니다:\n\n{lines}{more}")
        elif not quiet:
            self._say("Mọi dòng đều đúng quy tắc.", "All rows follow the rules.", "모든 행이 규칙에 맞습니다.")


def rule_text(kind: str, value: str) -> str:
    """The SQL condition for what the user entered; "" when a value is missing."""

    def quoted(text: str) -> str:
        text = text.strip()
        number = text.replace(",", ".")
        try:
            float(number)
        except ValueError:
            return "'" + text.replace("'", "''") + "'"
        return number

    parts = [p for p in value.split(";") if p.strip()]
    if not parts or (kind == "between" and len(parts) != 2):
        return ""
    if kind == "between":
        return f"BETWEEN {quoted(parts[0])} AND {quoted(parts[1])}"
    if kind == "in":
        return f"IN ({', '.join(map(quoted, parts))})"
    if kind == "like":
        return "LIKE '%" + value.strip().replace("'", "''") + "%'"
    return f"{kind} {quoted(value)}"
