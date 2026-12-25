"""Change the foreign keys in the text of a CREATE TABLE and leave every other rule as it was written."""

from __future__ import annotations

import re

_TOKEN = re.compile(
    r"""(?P<skip>--[^\n]*|/\*.*?\*/|\s+)|(?P<name>'(?:[^']|'')*'|"(?:[^"]|"")*"|`(?:[^`]|``)*`|\[[^\]]*\]|[\w$]+)|(?P<sign>.)""",
    re.DOTALL,
)


def _plain(token: str) -> str:
    """A name without its quotes, for comparing."""
    if token[0] in "\"`[":
        close = "]" if token[0] == "[" else token[0]
        token = token[1:-1].replace(close * 2, close)
    return token.casefold()


def _items(sql: str) -> tuple[list[list[tuple[str, int, int]]], int]:
    """The columns and rules between the outer brackets as lists of (token, start, end), and where the bracket closes."""
    items: list[list[tuple[str, int, int]]] = [[]]
    depth = 0
    for m in _TOKEN.finditer(sql):
        if m["skip"]:
            continue
        tok = m[0]
        if tok == ")":
            depth -= 1
            if depth == 0:
                return items, m.start()
        if depth == 1 and tok == ",":
            items.append([])
        elif depth:
            items[-1].append((tok, m.start(), m.end()))
        if tok == "(":
            depth += 1
    raise ValueError("CREATE TABLE")


def with_foreign_key(sql: str, clause: str) -> str:
    _, close = _items(sql)
    return f"{sql[:close].rstrip()}\n, {clause}{sql[close:]}"


def without_foreign_key(sql: str, column: str, parent: str) -> str:
    """Remove the rule that ties ``column`` to ``parent``. Returns ``sql`` itself if there is none."""
    items, _ = _items(sql)
    for i, item in enumerate(items):
        words = [t if t[0] == "'" else _plain(t) for t, _, _ in item]
        start = 2 if words[:1] == ["constraint"] else 0
        if words[start : start + 5] == ["foreign", "key", "(", column.casefold(), ")"]:
            if words[start + 5 : start + 7] == ["references", parent.casefold()] and i:
                return sql[: items[i - 1][-1][2]] + sql[item[-1][2] :]
            continue
        if not words or words[0] != column.casefold():
            continue
        for at, word in enumerate(words):
            if word != "references" or words[at + 1 : at + 2] != [parent.casefold()]:
                continue
            end = at + 2
            if words[end : end + 1] == ["("]:
                end = words.index(")", end) + 1
            while end < len(words):
                if words[end] == "on":
                    end += 4 if words[end + 2] in ("set", "no") else 3
                elif words[end] == "match":
                    end += 2
                elif words[end] == "deferrable" or words[end : end + 2] == ["not", "deferrable"]:
                    end += 1 if words[end] == "deferrable" else 2
                    if words[end : end + 1] == ["initially"]:
                        end += 2
                else:
                    break
            if at >= 2 and words[at - 2] == "constraint":
                at -= 2
            return sql[: item[at - 1][2]] + sql[item[end - 1][2] :]
    return sql
