"""Strict identity matching and one-to-one workbook validation."""

import re
from openpyxl import load_workbook

LETTERS = "TRWAGMYFPDXBNJZSQVHLCKE"
TOKEN = re.compile(r"(?<![A-Z0-9])(?:[XYZ][0-9]{7}|[0-9]{8})[A-Z0-9](?![A-Z0-9])")
MAIL = re.compile(r"[A-Za-z0-9_+%-]+(?:\.[A-Za-z0-9_+%-]+)*@"
                  r"(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,63}")


class ReviewError(ValueError):
    """Only non-sensitive explanations may reach the UI."""


def identifier(value):
    value = str(value).strip().upper()
    if not TOKEN.fullmatch(value):
        raise ReviewError("Format de DNI/NIE incorrecte.")
    number = value[:-1].translate(str.maketrans("XYZ", "012"))
    if value[-1] != LETTERS[int(number) % 23]:
        raise ReviewError("Lletra de control incorrecta.")
    return value


def match(text):
    candidates = set(TOKEN.findall(text.upper()))
    if len(candidates) != 1:
        raise ReviewError("Cal un únic DNI/NIE identificable.")
    return identifier(candidates.pop())


def address(value):
    if not isinstance(value, str) or not MAIL.fullmatch(value.strip()):
        raise ReviewError("Adreça de correu incorrecta.")
    return value.strip()


def contacts(path):
    book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        rows = book.active.iter_rows(values_only=True)
        header = next(rows, ())
        if any(header.count(k) != 1 for k in ("DNI", "Email")):
            raise ReviewError("Calen les columnes DNI i Email.")
        i, j = header.index("DNI"), header.index("Email")
        mapping, used = {}, set()
        for line, row in enumerate(rows, 2):
            if all(x is None for x in row):
                continue
            try:
                key, email = identifier(row[i]), address(row[j])
                if key in mapping or email.casefold() in used:
                    raise ReviewError("Identificador o correu duplicat.")
            except ReviewError as exc:
                raise ReviewError(f"Fila {line} · {exc}") from exc
            mapping[key] = email
            used.add(email.casefold())
        if not mapping:
            raise ReviewError("El full és buit.")
        return mapping
    finally:
        book.close()
