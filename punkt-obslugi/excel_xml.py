"""Bezpieczny zapis do istniejącego pliku STATYSTYKI_RRRR.xlsx.

Dlaczego nie openpyxl: plik zawiera wykres, rozszerzone formatowanie warunkowe, link zewnętrzny
i ustawienia drukarek, które openpyxl przy zapisie gubi. Tu zmieniamy WYŁĄCZNIE wartości
wskazanych komórek w XML-u jednego arkusza (+ flaga przeliczenia w workbook.xml);
wszystkie pozostałe części pakietu są kopiowane bajt w bajt.

Zasady bezpieczeństwa:
  * nie zdejmujemy ani nie omijamy ochrony arkuszy – komórka zablokowana = błąd, nie zapis,
  * nigdy nie nadpisujemy komórek z formułami,
  * przed każdym zapisem powstaje kopia zapasowa pliku,
  * zapis jest atomowy (plik tymczasowy + os.replace).
"""
from __future__ import annotations

import os
import re
import shutil
import tempfile
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

from lxml import etree

from countries import OTHER_HEADER, resolve_header

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

MONTHS_NOM = ["styczeń", "luty", "marzec", "kwiecień", "maj", "czerwiec", "lipiec", "sierpień",
              "wrzesień", "październik", "listopad", "grudzień"]
MONTHS_GEN = ["stycznia", "lutego", "marca", "kwietnia", "maja", "czerwca", "lipca", "sierpnia",
              "września", "października", "listopada", "grudnia"]

FIRST_COUNTRY_COL = 13      # kolumna M – kraje zaczynają się za nią (N..BK)
MAX_SCAN_ROW = 45
BACKUPS_KEPT = 30


class ExcelError(Exception):
    def __init__(self, message: str, status: int = 500):
        super().__init__(message)
        self.message = message
        self.status = status


def q(tag: str) -> str:
    return f"{{{NS}}}{tag}"


def col_to_idx(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def split_ref(ref: str) -> tuple[int, int]:
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    return int(m.group(2)), col_to_idx(m.group(1))


def norm_text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().casefold()


# ----------------------------------------------------------------------------
# odczyt struktury pakietu
# ----------------------------------------------------------------------------
def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = etree.fromstring(zf.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall(q("si")):
        out.append("".join(t.text or "" for t in si.iter(q("t")) if t.getparent().tag != q("rPh")))
    return out


def _sheet_paths(zf: zipfile.ZipFile) -> dict[str, str]:
    wb = etree.fromstring(zf.read("xl/workbook.xml"))
    rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    targets = {r.get("Id"): r.get("Target") for r in rels}
    paths = {}
    for s in wb.find(q("sheets")):
        target = targets[s.get(f"{{{RNS}}}id")]
        paths[s.get("name")] = target.lstrip("/") if target.startswith("/") else "xl/" + target
    return paths


def _style_locked_flags(zf: zipfile.ZipFile) -> list[bool]:
    root = etree.fromstring(zf.read("xl/styles.xml"))
    xfs = root.find(q("cellXfs"))
    flags = []
    for xf in xfs.findall(q("xf")):
        prot = xf.find(q("protection"))
        flags.append(not (prot is not None and prot.get("locked") in ("0", "false")))
    return flags


def _cell_value(c, sst: list[str]):
    t, v = c.get("t"), c.find(q("v"))
    if t == "s" and v is not None and v.text is not None:
        return sst[int(v.text)]
    if t == "inlineStr":
        node = c.find(q("is"))
        return "".join(x.text or "" for x in node.iter(q("t"))) if node is not None else None
    if v is None or v.text is None:
        return None
    if t in ("str", "e", "b"):
        return v.text
    try:
        return float(v.text)
    except ValueError:
        return v.text


def _read_grid(sheet_root, sst) -> dict[tuple[int, int], object]:
    """Wartości z wierszy nagłówkowych (1-4) i kolumny A (daty)."""
    grid = {}
    for row in sheet_root.find(q("sheetData")).findall(q("row")):
        r = int(row.get("r"))
        if r > MAX_SCAN_ROW:
            break
        for c in row.findall(q("c")):
            _, col = split_ref(c.get("r"))
            if r <= 4 or col == 1:
                val = _cell_value(c, sst)
                if val is not None:
                    grid[(r, col)] = val
    return grid


def _a_matches(value, day: date) -> bool:
    if isinstance(value, float) and 30000 < value < 80000:      # data zapisana jako liczba (luty)
        return date(1899, 12, 30) + timedelta(days=int(value)) == day
    if isinstance(value, str):
        m = re.match(r"^\s*(\d{1,2})\s+([^\W\d_]+)(?:\s+(\d{4}))?\s*$", value)
        return bool(m and int(m.group(1)) == day.day and m.group(2).casefold() == MONTHS_GEN[day.month - 1]
                    and (m.group(3) is None or int(m.group(3)) == day.year))
    return False


def _locate(grid, sheet_name: str, day: date, initials: list[str]) -> dict:
    # wiersz nagłówków krajów = ten, w którym stoi „INNE”
    inne = [(r, c) for (r, c), v in grid.items() if r <= 4 and norm_text(v) == norm_text(OTHER_HEADER)]
    if not inne:
        raise ExcelError(f"W arkuszu „{sheet_name}” nie znaleziono kolumny „{OTHER_HEADER}”.")
    header_row, inne_col = inne[0]
    countries = {}
    for c in range(FIRST_COUNTRY_COL + 1, inne_col + 1):
        v = grid.get((header_row, c))
        if isinstance(v, str) and v.strip():
            countries[v.strip()] = c

    staff = {}
    for ini in initials:
        hits = [(r, c) for (r, c), v in grid.items() if r < header_row + 1 and c < 12 and norm_text(v) == norm_text(ini)]
        if not hits:
            raise ExcelError(f"W arkuszu „{sheet_name}” nie ma kolumn dla osoby „{ini}”.", 409)
        r, c = hits[0]
        below_a, below_b = norm_text(grid.get((r + 1, c))), norm_text(grid.get((r + 1, c + 1)))
        if not below_a.startswith("turyści krajowi") or not below_b.startswith("mieszka"):
            raise ExcelError(f"Nieoczekiwany układ kolumn osoby „{ini}” w arkuszu „{sheet_name}”.")
        staff[ini] = (c, c + 1)

    day_rows = [r for (r, c), v in sorted(grid.items()) if c == 1 and r > header_row and _a_matches(v, day)]
    if not day_rows:
        raise ExcelError(f"W arkuszu „{sheet_name}” nie znaleziono wiersza dla dnia {day.day} {MONTHS_GEN[day.month - 1]}.", 409)
    return {"row": day_rows[0], "countries": countries, "inne_col": inne_col, "staff": staff}


# ----------------------------------------------------------------------------
# edycja komórek
# ----------------------------------------------------------------------------
def _merged_blockers(sheet_root) -> set[tuple[int, int]]:
    """Komórki wewnątrz scalonych zakresów (bez lewego górnego rogu)."""
    blocked = set()
    node = sheet_root.find(q("mergeCells"))
    if node is None:
        return blocked
    for m in node.findall(q("mergeCell")):
        a, b = m.get("ref").split(":")
        (r1, c1), (r2, c2) = split_ref(a), split_ref(b)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) != (r1, c1):
                    blocked.add((r, c))
    return blocked


class _SheetEditor:
    def __init__(self, sheet_root, sheet_name: str, locked_flags: list[bool]):
        self.root = sheet_root
        self.name = sheet_name
        self.locked_flags = locked_flags
        self.protected = (sheet_root.find(q("sheetProtection")) is not None
                          and sheet_root.find(q("sheetProtection")).get("sheet") in ("1", "true"))
        self.blocked = _merged_blockers(sheet_root)
        self.rows = {int(r.get("r")): r for r in sheet_root.find(q("sheetData")).findall(q("row"))}

    def _find_cell(self, row_el, col: int, create: bool):
        for c in row_el.findall(q("c")):
            _, cc = split_ref(c.get("r"))
            if cc == col:
                return c
            if cc > col:
                if not create:
                    return None
                new = etree.Element(q("c"), r=f"{idx_to_col(col)}{row_el.get('r')}")
                c.addprevious(new)
                return new
        if not create:
            return None
        new = etree.SubElement(row_el, q("c"), r=f"{idx_to_col(col)}{row_el.get('r')}")
        return new

    def set(self, row: int, col: int, value: int | None) -> tuple[str, int | None]:
        ref = f"{idx_to_col(col)}{row}"
        row_el = self.rows.get(row)
        if row_el is None:
            raise ExcelError(f"Arkusz „{self.name}” nie ma wiersza {row}.")
        if (row, col) in self.blocked:
            raise ExcelError(f"Komórka {ref} w arkuszu „{self.name}” jest częścią scalonego zakresu.", 409)
        cell = self._find_cell(row_el, col, create=value is not None)
        if cell is None:                       # nic do wyczyszczenia
            return ref, None
        if cell.find(q("f")) is not None:
            raise ExcelError(f"Komórka {ref} w arkuszu „{self.name}” zawiera formułę – nie nadpisuję.", 409)
        style = int(cell.get("s", "0"))
        if self.protected and style < len(self.locked_flags) and self.locked_flags[style]:
            raise ExcelError(f"Komórka {ref} w arkuszu „{self.name}” jest zablokowana ochroną arkusza.", 409)

        for child in list(cell):
            cell.remove(child)
        cell.attrib.pop("t", None)
        if value is not None:
            etree.SubElement(cell, q("v")).text = str(int(value))
        return ref, value


_ROOT_TAG_RE = re.compile(rb"<(?:worksheet|workbook)\b[^>]*>")


def _serialize(root, original: bytes) -> bytes:
    """Serializacja z zachowaniem oryginalnej deklaracji XML i znacznika głównego (bajt w bajt)."""
    body = etree.tostring(root, encoding="UTF-8", xml_declaration=False)
    decl_end = original.index(b"?>") + 2
    prefix = original[:decl_end]
    while original[decl_end:decl_end + 1] in (b"\r", b"\n", b" "):
        prefix += original[decl_end:decl_end + 1]
        decl_end += 1
    orig_root = _ROOT_TAG_RE.search(original).group(0)
    return prefix + _ROOT_TAG_RE.sub(lambda _m: orig_root, body, count=1)


def _prune_backups(backup_dir: Path, stem: str) -> None:
    files = sorted(backup_dir.glob(f"{stem}_*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in files[BACKUPS_KEPT:]:
        try:
            old.unlink()
        except OSError:
            pass


# ----------------------------------------------------------------------------
# GŁÓWNA FUNKCJA
# ----------------------------------------------------------------------------
def write_day(path: Path, day: date, per_user: dict[str, dict[str, int | None]],
              countries: list[tuple[str | None, str | None, int]], backup_dir: Path) -> dict:
    """Wpisuje dane jednego dnia do arkusza miesiąca.

    per_user  – {inicjały: {"cat1": n|None, "cat2": n|None}}; None = aplikacja nic nie liczyła (nie ruszamy),
                liczba (także 0) = zapisujemy (0 czyści komórkę).
    countries – [(kod, nazwa, suma)] tylko dla krajów, które mają wpisy tego dnia.
    """
    if not path.exists():
        raise ExcelError(f"Nie znaleziono pliku {path.name} w katalogu {path.parent}.", 404)
    sheet_name = MONTHS_NOM[day.month - 1]

    try:
        zin = zipfile.ZipFile(path)
    except PermissionError:
        raise ExcelError(f"Plik {path.name} jest otwarty w innym programie (np. Excel). Zamknij go i spróbuj ponownie.", 423)
    except zipfile.BadZipFile:
        raise ExcelError(f"Plik {path.name} nie jest poprawnym skoroszytem Excel.")

    with zin:
        paths = _sheet_paths(zin)
        if sheet_name not in paths:
            raise ExcelError(f"W pliku {path.name} nie ma arkusza „{sheet_name}”.", 409)
        sst = _shared_strings(zin)
        locked_flags = _style_locked_flags(zin)
        sheet_part = paths[sheet_name]
        sheet_root = etree.fromstring(zin.read(sheet_part))
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))

        grid = _read_grid(sheet_root, sst)
        loc = _locate(grid, sheet_name, day, list(per_user))
        editor = _SheetEditor(sheet_root, sheet_name, locked_flags)
        row = loc["row"]

        written: list[tuple[str, int | None]] = []
        for ini, vals in per_user.items():
            c1, c2 = loc["staff"][ini]
            for key, col in (("cat1", c1), ("cat2", c2)):
                if vals.get(key) is not None:
                    written.append(editor.set(row, col, vals[key]))

        by_col: dict[int, int] = {}
        available = set(loc["countries"])
        for code, label, total in countries:
            header = resolve_header(code, label, available)
            col = loc["countries"][header]
            by_col[col] = by_col.get(col, 0) + total
        for col, total in sorted(by_col.items()):
            written.append(editor.set(row, col, max(0, total)))

        if not written:
            return {"sheet": sheet_name, "row": row, "written": [], "backup": None}

        # Excel przeliczy sumy (J, K, L, wiersz 35 i arkusz „2026”) przy otwarciu pliku
        calc = wb_root.find(q("calcPr"))
        if calc is None:
            calc = etree.SubElement(wb_root, q("calcPr"))
        calc.set("fullCalcOnLoad", "1")

        replacements = {
            sheet_part: _serialize(sheet_root, zin.read(sheet_part)),
            "xl/workbook.xml": _serialize(wb_root, zin.read("xl/workbook.xml")),
        }

        fd, tmp = tempfile.mkstemp(suffix=".xlsx", prefix=".tmp_", dir=path.parent)
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w") as zout:
                for info in zin.infolist():
                    data = replacements.get(info.filename)
                    if data is None:
                        data = zin.read(info.filename)
                    zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    zi.compress_type = info.compress_type
                    zi.external_attr = info.external_attr
                    zout.writestr(zi, data)
            with zipfile.ZipFile(tmp) as check:           # sanity check przed podmianą
                if check.testzip() is not None:
                    raise ExcelError("Wygenerowany plik jest uszkodzony – oryginał pozostał bez zmian.")
        except BaseException:
            if os.path.exists(tmp):
                os.remove(tmp)
            raise

    # kopia zapasowa + podmiana (zin już zamknięty)
    backup_path = None
    try:
        backup_dir.mkdir(parents=True, exist_ok=True)
        backup_path = backup_dir / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        shutil.copy2(path, backup_path)
        _prune_backups(backup_dir, path.stem)
        os.replace(tmp, path)
    except PermissionError:
        raise ExcelError(f"Plik {path.name} jest otwarty w innym programie (np. Excel). Zamknij go i spróbuj ponownie.", 423)
    except OSError as exc:
        raise ExcelError(f"Nie można zapisać pliku {path.name}: {exc.strerror or exc}")
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass

    return {"sheet": sheet_name, "row": row, "written": written, "backup": str(backup_path)}
