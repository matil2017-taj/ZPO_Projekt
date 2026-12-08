#!/usr/bin/env python3
"""Punkt Obsługi – ewidencja ruchu i bagażu.

Backend: Flask + SQLite (biblioteka standardowa) + lxml (zapis do istniejącego pliku .xlsx).
Uruchomienie:  python app.py   ->  http://127.0.0.1:5000
"""
from __future__ import annotations

import os
import re
import sqlite3
import threading
from contextlib import contextmanager
from datetime import date as date_cls, datetime
from pathlib import Path

from flask import Flask, jsonify, request, send_from_directory
from werkzeug.exceptions import HTTPException

import countries as country_map
from excel_xml import ExcelError, write_day

# --------------------------------------------------------------------------
# KONFIGURACJA (zmienne środowiskowe są opcjonalne)
# --------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", BASE_DIR / "data")).resolve()
EXCEL_DIR = Path(os.environ.get("EXCEL_DIR", DATA_DIR)).resolve()
DB_PATH = DATA_DIR / "ewidencja.db"
EXCEL_PATTERN = "STATYSTYKI_{year}.xlsx"
BACKUP_DIR = Path(os.environ.get("BACKUP_DIR", EXCEL_DIR / "backup")).resolve()

# Inicjały muszą być identyczne jak w wierszu 2 arkuszy miesięcy (AK, JJ, JB, JS)
USERS = [u.strip() for u in os.environ.get("USERS", "AK,JJ,JB,JS").split(",") if u.strip()]

CATEGORIES = {
    "cat1": "Turyści krajowi",
    "cat2": "Mieszkańcy / Lokalni",
    "foreign": "Turyści zagraniczni",
}
COUNTRIES = ["EN", "DE", "ES", "CZ", "UA"]
OTHER = "OTHER"

MAX_COUNT = 500        # maks. jednorazowy wpis w Ruchu (jak max w HTML)
MAX_BAGGAGE = 50       # maks. liczba sztuk w jednym przyjęciu (jak max w HTML)
RECENT_LIMIT = 100     # ile ostatnich wpisów pokazuje tabela

DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
PICKUP_RE = re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$")
PHONE_RE = re.compile(r"^[0-9+()\-\s]{7,25}$")
CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

app = Flask(__name__, static_folder=str(BASE_DIR / "static"), static_url_path="/static")
app.json.ensure_ascii = False
export_lock = threading.Lock()


# --------------------------------------------------------------------------
# BAZA DANYCH
# --------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS entries (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    date          TEXT    NOT NULL,
    time          TEXT    NOT NULL,
    user          TEXT    NOT NULL,
    category      TEXT    NOT NULL,
    country_code  TEXT,
    country_label TEXT,
    count         INTEGER NOT NULL CHECK (count <> 0)
);
CREATE INDEX IF NOT EXISTS idx_entries_date ON entries(date);

CREATE TABLE IF NOT EXISTS baggage (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    name       TEXT    NOT NULL,
    phone      TEXT    NOT NULL,
    count      INTEGER NOT NULL CHECK (count BETWEEN 1 AND 50),
    pickup     TEXT    NOT NULL,
    status     TEXT    NOT NULL CHECK (status IN ('Opłacone', 'Nieopłacone')),
    notes      TEXT    NOT NULL DEFAULT '',
    picked_up  INTEGER NOT NULL DEFAULT 0,
    created_by TEXT    NOT NULL,
    created_at TEXT    NOT NULL,
    picked_by  TEXT,
    picked_at  TEXT
);
CREATE INDEX IF NOT EXISTS idx_baggage_active ON baggage(picked_up, pickup);
"""


def init_db() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=10)
    try:
        conn.execute("PRAGMA journal_mode=WAL")
        conn.executescript(SCHEMA)
        conn.commit()
    finally:
        conn.close()


@contextmanager
def db(write: bool = False):
    """Połączenie na jedno żądanie. write=True -> transakcja BEGIN IMMEDIATE (zapis jest serializowany)."""
    conn = sqlite3.connect(DB_PATH, timeout=10, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout=10000")
    try:
        if write:
            conn.execute("BEGIN IMMEDIATE")
        yield conn
        if write:
            conn.execute("COMMIT")
    except BaseException:
        if write and conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


# --------------------------------------------------------------------------
# WALIDACJA
# --------------------------------------------------------------------------
class ApiError(Exception):
    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message = message
        self.status = status


def require_json() -> dict:
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        raise ApiError("Nieprawidłowe dane żądania.")
    return data


def parse_date(value) -> str:
    if not isinstance(value, str) or not DATE_RE.match(value):
        raise ApiError("Nieprawidłowa data (oczekiwano formatu RRRR-MM-DD).")
    try:
        parsed = datetime.strptime(value, "%Y-%m-%d")
    except ValueError:
        raise ApiError("Nieprawidłowa data.")
    if not 2000 <= parsed.year <= 2100:
        raise ApiError("Data poza obsługiwanym zakresem (lata 2000–2100).")
    return value


def parse_int(value, label: str, lo: int, hi: int) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise ApiError(f"{label}: wpisz liczbę całkowitą.")
    if not lo <= value <= hi:
        raise ApiError(f"{label}: dozwolony zakres to {lo}–{hi}.")
    return value


def parse_user(value) -> str:
    if value not in USERS:
        raise ApiError("Nieznana osoba obsługująca.")
    return value


def clean_text(value, label: str, min_len: int, max_len: int) -> str:
    if value is None:
        value = ""
    if not isinstance(value, str):
        raise ApiError(f"{label}: nieprawidłowa wartość.")
    value = CONTROL_RE.sub("", value).strip()
    if len(value) < min_len:
        raise ApiError(f"{label}: pole jest wymagane.")
    if len(value) > max_len:
        raise ApiError(f"{label}: maksymalnie {max_len} znaków.")
    return value


def now_time() -> str:
    return datetime.now().strftime("%H:%M")


def now_stamp() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# --------------------------------------------------------------------------
# LOGIKA ZLICZEŃ
# --------------------------------------------------------------------------
def entry_dict(row) -> dict:
    return {
        "id": row["id"],
        "date": row["date"],
        "time": row["time"],
        "user": row["user"],
        "category": row["category"],
        "country_code": row["country_code"],
        "country_label": row["country_label"],
        "count": row["count"],
    }


def bucket_sum(conn, day: str, category: str, country_code: str | None, user: str | None = None) -> int:
    """Suma „koszyka” w danym dniu.

    cat1 / cat2 – liczone NA OSOBĘ (w Excelu każda osoba ma własne kolumny);
    kraje zagraniczne – łącznie dla dnia (w Excelu jedna kolumna na kraj).
    """
    if category == "foreign":
        row = conn.execute(
            "SELECT COALESCE(SUM(count), 0) FROM entries WHERE date=? AND category='foreign' AND country_code=?",
            (day, country_code),
        ).fetchone()
    else:
        row = conn.execute(
            "SELECT COALESCE(SUM(count), 0) FROM entries WHERE date=? AND category=? AND user=?",
            (day, category, user),
        ).fetchone()
    return row[0]


def day_totals(conn, day: str, user: str) -> dict:
    totals = {"cat1": 0, "cat2": 0, "foreign": 0, "day_all": 0,
              "countries": {c: 0 for c in COUNTRIES + [OTHER]}}
    # kafelki krajowych / mieszkańców: wybrana osoba
    for r in conn.execute(
        "SELECT category, SUM(count) AS n FROM entries WHERE date=? AND user=? AND category IN ('cat1','cat2') "
        "GROUP BY category", (day, user)):
        totals[r["category"]] = max(0, r["n"])
    # kraje zagraniczne: cały dzień
    for r in conn.execute(
        "SELECT COALESCE(country_code, '') AS cc, SUM(count) AS n FROM entries "
        "WHERE date=? AND category='foreign' GROUP BY cc", (day,)):
        n = max(0, r["n"])
        totals["countries"][r["cc"]] = totals["countries"].get(r["cc"], 0) + n
        totals["foreign"] += n
    # „Suma łącznie”: wszyscy pracownicy, cały dzień (tyle, ile wyliczy Excel w J+K+L)
    per_user = conn.execute(
        "SELECT COALESCE(SUM(MAX(n, 0)), 0) FROM (SELECT SUM(count) AS n FROM entries "
        "WHERE date=? AND category IN ('cat1','cat2') GROUP BY user, category)", (day,)).fetchone()[0]
    totals["day_all"] = per_user + totals["foreign"]
    return totals


def baggage_summary(conn) -> dict:
    r = conn.execute(
        "SELECT COUNT(*) AS items, COALESCE(SUM(count), 0) AS pieces FROM baggage WHERE picked_up=0"
    ).fetchone()
    return {"active_items": r["items"], "active_pieces": r["pieces"]}


def build_state(conn, day: str, user: str) -> dict:
    recent = conn.execute(
        "SELECT id, date, time, user, category, country_code, country_label, count "
        "FROM entries ORDER BY id DESC LIMIT ?",
        (RECENT_LIMIT,),
    ).fetchall()
    total = conn.execute("SELECT COUNT(*) FROM entries").fetchone()[0]
    return {
        "date": day,
        "totals": day_totals(conn, day, user),
        "entries": [entry_dict(r) for r in recent],
        "entries_total": total,
        "baggage": baggage_summary(conn),
    }


# --------------------------------------------------------------------------
# API: META / STRONA
# --------------------------------------------------------------------------
@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.get("/api/meta")
def api_meta():
    return jsonify({"users": USERS, "excel_pattern": EXCEL_PATTERN, "max_count": MAX_COUNT,
                    "country_suggestions": country_map.SUGGESTIONS})


# --------------------------------------------------------------------------
# API: ZLICZENIA
# --------------------------------------------------------------------------
@app.get("/api/day")
def api_day():
    day = parse_date(request.args.get("date"))
    user = parse_user(request.args.get("user"))
    with db() as conn:
        return jsonify(build_state(conn, day, user))


@app.post("/api/entries")
def api_add_entry():
    d = require_json()
    day = parse_date(d.get("date"))
    user = parse_user(d.get("user"))

    category = d.get("category")
    if category not in CATEGORIES:
        raise ApiError("Nieznana kategoria.")

    country_code = country_label = None
    if category == "foreign":
        country_code = d.get("country_code")
        if country_code not in COUNTRIES + [OTHER]:
            raise ApiError("Nieznany kraj.")
        if country_code == OTHER:
            country_label = clean_text(d.get("country_label"), "Kraj", 1, 40)
        else:
            country_label = country_code

    count = parse_int(d.get("count"), "Liczba osób", -MAX_COUNT, MAX_COUNT)
    if count == 0:
        raise ApiError("Liczba osób nie może być równa 0.")
    if country_code == OTHER and count < 0:
        raise ApiError("Dla „Inny kraj” można tylko dodawać osoby (usuń wpis w tabeli, aby go cofnąć).")

    with db(write=True) as conn:
        if count < 0 and bucket_sum(conn, day, category, country_code, user) + count < 0:
            raise ApiError("Liczba osób nie może spaść poniżej zera.", 409)
        cur = conn.execute(
            "INSERT INTO entries (date, time, user, category, country_code, country_label, count) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (day, now_time(), user, category, country_code, country_label, count),
        )
        state = build_state(conn, day, user)
    state["entry_id"] = cur.lastrowid
    return jsonify(state), 201


@app.delete("/api/entries/<int:entry_id>")
def api_delete_entry(entry_id: int):
    with db(write=True) as conn:
        row = conn.execute("SELECT * FROM entries WHERE id=?", (entry_id,)).fetchone()
        if row is None:
            raise ApiError("Nie znaleziono wpisu (mógł zostać już usunięty).", 404)
        if row["count"] > 0:
            remaining = bucket_sum(conn, row["date"], row["category"], row["country_code"], row["user"]) - row["count"]
            if remaining < 0:
                raise ApiError(
                    "Nie można usunąć tego wpisu – suma w tej kategorii spadłaby poniżej zera. "
                    "Najpierw usuń późniejsze odjęcia (−).",
                    409,
                )
        conn.execute("DELETE FROM entries WHERE id=?", (entry_id,))
        day = parse_date(request.args["date"]) if "date" in request.args else row["date"]
        state = build_state(conn, day, parse_user(request.args.get("user")))
    return jsonify(state)


# --------------------------------------------------------------------------
# API: WYKRESY
# --------------------------------------------------------------------------
@app.get("/api/stats")
def api_stats():
    day = parse_date(request.args.get("date"))
    period = request.args.get("period", "TODAY")
    user = request.args.get("user", "ALL")
    if period not in ("TODAY", "ALL_DATES"):
        raise ApiError("Nieznany zakres danych.")

    where, params = [], []
    if period == "TODAY":
        where.append("date=?")
        params.append(day)

    cat_where, cat_params = list(where), list(params)
    if user != "ALL":
        cat_where.append("user=?")
        cat_params.append(user)
    cat_sql = (" WHERE " + " AND ".join(cat_where)) if cat_where else ""
    user_sql = (" WHERE " + " AND ".join(where)) if where else ""

    categories = {"cat1": 0, "cat2": 0, "foreign": 0}
    foreign = {c: 0 for c in COUNTRIES + [OTHER]}

    with db() as conn:
        rows = conn.execute(
            "SELECT date, category, COALESCE(country_code, '') AS cc, SUM(count) AS n "
            f"FROM entries{cat_sql} GROUP BY date, category, cc",
            cat_params,
        ).fetchall()
        for r in rows:
            n = max(0, r["n"])
            if r["category"] == "foreign":
                foreign[r["cc"]] = foreign.get(r["cc"], 0) + n
                categories["foreign"] += n
            elif r["category"] in categories:
                categories[r["category"]] += n

        per_user = {u: 0 for u in USERS}
        for r in conn.execute(
            f"SELECT user, SUM(count) AS n FROM entries{user_sql} GROUP BY user", params
        ).fetchall():
            per_user[r["user"]] = max(0, r["n"])

    return jsonify(
        {
            "categories": categories,
            "foreign": foreign,
            "users": [{"user": u, "count": n} for u, n in per_user.items()],
            "total": sum(categories.values()),
        }
    )


# --------------------------------------------------------------------------
# API: BAGAŻ
# --------------------------------------------------------------------------
def baggage_payload(conn) -> dict:
    rows = conn.execute(
        "SELECT id, name, phone, count, pickup, status, notes, created_by, created_at "
        "FROM baggage WHERE picked_up=0 ORDER BY pickup, id"
    ).fetchall()
    return {"items": [dict(r) for r in rows], **baggage_summary(conn)}


@app.get("/api/baggage")
def api_baggage():
    with db() as conn:
        return jsonify(baggage_payload(conn))


@app.post("/api/baggage")
def api_add_baggage():
    d = require_json()
    user = parse_user(d.get("user"))
    name = clean_text(d.get("name"), "Imię i nazwisko", 1, 120)
    phone = clean_text(d.get("phone"), "Numer kontaktowy", 1, 25)
    if not PHONE_RE.match(phone) or sum(ch.isdigit() for ch in phone) < 7:
        raise ApiError("Numer kontaktowy: wpisz poprawny numer (min. 7 cyfr).")
    count = parse_int(d.get("count"), "Liczba sztuk", 1, MAX_BAGGAGE)
    pickup = d.get("pickup")
    if not isinstance(pickup, str) or not PICKUP_RE.match(pickup):
        raise ApiError("Planowany odbiór: podaj datę i godzinę.")
    try:
        datetime.strptime(pickup, "%Y-%m-%dT%H:%M")
    except ValueError:
        raise ApiError("Planowany odbiór: nieprawidłowa data lub godzina.")
    status = d.get("status", "Opłacone")
    if status not in ("Opłacone", "Nieopłacone"):
        raise ApiError("Nieprawidłowy status płatności.")
    notes = clean_text(d.get("notes"), "Uwagi", 0, 300)

    with db(write=True) as conn:
        conn.execute(
            "INSERT INTO baggage (name, phone, count, pickup, status, notes, created_by, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (name, phone, count, pickup, status, notes, user, now_stamp()),
        )
        payload = baggage_payload(conn)
    return jsonify(payload), 201


@app.post("/api/baggage/<int:bag_id>/pickup")
def api_baggage_pickup(bag_id: int):
    d = request.get_json(silent=True) or {}
    user = parse_user(d.get("user"))
    with db(write=True) as conn:
        row = conn.execute("SELECT picked_up FROM baggage WHERE id=?", (bag_id,)).fetchone()
        if row is None:
            raise ApiError("Nie znaleziono bagażu.", 404)
        if not row["picked_up"]:
            conn.execute(
                "UPDATE baggage SET picked_up=1, picked_by=?, picked_at=? WHERE id=?",
                (user, now_stamp(), bag_id),
            )
        payload = baggage_payload(conn)
    return jsonify(payload)


@app.post("/api/baggage/<int:bag_id>/status")
def api_baggage_status(bag_id: int):
    d = require_json()
    status = d.get("status")
    if status not in ("Opłacone", "Nieopłacone"):
        raise ApiError("Nieprawidłowy status płatności.")
    with db(write=True) as conn:
        cur = conn.execute("UPDATE baggage SET status=? WHERE id=?", (status, bag_id))
        if cur.rowcount == 0:
            raise ApiError("Nie znaleziono bagażu.", 404)
        payload = baggage_payload(conn)
    return jsonify(payload)


@app.delete("/api/baggage/<int:bag_id>")
def api_baggage_delete(bag_id: int):
    with db(write=True) as conn:
        conn.execute("DELETE FROM baggage WHERE id=?", (bag_id,))
        payload = baggage_payload(conn)
    return jsonify(payload)


# --------------------------------------------------------------------------
# EKSPORT DO EXCELA (zapis do istniejącego pliku STATYSTYKI_RRRR.xlsx)
# --------------------------------------------------------------------------
def collect_day_for_excel(conn, day: str):
    """Co aplikacja policzyła tego dnia, w formie gotowej do wpisania do arkusza.

    Komórka jest „ruszana” tylko wtedy, gdy aplikacja ma dla niej choć jeden wpis –
    dzięki temu ręcznie wpisane dane z innych dni/osób nie są zerowane.
    """
    per_user: dict[str, dict[str, int | None]] = {}
    for r in conn.execute(
        "SELECT user, category, SUM(count) AS n FROM entries WHERE date=? AND category IN ('cat1','cat2') "
        "GROUP BY user, category", (day,)):
        per_user.setdefault(r["user"], {"cat1": None, "cat2": None})[r["category"]] = max(0, r["n"])
    foreign = [
        (r["cc"] or None, r["label"], max(0, r["n"]))
        for r in conn.execute(
            "SELECT country_code AS cc, COALESCE(MIN(country_label), country_code) AS label, SUM(count) AS n "
            "FROM entries WHERE date=? AND category='foreign' "
            "GROUP BY country_code, CASE WHEN country_code='OTHER' THEN LOWER(country_label) ELSE '' END", (day,))
    ]
    return per_user, foreign


@app.post("/api/export")
def api_export():
    d = require_json()
    day = parse_date(d.get("date"))
    parsed = date_cls.fromisoformat(day)
    target = EXCEL_DIR / EXCEL_PATTERN.format(year=parsed.year)

    with export_lock:
        with db() as conn:
            per_user, foreign = collect_day_for_excel(conn, day)
        if not per_user and not foreign:
            return jsonify({"ok": True, "written": 0, "file": target.name, "saved_at": now_time(),
                            "message": f"Brak wpisów z dnia {day} – nic nie zapisano do {target.name}."})
        try:
            result = write_day(target, parsed, per_user, foreign, BACKUP_DIR)
        except ExcelError as exc:
            raise ApiError(exc.message, exc.status)

    n = len(result["written"])
    return jsonify({
        "ok": True, "written": n, "file": target.name, "path": str(target), "sheet": result["sheet"],
        "row": result["row"], "backup": result["backup"], "saved_at": now_time(),
        "message": f"Zapisano dzień {parsed.day}.{parsed.month:02d} do {target.name} "
                   f"(arkusz „{result['sheet']}”, wiersz {result['row']}, {n} kom.)",
    })


# --------------------------------------------------------------------------
# BŁĘDY I NAGŁÓWKI
# --------------------------------------------------------------------------
@app.errorhandler(ApiError)
def handle_api_error(e: ApiError):
    return jsonify({"error": e.message}), e.status


@app.errorhandler(Exception)
def handle_unexpected(e: Exception):
    if isinstance(e, HTTPException):
        if request.path.startswith("/api/"):
            return jsonify({"error": e.description}), e.code
        return e
    app.logger.exception("Nieobsłużony błąd")
    if isinstance(e, sqlite3.Error):
        return jsonify({"error": "Błąd bazy danych. Spróbuj ponownie."}), 500
    return jsonify({"error": "Wewnętrzny błąd serwera."}), 500


@app.after_request
def no_cache(resp):
    resp.headers["Cache-Control"] = "no-store"
    return resp


init_db()

if __name__ == "__main__":
    host = os.environ.get("HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "5000"))
    print(f"Punkt Obsługi działa na http://{host}:{port}  (dane: {DATA_DIR})")
    app.run(host=host, port=port, threaded=True)
