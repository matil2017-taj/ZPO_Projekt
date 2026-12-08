# Punkt Obsługi – ewidencja ruchu i bagażu

Flask + SQLite + lxml. Interfejs to prototyp HTML (Tailwind) podłączony do backendu.
Aplikacja zapisuje statystyki do **Twojego pliku `STATYSTYKI_2026.xlsx`** (arkusze miesięcy).

## Instalacja i uruchomienie

Wymagany Python 3.10+.

    python -m venv .venv
    # Windows:  .venv\Scripts\activate      Linux/macOS:  source .venv/bin/activate
    pip install -r requirements.txt

Skopiuj swój plik do katalogu `data/` (utwórz go, jeśli nie istnieje):

    data/STATYSTYKI_2026.xlsx

Uruchom:

    python app.py        # http://127.0.0.1:5000

Interfejs ładuje Tailwind, czcionkę i ikony z internetu (jak prototyp), więc potrzebny jest dostęp do sieci.

## Jak działa zapis do Excela

Przycisk **„Zapisz do Excela”** wpisuje dane **wybranego dnia** do arkusza miesiąca (np. „grudzień”):

| Dane w aplikacji | Gdzie w Excelu |
|---|---|
| Turyści krajowi / Mieszkańcy (wybrana osoba) | kolumny tej osoby (AK, JJ, JB, JS) w wierszu dnia |
| Turyści zagraniczni | kolumna kraju (np. Niemcy, Francuzi); nieznany kraj → **INNE** |

- Plik jest edytowany „chirurgicznie”: zmieniają się tylko wartości komórek wiersza dnia. Wykres, formatowanie
  warunkowe, link zewnętrzny i ochrona arkuszy zostają nietknięte.
- **Ochrony arkuszy aplikacja nie omija** – zapis do komórki zablokowanej (np. 1–2 stycznia) kończy się komunikatem.
  Formuł też nigdy nie nadpisuje.
- Komórka jest zmieniana tylko wtedy, gdy aplikacja ma dla niej wpisy – ręcznie wpisane dane innych osób
  i dni nie są zerowane. Powtórny zapis tego samego dnia jest bezpieczny.
- Przed każdym zapisem powstaje kopia: `data/backup/STATYSTYKI_2026_RRRRMMDD_GGMMSS.xlsx` (zostaje 30 ostatnich).
- Po otwarciu pliku Excel przelicza sumy (J, K, L, stopka miesiąca i arkusz „2026”). Zapis przy zamknięciu
  może więc zapytać o zapisanie zmian – to normalne.
- Zamknij plik w Excelu przed zapisem z aplikacji, inaczej zobaczysz komunikat o zablokowanym pliku.

## Dane w aplikacji

Baza: `data/ewidencja.db`. Kopia zapasowa = skopiowanie katalogu `data/`.

## Ustawienia (zmienne środowiskowe, opcjonalne)

| Zmienna | Domyślnie | Znaczenie |
|---|---|---|
| `USERS` | `AK,JJ,JB,JS` | inicjały dokładnie jak w wierszu 2 arkuszy miesięcy |
| `HOST` / `PORT` | `127.0.0.1` / `5000` | `HOST=0.0.0.0` udostępnia aplikację w sieci lokalnej |
| `DATA_DIR` | `./data` | baza i domyślne miejsce pliku Excel |
| `EXCEL_DIR` | `DATA_DIR` | katalog z plikiem `STATYSTYKI_RRRR.xlsx` (np. udział sieciowy) |
| `BACKUP_DIR` | `EXCEL_DIR/backup` | kopie zapasowe |

Przykład (Windows): `set EXCEL_DIR=D:\Statystyki` a potem `python app.py`.
