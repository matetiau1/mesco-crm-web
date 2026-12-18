# Prasówka — zbieranie (wariant A: ręcznie, na żądanie, rozproszone per handlowiec)

Ten folder to lokalne, pomocnicze narzędzie — **nie jest częścią wdrażanej aplikacji** (GitHub Pages serwuje tylko pliki z korzenia repo, więc to nie trafia do builda/produkcji).

Apka jest statyczna (bez backendu), więc kliknięcie przycisku w przeglądarce **nie może samo odpalić niczyjej sesji Claude** — to zawsze robi człowiek, u siebie, w swoim Claude Code. Każdy handlowiec może to robić **u siebie, swoim kontem Claude** (koszt/tokeny obciążają jego konto, nie wspólne) i swoim kontem M365 (uprawnienia SharePoint = jego własne).

## Jak to działa (dla każdego handlowca z osobna)

1. Ktokolwiek klika w appce (Dashboard → Moi klienci) **„Odśwież listę klientów (do prasówki)"** — zapisuje (nadpisuje) wspólny, globalny `Panel/klienci.json` w SharePoint. Wystarczy, że zrobi to jedna osoba raz na jakiś czas — lista jest wspólna dla wszystkich.
2. Każdy handlowiec, **w swojej własnej sesji Claude Code**, na swoim komputerze:
   ```
   cd tools/prasowka
   python3 -m venv .venv && .venv/bin/pip install -r requirements.txt   # tylko za pierwszym razem
   .venv/bin/python panel_sync.py pull klienci.json
   ```
   Loguje się jednorazowo przez **device code flow** swoim kontem M365 (ten sam client ID co webowy CRM, bez zmian w Entra poza jednym warunkiem niżej) — potem token jest cache'owany lokalnie (`.token_cache.json`, poza gitem, **tylko na tym komputerze**) i kolejne uruchomienia nie wymagają ponownego logowania.
3. Mówi swojemu Claude: „zrób prasówkę dla moich klientów" — Claude filtruje `klienci.json` po polu `opiekun` (jego imię i nazwisko), robi research tylko dla jego firm (wyszukiwarka), buduje plik wg formatu z `../../prasowka-format.md`.
4. Wysyłka wyniku z powrotem do SharePoint:
   ```
   .venv/bin/python panel_sync.py push prasowka.json
   ```
   `push` **scala** lokalny plik z tym, co już jest w `Panel/prasowka.json` (klucz = GUID firmy) — nadpisuje tylko firmy, które właśnie zbadał, nie rusza wpisów innych handlowców. Mogą to robić wszyscy niezależnie, bez koordynacji.
5. W appce (Dashboard → Moi klienci, u każdego) kolumna Prasówka pokazuje świeże dane — czytanie już nic nie kosztuje (zwykły JS, bez Claude).

## Jednorazowy warunek w Entra

Device code flow wymaga, żeby na istniejącej aplikacji (**App registrations → aplikacja CRM web, client ID `7277cae3-…`**) w **Authentication → Advanced settings** było ustawione **„Allow public client flows" = Yes**. To jedyna zmiana konfiguracji — robi ją Mateusz, zgodnie z zasadą projektu, że zmian w Entra nie robi Claude.

## Instalacja (jednorazowo)

```
cd tools/prasowka
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

## Pliki

- `panel_sync.py` — skrypt pull/push.
- `.token_cache.json` — token MSAL (tworzy się sam, w `.gitignore`, **nigdy nie commitować**).
- `klienci.json` / `prasowka.json` (robocze, pobrane/do wysłania) — też w `.gitignore` (zawierają prawdziwe dane firm).
- `example-prasowka.json` — przykładowe, zmyślone dane do testów wyświetlania w appce (patrz `../../prasowka-format.md`).
