# Prasówka — zbieranie (wariant A: ręcznie, na żądanie)

Ten folder to lokalne, pomocnicze narzędzie — **nie jest częścią wdrażanej aplikacji** (GitHub Pages serwuje tylko pliki z korzenia repo, więc to nie trafia do builda/produkcji).

## Jak to działa

1. Handlowiec klika w appce (Dashboard → Moi klienci) **„Odśwież listę klientów (do prasówki)"** — zapisuje `Panel/klienci.json` w SharePoint.
2. Ktoś (zwykle Mateusz, z Claude Code) odpala:
   ```
   .venv/bin/python panel_sync.py pull klienci.json
   ```
   Loguje się jednorazowo przez **device code flow** (ten sam client ID co webowy CRM, bez zmian w Entra poza jednym warunkiem niżej) — potem token jest cache'owany lokalnie (`.token_cache.json`, poza gitem) i kolejne uruchomienia nie wymagają ponownego logowania, dopóki token nie wygaśnie.
3. Claude (w rozmowie) czyta `klienci.json`, robi research per firma (wyszukiwarka), buduje `prasowka.json` wg formatu z `../../prasowka-format.md`.
4. Wysyłka wyniku z powrotem do SharePoint:
   ```
   .venv/bin/python panel_sync.py push prasowka.json
   ```
5. W appce (Dashboard → Moi klienci) kolumna Prasówka pokazuje świeże dane.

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
