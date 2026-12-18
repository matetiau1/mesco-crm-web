W katalogu głównym repo jest plik `panel-handlowca-spec.md`. To specyfikacja „Panelu handlowca MESco”, który chcę mieć w tej aplikacji, razem z prasówką klientów (sekcja 12).

Zrób to w tej kolejności i zatrzymuj się tam, gdzie zaznaczam:

1. **Analiza (bez zmian w kodzie).** Przeczytaj spec i przejrzyj obecny kod aplikacji. Dla każdej sekcji 2–12 podaj w tabeli: jest / częściowo (czego brakuje) / brak, ze ścieżkami plików, w których to już istnieje. Wypisz pytania o reguły oznaczone [DO WERYFIKACJI] i o miejsce zapisu stanu (sekcja 9). **Stop – czekaj na moją odpowiedź.**

2. **Plan.** Po moich odpowiedziach zaproponuj plan wdrożenia w małych krokach (każdy do osobnego commita), w konwencjach tego repo: logowanie M365, dostęp do SharePoint, struktura komponentów, style. Bez nowych bibliotek, chyba że uzasadnisz. Nie twórz list ani kolumn SharePoint bez mojej zgody. **Stop – czekaj na akceptację.**

3. **Wdrożenie**, w tej kolejności:
   a) rozpoznanie handlowca i role (sekcja 2),
   b) generowanie zadań i ich stany (4, 5, 8) + własne zadania (6), z zapisem ustalonym w kroku 1,
   c) sekcje wynikowe (7.1, 7.3, 7.4) i widok kierownika (10),
   d) tabela „Moi klienci” (7.2) + kolumna Prasówka czytająca `prasowka.json` przez Graph (12.3, 12.4); gdy pliku nie ma – „Prasówka jeszcze nie zebrana.”,
   e) generowanie `Panel/klienci.json` (wejście dla agenta prasówki, 12.4). Zaproponuj, czy robi to aplikacja (np. przycisk dla kierownika), czy flow Power Automate.
   Po każdym kroku uruchom aplikację lokalnie, sprawdź na prawdziwych danych i podsumuj, co zrobione i co sprawdziłeś.

4. **Prasówka – zbieranie.** Nie implementuj zbierania newsów w kodzie aplikacji. Robi to osobne zaplanowane zadanie Claude według polecenia z sekcji 12.4. Przygotuj tylko przykładowy `prasowka.json` (2–3 firmy, zmyślone dane oznaczone jako test) do testów wyświetlania.

Ograniczenia:
- Aplikacja jest na GitHub Pages, więc żadnych danych klientów, kluczy API ani tokenów w repo i w buildzie.
- LinkedIn pomijamy (12.5).
- Interfejs po polsku, kwoty w EUR, formaty jak w sekcji 11.
- Widoki z sekcji 13 (poza zakresem) nie wchodzą w tę pracę.
