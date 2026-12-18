# Lista SharePoint `PanelHandlowca` — stan zadań panelu handlowca

Ta lista przechowuje stan przycisków „Zrobione / Za tydzień / Nie dotyczy” z listy „Do zrobienia”
(Dashboard → Plan na tydzień). **Jeden wiersz na użytkownika.** Kod w `app.js` już jej używa
(klucz `PanelHandlowca` w `F`) — dopóki lista nie istnieje, aplikacja działa normalnie, tylko stan
zadań nie zapisuje się między sesjami (błąd w konsoli: „Brak listy PanelHandlowca”, a przy próbie
zapisu toast „Nie zapisano stanu zadań”).

## 1. Utwórz listę

Witryna `CRMSystemPOC` → **Nowe → Lista** → pusta lista.

- **Nazwa (wyświetlana):** `PanelHandlowca` — dokładnie tak, bez spacji i polskich znaków (nazwa
  wewnętrzna kolumn i listy musi być czysto ASCII, żeby nie trzeba było zgadywać kodowania w `F`
  w `app.js`, jak przy innych listach).

## 2. Kolumny

| Nazwa kolumny | Typ | Wymagane | Uwagi |
|---|---|---|---|
| `Title` (domyślna) | Jeden wiersz tekstu | **Nie** | Ustaw „Wymagane” → Nie w ustawieniach kolumny — aplikacja jej nie wypełnia. |
| `Email` | Jeden wiersz tekstu | **Tak** | E-mail zalogowanego handlowca (klucz, po którym aplikacja znajduje „swój” wiersz). |
| `Rep` | Jeden wiersz tekstu | Nie | Wyświetlana nazwa handlowca — ułatwia czytanie listy wprost w SharePoint. |
| `Json` | Wiele wierszy tekstu, typ **Zwykły tekst** (nie Wzbogacony!) | Nie | Cały stan zadań jako JSON (patrz niżej). |
| `Updated` | Data i godzina | Nie | Czas ostatniego zapisu z aplikacji. |

Zrób te kolumny dokładnie w tej pisowni (angielskie nazwy, bez polskich znaków) — wtedy nazwa
wewnętrzna w SharePoint = nazwa wyświetlana, bez kodowania typu `_x0142_`, i nic nie trzeba
poprawiać w `app.js`.

## 3. Uprawnienia na poziomie elementu (ważne — to jedyne zabezpieczenie)

Każdy handlowiec powinien widzieć i edytować **tylko swój** wiersz; Ty (jako właściciel/projektant
witryny) powinieneś widzieć wszystkie — to się przyda później do widoku kierownika.

**Ustawienia listy → Ustawienia zaawansowane → sekcja „Uprawnienia na poziomie elementu”:**

- **Dostęp do odczytu:** „Odczyt elementów utworzonych przez użytkownika”
- **Dostęp do tworzenia i edycji:** „Tworzenie elementów i edycja elementów utworzonych przez
  użytkownika”

Działa to automatycznie, bo aplikacja zapisuje na uprawnieniach zalogowanej osoby (nie przez
konto serwisowe) — SharePoint sam odrzuci próbę odczytu/edycji cudzego wiersza. Konta z wyższym
poziomem uprawnień na witrynie (Projektant / Właściciel, czyli Twoje) i tak widzą wszystkie
wiersze mimo tego ograniczenia.

## 4. Jak to działa w aplikacji

- Przy wczytywaniu danych aplikacja pobiera z tej listy **tylko wiersze, do których ma dostęp**
  (dzięki punktowi 3 to w praktyce jeden wiersz handlowca — swój), znajduje ten z pasującym
  `Email`, i parsuje `Json`.
- Kliknięcie „Zrobione” / „Za tydzień” / „Nie dotyczy” zapisuje się z opóźnieniem 500 ms (żeby nie
  wysyłać zapytania przy każdym kliknięciu z osobna).
- Jeśli wiersz dla danego e-maila jeszcze nie istnieje, aplikacja tworzy go sama przy pierwszym
  zapisie (`Email`/`Rep`/`Json`/`Updated`) — nie trzeba nic zakładać ręcznie poza samą listą.
- Format `Json`:
  ```json
  { "items": { "<taskId>": { "st": "done|later|nd", "at": "2026-12-17T18:32:33.752Z", "until": "2026-12-24" } } }
  ```
  `until` występuje tylko przy `st: "later"`. Wpisy starsze niż 120 dni są czyszczone przy zapisie.

## 5. Weryfikacja po utworzeniu

1. Wejdź w aplikacji w Dashboard → Plan na tydzień, kliknij „Zrobione” przy dowolnym zadaniu.
2. Odśwież stronę (Cmd+Shift+R) — zadanie powinno pozostać ukryte.
3. Sprawdź w SharePoint, że w liście `PanelHandlowca` pojawił się jeden wiersz z Twoim e-mailem
   i wypełnioną kolumną `Json`.
4. Zaloguj się na inne konto handlowca i sprawdź, że **nie widzi** Twojego wiersza (ani w aplikacji,
   ani — jeśli ma tylko uprawnienia „Współtworzenie” — wprost w SharePoint).
