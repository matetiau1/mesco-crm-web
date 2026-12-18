# Format plików Panel/klienci.json i Panel/prasowka.json

Oba pliki leżą w domyślnej bibliotece dokumentów witryny `CRMSystemPOC`, w folderze `Panel` (tworzony automatycznie przy pierwszym zapisie). Czytane/zapisywane przez Microsoft Graph (`/sites/{site}/drive/root:/Panel/...json:/content`), na uprawnieniach zalogowanego handlowca (scope `Sites.ReadWrite.All`, już używany przez resztę aplikacji — bez zmian w Entra).

## Panel/klienci.json — generowany przez aplikację

Każdy handlowiec ma w zakładce Dashboard → „Moi klienci” przycisk **„Odśwież listę klientów (do prasówki)”**. Zapisuje pełną, globalną listę aktywnych klientów firmy (nie tylko swoich):

```json
{
  "generatedAt": "2026-12-18T10:00:00.000Z",
  "generatedBy": "Mateusz Nowakowski",
  "clients": [
    { "guid": "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx", "nazwa": "Firma Alfa", "opiekun": "Mateusz Nowakowski", "miasto": "Kraków", "branza": "Automotive" }
  ]
}
```

To wejście dla osobnego, zaplanowanego zadania (poza tą aplikacją), które zbiera newsy/LinkedIn/rekrutacje dla tych firm.

## Panel/prasowka.json — czytany przez aplikację, zapisywany przez osobnego agenta

Obiekt kluczowany **GUID-em firmy** (`CompaniesGUID`, wielkość liter bez znaczenia — aplikacja porównuje po małych literach). Gdy pliku nie ma: kolumna Prasówka pokazuje „Prasówka jeszcze nie zebrana.” Gdy firma nie ma wpisu: „Brak świeżych informacji w publicznych źródłach.”

```json
{
  "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx": {
    "newsy": [
      { "data": "2026-12-10", "zrodlo": "Rzeczpospolita", "tytul": "Firma Alfa rozbudowuje fabrykę", "link": "https://...", "streszczenie": "Inwestycja 20 mln zł w nową halę produkcyjną." }
    ],
    "rekrutacje": ["Inżynier CAE", "Konstruktor mechanik"],
    "watekDoRozmowy": "Zapytaj o plany rozbudowy linii produkcyjnej."
  }
}
```

Zasady:
- `data` w formacie `YYYY-MM-DD`. Wpis z datą sprzed **2026-01-01** dostaje automatycznie dopisek „starsza informacja” (robi to aplikacja, nie trzeba tego oznaczać w pliku).
- Pole „Z LinkedIn” **celowo pominięte** na razie (poza zakresem tego wdrożenia).
- `rekrutacje` i `watekDoRozmowy` opcjonalne — pomijane w widoku, gdy puste/brak.
- „Wątek do rozmowy” to sugestia, nie informacja ze źródła — tak też jest opisane w stopce widoku.

Zbieranie treści do `prasowka.json` **nie jest robione w kodzie tej aplikacji** — to osobne, zaplanowane zadanie poza nią. Aplikacja go tylko czyta.
