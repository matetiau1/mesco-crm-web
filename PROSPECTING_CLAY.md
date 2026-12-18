# Prospecting z Clay – BizRaport → Clay → CRM

Instrukcja zadania i stan prac. Plik prowadzimy w repozytorium; nowe zadania dopisujemy w sekcji [Zadania](#zadania).

## Cel

Zamienić listę firm z BizRaportu (wybranych po PKD) w prospekty w CRM. Każda firma ma dostać ocenę dopasowania do Ansys (0–10), uzasadnienie, dowody i temat pierwszej rozmowy. Handlowiec pracuje na tych firmach w kolumnie **Clay** ekranu prospectingu.

## Przebieg (4 etapy)

1. **BizRaport: lista firm.** Firmy o tych samych podklasach PKD co klienci MESco. Dane z rejestru: NIP, KRS, adres, przychody, zysk, płace, zatrudnienie, wzrost przychodów, strona www.
2. **Sito regułowe (Claude).** Punktowy `score_reguly` (maks. 95), `archetyp` (A – biuro inżynierskie, B – producent) i `powod`. Do oceny idzie top N (domyślnie 500), po połowie z każdego archetypu. Prompt: dokument instrukcji, sekcja „Prompt do sita”.
3. **Clay: ocena agentem AI.** Tabela `clay_wsad_300`, kolumna *Company Fit Assessment*, prompt oceny v1.1 (`prompt_ocena_jakosciowa_prospecting_v1.1.md`).
4. **CRM: import.** Firmy z oceną ≥ 5, bez duplikatów i wykluczeń, trafiają do listy `CompaniesProspecting` z `ProspectStatus = "Clay"` i pełną opinią w `Uwagi`.

## Zasoby

| Co | Gdzie |
| --- | --- |
| Instrukcja (Claude Docs) | https://claude.ai/artifact/9m93LU9UiT2tp58qbib8oq |
| Prezentacja dla działu | https://claude.ai/artifact/YMyHnDfK38EuZrAYpgYNEL |
| Tabela Clay | workspace 1101446, workbook `wb_0tp291jTSwWfYy3JA3Q`, tabela `t_0tp291jcJkywg3HpjFr` (`clay_wsad_300`) |
| CRM – prospekty | SharePoint `mescocompl.sharepoint.com/sites/CRMSystemPOC`, lista `CompaniesProspecting` |
| CRM – firmy | lista `Companies` (URL `Lists/Firmy`), NIP w polu `VAT` |
| CRM – wykluczenia | lista `ProspectingWykluczenia` (klienci obsługiwani bezpośrednio przez Ansys) |
| Ekran Power Apps | `ProspectingInProgres` – wersja z kolumną Clay: `ProspectingInProgres_Clay.yaml` |
| Prompt oceny | `prompt_ocena_jakosciowa_prospecting_v1.1.md` |
| Lista wejściowa | `prospecting_top500_do_oceny.csv` |
| Przykładowe pliki importu | `przyklad_import_clay.csv`, `przyklad_import_crm.csv` |

## Stan na 2026-12-14

- Ocenionych w Clay: **525** firm (300 z 2026-11-25 + 225 z 2026-12-11).
- Rozkład ocen: 9–10: 39 · 7–8: 169 · 5–6: 108 · 3–4: 29 · 0–2: 176 · brak: 4.
- Zaimportowano do `CompaniesProspecting`: **284** firmy (ID 39–322), `ProspectStatus = "Clay"`.
- Pominięto: 31 firm już obecnych w `Companies`/`CompaniesProspecting` (w tym GSS i Rockwell z wykluczeń) oraz ZF Braking Systems Poland (grupa ZF na liście wykluczeń).
- Koszt dogrywki 225 firm: ok. 51 kredytów Clay (ok. 0,2–0,25 kredytu na firmę; szacunek w UI Clay jest zawyżony ok. 8×).
- Ekran prospectingu: dodana 7. kolumna „Clay”, etap „Clay” w oknie firmy, panel „✦ Opinia Clay”, automatyczne przypisanie opiekuna przy wyjściu z etapu Clay.

## Mapowanie importu do CRM

| Pole `CompaniesProspecting` | Źródło | Uwagi |
| --- | --- | --- |
| `CompanyName`, `NIP`, `City`, `DomenA` | Clay | |
| `Street`, `PostCode` | plik BizRaport | `ulica` + `nr_nieruchomosci`, `kod_pocztowy` |
| `CompaniesGUID`, `ContactGUID` | nowy UUID | **obowiązkowe i unikalne** – ekran szuka rekordu po `CompaniesGUID` |
| `ProspectStatus` | `"Clay"` | |
| `SoftTyp` | Clay | tylko `SolidWorks`, `NX`, `Nastran`, `Abaqus`, `Altair`, `Creo`; inaczej puste |
| `Uwagi` | opinia z Clay | pierwsza linia musi zaczynać się od `Clay – ocena Ansys v1.1: X/10` |
| `Opiekun` | puste | ustawia się przy pierwszej zmianie etapu |

Format `Uwagi` (linie oddzielone `\n`):

```
Clay – ocena Ansys v1.1: X/10 (pewność: …, typ: …) – RRRR-MM-DD
Uzasadnienie: …
Pierwszy temat rozmowy: …
Sugerowane produkty Ansys: …
Branże: …
Narzędzia CAD/CAE: …
Certyfikacje: …
Oferty pracy: …
Dowody: …
Strona sprawdzona: …
BizRaport: …
PKD: … | Przychody: … mln PLN | Zatrudnienie: …
```

## Zasady i pułapki

- Clay: **Auto-run wyłączony.** Ocenę uruchamiamy ręcznie: *Company Fit Assessment* → ▷ → **Run empty or out-of-date rows**.
- Clay: kolumna `PKD opis` jest wymagana; bez niej agent zwraca „Some inputs missing”.
- Clay: przy wierszach dodawanych przez API `Website`/`Domain` muszą być pustym stringiem (`""`), nie brakiem pola – inaczej formuła *Strona do sprawdzenia* się nie przelicza.
- Przed importem do CRM odrzucamy: `ProspectingWykluczenia` (także spółki z tych grup), firmy z `Companies` (NIP = `VAT`), firmy z `CompaniesProspecting` (po NIP).
- Oceny 9–10 weryfikujemy ręcznie przed kontaktem (duże grupy kapitałowe, niejasne nazwy).
- Agent nie szuka osób ani adresów e-mail – kontakty uzupełnia handlowiec.
- Power Apps: `ClearCollect(colProsp, CompaniesProspecting)` podlega limitowi delegacji (domyślnie 500 wierszy). Lista ma 318 pozycji.
- Power Apps (PC, polskie ustawienia): separatory `;` i `;;` zamiast `,` i `;`.
- Zmiana promptu oceny = nowa wersja (numer w nagłówku `Uwagi`).

## Zadania

- [x] Ocena 525 firm w Clay
- [x] Import 284 firm do `CompaniesProspecting` (GUID-y, SoftTyp znormalizowany)
- [x] Ekran `ProspectingInProgres` z kolumną Clay i panelem opinii
- [x] Instrukcja dla działu (Claude Docs) i prezentacja
- [x] Prompt do sita regułowego dla kolegów
- [ ] Stały import Clay → CRM (np. Power Automate) zamiast importu przez Claude w przeglądarce
- [ ] Ocena Clay jako osobne pole liczbowe w `CompaniesProspecting` (kolumna „Clay”) – filtrowanie i sortowanie bez parsowania `Uwagi`
- [ ] Wyciągnąć kluczowe pola oceny do osobnych kolumn w tabeli Clay („Add to column”)
- [ ] Sprawdzić zgodność prompta do sita z pierwszą listą 500 firm
- [ ] Podnieść limit delegacji / zmienić ładowanie `colProsp` przed kolejnymi importami
- [ ] Prompt oceny v1.2 na podstawie powodów zamknięcia firm
- [ ] Kontakty dla firm z oceną ≥ 7 (sprawdzić możliwości Clay)
- [ ] Zespół: zaprosić kolegów do workspace'u Clay (sprawdzić liczbę miejsc w planie)
- [ ] Kolejna paczka 500 firm z BizRaportu
- [ ] _[nowe zadanie]_
