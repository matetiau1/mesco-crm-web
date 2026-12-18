# Panel handlowca – specyfikacja funkcji do przeniesienia

> **Instrukcja dla agenta pracującego w tym repo**
>
> Ten plik opisuje działający „Panel handlowca MESco”. To samodzielna strona HTML zasilana danymi z list SharePoint witryny `CRMSystemPOC`. Masz go traktować jako **specyfikację porównawczą, nie jako kod do skopiowania**.
>
> 1. Najpierw przejrzyj obecny kod tego projektu i ustal, które z opisanych niżej funkcji już istnieją (nawet pod inną nazwą albo w innej formie).
> 2. Przygotuj krótką listę: **jest / jest częściowo (czego brakuje) / brak**. Pokaż ją użytkownikowi, **zanim cokolwiek zmienisz**.
> 3. Wdrażaj tylko pozycje „brak” i „częściowo”, w konwencjach tego repo (framework, styl, logowanie M365, dostęp do SharePoint, nazewnictwo). Nie przenoś stylów ani struktury HTML panelu, chyba że użytkownik o to poprosi.
> 4. Nie twórz nowych list ani kolumn SharePoint bez zgody użytkownika. Tam, gdzie spec wymaga zapisu stanu (sekcja 9), zaproponuj, gdzie go trzymać.
> 5. Reguły oznaczone **[DO WERYFIKACJI]** zostały odtworzone z danych, a nie z kodu źródłowego. Przed wdrożeniem potwierdź je z użytkownikiem.
>
> Język interfejsu: polski. Kwoty w EUR. Daty w formacie pl-PL.

---

## 1. Cel

Każdy handlowiec po otwarciu aplikacji widzi **swój** panel z:
- listą zadań wygenerowanych automatycznie z CRM, z priorytetem,
- własnymi zadaniami,
- szansami NB i odnowieniami TECS w bieżącym i następnym kwartale,
- swoimi aktywnymi klientami z datą ostatniego kontaktu i prasówką,
- swoją aktywnością na tle średniej zespołu,
- wynikami kwartalnymi swoimi i całego zespołu.

Kierownik widzi przegląd całego zespołu i może podejrzeć panel każdej osoby.

---

## 2. Role i rozpoznanie użytkownika

| Rola | Kto | Widoki |
|---|---|---|
| `mgr` | właściciel lub edytor aplikacji (u nas: uprawnienia kierownika) | „Zespół” (lista handlowców) + panel każdej osoby tylko do odczytu, z trybem testowym |
| `rep` | zalogowany użytkownik dopasowany do handlowca | „Mój panel” (edycja) + „Zespół” (karta zespołu) |
| `none` | konto niedopasowane do nikogo | tylko karta zespołu + komunikat diagnostyczny |

**Dopasowanie konta do handlowca** (`myRep`), w tej kolejności:
1. e-mail zalogowanego == e-mail handlowca z mapy `repEmails` (bez rozróżniania wielkości liter),
2. ta sama część lokalna e-maila (przed `@`),
3. część lokalna pasuje do wzorców imię/nazwisko po usunięciu polskich znaków (`ł→l`, bez diakrytyków): `imie-nazwisko`, `nazwisko-imie`, `inazwisko` (pierwsza litera imienia + nazwisko), `imienazwisko`, `nazwiskoimie`,
4. wyświetlana nazwa konta == imię i nazwisko handlowca (także w odwrotnej kolejności).

Handlowcy i ich e-maile (lista MEScoStaff):
`Mateusz Nowakowski`, `Łukasz Borgul`, `Jacek Maj`, `Grzegorz Woźniak`, `Przemysław Draga`, `Dawid Kukofka` → `{inicjał}{nazwisko}@mesco.com.pl`.
Na listach handlowcy są sortowani alfabetycznie po nazwisku (locale `pl`). Każdy ma stały kolor (paleta 6 kolorów, po indeksie).

Komunikat dla `none`: „Twoje konto nie jest przypisane do handlowca w CRM (lista MEScoStaff), więc widzisz tylko kartę zespołu. Panel widzi Cię jako: {email} · {nazwa}. Jeśli to Twoje konto handlowca, prześlij tę linijkę kierownikowi.”

---

## 3. Źródła danych

Listy SharePoint w `https://mescocompl.sharepoint.com/sites/CRMSystemPOC`:

| Klucz | Lista | Ścieżka |
|---|---|---|
| opps | Szanse sprzedaży | `/Lists/Szanse Sprzeday` (nazwa wewnętrzna `Opps`) |
| tecs | Opps_TECS | `/Lists/Opps_TECS` |
| lines | Oferty_TECS (pozycje, w tym TechPool) | `/Lists/Oferty_TECS` |
| companies | Firmy / Companies | `/Lists/Firmy` |
| leady | Leady | `/Lists/Leady` |
| notes | Notes (aktywności) | – |
| contacts | Contacts | – |

Link do rekordu: `{SPHOST}{ścieżka listy}/DispForm.aspx?ID={id}`.

Ważne pola (nazwy wewnętrzne):
- **Opps**: `Id, IdentyfikatorCompanies, Firma, Status1` (`Aktywny` / `Zamknięty wygrany` / `Zamknięty przegrany`), `Etap1, Warto_x015b__x0107_wEUR, Dataotwarcia, Created, ClosedDate, Rzeczywistadatazamkni_x0119_cia, Spodziewanezamkni_x0119_cie, Modified, Rodzajbiznesu` (`New Business` / `New Logo` / …), `meddicM, meddicE, meddicDc, meddicDp, meddicI, meddicC, OpiekunOppsa`.
- **Opps_TECS**: `Id, TECSGUID, IdentyfikatorCompanies, Etap1, TP` (flaga TechPool), `Warto_x015b__x0107_, Pocz_x0105_tek_TECS, Koniec_TECS, Opiekun`.
- **Oferty_TECS**: `Id, IdentyfikatorTECS, IdentyfikatorCompanies, FirmaIDofertaTECS, ProducID, Liczba_licencji, TPValue, TP, TECSOppsIDoferta, Pocz_x0105_tek_TECS, Koniec_TECS`.

Etapy szans (kolejność): `Pierwszy kontakt, Discovery, Spotkanie techniczne, Demo/Benchmark, Oferta, Rewizja oferty, Decyzja, Wdrożenie/Realizacja`.
Etapy TECS: `Przygotowanie oferty, Oferta wysłana, Demo, Zamówione, Wystawiona faktura, Rezygnacja z TECS`.

Dane w panelu odświeża się raz w tygodniu (piątek 8:30), a ich stan pokazuje data `asOf`. Jeżeli w tym projekcie dane są czytane z SharePoint na żywo, wszystkie wyliczenia z sekcji 4–8 trzeba robić po stronie klienta.

---

## 4. Lista „Do zrobienia” (zadania automatyczne)

Zadania są budowane dla handlowca z poniższych źródeł i **sortowane malejąco po `pri`**. Domyślnie widać 10 najważniejszych, a przycisk „Pokaż wszystkie (N)” rozwija listę.

Dodatek za wartość: `vb(v) = min(25, v / 20000)` (EUR).
`dd(data)` = liczba dni od dziś do daty (ujemna, gdy data minęła).

| Rodzaj (`k`) | Etykieta / kolor | Kiedy powstaje | `pri` | Treść | Sugerowane działanie |
|---|---|---|---|---|---|
| `tp` | TechPool / czerwony | pula TechPool handlowca kończy się za 0–90 dni i **nie ma szansy NB** (sekcja 8) | `(daysLeft ≤ 30 ? 85 : 60) + vb(tpVal)` | „TechPool kończy się {data} (za X dni), brak szansy New Business” | „Sprawdź zużycie licencji z puli, umów przegląd i otwórz szansę NB przed końcem puli.” + link CRM |
| `renew` | Odnowienie TECS / niebieski | pozycja z listy `renew` | `(dd(start) ≤ 14 ? 80 : 55) + vb(v)` | start w przyszłości: „TECS startuje {data} (za X dni), etap: …”; start minął: „TECS miał wystartować {data} (X dni temu), etap: …” | etap `Przygotowanie oferty` → „Wyślij ofertę odnowienia i zaktualizuj etap w CRM.”; inny → „Dopytaj o decyzję i zamówienie; zaktualizuj etap w CRM.” |
| `lead` | Lead / żółty | otwarty lead bez zaplanowanego follow-upu i bez reakcji od ponad **14 dni** | `(śmieć ? 30 : 70) + min(15, dni/4) + vb(v)` | „Lead ({źródło}) bez reakcji od X dni, status: …” | efekt `Śmieć` lub `Stracony/konkurencja` → „Lead oznaczony jako „…” – zamknij go w CRM.”; inaczej → „Skontaktuj się i wpisz follow-up albo zamknij lead.” |
| `tecsfu` | Follow-up TECS / żółty | pozycja TECS z minioną datą follow-upu | `65 + vb(v)` | „Follow-up TECS z {data} zaległy, etap: …” | „Zadzwoń lub napisz i ustaw nową datę follow-upu.” |
| `overdue` | Szansa po terminie / czerwony | aktywna szansa ze spodziewaną datą zamknięcia w przeszłości | `50 + vb(v)` | „Data zamknięcia minęła {data}, etap: …” | „Zamknij szansę albo przesuń datę zamknięcia na realną.” |
| `stale` | Szansa bez ruchu / żółty | aktywna szansa bez ruchu > 30 dni (pomiń, jeśli ta firma ma już zadanie `overdue`) | `40 + min(10, dni/10) + vb(v)` | „Szansa bez ruchu od X dni, etap: …” | „Ustal następny krok z klientem i dodaj notatkę.” |
| `fu` | Follow-upy / szary | jedno zbiorcze zadanie, gdy `fuOverdue > 0` | `35 + min(20, fuOverdue)` | „N zaległych follow-upów w notatkach” | „Przejrzyj notatki z datą follow-up w przeszłości: odhacz zrobione albo zaplanuj kontakt.” |
| `negl` | Klient bez kontaktu / szary | 5 pierwszych z listy `neglected` | `25 + (brak notatek ? 5 : min(10, dni/60))` | „Klient bez kontaktu od X dni” / „Klient bez żadnej notatki w CRM” | „Krótki telefon lub mail: co słychać, jakie plany, licencje.” |

ID zadania musi być stabilne między odświeżeniami danych. Wzór: prefiks + slug firmy + ewentualnie data, np. `tp-{firma}-{koniec}`, `rn-{firma}-{start}`, `ld-{firma}`, `tf-{firma}-{data}`, `od-{firma}-{data}`, `st-{firma}`, `fu`, `ng-{firma}`. Slug: małe litery, `ł→l`, bez diakrytyków, ciągi znaków spoza `[a-z0-9]` zamienione na `-`, maksymalnie 40 znaków.

### Definicje list źródłowych

- **stale**: aktywne szanse handlowca (opiekun szansy) bez ruchu od ponad 30 dni. Ruch = edycja szansy albo notatka na firmie. Sortowanie od największej wartości, maksymalnie 15. Pola: firma, wartość EUR, etap, dni bez ruchu.
- **overdue**: aktywne szanse z `Spodziewanezamknięcie` < dziś. Pola: firma, wartość, etap, termin.
- **neglected**: firmy ze statusem `Klient`, których opiekunem jest handlowiec, bez żadnej notatki od ponad 90 dni (albo bez notatek w ogóle → `null`). Maksymalnie 15, od najdłuższego braku kontaktu.
- **leads**: otwarte leady z listy Leady (status `Nowy` lub `Otwarty`) przypisane do handlowca. Pola: firma, status, dni bez reakcji, data planowanego follow-upu (jeśli jest, zadanie nie powstaje), efekt, źródło, wartość. Reakcja = data leada, wykonany follow-up albo notatka na kontakcie.
- **tecsFu**: pozycje Opps_TECS handlowca z datą follow-upu w przeszłości, w etapie otwartym. Pola: firma, wartość, etap, data follow-upu. **[DO WERYFIKACJI: nazwa kolumny z datą follow-upu]**
- **renew**: pozycje Opps_TECS (bez TechPooli) w etapie otwartym (`Przygotowanie oferty` / `Oferta wysłana` / `Demo`) z bliską datą `Początek TECS`. Pola: firma, wartość, etap, data startu. **[DO WERYFIKACJI: okno czasowe – w danych są pozycje ze startem do ok. miesiąca wstecz]**
- **fuOverdue**: liczba notatek z datą follow-upu w przeszłości, nieodhaczonych i bez późniejszego kontaktu z firmą.

---

## 5. Stan zadań automatycznych (akcje handlowca)

Przy każdym zadaniu są trzy przyciski:
- **Zrobione** → `{st:"done", at: now}`
- **Za tydzień** → `{st:"later", at: now, until: dziś + 7 dni}`
- **Nie dotyczy** → `{st:"nd", at: now}`. Kierownik widzi to w statystykach, bo częste „nie dotyczy” sygnalizuje złą regułę albo nieaktualne dane.

Widoczność zadania:
- brak stanu → widoczne,
- `later` → ukryte do `until` włącznie, potem znowu widoczne,
- `nd` → ukryte na stałe,
- `done` → ukryte, ale **jeśli data danych `asOf` jest późniejsza niż `at + 3 dni`, a CRM nadal generuje to zadanie, wraca** z czerwonym dopiskiem: „Oznaczone jako zrobione {data}, ale CRM nadal to pokazuje – zaktualizuj wpis.”

Zadania znikają same, gdy po aktualizacji CRM problem przestaje istnieć (bo przestają być generowane).

Pod listą jest licznik: „N otwartych · M odłożonych lub zrobionych · zrobione w 7 dni: K” oraz przycisk „Przywróć odłożone i „nie dotyczy”” (usuwa wszystkie stany inne niż `done`).

Sprzątanie: stany starsze niż 120 dni są usuwane przy zapisie.

---

## 6. Moje zadania (własne)

Formularz: **Co trzeba zrobić** (wymagane, maks. 200 znaków), **Firma** (opcjonalnie, 80), **Termin** (data), **Notatka** (opcjonalnie, 300). Przyciski: „Dodaj zadanie”, a w trybie edycji „Zapisz zmiany” i „Anuluj”.

Wpis: `{id, t, firma, due, n, at, upd, done: null | ISO}`.
- Otwarte są sortowane po terminie rosnąco (bez terminu na końcu). Termin po dacie dzisiejszej jest czerwony i pogrubiony.
- Zrobione w ostatnich 14 dniach widać przekreślone pod otwartymi.
- Akcje: Zrobione / Edytuj / Usuń, a dla zrobionych Przywróć / Usuń.
- Zielony chip „Moje”.
- Sprzątanie: zrobione starsze niż 90 dni są usuwane, maksymalnie 200 wpisów.
- Widzą je handlowiec i kierownik (kierownik tylko do odczytu).

---

## 7. Sekcje wynikowe panelu

### 7.1 Szanse i odnowienia w kwartale
Przełączniki: **Bieżący kwartał / Następny kwartał** oraz **Wszystko / New Business / Renewal**. Obok zakres dat kwartału.

Wiersze:
- **NB** (Rodzaj biznesu `New Business` lub `New Logo`): wygrane i przegrane zamknięte w kwartale + aktywne ze spodziewaną datą zamknięcia w kwartale. W bieżącym kwartale także aktywne **po terminie**. Status: `Wygrana` (zielony) / `Przegrana` (czerwony) / `Aktywna · {etap}` (niebieski). Rodzaj: „New Logo” albo „New Business”.
- **Renewal** (Opps_TECS bez TechPooli): pozycje z `Początek TECS` w kwartale. W bieżącym kwartale także otwarte oferty z poprzedniego kwartału. Status = etap TECS; `Zamówione` / `Wystawiona faktura` = wygrana, `Rezygnacja z TECS` = przegrana, reszta = otwarte. „Data zamknięcia” = data startu TECS.

Sortowanie po dacie rosnąco, przy tej samej dacie po wartości malejąco. Otwarte z datą < dziś są oznaczone czerwonym „· po terminie”.
Nad tabelą 3 kafle: **Wygrane / zamówione** (suma, liczba pozycji), **Otwarte** (suma, liczba, w tym po terminie: liczba i kwota w czerwieni), **Przegrane / rezygnacje**.
Odmiana: 1 pozycja / 2–4 pozycje (z wyjątkiem 12–14) / pozostałe: pozycji.

### 7.2 Moi klienci
Aktywny klient = status firmy `Klient`, `GSS` albo `Bez TECS` **oraz** (TECS zamówiony w ostatnich 12 miesiącach, bez TechPooli, **lub** wygrane szanse New Business / New Logo w ostatnich 12 miesiącach). Opiekun = opiekun firmy w Companies. Kolejność według sumy TECS + NB.

Kolumny:
1. **#**
2. **Klient**: nazwa pogrubiona, pod nią miasto · branża · status (gdy inny niż „Klient”),
3. **TECS 12 mies.**: kwota, pod nią „do {data}” albo czerwone „skończył się {data}” (koniec TECS),
4. **NB wygrane 12 mies.**: kwota, pod nią „N szans · otwarte {kwota}”,
5. **Ostatni kontakt**: chip z kolorem (zielony ≤ 30 dni, żółty ≤ 90, czerwony > 90 lub brak) i tekstem „{data} · X dni temu”, pod spodem typ wpisu · kto → osoba kontaktowa oraz treść notatki. **Masowe wysyłki są pomijane** (MESsenger, mailingi do wielu firm tego samego dnia) i pokazywane osobno jako „Ostatnia wysyłka: {data} ({pierwsze 50 znaków})”. Gdy brak indywidualnej notatki: „W CRM nie ma żadnej indywidualnej notatki – tylko wysyłki”.
6. **Prasówka** (osobny zbiór danych, klucz = GUID firmy): lista newsów (data, źródło, tytuł z linkiem, streszczenie; dopisek „starsza informacja”, gdy data jest sprzed 2026-01-01), opcjonalny blok „Z LinkedIn” (posty, oferty pracy), blok „Rekrutacje”, blok „Wątek do rozmowy” (sugestia). Gdy nic nie ma: „Brak świeżych informacji w publicznych źródłach.” albo „Prasówka jeszcze nie zebrana.”

Stopka: „„Ostatni kontakt” pomija masowe wysyłki… Kolor: zielony do 30 dni, żółty do 90, czerwony powyżej 90 dni albo brak kontaktu. „Wątek do rozmowy” to sugestia, nie informacja ze źródła.”

### 7.3 Moja aktywność
Okres wybierany globalnie przyciskami **30 dni / 90 dni / 180 dni / 12 mies.** (wybór zapamiętany lokalnie). Pięć kafli, każdy z dopiskiem „średnia zespołu: X”:
- **Aktywności w CRM**: liczba wpisów w Notes autora + „{x,x} / tydzień”,
- **Spotkania i dema**: F2F + online + demo, z rozbiciem,
- **Nowe szanse**: liczba + wartość EUR,
- **Wygrane**: wartość + „N wygr. / M przegr.”,
- **Nowe kontakty i firmy**: nowe kontakty + „N nowych firm · M leadów”.

Typy aktywności liczone z Notes: telefon, mail, spotkanie F2F, spotkanie online, demo, oferta, LinkedIn, inne.

### 7.4 Wyniki kwartalne (handlowca i zespołu)
Rok obrotowy od **1 listopada** (FY2027 Q1 = 1 listopada 2026 – 31 stycznia 2027). Pięć kafli:
1. **Zamknięte NB · {kwartał}**: suma, liczba, rozbicie NB / New Logo, poprzedni kwartał,
2. **Zamknięte TECS · {kwartał}**: suma, liczba zamówień, poprzedni kwartał,
3. **Otwarte NB do zamknięcia w Qx**: suma, liczba, rozbicie, „w tym po terminie: N” (czerwone, gdy > 0),
4. **Otwarte TECS w Qx**: suma, „N ofert ze startem w kwartale”,
5. **Pipeline NB · {następny kwartał}**: suma, liczba, rozbicie + TECS na następny kwartał.

Definicje (pokazywane w rozwijanym „Jak liczone są wyniki kwartalne”):
- NB = Rodzaj biznesu `New Business` + `New Logo`.
- Zamknięte = `Zamknięty wygrany` z datą zamknięcia w kwartale (`ClosedDate` → `Rzeczywista data zamknięcia` → `Spodziewane zamknięcie`).
- Otwarte do zamknięcia = aktywne ze spodziewaną datą zamknięcia ≤ koniec kwartału (także po terminie).
- Pipeline na następny kwartał = aktywne ze spodziewaną datą zamknięcia w następnym kwartale.
- TECS zamknięte = `Zamówione` lub `Wystawiona faktura` z `Początek TECS` w kwartale (bez TechPooli). TECS otwarte = `Przygotowanie oferty` lub `Oferta wysłana` z `Początek TECS` w kwartale.
- Uwaga: daty przegranych nie są uzupełniane w CRM, więc dla przegranych jako datę zamknięcia przyjmuje się `Rzeczywista data zamknięcia` albo `Modified`.

---

## 8. TechPool – minimum potrzebne do zadań `tp`

Pula = grupa pozycji Oferty_TECS z `TP = 1` lub `TPValue > 0`, zgrupowanych po `IdentyfikatorTECS` (powiązanie z Opps_TECS przez `TECSGUID`).
- `tpVal` = suma `TPValue`, `lic` = suma `Liczba_licencji`,
- `owner` = opiekun rekordu Opps_TECS, `start` / `end` = `Początek_TECS` / `Koniec_TECS` z TECS (albo z pierwszej pozycji),
- `daysLeft` = dni od dziś do `end`,
- **`hasNB`** = na tym samym koncie (`IdentyfikatorCompanies`) istnieje szansa z Rodzajem biznesu `New Business` o statusie `Aktywny` albo `Zamknięty wygrany`, otwarta najwcześniej **30 dni przed startem puli**.

Zadanie `tp` powstaje, gdy `owner == handlowiec && !hasNB && 0 ≤ daysLeft ≤ 90`.

---

## 9. Trwałość stanu (do zaprojektowania w tym repo)

Panel zapisuje jeden dokument na użytkownika:
```json
{
  "rep": "Imię Nazwisko",
  "items": { "<taskId>": { "st": "done|later|nd", "at": "ISO", "until": "YYYY-MM-DD?" } },
  "own":   [ { "id": "o…", "t": "…", "firma": "…", "due": "YYYY-MM-DD", "n": "…", "at": "ISO", "upd": "ISO", "done": null } ],
  "upd": "ISO"
}
```
- Zapis z opóźnieniem 500 ms po zmianie.
- Handlowiec może czytać i zapisywać tylko swój dokument. Kierownik może czytać wszystkie.
- Gdy zapis się nie uda: „Brak uprawnień do zapisu – poproś kierownika o dostęp” albo „Nie zapisano – spróbuj ponownie.”
- Bez magazynu: działa w pamięci z komunikatem „Zmiany zapisują się tylko w tym oknie.”

Propozycja dla tego projektu: lista SharePoint `PanelHandlowca` (kolumny: `UserId`, `Rep`, `Json`, `Modified`) albo dwie listy (`PanelZadaniaStan`, `PanelMojeZadania`). **Zapytaj użytkownika, zanim utworzysz którąkolwiek z nich.**

---

## 10. Widok kierownika

**Lista zespołu**: nagłówek „Panel handlowca · widok kierownika / Zadania i wyniki kwartału”, kafle wyników zespołu (7.4), tabela handlowców z kolumnami:
`Handlowiec | NB zamknięte | TECS zamknięte | NB otwarte w kw. | Po terminie | Pipeline nast. kw. | Aktywności ({okres}) | Spotkania ({okres}) | Zadania otwarte | Zrobione 7 dni | Wróciły | Nie dotyczy | Aktywność w panelu`.
- „Wróciły” = zadania `done`, które wróciły (sekcja 5).
- „Aktywność w panelu” = data ostatniego zapisu dokumentu handlowca albo „jeszcze nie otwierał”.
- Kliknięcie wiersza otwiera panel handlowca.

**Panel handlowca u kierownika**: link „← Wszyscy handlowcy”, panel tylko do odczytu (bez przycisków i formularza), nagłówek „Podgląd panelu handlowca”. Przycisk **„Wypróbuj przyciski (bez zapisu)”** włącza tryb testowy: przyciski działają na lokalnej kopii stanu i nic nie zapisują. Widać wtedy chip „Tryb testowy – kliknięcia nie zapisują się i nie zmieniają panelu handlowca”.

**Karta zespołu** (dla handlowca w zakładce „Zespół” i dla `none`): kafle wyników zespołu + tabela `Handlowiec | NB zamknięte | TECS zamknięte | NB otwarte w kw. | Pipeline nast. kw. | Aktywności | Spotkania | Nowe szanse`. Wiersz zalogowanego jest wyróżniony i ma dopisek „(Ty)”. Bez zadań, klientów i szans innych osób.

---

## 11. Formatowanie

- EUR: ≥ 1 mln → „1,23 mln €”, ≥ 1000 → „262 tys. €”, inaczej „950 €”, brak → „–”.
- Liczby z przecinkiem dziesiętnym (`11,8`).
- Daty krótkie „17 gru”, pełne z rokiem „17 gru 2026”, znacznik czasu `pl-PL` z godziną.
- W nagłówku: „CRM MESco · stan na {asOf}” oraz „Dane z CRM odświeżane w każdy piątek o 8:30” (dostosuj, jeśli tu dane są na żywo).

---

## 12. Prasówka — zbieranie i wyświetlanie (zaktualizowane 2026-12-18)

Status: **wdrożone i przetestowane na żywo** (patrz `app.js` zakładka Dashboard → „Moi klienci", oraz `tools/prasowka/`).

### 12.1 Dane klientów (`Panel/klienci.json`)
Generowane przez samą apkę: przycisk **„Odśwież listę klientów (do prasówki)"** w „Moi klienci", dostępny dla każdego handlowca (`ME.staff`). Zapisuje pełną, globalną listę aktywnych klientów firmy (nie tylko klientów klikającego) do biblioteki dokumentów `Dokumenty` witryny `CRMSystemPOC`, folder `Panel/` — przez istniejący już scope MSAL `Sites.ReadWrite.All` (bez zmian w Entra, bez nowych uprawnień). Format i reguła „aktywny klient" — patrz `prasowka-format.md`.

### 12.2 Format plików
Pełny opis pól (`newsy`, `rekrutacje`, `watekDoRozmowy`, klucz = GUID firmy) w osobnym pliku `prasowka-format.md`, żeby nie dublować go tutaj.

### 12.3 Wyświetlanie w apce
Kolumna **Prasówka** w „Moi klienci" czyta `Panel/prasowka.json` przez Graph (ten sam scope). Brak pliku → „Prasówka jeszcze nie zebrana.” Brak wpisu dla firmy → „Brak świeżych informacji w publicznych źródłach.” Dopisek „starsza informacja” dla newsów sprzed 2026-01-01. Blok „Z LinkedIn” pominięty (12.5).

### 12.4 Zbieranie (research)

**Wariant podstawowy — zaplanowane zadanie Claude w chmurze przez konektor Microsoft 365.** Konektor jest podłączony w organizacji claude.ai (zgoda admina Entra, konto `mnowakowski@mesco.com.pl`), z uprawnieniami Graph delegowanymi `Files.ReadWrite.All` (odczyt/zapis plików bibliotek SharePoint/OneDrive) i `Sites.Read.All`. Narzędzia konektora działają **tylko na plikach** (nie na elementach list SharePoint): `read_resource`, `sharepoint_upload_file`, `sharepoint_update_file` (z `ifVersion` — nie nadpisuje pliku zmienionego w międzyczasie), `sharepoint_search`, `copy`, `move`, `rename`, `delete`, `create_folder`. Działa wyłącznie w claude.ai (rozmowy, zaplanowane zadania, artifacty przez `claude.use("mcp")`) — **nie w `mesco-crm-web` na GitHub Pages**, która dalej używa tylko MSAL/Graph jak dotąd.

Identyfikatory witryny `CRMSystemPOC` (do skonfigurowania zaplanowanego zadania w Claude):
- Site ID: `mescocompl.sharepoint.com,3e719546-466d-4f0c-9082-021126b9ae51,68fc530a-07f6-44b9-a675-b10835032a59`
- Biblioteka dokumentów `Dokumenty` (domyślna, ta sama co używa apka): driveId `b!RpVxPm1GDE-QggIRJrmuUQpT_Gj2B7lEpnWxCDUDKln_uvyTnGAETIqulCU6mI1H`
- Folder `Panel/` już istnieje (utworzony automatycznie przy pierwszym zapisie z poziomu `tools/prasowka/panel_sync.py`).

Zaplanowane zadanie zakłada i uruchamia Mateusz bezpośrednio w Claude — **nie jest to kod tej aplikacji**.

**Wariant zapasowy — lokalnie, ręcznie, per handlowiec.** `tools/prasowka/panel_sync.py` (device code flow, ten sam client ID co webowy CRM `7277cae3-…`, wymaga jednorazowo „Allow public client flows" = Enabled w Entra — już włączone). Każdy handlowiec może odpalić to u siebie, swoim kontem M365 i swoim kontem Claude, i poprosić swojego Claude o research dla swoich klientów (filtr po `opiekun`). `push` scala po GUID-zie firmy z tym, co już jest w SharePoincie — nie nadpisuje cudzej pracy. **Przetestowane na żywo**: pull 56 firm, push + ponowny push (scalenie bez duplikatów), research i zapis dla 5 przykładowych firm (MARANI, Izomax, Nidec — z realnymi źródłami; PMI, Plasticon — bez potwierdzonych danych, świadomie puste).

### 12.5 Poza zakresem (na razie)
Blok „Z LinkedIn” w prasówce — pomijamy.

---

## 13. Poza zakresem

Panel zawiera kod widoków, które są wyłączone i niedostępne z interfejsu: ranking performance ze scoringiem i profilami (Hunter / Farmer / Key Account / Edukacja), heatmapa realizacji celów, analiza leady → szanse z rozbieżnościami, pełny moduł TechPool z oceną A–D, TOP 10 klientów z odświeżaniem z LinkedIn, agenda 1:1, historia zmian. **Nie wdrażaj ich na podstawie tego pliku.** Jeśli użytkownik będzie ich chciał, dostarczy osobną specyfikację.
