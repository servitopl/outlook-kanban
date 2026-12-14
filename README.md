# Outlook Kanban – Twoja tablica zadań w Outlooku

Dodatek do **nowego Outlooka dla Windows** (działa też w Outlooku w przeglądarce). Zadania z **Microsoft To Do / Outlooka** pokazuje jako:

- **Tablicę Kanban** z kolumnami Do zrobienia / W toku / Zrobione oraz **własnymi kolumnami**,
- **Macierz Eisenhowera** (Zrób teraz / Zaplanuj / Deleguj / Później),
- widoki **Dziś** i **Nadchodzące** w stylu Todoist.

Do zadań możesz dodawać **załączniki i zrzuty ekranu** (Ctrl+V), a z otwartego maila jednym kliknięciem zrobić zadanie razem z jego załącznikami.

Wszystkie dane zostają w Twoich zwykłych zadaniach To Do, więc zobaczysz je też w aplikacji To Do i na telefonie.

---

## Podgląd bez instalacji
Otwórz `taskpane.html` w przeglądarce (najlepiej przez lokalny serwer, np. `python -m http.server`). Dopóki w `config.js` nie ma Client ID, dodatek działa w **trybie demo** z przykładowymi zadaniami.

---

## Instalacja (ok. 20–30 minut, jednorazowo)

### Krok 1 – Wrzuć pliki na darmowy hosting (GitHub Pages)
Dodatki do Outlooka muszą być dostępne pod adresem `https://`.

1. Załóż darmowe konto na **github.com**.
2. Utwórz nowe repozytorium **publiczne** o nazwie `outlook-kanban`.
3. Wybierz **Add file → Upload files** i przeciągnij **całą zawartość** tego folderu (`taskpane.html`, `app.js`, `app.css`, `i18n.js`, `config.js`, `redirect.html`, `manifest.xml` oraz foldery `assets` i `vendor`) → **Commit**.
4. Wejdź w **Settings → Pages → Branch: `main` / `(root)` → Save**.
5. Po 1–2 minutach strona działa pod adresem: `https://TWOJA-NAZWA.github.io/outlook-kanban/taskpane.html` (zobaczysz tryb demo).

> W repozytorium nie ma żadnych haseł. Client ID z kroku 2 nie jest tajny.

### Krok 2 – Zarejestruj aplikację w Microsoft (logowanie do zadań)
1. Wejdź na **https://entra.microsoft.com** i zaloguj się swoim kontem Microsoft (tym samym co w Outlooku).
   - Jeśli zobaczysz komunikat, że nie masz katalogu (tenanta), załóż darmowe konto Azure na **azure.microsoft.com/free**. Utworzy ono katalog automatycznie. Rejestracja aplikacji jest bezpłatna.
2. **Aplikacje → Rejestracje aplikacji → Nowa rejestracja**:
   - Nazwa: `Outlook Kanban`
   - Obsługiwane typy kont: **Konta w dowolnym katalogu organizacyjnym oraz osobiste konta Microsoft**
   - Identyfikator URI przekierowania: platforma **Jednostronicowa aplikacja (SPA)**, adres:
     `https://TWOJA-NAZWA.github.io/outlook-kanban/redirect.html`
   - **Zarejestruj**
3. W aplikacji wybierz **Uwierzytelnianie → Dodaj identyfikator URI** (w sekcji SPA) i dopisz:
   `brk-multihub://TWOJA-NAZWA.github.io`
   (to pozwala dodatkowi logować się automatycznie kontem z Outlooka) → **Zapisz**.
4. **Uprawnienia interfejsu API → Dodaj uprawnienie → Microsoft Graph → Uprawnienia delegowane** i zaznacz:
   `User.Read`, `Tasks.ReadWrite`, `Mail.Read` → **Dodaj uprawnienia**.
5. Na stronie **Przegląd** skopiuj **Identyfikator aplikacji (klienta)**.
6. W GitHubie otwórz plik `config.js`, kliknij ołówek (edytuj) i wklej identyfikator zamiast `PASTE-YOUR-CLIENT-ID` → **Commit**.

### Krok 3 – Uzupełnij manifest
Otwórz `manifest.xml` w Notatniku. Użyj **Zamień wszystko**: `YOUR-GITHUB-USERNAME` → Twoja nazwa z GitHuba. Zapisz plik na dysku. Ten plik będzie potrzebny w kroku 4.

### Krok 4 – Zainstaluj dodatek w Outlooku
1. Wejdź w przeglądarce na **https://aka.ms/olksideload**. Możesz też w Outlooku wybrać **Plik → Informacje → Zarządzaj dodatkami**.
2. **Moje dodatki → Dodatki niestandardowe → Dodaj dodatek niestandardowy → Dodaj z pliku…** → wybierz `manifest.xml` → zainstaluj.
3. Otwórz dowolnego maila i kliknij **Aplikacje** (lub **…**) → **Kanban Board**. Przypnij panel 📌, żeby był otwarty cały czas.
   - Pojawienie się dodatku w Outlooku dla Windows może potrwać chwilę (czasem do kilku godzin).

**Większa tablica:** ten sam adres (`…/taskpane.html`) możesz otworzyć w zwykłej karcie przeglądarki i zalogować się. Dostajesz wtedy pełnoekranowy widok.

---

## Jak używać

### Szybkie dodawanie (jak w Todoist)
Wpisz jedno zdanie, a dodatek sam rozpozna szczegóły (po polsku albo po angielsku):

| Wpisz | Znaczenie |
|---|---|
| `dziś`, `jutro`, `pojutrze`, `pt`, `w piątek`, `20.12`, `za 3 dni`, `w przyszłym tygodniu` | termin |
| `15:00`, `o 9:30`, `3pm` | przypomnienie o tej godzinie |
| `!1` `!2` `!3` `!4` (albo `p1`…`p4`) | ćwiartka: Zrób teraz / Zaplanuj / Deleguj / Później |
| `!pilne`, `!ważne` | pilne / ważne |
| `#Praca` | lista To Do |
| `@klient` | etykieta (możesz dać kilka) |
| `codziennie`, `w dni robocze`, `co tydzień`, `co miesiąc`, `co rok` | powtarzanie |

Przykład: `Wysłać ofertę Kowalskiemu jutro 15:00 !1 #Praca @klient`

Skróty klawiszowe: **Q** przechodzi do szybkiego dodawania, **Esc** zamyka panel.

### Priorytety = macierz Eisenhowera
- **Ważne** to gwiazdka ★ zadania (ta sama co w To Do).
- **Pilne** to kategoria „Urgent”.
- Kliknij kolorowy znaczek priorytetu na karcie, żeby go zmienić, albo przeciągaj zadania w widoku **Macierz**.
- Nazwy ćwiartek zmienisz w ⚙ Ustawieniach.

### Kolumny
- **Do zrobienia / W toku / Zrobione** odpowiadają prawdziwemu statusowi zadania.
- **Własne kolumny** (⚙ → Kolumny tablicy) zapisują się jako kategoria `Board: nazwa`, więc synchronizują się z każdym urządzeniem. Kolumny możesz dodawać, zmieniać im nazwy i kolory, przesuwać i usuwać.

### Załączniki i zrzuty ekranu
- **Ctrl+V** przy otwartym zadaniu wkleja zrzut ekranu jako załącznik.
- **Ctrl+V** na tablicy tworzy nowe zadanie „Zrzut ekranu …” z obrazkiem.
- Pliki możesz **przeciągnąć** na kartę zadania albo do panelu szczegółów (do 25 MB na plik).
- **+ Zadanie z tego maila** tworzy zadanie z tematem i treścią maila oraz linkiem do niego, a do tego kopiuje załączniki maila.

### Zadania nadrzędne, podzadania, komentarze i osoby
- **Podzadania:** w szczegółach zadania, w sekcji **Podzadania**, wpisz nazwę (działa składnia szybkiego dodawania, np. `Zamówić krzesła pt !1`). Każde podzadanie to pełne zadanie z własnymi załącznikami, komentarzami, terminem, priorytetem i kolumną.
- Na tablicy podzadanie ma dopisek **↳ nazwa zadania nadrzędnego**, a zadanie nadrzędne pokazuje postęp **⊞ 2/5**.
- Istniejące zadanie podepniesz w polu **Zadanie nadrzędne**. Krok zamienisz w podzadanie przyciskiem **↗**.
- W ⚙ Ustawieniach możesz ukryć podzadania na tablicy i w macierzy, wtedy widać je tylko w zadaniu nadrzędnym.
- **Osoba:** wpisz, kto robi zadanie (👤 na karcie). W filtrze etykiet pojawi się filtr po osobie.
- **Komentarze:** wątek z datą i godziną.

Osoba i komentarze zapisują się na końcu notatek zadania, pod linią `──── Kanban ────`, więc widać je też w aplikacji To Do. Powiązanie z zadaniem nadrzędnym jest zapisane jako link w zadaniu („↑ nazwa”).

### Przenoszenie między listami
Zmień **Listę** w szczegółach zadania albo wybierz **📁 Przenieś do…** w menu karty (⋯ lub prawy przycisk myszy). Na nowej liście powstaje pełna kopia zadania: notatki, termin, przypomnienie, powtarzanie, priorytet, etykiety, kroki, załączniki i link do maila. Oryginał na starej liście dostaje status **Ukończone**, kategorię `Moved` i notatkę „→ Przeniesiono do listy: …”. Nic nie jest usuwane, a na tablicy oryginał się nie pokazuje.
Przeniesienie zadania z listy „Oflagowane wiadomości” oznacza flagę maila jako ukończoną.

### Wygląd i język
Przycisk ◐ albo ⚙ → Wygląd przełącza motyw: **Auto** (jak Outlook lub system), **Jasny** i **Ciemny**. Język: **Auto**, **Polski** albo **English**.

---

## Ograniczenia
- **Planner** nie jest dostępny dla osobistych kont Microsoft, więc dodatek obsługuje zadania To Do i oflagowane maile.
- Do listy „Oflagowane wiadomości” nie da się dodawać zadań ręcznie. Nowe zadania trafiają na listę domyślną.
- W nowym Outlooku panel dodatku otwiera się przy zaznaczonym mailu (to wymóg Outlooka). Po przypięciu zostaje otwarty.
- Ukończone zadania starsze niż 14 dni są ukryte. Zmienisz to w `config.js` (`doneDays`).

## Pliki
| Plik | Do czego |
|---|---|
| `manifest.xml` | instalacja dodatku w Outlooku |
| `taskpane.html`, `app.js`, `app.css` | aplikacja |
| `i18n.js` | teksty PL/EN |
| `config.js` | Twój Client ID i ustawienia |
| `redirect.html` | strona potrzebna do logowania |
| `vendor/msal-browser.min.js` | biblioteka logowania Microsoft (MSAL 3.30) |
