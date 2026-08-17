# System Kontroli Jakości (Excel/VBA)

Rozbudowany arkusz przeznaczony dla małych zakładów produkcyjnych. Umożliwia kompleksowe zarządzanie kontrolą jakości.

## Możliwości
*   **Rejestrowanie kontroli jakości:** W arkuszu `Rejestr_Kontroli`.
*   **Obsługa niezgodności:** W arkuszu `Rejestr_Niezgodnosci`.
*   **Tworzenie raportów i reklamacji:** W arkuszu `Reklamacje`.
*   **Śledzenie działań korygujących:** Zintegrowane z rejestrem niezgodności.
*   **Monitorowanie terminów kalibracji:** W arkuszu `Kalibracja`, gdzie specjalne formuły i warunkowe formatowanie (zielony, żółty, czerwony) informują o zbliżających się lub przekroczonych terminach.
*   **Generowanie protokołów PDF:** W arkuszu `Raport_Protokol` (wymaga użycia makra).
*   **Filtrowanie wyników:** Z użyciem makr VBA filtruj wyniki w `Rejestr_Kontroli` m.in. według pracownika, maszyny czy produktu.

## Jak zacząć?

1.  Otwórz wygenerowany plik `System_Kontroli_Jakosci.xlsx`.
2.  Uzupełnij `Słowniki` w pierwszym arkuszu - na nich opierają się wszystkie listy rozwijane w systemie.
3.  Zapisz plik jako skoroszyt obsługujący makra (np. `System_Kontroli_Jakosci.xlsm`).

## Instalacja makr VBA
Aby móc generować protokoły PDF oraz wygodnie filtrować dane, należy zaimportować dostarczony moduł VBA:
1. W otwartym pliku Excela wciśnij skrót klawiszowy `Alt + F11`, co otworzy edytor VBA.
2. Z górnego menu wybierz `File` -> `Import File...` (lub `Plik` -> `Importuj plik...`).
3. Wybierz załączony do projektu plik `Modul_VBA.bas`.
4. Po zaimportowaniu makr pamiętaj, by zapisać plik w formacie `.xlsm`.

### Używanie makr
- Makro `EksportujDoPDF` pozwala stworzyć dokument PDF na podstawie bieżącego ID Kontroli wpisanego w arkuszu `Raport_Protokol`.
- Makro `FiltrujRejestrKontroli` wywoła okienka (InputBox) pozwalające łatwo nałożyć filtry na listę wpisów kontroli jakości.
- Makro `WylaczFiltry` resetuje wszystkie zastosowane filtry na zakładce `Rejestr_Kontroli`.
