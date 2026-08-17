import pandas as pd
import xlsxwriter

def create_excel():
    # Zdefiniowanie ścieżki do pliku
    file_path = "System_Kontroli_Jakosci.xlsx"

    # Tworzenie pliku Excel przy użyciu silnika xlsxwriter
    writer = pd.ExcelWriter(file_path, engine='xlsxwriter')
    workbook = writer.book

    # Formatowania
    header_format = workbook.add_format({
        'bold': True,
        'text_wrap': True,
        'valign': 'top',
        'fg_color': '#D7E4BC',
        'border': 1
    })

    date_format = workbook.add_format({'num_format': 'yyyy-mm-dd', 'border': 1})
    border_format = workbook.add_format({'border': 1})

    # 1. Arkusz: Słowniki (dla list rozwijanych)
    df_slowniki = pd.DataFrame({
        'Pracownicy': ['Jan Kowalski', 'Anna Nowak', 'Piotr Wiśniewski', 'Maria Wójcik', '', ''],
        'Maszyny': ['Wtryskarka 1', 'Wtryskarka 2', 'Prasa A', 'Prasa B', 'Frezarka CNC', 'Tokarka'],
        'Produkty': ['Detal A', 'Detal B', 'Element X', 'Element Y', 'Uszczelka', 'Pokrywa'],
        'Status Kontroli': ['Zgodny', 'Niezgodny', 'Do poprawki', '', '', ''],
        'Status Kalibracji': ['Ważna', 'Zbliża się', 'Po terminie', '', '', '']
    })
    df_slowniki.to_excel(writer, sheet_name='Słowniki', index=False)
    worksheet_slowniki = writer.sheets['Słowniki']
    for col_num, value in enumerate(df_slowniki.columns.values):
        worksheet_slowniki.write(0, col_num, value, header_format)
    worksheet_slowniki.set_column('A:E', 20)

    # 2. Arkusz: Rejestr Kontroli
    # Kolumny: ID, Data, Pracownik, Maszyna, Produkt, Wynik Pomiaru 1, Wynik Pomiaru 2, Status Kontroli, Uwagi
    df_rejestr = pd.DataFrame(columns=[
        'ID Kontroli', 'Data', 'Pracownik', 'Maszyna', 'Produkt',
        'Wynik Pomiaru 1', 'Wynik Pomiaru 2', 'Status Kontroli', 'Uwagi'
    ])
    df_rejestr.to_excel(writer, sheet_name='Rejestr_Kontroli', index=False)
    worksheet_rejestr = writer.sheets['Rejestr_Kontroli']
    for col_num, value in enumerate(df_rejestr.columns.values):
        worksheet_rejestr.write(0, col_num, value, header_format)
    worksheet_rejestr.set_column('A:I', 20)

    # Walidacja danych (listy rozwijane) w Rejestr_Kontroli
    worksheet_rejestr.data_validation('C2:C1000', {'validate': 'list', 'source': "=Słowniki!$A$2:$A$10"}) # Pracownik
    worksheet_rejestr.data_validation('D2:D1000', {'validate': 'list', 'source': "=Słowniki!$B$2:$B$10"}) # Maszyna
    worksheet_rejestr.data_validation('E2:E1000', {'validate': 'list', 'source': "=Słowniki!$C$2:$C$10"}) # Produkt
    worksheet_rejestr.data_validation('H2:H1000', {'validate': 'list', 'source': "=Słowniki!$D$2:$D$4"})  # Status Kontroli

    # 3. Arkusz: Rejestr Niezgodności
    # Kolumny: ID Niezgodności, ID Kontroli (powiązanie), Data Wykrycia, Opis Niezgodności, Działania Korygujące, Termin Realizacji, Osoba Odpowiedzialna, Status Zamknięcia
    df_niezgodnosci = pd.DataFrame(columns=[
        'ID Niezgodności', 'ID Kontroli', 'Data Wykrycia', 'Opis Niezgodności',
        'Działania Korygujące', 'Termin Realizacji', 'Osoba Odpowiedzialna', 'Status Zamknięcia'
    ])
    df_niezgodnosci.to_excel(writer, sheet_name='Rejestr_Niezgodnosci', index=False)
    worksheet_niezgodnosci = writer.sheets['Rejestr_Niezgodnosci']
    for col_num, value in enumerate(df_niezgodnosci.columns.values):
        worksheet_niezgodnosci.write(0, col_num, value, header_format)
    worksheet_niezgodnosci.set_column('A:H', 22)
    worksheet_niezgodnosci.data_validation('G2:G1000', {'validate': 'list', 'source': "=Słowniki!$A$2:$A$10"})
    worksheet_niezgodnosci.data_validation('H2:H1000', {'validate': 'list', 'source': ['Otwarte', 'Zamknięte']})

    # 4. Arkusz: Reklamacje
    # Kolumny: ID Reklamacji, Data Zgłoszenia, Klient/Dostawca, Produkt, Opis Wady, Decyzja, Data Zamknięcia
    df_reklamacje = pd.DataFrame(columns=[
        'ID Reklamacji', 'Data Zgłoszenia', 'Klient/Dostawca', 'Produkt',
        'Opis Wady', 'Decyzja', 'Data Zamknięcia'
    ])
    df_reklamacje.to_excel(writer, sheet_name='Reklamacje', index=False)
    worksheet_reklamacje = writer.sheets['Reklamacje']
    for col_num, value in enumerate(df_reklamacje.columns.values):
        worksheet_reklamacje.write(0, col_num, value, header_format)
    worksheet_reklamacje.set_column('A:G', 20)
    worksheet_reklamacje.data_validation('D2:D1000', {'validate': 'list', 'source': "=Słowniki!$C$2:$C$10"})

    # 5. Arkusz: Kalibracja
    # Kolumny: ID Sprzętu, Nazwa Przyrządu, Ostatnia Kalibracja, Częstotliwość (miesiące), Następna Kalibracja (formuła), Status (formuła)
    df_kalibracja = pd.DataFrame(columns=[
        'ID Sprzętu', 'Nazwa Przyrządu', 'Data Ostatniej Kalibracji', 'Częstotliwość (miesiące)',
        'Następna Kalibracja', 'Status Kalibracji'
    ])
    df_kalibracja.to_excel(writer, sheet_name='Kalibracja', index=False)
    worksheet_kalibracja = writer.sheets['Kalibracja']
    for col_num, value in enumerate(df_kalibracja.columns.values):
        worksheet_kalibracja.write(0, col_num, value, header_format)
    worksheet_kalibracja.set_column('A:F', 25)

    # Wpisujemy formuły dla Kalibracji na przykładowych wierszach (np. 100 wierszy)
    for row in range(2, 102):
        # Następna kalibracja = Ostatnia + (częstotliwość * 30 dni w uproszczeniu, albo EDATE jeśli xlsxwriter pozwala)
        worksheet_kalibracja.write_formula(f'E{row}', f'=IF(C{row}<>"", EDATE(C{row}, D{row}), "")')
        # Status = Jeśli Następna < DZIŚ() -> "Po terminie", Jeśli < DZIŚ()+30 -> "Zbliża się", "Ważna"
        worksheet_kalibracja.write_formula(f'F{row}', f'=IF(E{row}="", "", IF(E{row}<TODAY(), "Po terminie", IF(E{row}<TODAY()+30, "Zbliża się", "Ważna")))')

    # Warunkowe formatowanie dla Kalibracji
    red_format = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006'})
    yellow_format = workbook.add_format({'bg_color': '#FFEB9C', 'font_color': '#9C6500'})
    green_format = workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})

    worksheet_kalibracja.conditional_format('F2:F1000', {'type': 'cell', 'criteria': '==', 'value': '"Po terminie"', 'format': red_format})
    worksheet_kalibracja.conditional_format('F2:F1000', {'type': 'cell', 'criteria': '==', 'value': '"Zbliża się"', 'format': yellow_format})
    worksheet_kalibracja.conditional_format('F2:F1000', {'type': 'cell', 'criteria': '==', 'value': '"Ważna"', 'format': green_format})


    # 6. Arkusz: Raport_Protokol (Szablon do wydruku PDF)
    worksheet_raport = workbook.add_worksheet('Raport_Protokol')
    worksheet_raport.set_column('A:B', 25)
    worksheet_raport.set_column('C:D', 25)

    title_format = workbook.add_format({'bold': True, 'font_size': 16, 'align': 'center', 'valign': 'vcenter'})
    label_format = workbook.add_format({'bold': True, 'align': 'right', 'border': 1, 'bg_color': '#F2F2F2'})
    val_format = workbook.add_format({'align': 'left', 'border': 1})

    worksheet_raport.merge_range('A1:D2', 'Protokół Kontroli Jakości', title_format)

    worksheet_raport.write('A4', 'ID Kontroli:', label_format)
    worksheet_raport.write('B4', '', val_format) # Miejsce na ID do wyszukania
    worksheet_raport.write('A5', 'Data:', label_format)
    worksheet_raport.write_formula('B5', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 2, FALSE), "")', date_format)
    worksheet_raport.write('A6', 'Pracownik:', label_format)
    worksheet_raport.write_formula('B6', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 3, FALSE), "")', val_format)
    worksheet_raport.write('A7', 'Maszyna:', label_format)
    worksheet_raport.write_formula('B7', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 4, FALSE), "")', val_format)
    worksheet_raport.write('A8', 'Produkt:', label_format)
    worksheet_raport.write_formula('B8', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 5, FALSE), "")', val_format)

    worksheet_raport.write('C5', 'Wynik Pomiaru 1:', label_format)
    worksheet_raport.write_formula('D5', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 6, FALSE), "")', val_format)
    worksheet_raport.write('C6', 'Wynik Pomiaru 2:', label_format)
    worksheet_raport.write_formula('D6', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 7, FALSE), "")', val_format)
    worksheet_raport.write('C7', 'Status:', label_format)
    worksheet_raport.write_formula('D7', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 8, FALSE), "")', val_format)
    worksheet_raport.write('C8', 'Uwagi:', label_format)
    worksheet_raport.write_formula('D8', '=IFERROR(VLOOKUP(B4, Rejestr_Kontroli!A:I, 9, FALSE), "")', val_format)

    worksheet_raport.write('A11', 'Podpis kontrolera:', label_format)
    worksheet_raport.write('B11', '', val_format)

    # Zamknięcie pliku
    writer.close()
    print("Excel file created successfully.")

if __name__ == "__main__":
    create_excel()
