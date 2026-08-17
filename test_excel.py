import pandas as pd

def test_excel():
    file_path = "System_Kontroli_Jakosci.xlsx"
    xl = pd.ExcelFile(file_path)
    expected_sheets = ['Słowniki', 'Rejestr_Kontroli', 'Rejestr_Niezgodnosci', 'Reklamacje', 'Kalibracja', 'Raport_Protokol']

    for sheet in expected_sheets:
        assert sheet in xl.sheet_names, f"Missing sheet: {sheet}"

    print("All tests passed. Generated Excel file has the required sheets.")

if __name__ == "__main__":
    test_excel()
