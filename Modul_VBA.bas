Attribute VB_Name = "Modul_VBA"
Option Explicit

' -------------------------------------------------------------------------
' Makro: EksportujDoPDF
' -------------------------------------------------------------------------
' To makro generuje plik PDF na podstawie arkusza Raport_Protokol.
' Można je przypisać do przycisku w arkuszu "Raport_Protokol".
' -------------------------------------------------------------------------
Sub EksportujDoPDF()
    Dim wsRaport As Worksheet
    Dim sciezkaPDF As String
    Dim idKontroli As String

    ' Ustawiamy arkusz na Raport_Protokol
    On Error Resume Next
    Set wsRaport = ThisWorkbook.Sheets("Raport_Protokol")
    On Error GoTo 0

    If wsRaport Is Nothing Then
        MsgBox "Nie znaleziono arkusza 'Raport_Protokol'.", vbCritical
        Exit Sub
    End If

    ' Pobranie ID kontroli z komórki B4
    idKontroli = wsRaport.Range("B4").Value

    If idKontroli = "" Then
        MsgBox "Wprowadź ID Kontroli w komórce B4 przed wygenerowaniem PDF.", vbExclamation
        Exit Sub
    End If

    ' Tworzenie ścieżki do zapisu w tym samym folderze, w którym znajduje się skoroszyt
    sciezkaPDF = ThisWorkbook.Path & "\Protokol_" & idKontroli & ".pdf"

    ' Eksport do PDF
    On Error GoTo BladEksportu
    wsRaport.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=sciezkaPDF, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True

    MsgBox "Protokół został zapisany do PDF:" & vbCrLf & sciezkaPDF, vbInformation
    Exit Sub

BladEksportu:
    MsgBox "Wystąpił błąd podczas generowania pliku PDF. Sprawdź, czy plik nie jest już otwarty.", vbCritical
End Sub

' -------------------------------------------------------------------------
' Makro: FiltrujRejestrKontroli
' -------------------------------------------------------------------------
' Zaawansowany filtr pozwalający filtrować "Rejestr_Kontroli"
' według kryteriów: Pracownik, Maszyna, Produkt.
' Można stworzyć interfejs w osobnym arkuszu z parametrami, a potem
' wywołać to makro. Tutaj przykład dla filtrów w komórkach (można dostosować).
' -------------------------------------------------------------------------
Sub FiltrujRejestrKontroli()
    Dim ws As Worksheet
    Dim rng As Range

    ' Ustawiamy arkusz
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Rejestr_Kontroli")
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Nie znaleziono arkusza 'Rejestr_Kontroli'.", vbCritical
        Exit Sub
    End If

    ' Włączamy AutoFilter, jeśli jest wyłączony
    If ws.AutoFilterMode = False Then
        ' Przypuszczamy, że dane zaczynają się od wiersza 1
        ws.Range("A1:I1").AutoFilter
    Else
        ' Czyścimy poprzednie filtry
        If ws.FilterMode Then
            ws.ShowAllData
        End If
    End If

    ' Pobieranie zakresu z danymi
    Set rng = ws.Range("A1").CurrentRegion

    ' Przykład użycia: Użytkownik wpisał kryteria w jakimś arkuszu konfiguracyjnym
    ' Poniżej używamy InputBoxów dla prostoty użycia (lub można podpiąć pod komórki).

    Dim krytData As String
    Dim krytPracownik As String
    Dim krytMaszyna As String
    Dim krytProdukt As String

    krytData = InputBox("Podaj datę do filtrowania (zostaw puste, by zignorować). Format rrrr-mm-dd:", "Filtr - Data")
    krytPracownik = InputBox("Podaj nazwisko pracownika do filtrowania (zostaw puste, by zignorować):", "Filtr - Pracownik")
    krytMaszyna = InputBox("Podaj maszynę do filtrowania (zostaw puste, by zignorować):", "Filtr - Maszyna")
    krytProdukt = InputBox("Podaj produkt do filtrowania (zostaw puste, by zignorować):", "Filtr - Produkt")

    ' Aplikacja filtrów
    If krytData <> "" Then
        rng.AutoFilter Field:=2, Criteria1:=krytData
    End If

    If krytPracownik <> "" Then
        rng.AutoFilter Field:=3, Criteria1:=krytPracownik
    End If

    If krytMaszyna <> "" Then
        rng.AutoFilter Field:=4, Criteria1:=krytMaszyna
    End If

    If krytProdukt <> "" Then
        rng.AutoFilter Field:=5, Criteria1:=krytProdukt
    End If

    MsgBox "Zastosowano filtry.", vbInformation
End Sub

' -------------------------------------------------------------------------
' Makro: WylaczFiltry
' -------------------------------------------------------------------------
' Wyłącza wszystkie filtry w Rejestr_Kontroli.
' -------------------------------------------------------------------------
Sub WylaczFiltry()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Rejestr_Kontroli")
    On Error GoTo 0

    If Not ws Is Nothing Then
        If ws.FilterMode Then
            ws.ShowAllData
        End If
    End If
End Sub
