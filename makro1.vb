Option Explicit

' ============================================================================
' UNIWERSALNE MAKRO - WERSJA 3.0 (USERFORM TWORZONY PROGRAMOWO)
' Data: 2026-02-14
' ============================================================================
'
' INSTRUKCJA:
' 1. Wlacz: Plik > Opcje > Centrum zaufania > Ustawienia > Ustawienia makr
'    > zaznacz "Ufaj dostepowi do modelu obiektowego projektu VBA"
' 2. Zaimportuj ten plik: Alt+F11 > Plik > Importuj plik...
' 3. Uruchom makro "UtworzFormularz" (tylko raz!)
' 4. Od teraz uzywaj "PrzeniesDaneUniwersalne"
' ============================================================================


Sub UtworzFormularz()
    On Error GoTo ErrHandler
    
    Dim vbProj As Object
    Set vbProj = ThisWorkbook.VBProject
    
    ' Sprawdz czy formularz juz istnieje
    Dim comp As Object
    For Each comp In vbProj.VBComponents
        If comp.Name = "frmKonfiguracja" Then
            Dim odp As VbMsgBoxResult
            odp = MsgBox("Formularz 'frmKonfiguracja' juz istnieje." & vbCrLf & _
                         "Usunac i utworzyc ponownie?", vbYesNo + vbQuestion)
            If odp = vbNo Then Exit Sub
            vbProj.VBComponents.Remove comp
        End If
    Next
    
    ' Dodaj nowy UserForm
    Dim frmComp As Object
    Set frmComp = vbProj.VBComponents.Add(3)
    frmComp.Name = "frmKonfiguracja"
    
    With frmComp.Properties
        .item("Caption") = "Konfiguracja przetwarzania v3.0"
        .item("Width") = 530
        .item("Height") = 640
    End With
    
    Dim dsgn As Object
    Set dsgn = frmComp.Designer
    Dim ctrl As Object
    Dim currentTop As Single
    currentTop = 10
    
    ' === SEKCJA 1: PLIKI ===
    Dim fraPliki As Object
    Set fraPliki = dsgn.Controls.Add("Forms.Frame.1")
    With fraPliki
        .Name = "fraPliki": .Caption = " Pliki zrodlowe "
        .Left = 10: .Top = currentTop: .Width = 500: .Height = 175
        .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.OptionButton.1")
    With ctrl
        .Name = "optBiezacy": .Caption = "Biezacy plik"
        .Left = 12: .Top = 22: .Width = 160: .Height = 18
        .Value = True: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.OptionButton.1")
    With ctrl
        .Name = "optInny": .Caption = "Inny plik..."
        .Left = 180: .Top = 22: .Width = 160: .Height = 18
        .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblSrc": .Caption = "Plik zrodlowy:"
        .Left = 12: .Top = 52: .Width = 100: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtSourceFile"
        .Left = 118: .Top = 50: .Width = 310: .Height = 22
        .Enabled = False: .BackColor = &HC0C0C0: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.CommandButton.1")
    With ctrl
        .Name = "btnBrowseSource": .Caption = "..."
        .Left = 435: .Top = 50: .Width = 45: .Height = 22
        .Enabled = False: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblList": .Caption = "Plik z lista:"
        .Left = 12: .Top = 82: .Width = 100: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtListFile"
        .Left = 118: .Top = 80: .Width = 310: .Height = 22: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.CommandButton.1")
    With ctrl
        .Name = "btnBrowseList": .Caption = "..."
        .Left = 435: .Top = 80: .Width = 45: .Height = 22: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblCol": .Caption = "Kolumna w pliku listy:"
        .Left = 12: .Top = 114: .Width = 140: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtListCol": .Value = "1"
        .Left = 160: .Top = 112: .Width = 40: .Height = 22: .Font.Size = 9
    End With
    
    Set ctrl = fraPliki.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblColHelp": .Caption = "(1=A, 2=B, 3=C...)"
        .Left = 210: .Top = 114: .Width = 150: .Height = 16
        .ForeColor = &H808080: .Font.Size = 8
    End With
    
    currentTop = currentTop + 185
    
    ' === SEKCJA 2: WYSZUKIWANIE ===
    Dim fraSzukanie As Object
    Set fraSzukanie = dsgn.Controls.Add("Forms.Frame.1")
    With fraSzukanie
        .Name = "fraSzukanie": .Caption = " Wyszukiwanie kolumny w arkuszach "
        .Left = 10: .Top = currentTop: .Width = 500: .Height = 135
        .Font.Size = 9
    End With
    
    Set ctrl = fraSzukanie.Controls.Add("Forms.OptionButton.1")
    With ctrl
        .Name = "optNazwa": .Caption = "Po nazwie kolumny"
        .Left = 12: .Top = 22: .Width = 180: .Height = 18
        .Value = True: .Font.Size = 9
    End With
    
    Set ctrl = fraSzukanie.Controls.Add("Forms.OptionButton.1")
    With ctrl
        .Name = "optZawartosc": .Caption = "Po zawartosci (wzorzec)"
        .Left = 220: .Top = 22: .Width = 220: .Height = 18: .Font.Size = 9
    End With
    
    Set ctrl = fraSzukanie.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblSearchInfo"
        .Caption = "Nazwy kolumn do wyszukania (oddziel przecinkami):"
        .Left = 12: .Top = 50: .Width = 468: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraSzukanie.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtSearch": .Value = "Kod, Numer, ID"
        .Left = 12: .Top = 70: .Width = 468: .Height = 22: .Font.Size = 9
    End With
    
    Set ctrl = fraSzukanie.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblSearchHelp": .Caption = "np. Kod, Numer, ID, Nr"
        .Left = 12: .Top = 98: .Width = 468: .Height = 16
        .ForeColor = &H808080: .Font.Size = 8
    End With
    
    currentTop = currentTop + 145
    
    ' === SEKCJA 3: OPCJE ===
    Dim fraOpcje As Object
    Set fraOpcje = dsgn.Controls.Add("Forms.Frame.1")
    With fraOpcje
        .Name = "fraOpcje": .Caption = " Opcje przetwarzania "
        .Left = 10: .Top = currentTop: .Width = 500: .Height = 155
        .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblMax": .Caption = "Limit arkuszy:"
        .Left = 12: .Top = 24: .Width = 100: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtMaxSheets": .Value = "0"
        .Left = 118: .Top = 22: .Width = 40: .Height = 22: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblMaxHelp": .Caption = "(0 = wszystkie)"
        .Left = 168: .Top = 24: .Width = 120: .Height = 16
        .ForeColor = &H808080: .Font.Size = 8
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblSkip": .Caption = "Pomin arkusze:"
        .Left = 12: .Top = 54: .Width = 100: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtSkipSheets"
        .Left = 118: .Top = 52: .Width = 362: .Height = 22: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.CheckBox.1")
    With ctrl
        .Name = "chkDeleteRows": .Caption = "Usun wiersze ze zrodla"
        .Left = 12: .Top = 86: .Width = 220: .Height = 18
        .Value = False: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.CheckBox.1")
    With ctrl
        .Name = "chkKeepFormat": .Caption = "Zachowaj formatowanie"
        .Left = 250: .Top = 86: .Width = 220: .Height = 18
        .Value = True: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblSave": .Caption = "Zapisuj co (arkuszy):"
        .Left = 12: .Top = 118: .Width = 140: .Height = 16: .Font.Size = 9
    End With
    
    Set ctrl = fraOpcje.Controls.Add("Forms.TextBox.1")
    With ctrl
        .Name = "txtSaveInt": .Value = "10"
        .Left = 160: .Top = 116: .Width = 40: .Height = 22: .Font.Size = 9
    End With
    
    currentTop = currentTop + 165
    
    ' === PRZYCISKI ===
    Set ctrl = dsgn.Controls.Add("Forms.Label.1")
    With ctrl
        .Name = "lblVer": .Caption = "Wersja 3.0"
        .Left = 10: .Top = currentTop + 10: .Width = 200: .Height = 16
        .ForeColor = &H808080: .Font.Size = 8
    End With
    
    Set ctrl = dsgn.Controls.Add("Forms.CommandButton.1")
    With ctrl
        .Name = "btnStart": .Caption = "Uruchom"
        .Left = 300: .Top = currentTop + 2: .Width = 100: .Height = 32
        .Font.Size = 10: .Font.Bold = True
    End With
    
    Set ctrl = dsgn.Controls.Add("Forms.CommandButton.1")
    With ctrl
        .Name = "btnAnuluj": .Caption = "Anuluj"
        .Left = 410: .Top = currentTop + 2: .Width = 100: .Height = 32
        .Font.Size = 10
    End With
    
    ' === KOD FORMULARZA (dodawany linia po linii) ===
    Dim codeMod As Object
    Set codeMod = frmComp.CodeModule
    If codeMod.CountOfLines > 0 Then codeMod.DeleteLines 1, codeMod.CountOfLines
    
    Dim L As Long
    L = 0
    
    L = L + 1: codeMod.InsertLines L, "Option Explicit"
    L = L + 1: codeMod.InsertLines L, "Public Cancelled As Boolean"
    L = L + 1: codeMod.InsertLines L, ""
    L = L + 1: codeMod.InsertLines L, "Private Sub UserForm_Initialize()"
    L = L + 1: codeMod.InsertLines L, "    Cancelled = True"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- optBiezacy ---
    L = L + 1: codeMod.InsertLines L, "Private Sub optBiezacy_Click()"
    L = L + 1: codeMod.InsertLines L, "    txtSourceFile.Enabled = False"
    L = L + 1: codeMod.InsertLines L, "    btnBrowseSource.Enabled = False"
    L = L + 1: codeMod.InsertLines L, "    txtSourceFile.BackColor = &HC0C0C0"
    L = L + 1: codeMod.InsertLines L, "    txtSourceFile.Value = """""
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- optInny ---
    L = L + 1: codeMod.InsertLines L, "Private Sub optInny_Click()"
    L = L + 1: codeMod.InsertLines L, "    txtSourceFile.Enabled = True"
    L = L + 1: codeMod.InsertLines L, "    btnBrowseSource.Enabled = True"
    L = L + 1: codeMod.InsertLines L, "    txtSourceFile.BackColor = &HFFFFFF"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- btnBrowseSource ---
    L = L + 1: codeMod.InsertLines L, "Private Sub btnBrowseSource_Click()"
    L = L + 1: codeMod.InsertLines L, "    Dim fd As FileDialog"
    L = L + 1: codeMod.InsertLines L, "    Set fd = Application.FileDialog(msoFileDialogFilePicker)"
    L = L + 1: codeMod.InsertLines L, "    With fd"
    L = L + 1: codeMod.InsertLines L, "        .Title = ""Wybierz plik ZRODLOWY"""
    L = L + 1: codeMod.InsertLines L, "        .Filters.Clear"
    L = L + 1: codeMod.InsertLines L, "        .Filters.Add ""Pliki Excel"", ""*.xlsx; *.xls; *.xlsm"""
    L = L + 1: codeMod.InsertLines L, "        If .Show = -1 Then txtSourceFile.Value = .SelectedItems(1)"
    L = L + 1: codeMod.InsertLines L, "    End With"
    L = L + 1: codeMod.InsertLines L, "    Set fd = Nothing"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- btnBrowseList ---
    L = L + 1: codeMod.InsertLines L, "Private Sub btnBrowseList_Click()"
    L = L + 1: codeMod.InsertLines L, "    Dim fd As FileDialog"
    L = L + 1: codeMod.InsertLines L, "    Set fd = Application.FileDialog(msoFileDialogFilePicker)"
    L = L + 1: codeMod.InsertLines L, "    With fd"
    L = L + 1: codeMod.InsertLines L, "        .Title = ""Wybierz plik z lista wartosci"""
    L = L + 1: codeMod.InsertLines L, "        .Filters.Clear"
    L = L + 1: codeMod.InsertLines L, "        .Filters.Add ""Pliki Excel"", ""*.xlsx; *.xls; *.xlsm"""
    L = L + 1: codeMod.InsertLines L, "        If .Show = -1 Then txtListFile.Value = .SelectedItems(1)"
    L = L + 1: codeMod.InsertLines L, "    End With"
    L = L + 1: codeMod.InsertLines L, "    Set fd = Nothing"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- optNazwa ---
    L = L + 1: codeMod.InsertLines L, "Private Sub optNazwa_Click()"
    L = L + 1: codeMod.InsertLines L, "    lblSearchInfo.Caption = ""Nazwy kolumn do wyszukania (oddziel przecinkami):"""
    L = L + 1: codeMod.InsertLines L, "    lblSearchHelp.Caption = ""np. Kod, Numer, ID, Nr"""
    L = L + 1: codeMod.InsertLines L, "    If txtSearch.Value = ""0204"" Or txtSearch.Value = """" Then"
    L = L + 1: codeMod.InsertLines L, "        txtSearch.Value = ""Kod, Numer, ID"""
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- optZawartosc ---
    L = L + 1: codeMod.InsertLines L, "Private Sub optZawartosc_Click()"
    L = L + 1: codeMod.InsertLines L, "    lblSearchInfo.Caption = ""Poczatek wartosci w kolumnie (wzorzec):"""
    L = L + 1: codeMod.InsertLines L, "    lblSearchHelp.Caption = ""np. 0204 - znajdzie kolumne z wartosciami od tego wzorca"""
    L = L + 1: codeMod.InsertLines L, "    If txtSearch.Value = ""Kod, Numer, ID"" Or txtSearch.Value = """" Then"
    L = L + 1: codeMod.InsertLines L, "        txtSearch.Value = ""0204"""
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- btnStart (walidacja + podsumowanie) ---
    L = L + 1: codeMod.InsertLines L, "Private Sub btnStart_Click()"
    L = L + 1: codeMod.InsertLines L, "    If optInny.Value And Trim(txtSourceFile.Value) = """" Then"
    L = L + 1: codeMod.InsertLines L, "        MsgBox ""Wybierz plik zrodlowy!"", vbExclamation: Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "    If Trim(txtListFile.Value) = """" Then"
    L = L + 1: codeMod.InsertLines L, "        MsgBox ""Wybierz plik z lista!"", vbExclamation: Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "    If Not IsNumeric(txtListCol.Value) Then"
    L = L + 1: codeMod.InsertLines L, "        MsgBox ""Kolumna musi byc liczba!"", vbExclamation: Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "    If Trim(txtSearch.Value) = """" Then"
    L = L + 1: codeMod.InsertLines L, "        MsgBox ""Podaj kryteria wyszukiwania!"", vbExclamation: Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "    If Not IsNumeric(txtMaxSheets.Value) Then"
    L = L + 1: codeMod.InsertLines L, "        MsgBox ""Limit musi byc liczba!"", vbExclamation: Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "    If Not IsNumeric(txtSaveInt.Value) Then"
    L = L + 1: codeMod.InsertLines L, "        MsgBox ""Interwal musi byc liczba!"", vbExclamation: Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "    Dim s As String"
    L = L + 1: codeMod.InsertLines L, "    s = ""PODSUMOWANIE:"" & vbCrLf & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Zrodlo: "" & IIf(optBiezacy.Value, ""BIEZACY"", txtSourceFile.Value) & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Lista: "" & txtListFile.Value & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Kolumna: "" & txtListCol.Value & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Metoda: "" & IIf(optNazwa.Value, ""NAZWA"", ""ZAWARTOSC"") & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & IIf(optNazwa.Value, ""Kolumny: "", ""Wzorzec: "") & txtSearch.Value & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Limit: "" & IIf(CInt(txtMaxSheets.Value) = 0, ""Wszystkie"", txtMaxSheets.Value) & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Usun: "" & IIf(chkDeleteRows.Value, ""TAK"", ""NIE"") & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Format: "" & IIf(chkKeepFormat.Value, ""TAK"", ""NIE"") & vbCrLf & vbCrLf"
    L = L + 1: codeMod.InsertLines L, "    s = s & ""Kontynuowac?"""
    L = L + 1: codeMod.InsertLines L, "    If MsgBox(s, vbYesNo + vbQuestion, ""Potwierdzenie"") = vbNo Then Exit Sub"
    L = L + 1: codeMod.InsertLines L, "    Cancelled = False"
    L = L + 1: codeMod.InsertLines L, "    Me.Hide"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- btnAnuluj ---
    L = L + 1: codeMod.InsertLines L, "Private Sub btnAnuluj_Click()"
    L = L + 1: codeMod.InsertLines L, "    Cancelled = True"
    L = L + 1: codeMod.InsertLines L, "    Me.Hide"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    L = L + 1: codeMod.InsertLines L, ""
    ' --- QueryClose ---
    L = L + 1: codeMod.InsertLines L, "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)"
    L = L + 1: codeMod.InsertLines L, "    If CloseMode = vbFormControlMenu Then"
    L = L + 1: codeMod.InsertLines L, "        Cancel = True: Cancelled = True: Me.Hide"
    L = L + 1: codeMod.InsertLines L, "    End If"
    L = L + 1: codeMod.InsertLines L, "End Sub"
    
    MsgBox "Formularz utworzony pomyslnie!" & vbCrLf & vbCrLf & _
           "Teraz uzywaj makra 'PrzeniesDaneUniwersalne'.", _
           vbInformation, "Gotowe!"
    Exit Sub

ErrHandler:
    If Err.Number = 1004 Then
        MsgBox "BLAD: Brak dostepu do projektu VBA!" & vbCrLf & vbCrLf & _
               "Wlacz: Plik > Opcje > Centrum zaufania" & vbCrLf & _
               "> Ustawienia makr > zaznacz:" & vbCrLf & _
               """Ufaj dostepowi do modelu obiektowego projektu VBA""", _
               vbCritical, "Brak uprawnien"
    Else
        MsgBox "Blad: " & Err.Number & " - " & Err.Description, vbCritical
    End If
End Sub


' ============================================================================
' GLOWNE MAKRO
' ============================================================================
Sub PrzeniesDaneUniwersalne()
    Dim frmExists As Boolean
    frmExists = False
    
    On Error Resume Next
    Dim comp As Object
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.Name = "frmKonfiguracja" Then
            frmExists = True
            Exit For
        End If
    Next
    On Error GoTo 0
    
    If Not frmExists Then
        MsgBox "Formularz nie istnieje!" & vbCrLf & _
               "Najpierw uruchom makro 'UtworzFormularz'.", vbExclamation
        Exit Sub
    End If
    
    Dim frm As Object
    Set frm = VBA.UserForms.Add("frmKonfiguracja")
    frm.Show vbModal
    
    If frm.Cancelled Then
        Unload frm
        Exit Sub
    End If
    
    Dim SourceFile As String
    Dim ListFile As String
    Dim ListCol As Integer
    Dim SearchCols As String
    Dim searchMethod As String
    Dim MaxSheets As Integer
    Dim ProcessAll As Boolean
    Dim SkipSheets As String
    Dim DeleteRows As Boolean
    Dim KeepFormat As Boolean
    Dim SaveInt As Integer
    Dim OutputFile As String
    
    If frm.Controls("optBiezacy").Value Then
        SourceFile = ""
    Else
        SourceFile = frm.Controls("txtSourceFile").Value
    End If
    
    ListFile = frm.Controls("txtListFile").Value
    ListCol = CInt(frm.Controls("txtListCol").Value)
    
    If frm.Controls("optNazwa").Value Then
        searchMethod = "NAZWA"
    Else
        searchMethod = "ZAWARTOSC"
    End If
    
    SearchCols = frm.Controls("txtSearch").Value
    MaxSheets = CInt(frm.Controls("txtMaxSheets").Value)
    ProcessAll = (MaxSheets = 0)
    If ProcessAll Then MaxSheets = 9999
    SkipSheets = frm.Controls("txtSkipSheets").Value
    DeleteRows = frm.Controls("chkDeleteRows").Value
    KeepFormat = frm.Controls("chkKeepFormat").Value
    SaveInt = CInt(frm.Controls("txtSaveInt").Value)
    OutputFile = ThisWorkbook.Path & "\wynik_" & Format(Now, "yyyymmdd_hhmmss") & ".xlsx"
    
    Unload frm
    Set frm = Nothing
    
    Call PrzetworzDane(SourceFile, ListFile, ListCol, SearchCols, searchMethod, _
                       MaxSheets, ProcessAll, SkipSheets, DeleteRows, KeepFormat, _
                       SaveInt, OutputFile)
End Sub


' ============================================================================
' PRZETWARZANIE DANYCH
' ============================================================================
Sub PrzetworzDane(SourceFile As String, ListFile As String, ListCol As Integer, _
                  SearchCols As String, searchMethod As String, MaxSheets As Integer, _
                  ProcessAll As Boolean, SkipSheets As String, DeleteRows As Boolean, _
                  KeepFormat As Boolean, SaveInt As Integer, OutputFile As String)
    
    Dim wbSource As Workbook
    Dim wbList As Workbook
    Dim wbDestination As Workbook
    Dim wsSource As Worksheet
    Dim wsList As Worksheet
    Dim wsDestination As Worksheet
    Dim arrBoxes() As Variant
    Dim i As Long, j As Long, r As Long
    Dim headerRow As Long
    Dim boxColumn As Long
    Dim foundCell As Range
    Dim totalMoved As Long
    Dim sheetCount As Integer
    Dim processedCount As Integer
    Dim skippedCount As Integer
    Dim lastRowDest As Long
    Dim lastRowSrc As Long
    Dim destFilePath As String
    Dim startTime As Double
    Dim cellValue As Variant
    Dim searchTerms As Variant
    Dim term As Variant
    Dim lastColSource As Long
    Dim sheetLimit As Integer
    
    On Error GoTo ErrorHandler
    startTime = Timer
    
    searchTerms = Split(SearchCols, ",")
    Dim k As Long
    For k = 0 To UBound(searchTerms)
        searchTerms(k) = Trim(searchTerms(k))
    Next k
    
    If SourceFile = "" Then
        Set wbSource = ThisWorkbook
    Else
        On Error Resume Next
        Set wbSource = Workbooks.Open(SourceFile)
        On Error GoTo ErrorHandler
        If wbSource Is Nothing Then
            MsgBox "Nie mozna otworzyc pliku: " & SourceFile, vbCritical
            Exit Sub
        End If
    End If
    
    On Error Resume Next
    Set wbList = Workbooks.Open(ListFile)
    On Error GoTo ErrorHandler
    If wbList Is Nothing Then
        MsgBox "Nie mozna otworzyc pliku: " & ListFile, vbCritical
        Exit Sub
    End If
    
    Set wsList = wbList.Sheets(1)
    Dim lastRowList As Long
    lastRowList = wsList.Cells(wsList.Rows.Count, ListCol).End(xlUp).row
    
    If lastRowList < 1 Then
        MsgBox "Brak danych w pliku listy!", vbExclamation
        wbList.Close False
        Exit Sub
    End If
    
    arrBoxes = wsList.Range(wsList.Cells(1, ListCol), wsList.Cells(lastRowList, ListCol)).Value
    
    MsgBox "Znaleziono " & lastRowList & " wartosci do wyszukania." & vbCrLf & _
           "Metoda: " & searchMethod & vbCrLf & _
           IIf(searchMethod = "NAZWA", "Nazwy kolumn: ", "Wzorzec: ") & SearchCols, vbInformation
    
    Set wbDestination = Workbooks.Add
    Set wsDestination = wbDestination.Sheets(1)
    wsDestination.Name = "Wynik"
    
    If Right(OutputFile, 5) <> ".xlsx" And Right(OutputFile, 5) <> ".xlsm" Then
        destFilePath = OutputFile & ".xlsx"
    Else
        destFilePath = OutputFile
    End If
    
    wbDestination.SaveAs destFilePath
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    
    lastRowDest = 1
    totalMoved = 0
    sheetCount = 0
    processedCount = 0
    skippedCount = 0
    
    Debug.Print "========== START PRZETWARZANIA =========="
    Debug.Print "Czas startu: " & Now
    Debug.Print "Metoda: " & searchMethod
    If searchMethod = "NAZWA" Then
        Debug.Print "Szukane kolumny: " & Join(searchTerms, ", ")
    Else
        Debug.Print "Wzorzec zawartosci: " & SearchCols
    End If
    Debug.Print "Limit arkuszy: " & IIf(ProcessAll, "WSZYSTKIE", MaxSheets)
    Debug.Print ""
    
    sheetLimit = IIf(ProcessAll, wbSource.Worksheets.Count, MaxSheets)
    
    For i = 1 To wbSource.Worksheets.Count
        Set wsSource = wbSource.Worksheets(i)
        
        If ShouldSkipSheet(wsSource.Name, SkipSheets) Then
            Debug.Print "Pomijam arkusz: " & wsSource.Name
            GoTo NextSheet
        End If
        
        sheetCount = sheetCount + 1
        If sheetCount > sheetLimit Then Exit For
        
        Application.StatusBar = "Przetwarzanie: " & wsSource.Name & _
                                " (" & sheetCount & "/" & sheetLimit & ")"
        
        Set foundCell = Nothing
        Dim foundTerm As String
        boxColumn = 0
        headerRow = 1
        
        If searchMethod = "NAZWA" Then
            For Each term In searchTerms
                Set foundCell = Nothing
                On Error Resume Next
                Set foundCell = wsSource.Cells.Find( _
                    What:=term, LookIn:=xlValues, LookAt:=xlWhole)
                On Error GoTo ErrorHandler
                If Not foundCell Is Nothing Then
                    foundTerm = term & " (cale)"
                    headerRow = foundCell.row
                    boxColumn = foundCell.Column
                    Exit For
                End If
            Next term
            
            If boxColumn = 0 Then
                For Each term In searchTerms
                    Set foundCell = Nothing
                    On Error Resume Next
                    Set foundCell = wsSource.Cells.Find( _
                        What:=term, LookIn:=xlValues, LookAt:=xlPart)
                    On Error GoTo ErrorHandler
                    If Not foundCell Is Nothing Then
                        foundTerm = term & " (czesciowe)"
                        headerRow = foundCell.row
                        boxColumn = foundCell.Column
                        Exit For
                    End If
                Next term
            End If
        Else
            Dim pattern As String
            pattern = SearchCols
            boxColumn = FindColumnByContent(wsSource, pattern, headerRow)
            If boxColumn > 0 Then
                foundTerm = "Kolumna z wartosciami: '" & pattern & "...'"
            End If
        End If
        
        If boxColumn > 0 Then
            processedCount = processedCount + 1
            Debug.Print sheetCount & ". OK " & wsSource.Name
            Debug.Print "   Znaleziono: '" & foundTerm & _
                        "' w wierszu " & headerRow & ", kol " & boxColumn
            
            Dim sampleValue As Variant
            sampleValue = wsSource.Cells(headerRow + 1, boxColumn).Value
            If sampleValue <> "" Then
                Debug.Print "   Przykladowa wartosc: " & sampleValue
            End If
            
            lastColSource = wsSource.Cells(headerRow, _
                            wsSource.Columns.Count).End(xlToLeft).Column
            
            Dim col As Long
            
            lastRowSrc = wsSource.Cells( _
                wsSource.Rows.Count, boxColumn).End(xlUp).row
            Debug.Print "   Zakres: wiersz " & (headerRow + 1) & " do " & lastRowSrc
            
            If lastRowSrc > headerRow Then
                Dim movedInSheet As Long
                movedInSheet = 0
                
                ' === KROK 1: Znajdz poczatki blokow ===
                ' Blok zaczyna sie w wierszu gdzie boxColumn nie jest pusty
                ' (tam jest kod pudelka). Blok konczy sie przed nastepnym kodem.
                Dim blockStarts As Collection
                Set blockStarts = New Collection
                
                Dim rScan As Long
                For rScan = headerRow + 1 To lastRowSrc
                    If Trim(CStr(wsSource.Cells(rScan, boxColumn).Value)) <> "" Then
                        blockStarts.Add rScan
                    End If
                Next rScan
                
                Debug.Print "   Blokow znalezionych: " & blockStarts.Count
                
                ' === KROK 2: Przetwarzaj bloki od dolu do gory ===
                Dim b As Long
                Dim blockStart As Long
                Dim blockEnd As Long
                Dim blockCode As String
                
                For b = blockStarts.Count To 1 Step -1
                    blockStart = blockStarts(b)
                    
                    ' Koniec bloku = wiersz przed nastepnym blokiem lub ostatni wiersz
                    If b < blockStarts.Count Then
                        blockEnd = blockStarts(b + 1) - 1
                    Else
                        blockEnd = lastRowSrc
                    End If
                    
                    ' Kod pudelka z pierwszego wiersza bloku
                    blockCode = CStr(wsSource.Cells(blockStart, boxColumn).Value)
                    
                    ' Sprawdz czy kod pasuje do listy
                    Dim found As Boolean
                    found = False
                    For j = 1 To UBound(arrBoxes, 1)
                        If blockCode = CStr(arrBoxes(j, 1)) Then
                            found = True
                            Exit For
                        End If
                    Next j
                    
                    If found Then
                        ' Kopiuj CALY blok do pliku wynikowego
                        Dim rowInBlock As Long
                        For rowInBlock = blockStart To blockEnd
                            wsDestination.Cells(lastRowDest, 1).Value = wsSource.Name
                            
                            For col = 1 To lastColSource
                                Dim sourceCell As Range
                                Set sourceCell = wsSource.Cells(rowInBlock, col)
                                
                                If sourceCell.NumberFormat = "@" Or _
                                   (IsNumeric(sourceCell.Value) And _
                                    Left(sourceCell.Text, 1) = "0") Then
                                    wsDestination.Cells(lastRowDest, col + 1).NumberFormat = "@"
                                    wsDestination.Cells(lastRowDest, col + 1).Value = sourceCell.Text
                                Else
                                    wsDestination.Cells(lastRowDest, col + 1).Value = sourceCell.Value
                                End If
                                
                                If KeepFormat Then
                                    On Error Resume Next
                                    wsDestination.Cells(lastRowDest, col + 1).Font.Name = sourceCell.Font.Name
                                    wsDestination.Cells(lastRowDest, col + 1).Font.Size = sourceCell.Font.Size
                                    wsDestination.Cells(lastRowDest, col + 1).Font.Bold = sourceCell.Font.Bold
                                    wsDestination.Cells(lastRowDest, col + 1).Interior.Color = sourceCell.Interior.Color
                                    On Error GoTo ErrorHandler
                                End If
                            Next col
                            
                            lastRowDest = lastRowDest + 1
                            movedInSheet = movedInSheet + 1
                        Next rowInBlock
                        
                        ' Usun caly blok ze zrodla
                        If DeleteRows Then
                            wsSource.Rows(blockStart & ":" & blockEnd).Delete
                        End If
                        
                        Debug.Print "   Blok: " & blockCode & _
                                    " (wiersze " & blockStart & "-" & blockEnd & ")"
                    End If
                Next b
                
                totalMoved = totalMoved + movedInSheet
                Debug.Print "   Przeniesiono: " & movedInSheet & " wierszy"
            End If
        Else
            skippedCount = skippedCount + 1
            Debug.Print sheetCount & ". X " & wsSource.Name & " - POMINIETY"
            If searchMethod = "NAZWA" Then
                Debug.Print "   Brak kolumny o nazwie: " & SearchCols
            Else
                Debug.Print "   Brak kolumny z wartosciami od: " & SearchCols
            End If
        End If
        
        If sheetCount Mod SaveInt = 0 Then
            wbDestination.Save
            Debug.Print "   >>> Zapis po " & sheetCount & " arkuszach <<<"
            DoEvents
        End If
        
NextSheet:
    Next i
    
    ' Formatowanie kolumn w pliku wynikowym
    With wsDestination
        ' Kolumna A (zrodlo) - wyrownanie do lewej, autofit
        .Columns(1).HorizontalAlignment = xlLeft
        .Columns(1).AutoFit
        
        ' Pozostale kolumny - zawijanie tekstu, szerokosc max 30
        Dim lastColDest As Long
        lastColDest = .Cells(1, .Columns.Count).End(xlToLeft).Column
        If lastColDest > 1 Then
            Dim c As Long
            For c = 2 To lastColDest
                .Columns(c).WrapText = True
                .Columns(c).AutoFit
                If .Columns(c).ColumnWidth > 30 Then
                    .Columns(c).ColumnWidth = 30
                End If
            Next c
        End If
    End With
    wbDestination.Save
    wbList.Close False
    
    If SourceFile <> "" Then
        wbSource.Close SaveChanges:=IIf(DeleteRows, True, False)
    End If
    
    GoTo CleanUp

ErrorHandler:
    Debug.Print "BLAD w arkuszu: " & wsSource.Name
    Debug.Print "Opis: " & Err.Description
    Resume Next

CleanUp:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.StatusBar = False
    
    If Err.Number = 0 Then
        Dim elapsedTime As Double
        elapsedTime = Timer - startTime
        
        Debug.Print ""
        Debug.Print "========== KONIEC PRZETWARZANIA =========="
        Debug.Print "Czas: " & Round(elapsedTime, 1) & " sek"
        Debug.Print "Arkuszy: " & sheetCount
        Debug.Print "Przetworzonych: " & processedCount
        Debug.Print "PominiÄ™tych: " & skippedCount
        Debug.Print "Przeniesiono: " & totalMoved & " wierszy"
        
        Dim summaryMsg As String
        summaryMsg = "Przetwarzanie zakonczone!" & vbCrLf
        summaryMsg = summaryMsg & "Czas: " & Round(elapsedTime, 1) & " sek" & vbCrLf & vbCrLf
        summaryMsg = summaryMsg & "Przetworzonych: " & processedCount & vbCrLf
        summaryMsg = summaryMsg & "PominiÄ™tych: " & skippedCount & vbCrLf
        summaryMsg = summaryMsg & "Przeniesiono: " & totalMoved & " wierszy" & vbCrLf & vbCrLf
        summaryMsg = summaryMsg & "Plik: " & destFilePath
        
        If skippedCount > 0 Then
            summaryMsg = summaryMsg & vbCrLf & vbCrLf
            summaryMsg = summaryMsg & "UWAGA: " & skippedCount & " pominiÄ™tych!"
            summaryMsg = summaryMsg & vbCrLf & "Sprawdz logi (Ctrl+G)"
        End If
        
        MsgBox summaryMsg, vbInformation
        wbDestination.Activate
    End If
End Sub


' ============================================================================
' FUNKCJE POMOCNICZE
' ============================================================================
Function FindColumnByContent(ws As Worksheet, pattern As String, _
                             ByRef headerRow As Long) As Long
    Dim col As Long, row As Long
    Dim lastCol As Long, lastRow As Long
    Dim cellValue As String
    Dim matchCount As Long
    Dim bestCol As Long, bestCount As Long
    Dim firstMatchRow As Long
    
    On Error Resume Next
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row
    If lastRow > 500 Then lastRow = 500
    
    bestCol = 0: bestCount = 0: firstMatchRow = 0: headerRow = 1
    
    For col = 1 To lastCol
        matchCount = 0
        Dim colFirstMatch As Long
        colFirstMatch = 0
        
        For row = 1 To lastRow
            cellValue = CStr(ws.Cells(row, col).Value)
            If Len(cellValue) > 0 And Left(cellValue, Len(pattern)) = pattern Then
                matchCount = matchCount + 1
                If colFirstMatch = 0 Then colFirstMatch = row
            End If
        Next row
        
        If matchCount > bestCount Then
            bestCount = matchCount
            bestCol = col
            firstMatchRow = colFirstMatch
        End If
    Next col
    
    If bestCount > 0 Then
        FindColumnByContent = bestCol
        If firstMatchRow > 1 Then
            headerRow = firstMatchRow - 1
        Else
            headerRow = 1
        End If
        Debug.Print "   FindColumnByContent: " & bestCount & " w kol " & bestCol
    Else
        FindColumnByContent = 0
        Debug.Print "   FindColumnByContent: BRAK dla '" & pattern & "'"
    End If
End Function

Function ShouldSkipSheet(sheetName As String, skipList As String) As Boolean
    If Trim(skipList) = "" Then
        ShouldSkipSheet = False: Exit Function
    End If
    
    Dim skipArray As Variant, item As Variant
    skipArray = Split(skipList, ",")
    
    For Each item In skipArray
        If UCase(Trim(item)) = UCase(Trim(sheetName)) Then
            ShouldSkipSheet = True: Exit Function
        End If
    Next item
    
    ShouldSkipSheet = False
End Function
