Attribute VB_Name = "Module1"
Option Explicit

Public Sub ImporterPDF()
    Dim dossierPDF As String
    Dim scriptPython As String
    Dim pythonExe As String
    Dim dossierExport As String
    Dim shell As Object
    Dim fso As Object
    Dim cmd As String
    Dim existing As Object
    dossierPDF = Config("F2")
    scriptPython = Config("F3")
    pythonExe = Config("F4")
    dossierExport = Config("F6")
    If Len(dossierExport) = 0 Then dossierExport = Environ("TEMP") & "\SuiviFinancier"
    If Len(dossierPDF) = 0 Or Len(scriptPython) = 0 Or Len(pythonExe) = 0 Then
        MsgBox "Renseignez le dossier PDF, le script Python et l'executable Python dans la configuration.", vbExclamation
        Exit Sub
    End If
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(dossierPDF) Then
        MsgBox "Le dossier PDF est introuvable : " & dossierPDF, vbExclamation
        Exit Sub
    End If
    Set shell = CreateObject("WScript.Shell")
    cmd = Quote(pythonExe) & " " & Quote(scriptPython) & " --dossier " & Quote(dossierPDF) & " --sortie " & Quote(dossierExport)
    shell.Run cmd, 1, True
    If Not fso.FileExists(dossierExport & "\operations.csv") Or Not fso.FileExists(dossierExport & "\journal.csv") Then
        MsgBox "Le script Python n'a pas produit les fichiers CSV. Verifiez Python et les chemins.", vbExclamation
        Exit Sub
    End If
    Set existing = ExistingFiles()
    ImportOperations dossierExport, existing
    ImportJournal dossierExport, existing
    MsgBox "Import termine. Verifiez les categories et les montants.", vbInformation
End Sub

Public Sub GenererRecurrentes()
    Dim mois As String
    mois = Config("F5")
    If Len(mois) <> 7 Then
        MsgBox "Indiquez le mois au format AAAA-MM dans la configuration.", vbExclamation
        Exit Sub
    End If
    Call GenererRecurrentesPourMois(CInt(Left$(mois, 4)), CInt(Mid$(mois, 6, 2)))
    MsgBox "Generation des recurrences terminee.", vbInformation
End Sub

Private Function Config(cell As String) As String
    On Error Resume Next
    Config = Trim(CStr(SheetParams().Range(cell).Value))
    On Error Error 0
End Function

Private Function SheetDepenses() As Worksheet
    Set SheetDepenses = ThisWorkbook.Worksheets("D" & ChrW(233) & "penses")
End Function

Private Function SheetRevenus() As Worksheet
    Set SheetRevenus = ThisWorkbook.Worksheets("Revenus")
End Function

Private Function SheetRecurrences() As Worksheet
    Set SheetRecurrences = ThisWorkbook.Worksheets("R" & ChrW(233) & "currences")
End Function

Private Function SheetJournal() As Worksheet
    Set SheetJournal = ThisWorkbook.Worksheets("Journal import")
End Function

Private Function SheetParams() As Worksheet
    Set SheetParams = ThisWorkbook.Worksheets("Param" & ChrW(232) & "tres")
End Function

Private Function Quote(value As String) As String
    Quote = """" & value & """"
End Function

Private Function IsoToDate(value As String) As Date
    IsoToDate = DateSerial(CInt(Left$(value, 4)), CInt(Mid$(value, 6, 2)), CInt(Mid$(value, 9, 2)))
End Function

Private Function DateToIso(value As Date) As String
    DateToIso = Right$("0000" & Year(value), 4) & "-" & Right$("00" & Month(value), 2) & "-" & Right$("00" & Day(value), 2)
End Function

Private Function ReadCsvLines(path As String) As Collection
    Dim stream As Object
    Dim lines As Collection
    Dim line As String
    Set lines = New Collection
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile path
    Do While Not stream.EOS
        line = stream.ReadText(-2)
        If Len(line) > 0 Then lines.Add line
    Loop
    stream.Close
    Set ReadCsvLines = lines
End Function

Private Function ExistingFiles() As Object
    Dim dict As Object
    Dim ws As Worksheet
    Dim table As ListObject
    Dim row As ListRow
    Dim value As String
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Set ws = SheetJournal()
    On Error Resume Next
    Set table = ws.ListObjects("JournalTable")
    On Error Error 0
    If Not table Is Nothing Then
        For Each row In table.ListRows
            value = Trim(CStr(row.Range.Cells(1, 1).Value))
            If Len(value) > 0 Then
                If Not dict.Exists(value) Then dict.Add value, True
            End If
        Next
    End If
    Set ExistingFiles = dict
End Function

Private Function FirstEmptyRow(table As ListObject, column As Long) As Range
    Dim row As ListRow
    For Each row In table.ListRows
        If Len(Trim(CStr(row.Range.Cells(1, column).Value))) = 0 Then
            Set FirstEmptyRow = row.Range
            Exit Function
        End If
    Next
    Set FirstEmptyRow = Nothing
End Function

Private Sub AppendOperation(ws As Worksheet, tableName As String, dateISO As String, libelle As String, montant As Double, categorie As String, source As String, chemin As String, notes As String)
    Dim table As ListObject
    Dim targetRow As Range
    Dim newRow As ListRow
    On Error Resume Next
    Set table = ws.ListObjects(tableName)
    On Error Error 0
    If table Is Nothing Then Exit Sub
    Set targetRow = FirstEmptyRow(table, 1)
    If targetRow Is Nothing Then
        Set newRow = table.ListRows.Add
        Set targetRow = newRow.Range
    End If
    targetRow.Cells(1, 1).Resize(1, 8).ClearContents
    targetRow.Cells(1, 1).Value = IsoToDate(dateISO)
    targetRow.Cells(1, 1).NumberFormat = "dd/mm/yyyy"
    targetRow.Cells(1, 2).Formula = "=IF(A" & targetRow.Row & "=" & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ",DATE(YEAR(A" & targetRow.Row & "),MONTH(A" & targetRow.Row & "),1))"
    targetRow.Cells(1, 2).NumberFormat = "mmmm yyyy"
    targetRow.Cells(1, 3).Value = categorie
    targetRow.Cells(1, 4).Value = libelle
    targetRow.Cells(1, 5).Value = montant
    targetRow.Cells(1, 5).NumberFormat = "#,##0.00"
    If Len(chemin) > 0 Then
        targetRow.Cells(1, 6).Formula = "=HYPERLINK(""" & Replace(chemin, """", """""") & """,""Ouvrir PDF"")"
    End If
    targetRow.Cells(1, 7).Value = source
    targetRow.Cells(1, 8).Value = notes
End Sub

Private Function SuggestCategory(libelle As String) As String
    Dim ws As Worksheet
    Dim table As ListObject
    Dim row As ListRow
    Dim motif As String
    Dim categorie As String
    Set ws = SheetParams()
    On Error Resume Next
    Set table = ws.ListObjects("ReglesTable")
    On Error Error 0
    If Not table Is Nothing Then
        For Each row In table.ListRows
            motif = Trim(CStr(row.Range.Cells(1, 1).Value))
            categorie = Trim(CStr(row.Range.Cells(1, 2).Value))
            If Len(motif) > 0 And Len(categorie) > 0 Then
                If InStr(1, libelle, motif, vbTextCompare) > 0 Then
                    SuggestCategory = categorie
                    Exit Function
                End If
            End If
        Next
    End If
    SuggestCategory = "Autres"
End Function

Private Function SuggestRevenueCategory(libelle As String) As String
    If InStr(1, libelle, "salaire", vbTextCompare) > 0 Then
        SuggestRevenueCategory = "Salaire"
    ElseIf InStr(1, libelle, "loyer", vbTextCompare) > 0 Then
        SuggestRevenueCategory = "Loyer"
    ElseIf InStr(1, libelle, "remb", vbTextCompare) > 0 Then
        SuggestRevenueCategory = "Remboursement"
    Else
        SuggestRevenueCategory = "Autre revenu"
    End If
End Function

Private Sub ImportOperations(folder As String, existing As Object)
    Dim path As String
    Dim lines As Collection
    Dim i As Long
    Dim parts() As String
    Dim months As Object
    Dim key As Variant
    path = folder & "\operations.csv"
    Set lines = ReadCsvLines(path)
    Set months = CreateObject("Scripting.Dictionary")
    For i = 2 To lines.Count
        parts = Split(lines(i), Chr(9))
        If UBound(parts) >= 7 Then
            If Not existing.Exists(parts(5)) Then
                If Val(parts(3)) > 0 Then
                    Call AppendOperation(SheetDepenses(), "DepensesTable", parts(0), parts(2), Val(parts(3)), SuggestCategory(parts(2)), parts(5), parts(6), "Import PDF")
                    key = Left$(parts(0), 4) & "-" & Mid$(parts(0), 6, 2)
                    months(key) = True
                End If
                If Val(parts(4)) > 0 Then
                    Call AppendOperation(SheetRevenus(), "RevenusTable", parts(0), parts(2), Val(parts(4)), SuggestRevenueCategory(parts(2)), parts(5), parts(6), "Import PDF")
                End If
            End If
        End If
    Next
    For Each key In months.Keys
        Call GenererRecurrentesPourMois(CInt(Left$(key, 4)), CInt(Mid$(key, 6, 2)))
    Next
End Sub

Private Sub ImportJournal(folder As String, existing As Object)
    Dim path As String
    Dim lines As Collection
    Dim i As Long
    Dim parts() As String
    Dim ws As Worksheet
    Dim table As ListObject
    Dim targetRow As Range
    Dim newRow As ListRow
    path = folder & "\journal.csv"
    Set lines = ReadCsvLines(path)
    Set ws = SheetJournal()
    On Error Resume Next
    Set table = ws.ListObjects("JournalTable")
    On Error Error 0
    If table Is Nothing Then Exit Sub
    For i = 2 To lines.Count
        parts = Split(lines(i), Chr(9))
        If UBound(parts) >= 7 Then
            If Not existing.Exists(parts(0)) Then
                Set targetRow = FirstEmptyRow(table, 1)
                If targetRow Is Nothing Then
                    Set newRow = table.ListRows.Add
                    Set targetRow = newRow.Range
                End If
                targetRow.Cells(1, 1).Resize(1, 7).ClearContents
                targetRow.Cells(1, 1).Value = parts(0)
                If Len(parts(1)) > 0 Then targetRow.Cells(1, 2).Value = IsoToDate(parts(1))
                If Len(parts(2)) > 0 Then targetRow.Cells(1, 3).Value = IsoToDate(parts(2))
                targetRow.Cells(1, 4).Value = Val(parts(3))
                targetRow.Cells(1, 5).Value = Val(parts(4))
                targetRow.Cells(1, 6).Value = Val(parts(5))
                targetRow.Cells(1, 7).Value = Now()
                targetRow.Cells(1, 2).NumberFormat = "dd/mm/yyyy"
                targetRow.Cells(1, 3).NumberFormat = "dd/mm/yyyy"
                targetRow.Cells(1, 5).NumberFormat = "#,##0.00"
                targetRow.Cells(1, 6).NumberFormat = "#,##0.00"
                targetRow.Cells(1, 7).NumberFormat = "dd/mm/yyyy hh:mm"
            End If
        End If
    Next
End Sub

Private Sub GenererRecurrentesPourMois(annee As Integer, moisNum As Integer)
    Dim ws As Worksheet
    Dim table As ListObject
    Dim row As ListRow
    Dim libelle As String
    Dim categorie As String
    Dim montant As Double
    Dim jour As Integer
    Dim actif As String
    Dim lastDay As Integer
    Dim targetDate As Date
    Set ws = SheetRecurrences()
    On Error Resume Next
    Set table = ws.ListObjects("RecurrencesTable")
    On Error Error 0
    If table Is Nothing Then Exit Sub
    lastDay = Day(DateSerial(annee, moisNum + 1, 0))
    For Each row In table.ListRows
        libelle = Trim(CStr(row.Range.Cells(1, 1).Value))
        categorie = Trim(CStr(row.Range.Cells(1, 2).Value))
        montant = Val(CStr(row.Range.Cells(1, 3).Value))
        jour = CInt(Val(CStr(row.Range.Cells(1, 4).Value)))
        actif = Trim(CStr(row.Range.Cells(1, 5).Value))
        If Len(libelle) > 0 And StrComp(actif, "Oui", vbTextCompare) = 0 Then
            If jour < 1 Then jour = 1
            If jour > lastDay Then jour = lastDay
            targetDate = DateSerial(annee, moisNum, jour)
            If Not RecurrenceExists(annee, moisNum, libelle, montant) Then
                Call AppendOperation(SheetDepenses(), "DepensesTable", DateToIso(targetDate), libelle, montant, categorie, "Recurrence", "", "Generation automatique")
            End If
        End If
    Next
End Sub

Private Function RecurrenceExists(annee As Integer, moisNum As Integer, libelle As String, montant As Double) As Boolean
    Dim ws As Worksheet
    Dim table As ListObject
    Dim row As ListRow
    Dim value As Variant
    Dim operationDate As Date
    Set ws = SheetDepenses()
    On Error Resume Next
    Set table = ws.ListObjects("DepensesTable")
    On Error Error 0
    If table Is Nothing Then Exit Function
    For Each row In table.ListRows
        value = row.Range.Cells(1, 1).Value
        If Not IsEmpty(value) And IsNumeric(value) Then
            operationDate = CDate(value)
            If Year(operationDate) = annee And Month(operationDate) = moisNum Then
                If StrComp(Trim(CStr(row.Range.Cells(1, 4).Value)), libelle, vbTextCompare) = 0 Then
                    If Abs(Val(CStr(row.Range.Cells(1, 5).Value)) - montant) < 0.001 Then
                        If StrComp(Trim(CStr(row.Range.Cells(1, 7).Value)), "Recurrence", vbTextCompare) = 0 Then
                            RecurrenceExists = True
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next
End Function
