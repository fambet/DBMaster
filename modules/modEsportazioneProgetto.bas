Attribute VB_Name = "modEsportazioneProgetto"
Option Compare Database
Option Explicit

' Esportazione delle definizioni DBNuoto mediante SaveAsText.
' Non usa VBIDE e non modifica il database o le CommandBars.
' Le cartelle di destinazione devono essere scrivibili.

Private Const DB_OPEN_SNAPSHOT As Long = 4

Public Function Menu_EsportaSorgentiVBA() As Boolean
    Menu_EsportaSorgentiVBA = EsportaProgettoDBNuoto(False)
End Function

Public Function Menu_EsportaProgettoCompleto() As Boolean
    Menu_EsportaProgettoCompleto = EsportaProgettoDBNuoto(True)
End Function

Public Function EsportaProgettoDBNuoto(ByVal completo As Boolean) As Boolean
    On Error GoTo ErroreGenerale

    Dim destinazione As String
    Dim cartella As String
    Dim fileLog As Integer
    Dim logAperto As Boolean
    Dim nOK As Long, nKO As Long
    Dim o As Object
    Dim rs As Object
    Dim nomeOggetto As String
    Dim suffisso As String

    suffisso = IIf(completo, "Completo", "VBA")
    destinazione = CurrentProject.path & "\ExportDBNuoto_" & suffisso & "_" & Format$(Now, "yyyymmdd_hhnnss")
    MkDir destinazione

    fileLog = FreeFile
    Open destinazione & "\Manifest_Export.txt" For Output As #fileLog
    logAperto = True
    Print #fileLog, "DBNuoto - Esportazione " & suffisso
    Print #fileLog, "Origine: " & CurrentProject.FullName
    Print #fileLog, "Data: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Print #fileLog, "Le definizioni non includono i dati delle tabelle."
    Print #fileLog, String$(65, "-")

    cartella = destinazione & "\Moduli"
    MkDir cartella
    For Each o In CurrentProject.AllModules
        EsportaOggetto acModule, o.Name, cartella, "Modulo", fileLog, nOK, nKO
    Next o

    ' Il sorgente di maschere e report e' incorporato nelle loro definizioni SaveAsText.
    cartella = destinazione & "\Maschere"
    MkDir cartella
    For Each o In CurrentProject.AllForms
        EsportaOggetto acForm, o.Name, cartella, "Maschera", fileLog, nOK, nKO
    Next o

    cartella = destinazione & "\Report"
    MkDir cartella
    For Each o In CurrentProject.AllReports
        EsportaOggetto acReport, o.Name, cartella, "Report", fileLog, nOK, nKO
    Next o

    If completo Then
        cartella = destinazione & "\Query"
        MkDir cartella
        For Each o In CurrentDb.QueryDefs
            nomeOggetto = o.Name
            If Left$(nomeOggetto, 1) <> "~" Then
                EsportaOggetto acQuery, nomeOggetto, cartella, "Query", fileLog, nOK, nKO
            End If
        Next o

        cartella = destinazione & "\Macro"
        MkDir cartella
        For Each o In CurrentProject.AllMacros
            EsportaOggetto acMacro, o.Name, cartella, "Macro", fileLog, nOK, nKO
        Next o

        cartella = destinazione & "\Documentazione"
        MkDir cartella
        EseguiDocumentazione "Tabelle", cartella & "\StrutturaTabelle.txt", fileLog, nOK, nKO
        EseguiDocumentazione "Menu", cartella & "\StrutturaMenu.txt", fileLog, nOK, nKO
        EseguiDocumentazione "MenuCSV", cartella & "\MenuCommandBar.csv", fileLog, nOK, nKO
        EsportaTabellaConfigurazione cartella & "\TabMenuLegacyConfig.csv", fileLog, nOK, nKO
    End If

    Print #fileLog, String$(65, "-")
    Print #fileLog, "Esportazioni riuscite: " & nOK
    Print #fileLog, "Esportazioni non riuscite: " & nKO
    Close #fileLog
    logAperto = False

    EsportaProgettoDBNuoto = (nKO = 0)
    MsgBox "Esportazione completata." & vbCrLf & _
           "File riusciti: " & nOK & vbCrLf & _
           "Errori: " & nKO & vbCrLf & vbCrLf & _
           "Cartella: " & destinazione & vbCrLf & _
           "Consulta Manifest_Export.txt per il dettaglio.", _
           IIf(nKO = 0, vbInformation, vbExclamation)
    Exit Function

ErroreGenerale:
    Dim Messaggio As String
    Messaggio = Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If logAperto Then
        Print #fileLog, "ERRORE GENERALE: " & Messaggio
        Close #fileLog
    End If
    MsgBox "Esportazione interrotta: " & Messaggio, vbExclamation
End Function

Private Sub EsportaOggetto(ByVal Tipo As Long, ByVal Nome As String, _
                          ByVal cartella As String, ByVal Descrizione As String, _
                          ByVal logFile As Integer, ByRef riusciti As Long, _
                          ByRef errori As Long)
    On Error GoTo errore
    Application.SaveAsText Tipo, Nome, cartella & "\" & NomeFileSicuro(Nome) & ".txt"
    riusciti = riusciti + 1
    Print #logFile, "OK;" & Descrizione & ";" & Nome
    Exit Sub
errore:
    errori = errori + 1
    Print #logFile, "ERRORE;" & Descrizione & ";" & Nome & ";" & Err.Number & ";" & Err.Description
End Sub

Private Sub EseguiDocumentazione(ByVal Tipo As String, ByVal Percorso As String, _
                                 ByVal logFile As Integer, ByRef riusciti As Long, _
                                 ByRef errori As Long)
    On Error GoTo errore
    Select Case Tipo
        Case "Tabelle"
            EsportaDefinizioneTutteLeTabelle Percorso, False
        Case "Menu"
            EsportaStrutturaMenuDBNuoto Percorso
        Case "MenuCSV"
            EsportaMenuLegacyInCSV NOME_BARRA_MENU, Percorso
    End Select
    If Len(Dir$(Percorso)) = 0 Then
        Err.Raise vbObjectError + 811, , "File non creato."
    End If
    riusciti = riusciti + 1
    Print #logFile, "OK;Documentazione;" & Tipo
    Exit Sub
errore:
    errori = errori + 1
    Print #logFile, "ERRORE;Documentazione;" & Tipo & ";" & Err.Number & ";" & Err.Description
End Sub

Private Sub EsportaTabellaConfigurazione(ByVal Percorso As String, _
                                         ByVal logFile As Integer, ByRef riusciti As Long, _
                                         ByRef errori As Long)
    On Error GoTo errore
    Dim rs As Object
    Dim f As Integer
    Dim i As Long
    Dim linea As String
    Dim aperto As Boolean
    Set rs = CurrentDb.OpenRecordset("SELECT * FROM TabMenuLegacyConfig ORDER BY ID", DB_OPEN_SNAPSHOT)
    f = FreeFile
    Open Percorso For Output As #f
    aperto = True
    linea = ""
    For i = 0 To rs.Fields.Count - 1
        If i > 0 Then linea = linea & ";"
        linea = linea & CampoCsv(rs.Fields(i).Name)
    Next i
    Print #f, linea
    Do Until rs.EOF
        linea = ""
        For i = 0 To rs.Fields.Count - 1
            If i > 0 Then linea = linea & ";"
            If Not IsNull(rs.Fields(i).Value) Then
                linea = linea & CampoCsv(CStr(rs.Fields(i).Value))
            Else
                linea = linea & """"""
            End If
        Next i
        Print #f, linea
        rs.MoveNext
    Loop
    Close #f
    aperto = False
    rs.Close
    riusciti = riusciti + 1
    Print #logFile, "OK;Configurazione;TabMenuLegacyConfig"
    Exit Sub
errore:
    Dim msg As String
    msg = Err.Number & ";" & Err.Description
    On Error Resume Next
    If aperto Then Close #f
    If Not rs Is Nothing Then rs.Close
    errori = errori + 1
    Print #logFile, "ERRORE;Configurazione;TabMenuLegacyConfig;" & msg
End Sub

Private Function CampoCsv(ByVal testo As String) As String
    CampoCsv = """" & Replace(testo, """", """""") & """"
End Function

Private Function NomeFileSicuro(ByVal testo As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        testo = Replace(testo, CStr(c), "_")
    Next c
    NomeFileSicuro = testo
End Function
