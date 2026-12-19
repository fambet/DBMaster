Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim fb As OPENFILENAME
Sub AccodaRecord()
On Error GoTo err_Accodarecord
    Dim rcsTempiRecordImp As Object
    Set rcsTempiRecordImp = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim Stringa As String
    Dim Distanza As Integer
    Dim Min As Integer
    Dim Sec As Integer
    Dim Cent As Integer

    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdImportaRecordXls"
    rcsTempiRecordImp.Open "TempiRecordImp", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    Do Until rcsTempiRecordImp.EOF
        Stringa = rcsTempiRecordImp!Tempo
        If mID(rcsTempiRecordImp!Gara, 2, 1) <> "X" Then
            Distanza = CInt(Left(rcsTempiRecordImp!Gara, Len(rcsTempiRecordImp!Gara) - 2)) * 4
        End If
        Min = TempoIsMin(Stringa, Distanza)
        If Stringa <> "" Then
            Sec = TempoIsSec(Stringa)
        Else
            Sec = 0
        End If
        If Stringa <> "" Then
            Cent = TempoIsCent(Stringa)
        Else
            Cent = 0
        End If
        rcsTempiRecordImp!Min = Min
        rcsTempiRecordImp!Sec = Sec
        rcsTempiRecordImp!Cent = Cent
        rcsTempiRecordImp.MoveNext
    Loop
    DoCmd.OpenQuery "cmdTempiRecordAccoda"
exit_AccodaRecord:
    On Error Resume Next
    Set rcsTempiRecordImp = Nothing
    Exit Sub
err_Accodarecord:
    GestisciErrore "AccodaRecord"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_AccodaRecord
End Sub
Function VerificaImportRecordXls()
On Error GoTo err_VerificaImportRecordXls
    Dim Testata As String
    Dim TestataOri As String
    Dim campo As Variant
    Dim rcsRecord As Object
    Set rcsRecord = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim resto As Single
    Dim verifica As Boolean

    rcsRecord.Open "ImportRecordXls", CurrentProject.Connection
    For Each campo In rcsRecord.Fields
        Testata = Testata & campo.Name
    Next
    TestataOri = "CatSessoGaraAtletaSocietaTempoAnnoRifVascaLocalitaDataRif"
    If Testata = TestataOri Then
        Do Until rcsRecord.EOF
            On Error Resume Next
            resto = rcsRecord!Tempo Mod 1
            If Err.Number = 0 Then
                verifica = True
            End If
            On Error GoTo 0
            If verifica Or InStr(rcsRecord!Tempo, ":") > 0 Then
                MsgBox "LE CELLE CONTENENTI IL TEMPO DEVONO AVERE UN FORMATO TESTO, " & vbCrLf & _
                        "E LE VARIE COMPONENTI (MIN-SEC-CENT) DEVONO ESSERE SEPARATE DA UN CARATTRE " & _
                        "QUALE SPAZIO, VIRGOLA, APICE ECC.." & vbCrLf & "NON DEVONO ESSERE UTILIZZATI IL PUNTO " & _
                        "ED I DUE PUNTI POICHE' POTREBBERO ORIGINARE PROBLEMI NELL'IMPORTAZIONE.", _
                        vbCritical, "FILE EXCEL CON CELLA TEMPO ERRATA"
                Exit Do
            End If
            rcsRecord.MoveNext
        Loop
        If rcsRecord.EOF Then
            VerificaImportRecordXls = -1
        Else
            VerificaImportRecordXls = 0
        End If
    Else
        VerificaImportRecordXls = 0
        MsgBox "LE INTESTAZIONI DELLE COLONNE EXCEL DIFFERISCONO DAL MODELLO ORIGINALE." & vbCr & _
                "CORREGGERE IL FILE DI EXCEL E RIPROVARE", vbCritical, "FILE EXCEL ERRATO"
    End If
exit_VerificaImportRecordXls:
    Exit Function
err_VerificaImportRecordXls:
    GestisciErrore "VerificaImportRecordXls"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_VerificaImportRecordXls
End Function

Private Sub btnFile_Click()
On Error GoTo Err_btnFile_Click
    Dim risposta As Integer

    If Not IsNull(Me.NomeFile) Then
        risposta = ShowFile(Me, fb, NomeFile)
    Else
        risposta = ShowFile(Me, fb, , "xls")
    End If
    If risposta <> 0 Then
        NomeFile = Left(fb.lpstrFile, InStr(fb.lpstrFile, vbNullChar) - 1)
    End If
exit_btnFile_Click:
    On Error Resume Next
    DoCmd.DeleteObject acTable, "ImportRecordXls"
    DoCmd.Hourglass False
    Exit Sub
Err_btnFile_Click:
    GestisciErrore "btnFile_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_btnFile_Click
End Sub

Private Sub Esci_Click()
    DoCmd.Close
End Sub
Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub ImportaDati_Click()
On Error GoTo Err_ImportaDati_Click
    Dim risposta As Integer
    Dim NomeFileInserito As String
    If Len(Me.NomeFile) > 0 Then
    On Error Resume Next
        Dim NomeFileScarti As String
        Dim PercorsoSalvataggio As String
        risposta = ResetRecordManifestazione()
    On Error GoTo Err_ImportaDati_Click
        NomeFileInserito = NomeFile
        DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel7, "ImportRecordXls", NomeFileInserito, True
        risposta = VerificaImportRecordXls()
        If Not risposta Then
            GoTo Exit_ImportaDati_Click
        End If
        risposta = MsgBox("RICORDARSI CHE LE CATEGORIE STANDARD SONO LE SEGUENTI:" & vbCrLf & vbCrLf & _
        "Sigla   Descrizione" & vbCrLf & vbCrLf & _
        " - 14   Under 17" & vbCrLf & _
        " - 17   Under 20" & vbCrLf & _
        " - 20   M 20" & vbCrLf & _
        " - 25   M 25" & vbCrLf & _
        " - 30   M 30" & vbCrLf & _
        " - 35   M 35" & vbCrLf & _
        " - 40   M 40" & vbCrLf & _
        " - 45   M 45" & vbCrLf & vbCrLf & _
        "IL FILE EXCEL DEVE CONTENERE GLI STESSI RIFERIMENTI ALTRIMENTI LE ASSEGNAZIONI DEGLI EVENTUALI " & _
        "NUOVI RECORD RISULTERA FALSATA", vbInformation + vbOKCancel + vbDefaultButton1, "AVVISO DEFINIZIONE CATEGORIE")
        If risposta = vbCancel Then
            GoTo Exit_ImportaDati_Click
        End If
        DoCmd.Hourglass True
        Call AccodaRecord
    End If
    DoCmd.OpenQuery "cmdTempiRecordAggIdRecord"
    DoCmd.OpenQuery "cmdTempiRecordAccodaAtleti"
    DoCmd.OpenQuery "cmdAggTempiRecordAtleti"
    DoCmd.OpenQuery "cmdTempiRecordAggIdRecordInGare"
    DoCmd.OpenQuery "cmdTempiRecordAggIdRecordInStaffette"
    DoCmd.Hourglass False
    MsgBox "IMPORTAZIONE TERMINATA", vbInformation, "FINE IMPORTAZIONE"
Exit_ImportaDati_Click:
    On Error Resume Next
    CurrentDb.Execute "delete * from TempiRecordImp"
    DoCmd.DeleteObject acTable, "ImportRecordXls"
    DoCmd.Hourglass False
    Exit Sub
Err_ImportaDati_Click:
    GestisciErrore "ImportaDati_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_ImportaDati_Click
End Sub
