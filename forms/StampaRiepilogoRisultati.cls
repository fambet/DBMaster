Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnFile_Click()


    Dim PercorsoFileRete As String
    PercorsoFileRete = ShowFolder(Me.hWnd)
    If PercorsoFileRete <> "" Then
        Me.NomePercorso = PercorsoFileRete
    End If
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click


    DoCmd.Close

Exit_Esci_Click:
    Exit Sub

Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click

End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub Form_Open(Cancel As Integer)
    Me.btnFile.SetFocus
End Sub

Private Sub Società_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , acDialog, Me.Name & ";" & "Società"
On Error GoTo err_Società_NotInList
    Me.Società = Forms!SceltaSocietà!CodSocietà
    DoCmd.Close acForm, "sceltaSocietà"
    If Not IsNull(Me.Società) Then
        Me.Stampa.SetFocus
    End If
exit_Società_NotInList:
    Exit Sub
err_Società_NotInList:
    DoCmd.Close acForm, "sceltaSocietà"
    MsgBox "Nessuna società corrispondente all'inserimento", vbInformation
    Me.Società = ""
    Resume exit_Società_NotInList
End Sub

Private Sub Stampa_Click()
On Error GoTo Err_Stampa_Click

    Dim DocName As String
    Dim DocName2 As String
    Dim Percorso As String
    Dim NomeFile As String
    Dim NomeFile1 As String
    Dim NomeFile2 As String
    Dim NomeFile3 As String
    Dim NomeFileModello As String
    Dim risposta As String
    DocName = "ReportRisultatiGlobale"
    DocName2 = "ReportStaffette"
    Dim nomeCartella As String
    Dim fs As Object
    Dim retVal As Integer

    DoCmd.Hourglass True
    NomeFile = Replace(Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1), ".", "")
    NomeFile = Replace(NomeFile, "'", "")
    NomeFile = Replace(NomeFile, " ", "")
    NomeFile = Replace(NomeFile, """", "")
    NomeFile1 = NomeFile & ".txt"
    NomeFile1 = PercorsoDatabase & "Appoggiofile\" & NomeFile1
    NomeFile2 = NomeFile & ".xls"
    NomeFile2 = PercorsoDatabase & "Appoggiofile\" & NomeFile2
    NomeFile3 = NomeFile & ".csv"
    NomeFile3 = PercorsoDatabase & "Appoggiofile\" & NomeFile3
    Select Case TipoStampa
        Case 1
            risposta = ClassificaSocietà(1000)
            'risposta = ClassificaSocietà(1000, , , 2)
            If Me.FileTxt Then
                risposta = RisultatiTxt(NomeFile1)
                If risposta <> "" Then
                    retVal = MsgBox("ERRORE NELLA PROCEDURA DI CREAZIONE DEL FILE RIEPILOGATIVO DEI RISULTATI IN FORMATO TESTO " & RisultatiTxt & vbCrLf & vbCrLf & _
                    "PER PROSEGUIRE CON LA CRAZIONE DEGLI ALTRI FILE (excel e dbsocieta) premere ""OK"" ALTRIMENTI ANNULLA", vbExclamation + vbOKCancel + vbDefaultButton1, "ERRORE FILE RISULTATI TXT")
                    If retVal = vbCancel Then Exit Sub
                End If
            End If
            If Me.dbmeeting Then
                risposta = EsportaFedernuoto(2)
                If risposta <> "" Then
                    retVal = MsgBox("ERRORE NELLA PROCEDURA DI CREAZIONE DEL FILE DI ESPORTAZIONE PER DBSOCIETA (" & RisultatiTxt & ")", vbInformation, "ERRORE FILE ESPORTAZIONE DBSOCIETA")
                End If
            End If
            If Me.FileExcel Then
                NomeFileModello = PercorsoDatabase & "modelli\" & "Risultati_ori.xls"
                FileCopy NomeFileModello, NomeFile2
                DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel97, "QryEsportaRisultatiXls", NomeFile2
            End If
            DoCmd.SetWarnings True

            MsgBox "ELABORAZIONE FILE DEI RISULTATI TERMINATA", vbInformation, "ELABORAZIONE FILE"
        Case 2
            If Me.NomePercorso <> "" Then
                Set fs = CreateObject("scripting.filesystemobject")
                If fs.FileExists(NomeFile1) Or fs.FileExists(NomeFile2) Or fs.FileExists(NomeFile3) Then
                    If Me.FileTxt Then
                        fs.CopyFile NomeFile1, Me.NomePercorso & "\", True
                    End If
                    If Me.FileExcel Then
                        fs.CopyFile NomeFile2, Me.NomePercorso & "\", True
                    End If
                    If Me.dbmeeting Then
                        fs.CopyFile NomeFile3, Me.NomePercorso & "\", True
                    End If
                    MsgBox "COPIA DEI FILE ESEGUITA", vbInformation, "COPIA FILE"
                Else
                    MsgBox "ATTENZIONE!!!" & vbCrLf & "UNO O PIU FILE GENERATI DALLA ELABORAZIONE DEI RISULTATI NON RISULTA PRESENTE. " & vbCrLf & vbCrLf & _
                    "RIPETERE L'ELABORAZIONE DEI RISULTATI.", vbExclamation, "FILE DEI RISULTATI MANCANTE"
                End If
            Else
                MsgBox "PERCORSO DI COPIA NON IMPOSTATO", vbCritical, "PERCORSO DI COPIA NON VALIDO"
                Me.btnFile.SetFocus
            End If
        Case 3
            DoCmd.OpenReport DocName, A_PREVIEW
    End Select

Exit_Stampa_Click:
On Error Resume Next
    Set fs = Nothing
    DoCmd.SetWarnings True
    DoCmd.Echo True
    DoCmd.Hourglass False
    Exit Sub
Err_Stampa_Click:
    GestisciErrore "Stampa_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Stampa_Click
End Sub

Private Sub TipoStampa_AfterUpdate()
    If Me.TipoStampa <> 2 Then
        Me.btnFile.Enabled = False
        Me.NomePercorso = ""
    Else
        Me.btnFile.Enabled = True
        Me.btnFile.SetFocus
    End If
    If Me.TipoStampa <> 3 Then
        Me.Società.Enabled = False
        Me.Società.Locked = True
    Else
        Me.Società.Enabled = True
        Me.Società.Locked = False
        Me.Società.SetFocus
    End If
    If Me.TipoStampa = 1 Then
        Me.Stampa.SetFocus
    End If
End Sub
