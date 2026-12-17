Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim fb As OPENFILENAME
Private Sub btnFile_Click()
On Error GoTo Err_btnFile_Click
    Dim risposta As Integer
    Dim estensione As String
    estensione = "xls"
    risposta = ShowFile(Me, fb, NomeFile, estensione)
    If risposta <> 0 Then
        NomeFile = Left(fb.lpstrFile, InStr(fb.lpstrFile, vbNullChar) - 1)
    Else
        NomeFile = ""
    End If
exit_btnFile_Click:
    Exit Sub

Err_btnFile_Click:
    GestisciErrore "btnFile_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_btnFile_Click
End Sub
Private Sub CancellaAssenti_Click()
On Error GoTo Err_CancellaAssenti_Click
    Dim risposta As Integer
    Dim NomeFileInserito As String
    Dim NomeFileTempi As String
    Dim StringaComando As String
    Dim strRisposta As String
    Dim MessaggioCanc As String
    Dim MessaggioRipristino As String

    'Forms!Parametri!ParametroTesto2 = Me.NomeFile2
    If NomeFile = "" Then
        Beep
        MsgBox "Attenzione!!!" & vbCrLf & "Per importare i dati da cancellare è necessario iserire il percorso del file dati.", vbCritical, "Inserire Società"
        Exit Sub
    End If

    NomeFileInserito = Me.NomeFile
    MessaggioCanc = "ATTENZIONE!!!" & vbCrLf & vbCrLf & "CONFERMANDO LA SCELTA SARANNO AGGIORNATE LE ASSENZE GARA CON I DATI PRESENTI NEL FILE IMPORTATO"
    MessaggioRipristino = "ATTENZIONE!!!" & vbCrLf & vbCrLf & "CONFERMANDO LA SCELTA SARANNO RIPRISTINATE LE ASSENZE GARA CON I DATI PRESENTI NEL FILE IMPORTATO"
    If Me.RipristinaAssenti = 0 Then
        risposta = MsgBox(MessaggioCanc, vbInformation + vbOKCancel + vbDefaultButton2, "Conferma importazione")
    Else
        risposta = MsgBox(MessaggioRipristino, vbInformation + vbOKCancel + vbDefaultButton2, "Conferma importazione")
    End If
    If risposta = vbOK Then
        DoCmd.SetWarnings False
        CurrentDb.Execute "delete * from RegGareAssenti"
        DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel7, "ImportAssentiXls", NomeFileInserito, True
        CurrentDb.Execute "INSERT INTO RegGareAssenti ( registrazione, IdLocalità ) SELECT ImportAssentiXls.registrazione, " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " AS IdLocalità FROM ImportAssentiXls;"
        If Me.RipristinaAssenti = 0 Then
            DoCmd.OpenQuery "CmdAggiornaAssenzeGaraDaFile"
        Else
            DoCmd.OpenQuery "CmdAggiornaAssenzeGaraDaFileRipristino"
        End If
    End If
    DoCmd.SetWarnings True
    DoCmd.Echo True
    DoCmd.Hourglass False
Exit_CancellaAssenti_Click:
    On Error Resume Next
    DoCmd.DeleteObject acTable, "ImportAssentiXls"
    CurrentDb.Execute "delete * from RegGareAssenti"
    Exit Sub
Err_CancellaAssenti_Click:
    DoCmd.SetWarnings True
    DoCmd.Echo True
    DoCmd.Hourglass False
    Beep
    If Err.Number = 3078 Then
        MsgBox "File non trovato"
    Else
        MsgBox Err.Description
    End If
    Resume Exit_CancellaAssenti_Click
End Sub

Private Sub Esci_Click()
    DoCmd.Close
End Sub
Private Sub Form_Activate()
    If IsNull(NomeFile) Or Trim(NomeFile) = "" Then
        NomeFile = PercorsoDatabase & "ImportaAssenti.xls"
    End If
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
