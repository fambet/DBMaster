Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim fb As OPENFILENAME
Function VerificaImportClSocietaXls()
On Error GoTo err_VerificaImportClSocietaXls
    Dim Testata As String
    Dim TestataOri As String
    Dim campo As Variant
    Dim rcsRecord As Object
    Set rcsRecord = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim Resto As Single
    Dim verifica As Boolean

    rcsRecord.Open "ImportClSOcietaXls", CurrentProject.Connection
    For Each campo In rcsRecord.Fields
        Testata = Testata & campo.Name
    Next
    TestataOri = "TipoSocietàPuntiOriArgBro"
    If Testata = TestataOri Then
        VerificaImportClSocietaXls = -1
    Else
        VerificaImportClSocietaXls = 0
        MsgBox "LE INTESTAZIONI DELLE COLONNE EXCEL DIFFERISCONO DAL MODELLO ORIGINALE." & vbCr & _
                "CORREGGERE IL FILE DI EXCEL E RIPROVARE", vbCritical, "FILE EXCEL ERRATO"
    End If
exit_VerificaImportClSocietaXls:
    Exit Function
err_VerificaImportClSocietaXls:
    GestisciErrore "VerificaImportClSocietaXls"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume exit_VerificaImportClSocietaXls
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
        Dim NomeFileScarti As String
        Dim PercorsoSalvataggio As String
        NomeFileInserito = NomeFile
        DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel7, "ImportClSocietaXls", NomeFileInserito, True
        risposta = VerificaImportClSocietaXls()
        If Not risposta Then
            GoTo Exit_ImportaDati_Click
        End If
        DoCmd.Hourglass True
        DoCmd.OpenQuery "cmdAccodaClSocietaAggiuntiva"
    End If
    DoCmd.Hourglass False
    MsgBox "IMPORTAZIONE TERMINATA", vbInformation, "FINE IMPORTAZIONE"
Exit_ImportaDati_Click:
    On Error Resume Next
    DoCmd.DeleteObject acTable, "ImportClSocietaXls"
    DoCmd.Hourglass False
    Exit Sub
Err_ImportaDati_Click:
    GestisciErrore "ImportaDati_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_ImportaDati_Click
End Sub
