Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub

Private Sub Trasferisci_Click()
    Dim Percorso As String
    Dim NomeFileModello
    If TrasferimentoDove = 2 And Not IsNull(Località) Then
        NomeFileTxt = PercorsoDatabase & "AppoggioFile\Tx_" & Me!Località.Column(1) & ".xls"
        LabelNomeFileTxt.Visible = True
        NomeFileTxt.Visible = True
        Beep
        MsgBox "Attenzione!!!. I dati saranno esportati nel file indicato in basso.", vbInformation + vbOKOnly, "Percorso Salvataggio File"
        Percorso = PercorsoDatabase & "AppoggioFile\"
        If Dir(Percorso, vbDirectory) = "" Then
            MkDir (Percorso)
        End If
        NomeFileModello = PercorsoDatabase & "RisultatiStorico.xls"
        FileCopy NomeFileModello, NomeFileTxt
        DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel97, "QryTrasferimentoGare", NomeFileTxt
        DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel97, "QryTrasferimentoLocalità", NomeFileTxt
    ElseIf Not IsNull(Località) Then
        DoCmd.SetWarnings False
        DoCmd.OpenQuery ("QcmdAccodaInStorico")
        DoCmd.OpenQuery ("QcmdAccodaLocalitàInStorico")
        CurrentDb.Execute "Delete * From MiglioriGareStoria"
        DoCmd.OpenQuery ("QcmdMiglioriGareStoria")
        DoCmd.SetWarnings True
        If ResetLocalità = 2 Then
            Dim db As Object
            CurrentDb.Execute "DELETE Località.*, Località.IdLocalità FROM Località WHERE Località.IdLocalità = " & Forms!TrasferisciDatiSuStorico!Località & ";"
        End If
    End If
End Sub
