Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub AggiungiStaffetta_Click()
    Dim db As Object
    Dim rcsRicevute As Object
    Set db = CurrentDb()
    Set rcsRicevute = db.OpenRecordset("Ricevute")
    rcsRicevute.AddNew
    rcsRicevute!IdLocalità = Forms!ImpostaLocalitàMeeting!CercaLocalità
    rcsRicevute!DescLocalità = Forms!LocalitàDati!Descrizione
    rcsRicevute!CodSocietà = Me.CodSocietà
    rcsRicevute!Società = Me.Società
    rcsRicevute!Staffetta = True
    rcsRicevute!DescIscrizione = "Staffetta"
    If Forms!ImpostaLocalitàMeeting!QuoteFisse Then
        rcsRicevute!QuotaPerGara = DLookup("QuotaPerGara", "QryQuoteIscrizioni", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Staffetta = -1")
    Else
        rcsRicevute!QuotaPerGara = DLookup("Importo", "QuotaPerGara", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità & " and Staffetta = -1 and NumGare = 1")
    End If
    rcsRicevute.Update
    Me.Requery
End Sub

Private Sub CercaSocietà_AfterUpdate()
    Me.SelezioneDaElenco = False
    Me.Requery
    If Me.CercaSocietà <> "" Then
        Me.Totale.Visible = True
    Else
        Me.Totale.Visible = False
    End If
End Sub

Private Sub CercaSocietàElenco_AfterUpdate()
    Me.CercaSocietà = Me.CercaSocietàElenco
    Me.SelezioneDaElenco = True
    Me.Requery
    If Me.CercaSocietà <> "" Then
        Me.Totale.Visible = True
    Else
        Me.Totale.Visible = False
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

Private Sub Form_GotFocus()
    Me.Numero.SetFocus
End Sub

Private Sub Form_Open(Cancel As Integer)
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1) & " - T" & Forms!ImpostaLocalitàMeeting!Turno
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAggRicevuteDescSocieta"
    DoCmd.SetWarnings True
    If Me.RecordsetClone.EOF Then
        DoCmd.SetWarnings False
        DoCmd.OpenQuery "QCmdRisultatiGen"
        If Forms!LocalitàDati!QuoteIscrizioniFisse Then
            DoCmd.OpenQuery "QCmdCreaRicevuteTipo1"
            DoCmd.OpenQuery "QCmdRicevuteTipo1"
        Else
            DoCmd.OpenQuery "QCmdCreaRicevuteTipo2"
            DoCmd.OpenQuery "QCmdRicevuteTipo2"
        End If
        DoCmd.OpenQuery "cmdAggRicevuteOrganizzazione"
        Call ProgressivoRicevute
        Me.Requery
        CurrentDb.Execute "Delete * from RisultatiGen"
        CurrentDb.Execute "Delete * from RicevuteT1"
        CurrentDb.Execute "Delete * from RicevuteT2"
        DoCmd.SetWarnings True
    End If
End Sub

Private Sub ImportoVersato_AfterUpdate()
    If Me.ImportoVersato > 0 Then
        Me.Pagato = True
    End If
End Sub

Private Sub Numero_AfterUpdate()
    'DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
    Me.ImportoTot = Me.Numero * Me.QuotaPerGara
    Me.Recalc
End Sub

Private Sub Pagato_AfterUpdate()
    If Not Me.Pagato Then
        Me.ImportoVersato = 0
    Else
        If Me.ImportoVersato = 0 Then
            Me.ImportoVersato = Me.ImportoTot
        End If
    End If
End Sub
Private Sub StampaRicevutaSingola_Click()
On Error GoTo Err_StampaRicevutaSingola_Click
    Dim risposta As Integer
    DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
    Me.CercaSocietà = Me.Società
    Me.Requery
    If Me.ImportoVersato = 0 Then
        risposta = MsgBox("ATTENZIONE!!!" & vbCrLf & "Non è stato smarcato il pagamento o inserita la quota versata" & vbCrLf & vbCrLf & "VUOI EFFETTUARE COMUNQUE LA STAMPA DELLA RICEVUTA?", vbInformation + vbYesNo + vbDefaultButton2, "Avviso nessuna quota inserita")
        If risposta = vbNo Then
            Me.Pagato.SetFocus
            Exit Sub
        End If
    End If
    Dim stDocName As String

    stDocName = "Ricevute"
    DoCmd.OpenReport stDocName, acPreview

Exit_StampaRicevutaSingola_Click:
    Exit Sub

Err_StampaRicevutaSingola_Click:
    GestisciErrore "StampaRicevutaSingola_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_StampaRicevutaSingola_Click

End Sub
Private Sub StampaRicevuteTutte_Click()
On Error GoTo Err_StampaRicevuteTutte_Click

    Me.CercaSocietà = Null
    Me.SelezioneDaElenco = False
    Me.Requery
    DoCmd.DoMenuItem acFormBar, acRecordsMenu, acSaveRecord, , acMenuVer70
    Dim stDocName As String

    stDocName = "Ricevute"
    DoCmd.OpenReport stDocName, acPreview

Exit_StampaRicevuteTutte_Click:
    Exit Sub

Err_StampaRicevuteTutte_Click:
    GestisciErrore "StampaRicevuteTutte_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_StampaRicevuteTutte_Click

End Sub
Private Sub AggiornaIscrizioni_Click()
On Error GoTo Err_AggiornaIscrizioni_Click
    Dim NumRicevutaTemp As Long
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdAccodaNumRicevutaTemp"
    NumRicevutaTemp = Nz(DLookup("NumRicevuta", "qryNumRicevutaTempMin"), 0)
    If NumRicevutaTemp <> Forms!LocalitàDati!OffsetRicevute Then
        CurrentDb.Execute "delete * from NumRicevutaTemp"
    End If

    Call AggRicevute
    Me.Requery
Exit_AggiornaIscrizioni_Click:
    DoCmd.SetWarnings True
    Exit Sub

Err_AggiornaIscrizioni_Click:
    GestisciErrore "AggiornaIscrizioni_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_AggiornaIscrizioni_Click
End Sub
