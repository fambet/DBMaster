Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit

Private Sub Cerca_Click()
On Error GoTo Err_Cerca_Click
    DoCmd.SetWarnings False
    Dim rcsSelgare As Object
    Set rcsSelgare = CreateObject("ADODB.Recordset")   ' late binding (era: As New ADODB.Recordset)
    Dim VarTabella As Variant
    Dim risposta As Integer
    Dim DocName As String
    Dim Messaggio As String
    Dim QdfResetPiazzamento As Object

    If Me.Passaggi Then
        StampaPassaggi = True
    Else
        StampaPassaggi = False
    End If
    CurrentDb.Execute "Delete * From StampaRisultati"
    rcsSelgare.Open "StampaRisultati", CurrentProject.Connection, adOpenKeyset, adLockOptimistic
    For Each VarTabella In SelezioneGara.ItemsSelected
        rcsSelgare.AddNew
        rcsSelgare!IdGaraLocalità = SelezioneGara.Column(2, VarTabella)
        rcsSelgare.Update
    Next
    Call AggPuntiTabellari(1)
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "cmdResetPunteggi"
    If Me.StampaPremiazioni Then
        Premiazioni = True
        Forms!ImpostaLocalitàMeeting!NumPremiazioni = Me.NumPremiazioni
        Me.StampaPremiazioni = False
    End If
    If Me.TipoRisultato = 3 Then
        flgStampaClGruppiCat = True
    Else
        flgStampaClGruppiCat = False
    End If
    Forms!ImpostaLocalitàMeeting!SaltoPaginaSesso = Me.SaltoPaginaSesso
    Forms!ImpostaLocalitàMeeting!StampaIntestazione = Me.Intestazione
    If Forms!LocalitàDati!coefficientePunti Then
        DoCmd.SetWarnings False
        CurrentDb.Execute "delete * from Coefficienti"
        DoCmd.OpenQuery "cmdAccodaCoefficienti"
    End If
    Select Case Me.TipoRisultato
        Case 1
            For Each VarTabella In SelezioneGara.ItemsSelected
                Forms!inizio!Turno = SelezioneGara.Column(0, VarTabella)
                Forms!inizio!GaraNum = SelezioneGara.Column(1, VarTabella)
                'rcsSelgare.AddNew
                'rcsSelgare!IdGaraLocalità = SelezioneGara.Column(2, VarTabella)
                'rcsSelgare.Update
                If SelezioneGara.Column(9, VarTabella) = False Then
                    Call AggPrimatoInMeetingIscrizioni
                    risposta = StampaRisultati(SelezioneGara.Column(8, VarTabella), SelezioneGara.Column(2, VarTabella))
                Else
                    risposta = StampaRisultatiStaffetta(SelezioneGara.Column(8, VarTabella), SelezioneGara.Column(2, VarTabella))
                End If
            Next
            If Forms!LocalitàDati!coefficientePunti Then
                DoCmd.SetWarnings False
                DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiMaster"
                DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiMasterZ"
                DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiAgonisti"
            End If
            If SelezioneGara.Column(9, VarTabella) = False Then
                Call OperazioniStampaRisultatiIndividuali
            Else
                DoCmd.SetWarnings False
                'Call AggStaffetteRigaAtleti 'eseguito in operazionistampastaffette
                'DoCmd.OpenQuery "cmdAggStaffetteRigaAtleti" 'in presenza del dettaglio atleti aggiorna descstaffettone con nomi e tempi
                Call OperazioniStampaStaffette
            End If

            If Forms!LocalitàDati!LimiteGareClMSocieta <> 100 Then
                Call AzzeraPunteggiClassificaLimiteFisso 'azzera punteggi con limite classiffica fisso gara individuale e categoria
            ElseIf Forms!LocalitàDati!Percentualepunteggi <> 100 Then
                Call AzzeraPunteggiClassificaProporzionale 'azzera punteggi con limite classifica proporzionale gara individuale e categoria
            End If
            If Forms!LocalitàDati!PercentualepunteggiStaff <> 100 Then
                Call AzzeraPunteggiClassificaProporzionaleStaffette
            End If

            If Not Me.StampaFin Then
                DocName = "ReportRisultati"
            Else
                DoCmd.OpenQuery "cmdEsportaPerFedernuotoAggIscrittiOnLine"
                DocName = "ReportRisultatiFin"
            End If

            If Me.risultatiWeb <> 2 Then
                If DCount("IdGaraLocalità", "qryRisultatiInStampa") = 0 Then
                    Beep
                    Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
                    MsgBox Messaggio
                Else
                    DoCmd.OpenReport DocName, acViewPreview
                End If
            End If
            If Me.risultatiWeb < 3 Then
                Call trasferisciRisultatiWeb(Me.Passaggi * -1)
            End If

            'DoCmd.OpenReport DocName, acViewPreview
            Set rcsSelgare = Nothing
            DoCmd.Hourglass False
        Case 2
            For Each VarTabella In SelezioneGara.ItemsSelected
                If SelezioneGara.Column(9, VarTabella) = False Then
                    If Me.AssolutaPunti = False Then
                        risposta = ClassificaAssoluta(SelezioneGara.Column(2, VarTabella))
                    Else
                        risposta = ClassificaAssolutaPunti(SelezioneGara.Column(2, VarTabella))
                    End If
                Else
                    If Me.AssolutaPunti = False Then
                        risposta = ClassificaAssolutaStaffette(SelezioneGara.Column(2, VarTabella))
                    Else
                        risposta = ClassificaAssolutaPuntiStaffette(SelezioneGara.Column(2, VarTabella))
                    End If
                End If
            Next
            Set rcsSelgare = Nothing
            DoCmd.Hourglass False
            If DCount("CodiceAtleta", "QryStampaRisultatiClAssoluta") = 0 Then
                Beep
                Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
                MsgBox Messaggio
                Exit Sub
            End If
            DocName = "ReportRisultatiClAssoluta"
            DoCmd.OpenReport DocName, acViewPreview, , , , Me.AssolutaPunti
        Case 3
            For Each VarTabella In SelezioneGara.ItemsSelected
                If Me.GruppiCatPunti = False Then
                    risposta = ClassificaGruppiCat(SelezioneGara.Column(2, VarTabella))
                Else
                    risposta = ClassificaGruppiCatPunti(SelezioneGara.Column(2, VarTabella))
                End If
            Next
            Set rcsSelgare = Nothing
            DoCmd.Hourglass False
            If DCount("CodiceAtleta", "QryStampaRisultatiClGruppiCat") = 0 Then
                Beep
                Messaggio = "Nessun Risultato valido da stampare: inserire almeno un risultato ed il relativo tempo gara"
                MsgBox Messaggio
                Exit Sub
            End If
            DocName = "ReportRisultatiGruppiCat"
            DoCmd.OpenReport DocName, acViewPreview
    End Select
Exit_Cerca_Click:
    On Error Resume Next
    StampaPremiazioni = False
    Me.StampaPremiazioni = False
    DoCmd.SetWarnings True
    Exit Sub

Err_Cerca_Click:
    DoCmd.SetWarnings True
    DoCmd.Echo True
    MsgBox Error$
    Resume Exit_Cerca_Click

End Sub
Private Sub Deselezione_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To SelezioneGara.ListCount - 1
        SelezioneGara.Selected(IntIndice) = True
    Next
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_Activate()
    If Forms!inizio!Comitato = "fin" Then
        Me.lblStampaFin.Visible = True
        Me.StampaFin.Visible = True
    Else
        Me.lblStampaFin.Visible = False
        Me.StampaFin.Visible = False
    End If
    If Forms!LocalitàDati!risultatiWeb = 1 Then
        Me.OpzioneRisultatiWeb.Enabled = True
        Me.OpzioneRisultatiWebStampa.Enabled = True
    End If
End Sub

Private Sub Form_Close()
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
Private Sub Seleziona_Click()
    Dim IntIndice As Variant
    For IntIndice = 0 To SelezioneGara.ListCount - 1
        SelezioneGara.Selected(IntIndice) = False
    Next
    Me.Refresh
End Sub
Sub OperazioniStampaRisultatiIndividuali()
    If Forms!LocalitàDati!coefficientePunti Then
        DoCmd.SetWarnings False
        CurrentDb.Execute "delete * from Coefficienti"
        DoCmd.OpenQuery "cmdAccodaCoefficienti"
        DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiMaster"
        DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiAgonisti"
    End If
    If Forms!LocalitàDati!GestioneRecord Then
        DoCmd.SetWarnings False
        DoCmd.OpenQuery "cmdTempiRecordAggIdRecordInGare"
        DoCmd.OpenQuery "cmdTempiRecordResetPrimatoInGare"
        DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInGare"
        DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInGareNuovi"
    End If
End Sub
Sub OperazioniStampaStaffette()
    DoCmd.SetWarnings False
    Call AggStaffetteRigaAtleti
    If Forms!LocalitàDati!GestioneRecord Then
        'DoCmd.OpenQuery "cmdAggStaffetteRigaAtleti" 'in presenza del dettaglio atleti aggiorna descstaffettone con nomi e tempi
        DoCmd.OpenQuery "cmdTempiRecordAggIdRecordInStaffette"
        DoCmd.OpenQuery "cmdTempiRecordResetPrimatoInStaffette"
        DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInStaffette"
        DoCmd.OpenQuery "cmdTempiRecordAggPrimatoInStaffetteNuovi"
    End If
End Sub
