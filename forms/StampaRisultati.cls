Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit

Private Sub Cerca_Click()
On Error GoTo Err_Cerca_Click
    DoCmd.SetWarnings False
    Dim VarTabella As Variant
    Dim risposta As Integer
    Dim DocName As String
    Dim Messaggio As String
    Dim QdfResetPiazzamento As Object
    Dim conIndividuali As Boolean, conStaffette As Boolean   ' tipi di gara nella selezione

    If Me.Passaggi Then
        StampaPassaggi = True
    Else
        StampaPassaggi = False
    End If
    ' rev. 27/12/2026 (Fabio, come DBMeeting): le gare gia' stampate non si
    ' ricalcolano, a meno di spuntare Ricalcolo (vedi DaCalcolare). Le query dei
    ' punti lavorano sulle gare elencate in StampaRisultati: per il calcolo ci
    ' vanno SOLO quelle da calcolare, altrimenti punti e coefficienti delle
    ' altre verrebbero azzerati e non rifatti. Prima della stampa la tabella
    ' si riempie di nuovo con tutta la selezione.
    Call RiempiStampaRisultati(True)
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
    ' Classifica assoluta e per gruppi di categorie: i passi qui sopra hanno
    ' riscritto i punti di queste gare senza rifare la classifica per categoria.
    ' Tornano "non stampate", cosi' la prossima stampa normale le ricalcola.
    If Me.TipoRisultato <> 1 Then
        CurrentDb.Execute "UPDATE GareLocalità SET Stampato = False " & _
                          "WHERE IdGaraLocalità IN (SELECT IdGaraLocalità FROM StampaRisultati)"
    End If
    Select Case Me.TipoRisultato
        Case 1
            For Each VarTabella In SelezioneGara.ItemsSelected
                Forms!inizio!Turno = SelezioneGara.Column(0, VarTabella)
                Forms!inizio!GaraNum = SelezioneGara.Column(1, VarTabella)
                If Not DaCalcolare(VarTabella) Then
                    ' gara gia' stampata: si usano classifica e punti salvati
                ElseIf SelezioneGara.Column(9, VarTabella) = False Then
                    conIndividuali = True
                    Call AggPrimatoInMeetingIscrizioni
                    risposta = StampaRisultati(SelezioneGara.Column(8, VarTabella), SelezioneGara.Column(2, VarTabella))
                Else
                    conStaffette = True
                    risposta = StampaRisultatiStaffetta(SelezioneGara.Column(8, VarTabella), SelezioneGara.Column(2, VarTabella))
                End If
            Next
            If Forms!LocalitàDati!coefficientePunti Then
                DoCmd.SetWarnings False
                DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiMaster"
                DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiMasterZ"
                DoCmd.OpenQuery "QryCalcolaPunteggioCoefficientiAgonisti"
            End If
            ' rev. 27/12/2026 (come DBMeeting): si eseguono le operazioni delle gare
            ' individuali E quelle delle staffette, secondo cosa c'e' nella
            ' selezione. Prima si guardava SelezioneGara.Column(9, VarTabella) a
            ' ciclo finito, quando VarTabella non indica piu' una gara scelta: per
            ' le staffette potevano mancare nomi e parziali dei frazionisti e record.
            If conIndividuali Then Call OperazioniStampaRisultatiIndividuali
            If conStaffette Then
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

            ' calcoli finiti: da qui in poi (stampa e web) tutte le gare scelte
            Call RiempiStampaRisultati(False)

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
    ' calcolo interrotto: punti forse incompleti (es. senza coefficienti). Le
    ' gare in elaborazione tornano "non stampate" e si rifanno la volta dopo.
    On Error Resume Next
    CurrentDb.Execute "UPDATE GareLocalità SET Stampato = False " & _
                      "WHERE IdGaraLocalità IN (SELECT IdGaraLocalità FROM StampaRisultati)"
    Resume Exit_Cerca_Click

End Sub

' Riempie StampaRisultati (elenco delle gare su cui lavorano query e report)
' con le gare selezionate: solo quelle da calcolare, oppure tutte.
Private Sub RiempiStampaRisultati(ByVal soloDaCalcolare As Boolean)
    Dim riga As Variant
    Dim aggiungi As Boolean
    CurrentDb.Execute "Delete * From StampaRisultati"
    For Each riga In SelezioneGara.ItemsSelected
        aggiungi = True
        If soloDaCalcolare Then aggiungi = DaCalcolare(riga)
        If aggiungi Then
            CurrentDb.Execute "INSERT INTO StampaRisultati (IdGaraLocalità) VALUES (" & SelezioneGara.Column(2, riga) & ")"
        End If
    Next riga
End Sub

' True se la gara di quella riga dell'elenco va calcolata.
'   - Sempre con la casella Ricalcolo, e per le classifiche assoluta e per
'     gruppi di categorie.
'   - Sempre le staffette: il calcolo di UNA staffetta riscrive i punti di
'     tutte quelle della manifestazione (QryCalcolaPunteggioStaffette), quindi
'     quelli salvati potrebbero non essere piu' giusti.
'   - Le gare individuali solo se non risultano stampate. Il segno Stampato
'     torna a No quando si modifica un risultato o DBCrono trasferisce tempi;
'     si legge dalla tabella e non dall'elenco, che puo' essere vecchio.
' Se si cambiano punteggi, coefficienti o limiti in Località, le gare restano
' "stampate": spuntare Ricalcolo.
' Durante il calcolo StampaRisultati (Nuoto) segna la gara come stampata: non
' chiamare questa funzione per la stessa gara dopo averla calcolata.
Private Function DaCalcolare(ByVal riga As Variant) As Boolean
    DaCalcolare = True
    If Me.TipoRisultato <> 1 Then Exit Function
    If Nz(Me.Ricalcolo, False) Then Exit Function
    If SelezioneGara.Column(9, riga) <> False Then Exit Function
    DaCalcolare = Not CBool(Nz(DLookup("Stampato", "GareLocalità", "IdGaraLocalità = " & SelezioneGara.Column(2, riga)), False))
End Function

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
    ' rev. 27/12/2026: qui c'era una seconda applicazione dei coefficienti sui
    ' punti, gia' applicati in Cerca_Click subito dopo la classifica. Le query
    ' MOLTIPLICANO il punteggio: eseguite due volte, il coefficiente entrava due
    ' volte (es. 1,2 diventava 1,44) e i punti erano diversi da quelli della
    ' stampa dalla maschera dei risultati. Ora si applicano una volta sola.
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
