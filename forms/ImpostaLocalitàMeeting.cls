Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit
Private Sub Apri_Click()
On Error GoTo Err_Apri_Click
    Dim db As Object
    Dim i As Integer
    Set db = CurrentDb
    If IsNull(CercaLocalità) Then
        Beep
        MsgBox "Occorre inserire la località del meeting", 16, "Compilazione località"
        DoCmd.GoToControl "CercaLocalità"
        Exit Sub
    End If
    Dim QLocalità As Object
    Dim Località As Object
    Set QLocalità = db.QueryDefs("LocalitàQ")
    QLocalità.Parameters("LocalitàImp") = CercaLocalità
    Set Località = QLocalità.OpenRecordset()
    Località.Edit
    Località!Comitato = Comitato
    Località!Organizzazione = Organizzazione
    Località!Intervallo = Me.Intervallo
    Località!GestioneRecord = Me.GestioneRecord
    Località!ClassificaVeterani = Me.ClassificaVeterani
    Località!PunteggioFasce = Me.PunteggioFasce
    Località.Update

    ' 01/01/2027: la maschera per batteria mostra dati della manifestazione e del
    ' turno di prima, quindi si chiude (prima della scheda, da cui puo' dipendere).
    Call ChiudiMascheraSeAperta("RisultatiPerBatteria")
    If Caricata("RisultatiConRegistrazione") Then
        DoCmd.Close acForm, "RisultatiConRegistrazione", acSaveNo
    End If
    If Caricata("StaffetteRisultati") Then
        DoCmd.Close acForm, "StaffetteRisultati", acSaveNo
    End If
    If Caricata("StaffetteIscrizioni") Then
        DoCmd.Close acForm, "StaffetteIscrizioni", acSaveNo
    End If
    For i = 0 To Forms.Count - 1
        Forms(i).Requery
    Next

    DoCmd.OpenForm ("Inizio")
    Forms!inizio!Località.Caption = Me.CercaLocalità.Column(1)
    'If Agg = 1 Then
        'Aggiornamento
        'Dim TAggiornamento As Object
        'Set TAggiornamento = Db.OpenRecordset("Aggiornamento")
        'TAggiornamento.Edit
        'TAggiornamento!Aggiornamento = 0
        'TAggiornamento.Update
    'End If

    'DoCmd.OpenForm ("Inizio")
    'Forms!Inizio!Località.Caption = DLookup("Località", "Località", "IdLocalità =" & Me.CercaLocalità)
    Forms!ImpostaLocalitàMeeting.Visible = False
Exit_Apri_Click:
    Exit Sub
Err_Apri_Click:
    GestisciErrore "Apri_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Error$)
    Resume Exit_Apri_Click
End Sub
Private Sub CercaLocalità_AfterUpdate()
    Dim sqlTxt As String
    Dim Anno1 As Integer
    Dim Anno2 As Integer
    Dim sqlAggEtaStaffetta As String

    If CercaLocalità <> "" Then
        DoCmd.OpenForm "LocalitàDati", acNormal, , , acFormEdit, acHidden
        'Percorso = PercorsoDatabase & "AppoggioFile\"
        LabelOrganizzazione.Visible = True
        Comitato.Visible = True
        LabelComitato.Visible = True
        Organizzazione.Visible = True
        LabelturnoGare.Visible = True
        Turno.Visible = True
        If Forms!inizio!Comitato = "fin" Then
            LabelClassificaVeterani.Visible = True
            ClassificaVeterani.Visible = True
        End If
        'LabelPercorso.Visible = True
        'Percorso.Visible = True
        LabelIntervallo.Visible = True
        Me.Intervallo.Visible = True
        Me.LabelGestioneRecord.Visible = True
        Me.GestioneRecord.Visible = True
        Me.coefficientePunti.Visible = True
        Me.labelCoefficientePunti.Visible = True
        Me.LabelClassificafasce.Visible = True
        Me.PunteggioFasce.Visible = True
        Me.LabelOffsetRicevute.Visible = True
        Me.OffsetRicevute.Visible = True
        Me.LabelStaffettaVirtuale.Visible = True
        Me.StaffettaVirtuale.Visible = True
        Me.LabelStaffettePuntiTabDoppi.Visible = True
        Me.StaffettePuntiTabDoppi.Visible = True

        ClassificaVeterani = Forms!LocalitàDati!ClassificaVeterani 'DLookup("ClassificaVeterani", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        Organizzazione = Forms!LocalitàDati!Organizzazione 'DLookup("Organizzazione", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        Comitato = Forms!LocalitàDati!Comitato 'DLookup("Comitato", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        PunteggioMinimoGare = Forms!LocalitàDati!PunteggioMinimoGare 'DLookup("PunteggioMinimoGare", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        PunteggioMinimoStaffette = Forms!LocalitàDati!PunteggioMinimoStaffette 'DLookup("PunteggioMinimoStaffette", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        NumCorsie = Forms!LocalitàDati!NCorsie 'DLookup("NCorsie", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        OrdinamentoTempi = Forms!LocalitàDati!OrdinamentoTempi 'DLookup("OrdinamentoTempi", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        'Riepilogo = Forms!LocalitàDati!Riepilogo 'DLookup("Riepilogo", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        QuoteFisse = Forms!LocalitàDati!QuoteIscrizioniFisse 'DLookup("QuoteIscrizioniFisse", "Località", "IdLocalità = " & Forms!ImpostaLocalitàMeeting!CercaLocalità)
        Me.GestioneRecord = Forms!LocalitàDati!GestioneRecord
        Me.Intervallo = Forms!LocalitàDati!Intervallo
        Me.PunteggioFasce = Forms!LocalitàDati!PunteggioFasce
        Call aggiornaPrimatoCat
        Call aggRecordIscrizioneT
        Me.coefficientePunti = Forms!LocalitàDati!coefficientePunti
        sqlAggEtaStaffetta = "UPDATE Categorie SET Categorie.EtaStaffetta = [età]-([AnnoRif]-DatePart(""yyyy"",DLookUp(""DataManifestazione"",""Località"",""IdLocalità = forms!ImpostaLocalitàmeeting!CercaLocalità"")))"
        CurrentDb.Execute (sqlAggEtaStaffetta)
        'Me.TimerInterval = 60000
        Me.OffsetRicevute = Forms!LocalitàDati!OffsetRicevute
        Me.StaffettaVirtuale = Forms!LocalitàDati!StaffettaVirtuale
        Me.StaffettePuntiTabDoppi = Forms!LocalitàDati!StaffettePuntiTabDoppi
    End If
    ' 01/01/2027: la maschera per batteria mostra dati della manifestazione e del
    ' turno di prima, quindi si chiude (prima della scheda, da cui puo' dipendere).
    Call ChiudiMascheraSeAperta("RisultatiPerBatteria")
    If Caricata("RisultatiConRegistrazione") Then
        DoCmd.Close acForm, "RisultatiConRegistrazione", acSaveNo
        Me.Visible = False
        DoCmd.OpenForm ("Inizio")
        Forms!inizio!Località.Caption = Forms!LocalitàDati!Località 'DLookup("Località", "Località", "IdLocalità =" & Me.CercaLocalità)
    End If
    DoCmd.SetWarnings False
    If Forms!LocalitàDati!AnnoFuoriGara > Forms!LocalitàDati!AnnoFuoriGaraOld Then
        Anno1 = Forms!LocalitàDati!AnnoFuoriGaraOld
        Anno2 = Forms!LocalitàDati!AnnoFuoriGara
        sqlTxt = "UPDATE MeetingIscrizioni INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = " & _
            "MeetingAtleti.CodiceAtleta SET MeetingIscrizioni.GaraValida = True WHERE MeetingAtleti.AnnoNascita " & _
            "Between " & Anno1 & " And " & Anno2 - 1 & " AND MeetingIscrizioni.IdLocalità = " & [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
        CurrentDb.Execute sqlTxt
    End If
    provinceToscane = "PI,AR,FI,LI,LU,MS,PT,PO,GR,SI"
    Me.RisultatiOnline.Visible = True
    ' Localita' scelta: ricalcola il menu (voci "Richiede localita'").
    ' Rev. 19/12/2026, come in DBMeeting.
    Call DBMMenuSelezioneCambiata
End Sub

Private Sub CoefficientePunti_AfterUpdate()
    Forms!LocalitàDati!coefficientePunti = Me.coefficientePunti
End Sub
Private Sub Form_Activate()
    'If Not IsNull(CercaLocalità) Then
        'NComunicato = DLookup("Ncomunicato", "Località", "IdLocalità = " & CercaLocalità)
    'End If
    Me.CercaLocalità.Requery
    ' Rev. 19/12/2026: toglie l'eventuale stato "manifestazione in chiusura"
    ' lasciato da una chiusura precedente della maschera e ricalcola il menu.
    Call DBMMenuSelezioneCambiata
End Sub


Private Sub Form_Close()

    On Error GoTo GestioneErrore

    ' Da qui in poi il menu considera la manifestazione chiusa (anche se la
    ' maschera e' ancora caricata): le voci "Richiede localita'" spariscono.
    ' Rev. 19/12/2026, come in DBMeeting (prima: AggiornaVisibilitaMenuApplicativo
    ' in fondo alla procedura).
    Call DBMMenuChiudiManifestazione

    ' Chiusura delle maschere collegate alla manifestazione

    Call ChiudiMascheraSeAperta("RisultatiPerBatteria")     ' 01/01/2027
    Call ChiudiMascheraSeAperta("RisultatiConregistrazione")
    Call ChiudiMascheraSeAperta("MeetingIscrizioni")
    Call ChiudiMascheraSeAperta("StaffetteIscrizioni")
    Call ChiudiMascheraSeAperta("StaffetteRisultati")

    ' Apertura della maschera iniziale
    DoCmd.OpenForm "Inizio"

    ' Ripristino del controllo Località
    Forms!inizio!Località.Caption = ""
    Forms!inizio!Località.Visible = False

    ' Chiusura della maschera dati località
    Call ChiudiMascheraSeAperta("LocalitàDati")

    Exit Sub

GestioneErrore:

    MsgBox "Errore durante la chiusura della manifestazione:" & _
           vbCrLf & Err.Number & " - " & Err.Description, _
           vbExclamation

End Sub
Private Sub OffsetRicevute_AfterUpdate()
    Forms!LocalitàDati!OffsetRicevute = Me.OffsetRicevute
End Sub

Private Sub PunteggioFasce_AfterUpdate()
    Forms!LocalitàDati!PunteggioFasce = Me.PunteggioFasce
End Sub

Private Sub RisultatiOnline_Click()
    Forms!LocalitàDati!risultatiWeb = 1
    Call CreaIndiceGare
End Sub

Private Sub StaffettaVirtuale_AfterUpdate()
    Forms!LocalitàDati!StaffettaVirtuale = Me.StaffettaVirtuale
End Sub

Private Sub StaffettePuntiTabDoppi_AfterUpdate()
    Forms!LocalitàDati!StaffettePuntiTabDoppi = Me.StaffettePuntiTabDoppi
End Sub
Private Sub ChiudiMascheraSeAperta(ByVal NomeMaschera As String)

    If CurrentProject.AllForms(NomeMaschera).IsLoaded Then
        DoCmd.Close acForm, NomeMaschera
    End If

End Sub
