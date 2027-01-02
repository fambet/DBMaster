Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub IntestazioneGruppo3_Format(Cancel As Integer, FormatCount As Integer)
End Sub

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    ' 02/01/2027: lo squalificato (ritirato compreso) mostra solo la descrizione,
    ' che occupa il posto dei punti. Se ha un tempo resta visibile anche quello.
    Dim squalificato As Boolean
    squalificato = Len(Nz(Me.DescSqualifica, "")) > 0
    Me.DescSqualifica.Visible = squalificato
    Me.Punteggio1.Visible = Not squalificato
    Me.Punteggio2.Visible = Not squalificato
    Me.TempoGaraTxt.Visible = Not (squalificato And Nz(Me.TempoGara, 0) = 0)

    Dim Messaggio As String
    If (Me.PiazzamentoTxt = "nc" Or Me.PiazzamentoTxt = "fc") And Messaggio = "" Then
        Messaggio = "nc = Non Classificato - Atleta che non rientra nella classifica individuale e di società del meeting." & _
                    " Nessun risultato sarà trasmesso per le classifiche nazionali" & [vbCrLf] & _
                    "fc = Fuori Classifica - Atleta che non rientra nella classifica individuale e di società del meeting ma il risultato sarà trasmesso al gestore delle classifiche nazionali"
        Me.MessaggioPiePagina = Messaggio
        Me.Section("PièDiPaginaReport").Visible = True
    End If
End Sub

Private Sub IntestazioneReport_Format(Cancel As Integer, FormatCount As Integer)
    If Forms!ImpostaLocalitàMeeting!SaltoPaginaSesso Then
        Me.SaltoPaginaSex.Visible = True
    End If
    Me.Section("PièDiPaginaReport").Visible = False
End Sub

Private Sub Report_Open(Cancel As Integer)
    Dim lblPunteggio2 As String

    Me.Section("IntestazioneReport").Visible = Forms!ImpostaLocalitàMeeting!StampaIntestazione
    'If (Forms!ImpostaLocalitàMeeting!PuntiTab = 2) And Forms!LocalitàDati!TipoCampionato <= 2 Then
        'Me.PuntiTabTxt.Visible = False
        'Me.LabelPTab.Visible = False
    'End If
    If StampaPassaggi And Not Premiazioni Then
        Me.Section("PièDiPaginaGruppo0").Visible = True
        'Me.RigaAtleti.Visible = True
    Else
        Me.Section("PièDiPaginaGruppo0").Visible = False
        'Me.RigaAtleti.Visible = False
    End If
    If flgStampaClGruppiCat Then
        Me.RecordSource = "QryStampaRisultatiClGruppiCat"
    Else
        If Not Premiazioni Then
            Me.RecordSource = "QryStampaRisultati"
        Else
            Me.RecordSource = "QryStampaPremiazioni"
        End If
    End If
    Premiazioni = False
    flgStampaClGruppiCat = False

    Select Case Forms!LocalitàDati!TipoPunteggio2
        Case 1
            Me.Punteggio2.ControlSource = "puntitabtxt"
        Case 2
            Me.Punteggio2.ControlSource = "punteggio"
        Case 3
            Me.Punteggio2.ControlSource = "regione"
    End Select
    Select Case Forms!LocalitàDati!ColonnaCodiceAtleta
        Case 1
            Me.CodiceAtleta_Stampa.ControlSource = "CodiceAtleta"
        Case 2
            Me.CodiceAtleta_Stampa.ControlSource = "regione"
    End Select
    'If Forms!LocalitàDati!TipoCampionato > 2 And Forms!LocalitàDati!TipoPunteggio = 1 Then
        'With Me.LabelPTab
            '.Caption = "Reg."
        'End With
        'With Me.PuntiTabTxt
            '.ControlSource = "Regione"
            '.FontWeight = 400
        'End With
    'End If
    If Forms!LocalitàDati!Internazionale Then
        Me.LabelAnno.ControlSource = "='Year'"
        Me.LabelNome.ControlSource = "='Name'"
        Me.LabelNro.ControlSource = "=''"
        Me.LabelTitolo.ControlSource = "='RESULT (RISULTATI - GARA)'"
        Me.LabelSocieta.ControlSource = "='Team'"
        Me.LabelPunteggio1.ControlSource = "=DLookup('desccolonnareporten', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio)"
        Me.LabelPunteggio2.ControlSource = "=DLookup('desccolonnareporten', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio2)"
        Me.LabelCodice.ControlSource = "=DLookup('desccolonnareporten', 'sceltacolonnacodice', 'idtipo = ' & Forms!LocalitàDati!ColonnaCodiceAtleta)"
        Me.LabelTempo.ControlSource = "='Time'"
    Else
        Me.LabelAnno.ControlSource = "='Anno'"
        Me.LabelNome.ControlSource = "='Atleta'"
        Me.LabelNro.ControlSource = "='Cl.'"
        Me.LabelTitolo.ControlSource = "='RISULTATI - GARA'"
        Me.LabelSocieta.ControlSource = "='Società'"
        Me.LabelTempo.ControlSource = "='Tempo'"
        Me.LabelPunteggio1.ControlSource = "=DLookup('desccolonnareport', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio)"
        Me.LabelPunteggio2.ControlSource = "=DLookup('desccolonnareport', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio2)"
        Me.LabelCodice.ControlSource = "=DLookup('desccolonnareport', 'sceltacolonnacodice', 'idtipo = ' & Forms!LocalitàDati!ColonnaCodiceAtleta)"
    End If

End Sub
