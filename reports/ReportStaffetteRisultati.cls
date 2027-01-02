Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Dim AggNComunicato

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    ' descrizione della squalifica al posto del tempo (vedi modTracciatoFin)
    AdattaColonnaTempo Me.TempoGaraTxt, Me.Punteggio
    If Reports!ReportStaffetteRisultati.DescStaffettone <> "" Then
        Reports!ReportStaffetteRisultati.DescStaffettone.Visible = True
        Me.AnnoNascita1.Visible = False
        Me.Atleta1Txt.Visible = False
        Me.TempoGaraTxt1.Visible = False
        Me.AnnoNascita2.Visible = False
        Me.Atleta2Txt.Visible = False
        Me.TempoGaraTxt2.Visible = False
        Me.AnnoNascita3.Visible = False
        Me.Atleta3Txt.Visible = False
        Me.TempoGaraTxt3.Visible = False
        Me.AnnoNascita4.Visible = False
        Me.Atleta4Txt.Visible = False
        Me.TempoGaraTxt4.Visible = False
    Else
        Reports!ReportStaffetteRisultati.DescStaffettone.Visible = False
        If Me.TempoGaraTxt1 <> "00.00.00" Then
        'If Me.Atleta1Txt <> "Staffetta" Then
            Me.AnnoNascita1.Visible = True
            Me.Atleta1Txt.Visible = True
            Me.TempoGaraTxt1.Visible = True
            Me.AnnoNascita2.Visible = True
            Me.Atleta2Txt.Visible = True
            Me.TempoGaraTxt2.Visible = True
            Me.AnnoNascita3.Visible = True
            Me.Atleta3Txt.Visible = True
            Me.TempoGaraTxt3.Visible = True
            Me.AnnoNascita4.Visible = True
            Me.Atleta4Txt.Visible = True
            Me.TempoGaraTxt4.Visible = True
        ElseIf Me.Atleta1Txt <> "Staffetta" Then
            Me.AnnoNascita1.Visible = True
            Me.Atleta1Txt.Visible = True
            Me.TempoGaraTxt1.Visible = False
            Me.AnnoNascita2.Visible = True
            Me.Atleta2Txt.Visible = True
            Me.TempoGaraTxt2.Visible = False
            Me.AnnoNascita3.Visible = True
            Me.Atleta3Txt.Visible = True
            Me.TempoGaraTxt3.Visible = False
            Me.AnnoNascita4.Visible = True
            Me.Atleta4Txt.Visible = True
            Me.TempoGaraTxt4.Visible = False
        Else
            Me.AnnoNascita1.Visible = False
            Me.Atleta1Txt.Visible = False
            Me.TempoGaraTxt1.Visible = False
            Me.AnnoNascita2.Visible = False
            Me.Atleta2Txt.Visible = False
            Me.TempoGaraTxt2.Visible = False
            Me.AnnoNascita3.Visible = False
            Me.Atleta3Txt.Visible = False
            Me.TempoGaraTxt3.Visible = False
            Me.AnnoNascita4.Visible = False
            Me.Atleta4Txt.Visible = False
            Me.TempoGaraTxt4.Visible = False
        End If
    End If
End Sub

Private Sub IntestazioneGruppo1_Format(Cancel As Integer, FormatCount As Integer)
    If Forms!LocalitàDati!Internazionale Then
        TitoloIntestazione = "RESULT - RELAY - " & Format(Me.DescSessoEng, ">")
    Else
        TitoloIntestazione = "RISULTATI - STAFFETTE - " & Format(Me.DescSesso, ">")
    End If
End Sub

Private Sub IntestazioneGruppo2_Format(Cancel As Integer, FormatCount As Integer)
    'If Forms!LocalitàDati!Internazionale Then
        'Me.RecordManifestazione.RecordSource = "='MEET RECORD: '" & [recmanif]
    'Else
        'Me.RecordManifestazione.RecordSource = "='RECORD MANIFESTAZIONE: '" & Me!recmanif
    'End If
End Sub

Private Sub Report_Open(Cancel As Integer)

    Select Case Forms!LocalitàDati!TipoPunteggio2
        Case 1
            Me.Punteggio2.ControlSource = "puntitab"
        Case 2
            Me.Punteggio2.ControlSource = "punteggio"
        Case 3
            Me.Punteggio2.ControlSource = "punteggio2"
        Case 4
            Me.Punteggio2.ControlSource = "regione"
    End Select

    If Forms!LocalitàDati!Internazionale Then
        'If Me.Vasca = 50 Then
            'Me.LunghezzaVasca.ControlSource = "='Long Course'"
        'Else
            'Me.LunghezzaVasca.ControlSource = "='Short Course'"
        'End If
        Me.LabelPiazzamento.ControlSource = "='#'"
        Me.LabelSocieta.ControlSource = "='Team'"
        Me.LabelTempo.ControlSource = "='Time'"
        Me.LabelPunteggio1.ControlSource = "=DLookup('desccolonnareporten', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio)"
        Me.LabelPunteggio2.ControlSource = "=DLookup('desccolonnareporten', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio2)"
        Me.labelRegione.ControlSource = "='Reg/Nat'"
    Else
        'If Me.Vasca = 50 Then
            'Me.LunghezzaVasca.ControlSource = "='Vasca Lunga'"
        'Else
            'Me.LunghezzaVasca.ControlSource = "='Vasca Corta'"
        'End If
        Me.LabelPiazzamento.ControlSource = "='Ord.'"
        Me.LabelSocieta.ControlSource = "='Società'"
        Me.LabelTempo.ControlSource = "='Tempo'"
        Me.LabelPunteggio1.ControlSource = "=DLookup('desccolonnareport', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio)"
        Me.LabelPunteggio2.ControlSource = "=DLookup('desccolonnareport', 'sceltatipopunteggio', 'idpunteggio = ' & Forms!LocalitàDati!TipoPunteggio2)"
        Me.labelRegione.ControlSource = "='Regione'"
    End If
End Sub
