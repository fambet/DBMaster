Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit

Private Sub IntestazioneGruppo2_Format(Cancel As Integer, FormatCount As Integer)
    If TipoStampa = 3 Then
        Reports!ReportRisultatiGlobale!Titolo = "RIEPILOGO RISULTATI - TURNO " & [Turno]
        If Forms!StampaRiepilogoRisultati!Società <> "0" Then
            Me.Titolo = Me.Titolo & vbCrLf & Forms!StampaRiepilogoRisultati!Società.Column(1)
        End If
        Reports!ReportRisultatiGlobale!Titolo.FontSize = 12
    ElseIf TipoStampa = 1 Then
        Reports!ReportRisultatiGlobale!Titolo = "Riepilogo risultati dopola gara - " & DLookup("GaraTxt", "QryUltimaGaraTxt")
        Reports!ReportRisultatiGlobale!Titolo.FontSize = 11
    End If
    Me.Page = 1
End Sub

Private Sub Report_Open(Cancel As Integer)
    If Forms!LocalitàDati!TipoCampionato > 2 Then
        With Me.LabelPTab
            .Visible = True
        End With
        With Me.Regione
            .Visible = True
            .FontWeight = 400
        End With
    End If
    If Forms!StampaRiepilogoRisultati!Società <> "0" Then
        Reports!ReportRisultatiGlobale.Filter = "CodSocietà = """ & Forms!StampaRiepilogoRisultati!Società & """"
        Me.GroupLevel(3).ControlSource = "=0"
        Me.GroupLevel(4).ControlSource = "=0"
        Me.IntestazioneGruppo1.Visible = True
        Me.IntestazioneGruppo4.Visible = False
        Me.GroupLevel(6).ControlSource = "=Categoria"
        Me.GruppaAtleta.Visible = True
        Me.Detail1.Visible = False
    End If

End Sub

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    ' descrizione della squalifica al posto del tempo (vedi modTracciatoFin)
    AdattaColonnaTempo Me.TempoGaraTxt, Me.PunteggioTxt2
End Sub

Private Sub GruppaAtleta_Format(Cancel As Integer, FormatCount As Integer)
    ' descrizione della squalifica al posto del tempo (vedi modTracciatoFin)
    AdattaColonnaTempo Me.Testo203, Me.Testo204
End Sub
