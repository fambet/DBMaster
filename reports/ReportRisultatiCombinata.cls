Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Report_Close()
    CurrentDb.Execute "Delete * from CombinataDettaglio"
End Sub

Private Sub Report_Open(Cancel As Integer)
    'If Forms!LocalitàDati!Internazionale Then
        'Me.LabelAnno.ControlSource = "='Year'"
        'Me.LabelNome.ControlSource = "='Name'"
        'Me.LabelNro.ControlSource = "=''"
        'Me.LabelSocieta.ControlSource = "='Team'"
        'Me.LabelPSoc.ControlSource = "='Points'"
        'Me.LabelCodice.ControlSource = "='Code'"
        'Me.LabelTempo.ControlSource = "='Time'"
    'Else
        Me.LabelAnno.ControlSource = "='Anno'"
        Me.LabelNome.ControlSource = "='Atleta'"
        Me.LabelNro.ControlSource = "='Cl.'"
        If Forms!inizio!ClCombinata = 1 Then
            Me.LabelTitolo.ControlSource = "='RISULTATI - COMBINATA'"
            Me.GroupLevel(2).ControlSource = "=0"
        Else
            Me.Section("IntestazioneGruppo6").Visible = False
            Me.Section("PièDiPaginaGruppo7").Visible = False
        End If
        Me.LabelSocieta.ControlSource = "='Società'"
        Me.LabelTempo.ControlSource = "='Tempo'"
        Me.LabelPSoc.ControlSource = "='P.Soc'"
    'End If
    If Forms!inizio!ClCombinata = 2 Then
        Me.GroupLevel(5).ControlSource = "= 0 + 0"
        Me.CategoriaTxt.Visible = False
        Me.PunteggioTxt.Visible = False
    End If
End Sub
