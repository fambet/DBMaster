Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Report_Open(Cancel As Integer)
    If Forms!LocalitàDati!Internazionale Then
        Me.LabelAnno.ControlSource = "='Year'"
        Me.LabelNome.ControlSource = "='Name'"
        Me.LabelNro.ControlSource = "=''"
        If Me.OpenArgs = False Then
            Me.LabelTitolo.ControlSource = "='RESULT ALL CATEGORY order by time(RISULTATI - GARA)'"
        Else
            Me.LabelTitolo.ControlSource = "='RESULT ALL CATEGORY order by time (RISULTATI - GARA)'"
        End If
        Me.LabelSocieta.ControlSource = "='Team'"
        Me.LabelPunteggio.ControlSource = "='Points'"
        Me.LabelCodice.ControlSource = "='Code'"
        Me.LabelTempo.ControlSource = "='Time'"
    Else
        Me.LabelAnno.ControlSource = "='Anno'"
        Me.LabelNome.ControlSource = "='Atleta'"
        Me.LabelNro.ControlSource = "='Cl.'"
        If Me.OpenArgs = False Then
            Me.LabelTitolo.ControlSource = "='RISULTATI - GARA x tempi gara (classifica assoluta)'"
        Else
            Me.LabelTitolo.ControlSource = "='RISULTATI - GARA x punti tabellari(classifica assoluta)'"
        End If
        Me.LabelSocieta.ControlSource = "='Società'"
        Me.LabelTempo.ControlSource = "='Tempo'"
        Me.LabelCodice.ControlSource = "='Codice'"
        Me.LabelPunteggio.ControlSource = "='P.Soc'"
    End If
End Sub
