Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Private Sub IntestazioneGruppo6_Format(Cancel As Integer, FormatCount As Integer)
    If Me.Staffetta = False Then
        Me.AtletaStaffetta.Visible = False
        Me.CodiceAtleta.Visible = True
        Me.Atleta.Visible = True
        Me.DescCategoria.Visible = True
        Me.LabelTempoGara.Caption = "Tempo Gara / Squal."
        Me.CasellaTempo.Value = "__________________"
        Me.Detail1.Height = 453
    Else
        Me.AtletaStaffetta.Visible = True
        Me.CodiceAtleta.Visible = False
        Me.Atleta.Visible = False
        Me.DescCategoria.Visible = False
        Me.LabelAnno_ITA.Caption = ""
        Me.LabelTempoGara.Caption = "Tempo Gara/1°Pass"
        Me.CasellaTempo.Value = "__________|________"
        Me.Detail1.Height = 340
    End If
End Sub
