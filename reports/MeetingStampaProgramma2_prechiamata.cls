Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub IntestazioneGruppo6_Format(Cancel As Integer, FormatCount As Integer)
    If Forms!SelezionePrechiamata!BatteriaNonVisibile Then
        Me.TitoloGaraTxt = [Titologara] & "      " & [Vasca]
    Else
        Me.TitoloGaraTxt = [Titologara] & " - " & [DescBatteria] & " --- " & [Vasca]
    End If
End Sub

Private Sub IntestazioneReport3_Format(Cancel As Integer, FormatCount As Integer)
    If Forms!SelezionePrechiamata!Gara.Column(3) = 0 Then
        Me.AtletaStaffetta.Visible = False
        Me.DescCategoriaStaffetta.Visible = False
        Me.Atleta.Visible = True
        Me.DescCategoria.Visible = True
        Me.AnnoNascita.Visible = True
        Me.LabelTempoGara.Caption = "Tempo Gara / Squal."
        Me.CasellaTempo.Value = "__________________"
        Me.Detail1.Height = 453
    Else
        Me.AtletaStaffetta.Visible = True
        Me.DescCategoriaStaffetta.Visible = True
        Me.CodiceAtleta.Visible = False
        Me.Atleta.Visible = False
        Me.DescCategoria.Visible = False
        Me.AnnoNascita.Visible = False
        Me.LabelAnno_ITA.Caption = ""
        Me.LabelTempoGara.Caption = "Tempo Gara/1°Pass"
        Me.CasellaTempo.Value = "_________|________"
        Me.Detail1.Height = 340
        'Me.Tempo1.Value = "Tempo1__________"
        'Me.Tempo2.Value = "Tempo2__________"
        'Me.Tempo3.Value = "Tempo3__________"
    End If
End Sub
