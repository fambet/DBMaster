Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub IntestazioneEng_Format(Cancel As Integer, FormatCount As Integer)
    Dim etichetta As Variant
    Dim verifica As String

    If Forms!LocalitàDati!Internazionale Then
        For Each etichetta In Me.Section(acGroupLevel1Header).Controls
            verifica = Right$(etichetta.Name, 3)
            If verifica = "ita" Then
                etichetta.Visible = False
            ElseIf verifica = "eng" Then
                etichetta.Visible = True
            End If
        Next
    Else
        For Each etichetta In Me.Section(acGroupLevel1Header).Controls
            verifica = Right$(etichetta.Name, 3)
            If verifica = "ita" Then
                etichetta.Visible = True
            ElseIf verifica = "eng" Then
                etichetta.Visible = False
            End If
        Next
    End If
End Sub

Private Sub Report_Open(Cancel As Integer)
    If Forms!LocalitàDati!Internazionale Then
        Me.Società.Visible = False
        Me.SocietaStra.Visible = True
    Else
        Me.Società.Visible = False
        Me.SocietaStra.Visible = True
    End If
End Sub
