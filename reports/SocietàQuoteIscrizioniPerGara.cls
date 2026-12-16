Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub PièDiPaginaGruppo1_Format(Cancel As Integer, FormatCount As Integer)
    If ConteggioGruppoGare > 1 Then
        Me.Section("PièDiPaginaGruppo1").Visible = True
    Else
        Me.Section("PièDiPaginaGruppo1").Visible = False
    End If
End Sub
