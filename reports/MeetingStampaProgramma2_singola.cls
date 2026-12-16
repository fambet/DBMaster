Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Detail1_Format(Cancel As Integer, FormatCount As Integer)
    If Me.OrdinePartenza = 1 Then
        Me.Atleta.FontBold = True
        Me.TempoIscrizioneTxt.FontBold = True
    Else
        Me.Atleta.FontBold = False
        Me.TempoIscrizioneTxt.FontBold = False
    End If
End Sub
