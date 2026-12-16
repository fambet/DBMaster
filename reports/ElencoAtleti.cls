Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Report_Open(Cancel As Integer)
    If Not Forms!elencoatleti!OrdineSesso Then
        Me.GroupLevel(0).ControlSource = "=0"
    End If
    If Not Forms!elencoatleti!OrdineAnno Then
        Me.GroupLevel(1).ControlSource = "=0"
    End If
    TitoloReport.Caption = Forms!elencoatleti!TitoloReport
End Sub
