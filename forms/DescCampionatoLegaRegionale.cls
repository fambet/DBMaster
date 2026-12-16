Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub DescCampionato_AfterUpdate()
    If Me.DescCampionatoAgonisti = "" Then
        Me.DescCampionatoAgonisti = Me.DescCampionato
    End If
End Sub
