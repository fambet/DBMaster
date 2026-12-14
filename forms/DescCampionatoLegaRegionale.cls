Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub DescCampionato_AfterUpdate()
    If Me.DescCampionatoAgonisti = "" Then
        Me.DescCampionatoAgonisti = Me.DescCampionato
    End If
End Sub
