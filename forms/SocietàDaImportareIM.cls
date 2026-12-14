Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Aggiungere_Enter()
    If Len(Me.SocietàEsistente) > 0 Then
        Me.Aggiungere = False
    End If
End Sub

Private Sub SocietàEsistente_AfterUpdate()
    If Not IsNull(Me.SocietàEsistente) And Me.SocietàEsistente <> "" Then
        DoCmd.OpenForm "SceltaSocietàIM", , , "Società Like '*" & Me.SocietàEsistente & "*'", , , Me.Name & ";" & "SocietàEsistente"
    End If
End Sub
