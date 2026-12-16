Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
Dim contatore As Integer
Private Sub DescPassaggio_KeyPress(KeyAscii As Integer)
    If Me.NumPassaggio = 0 Then
        DoCmd.Close acDefault
    End If
End Sub
Private Sub Form_Open(Cancel As Integer)
    Me.IdGaraLocalità.ColumnHidden = True
End Sub
