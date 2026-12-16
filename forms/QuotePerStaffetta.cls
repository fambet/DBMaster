Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)
'Dim ImportoGara As Single
'Private Sub Form_AfterUpdate()
    'If Me.NumGare = 1 Then
        'ImportoGara = Me.Importo
    'End If
'End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Me.NumGare = 0 Then
        Me.Importo = 0
    End If
End Sub

Private Sub Form_Open(Cancel As Integer)
    Me.Staffetta.ColumnHidden = True
End Sub

'Private Sub Importo_Enter()
    'Me.Importo = ImportoGara * Me.NumGare
'End Sub
