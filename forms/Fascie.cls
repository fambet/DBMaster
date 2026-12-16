Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub DescFascia_AfterUpdate()
    Me.DescFascia = StrConv(Me.DescFascia, vbUpperCase)
End Sub

Private Sub Form_Close()
    ChiudiMaschera Me.OpenArgs, Me.Name
End Sub

'Private Sub Form_Open(Cancel As Integer)
   'Me.IdFascia.ColumnHidden = True
'End Sub
Private Sub Form_Open(Cancel As Integer)
    If Forms!inizio!Comitato = "Uisp" Then
        Me.RecordSource = "SELECT NumeroAtleti, DescFascia FROM FasceUisp WHERE (((NumeroAtleti)>0)) ORDER BY NumeroAtleti WITH OWNERACCESS OPTION;"
    Else
        Me.RecordSource = "SELECT NumeroAtleti, DescFascia FROM FasceFin WHERE (((NumeroAtleti)>0)) ORDER BY NumeroAtleti WITH OWNERACCESS OPTION;"
    End If
End Sub
